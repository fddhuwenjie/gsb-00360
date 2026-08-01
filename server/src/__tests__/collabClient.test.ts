import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import { EventEmitter } from 'events';
import { CollabClient } from '../../../client/src/collab/collabClient';
import { WorkbookSession } from '../collaboration';
import Database from 'better-sqlite3';
import path from 'path';
import os from 'os';
import fs from 'fs';
import type {
  ClientMessage,
  ServerMessage,
} from '../../../shared/src/protocol';
import type { CellChange } from '../../../shared/src/types';

class FakeSocket extends EventEmitter {
  readyState = 0;
  static OPEN = 1;
  private peer?: FakeSocket;
  onopen: ((...args: any[]) => void) | null = null;
  onmessage: ((...args: any[]) => void) | null = null;
  onclose: ((...args: any[]) => void) | null = null;
  onerror: ((...args: any[]) => void) | null = null;

  connect(peer: FakeSocket) {
    this.peer = peer;
    queueMicrotask(() => {
      this.readyState = 1;
      this.emit('open');
      if (this.onopen) this.onopen({});
    });
  }

  send(data: string) {
    if (this.peer) {
      queueMicrotask(() => {
        const event = { data: String(data) };
        this.peer!.emit('message', event);
        if (this.peer!.onmessage) this.peer!.onmessage(event);
      });
    }
  }

  deliverFromServer(data: string) {
    queueMicrotask(() => {
      const event = { data: String(data) };
      this.emit('message', event);
      if (this.onmessage) this.onmessage(event);
    });
  }

  close() {
    this.readyState = 3;
    queueMicrotask(() => {
      this.emit('close');
      if (this.onclose) this.onclose({});
    });
  }
}

function setupPair(session: WorkbookSession): { client: CollabClient; serverSocket: FakeSocket; clientSocket: FakeSocket } {
  const clientSocket = new FakeSocket();
  const serverSocket = new FakeSocket();
  clientSocket.connect(serverSocket);
  serverSocket.connect(clientSocket);

  serverSocket.on('message', (event: { data: string }) => {
    const msg = JSON.parse(event.data) as ClientMessage;
    try {
      session.handleMessage(serverSocket as any, msg);
    } catch (e) {
      console.error('session error', e);
    }
  });

  const client = new CollabClient(
    {
      spreadsheetId: 'ss-1',
      getUrl: () => 'ws://fake',
      onUpdate: () => {},
      createSocket: () => clientSocket,
    },
    [{ id: 'sheet-1', name: 'Sheet1' }]
  );

  return { client, serverSocket, clientSocket };
}

describe('CollabClient version protocol (in-memory transport)', () => {
  let session: WorkbookSession;
  let db: Database.Database;
  let sheetId: string;
  let dbPath: string;
  let clients: CollabClient[] = [];

  beforeEach(() => {
    dbPath = path.join(os.tmpdir(), `collab-client-${Date.now()}-${Math.random()}.db`);
    db = new Database(dbPath);
    db.exec(`
      CREATE TABLE spreadsheets (
        id TEXT PRIMARY KEY, name TEXT NOT NULL, data TEXT NOT NULL,
        created_at DATETIME DEFAULT CURRENT_TIMESTAMP, updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
      );
    `);
    sheetId = 'sheet-1';
    db.prepare(
      'INSERT INTO spreadsheets (id, name, data) VALUES (?, ?, ?)'
    ).run('ss-1', 'Test', JSON.stringify({ sheets: [{ id: sheetId, name: 'Sheet1', cells: {} }] }));
    session = new WorkbookSession('ss-1', db);
    clients = [];
  });

  afterEach(() => {
    for (const c of clients) {
      try { c.destroy(); } catch { /* ignore */ }
    }
    try { db.close(); } catch { /* ignore */ }
    if (fs.existsSync(dbPath)) {
      try { fs.unlinkSync(dbPath); } catch { /* ignore */ }
    }
  });

  function makeClient(): CollabClient {
    const { client } = setupPair(session);
    clients.push(client);
    return client;
  }

  const tick = (ms = 20) => new Promise((r) => setTimeout(r, ms));

  it('applies an ack and updates computed value version-gated', async () => {
    const client = makeClient();
    client.connect();
    await tick();

    const change: CellChange = { sheetId, address: 'A1', value: '5', formula: null };
    client.localEdit([change]);
    await tick();

    expect(client.engine.getComputedValue(sheetId, 'A1')).toBe('5');
    expect(client.getServerVersion()).toBeGreaterThan(0);
  });

  it('rejects stale broadcast older than current version (no value rollback)', async () => {
    const client = makeClient();
    client.connect();
    await tick();

    client.localEdit([{ sheetId, address: 'A1', value: '1', formula: null }]);
    await tick();
    const vAfter = client.getServerVersion();
    expect(vAfter).toBeGreaterThan(0);

    const clientSocket = (client as any).ws as FakeSocket;
    const stale: ServerMessage = {
      type: 'broadcast',
      version: vAfter - 1,
      spreadsheetId: 'ss-1',
      originClientId: 'late',
      result: {
        version: vAfter - 1,
        changes: [{ sheetId, address: 'A1', value: 'STALE', formula: null }],
        results: {},
        affectedCount: 0,
        cyclePaths: [],
        recalculatedKeys: [],
      },
    };
    clientSocket.deliverFromServer(JSON.stringify(stale));
    await tick();

    expect(client.engine.getComputedValue(sheetId, 'A1')).toBe('1');
  });

  it('ignores duplicate broadcast for an already-applied version', async () => {
    const client = makeClient();
    client.connect();
    await tick();

    client.localEdit([{ sheetId, address: 'A1', value: '10', formula: null }]);
    await tick();
    const v = client.getServerVersion();

    let updateCount = 0;
    (client as any).options.onUpdate = () => { updateCount++; };

    const clientSocket = (client as any).ws as FakeSocket;
    const duplicate: ServerMessage = {
      type: 'broadcast',
      version: v,
      spreadsheetId: 'ss-1',
      originClientId: 'other',
      result: {
        version: v,
        changes: [],
        results: {},
        affectedCount: 0,
        cyclePaths: [],
        recalculatedKeys: [],
      },
    };
    clientSocket.deliverFromServer(JSON.stringify(duplicate));
    clientSocket.deliverFromServer(JSON.stringify(duplicate));
    await tick();
    expect(updateCount).toBe(0);
  });

  it('reconnects: snapshot rebuilds engine then pending ops are replayed', async () => {
    const client = makeClient();
    client.connect();
    await tick();

    client.localEdit([{ sheetId, address: 'A1', value: '100', formula: null }]);
    await tick();
    expect(client.getPendingCount()).toBe(0);

    const clientSocket = (client as any).ws as FakeSocket;
    clientSocket.close();
    await tick();

    client.connect();
    await tick(50);

    expect(client.getPendingCount()).toBe(0);
    expect(client.engine.getComputedValue(sheetId, 'A1')).toBe('100');
  });

  it('two clients editing different cells merge; same cell server version wins', async () => {
    const a = makeClient();
    const b = makeClient();
    a.connect();
    b.connect();
    await tick(30);

    a.localEdit([{ sheetId, address: 'X1', value: 'from-a', formula: null }]);
    b.localEdit([{ sheetId, address: 'Y1', value: 'from-b', formula: null }]);
    b.localEdit([{ sheetId, address: 'X1', value: 'from-b-wins', formula: null }]);
    await tick(50);

    expect(b.engine.getComputedValue(sheetId, 'Y1')).toBe('from-b');
    expect(b.engine.getComputedValue(sheetId, 'X1')).toBe('from-b-wins');
    expect(a.engine.getComputedValue(sheetId, 'Y1')).toBe('from-b');
  });
});
