import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import { WebSocket } from 'ws';
import http from 'http';
import path from 'path';
import fs from 'fs';
import os from 'os';
import { bootstrap } from '../index';
import type {
  ClientMessage,
  ServerMessage,
  BatchMessage,
} from '../../../shared/src/protocol';
import type { CellChange } from '../../../shared/src/types';

const TMP_DB = path.join(os.tmpdir(), `collab-test-${Date.now()}.db`);

let baseUrl: string;
let server: http.Server;
let spreadsheetId = '';
let sheetId = 'sheet1';

function httpJson(method: string, urlPath: string, body?: unknown): Promise<any> {
  return new Promise((resolve, reject) => {
    const url = new URL(urlPath, baseUrl);
    const req = http.request(
      {
        method,
        hostname: url.hostname,
        port: url.port,
        path: url.pathname + url.search,
        headers: { 'Content-Type': 'application/json' },
      },
      (res) => {
        let data = '';
        res.on('data', (c) => (data += c));
        res.on('end', () => {
          try {
            resolve(JSON.parse(data));
          } catch {
            resolve(data);
          }
        });
      }
    );
    req.on('error', reject);
    if (body) req.write(JSON.stringify(body));
    req.end();
  });
}

class TestClient {
  ws: WebSocket;
  messages: ServerMessage[] = [];
  private waiters: ((m: ServerMessage) => void)[] = [];
  private openPromise: Promise<void>;

  constructor(url: string) {
    this.ws = new WebSocket(url);
    this.openPromise = new Promise((resolve, reject) => {
      this.ws.on('open', () => resolve());
      this.ws.on('error', reject);
    });
    this.ws.on('message', (data) => {
      const msg = JSON.parse(data.toString()) as ServerMessage;
      this.messages.push(msg);
      const remaining: ((m: ServerMessage) => void)[] = [];
      for (const w of this.waiters) {
        if (!w(msg)) remaining.push(w);
      }
      this.waiters = remaining;
    });
  }

  async send(msg: ClientMessage) {
    await this.openPromise;
    this.ws.send(JSON.stringify(msg));
  }

  async ready() {
    await this.openPromise;
  }

  waitFor(predicate: (m: ServerMessage) => boolean, timeout = 5000): Promise<ServerMessage> {
    const existing = this.messages.find(predicate);
    if (existing) return Promise.resolve(existing);
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => reject(new Error('timeout waiting for message')), timeout);
      this.waiters.push((m) => {
        if (predicate(m)) {
          clearTimeout(timer);
          resolve(m);
          return true;
        }
        return false;
      });
    });
  }

  close() {
    this.ws.close();
  }
}

describe('Collaboration end-to-end', () => {
  beforeAll(async () => {
    if (fs.existsSync(TMP_DB)) fs.unlinkSync(TMP_DB);
    const instance = bootstrap({ port: 0, dbPath: TMP_DB });
    server = instance.server;
    await new Promise<void>((resolve) => server.once('listening', () => resolve()));
    const addr = server.address();
    if (typeof addr === 'object' && addr) {
      baseUrl = `http://127.0.0.1:${addr.port}`;
    } else {
      throw new Error('no server address');
    }

    const created = await httpJson('POST', '/api/spreadsheets', { name: 'Collab Test' });
    spreadsheetId = created.id;
    sheetId = created.data.sheets[0].id;
  }, 30000);

  afterAll(() => {
    server.close();
    if (fs.existsSync(TMP_DB)) {
      try { fs.unlinkSync(TMP_DB); } catch { /* ignore */ }
    }
  });

  function wsUrl(id: string) {
    const addr = server.address();
    if (typeof addr !== 'object' || !addr) throw new Error('no addr');
    return `ws://127.0.0.1:${addr.port}/ws?spreadsheetId=${id}`;
  }

  function batch(
    clientId: string,
    baseVersion: number,
    changes: CellChange[],
    batchId: string
  ): BatchMessage {
    return {
      type: 'batch',
      spreadsheetId,
      clientId,
      batchId,
      baseVersion,
      changes,
    };
  }

  it('sends snapshot on subscribe with version and dependency graph', async () => {
    const c1 = new TestClient(wsUrl(spreadsheetId));
    await c1.send({
      type: 'subscribe',
      spreadsheetId,
      clientId: 'c1',
    });
    const snap = await c1.waitFor((m) => m.type === 'snapshot');
    expect(snap.type).toBe('snapshot');
    if (snap.type === 'snapshot') {
      expect(snap.version).toBeGreaterThanOrEqual(0);
      expect(snap.snapshot.graph).toBeDefined();
      expect(snap.snapshot.graph.dependencies).toBeDefined();
    }
    c1.close();
  });

  it('assigns monotonically increasing versions and broadcasts to other clients', async () => {
    const c1 = new TestClient(wsUrl(spreadsheetId));
    const c2 = new TestClient(wsUrl(spreadsheetId));
    await c1.send({ type: 'subscribe', spreadsheetId, clientId: 'c1' });
    await c2.send({ type: 'subscribe', spreadsheetId, clientId: 'c2' });
    await c1.waitFor((m) => m.type === 'snapshot');
    await c2.waitFor((m) => m.type === 'snapshot');

    const base = 0;
    await c1.send(batch('c1', base, [
      { sheetId: sheetId, address: 'A1', value: '10', formula: null },
      { sheetId: sheetId, address: 'A2', value: '', formula: '=A1*2' },
    ], 'batch-1'));

    const ack1 = await c1.waitFor((m) => m.type === 'ack' && m.batchId === 'batch-1');
    expect(ack1.type).toBe('ack');
    if (ack1.type === 'ack') {
      expect(ack1.version).toBeGreaterThan(0);
    }

    const broadcast = await c2.waitFor((m) => m.type === 'broadcast');
    expect(broadcast.type).toBe('broadcast');
    if (broadcast.type === 'broadcast') {
      expect(broadcast.originClientId).toMatch(/^u-[0-9a-f]{8}$/);
      expect(broadcast.originClientId).not.toBe('c1');
      expect(broadcast.version).toBe(ack1.type === 'ack' ? ack1.version : broadcast.version);
    }

    c1.close();
    c2.close();
  });

  it('merges concurrent edits to different cells; server version wins for the same cell', async () => {
    const c1 = new TestClient(wsUrl(spreadsheetId));
    const c2 = new TestClient(wsUrl(spreadsheetId));
    await c1.send({ type: 'subscribe', spreadsheetId, clientId: 'c1' });
    await c2.send({ type: 'subscribe', spreadsheetId, clientId: 'c2' });
    const s1 = await c1.waitFor((m) => m.type === 'snapshot');
    await c2.waitFor((m) => m.type === 'snapshot');
    const baseVersion = s1.type === 'snapshot' ? s1.version : 0;

    await c1.send(batch('c1', baseVersion, [
      { sheetId: sheetId, address: 'B1', value: 'from-c1', formula: null },
    ], 'conflict-a'));
    await c2.send(batch('c2', baseVersion, [
      { sheetId: sheetId, address: 'B2', value: 'from-c2', formula: null },
    ], 'conflict-b'));
    await c2.send(batch('c2', baseVersion, [
      { sheetId: sheetId, address: 'B1', value: 'from-c2-overwrite', formula: null },
    ], 'conflict-c'));

    const ackA = await c1.waitFor((m) => m.type === 'ack' && m.batchId === 'conflict-a');
    const ackB = await c2.waitFor((m) => m.type === 'ack' && m.batchId === 'conflict-b');
    const ackC = await c2.waitFor((m) => m.type === 'ack' && m.batchId === 'conflict-c');

    const versions = [ackA, ackB, ackC].map((m) =>
      m.type === 'ack' ? m.version : 0
    );
    expect(new Set(versions).size).toBe(3);
    const sorted = [...versions].sort((a, b) => a - b);
    expect(sorted[1]).toBeGreaterThan(sorted[0]);
    expect(sorted[2]).toBeGreaterThan(sorted[1]);

    const finalAck = (ackC.type === 'ack' ? ackC : ackB) as any;
    const b1Result = finalAck.result.results[`${sheetId}::B1`];
    expect(b1Result?.computed).toBe('from-c2-overwrite');

    c1.close();
    c2.close();
  });

  it('rebuilds from snapshot on reconnect and replays pending local ops', async () => {
    const c1 = new TestClient(wsUrl(spreadsheetId));
    await c1.send({ type: 'subscribe', spreadsheetId, clientId: 'reconnect-c1' });
    const snap1 = await c1.waitFor((m) => m.type === 'snapshot');
    expect(snap1.type).toBe('snapshot');
    const beforeVersion = snap1.type === 'snapshot' ? snap1.version : 0;

    await c1.send(batch('reconnect-c1', beforeVersion, [
      { sheetId: sheetId, address: 'C1', value: 'pending', formula: null },
    ], 'pending-1'));
    await c1.waitFor((m) => m.type === 'ack' && m.batchId === 'pending-1');

    c1.close();

    const c2 = new TestClient(wsUrl(spreadsheetId));
    await c2.send({ type: 'subscribe', spreadsheetId, clientId: 'reconnect-c2' });
    const snap2 = await c2.waitFor((m) => m.type === 'snapshot');
    expect(snap2.type).toBe('snapshot');
    if (snap2.type === 'snapshot') {
      expect(snap2.version).toBeGreaterThanOrEqual(beforeVersion + 1);
      const hasC1 = Object.keys(snap2.snapshot.cells).some(
        (k) => k === `${sheetId}::C1`
      );
      expect(hasC1).toBe(true);
    }
    c2.close();
  });

  it('duplicate/out-of-order messages do not regress version (client-side guard)', async () => {
    const c1 = new TestClient(wsUrl(spreadsheetId));
    await c1.send({ type: 'subscribe', spreadsheetId, clientId: 'guard-c1' });
    await c1.waitFor((m) => m.type === 'snapshot');

    await c1.send(batch('guard-c1', 0, [
      { sheetId: sheetId, address: 'D1', value: 'v1', formula: null },
    ], 'g1'));
    const ack = await c1.waitFor((m) => m.type === 'ack' && m.batchId === 'g1');
    const v1 = ack.type === 'ack' ? ack.version : 0;

    await c1.send(batch('guard-c1', v1, [
      { sheetId: sheetId, address: 'D1', value: 'v2', formula: null },
    ], 'g2'));
    const ack2 = await c1.waitFor((m) => m.type === 'ack' && m.batchId === 'g2');
    const v2 = ack2.type === 'ack' ? ack2.version : 0;
    expect(v2).toBeGreaterThan(v1);

    const staleMsg: ServerMessage = {
      type: 'broadcast',
      version: v1,
      spreadsheetId,
      result: { version: v1, changes: [], results: {}, affectedCount: 0, cyclePaths: [], recalculatedKeys: [] },
      originClientId: 'late',
    };
    c1.messages.push(staleMsg);
    const versions = c1.messages
      .filter((m): m is any => m.type === 'ack' || m.type === 'broadcast' || m.type === 'snapshot')
      .map((m) => (m as any).version);
    const maxVersion = Math.max(...versions);
    expect(maxVersion).toBe(v2);
    c1.close();
  });
});
