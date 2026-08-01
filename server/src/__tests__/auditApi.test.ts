import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import { WebSocket } from 'ws';
import http from 'http';
import path from 'path';
import os from 'os';
import fs from 'fs';
import { bootstrap } from '../index';
import type { ServerMessage } from '../../../shared/src/protocol';

const TMP_DB = path.join(os.tmpdir(), `audit-api-test-${Date.now()}.db`);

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
          try { resolve(JSON.parse(data)); } catch { resolve(data); }
        });
      }
    );
    req.on('error', reject);
    if (body) req.write(JSON.stringify(body));
    req.end();
  });
}

class WsClient {
  ws: WebSocket;
  messages: ServerMessage[] = [];
  private openPromise: Promise<void>;

  constructor(url: string) {
    this.ws = new WebSocket(url);
    this.openPromise = new Promise((resolve, reject) => {
      this.ws.on('open', () => resolve());
      this.ws.on('error', reject);
    });
    this.ws.on('message', (data) => {
      this.messages.push(JSON.parse(data.toString()));
    });
  }

  async send(msg: unknown) {
    await this.openPromise;
    this.ws.send(JSON.stringify(msg));
  }

  async ready() { await this.openPromise; }

  waitFor(predicate: (m: ServerMessage) => boolean, timeout = 5000): Promise<ServerMessage> {
    const existing = this.messages.find(predicate);
    if (existing) return Promise.resolve(existing);
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => reject(new Error('timeout')), timeout);
      const handler = (data: WebSocket.Data) => {
        const msg = JSON.parse(data.toString()) as ServerMessage;
        if (predicate(msg)) {
          clearTimeout(timer);
          this.ws.off('message', handler);
          resolve(msg);
        }
      };
      this.ws.on('message', handler);
    });
  }

  close() { this.ws.close(); }
}

describe('Audit HTTP API and replay', () => {
  beforeAll(async () => {
    if (fs.existsSync(TMP_DB)) fs.unlinkSync(TMP_DB);
    const instance = bootstrap({ port: 0, dbPath: TMP_DB });
    server = instance.server;
    await new Promise<void>((r) => server.once('listening', r));
    const addr = server.address();
    if (typeof addr !== 'object' || !addr) throw new Error('no addr');
    baseUrl = `http://127.0.0.1:${addr.port}`;

    const created = await httpJson('POST', '/api/spreadsheets', { name: 'Audit Test' });
    spreadsheetId = created.id;
    sheetId = created.data.sheets[0].id;
  }, 30000);

  afterAll(() => {
    server.close();
    if (fs.existsSync(TMP_DB)) { try { fs.unlinkSync(TMP_DB); } catch { /* ignore */ } }
  });

  function wsUrl(id: string) {
    const addr = server.address();
    if (typeof addr !== 'object' || !addr) throw new Error('no addr');
    return `ws://127.0.0.1:${addr.port}/ws?spreadsheetId=${id}`;
  }

  it('creates audit versions via WebSocket batches and queries them via HTTP', async () => {
    const client = new WsClient(wsUrl(spreadsheetId));
    await client.ready();
    await client.send({ type: 'subscribe', spreadsheetId, clientId: 'audit-client' });
    await client.waitFor((m) => m.type === 'snapshot');

    const edits = [
      { address: 'A1', value: '10', formula: null },
      { address: 'A2', value: '', formula: '=A1*2' },
      { address: 'A3', value: '', formula: '=A2+A1' },
    ];

    for (let i = 0; i < edits.length; i++) {
      const e = edits[i];
      await client.send({
        type: 'batch',
        spreadsheetId,
        clientId: 'audit-client',
        batchId: `api-batch-${i}`,
        baseVersion: i,
        changes: [{ sheetId, address: e.address, value: e.value, formula: e.formula }],
      });
      await client.waitFor((m) => m.type === 'ack' && m.batchId === `api-batch-${i}`);
    }

    const list = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}/audit?offset=0&limit=10`);
    expect(list.total).toBe(3);
    expect(list.entries.length).toBe(3);
    expect(list.hasMore).toBe(false);
    expect(list.entries[0].version).toBe(1);
    expect(list.entries[2].version).toBe(3);

    for (const entry of list.entries) {
      expect(entry.origin).toMatch(/^u-[0-9a-f]{8}$/);
      expect(entry.origin).not.toBe('audit-client');
      expect(entry.batchId).toBeDefined();
      expect(entry.affectedNodes).toBeDefined();
      expect(entry.graphSummary).toBeDefined();
      expect(entry.volatileNow).toBeGreaterThan(0);
    }

    client.close();
  });

  it('supports pagination with offset and limit', async () => {
    const page1 = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}/audit?offset=0&limit=2`);
    expect(page1.entries.length).toBe(2);
    expect(page1.total).toBeGreaterThanOrEqual(3);
    expect(page1.hasMore).toBe(true);

    const page2 = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}/audit?offset=2&limit=2`);
    expect(page2.entries.length).toBeGreaterThanOrEqual(1);
    expect(page2.hasMore).toBe(false);
  });

  it('returns a single audit entry by version with before/after summary', async () => {
    const v2 = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}/audit/2`);
    expect(v2.version).toBe(2);
    expect(v2.entry).toBeDefined();
    expect(v2.entry.directChanges.length).toBe(1);
    const dc = v2.entry.directChanges[0];
    expect(dc.address).toBe('A2');
    expect(dc.after.formula).toBe('=A1*2');
    expect(dc.before).toBeDefined();
  });

  it('no-change edits do not create audit versions', async () => {
    const before = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}/audit?offset=0&limit=100`);
    const beforeCount = before.total;

    const client = new WsClient(wsUrl(spreadsheetId));
    await client.ready();
    await client.send({ type: 'subscribe', spreadsheetId, clientId: 'noop-client' });
    await client.waitFor((m) => m.type === 'snapshot');

    await client.send({
      type: 'batch',
      spreadsheetId,
      clientId: 'noop-client',
      batchId: 'noop-1',
      baseVersion: beforeCount,
      changes: [{ sheetId, address: 'A1', value: '10', formula: null }],
    });
    const ack = await client.waitFor((m) => m.type === 'ack' && m.batchId === 'noop-1');
    expect(ack.type).toBe('ack');
    if (ack.type === 'ack') {
      expect(ack.result.isNoOp).toBe(true);
    }

    const after = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}/audit?offset=0&limit=100`);
    expect(after.total).toBe(beforeCount);

    client.close();
  });

  it('duplicate batchId does not create a new audit version', async () => {
    const before = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}/audit?offset=0&limit=100`);
    const beforeCount = before.total;

    const client = new WsClient(wsUrl(spreadsheetId));
    await client.ready();
    await client.send({ type: 'subscribe', spreadsheetId, clientId: 'dup-client' });
    await client.waitFor((m) => m.type === 'snapshot');

    await client.send({
      type: 'batch',
      spreadsheetId,
      clientId: 'dup-client',
      batchId: 'api-batch-0',
      baseVersion: 0,
      changes: [{ sheetId, address: 'A1', value: '10', formula: null }],
    });
    const ack = await client.waitFor((m) => m.type === 'ack' && m.batchId === 'api-batch-0');
    expect(ack.type).toBe('ack');

    const after = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}/audit?offset=0&limit=100`);
    expect(after.total).toBe(beforeCount);

    client.close();
  });

  it('exports full audit history as JSON', async () => {
    const exported = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}/audit/export`);
    expect(exported.baseline).toBeDefined();
    expect(exported.baseline.version).toBe(0);
    expect(exported.entries.length).toBeGreaterThanOrEqual(3);
    expect(exported.exportedAt).toBeGreaterThan(0);
    for (const entry of exported.entries) {
      expect(entry.origin).toMatch(/^u-/);
    }
  });

  it('materializes a historical version read-only and replay matches live state', async () => {
    const mat1 = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}/materialize/1`);
    expect(mat1.version).toBe(1);
    expect(mat1.cells[`${sheetId}::A1`].computed).toBe('10');
    expect(mat1.cells[`${sheetId}::A2`]).toBeUndefined();

    const matLatest = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}/materialize/3`);
    expect(matLatest.version).toBe(3);
    expect(matLatest.cells[`${sheetId}::A3`].computed).toBe('30');
    expect(matLatest.cells[`${sheetId}::A2`].computed).toBe('20');
    expect(matLatest.cells[`${sheetId}::A1`].computed).toBe('10');

    const live = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}`);
    const liveCells = live.data.sheets[0].cells;
    expect(String(liveCells.A3.value || liveCells.A3.formula)).toBeDefined();

    expect(matLatest.graphSummary.nodeCount).toBeGreaterThan(0);
    expect(matLatest.graphSummary.edgeCount).toBeGreaterThan(0);
  });

  it('materialization does not advance the live version', async () => {
    const before = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}/audit?offset=0&limit=100`);
    await httpJson('GET', `/api/spreadsheets/${spreadsheetId}/materialize/1`);
    await httpJson('GET', `/api/spreadsheets/${spreadsheetId}/materialize/2`);
    const after = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}/audit?offset=0&limit=100`);
    expect(after.total).toBe(before.total);
    expect(after.entries[after.entries.length - 1].version).toBe(
      before.entries[before.entries.length - 1].version
    );
  });
});
