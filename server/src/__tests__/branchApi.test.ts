import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import http from 'http';
import path from 'path';
import os from 'os';
import fs from 'fs';
import { bootstrap } from '../index';

const TMP_DB = path.join(os.tmpdir(), `branch-api-test-${Date.now()}.db`);

let baseUrl: string;
let server: http.Server;
let spreadsheetId = '';
let sheetId = 'sheet1';
let cleanupInterval: NodeJS.Timeout;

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

describe('Branch HTTP API', () => {
  beforeAll(async () => {
    if (fs.existsSync(TMP_DB)) fs.unlinkSync(TMP_DB);
    const instance = bootstrap({ port: 0, dbPath: TMP_DB });
    server = instance.server;
    cleanupInterval = instance.cleanupInterval;
    await new Promise<void>((r) => server.once('listening', r));
    const addr = server.address();
    if (typeof addr !== 'object' || !addr) throw new Error('no addr');
    baseUrl = `http://127.0.0.1:${addr.port}`;

    const created = await httpJson('POST', '/api/spreadsheets', { name: 'Branch Test' });
    spreadsheetId = created.id;
    sheetId = created.data.sheets[0].id;
  }, 30000);

  afterAll(() => {
    server.close();
    clearInterval(cleanupInterval);
    if (fs.existsSync(TMP_DB)) { try { fs.unlinkSync(TMP_DB); } catch { /* ignore */ } }
  });

  it('creates a branch via HTTP POST', async () => {
    const res = await httpJson('POST', `/api/spreadsheets/${spreadsheetId}/branches`, {
      name: 'scenario-1',
      baseVersion: 0,
    });
    expect(res.id).toBeDefined();
    expect(res.name).toBe('scenario-1');
    expect(res.baseVersion).toBe(0);
    expect(res.version).toBe(0);
  });

  it('lists branches via HTTP GET', async () => {
    await httpJson('POST', `/api/spreadsheets/${spreadsheetId}/branches`, {
      name: 'scenario-list',
      baseVersion: 0,
    });
    const res = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}/branches`);
    expect(res.branches.length).toBeGreaterThanOrEqual(2);
    expect(res.mainHash).toMatch(/^h-[0-9a-f]{8}$/);
  });

  it('gets branch detail with cells', async () => {
    const created = await httpJson('POST', `/api/spreadsheets/${spreadsheetId}/branches`, {
      name: 'detail-test',
      baseVersion: 0,
    });
    const detail = await httpJson(
      'GET',
      `/api/spreadsheets/${spreadsheetId}/branches/${created.id}`
    );
    expect(detail.id).toBe(created.id);
    expect(detail.cells).toBeDefined();
    expect(detail.graphSummary).toBeDefined();
  });

  it('applies batch to branch and verifies isolation from main', async () => {
    const created = await httpJson('POST', `/api/spreadsheets/${spreadsheetId}/branches`, {
      name: 'isolation-test',
      baseVersion: 0,
    });

    const batchRes = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${created.id}/batch`,
      {
        changes: [{ sheetId, address: 'B1', value: '999', formula: null }],
      }
    );
    expect(batchRes.version).toBeGreaterThanOrEqual(1);
    expect(batchRes.isNoOp).toBe(false);

    const detail = await httpJson(
      'GET',
      `/api/spreadsheets/${spreadsheetId}/branches/${created.id}`
    );
    expect(detail.cells[`${sheetId}::B1`].value).toBe('999');

    const mainRes = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}`);
    const mainCells = mainRes.data.sheets[0].cells;
    expect(mainCells['B1']).toBeUndefined();
  });

  it('compares branch with mainline', async () => {
    const created = await httpJson('POST', `/api/spreadsheets/${spreadsheetId}/branches`, {
      name: 'compare-test',
      baseVersion: 0,
    });

    await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${created.id}/batch`,
      {
        changes: [{ sheetId, address: 'C1', value: 'compare-me', formula: null }],
      }
    );

    const diff = await httpJson(
      'GET',
      `/api/spreadsheets/${spreadsheetId}/branches/${created.id}/compare`
    );
    expect(diff.branchOnly).toContain(`${sheetId}::C1`);
    expect(diff.conflicts).toHaveLength(0);
  });

  it('auto-merges non-conflicting branch', async () => {
    const created = await httpJson('POST', `/api/spreadsheets/${spreadsheetId}/branches`, {
      name: 'merge-test',
      baseVersion: 0,
    });

    await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${created.id}/batch`,
      {
        changes: [
          { sheetId, address: 'D1', value: 'merged-data', formula: null },
          { sheetId, address: 'D2', value: '', formula: '=D1&"-suffix"' },
        ],
      }
    );

    const mergeRes = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${created.id}/merge`,
      {}
    );
    expect(mergeRes.success).toBe(true);
    expect(mergeRes.conflicts).toHaveLength(0);
    expect(mergeRes.alreadyMerged).toBe(false);
    expect(mergeRes.mergedVersion).toBeGreaterThan(0);

    const mainRes = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}`);
    expect(mainRes.data.sheets[0].cells['D1'].value).toBe('merged-data');
    expect(mainRes.data.sheets[0].cells['D2'].formula).toBe('=D1&"-suffix"');
  });

  it('detects conflicts on same-cell divergence without silent overwrite', async () => {
    const created = await httpJson('POST', `/api/spreadsheets/${spreadsheetId}/branches`, {
      name: 'conflict-branch',
      baseVersion: 0,
    });

    await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${created.id}/batch`,
      {
        changes: [
          { sheetId, address: 'E1', value: 'branch-value', formula: null },
        ],
      }
    );

    const firstMerge = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${created.id}/merge`,
      {}
    );
    expect(firstMerge.success).toBe(true);

    const branch2 = await httpJson('POST', `/api/spreadsheets/${spreadsheetId}/branches`, {
      name: 'conflict-branch-2',
      baseVersion: 0,
    });

    await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${branch2.id}/batch`,
      {
        changes: [
          { sheetId, address: 'E1', value: 'branch2-different', formula: null },
        ],
      }
    );

    const conflictRes = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${branch2.id}/merge`,
      {}
    );
    expect(conflictRes.success).toBe(false);
    expect(conflictRes.conflicts.length).toBeGreaterThan(0);
    expect(conflictRes.conflicts[0].address).toBe('E1');
    expect(conflictRes.conflicts[0].branch.value).toBe('branch2-different');
    expect(conflictRes.conflicts[0].main.value).toBe('branch-value');

    const mainRes = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}`);
    expect(mainRes.data.sheets[0].cells['E1'].value).toBe('branch-value');
  });

  it('prevents duplicate merges', async () => {
    const created = await httpJson('POST', `/api/spreadsheets/${spreadsheetId}/branches`, {
      name: 'dup-merge-test',
      baseVersion: 0,
    });

    await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${created.id}/batch`,
      {
        changes: [{ sheetId, address: 'F1', value: 'no-dup', formula: null }],
      }
    );

    const first = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${created.id}/merge`,
      {}
    );
    expect(first.success).toBe(true);
    expect(first.alreadyMerged).toBe(false);

    const second = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${created.id}/merge`,
      {}
    );
    expect(second.success).toBe(false);
    expect(second.alreadyMerged).toBe(true);
  });

  it('resolves conflicts via resolve endpoint', async () => {
    const created = await httpJson('POST', `/api/spreadsheets/${spreadsheetId}/branches`, {
      name: 'resolve-branch',
      baseVersion: 0,
    });

    await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${created.id}/batch`,
      {
        changes: [{ sheetId, address: 'G1', value: 'branch-g1', formula: null }],
      }
    );
    await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${created.id}/merge`,
      {}
    );

    const branch2 = await httpJson('POST', `/api/spreadsheets/${spreadsheetId}/branches`, {
      name: 'resolve-branch-2',
      baseVersion: 0,
    });

    await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${branch2.id}/batch`,
      {
        changes: [{ sheetId, address: 'G1', value: 'resolved-g1', formula: null }],
      }
    );

    const key = `${sheetId}::G1`;
    const res = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${branch2.id}/resolve`,
      {
        resolutions: {
          [key]: { value: 'resolved-g1', formula: null },
        },
      }
    );
    expect(res.success).toBe(true);

    const mainRes = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}`);
    expect(mainRes.data.sheets[0].cells['G1'].value).toBe('resolved-g1');
  });

  it('deletes a branch', async () => {
    const created = await httpJson('POST', `/api/spreadsheets/${spreadsheetId}/branches`, {
      name: 'delete-test',
      baseVersion: 0,
    });

    const delRes = await httpJson(
      'DELETE',
      `/api/spreadsheets/${spreadsheetId}/branches/${created.id}`
    );
    expect(delRes.deleted).toBe(true);

    const list = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}/branches`);
    const found = list.branches.find((b: any) => b.id === created.id);
    expect(found).toBeUndefined();
  });
});

describe('Branch server restart persistence', () => {
  const RESTART_DB = path.join(os.tmpdir(), `branch-restart-${Date.now()}.db`);
  let srv: http.Server;
  let url: string;
  let sid = '';
  let shId = 'sheet1';
  let bid = '';
  let hashBefore = '';
  let ci: NodeJS.Timeout;
  let dbInstance: any;

  async function startSrv(dbPath: string) {
    if (srv) {
      srv.close();
      clearInterval(ci);
      if (dbInstance) {
        try { dbInstance.close(); } catch { /* ignore */ }
      }
      await new Promise((r) => setTimeout(r, 150));
    }
    const instance = bootstrap({ port: 0, dbPath });
    srv = instance.server;
    ci = instance.cleanupInterval;
    dbInstance = instance.db;
    await new Promise<void>((r) => srv.once('listening', r));
    const addr = srv.address();
    if (typeof addr !== 'object' || !addr) throw new Error('no addr');
    url = `http://127.0.0.1:${addr.port}`;
  }

  function api(method: string, p: string, body?: unknown) {
    return new Promise<any>((resolve, reject) => {
      const u = new URL(p, url);
      const req = http.request(
        {
          method,
          hostname: u.hostname,
          port: u.port,
          path: u.pathname + u.search,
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

  afterAll(() => {
    if (srv) {
      srv.close();
      clearInterval(ci);
    }
    if (dbInstance) {
      try { dbInstance.close(); } catch { /* ignore */ }
    }
    if (fs.existsSync(RESTART_DB)) { try { fs.unlinkSync(RESTART_DB); } catch { /* ignore */ } }
  });

  it('creates branch and persists before restart', async () => {
    if (fs.existsSync(RESTART_DB)) fs.unlinkSync(RESTART_DB);
    await startSrv(RESTART_DB);

    const created = await api('POST', '/api/spreadsheets', { name: 'Restart' });
    sid = created.id;
    shId = created.data.sheets[0].id;

    const branch = await api('POST', `/api/spreadsheets/${sid}/branches`, {
      name: 'persisted',
      baseVersion: 0,
    });
    bid = branch.id;

    await api('POST', `/api/spreadsheets/${sid}/branches/${bid}/batch`, {
      changes: [
        { sheetId: shId, address: 'A1', value: '100', formula: null },
        { sheetId: shId, address: 'A2', value: '', formula: '=A1*2' },
        { sheetId: shId, address: 'A3', value: '', formula: '=A1+A2' },
      ],
    });

    const detail = await api('GET', `/api/spreadsheets/${sid}/branches/${bid}`);
    hashBefore = detail.contentHash;
    expect(detail.cells[`${shId}::A2`].computed).toBe('200');
    expect(detail.cells[`${shId}::A3`].computed).toBe('300');
  }, 30000);

  it('restores branches after server restart with identical hash', async () => {
    await startSrv(RESTART_DB);

    const list = await api('GET', `/api/spreadsheets/${sid}/branches`);
    const found = list.branches.find((b: any) => b.id === bid);
    expect(found).toBeDefined();
    expect(found.name).toBe('persisted');
    expect(found.contentHash).toBe(hashBefore);

    const detail = await api('GET', `/api/spreadsheets/${sid}/branches/${bid}`);
    expect(detail.cells[`${shId}::A1`].value).toBe('100');
    expect(detail.cells[`${shId}::A2`].computed).toBe('200');
    expect(detail.cells[`${shId}::A3`].computed).toBe('300');
    expect(detail.contentHash).toBe(hashBefore);
    expect(detail.audit.length).toBeGreaterThan(0);
  }, 30000);

  it('restored branch can be edited and merged after restart', async () => {
    await api('POST', `/api/spreadsheets/${sid}/branches/${bid}/batch`, {
      changes: [{ sheetId: shId, address: 'B1', value: 'after-restart', formula: null }],
    });

    const mergeRes = await api('POST', `/api/spreadsheets/${sid}/branches/${bid}/merge`, {});
    expect(mergeRes.success).toBe(true);
    expect(mergeRes.conflicts).toHaveLength(0);

    const mainRes = await api('GET', `/api/spreadsheets/${sid}`);
    expect(mainRes.data.sheets[0].cells['A1'].value).toBe('100');
    expect(mainRes.data.sheets[0].cells['B1'].value).toBe('after-restart');
    expect(mainRes.data.sheets[0].cells['A2'].formula).toBe('=A1*2');
  }, 30000);
});

describe('Branch cross-sheet dependency via API', () => {
  const CS_DB = path.join(os.tmpdir(), `branch-crosssheet-${Date.now()}.db`);
  let srv: http.Server;
  let url: string;
  let ci: NodeJS.Timeout;

  beforeAll(async () => {
    if (fs.existsSync(CS_DB)) fs.unlinkSync(CS_DB);
    const instance = bootstrap({ port: 0, dbPath: CS_DB });
    srv = instance.server;
    ci = instance.cleanupInterval;
    await new Promise<void>((r) => srv.once('listening', r));
    const addr = srv.address();
    if (typeof addr !== 'object' || !addr) throw new Error('no addr');
    url = `http://127.0.0.1:${addr.port}`;
  }, 30000);

  afterAll(() => {
    srv.close();
    clearInterval(ci);
    if (fs.existsSync(CS_DB)) { try { fs.unlinkSync(CS_DB); } catch { /* ignore */ } }
  });

  function api(method: string, p: string, body?: unknown) {
    return new Promise<any>((resolve, reject) => {
      const u = new URL(p, url);
      const req = http.request(
        {
          method,
          hostname: u.hostname,
          port: u.port,
          path: u.pathname + u.search,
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

  it('handles cross-sheet formulas in branch and merges them correctly', async () => {
    const created = await api('POST', '/api/spreadsheets', { name: 'CrossSheet' });
    const sid = created.id;
    const sheets = created.data.sheets;

    const s1 = sheets[0].id;
    let s2 = s1;

    const secondSheet = await api('PUT', `/api/spreadsheets/${sid}`, {
      data: {
        sheets: [
          sheets[0],
          {
            id: 'sheet2-id',
            name: 'Sheet2',
            index: 1,
            cells: {},
            formats: {},
            mergedCells: [],
            columnWidths: {},
            rowHeights: {},
            frozenRows: 0,
            frozenCols: 0,
            charts: [],
          },
        ],
      },
    });
    s2 = secondSheet.data.sheets[1].id;

    const branch = await api('POST', `/api/spreadsheets/${sid}/branches`, {
      name: 'cross-sheet-branch',
      baseVersion: 0,
    });

    await api('POST', `/api/spreadsheets/${sid}/branches/${branch.id}/batch`, {
      changes: [
        { sheetId: s1, address: 'A1', value: '50', formula: null },
        { sheetId: s2, address: 'A1', value: '', formula: '=Sheet1!A1+100' },
        { sheetId: s2, address: 'B1', value: '', formula: '=Sheet1!A1*2' },
      ],
    });

    const detail = await api('GET', `/api/spreadsheets/${sid}/branches/${branch.id}`);
    expect(detail.cells[`${s2}::A1`].computed).toBe('150');
    expect(detail.cells[`${s2}::B1`].computed).toBe('100');

    const mergeRes = await api('POST', `/api/spreadsheets/${sid}/branches/${branch.id}/merge`, {});
    expect(mergeRes.success).toBe(true);

    const mainRes = await api('GET', `/api/spreadsheets/${sid}`);
    const s1Cells = mainRes.data.sheets.find((s: any) => s.id === s1).cells;
    const s2Cells = mainRes.data.sheets.find((s: any) => s.id === s2).cells;
    expect(s1Cells['A1'].value).toBe('50');
    expect(s2Cells['A1'].formula).toBe('=Sheet1!A1+100');
    expect(s2Cells['B1'].formula).toBe('=Sheet1!A1*2');
  }, 30000);
});
