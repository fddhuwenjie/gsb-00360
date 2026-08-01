import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import http from 'http';
import path from 'path';
import os from 'os';
import fs from 'fs';
import { bootstrap } from '../index';

const TMP_DB = path.join(os.tmpdir(), `approval-api-test-${Date.now()}.db`);

let baseUrl: string;
let server: http.Server;
let spreadsheetId = '';
let sheetId = 'sheet1';
let cleanupInterval: NodeJS.Timeout;
let dbInstance: any;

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

async function getCurrentVersion(): Promise<number> {
  const page = await httpJson(
    'GET',
    `/api/spreadsheets/${spreadsheetId}/audit?offset=0&limit=1&desc=true`
  );
  if (page.entries && page.entries.length > 0) return page.entries[0].version;
  return 0;
}

describe('Approval HTTP API', () => {
  beforeAll(async () => {
    if (fs.existsSync(TMP_DB)) fs.unlinkSync(TMP_DB);
    const instance = bootstrap({ port: 0, dbPath: TMP_DB });
    server = instance.server;
    cleanupInterval = instance.cleanupInterval;
    dbInstance = instance.db;
    await new Promise<void>((r) => server.once('listening', r));
    const addr = server.address();
    if (typeof addr !== 'object' || !addr) throw new Error('no addr');
    baseUrl = `http://127.0.0.1:${addr.port}`;

    const created = await httpJson('POST', '/api/spreadsheets', { name: 'Approval Test' });
    spreadsheetId = created.id;
    sheetId = created.data.sheets[0].id;
  }, 30000);

  afterAll(() => {
    server.close();
    clearInterval(cleanupInterval);
    if (dbInstance) { try { dbInstance.close(); } catch { /* ignore */ } }
    if (fs.existsSync(TMP_DB)) { try { fs.unlinkSync(TMP_DB); } catch { /* ignore */ } }
  });

  it('creates and lists protected ranges', async () => {
    const range = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/protected-ranges`,
      { sheetId, startRow: 0, startCol: 0, endRow: 10, endCol: 5, description: 'Formulas' }
    );
    expect(range.id).toBeDefined();
    expect(range.sheetId).toBe(sheetId);

    const list = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}/protected-ranges`);
    expect(list.ranges.length).toBeGreaterThanOrEqual(1);
  });

  it('creates a proposal and returns impact analysis', async () => {
    const branch = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches`,
      { name: 'approval-branch-1', baseVersion: 0 }
    );

    await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${branch.id}/batch`,
      {
        changes: [
          { sheetId, address: 'A1', value: '100', formula: null },
          { sheetId, address: 'A2', value: '', formula: '=A1*2' },
        ],
      }
    );

    const proposal = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/proposals`,
      {
        branchId: branch.id,
        proposer: 'alice',
        title: 'Update formulas',
        changes: [
          { sheetId, address: 'A1', value: '100', formula: null },
          { sheetId, address: 'A2', value: '', formula: '=A1*2' },
        ],
      }
    );

    expect(proposal.id).toBeDefined();
    expect(proposal.status).toBe('pending');
    expect(proposal.impact.changedCells.length).toBeGreaterThanOrEqual(2);
    expect(proposal.impact.affectedNodes.length).toBeGreaterThan(0);
    expect(proposal.touchedProtectedRanges.length).toBeGreaterThan(0);
  });

  it('approves a proposal and produces a new mainline version', async () => {
    const baseVersion = await getCurrentVersion();
    const branch = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches`,
      { name: 'approval-merge', baseVersion }
    );

    await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${branch.id}/batch`,
      {
        changes: [{ sheetId, address: 'B1', value: 'approved-val', formula: null }],
      }
    );

    const proposal = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/proposals`,
      {
        branchId: branch.id,
        proposer: 'bob',
        title: 'Add B1',
        changes: [{ sheetId, address: 'B1', value: 'approved-val', formula: null }],
      }
    );

    const mainBefore = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}`);
    const versionBefore = Object.keys(mainBefore.data.sheets[0].cells).length;

    const result = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/proposals/${proposal.id}/approve`,
      { approver: 'reviewer-1' }
    );

    expect(result.ok).toBe(true);
    expect(result.status).toBe('approved');
    expect(result.mergeResult).toBeDefined();
    expect(result.mergeResult.mergedVersion).toBeGreaterThan(0);

    const mainAfter = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}`);
    expect(mainAfter.data.sheets[0].cells['B1'].value).toBe('approved-val');
  });

  it('rejects a proposal without changing mainline', async () => {
    const baseVersion = await getCurrentVersion();
    const branch = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches`,
      { name: 'reject-branch', baseVersion }
    );

    await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${branch.id}/batch`,
      {
        changes: [{ sheetId, address: 'C1', value: 'rejected', formula: null }],
      }
    );

    const proposal = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/proposals`,
      {
        branchId: branch.id,
        proposer: 'carol',
        title: 'Should be rejected',
        changes: [{ sheetId, address: 'C1', value: 'rejected', formula: null }],
      }
    );

    const rejected = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/proposals/${proposal.id}/reject`,
      { rejecter: 'reviewer-2', reason: 'Not needed' }
    );

    expect(rejected.status).toBe('rejected');
    expect(rejected.rejectionReason).toBe('Not needed');

    const main = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}`);
    expect(main.data.sheets[0].cells['C1']).toBeUndefined();
  });

  it('requires two approvals for quorum; first does not merge', async () => {
    const baseVersion = await getCurrentVersion();
    const branch = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches`,
      { name: 'quorum-branch', baseVersion }
    );

    await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${branch.id}/batch`,
      {
        changes: [{ sheetId, address: 'D1', value: 'quorum', formula: null }],
      }
    );

    const proposal = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/proposals`,
      {
        branchId: branch.id,
        proposer: 'dave',
        title: 'Needs two',
        requiredApprovals: 2,
        changes: [{ sheetId, address: 'D1', value: 'quorum', formula: null }],
      }
    );

    const first = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/proposals/${proposal.id}/approve`,
      { approver: 'reviewer-1' }
    );
    expect(first.status).toBe('pending');
    expect(first.mergeResult).toBeUndefined();

    let main = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}`);
    expect(main.data.sheets[0].cells['D1']).toBeUndefined();

    const second = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/proposals/${proposal.id}/approve`,
      { approver: 'reviewer-2' }
    );
    expect(second.ok).toBe(true);
    expect(second.status).toBe('approved');
    expect(second.mergeResult).toBeDefined();
    main = await httpJson('GET', `/api/spreadsheets/${spreadsheetId}`);
    expect(main.data.sheets[0].cells['D1']?.value).toBe('quorum');
  });

  it('duplicate approval by same person does not double-count', async () => {
    const baseVersion = await getCurrentVersion();
    const branch = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches`,
      { name: 'dup-approval', baseVersion }
    );

    await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${branch.id}/batch`,
      {
        changes: [{ sheetId, address: 'E1', value: 'dup', formula: null }],
      }
    );

    const proposal = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/proposals`,
      {
        branchId: branch.id,
        proposer: 'eve',
        title: 'Dup approval',
        requiredApprovals: 2,
        changes: [{ sheetId, address: 'E1', value: 'dup', formula: null }],
      }
    );

    await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/proposals/${proposal.id}/approve`,
      { approver: 'reviewer-1' }
    );
    await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/proposals/${proposal.id}/approve`,
      { approver: 'reviewer-1' }
    );

    const detail = await httpJson(
      'GET',
      `/api/spreadsheets/${spreadsheetId}/proposals/${proposal.id}`
    );
    expect(detail.approvals.length).toBe(1);
    expect(detail.status).toBe('pending');
  });

  it('marks proposal stale when mainline advances during pending', async () => {
    const baseVersion = await getCurrentVersion();
    const branch = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches`,
      { name: 'stale-branch', baseVersion }
    );

    await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${branch.id}/batch`,
      {
        changes: [{ sheetId, address: 'F1', value: 'stale', formula: null }],
      }
    );

    const proposal = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/proposals`,
      {
        branchId: branch.id,
        proposer: 'frank',
        title: 'Goes stale',
        changes: [{ sheetId, address: 'F1', value: 'stale', formula: null }],
      }
    );

    const advanceBranch = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches`,
      { name: 'advance-main', baseVersion }
    );
    await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${advanceBranch.id}/batch`,
      { changes: [{ sheetId, address: 'Z1', value: 'advance', formula: null }] }
    );
    await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${advanceBranch.id}/merge`,
      {}
    );

    const result = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/proposals/${proposal.id}/approve`,
      { approver: 'reviewer-1' }
    );
    expect(result.status).toBe('stale');
    expect(result.ok).toBe(false);
  });

  it('withdraws a pending proposal', async () => {
    const baseVersion = await getCurrentVersion();
    const branch = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches`,
      { name: 'withdraw-branch', baseVersion }
    );

    await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/branches/${branch.id}/batch`,
      {
        changes: [{ sheetId, address: 'C5', value: 'withdraw', formula: null }],
      }
    );

    const proposal = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/proposals`,
      {
        branchId: branch.id,
        proposer: 'grace',
        title: 'Withdraw me',
        changes: [{ sheetId, address: 'C5', value: 'withdraw', formula: null }],
      }
    );

    const withdrawn = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/proposals/${proposal.id}/withdraw`,
      {}
    );
    expect(withdrawn.status).toBe('withdrawn');

    const approvalAttempt = await httpJson(
      'POST',
      `/api/spreadsheets/${spreadsheetId}/proposals/${proposal.id}/approve`,
      { approver: 'reviewer-1' }
    );
    expect(approvalAttempt.ok).toBe(false);
    expect(approvalAttempt.status).toBe('withdrawn');
  });
});

describe('Approval server restart persistence', () => {
  const RESTART_DB = path.join(os.tmpdir(), `approval-restart-${Date.now()}.db`);
  let srv: http.Server;
  let url: string;
  let ci: NodeJS.Timeout;
  let dbInst: any;
  let sid = '';
  let shId = 'sheet1';
  let proposalId = '';
  let protectedRangeId = '';

  async function startSrv(dbPath: string) {
    if (srv) {
      srv.close();
      clearInterval(ci);
      if (dbInst) { try { dbInst.close(); } catch { /* ignore */ } }
      await new Promise((r) => setTimeout(r, 150));
    }
    const instance = bootstrap({ port: 0, dbPath });
    srv = instance.server;
    ci = instance.cleanupInterval;
    dbInst = instance.db;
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
    if (dbInst) { try { dbInst.close(); } catch { /* ignore */ } }
    if (fs.existsSync(RESTART_DB)) { try { fs.unlinkSync(RESTART_DB); } catch { /* ignore */ } }
  });

  it('creates protected range, branch, and pending proposal before restart', async () => {
    if (fs.existsSync(RESTART_DB)) fs.unlinkSync(RESTART_DB);
    await startSrv(RESTART_DB);

    const created = await api('POST', '/api/spreadsheets', { name: 'Restart Approval' });
    sid = created.id;
    shId = created.data.sheets[0].id;

    const range = await api('POST', `/api/spreadsheets/${sid}/protected-ranges`, {
      sheetId: shId, startRow: 0, startCol: 0, endRow: 20, endCol: 10,
    });
    protectedRangeId = range.id;

    const branch = await api('POST', `/api/spreadsheets/${sid}/branches`, {
      name: 'restart-branch', baseVersion: 0,
    });

    await api('POST', `/api/spreadsheets/${sid}/branches/${branch.id}/batch`, {
      changes: [{ sheetId: shId, address: 'A1', value: '42', formula: null }],
    });

    const proposal = await api('POST', `/api/spreadsheets/${sid}/proposals`, {
      branchId: branch.id,
      proposer: 'restart-user',
      title: 'Persisted proposal',
      requiredApprovals: 2,
      changes: [{ sheetId: shId, address: 'A1', value: '42', formula: null }],
    });
    proposalId = proposal.id;

    await api('POST', `/api/spreadsheets/${sid}/proposals/${proposalId}/approve`, {
      approver: 'reviewer-1',
    });

    const detail = await api('GET', `/api/spreadsheets/${sid}/proposals/${proposalId}`);
    expect(detail.status).toBe('pending');
    expect(detail.approvals.length).toBe(1);
  }, 30000);

  it('restores protected ranges and pending proposals after restart', async () => {
    await startSrv(RESTART_DB);

    const ranges = await api('GET', `/api/spreadsheets/${sid}/protected-ranges`);
    expect(ranges.ranges.length).toBeGreaterThanOrEqual(1);
    expect(ranges.ranges[0].id).toBe(protectedRangeId);

    const detail = await api('GET', `/api/spreadsheets/${sid}/proposals/${proposalId}`);
    expect(detail.status).toBe('pending');
    expect(detail.approvals.length).toBe(1);
    expect(detail.requiredApprovals).toBe(2);
    expect(detail.impact.changedCells[0].after?.value).toBe('42');
    expect(detail.touchedProtectedRanges).toContain(protectedRangeId);
  }, 30000);

  it('can approve restored proposal after restart and all clients see consistent result', async () => {
    const result = await api(
      'POST',
      `/api/spreadsheets/${sid}/proposals/${proposalId}/approve`,
      { approver: 'reviewer-2' }
    );
    expect(result.ok).toBe(true);
    expect(result.status).toBe('approved');
    expect(result.mergeResult).toBeDefined();

    const main = await api('GET', `/api/spreadsheets/${sid}`);
    expect(main.data.sheets[0].cells['A1'].value).toBe('42');

    const proposal = await api('GET', `/api/spreadsheets/${sid}/proposals/${proposalId}`);
    expect(proposal.status).toBe('approved');
    expect(proposal.approvals.length).toBe(2);
    expect(proposal.resolvedVersion).toBeGreaterThan(0);
  }, 30000);
});
