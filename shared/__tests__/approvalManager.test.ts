import { describe, it, expect } from 'vitest';
import {
  CalcEngine,
  BranchManager,
  ApprovalManager,
  isCellInRange,
  makeKey,
  type SheetInfo,
  type CellChange,
} from '../src';

const sheets: SheetInfo[] = [
  { id: 's1', name: 'Sheet1' },
  { id: 's2', name: 'Sheet2' },
];

function setupMainEngine(): CalcEngine {
  const e = new CalcEngine(sheets);
  e.applyBatch([
    { sheetId: 's1', address: 'A1', value: '10', formula: null },
    { sheetId: 's1', address: 'A2', value: '20', formula: null },
    { sheetId: 's1', address: 'A3', value: '', formula: '=A1+A2' },
    { sheetId: 's1', address: 'B1', value: '', formula: '=A1*2' },
  ], { now: 1000 });
  e.version = 0;
  e.auditHistory.reset();
  e.auditHistory.setBaseline(e.cells, e.sheets, e.graph, 1000);
  return e;
}

function recordVersion(engine: CalcEngine, changes: CellChange[], batchId: string, now?: number) {
  const result = engine.applyBatch(changes, { now });
  engine.auditHistory.record({
    version: result.version,
    batchId,
    origin: 'test',
    changes: result.changes,
    results: result.results,
    result: {
      recalculatedKeys: result.recalculatedKeys,
      recalculationOrder: result.recalculationOrder,
      affectedCount: result.affectedCount,
      cyclePaths: result.cyclePaths,
      beforeStates: result.beforeStates,
      afterStates: result.afterStates,
      directChangeKeys: result.directChangeKeys,
      volatileNow: result.volatileNow,
      graphSummary: result.graphSummary,
    },
  });
  return result;
}

describe('ApprovalManager - protected ranges', () => {
  it('isCellInRange matches whole-sheet range when no bounds', () => {
    const range = { id: 'r1', sheetId: 's1' };
    expect(isCellInRange('s1', 'A1', range)).toBe(true);
    expect(isCellInRange('s1', 'Z999', range)).toBe(true);
    expect(isCellInRange('s2', 'A1', range)).toBe(false);
  });

  it('isCellInRange matches bounded range', () => {
    const range = {
      id: 'r1',
      sheetId: 's1',
      startRow: 0,
      startCol: 0,
      endRow: 2,
      endCol: 1,
    };
    expect(isCellInRange('s1', 'A1', range)).toBe(true);
    expect(isCellInRange('s1', 'B3', range)).toBe(true);
    expect(isCellInRange('s1', 'C1', range)).toBe(false);
    expect(isCellInRange('s1', 'A4', range)).toBe(false);
  });

  it('adds and removes protected ranges', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const am = new ApprovalManager(main, main.auditHistory, bm);

    const r = am.addProtectedRange({ sheetId: 's1', description: 'all formulas' });
    expect(am.getProtectedRanges()).toHaveLength(1);
    expect(am.isProtected('s1', 'A3')).toBe(true);
    expect(am.isProtected('s2', 'A1')).toBe(false);

    am.removeProtectedRange(r.id);
    expect(am.getProtectedRanges()).toHaveLength(0);
    expect(am.isProtected('s1', 'A3')).toBe(false);
  });

  it('findProtectedChanges filters only protected cells', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const am = new ApprovalManager(main, main.auditHistory, bm);
    am.addProtectedRange({
      id: 'r1',
      sheetId: 's1',
      startRow: 0,
      startCol: 0,
      endRow: 0,
      endCol: 0,
    });

    const protectedChanges = am.findProtectedChanges([
      { sheetId: 's1', address: 'A1', value: '99', formula: null },
      { sheetId: 's1', address: 'D1', value: 'unprotected', formula: null },
    ]);
    expect(protectedChanges).toHaveLength(1);
    expect(protectedChanges[0].address).toBe('A1');
  });
});

describe('ApprovalManager - proposal creation and impact', () => {
  it('creates a proposal with impact analysis', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const am = new ApprovalManager(main, main.auditHistory, bm);
    am.addProtectedRange({ id: 'r1', sheetId: 's1', startRow: 0, startCol: 0, endRow: 10, endCol: 5 });

    const branch = bm.createBranch('feature', 0, { id: 'b1' });
    branch.applyBatch([
      { sheetId: 's1', address: 'A1', value: '100', formula: null },
    ]);

    const proposal = am.createProposal({
      branchId: 'b1',
      proposer: 'alice',
      title: 'Update A1',
      changes: [{ sheetId: 's1', address: 'A1', value: '100', formula: null }],
    });

    expect(proposal.status).toBe('pending');
    expect(proposal.baseVersion).toBe(0);
    expect(proposal.proposer).toMatch(/^u-[0-9a-f]{8}$/);
    expect(proposal.impact.changedCells).toHaveLength(1);
    expect(proposal.impact.affectedNodes).toContain(makeKey('s1', 'A3'));
    expect(proposal.impact.affectedNodes).toContain(makeKey('s1', 'B1'));
    expect(proposal.touchedProtectedRanges).toContain('r1');
  });

  it('rejects proposal with no protected changes', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const am = new ApprovalManager(main, main.auditHistory, bm);
    am.addProtectedRange({ id: 'r1', sheetId: 's2' });

    const branch = bm.createBranch('feature', 0, { id: 'b1' });
    branch.applyBatch([
      { sheetId: 's1', address: 'A1', value: '100', formula: null },
    ]);

    expect(() =>
      am.createProposal({
        branchId: 'b1',
        proposer: 'alice',
        title: 'No protected changes',
        changes: [{ sheetId: 's1', address: 'A1', value: '100', formula: null }],
      })
    ).toThrow();
  });

  it('detects new errors in impact analysis', () => {
    const main = new CalcEngine(sheets);
    main.applyBatch([
      { sheetId: 's1', address: 'A1', value: '10', formula: null },
      { sheetId: 's1', address: 'A2', value: '0', formula: null },
      { sheetId: 's1', address: 'A3', value: '', formula: '=A1/A2' },
    ], { now: 1000 });
    main.version = 0;
    main.auditHistory.reset();
    main.auditHistory.setBaseline(main.cells, main.sheets, main.graph, 1000);

    const bm = new BranchManager(main, main.auditHistory);
    const am = new ApprovalManager(main, main.auditHistory, bm);
    am.addProtectedRange({ id: 'r1', sheetId: 's1' });

    const branch = bm.createBranch('fix', 0, { id: 'b1' });
    branch.applyBatch([
      { sheetId: 's1', address: 'A2', value: '5', formula: null },
    ]);

    const proposal = am.createProposal({
      branchId: 'b1',
      proposer: 'bob',
      title: 'Fix div by zero',
      changes: [{ sheetId: 's1', address: 'A2', value: '5', formula: null }],
    });

    expect(proposal.impact.resolvedErrors).toContain(makeKey('s1', 'A3'));
  });
});

describe('ApprovalManager - single approver flow', () => {
  it('approves and merges producing a new version', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const am = new ApprovalManager(main, main.auditHistory, bm);
    am.addProtectedRange({ id: 'r1', sheetId: 's1', startRow: 0, startCol: 0, endRow: 10, endCol: 5 });

    const branch = bm.createBranch('feature', 0, { id: 'b1' });
    branch.applyBatch([
      { sheetId: 's1', address: 'C1', value: 'approved', formula: null },
    ]);

    const proposal = am.createProposal({
      branchId: 'b1',
      proposer: 'alice',
      title: 'Add C1',
      changes: [{ sheetId: 's1', address: 'C1', value: 'approved', formula: null }],
    });

    const versionBefore = main.version;
    const result = am.approve(proposal.id, 'reviewer-1');

    expect(result.ok).toBe(true);
    expect(result.status).toBe('approved');
    expect(result.mergeResult).toBeDefined();
    expect(result.mergeResult!.mergedVersion).toBe(versionBefore + 1);
    expect(main.getCellState('s1', 'C1')?.value).toBe('approved');
    expect(main.version).toBe(versionBefore + 1);
  });

  it('rejection prevents merge and keeps main unchanged', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const am = new ApprovalManager(main, main.auditHistory, bm);
    am.addProtectedRange({ id: 'r1', sheetId: 's1' });

    const branch = bm.createBranch('feature', 0, { id: 'b1' });
    branch.applyBatch([{ sheetId: 's1', address: 'C1', value: 'rejected', formula: null }]);

    const proposal = am.createProposal({
      branchId: 'b1',
      proposer: 'alice',
      title: 'Bad change',
      changes: [{ sheetId: 's1', address: 'C1', value: 'rejected', formula: null }],
    });

    const versionBefore = main.version;
    am.reject(proposal.id, 'reviewer-1', 'Not good');

    expect(proposal.status).toBe('rejected');
    expect(proposal.rejectionReason).toBe('Not good');
    expect(main.version).toBe(versionBefore);
    expect(main.getCellState('s1', 'C1')).toBeUndefined();
  });

  it('withdrawal by proposer prevents approval', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const am = new ApprovalManager(main, main.auditHistory, bm);
    am.addProtectedRange({ id: 'r1', sheetId: 's1' });

    const branch = bm.createBranch('feature', 0, { id: 'b1' });
    branch.applyBatch([{ sheetId: 's1', address: 'C1', value: 'withdrawn', formula: null }]);

    const proposal = am.createProposal({
      branchId: 'b1',
      proposer: 'alice',
      title: 'Withdraw me',
      changes: [{ sheetId: 's1', address: 'C1', value: 'withdrawn', formula: null }],
    });

    am.withdraw(proposal.id);
    expect(proposal.status).toBe('withdrawn');

    const result = am.approve(proposal.id, 'reviewer-1');
    expect(result.ok).toBe(false);
    expect(result.status).toBe('withdrawn');
    expect(main.getCellState('s1', 'C1')).toBeUndefined();
  });
});

describe('ApprovalManager - two concurrent approvers (quorum)', () => {
  it('requires two approvals; first does not merge, second does', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const am = new ApprovalManager(main, main.auditHistory, bm, { defaultRequiredApprovals: 2 });
    am.addProtectedRange({ id: 'r1', sheetId: 's1', startRow: 0, startCol: 0, endRow: 10, endCol: 5 });

    const branch = bm.createBranch('feature', 0, { id: 'b1' });
    branch.applyBatch([{ sheetId: 's1', address: 'C1', value: 'quorum', formula: null }]);

    const proposal = am.createProposal({
      branchId: 'b1',
      proposer: 'alice',
      title: 'Need two approvals',
      requiredApprovals: 2,
      changes: [{ sheetId: 's1', address: 'C1', value: 'quorum', formula: null }],
    });

    const versionBefore = main.version;

    const first = am.approve(proposal.id, 'reviewer-1');
    expect(first.ok).toBe(true);
    expect(first.status).toBe('pending');
    expect(first.mergeResult).toBeUndefined();
    expect(main.version).toBe(versionBefore);
    expect(proposal.approvals).toHaveLength(1);

    const second = am.approve(proposal.id, 'reviewer-2');
    expect(second.ok).toBe(true);
    expect(second.status).toBe('approved');
    expect(second.mergeResult).toBeDefined();
    expect(main.version).toBe(versionBefore + 1);
    expect(main.getCellState('s1', 'C1')?.value).toBe('quorum');
  });

  it('duplicate approval by same approver is idempotent', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const am = new ApprovalManager(main, main.auditHistory, bm, { defaultRequiredApprovals: 2 });
    am.addProtectedRange({ id: 'r1', sheetId: 's1' });

    const branch = bm.createBranch('feature', 0, { id: 'b1' });
    branch.applyBatch([{ sheetId: 's1', address: 'C1', value: 'dup', formula: null }]);

    const proposal = am.createProposal({
      branchId: 'b1',
      proposer: 'alice',
      title: 'Dup approval',
      requiredApprovals: 2,
      changes: [{ sheetId: 's1', address: 'C1', value: 'dup', formula: null }],
    });

    am.approve(proposal.id, 'reviewer-1');
    am.approve(proposal.id, 'reviewer-1');
    expect(proposal.approvals).toHaveLength(1);
    expect(proposal.status).toBe('pending');

    am.approve(proposal.id, 'reviewer-2');
    expect(proposal.approvals).toHaveLength(2);
    expect(proposal.status).toBe('approved');
  });

  it('stale approval message after approval returns deterministic state', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const am = new ApprovalManager(main, main.auditHistory, bm);
    am.addProtectedRange({ id: 'r1', sheetId: 's1' });

    const branch = bm.createBranch('feature', 0, { id: 'b1' });
    branch.applyBatch([{ sheetId: 's1', address: 'C1', value: 'late', formula: null }]);

    const proposal = am.createProposal({
      branchId: 'b1',
      proposer: 'alice',
      title: 'Late approval',
      changes: [{ sheetId: 's1', address: 'C1', value: 'late', formula: null }],
    });

    am.approve(proposal.id, 'reviewer-1');
    expect(proposal.status).toBe('approved');
    const versionAfterFirst = main.version;

    const late = am.approve(proposal.id, 'reviewer-2');
    expect(late.ok).toBe(true);
    expect(late.status).toBe('approved');
    expect(late.mergeResult).toBeUndefined();
    expect(main.version).toBe(versionAfterFirst);
  });
});

describe('ApprovalManager - mainline drift (stale detection)', () => {
  it('marks proposal stale when mainline advances during pending', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const am = new ApprovalManager(main, main.auditHistory, bm);
    am.addProtectedRange({ id: 'r1', sheetId: 's1', startRow: 0, startCol: 0, endRow: 10, endCol: 5 });

    const branch = bm.createBranch('feature', 0, { id: 'b1' });
    branch.applyBatch([{ sheetId: 's1', address: 'C1', value: 'stale', formula: null }]);

    const proposal = am.createProposal({
      branchId: 'b1',
      proposer: 'alice',
      title: 'Will go stale',
      changes: [{ sheetId: 's1', address: 'C1', value: 'stale', formula: null }],
    });

    recordVersion(
      main,
      [{ sheetId: 's1', address: 'D1', value: 'main-advanced', formula: null }],
      'main-v1',
      2000
    );

    const result = am.approve(proposal.id, 'reviewer-1');
    expect(result.ok).toBe(false);
    expect(result.status).toBe('stale');
    expect(proposal.status).toBe('stale');
    expect(main.getCellState('s1', 'C1')).toBeUndefined();
  });

  it('rebase after staleness allows approval', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const am = new ApprovalManager(main, main.auditHistory, bm);
    am.addProtectedRange({ id: 'r1', sheetId: 's1', startRow: 0, startCol: 0, endRow: 10, endCol: 5 });

    const branch = bm.createBranch('feature', 0, { id: 'b1' });
    branch.applyBatch([{ sheetId: 's1', address: 'C1', value: 'v1', formula: null }]);

    const proposal = am.createProposal({
      branchId: 'b1',
      proposer: 'alice',
      title: 'Rebase test',
      changes: [{ sheetId: 's1', address: 'C1', value: 'v1', formula: null }],
    });

    recordVersion(
      main,
      [{ sheetId: 's1', address: 'D1', value: 'main', formula: null }],
      'main-v1',
      2000
    );

    const staleResult = am.approve(proposal.id, 'reviewer-1');
    expect(staleResult.status).toBe('stale');

    const rebasedBranch = bm.createBranch('rebased', 1, { id: 'b2' });
    rebasedBranch.applyBatch([{ sheetId: 's1', address: 'C1', value: 'v2', formula: null }]);

    am.rebaseProposal(proposal.id, 'b2');
    expect(proposal.status).toBe('pending');
    expect(proposal.approvals).toHaveLength(0);
    expect(proposal.baseVersion).toBe(1);

    const approved = am.approve(proposal.id, 'reviewer-1');
    expect(approved.ok).toBe(true);
    expect(approved.status).toBe('approved');
    expect(main.getCellState('s1', 'C1')?.value).toBe('v2');
    expect(main.getCellState('s1', 'D1')?.value).toBe('main');
  });

  it('merge conflict during approval rejects proposal without silent overwrite', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const am = new ApprovalManager(main, main.auditHistory, bm);
    am.addProtectedRange({ id: 'r1', sheetId: 's1' });

    const branch = bm.createBranch('feature', 0, { id: 'b1' });
    branch.applyBatch([{ sheetId: 's1', address: 'A1', value: '999', formula: null }]);

    const proposal = am.createProposal({
      branchId: 'b1',
      proposer: 'alice',
      title: 'Conflict test',
      changes: [{ sheetId: 's1', address: 'A1', value: '999', formula: null }],
    });

    recordVersion(
      main,
      [{ sheetId: 's1', address: 'A1', value: '1', formula: null }],
      'main-v1',
      2000
    );

    const staleResult = am.approve(proposal.id, 'reviewer-1');
    expect(staleResult.status).toBe('stale');

    const branch2 = bm.createBranch('feature2', 1, { id: 'b2' });
    branch2.applyBatch([{ sheetId: 's1', address: 'A1', value: '999', formula: null }]);

    recordVersion(
      main,
      [{ sheetId: 's1', address: 'A1', value: '2', formula: null }],
      'main-v2',
      3000
    );

    am.rebaseProposal(proposal.id, 'b2');

    const result = am.approve(proposal.id, 'reviewer-1', { force: true });
    expect(result.ok).toBe(false);
    expect(result.status).toBe('rejected');
    expect(proposal.conflicts.length).toBeGreaterThan(0);
    expect(proposal.conflicts[0].address).toBe('A1');
    expect(proposal.conflicts[0].base?.value).toBe('1');
    expect(proposal.conflicts[0].branch?.value).toBe('999');
    expect(proposal.conflicts[0].main?.value).toBe('2');
    expect(main.getCellState('s1', 'A1')?.value).toBe('2');
  });
});

describe('ApprovalManager - cross-sheet and cycles', () => {
  it('handles cross-sheet formula proposals', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const am = new ApprovalManager(main, main.auditHistory, bm);
    am.addProtectedRange({ id: 'r1', sheetId: 's2' });

    const branch = bm.createBranch('cross', 0, { id: 'b1' });
    branch.applyBatch([
      { sheetId: 's1', address: 'A1', value: '50', formula: null },
      { sheetId: 's2', address: 'A1', value: '', formula: '=Sheet1!A1+100' },
    ]);

    const proposal = am.createProposal({
      branchId: 'b1',
      proposer: 'alice',
      title: 'Cross-sheet formula',
      changes: [
        { sheetId: 's2', address: 'A1', value: '', formula: '=Sheet1!A1+100' },
      ],
    });

    expect(proposal.impact.affectedNodes).toContain(makeKey('s2', 'A1'));

    const result = am.approve(proposal.id, 'reviewer-1');
    expect(result.ok).toBe(true);
    expect(main.getCellState('s2', 'A1')?.computed).toBe('150');
  });

  it('detects cycle creation in impact and approval merge marks circular error', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const am = new ApprovalManager(main, main.auditHistory, bm);
    am.addProtectedRange({ id: 'r1', sheetId: 's1', startRow: 0, startCol: 0, endRow: 10, endCol: 5 });

    const branch = bm.createBranch('cycle', 0, { id: 'b1' });
    branch.applyBatch([
      { sheetId: 's1', address: 'A1', value: '', formula: '=A3' },
    ]);

    const proposal = am.createProposal({
      branchId: 'b1',
      proposer: 'alice',
      title: 'Create cycle',
      changes: [{ sheetId: 's1', address: 'A1', value: '', formula: '=A3' }],
    });

    expect(proposal.impact.cyclePaths.length).toBeGreaterThan(0);

    const result = am.approve(proposal.id, 'reviewer-1');
    expect(result.ok).toBe(true);
    expect(main.getCellState('s1', 'A1')?.error).toBe('#CIRCULAR!');
  });

  it('resolves cycle via subsequent approved proposal', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const am = new ApprovalManager(main, main.auditHistory, bm);
    am.addProtectedRange({ id: 'r1', sheetId: 's1' });

    const branch1 = bm.createBranch('cycle-make', 0, { id: 'b1' });
    branch1.applyBatch([{ sheetId: 's1', address: 'A1', value: '', formula: '=A3' }]);
    const p1 = am.createProposal({
      branchId: 'b1', proposer: 'alice', title: 'Cycle',
      changes: [{ sheetId: 's1', address: 'A1', value: '', formula: '=A3' }],
    });
    am.approve(p1.id, 'reviewer-1');
    expect(main.getCellState('s1', 'A1')?.error).toBe('#CIRCULAR!');
    expect(main.version).toBe(1);

    const branch2 = bm.createBranch('cycle-fix', main.version, { id: 'b2' });
    branch2.applyBatch([{ sheetId: 's1', address: 'A1', value: '42', formula: null }]);
    const p2 = am.createProposal({
      branchId: 'b2', proposer: 'bob', title: 'Fix cycle',
      changes: [{ sheetId: 's1', address: 'A1', value: '42', formula: null }],
    });
    const result = am.approve(p2.id, 'reviewer-2');
    expect(result.ok).toBe(true);
    expect(main.getCellState('s1', 'A1')?.error).toBeNull();
    expect(main.getCellState('s1', 'A3')?.computed).toBe('62');
  });
});

describe('ApprovalManager - expiration and serialization', () => {
  it('expires a pending proposal', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const am = new ApprovalManager(main, main.auditHistory, bm);
    am.addProtectedRange({ id: 'r1', sheetId: 's1' });

    const branch = bm.createBranch('feature', 0, { id: 'b1' });
    branch.applyBatch([{ sheetId: 's1', address: 'C1', value: 'expire', formula: null }]);
    const proposal = am.createProposal({
      branchId: 'b1', proposer: 'alice', title: 'Expire',
      changes: [{ sheetId: 's1', address: 'C1', value: 'expire', formula: null }],
    });

    am.expire(proposal.id);
    expect(proposal.status).toBe('expired');

    const result = am.approve(proposal.id, 'reviewer-1');
    expect(result.ok).toBe(false);
    expect(result.status).toBe('expired');
  });

  it('serializes and restores proposals with identical state', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const am = new ApprovalManager(main, main.auditHistory, bm);
    am.addProtectedRange({ id: 'r1', sheetId: 's1', startRow: 0, startCol: 0, endRow: 10, endCol: 5 });

    const branch = bm.createBranch('feature', 0, { id: 'b1' });
    branch.applyBatch([{ sheetId: 's1', address: 'C1', value: 'persist', formula: null }]);
    const proposal = am.createProposal({
      branchId: 'b1', proposer: 'alice', title: 'Persist me',
      requiredApprovals: 2,
      changes: [{ sheetId: 's1', address: 'C1', value: 'persist', formula: null }],
    });
    am.approve(proposal.id, 'reviewer-1');

    const snapshot = am.toSnapshot();

    const main2 = setupMainEngine();
    const bm2 = new BranchManager(main2, main2.auditHistory);
    const am2 = new ApprovalManager(main2, main2.auditHistory, bm2);
    bm2.createBranch('feature', 0, { id: 'b1' });
    am2.restoreFromSnapshot(snapshot);

    const restored = am2.getProposal(proposal.id)!;
    expect(restored).toBeDefined();
    expect(restored.status).toBe('pending');
    expect(restored.approvals).toHaveLength(1);
    expect(restored.requiredApprovals).toBe(2);
    expect(restored.impact.changedCells[0].after?.value).toBe('persist');
    expect(restored.touchedProtectedRanges).toContain('r1');
    expect(am2.getProtectedRanges()).toHaveLength(1);
  });
});
