import { describe, it, expect } from 'vitest';
import {
  CalcEngine,
  BranchManager,
  Branch,
  computeContentHash,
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
    { sheetId: 's2', address: 'A1', value: '', formula: '=Sheet1!A1+100' },
  ], { now: 1000 });
  e.version = 0;
  e.auditHistory.reset();
  e.auditHistory.setBaseline(e.cells, e.sheets, e.graph, 1000);
  return e;
}

function recordVersion(
  engine: CalcEngine,
  changes: CellChange[],
  batchId: string,
  now?: number
) {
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

describe('BranchManager - branch creation and isolation', () => {
  it('creates a branch from version 0 with inherited workbook snapshot', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);

    const branch = bm.createBranch('scenario-a', 0, { id: 'b1' });

    expect(branch.id).toBe('b1');
    expect(branch.name).toBe('scenario-a');
    expect(branch.baseVersion).toBe(0);
    expect(branch.version).toBe(0);

    expect(branch.engine.getCellState('s1', 'A1')?.value).toBe('10');
    expect(branch.engine.getCellState('s1', 'A3')?.computed).toBe('30');
    expect(branch.engine.getCellState('s1', 'B1')?.computed).toBe('20');
    expect(branch.engine.getCellState('s2', 'A1')?.computed).toBe('110');
  });

  it('branch edits have independent monotonic version sequence and do not pollute main', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);

    const branch = bm.createBranch('scenario-a', 0, { id: 'b1' });

    const r1 = branch.applyBatch([
      { sheetId: 's1', address: 'A1', value: '99', formula: null },
    ]);

    expect(r1.version).toBe(1);
    expect(branch.engine.getCellState('s1', 'A1')?.value).toBe('99');
    expect(branch.engine.getCellState('s1', 'A3')?.computed).toBe('119');
    expect(branch.engine.getCellState('s1', 'B1')?.computed).toBe('198');
    expect(branch.engine.getCellState('s2', 'A1')?.computed).toBe('199');

    expect(main.version).toBe(0);
    expect(main.getCellState('s1', 'A1')?.value).toBe('10');
    expect(main.getCellState('s1', 'A3')?.computed).toBe('30');
    expect(main.getCellState('s2', 'A1')?.computed).toBe('110');

    const r2 = branch.applyBatch([
      { sheetId: 's1', address: 'A2', value: '50', formula: null },
    ]);
    expect(r2.version).toBe(2);
    expect(branch.version).toBe(2);
    expect(main.version).toBe(0);
  });

  it('creates a branch from a later committed version', () => {
    const main = setupMainEngine();

    recordVersion(
      main,
      [{ sheetId: 's1', address: 'A1', value: '30', formula: null }],
      'v1',
      2000
    );
    recordVersion(
      main,
      [{ sheetId: 's1', address: 'A1', value: '40', formula: null }],
      'v2',
      3000
    );

    const bm = new BranchManager(main, main.auditHistory);
    const branch = bm.createBranch('from-v1', 1, { id: 'b1' });

    expect(branch.baseVersion).toBe(1);
    expect(branch.version).toBe(1);
    expect(branch.engine.getCellState('s1', 'A1')?.value).toBe('30');
    expect(branch.engine.getCellState('s1', 'A3')?.computed).toBe('50');

    expect(main.getCellState('s1', 'A1')?.value).toBe('40');
  });

  it('rejects duplicate branch names', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    bm.createBranch('dup', 0, { id: 'b1' });
    expect(() => bm.createBranch('dup', 0, { id: 'b2' })).toThrow();
  });

  it('rejects invalid base version', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    expect(() => bm.createBranch('bad', 99)).toThrow();
  });
});

describe('BranchManager - comparison', () => {
  it('compares branch vs mainline inputs, formulas, values, errors', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const branch = bm.createBranch('test', 0, { id: 'b1' });

    branch.applyBatch([
      { sheetId: 's1', address: 'A1', value: '99', formula: null },
      { sheetId: 's1', address: 'C1', value: 'new', formula: null },
    ]);

    const diff = bm.compareBranch('b1');

    expect(diff.branchOnly).toContain(makeKey('s1', 'A1'));
    expect(diff.branchOnly).toContain(makeKey('s1', 'C1'));
    expect(diff.mainOnly).toHaveLength(0);
    expect(diff.conflicts).toHaveLength(0);
    expect(diff.affectedNodes).toContain(makeKey('s1', 'A3'));
    expect(diff.affectedNodes).toContain(makeKey('s1', 'B1'));
    expect(diff.affectedNodes).toContain(makeKey('s2', 'A1'));
  });

  it('detects mainline-only changes after branch creation', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    bm.createBranch('test', 0, { id: 'b1' });

    recordVersion(
      main,
      [{ sheetId: 's1', address: 'A2', value: '77', formula: null }],
      'main-v1',
      2000
    );

    const diff = bm.compareBranch('b1');
    expect(diff.mainOnly).toContain(makeKey('s1', 'A2'));
    expect(diff.branchOnly).toHaveLength(0);
    expect(diff.conflicts).toHaveLength(0);
  });
});

describe('BranchManager - 3-way merge', () => {
  it('auto-merges non-overlapping changes (different cells)', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const branch = bm.createBranch('feature', 0, { id: 'b1' });

    branch.applyBatch([
      { sheetId: 's1', address: 'C1', value: 'branch-data', formula: null },
    ]);

    recordVersion(
      main,
      [{ sheetId: 's1', address: 'D1', value: 'main-data', formula: null }],
      'main-v1',
      2000
    );

    const result = bm.mergeBranch('b1', { now: 5000 });

    expect(result.success).toBe(true);
    expect(result.conflicts).toHaveLength(0);
    expect(result.alreadyMerged).toBe(false);
    expect(result.mergedVersion).toBe(2);

    expect(main.getCellState('s1', 'C1')?.value).toBe('branch-data');
    expect(main.getCellState('s1', 'D1')?.value).toBe('main-data');
  });

  it('incrementally recalculates against mainline latest graph after merge', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const branch = bm.createBranch('feature', 0, { id: 'b1' });

    branch.applyBatch([
      { sheetId: 's1', address: 'A1', value: '100', formula: null },
    ]);

    recordVersion(
      main,
      [{ sheetId: 's1', address: 'A2', value: '50', formula: null }],
      'main-v1',
      2000
    );

    const result = bm.mergeBranch('b1', { now: 5000 });

    expect(result.success).toBe(true);
    expect(main.getCellState('s1', 'A1')?.value).toBe('100');
    expect(main.getCellState('s1', 'A2')?.value).toBe('50');
    expect(main.getCellState('s1', 'A3')?.computed).toBe('150');
    expect(main.getCellState('s1', 'B1')?.computed).toBe('200');
    expect(main.getCellState('s2', 'A1')?.computed).toBe('200');
  });

  it('detects formula conflicts on same-cell divergence (no silent overwrite)', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const branch = bm.createBranch('feature', 0, { id: 'b1' });

    branch.applyBatch([
      { sheetId: 's1', address: 'A1', value: '999', formula: null },
    ]);

    recordVersion(
      main,
      [{ sheetId: 's1', address: 'A1', value: '1', formula: null }],
      'main-v1',
      2000
    );

    const result = bm.mergeBranch('b1', { now: 5000 });

    expect(result.success).toBe(false);
    expect(result.conflicts).toHaveLength(1);
    const conflict = result.conflicts[0];
    expect(conflict.sheetId).toBe('s1');
    expect(conflict.address).toBe('A1');
    expect(conflict.base?.value).toBe('10');
    expect(conflict.branch?.value).toBe('999');
    expect(conflict.main?.value).toBe('1');

    expect(main.getCellState('s1', 'A1')?.value).toBe('1');
  });

  it('resolves conflicts with explicit resolution values', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const branch = bm.createBranch('feature', 0, { id: 'b1' });

    branch.applyBatch([
      { sheetId: 's1', address: 'A1', value: '999', formula: null },
    ]);

    recordVersion(
      main,
      [{ sheetId: 's1', address: 'A1', value: '1', formula: null }],
      'main-v1',
      2000
    );

    const key = makeKey('s1', 'A1');
    const result = bm.resolveConflictAndMerge(
      'b1',
      { [key]: { value: '555', formula: null } },
      { now: 5000 }
    );

    expect(result.success).toBe(true);
    expect(main.getCellState('s1', 'A1')?.value).toBe('555');
    expect(main.getCellState('s1', 'A3')?.computed).toBe('575');
  });

  it('handles cross-sheet dependencies in branch and merge', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const branch = bm.createBranch('cross-sheet', 0, { id: 'b1' });

    branch.applyBatch([
      { sheetId: 's1', address: 'A1', value: '500', formula: null },
      { sheetId: 's2', address: 'B1', value: '', formula: '=Sheet1!A1*2' },
    ]);

    expect(branch.engine.getCellState('s2', 'A1')?.computed).toBe('600');
    expect(branch.engine.getCellState('s2', 'B1')?.computed).toBe('1000');

    const result = bm.mergeBranch('b1', { now: 5000 });
    expect(result.success).toBe(true);

    expect(main.getCellState('s1', 'A1')?.value).toBe('500');
    expect(main.getCellState('s2', 'A1')?.computed).toBe('600');
    expect(main.getCellState('s2', 'B1')?.computed).toBe('1000');
  });

  it('prevents duplicate merges', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const branch = bm.createBranch('feature', 0, { id: 'b1' });

    branch.applyBatch([
      { sheetId: 's1', address: 'C1', value: 'data', formula: null },
    ]);

    const first = bm.mergeBranch('b1', { now: 5000 });
    expect(first.success).toBe(true);
    expect(first.alreadyMerged).toBe(false);

    const second = bm.mergeBranch('b1', { now: 6000 });
    expect(second.success).toBe(false);
    expect(second.alreadyMerged).toBe(true);
  });

  it('both sides changed same cell to same value - no conflict', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const branch = bm.createBranch('feature', 0, { id: 'b1' });

    branch.applyBatch([
      { sheetId: 's1', address: 'A1', value: '42', formula: null },
    ]);

    recordVersion(
      main,
      [{ sheetId: 's1', address: 'A1', value: '42', formula: null }],
      'main-v1',
      2000
    );

    const result = bm.mergeBranch('b1', { now: 5000 });
    expect(result.success).toBe(true);
    expect(result.conflicts).toHaveLength(0);
    expect(main.getCellState('s1', 'A1')?.value).toBe('42');
  });

  it('merge records audit entry on mainline', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const branch = bm.createBranch('feature', 0, { id: 'b1' });

    branch.applyBatch([
      { sheetId: 's1', address: 'C1', value: 'audit-test', formula: null },
    ]);

    const beforeSize = main.auditHistory.size;
    bm.mergeBranch('b1', { now: 5000, batchId: 'merge-1' });

    expect(main.auditHistory.size).toBe(beforeSize + 1);
    const entry = main.auditHistory.getEntry(main.version);
    expect(entry).toBeDefined();
    expect(entry?.batchId).toBe('merge-1');
  });
});

describe('BranchManager - content hash', () => {
  it('produces deterministic content hash', () => {
    const main1 = setupMainEngine();
    const main2 = setupMainEngine();

    const hash1 = computeContentHash(main1.cells);
    const hash2 = computeContentHash(main2.cells);
    expect(hash1).toBe(hash2);
    expect(hash1).toMatch(/^h-[0-9a-f]{8}$/);
  });

  it('hash changes when content changes', () => {
    const main = setupMainEngine();
    const hashBefore = computeContentHash(main.cells);
    main.applyBatch([
      { sheetId: 's1', address: 'A1', value: '99', formula: null },
    ]);
    const hashAfter = computeContentHash(main.cells);
    expect(hashAfter).not.toBe(hashBefore);
  });

  it('branch and main have different hashes after branch edits', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const branch = bm.createBranch('test', 0, { id: 'b1' });

    const mainHash = bm.contentHash();
    branch.applyBatch([
      { sheetId: 's1', address: 'A1', value: '99', formula: null },
    ]);
    const branchHash = branch.contentHash();
    expect(branchHash).not.toBe(mainHash);
  });
});

describe('BranchManager - serialization and audit replay', () => {
  it('serializes and restores branches with identical state and hash', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const branch = bm.createBranch('scenario', 0, { id: 'b1', createdAt: 1000 });

    branch.applyBatch([
      { sheetId: 's1', address: 'A1', value: '77', formula: null },
      { sheetId: 's1', address: 'C1', value: 'hello', formula: null },
    ]);

    const hashBefore = branch.contentHash();
    const snapshot = bm.toSnapshot();

    const main2 = setupMainEngine();
    const bm2 = new BranchManager(main2, main2.auditHistory);
    bm2.restoreFromSnapshot(snapshot, sheets);

    const restored = bm2.getBranch('b1')!;
    expect(restored).toBeDefined();
    expect(restored.name).toBe('scenario');
    expect(restored.baseVersion).toBe(0);
    expect(restored.version).toBe(1);
    expect(restored.engine.getCellState('s1', 'A1')?.value).toBe('77');
    expect(restored.engine.getCellState('s1', 'A3')?.computed).toBe('97');
    expect(restored.contentHash()).toBe(hashBefore);
    expect(restored.getAuditEntries()).toHaveLength(1);
  });

  it('replays branch audit entries to reconstruct branch state', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const branch = bm.createBranch('replay-test', 0, { id: 'b1' });

    branch.applyBatch([
      { sheetId: 's1', address: 'A1', value: '100', formula: null },
    ]);
    branch.applyBatch([
      { sheetId: 's1', address: 'A2', value: '200', formula: null },
    ]);

    const expectedHash = branch.contentHash();
    const auditEntries = branch.getAuditEntries().map((e) => ({ ...e }));

    const main2 = setupMainEngine();
    const bm2 = new BranchManager(main2, main2.auditHistory);
    bm2.createBranch('replay-test', 0, { id: 'b1' });
    bm2.replayBranchAudit('b1', auditEntries);

    const restored = bm2.getBranch('b1')!;
    expect(restored.engine.getCellState('s1', 'A1')?.value).toBe('100');
    expect(restored.engine.getCellState('s1', 'A2')?.value).toBe('200');
    expect(restored.engine.getCellState('s1', 'A3')?.computed).toBe('300');
    expect(restored.contentHash()).toBe(expectedHash);
  });

  it('restored branch can receive further edits after deserialization', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const branch = bm.createBranch('test', 0, { id: 'b1' });
    branch.applyBatch([
      { sheetId: 's1', address: 'A1', value: '15', formula: null },
    ]);

    const snapshot = bm.toSnapshot();
    const main2 = setupMainEngine();
    const bm2 = new BranchManager(main2, main2.auditHistory);
    bm2.restoreFromSnapshot(snapshot, sheets);

    const restored = bm2.getBranch('b1')!;
    expect(restored.version).toBe(1);
    const result = restored.applyBatch([
      { sheetId: 's1', address: 'A2', value: '30', formula: null },
    ]);

    expect(result.version).toBe(2);
    expect(restored.engine.getCellState('s1', 'A3')?.computed).toBe('45');
  });

  it('merge state is preserved in snapshot', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const branch = bm.createBranch('test', 0, { id: 'b1' });
    branch.applyBatch([
      { sheetId: 's1', address: 'C1', value: 'data', formula: null },
    ]);
    bm.mergeBranch('b1', { now: 5000 });
    expect(bm.isMerged('b1')).toBe(true);

    const snapshot = bm.toSnapshot();
    const main2 = setupMainEngine();
    const bm2 = new BranchManager(main2, main2.auditHistory);
    bm2.restoreFromSnapshot(snapshot, sheets);
    expect(bm2.isMerged('b1')).toBe(true);
  });
});

describe('BranchManager - edge cases', () => {
  it('branch inherits error states from base version', () => {
    const main = new CalcEngine(sheets);
    main.applyBatch([
      { sheetId: 's1', address: 'A1', value: '', formula: '=B1/0' },
    ], { now: 1000 });
    main.version = 0;
    main.auditHistory.reset();
    main.auditHistory.setBaseline(main.cells, main.sheets, main.graph, 1000);

    const bm = new BranchManager(main, main.auditHistory);
    const branch = bm.createBranch('error-test', 0, { id: 'b1' });

    expect(branch.engine.getCellState('s1', 'A1')?.error).toBe('#DIV/0!');
  });

  it('deleting a branch removes it completely', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    bm.createBranch('temp', 0, { id: 'b1' });
    expect(bm.listBranches()).toHaveLength(1);

    const deleted = bm.deleteBranch('b1');
    expect(deleted).toBe(true);
    expect(bm.listBranches()).toHaveLength(0);
    expect(bm.getBranch('b1')).toBeUndefined();
  });

  it('listBranches returns all branches sorted by creation', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    bm.createBranch('alpha', 0, { id: 'b1' });
    bm.createBranch('beta', 0, { id: 'b2' });
    bm.createBranch('gamma', 0, { id: 'b3' });

    const names = bm.listBranches().map((b) => b.name);
    expect(names).toEqual(['alpha', 'beta', 'gamma']);
  });

  it('getBranchByName finds branch by name', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    bm.createBranch('findme', 0, { id: 'b1' });
    const found = bm.getBranchByName('findme');
    expect(found?.id).toBe('b1');
  });

  it('merge with no actual changes still marks as merged', () => {
    const main = setupMainEngine();
    const bm = new BranchManager(main, main.auditHistory);
    const branch = bm.createBranch('noop', 0, { id: 'b1' });

    branch.applyBatch([
      { sheetId: 's1', address: 'A1', value: '10', formula: null },
    ]);

    const result = bm.mergeBranch('b1', { now: 5000 });
    expect(result.success).toBe(true);
    expect(result.mergedChanges).toHaveLength(0);
    expect(bm.isMerged('b1')).toBe(true);
  });
});
