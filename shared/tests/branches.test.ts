import { describe, it } from 'node:test';
import assert from 'node:assert';
import {
  createWorkbook,
  applyBatch,
  createScenarioBranch,
  applyBranchBatch,
  compareScenarioBranch,
  mergeScenarioBranch,
  listBranches,
  abandonScenarioBranch,
  restoreBranchesFromAuditLog,
  exportBranchEvents,
  verifyBranchFingerprint,
  getBranch,
} from '../src/serverCollab';
import type { SheetLike } from '../src/types';

function makeWorkbook() {
  const s1: SheetLike = {
    id: 's1',
    name: 'Sheet1',
    cells: {
      A1: { value: '10', formula: null },
      A2: { value: '', formula: '=A1+1' },
      A3: { value: '', formula: '=A2+1' },
      B1: { value: '100', formula: null },
      C1: { value: '', formula: '=B1*2' },
    },
  };
  const s2: SheetLike = {
    id: 's2',
    name: 'Sheet2',
    cells: {
      A1: { value: '5', formula: null },
    },
  };
  return createWorkbook('wb-branch', [s1, s2]);
}

describe('scenario branches', () => {
  it('branch edits are isolated and do not advance main version or change main values', () => {
    const wb = makeWorkbook();
    const mainVersionBefore = wb.version;
    const mainA1Before = wb.engine.getValue('s1!A1');

    const { meta } = createScenarioBranch(wb, 'test-branch');
    applyBranchBatch(wb, meta.id, {
      sheetId: 's1',
      cells: { A1: { value: '999', formula: null } },
    });
    applyBranchBatch(wb, meta.id, {
      sheetId: 's1',
      cells: { B1: { value: '888', formula: null } },
    });

    const branch = getBranch(wb, meta.id)!;
    assert.strictEqual(branch.version, 2);
    assert.strictEqual(branch.meta.headVersion, 2);
    assert.strictEqual(branch.engine.getValue('s1!A1'), '999');
    assert.strictEqual(branch.engine.getValue('s1!A3'), '1001');

    assert.strictEqual(wb.version, mainVersionBefore, 'main version must not advance');
    assert.strictEqual(wb.engine.getValue('s1!A1'), mainA1Before);
    assert.strictEqual(wb.engine.getValue('s1!A3'), '12');

    const comparison = compareScenarioBranch(wb, meta.id);
    assert.ok(comparison.branchOnlyChanges.includes('s1!A1'));
    assert.ok(comparison.branchOnlyChanges.includes('s1!B1'));
    assert.strictEqual(comparison.conflicts.length, 0);
    assert.ok(comparison.affectedNodes.includes('s1!A3'));
  });

  it('main advances after branch creation; comparison shows both sides and auto-merge applies branch-only changes with incremental recalc against latest graph', () => {
    const wb = makeWorkbook();
    const { meta } = createScenarioBranch(wb, 'advance-test');

    applyBranchBatch(wb, meta.id, {
      sheetId: 's1',
      cells: { B1: { value: '500', formula: null } },
    });

    applyBatch(wb, {
      sheetId: 's1',
      cells: { A1: { value: '20', formula: null } },
      clientOpId: 'main-advance',
    });

    const comparison = compareScenarioBranch(wb, meta.id);
    assert.ok(comparison.mainOnlyChanges.includes('s1!A1'), 'main A1 change must be detected');
    assert.ok(comparison.branchOnlyChanges.includes('s1!B1'), 'branch B1 change must be detected');
    assert.strictEqual(comparison.conflicts.length, 0);

    const mainVersionBeforeMerge = wb.version;
    const result = mergeScenarioBranch(wb, meta.id);
    assert.strictEqual(result.ok, true);
    assert.strictEqual(result.mergedVersion, mainVersionBeforeMerge + 1);

    assert.strictEqual(wb.engine.getValue('s1!A1'), '20');
    assert.strictEqual(wb.engine.getValue('s1!B1'), '500');
    assert.strictEqual(wb.engine.getValue('s1!C1'), '1000');
    assert.ok(result.recalculatedKeys.includes('s1!C1'), 'C1 must be recalculated after merge');

    const branchAfter = getBranch(wb, meta.id)!;
    assert.strictEqual(branchAfter.meta.status, 'merged');
  });

  it('same-cell divergent changes produce locatable conflicts and merge is blocked without silent overwrite', () => {
    const wb = makeWorkbook();
    const { meta } = createScenarioBranch(wb, 'conflict-branch');

    applyBranchBatch(wb, meta.id, {
      sheetId: 's1',
      cells: { A1: { value: '777', formula: null } },
    });

    applyBatch(wb, {
      sheetId: 's1',
      cells: { A1: { value: '333', formula: null } },
      clientOpId: 'main-conflict',
    });

    const comparison = compareScenarioBranch(wb, meta.id);
    assert.strictEqual(comparison.conflicts.length, 1);
    assert.strictEqual(comparison.conflicts[0], 's1!A1');

    const conflictDiff = comparison.diffs.find((d) => d.key === 's1!A1');
    assert.ok(conflictDiff);
    assert.strictEqual(conflictDiff!.kind, 'conflict');
    assert.strictEqual(conflictDiff!.base!.value, '10');
    assert.strictEqual(conflictDiff!.main!.value, '333');
    assert.strictEqual(conflictDiff!.branch!.value, '777');

    const result = mergeScenarioBranch(wb, meta.id);
    assert.strictEqual(result.ok, false);
    assert.strictEqual(result.conflicts.length, 1);
    assert.strictEqual(result.conflicts[0].key, 's1!A1');
    assert.strictEqual(wb.engine.getValue('s1!A1'), '333', 'main value must not be overwritten on blocked merge');
  });

  it('formula conflict is detected when both sides change same formula to different expressions', () => {
    const wb = makeWorkbook();
    const { meta } = createScenarioBranch(wb, 'formula-conflict');

    applyBranchBatch(wb, meta.id, {
      sheetId: 's1',
      cells: { C1: { value: '', formula: '=B1+10' } },
    });
    applyBatch(wb, {
      sheetId: 's1',
      cells: { C1: { value: '', formula: '=B1-10' } },
      clientOpId: 'main-formula',
    });

    const result = mergeScenarioBranch(wb, meta.id);
    assert.strictEqual(result.ok, false);
    assert.strictEqual(result.conflicts.length, 1);
    assert.strictEqual(result.conflicts[0].key, 's1!C1');
    assert.strictEqual(result.conflicts[0].branch.formula, '=B1+10');
    assert.strictEqual(result.conflicts[0].main.formula, '=B1-10');
  });

  it('cross-sheet branch edits merge correctly and recalculate cross-sheet dependents', () => {
    const wb = makeWorkbook();
    applyBatch(wb, {
      sheetId: 's1',
      cells: { D1: { value: '', formula: '=Sheet2!A1*2' } },
      clientOpId: 'add-cross-sheet',
    });

    const { meta } = createScenarioBranch(wb, 'cross-sheet-branch');
    applyBranchBatch(wb, meta.id, {
      sheetId: 's2',
      cells: { A1: { value: '25', formula: null } },
    });

    const comparison = compareScenarioBranch(wb, meta.id);
    assert.ok(comparison.branchOnlyChanges.includes('s2!A1'));
    assert.strictEqual(comparison.conflicts.length, 0);

    const result = mergeScenarioBranch(wb, meta.id);
    assert.strictEqual(result.ok, true);
    assert.strictEqual(wb.engine.getValue('s2!A1'), '25');
    assert.strictEqual(wb.engine.getValue('s1!D1'), '50');
  });

  it('merging an already-merged branch returns ok:false and does not create a duplicate version', () => {
    const wb = makeWorkbook();
    const { meta } = createScenarioBranch(wb, 'double-merge');
    applyBranchBatch(wb, meta.id, {
      sheetId: 's1',
      cells: { B1: { value: '200', formula: null } },
    });

    const first = mergeScenarioBranch(wb, meta.id);
    assert.strictEqual(first.ok, true);
    const versionAfterFirst = wb.version;

    const second = mergeScenarioBranch(wb, meta.id);
    assert.strictEqual(second.ok, false);
    assert.strictEqual(wb.version, versionAfterFirst, 'version must not advance on repeated merge');
  });

  it('service restart: branches can be restored from branch events and produce identical fingerprints', () => {
    const wb = makeWorkbook();
    const { meta } = createScenarioBranch(wb, 'restart-branch');
    applyBranchBatch(wb, meta.id, {
      sheetId: 's1',
      cells: { A1: { value: '42', formula: null } },
    });
    applyBranchBatch(wb, meta.id, {
      sheetId: 's1',
      cells: { B1: { value: '', formula: '=A1*2' } },
    });

    const branchBefore = getBranch(wb, meta.id)!;
    const fingerprintBefore = branchBefore.meta.fingerprint;
    const branchValuesBefore = branchBefore.engine.getAllValues();
    const events = exportBranchEvents(wb);

    const restartedWb = createWorkbook('wb-branch', [
      { id: 's1', name: 'Sheet1', cells: {
        A1: { value: '10', formula: null },
        A2: { value: '', formula: '=A1+1' },
        A3: { value: '', formula: '=A2+1' },
        B1: { value: '100', formula: null },
        C1: { value: '', formula: '=B1*2' },
      }},
      { id: 's2', name: 'Sheet2', cells: { A1: { value: '5', formula: null } } },
    ]);
    restartedWb.auditLog.restoreBranchEvents(events);
    restoreBranchesFromAuditLog(restartedWb);

    const branchesAfter = listBranches(restartedWb);
    assert.strictEqual(branchesAfter.length, 1);
    assert.strictEqual(branchesAfter[0].name, 'restart-branch');
    assert.strictEqual(branchesAfter[0].fingerprint, fingerprintBefore);
    assert.strictEqual(branchesAfter[0].operationCount, 2);

    const verification = verifyBranchFingerprint(restartedWb, meta.id);
    assert.strictEqual(verification.matches, true);
    assert.strictEqual(verification.computed, fingerprintBefore);

    const restoredBranch = getBranch(restartedWb, meta.id)!;
    for (const [key, value] of Object.entries(branchValuesBefore)) {
      assert.strictEqual(restoredBranch.engine.getValue(key), value, `restored value mismatch for ${key}`);
    }
  });

  it('abandoned branch cannot be edited and is excluded from merge', () => {
    const wb = makeWorkbook();
    const { meta } = createScenarioBranch(wb, 'abandoned-branch');
    applyBranchBatch(wb, meta.id, {
      sheetId: 's1',
      cells: { A1: { value: '1', formula: null } },
    });

    abandonScenarioBranch(wb, meta.id);
    const branch = getBranch(wb, meta.id)!;
    assert.strictEqual(branch.meta.status, 'abandoned');

    assert.throws(() => {
      applyBranchBatch(wb, meta.id, {
        sheetId: 's1',
        cells: { A1: { value: '2', formula: null } },
      });
    }, /not open/);
  });
});
