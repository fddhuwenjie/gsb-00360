import { test } from 'node:test';
import assert from 'node:assert/strict';
import { CollaborationServer } from '../src/engine/collaboration';
import { makeKey } from '../src/engine/address';

const SHEETS = [{ id: 'sheet1', name: 'Sheet1' }, { id: 'sheet2', name: 'Sheet2' }];

function baseServer() {
  const s = new CollaborationServer(SHEETS, [
    { sheetId: 'sheet1', address: 'A1', value: '1', formula: null },
    { sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1+1' },
    { sheetId: 'sheet1', address: 'A3', value: '', formula: '=A2+1' },
  ]);
  // Commit a couple of mainline versions so we can branch from a real version.
  s.submit({ batchId: 'm1', clientId: 'main', baseVersion: 0, edits: [
    { sheetId: 'sheet1', address: 'A1', value: '10', formula: null }] });
  return s; // version 1 now; A1=10, A2=11, A3=12
}

test('branch inherits base snapshot and is isolated from mainline', () => {
  const s = baseServer();
  const baseVersion = s.version; // 1
  s.createBranch('scenario-b', baseVersion);
  // Branch starts equal to mainline at base.
  assert.equal(s.getBranchWorkbook('scenario-b').getValue('sheet1', 'A3'), '12');

  // Edit the branch only.
  s.branchEdit('scenario-b', 'be1', [{ sheetId: 'sheet1', address: 'A1', value: '100', formula: null }]);
  assert.equal(s.getBranchWorkbook('scenario-b').getValue('sheet1', 'A3'), '102');

  // Mainline is untouched: same values AND same version.
  assert.equal(s.version, baseVersion, 'branch edit must not advance mainline version');
  assert.equal(s.workbook.getValue('sheet1', 'A1'), '10');
  assert.equal(s.workbook.getValue('sheet1', 'A3'), '12');
});

test('branch has an independent monotonic version sequence', () => {
  const s = baseServer();
  s.createBranch('b', s.version);
  const v0 = s.getBranchWorkbook('b').calculationVersion;
  s.branchEdit('b', 'e1', [{ sheetId: 'sheet1', address: 'A1', value: '2', formula: null }]);
  const v1 = s.getBranchWorkbook('b').calculationVersion;
  s.branchEdit('b', 'e2', [{ sheetId: 'sheet1', address: 'A1', value: '3', formula: null }]);
  const v2 = s.getBranchWorkbook('b').calculationVersion;
  assert.ok(v0 < v1 && v1 < v2);
  // Mainline version is unaffected by branch version advances.
  assert.equal(s.version, v0);
});

test('compare reports branch-only changes, values and errors', () => {
  const s = baseServer();
  s.createBranch('b', s.version);
  s.branchEdit('b', 'e1', [{ sheetId: 'sheet1', address: 'A1', value: '50', formula: null }]);
  const cmp = s.compareBranch('b');
  assert.equal(cmp.baseVersion, 1);
  assert.equal(cmp.mainVersion, 1);
  assert.ok(cmp.autoMergeable.includes(makeKey('sheet1', 'A1')));
  assert.equal(cmp.conflicts.length, 0);
  const a1 = cmp.diffs.find((d) => d.key === makeKey('sheet1', 'A1'))!;
  assert.equal(a1.status, 'branch-only');
  assert.equal(a1.branch?.value, '50');
  assert.equal(a1.main?.value, '10');
  assert.equal(a1.branchValue, '50');
  assert.equal(a1.mainValue, '10');
});

test('merge applies branch-only changes as one atomic batch, one new version', () => {
  const s = baseServer();
  s.createBranch('b', s.version);
  s.branchEdit('b', 'e1', [{ sheetId: 'sheet1', address: 'A1', value: '7', formula: null }]);
  const before = s.version;
  const result = s.mergeBranch('b', 'merger');
  assert.equal(result.ok, true);
  assert.equal(result.version, before + 1); // exactly one atomic version
  // Mainline recomputed downstream from the merged input.
  assert.equal(s.workbook.getValue('sheet1', 'A1'), '7');
  assert.equal(s.workbook.getValue('sheet1', 'A3'), '9');
  // The merge produced exactly one audit entry.
  assert.equal(s.getAudit(result.version!)!.batchId, result.batchId);
});

test('mainline advances after branch creation; merge recomputes against latest graph', () => {
  const s = baseServer();
  s.createBranch('b', s.version); // base v1
  // Branch changes A1.
  s.branchEdit('b', 'be', [{ sheetId: 'sheet1', address: 'A1', value: '20', formula: null }]);

  // MAINLINE advances: add a NEW dependent on A3 that did not exist at base.
  s.submit({ batchId: 'm2', clientId: 'main', baseVersion: s.version, edits: [
    { sheetId: 'sheet1', address: 'B1', value: '', formula: '=A3*10' }] });
  assert.equal(s.workbook.getValue('sheet1', 'B1'), '120'); // A3=12 -> 120

  // Merge the branch's A1=20. Must ripple through the LATEST graph incl. B1.
  const r = s.mergeBranch('b', 'merger');
  assert.equal(r.ok, true);
  assert.equal(s.workbook.getValue('sheet1', 'A1'), '20');
  assert.equal(s.workbook.getValue('sheet1', 'A3'), '22');
  assert.equal(s.workbook.getValue('sheet1', 'B1'), '220'); // recomputed on latest graph
  assert.ok(r.recalculated!.includes(makeKey('sheet1', 'B1')));
});

test('same-cell divergence produces a locatable conflict, no silent overwrite', () => {
  const s = baseServer();
  s.createBranch('b', s.version); // base v1, A1=10
  // Branch sets A1 to a formula; mainline sets A1 to a different constant.
  s.branchEdit('b', 'be', [{ sheetId: 'sheet1', address: 'A1', value: '', formula: '=5*5' }]);
  s.submit({ batchId: 'm2', clientId: 'main', baseVersion: s.version, edits: [
    { sheetId: 'sheet1', address: 'A1', value: '99', formula: null }] });

  const versionBefore = s.version;
  const r = s.mergeBranch('b', 'merger');
  assert.equal(r.ok, false);
  assert.equal(r.conflicts.length, 1);
  const c = r.conflicts[0];
  assert.equal(c.key, makeKey('sheet1', 'A1')); // locatable
  assert.equal(c.base?.value, '10');
  assert.equal(c.branch?.formula, '=5*5');
  assert.equal(c.main?.value, '99');
  // Nothing applied: mainline unchanged, no new version, no silent overwrite.
  assert.equal(s.version, versionBefore);
  assert.equal(s.workbook.getValue('sheet1', 'A1'), '99');
});

test('conflict resolves explicitly to branch or main', () => {
  const s = baseServer();
  s.createBranch('b', s.version);
  s.branchEdit('b', 'be', [{ sheetId: 'sheet1', address: 'A1', value: '111', formula: null }]);
  s.submit({ batchId: 'm2', clientId: 'main', baseVersion: s.version, edits: [
    { sheetId: 'sheet1', address: 'A1', value: '222', formula: null }] });

  // Resolve to branch.
  const r = s.mergeBranch('b', 'merger', { [makeKey('sheet1', 'A1')]: 'branch' });
  assert.equal(r.ok, true);
  assert.equal(s.workbook.getValue('sheet1', 'A1'), '111');
  assert.equal(s.workbook.getValue('sheet1', 'A3'), '113');
});

test('cross-sheet dependency: branch edit merges and recomputes cross-sheet', () => {
  const s = new CollaborationServer(SHEETS, [
    { sheetId: 'sheet1', address: 'A1', value: '3', formula: null },
    { sheetId: 'sheet2', address: 'B1', value: '', formula: '=Sheet1!A1*2' },
  ]);
  s.submit({ batchId: 'm1', clientId: 'main', baseVersion: 0, edits: [
    { sheetId: 'sheet1', address: 'A1', value: '4', formula: null }] });
  assert.equal(s.workbook.getValue('sheet2', 'B1'), '8');

  s.createBranch('b', s.version);
  s.branchEdit('b', 'be', [{ sheetId: 'sheet1', address: 'A1', value: '9', formula: null }]);
  // Branch's cross-sheet dependent recomputed in isolation.
  assert.equal(s.getBranchWorkbook('b').getValue('sheet2', 'B1'), '18');
  // Mainline untouched.
  assert.equal(s.workbook.getValue('sheet2', 'B1'), '8');

  const r = s.mergeBranch('b', 'merger');
  assert.equal(r.ok, true);
  assert.equal(s.workbook.getValue('sheet2', 'B1'), '18');
  assert.ok(r.recalculated!.includes(makeKey('sheet2', 'B1')));
});

test('duplicate merge creates no duplicate mainline version', () => {
  const s = baseServer();
  s.createBranch('b', s.version);
  s.branchEdit('b', 'be', [{ sheetId: 'sheet1', address: 'A1', value: '8', formula: null }]);
  const r1 = s.mergeBranch('b', 'merger');
  const versionAfter = s.version;
  const auditCount = s.listAudit(0, 100).total;
  // Merge again with no further branch edits: same deterministic batchId.
  const r2 = s.mergeBranch('b', 'merger');
  assert.equal(r1.batchId, r2.batchId);
  assert.equal(s.version, versionAfter, 'duplicate merge must not advance version');
  assert.equal(s.listAudit(0, 100).total, auditCount);
  assert.equal(r2.duplicate, true);
});

test('branch merges as ONE atomic batch even with multiple cells', () => {
  const s = baseServer();
  s.createBranch('b', s.version);
  s.branchEdit('b', 'be', [
    { sheetId: 'sheet1', address: 'C1', value: '', formula: '=A1+A2' },
    { sheetId: 'sheet1', address: 'C2', value: '', formula: '=C1*2' },
    { sheetId: 'sheet1', address: 'D1', value: '5', formula: null },
  ]);
  const before = s.version;
  const r = s.mergeBranch('b', 'merger');
  assert.equal(r.ok, true);
  assert.equal(s.version, before + 1); // one version for all three cells
  assert.equal(s.workbook.getValue('sheet1', 'C1'), '21'); // 10+11
  assert.equal(s.workbook.getValue('sheet1', 'C2'), '42');
  assert.equal(s.workbook.getValue('sheet1', 'D1'), '5');
});

test('service restart: replay audit + branch state restores identical branches and hashes', () => {
  const s = baseServer();
  // More mainline activity.
  s.submit({ batchId: 'm2', clientId: 'main', baseVersion: s.version, edits: [
    { sheetId: 'sheet1', address: 'A1', value: '30', formula: null }] });
  // Two branches from different versions.
  s.createBranch('early', 1);
  s.branchEdit('early', 'e1', [{ sheetId: 'sheet1', address: 'A1', value: '77', formula: null }]);
  s.createBranch('late', s.version);
  s.branchEdit('late', 'l1', [{ sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1*3' }]);

  const mainHashBefore = s.workbook.contentHash();
  const earlyHashBefore = s.branchContentHash('early');
  const lateHashBefore = s.branchContentHash('late');
  const branchList = s.listBranches();

  // Simulate restart: export everything, rebuild from scratch.
  const auditExport = s.exportAudit();
  const branchStates = s.exportBranches();
  const restored = CollaborationServer.restore(auditExport, branchStates);

  // Mainline restored identically.
  assert.equal(restored.workbook.contentHash(), mainHashBefore);
  assert.equal(restored.version, s.version);
  // Branches restored identically (values + final hashes).
  assert.equal(restored.branchContentHash('early'), earlyHashBefore);
  assert.equal(restored.branchContentHash('late'), lateHashBefore);
  assert.deepEqual(restored.listBranches().sort((a, b) => a.name.localeCompare(b.name)),
    branchList.sort((a, b) => a.name.localeCompare(b.name)));
  // A branch's computed value survives the restart.
  assert.equal(restored.getBranchWorkbook('early').getValue('sheet1', 'A3'), '79'); // 77->78->79
});

test('restart then merge a restored branch behaves identically', () => {
  const s = baseServer();
  s.createBranch('b', s.version);
  s.branchEdit('b', 'be', [{ sheetId: 'sheet1', address: 'A1', value: '15', formula: null }]);

  const restored = CollaborationServer.restore(s.exportAudit(), s.exportBranches());
  const r = restored.mergeBranch('b', 'merger');
  assert.equal(r.ok, true);
  assert.equal(restored.workbook.getValue('sheet1', 'A1'), '15');
  assert.equal(restored.workbook.getValue('sheet1', 'A3'), '17');
});
