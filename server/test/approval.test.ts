import { test } from 'node:test';
import assert from 'node:assert/strict';
import { CollaborationServer } from '../src/engine/collaboration';
import { makeKey } from '../src/engine/address';

const SHEETS = [{ id: 'sheet1', name: 'Sheet1' }, { id: 'sheet2', name: 'Sheet2' }];

function protectedServer(opts: { maxMainlineLag?: number } = {}) {
  const s = new CollaborationServer(SHEETS, [
    { sheetId: 'sheet1', address: 'A1', value: '1', formula: null },
    { sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1+1' },
    { sheetId: 'sheet1', address: 'A3', value: '', formula: '=A2+1' },
  ], opts);
  s.submit({ batchId: 'm1', clientId: 'main', baseVersion: 0, edits: [
    { sheetId: 'sheet1', address: 'A1', value: '10', formula: null }] }); // v1
  // Protect A2 (a critical formula cell).
  s.markProtected({ sheetId: 'sheet1', range: { start: 'A2', end: 'A2' } });
  return s;
}

/** Put a proposed edit on a branch and open a proposal for it. */
function openProposal(s: CollaborationServer, branch: string, edits: any[], required = 1, proposer = 'p') {
  s.createBranch(branch, s.version);
  s.branchEdit(branch, `${branch}-e1`, edits);
  return s.propose({ id: `prop-${branch}`, branch, proposer, requiredApprovals: required });
}

test('direct mainline edit to a protected cell is rejected (must use proposal)', () => {
  const s = protectedServer();
  const before = s.version;
  const r = s.guardedSubmit({ batchId: 'x', clientId: 'c', baseVersion: before, edits: [
    { sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1*100' }] });
  assert.equal(r.rejected, true);
  assert.deepEqual(r.protectedCells, [makeKey('sheet1', 'A2')]);
  assert.equal(s.version, before); // no version created
  assert.equal(s.workbook.getValue('sheet1', 'A2'), '11'); // unchanged
});

test('unprotected mainline edit still flows normally', () => {
  const s = protectedServer();
  const before = s.version;
  const r = s.guardedSubmit({ batchId: 'x', clientId: 'c', baseVersion: before, edits: [
    { sheetId: 'sheet1', address: 'B1', value: '5', formula: null }] });
  assert.equal(r.rejected ?? false, false);
  assert.equal(s.version, before + 1);
});

test('proposal carries impact preview referencing audit + branch base + stable ids', () => {
  const s = protectedServer();
  const auditV = s.version;
  const p = openProposal(s, 'b', [{ sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1*5' }]);
  assert.equal(p.status, 'pending');
  assert.equal(p.branchBaseVersion, auditV);
  assert.equal(p.baseAuditVersion, auditV);
  assert.deepEqual(p.targetCells, [makeKey('sheet1', 'A2')]);
  // Impact preview shows downstream recompute A2 -> A3.
  assert.ok(p.impact.affectedNodes.includes(makeKey('sheet1', 'A2')));
  assert.ok(p.impact.affectedNodes.includes(makeKey('sheet1', 'A3')));
  assert.equal(p.impact.recalc[makeKey('sheet1', 'A2')].before, '11');
  assert.equal(p.impact.recalc[makeKey('sheet1', 'A2')].after, '50'); // 10*5
  assert.equal(p.impact.recalc[makeKey('sheet1', 'A3')].after, '51');
});

test('only a valid approval that meets threshold produces a new version', () => {
  const s = protectedServer();
  const p = openProposal(s, 'b', [{ sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1*5' }], 2);
  const before = s.version;

  // First approver: threshold not met -> still pending, no version.
  const o1 = s.approveProposal('prop-b', 'approver-1');
  assert.equal(o1.status, 'pending');
  assert.equal(s.version, before);

  // Duplicate approval from same approver: idempotent, still pending.
  const oDup = s.approveProposal('prop-b', 'approver-1');
  assert.equal(oDup.noop, true);
  assert.equal(oDup.reason, 'duplicate-approval');
  assert.equal(s.version, before);

  // Second distinct approver: threshold met -> merged, exactly one new version.
  const o2 = s.approveProposal('prop-b', 'approver-2');
  assert.equal(o2.status, 'merged');
  assert.equal(o2.mergedVersion, before + 1);
  assert.equal(s.version, before + 1);
  assert.equal(s.workbook.getValue('sheet1', 'A2'), '50');
  assert.equal(s.workbook.getValue('sheet1', 'A3'), '51');
});

test('two approvers concurrent: merge happens exactly once', () => {
  const s = protectedServer();
  openProposal(s, 'b', [{ sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1*2' }], 2);
  const before = s.version;
  // Both approve; the SECOND one crosses the threshold and merges.
  s.approveProposal('prop-b', 'a1');
  s.approveProposal('prop-b', 'a2');
  const auditCount = s.listAudit(0, 100).total;
  // A late/duplicate approval message after merge does nothing.
  const late = s.approveProposal('prop-b', 'a1');
  assert.equal(late.noop, true);
  assert.equal(late.status, 'merged');
  assert.equal(s.version, before + 1);
  assert.equal(s.listAudit(0, 100).total, auditCount);
});

test('mainline advances during proposal on a DIFFERENT cell: merge recomputes on latest graph', () => {
  const s = protectedServer();
  openProposal(s, 'b', [{ sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1*3' }]);
  // Mainline adds a new dependent on A2 AFTER the proposal was created.
  s.guardedSubmit({ batchId: 'm2', clientId: 'main', baseVersion: s.version, edits: [
    { sheetId: 'sheet1', address: 'B1', value: '', formula: '=A2*10' }] });
  const before = s.version;
  const o = s.approveProposal('prop-b', 'a1');
  assert.equal(o.status, 'merged');
  assert.equal(s.version, before + 1);
  assert.equal(s.workbook.getValue('sheet1', 'A2'), '30'); // 10*3
  // Merge recomputed against the LATEST graph including the new B1.
  assert.equal(s.workbook.getValue('sheet1', 'B1'), '300');
});

test('mainline diverges on the SAME cell: approval cannot bypass conflict check', () => {
  const s = protectedServer();
  // Branch proposes a formula for A2.
  openProposal(s, 'b', [{ sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1*3' }]);
  // Mainline changes the SAME protected cell to a different value (via a merge
  // from another branch, since direct protected edits are blocked).
  s.createBranch('other', s.version);
  s.branchEdit('other', 'o1', [{ sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1*9' }]);
  s.mergeBranch('other', 'main');
  const before = s.version;
  // Approving the first proposal now hits a mainline conflict -> no new version.
  const o = s.approveProposal('prop-b', 'a1');
  assert.equal(o.status, 'approved');
  assert.ok(o.conflicts && o.conflicts.includes(makeKey('sheet1', 'A2')));
  assert.equal(o.mergedVersion, undefined);
  assert.equal(s.version, before); // conflict => no version bump, not bypassed
  assert.equal(s.workbook.getValue('sheet1', 'A2'), '90'); // mainline value kept
});

test('cross-sheet protected formula proposal merges and recomputes cross-sheet', () => {
  const s = new CollaborationServer(SHEETS, [
    { sheetId: 'sheet1', address: 'A1', value: '4', formula: null },
    { sheetId: 'sheet2', address: 'B1', value: '', formula: '=Sheet1!A1*2' },
  ]);
  s.submit({ batchId: 'm1', clientId: 'main', baseVersion: 0, edits: [
    { sheetId: 'sheet1', address: 'A1', value: '4', formula: null }] });
  s.markProtected({ sheetId: 'sheet2' }); // whole sheet2 protected
  s.createBranch('b', s.version);
  s.branchEdit('b', 'e', [{ sheetId: 'sheet2', address: 'B1', value: '', formula: '=Sheet1!A1*5' }]);
  const p = s.propose({ id: 'p1', branch: 'b', proposer: 'p', requiredApprovals: 1 });
  assert.deepEqual(p.targetCells, [makeKey('sheet2', 'B1')]);
  const o = s.approveProposal('p1', 'a1');
  assert.equal(o.status, 'merged');
  assert.equal(s.workbook.getValue('sheet2', 'B1'), '20'); // 4*5
});

test('proposal preview reports a newly-established cycle with full path', () => {
  const s = protectedServer();
  s.createBranch('b', s.version);
  // Make A2 depend on A3 while A3 depends on A2 -> a cycle A2<->A3.
  s.branchEdit('b', 'e', [{ sheetId: 'sheet1', address: 'A2', value: '', formula: '=A3' }]);
  const p = s.propose({ id: 'p1', branch: 'b', proposer: 'p' });
  assert.ok(p.impact.cyclesEstablished.length >= 1);
  const path = p.impact.cyclesEstablished[0];
  assert.ok(path.includes(makeKey('sheet1', 'A2')));
  assert.ok(path.includes(makeKey('sheet1', 'A3')));
  assert.equal(path[0], path[path.length - 1]); // closes on itself
});

test('proposal preview reports a dissolved cycle', () => {
  // Start with an existing cycle on the mainline, then propose to break it.
  const s = new CollaborationServer(SHEETS, [
    { sheetId: 'sheet1', address: 'C1', value: '', formula: '=C2' },
    { sheetId: 'sheet1', address: 'C2', value: '', formula: '=C1' },
  ]);
  s.submit({ batchId: 'm1', clientId: 'main', baseVersion: 0, edits: [
    { sheetId: 'sheet1', address: 'C1', value: '', formula: '=C2' }] });
  assert.equal(s.workbook.getComputed('sheet1', 'C1')?.error, '#CIRCULAR!');
  s.markProtected({ sheetId: 'sheet1', range: { start: 'C1', end: 'C1' } });
  s.createBranch('fix', s.version);
  s.branchEdit('fix', 'e', [{ sheetId: 'sheet1', address: 'C1', value: '5', formula: null }]);
  const p = s.propose({ id: 'p1', branch: 'fix', proposer: 'p' });
  assert.ok(p.impact.cyclesDissolved.length >= 1);
  const o = s.approveProposal('p1', 'a1');
  assert.equal(o.status, 'merged');
  assert.equal(s.workbook.getValue('sheet1', 'C1'), '5');
  assert.equal(s.workbook.getComputed('sheet1', 'C2')?.value, '5'); // cycle gone
});

test('rejected proposal is terminal and never merges', () => {
  const s = protectedServer();
  openProposal(s, 'b', [{ sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1*7' }]);
  const before = s.version;
  const rej = s.rejectProposal('prop-b', 'a1', 'not safe');
  assert.equal(rej.status, 'rejected');
  // Any later approval is a no-op on a terminal proposal.
  const o = s.approveProposal('prop-b', 'a2');
  assert.equal(o.noop, true);
  assert.equal(o.status, 'rejected');
  assert.equal(s.version, before);
});

test('withdrawn proposal is terminal', () => {
  const s = protectedServer();
  openProposal(s, 'b', [{ sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1*7' }]);
  const before = s.version;
  assert.equal(s.withdrawProposal('prop-b', 'p').status, 'withdrawn');
  assert.equal(s.approveProposal('prop-b', 'a1').noop, true);
  assert.equal(s.version, before);
});

test('proposal expires when mainline advances past the allowed lag; no merge', () => {
  const s = protectedServer({ maxMainlineLag: 1 });
  openProposal(s, 'b', [{ sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1*7' }]);
  // Advance mainline by 2 (lag > 1) on unprotected cells.
  s.guardedSubmit({ batchId: 'a', clientId: 'm', baseVersion: s.version, edits: [{ sheetId: 'sheet1', address: 'Z1', value: '1', formula: null }] });
  s.guardedSubmit({ batchId: 'b2', clientId: 'm', baseVersion: s.version, edits: [{ sheetId: 'sheet1', address: 'Z2', value: '2', formula: null }] });
  const before = s.version;
  const o = s.approveProposal('prop-b', 'a1');
  assert.equal(o.status, 'expired');
  assert.equal(o.noop, true);
  assert.equal(s.version, before); // expired proposal cannot merge
});

test('explicit expire is deterministic and blocks approval', () => {
  const s = protectedServer();
  openProposal(s, 'b', [{ sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1*7' }]);
  assert.equal(s.expireProposal('prop-b').status, 'expired');
  assert.equal(s.approveProposal('prop-b', 'a1').status, 'expired');
});

test('stale approval message with an old revision is ignored', () => {
  const s = protectedServer();
  const p = openProposal(s, 'b', [{ sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1*7' }], 2);
  const before = s.version;
  const stale = s.approveProposal('prop-b', 'a1', 'r-deadbeef'); // wrong revision
  assert.equal(stale.noop, true);
  assert.equal(stale.reason, 'stale-revision');
  // Correct revision works.
  const ok = s.approveProposal('prop-b', 'a1', p.revision);
  assert.equal(ok.status, 'pending'); // still needs a2
  assert.equal(s.version, before);
});

test('service restart replays approvals: states, versions and hashes preserved', () => {
  const s = protectedServer();
  // One merged proposal.
  openProposal(s, 'merged', [{ sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1*4' }]);
  s.approveProposal('prop-merged', 'a1');
  // One rejected + one pending proposal (with a 2-approver requirement).
  openProposal(s, 'rej', [{ sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1*6' }]);
  s.rejectProposal('prop-rej', 'a1', 'no');
  s.createBranch('open', s.version);
  s.branchEdit('open', 'e', [{ sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1*8' }]);
  s.propose({ id: 'prop-open', branch: 'open', proposer: 'p', requiredApprovals: 2 });
  s.approveProposal('prop-open', 'a1'); // 1 of 2

  const mainHash = s.workbook.contentHash();
  const version = s.version;

  const restored = CollaborationServer.restore(
    s.exportAudit(), s.exportBranches(), s.exportApprovals()
  );

  // Mainline identical.
  assert.equal(restored.version, version);
  assert.equal(restored.workbook.contentHash(), mainHash);
  // Protected regions preserved.
  assert.equal(restored.isProtected('sheet1', 'A2'), true);
  // Proposal states preserved.
  assert.equal(restored.getProposal('prop-merged')!.status, 'merged');
  assert.equal(restored.getProposal('prop-rej')!.status, 'rejected');
  assert.equal(restored.getProposal('prop-open')!.status, 'pending');
  assert.deepEqual(restored.getProposal('prop-open')!.approvals, ['a1']);

  // Completing approval on the restored pending proposal merges once.
  const before = restored.version;
  const o = restored.approveProposal('prop-open', 'a2');
  assert.equal(o.status, 'merged');
  assert.equal(restored.version, before + 1);
  assert.equal(restored.workbook.getValue('sheet1', 'A2'), '80'); // 10*8
});

test('approving an unknown proposal is a deterministic no-op', () => {
  const s = protectedServer();
  const o = s.approveProposal('does-not-exist', 'a1');
  assert.equal(o.noop, true);
  assert.equal(o.reason, 'not-found');
});
