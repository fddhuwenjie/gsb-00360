import { test } from 'node:test';
import assert from 'node:assert/strict';
import { CollaborationServer } from '../src/engine/collaboration';
import { AuditLog, desensitize } from '../src/engine/audit';
import { makeKey } from '../src/engine/address';

const SHEETS = [{ id: 'sheet1', name: 'Sheet1' }, { id: 'sheet2', name: 'Sheet2' }];

function freshServer() {
  return new CollaborationServer(SHEETS, [
    { sheetId: 'sheet1', address: 'A1', value: '1', formula: null },
    { sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1+1' },
  ]);
}

/** Drive a server through a realistic sequence of batches. */
function drive(s: CollaborationServer) {
  s.submit({ batchId: 'b1', clientId: 'client-alice-uuid', baseVersion: 0, edits: [
    { sheetId: 'sheet1', address: 'A1', value: '10', formula: null }] });
  s.submit({ batchId: 'b2', clientId: 'client-bob-uuid', baseVersion: 1, edits: [
    { sheetId: 'sheet1', address: 'B1', value: '', formula: '=SUM(Sheet1!A1:A2)' },
    { sheetId: 'sheet2', address: 'C1', value: '', formula: '=Sheet1!A1*2' }] });
  s.submit({ batchId: 'b3', clientId: 'client-alice-uuid', baseVersion: 2, edits: [
    { sheetId: 'sheet1', address: 'A1', value: '5', formula: null }] });
}

test('audit records one entry per version-advancing batch with full detail', () => {
  const s = freshServer();
  drive(s);
  const page = s.listAudit(0, 50);
  assert.equal(page.total, 3);
  const v1 = s.getAudit(1)!;
  assert.equal(v1.version, 1);
  assert.equal(v1.batchId, 'b1');
  // Direct input change captured with before/after, stable key.
  assert.deepEqual(v1.directChanges[makeKey('sheet1', 'A1')], {
    before: { value: '1', formula: null },
    after: { value: '10', formula: null },
  });
  // Affected nodes + recalc order recorded (A1 then dependent A2).
  assert.deepEqual(v1.recalculationOrder, [makeKey('sheet1', 'A1'), makeKey('sheet1', 'A2')]);
  // Before/after computed summary for the dependent.
  assert.equal(v1.nodeSummaries[makeKey('sheet1', 'A2')].before?.value, '2');
  assert.equal(v1.nodeSummaries[makeKey('sheet1', 'A2')].after.value, '11');
  // Graph summary + content hash present.
  assert.ok(v1.graphSummary.edgeCount >= 1);
  assert.match(v1.contentHash, /^h-[0-9a-f]{8}$/);
});

test('audit author is desensitized and never the raw client id', () => {
  const s = freshServer();
  drive(s);
  const v1 = s.getAudit(1)!;
  assert.match(v1.author, /^u-[0-9a-f]{8}$/);
  assert.notEqual(v1.author, 'client-alice-uuid');
  assert.ok(!JSON.stringify(v1).includes('client-alice-uuid'));
  // Deterministic pseudonym per raw id.
  assert.equal(v1.author, desensitize('client-alice-uuid'));
  const v3 = s.getAudit(3)!;
  assert.equal(v1.author, v3.author); // same alice -> same pseudonym
});

test('audit uses stable sheetId keys, unaffected by sheet rename', () => {
  const s = freshServer();
  drive(s);
  const hashBefore = s.getAudit(2)!.contentHash;
  // Rename Sheet1's display name AFTER edits.
  s.registerSheet({ id: 'sheet1', name: 'Renamed-Q3' });
  const v2 = s.getAudit(2)!;
  // All node KEYS reference the stable id, not the display name.
  assert.ok(Object.keys(v2.directChanges).every((k) => k.split('::')[0] === 'sheet1' || k.split('::')[0] === 'sheet2'));
  assert.ok(v2.recalculationOrder.every((k) => /^(sheet1|sheet2)::/.test(k)));
  // No node key contains the (old or new) display name as its sheet part.
  const allKeys = [
    ...Object.keys(v2.directChanges),
    ...v2.recalculationOrder,
    ...Object.keys(v2.nodeSummaries),
  ];
  assert.ok(allKeys.every((k) => !k.startsWith('Sheet1::') && !k.startsWith('Renamed-Q3::')));
  // Replay still reproduces identical results despite the rename (stable ids).
  const replayed = s.auditLog.replayTo(2);
  assert.equal(replayed.contentHash(), hashBefore);
});

test('pagination returns newest-first slices', () => {
  const s = freshServer();
  drive(s);
  const p0 = s.listAudit(0, 2);
  assert.equal(p0.total, 3);
  assert.deepEqual(p0.entries.map((e) => e.version), [3, 2]); // newest first
  const p1 = s.listAudit(2, 2);
  assert.deepEqual(p1.entries.map((e) => e.version), [1]);
});

test('replay from initial snapshot reproduces current values, errors and graph', () => {
  const s = freshServer();
  drive(s);
  // Add a cycle + an unrelated cell in a later version.
  s.submit({ batchId: 'b4', clientId: 'c', baseVersion: 3, edits: [
    { sheetId: 'sheet1', address: 'D1', value: '', formula: '=D2' },
    { sheetId: 'sheet1', address: 'D2', value: '', formula: '=D1' },
    { sheetId: 'sheet1', address: 'E1', value: '', formula: '=A1+100' }] });

  const live = s.workbook;
  const replayed = s.auditLog.replayTo(s.version);

  // Same values + errors for every computed cell.
  assert.deepEqual(replayed.getAllComputed(), live.getAllComputed());
  // Same dependency graph summary + fingerprint.
  assert.deepEqual(replayed.graphSummary(), live.graphSummary());
  // Same content hash.
  assert.equal(replayed.contentHash(), live.contentHash());
  // Cyclic cells reproduced.
  assert.equal(replayed.getComputed('sheet1', 'D1')?.error, '#CIRCULAR!');
});

test('historical view is read-only: no version advance, no volatile recompute', () => {
  const s = freshServer();
  // A volatile formula recorded at v1.
  s.submit({ batchId: 'v', clientId: 'c', baseVersion: 0, edits: [
    { sheetId: 'sheet1', address: 'A1', value: '', formula: '=NOW()' }] });
  s.submit({ batchId: 'w', clientId: 'c', baseVersion: 1, edits: [
    { sheetId: 'sheet1', address: 'B1', value: '7', formula: null }] });

  const liveVersionBefore = s.version;
  const recordedNow = s.getAudit(1)!.nodeSummaries[makeKey('sheet1', 'A1')].after.value;

  // View version 1 several times; must be stable and not advance live version.
  const view1a = s.viewAt(1);
  const view1b = s.viewAt(1);
  assert.equal(s.version, liveVersionBefore, 'live version must not advance');
  assert.equal(view1a.version, 1);
  // NOW() reproduces the historical value, not a fresh clock reading.
  assert.equal(view1a.values[makeKey('sheet1', 'A1')].value, recordedNow);
  assert.equal(view1a.values[makeKey('sheet1', 'A1')].value, view1b.values[makeKey('sheet1', 'A1')].value);
});

test('historical view exposes full cycle paths at that version', () => {
  const s = freshServer();
  s.submit({ batchId: 'cyc', clientId: 'c', baseVersion: 0, edits: [
    { sheetId: 'sheet1', address: 'X1', value: '', formula: '=Sheet2!Y1+1' },
    { sheetId: 'sheet2', address: 'Y1', value: '', formula: '=Sheet1!X1+1' }] });
  const view = s.viewAt(s.version);
  assert.ok(view.cyclePaths.length >= 1);
  const path = view.cyclePaths[0];
  assert.ok(path.includes(makeKey('sheet1', 'X1')));
  assert.ok(path.includes(makeKey('sheet2', 'Y1')));
  assert.equal(path[0], path[path.length - 1]); // closes on itself
});

test('duplicate batch creates no duplicate audit version', () => {
  const s = freshServer();
  const op = { batchId: 'dup', clientId: 'c', baseVersion: 0, edits: [
    { sheetId: 'sheet1', address: 'A1', value: '9', formula: null }] };
  s.submit(op);
  const versionAfterFirst = s.version;
  const auditCountAfterFirst = s.listAudit(0, 100).total;
  s.submit(op); // resent duplicate
  s.submit(op); // again
  assert.equal(s.version, versionAfterFirst);
  assert.equal(s.listAudit(0, 100).total, auditCountAfterFirst);
});

test('no-op edit creates no audit version and no version bump', () => {
  const s = freshServer();
  const before = s.version;
  const beforeCount = s.listAudit(0, 100).total;
  // Re-write A1 with its exact current value/formula.
  const r = s.submit({ batchId: 'noop', clientId: 'c', baseVersion: before, edits: [
    { sheetId: 'sheet1', address: 'A1', value: '1', formula: null }] });
  assert.equal(r.isNoOp, true);
  assert.equal(s.version, before);
  assert.equal(s.listAudit(0, 100).total, beforeCount);
});

test('identical-formula rewrite is a no-op but volatile rewrite is not', () => {
  const s = freshServer();
  s.submit({ batchId: 'f1', clientId: 'c', baseVersion: 0, edits: [
    { sheetId: 'sheet1', address: 'C1', value: '', formula: '=A1+1' }] });
  const v = s.version;
  const count = s.listAudit(0, 100).total;
  // Same formula again -> no-op.
  const rSame = s.submit({ batchId: 'f2', clientId: 'c', baseVersion: v, edits: [
    { sheetId: 'sheet1', address: 'C1', value: '', formula: '=A1+1' }] });
  assert.equal(rSame.isNoOp, true);
  assert.equal(s.version, v);
  assert.equal(s.listAudit(0, 100).total, count);
  // A volatile formula rewrite always counts as a change.
  s.submit({ batchId: 'f3', clientId: 'c', baseVersion: v, edits: [
    { sheetId: 'sheet1', address: 'C1', value: '', formula: '=NOW()' }] });
  const rVol = s.submit({ batchId: 'f4', clientId: 'c', baseVersion: s.version, edits: [
    { sheetId: 'sheet1', address: 'C1', value: '', formula: '=NOW()' }] });
  assert.equal(rVol.isNoOp, false);
});

test('stale/old broadcast does not create an audit version', () => {
  // Audit versions are created only by the authoritative server on submit.
  // A late/duplicate broadcast is a client-side concept and never reaches
  // the audit log; re-submitting an already-seen batchId is deduped.
  const s = freshServer();
  s.submit({ batchId: 'x1', clientId: 'c', baseVersion: 0, edits: [
    { sheetId: 'sheet1', address: 'A1', value: '2', formula: null }] });
  const total = s.listAudit(0, 100).total;
  // Re-submitting an old batch (as a late/duplicate replay) is idempotent.
  s.submit({ batchId: 'x1', clientId: 'c', baseVersion: 0, edits: [
    { sheetId: 'sheet1', address: 'A1', value: '2', formula: null }] });
  assert.equal(s.listAudit(0, 100).total, total);
});

test('export then re-import preserves entries and replays identically', () => {
  const s = freshServer();
  drive(s);
  s.submit({ batchId: 'b4', clientId: 'c', baseVersion: 3, edits: [
    { sheetId: 'sheet1', address: 'F1', value: '', formula: '=SUM(A1:A2)' }] });

  const exported = s.exportAudit();
  assert.equal(exported.entries.length, 4);
  assert.ok(exported.initialCells.length >= 2);

  const reimported = AuditLog.import(exported);
  const replayed = reimported.replayTo(s.version);
  // Re-imported replay reproduces the same results as the live workbook.
  assert.deepEqual(replayed.getAllComputed(), s.workbook.getAllComputed());
  assert.equal(replayed.contentHash(), s.workbook.contentHash());
  assert.deepEqual(replayed.graphSummary(), s.workbook.graphSummary());
});

test('replay to an intermediate version matches that version content hash', () => {
  const s = freshServer();
  drive(s);
  // The audit entry at v2 recorded the content hash right after v2.
  const hashAtV2 = s.getAudit(2)!.contentHash;
  const replayedV2 = s.auditLog.replayTo(2);
  assert.equal(replayedV2.contentHash(), hashAtV2);
  // And it differs from the final version's hash.
  assert.notEqual(replayedV2.contentHash(), s.workbook.contentHash());
});

test('volatile context is shared within a version across cells', () => {
  const s = freshServer();
  s.submit({ batchId: 'nv', clientId: 'c', baseVersion: 0, edits: [
    { sheetId: 'sheet1', address: 'A1', value: '', formula: '=NOW()' },
    { sheetId: 'sheet1', address: 'A2', value: '', formula: '=NOW()' }] });
  const entry = s.getAudit(s.version)!;
  assert.equal(entry.volatile, true);
  assert.ok(entry.volatileContextTime.length > 0);
  const a1 = entry.nodeSummaries[makeKey('sheet1', 'A1')].after.value;
  const a2 = entry.nodeSummaries[makeKey('sheet1', 'A2')].after.value;
  assert.equal(a1, a2); // one shared context => identical time
});
