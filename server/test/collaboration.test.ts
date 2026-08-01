import { test } from 'node:test';
import assert from 'node:assert/strict';
import { CollaborationServer, CollaborationClient, BatchResult } from '../src/engine/collaboration';
import { makeKey } from '../src/engine/address';

const SHEETS = [{ id: 'sheet1', name: 'Sheet1' }, { id: 'sheet2', name: 'Sheet2' }];

function server() {
  return new CollaborationServer(SHEETS, [
    { sheetId: 'sheet1', address: 'A1', value: '1', formula: null },
    { sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1+1' },
  ]);
}

test('duplicate batchId does not create a second version', () => {
  const s = server();
  const startVersion = s.version;
  const op = { batchId: 'b1', clientId: 'c1', baseVersion: startVersion, edits: [
    { sheetId: 'sheet1', address: 'A1', value: '5', formula: null },
  ] };
  const r1 = s.submit(op);
  const r2 = s.submit(op); // resent duplicate
  assert.equal(r1.version, r2.version);
  assert.equal(s.version, r1.version);
  assert.equal(s.version, startVersion + 1);
});

test('client applies only newer versions; late broadcast is dropped', () => {
  const c = new CollaborationClient('c1');
  const mkResult = (version: number, val: string): BatchResult => ({
    version,
    batchId: `b${version}`,
    clientId: 'other',
    recalculated: [makeKey('sheet1', 'A1')],
    values: { [makeKey('sheet1', 'A1')]: { value: val } },
    cyclic: [],
    cyclePaths: [],
    volatile: false,
  });
  assert.equal(c.applyResult(mkResult(2, '20')), true);
  assert.equal(c.getValue('sheet1', 'A1'), '20');
  // A LATE broadcast for an older version must NOT regress the value.
  assert.equal(c.applyResult(mkResult(1, '10')), false);
  assert.equal(c.getValue('sheet1', 'A1'), '20');
  assert.equal(c.currentVersion, 2);
});

test('duplicate broadcast is idempotent on the client', () => {
  const c = new CollaborationClient('c1');
  const result: BatchResult = {
    version: 3,
    batchId: 'dup',
    clientId: 'other',
    recalculated: [makeKey('sheet1', 'A1')],
    values: { [makeKey('sheet1', 'A1')]: { value: '7' } },
    cyclic: [],
    cyclePaths: [],
    volatile: false,
  };
  assert.equal(c.applyResult(result), true);
  assert.equal(c.applyResult(result), false); // duplicate
  assert.equal(c.currentVersion, 3);
});

test('out-of-order broadcasts converge without value regression', () => {
  const s = server();
  const c = new CollaborationClient('viewer');
  // Server produces v(start+1), v(start+2).
  const start = s.version;
  const rA = s.submit({ batchId: 'A', clientId: 'x', baseVersion: start, edits: [
    { sheetId: 'sheet1', address: 'A1', value: '2', formula: null },
  ] });
  const rB = s.submit({ batchId: 'B', clientId: 'x', baseVersion: rA.version, edits: [
    { sheetId: 'sheet1', address: 'A1', value: '3', formula: null },
  ] });
  // Deliver out of order: newer first, then older.
  c.applyResult(rB);
  c.applyResult(rA);
  assert.equal(c.getValue('sheet1', 'A1'), '3'); // newest wins
  assert.equal(c.getValue('sheet1', 'A2'), '4');
  assert.equal(c.currentVersion, rB.version);
});

test('two clients edit DIFFERENT cells from same base: both merge', () => {
  const s = server();
  const base = s.version;
  const c1 = new CollaborationClient('c1');
  const c2 = new CollaborationClient('c2');
  c1.adoptSnapshot(s.snapshot());
  c2.adoptSnapshot(s.snapshot());

  const op1 = c1.createBatch('c1-1', [{ sheetId: 'sheet1', address: 'A1', value: '10', formula: null }]);
  const op2 = c2.createBatch('c2-1', [{ sheetId: 'sheet1', address: 'B1', value: '99', formula: null }]);
  assert.equal(op1.baseVersion, base);
  assert.equal(op2.baseVersion, base);

  const r1 = s.submit(op1);
  const r2 = s.submit(op2);
  // Broadcast both to both clients.
  for (const r of [r1, r2]) { c1.applyResult(r); c2.applyResult(r); }

  // Different-cell edits both survive.
  assert.equal(s.workbook.getValue('sheet1', 'A1'), '10');
  assert.equal(s.workbook.getValue('sheet1', 'B1'), '99');
  assert.equal(c1.getValue('sheet1', 'B1'), '99');
  assert.equal(c2.getValue('sheet1', 'A1'), '10');
});

test('two clients edit SAME cell from same base: server order decides winner', () => {
  const s = server();
  const base = s.version;
  const c1 = new CollaborationClient('c1');
  const c2 = new CollaborationClient('c2');

  const op1 = c1.createBatch('c1-1', [{ sheetId: 'sheet1', address: 'A1', value: '10', formula: null }]);
  const op2 = c2.createBatch('c2-1', [{ sheetId: 'sheet1', address: 'A1', value: '20', formula: null }]);
  assert.equal(op1.baseVersion, base);
  assert.equal(op2.baseVersion, base);

  // Server serializes: op1 then op2. op2 has the higher version -> winner.
  const r1 = s.submit(op1);
  const r2 = s.submit(op2);
  assert.ok(r2.version > r1.version);

  for (const r of [r1, r2]) { c1.applyResult(r); c2.applyResult(r); }
  assert.equal(s.workbook.getValue('sheet1', 'A1'), '20');
  assert.equal(c1.getValue('sheet1', 'A1'), '20');
  assert.equal(c2.getValue('sheet1', 'A1'), '20');
  // Dependent recomputed against the winner.
  assert.equal(s.workbook.getValue('sheet1', 'A2'), '21');
});

test('reconnect: adopt snapshot then replay only unacknowledged local ops', () => {
  const s = server();
  const c = new CollaborationClient('c1');
  c.adoptSnapshot(s.snapshot());

  // Client makes two local edits.
  const opA = c.createBatch('A', [{ sheetId: 'sheet1', address: 'A1', value: '5', formula: null }]);
  const rA = s.submit(opA);
  c.applyResult(rA); // acknowledged -> removed from pending
  assert.equal(c.pendingOps.length, 0);

  // Second op is submitted but the ACK is lost (client never sees it).
  const opB = c.createBatch('B', [{ sheetId: 'sheet1', address: 'B1', value: '8', formula: null }]);
  s.submit(opB);
  assert.equal(c.pendingOps.length, 1); // still pending on client

  // Simulate reconnect: adopt fresh snapshot from server.
  c.adoptSnapshot(s.snapshot());
  // Replay unacknowledged pending ops. Server dedupes by batchId (idempotent).
  const versionBefore = s.version;
  for (const op of c.pendingOps) {
    const r = s.submit(op);
    c.applyResult(r);
  }
  // No duplicate version created (B was already applied).
  assert.equal(s.version, versionBefore);
  // State is consistent.
  assert.equal(c.getValue('sheet1', 'A1'), '5');
  assert.equal(c.getValue('sheet1', 'B1'), '8');
});

test('catch-up returns only results newer than a given version', () => {
  const s = server();
  const start = s.version;
  const r1 = s.submit({ batchId: 'x1', clientId: 'c', baseVersion: start, edits: [
    { sheetId: 'sheet1', address: 'A1', value: '2', formula: null }] });
  const r2 = s.submit({ batchId: 'x2', clientId: 'c', baseVersion: r1.version, edits: [
    { sheetId: 'sheet1', address: 'A1', value: '3', formula: null }] });
  const missed = s.resultsSince(r1.version);
  assert.equal(missed.length, 1);
  assert.equal(missed[0].version, r2.version);
});

test('server snapshot rebuilds a client that never saw intermediate ops', () => {
  const s = server();
  s.submit({ batchId: 'x1', clientId: 'c', baseVersion: s.version, edits: [
    { sheetId: 'sheet1', address: 'A1', value: '42', formula: null }] });
  const late = new CollaborationClient('late');
  late.adoptSnapshot(s.snapshot());
  assert.equal(late.getValue('sheet1', 'A1'), '42');
  assert.equal(late.getValue('sheet1', 'A2'), '43');
  assert.equal(late.currentVersion, s.version);
});
