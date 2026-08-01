import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../src/engine/workbook';
import { makeKey } from '../src/engine/address';

function wbWith(sheets = [{ id: 'sheet1', name: 'Sheet1' }, { id: 'sheet2', name: 'Sheet2' }]) {
  return new Workbook(sheets);
}

test('long dependency chain: only transitive downstream recomputes in order', () => {
  const wb = wbWith();
  const edits = [{ sheetId: 'sheet1', address: 'A1', value: '1', formula: null as string | null }];
  // A2=A1+1, A3=A2+1, ... A50=A49+1  (49-long chain)
  for (let i = 2; i <= 50; i++) {
    edits.push({ sheetId: 'sheet1', address: `A${i}`, value: '', formula: `=A${i - 1}+1` });
  }
  wb.load(edits);
  assert.equal(wb.getValue('sheet1', 'A50'), '50');

  const r = wb.applyBatch([{ sheetId: 'sheet1', address: 'A1', value: '100', formula: null }]);
  // Every node A1..A50 must recompute, in strict chain order.
  assert.equal(r.recalculated.length, 50);
  assert.deepEqual(r.recalculated[0], makeKey('sheet1', 'A1'));
  assert.deepEqual(r.recalculated[1], makeKey('sheet1', 'A2'));
  assert.equal(wb.getValue('sheet1', 'A50'), '149');
  assert.ok(r.version > 0);
});

test('editing a leaf does NOT recompute unrelated cells', () => {
  const wb = wbWith();
  wb.load([
    { sheetId: 'sheet1', address: 'A1', value: '1', formula: null },
    { sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1+1' },
    { sheetId: 'sheet1', address: 'B1', value: '5', formula: null },
    { sheetId: 'sheet1', address: 'B2', value: '', formula: '=B1+1' },
  ]);
  const r = wb.applyBatch([{ sheetId: 'sheet1', address: 'A1', value: '9', formula: null }]);
  // Only A1 and A2 should recompute; B1/B2 untouched.
  assert.deepEqual(r.recalculated.sort(), [makeKey('sheet1', 'A1'), makeKey('sheet1', 'A2')].sort());
  assert.ok(!r.recalculated.includes(makeKey('sheet1', 'B2')));
});

test('diamond dependency recomputes shared node once', () => {
  const wb = wbWith();
  wb.load([
    { sheetId: 'sheet1', address: 'A1', value: '10', formula: null },
    { sheetId: 'sheet1', address: 'B1', value: '', formula: '=A1*2' },
    { sheetId: 'sheet1', address: 'C1', value: '', formula: '=A1+5' },
    { sheetId: 'sheet1', address: 'D1', value: '', formula: '=B1+C1' },
  ]);
  const r = wb.applyBatch([{ sheetId: 'sheet1', address: 'A1', value: '20', formula: null }]);
  // D1 appears exactly once and after both B1 and C1.
  const dIdx = r.recalculated.indexOf(makeKey('sheet1', 'D1'));
  const bIdx = r.recalculated.indexOf(makeKey('sheet1', 'B1'));
  const cIdx = r.recalculated.indexOf(makeKey('sheet1', 'C1'));
  assert.equal(r.recalculated.filter((k) => k === makeKey('sheet1', 'D1')).length, 1);
  assert.ok(dIdx > bIdx && dIdx > cIdx);
  assert.equal(wb.getValue('sheet1', 'D1'), String(20 * 2 + (20 + 5)));
});

test('cross-sheet range dependency and edges', () => {
  const wb = wbWith();
  wb.load([
    { sheetId: 'sheet1', address: 'A1', value: '1', formula: null },
    { sheetId: 'sheet1', address: 'A2', value: '2', formula: null },
    { sheetId: 'sheet1', address: 'A3', value: '3', formula: null },
    { sheetId: 'sheet2', address: 'B1', value: '', formula: '=SUM(Sheet1!A1:A3)' },
  ]);
  assert.equal(wb.getValue('sheet2', 'B1'), '6');
  // Edges must be keyed by stable sheetId::address, one per range cell.
  assert.deepEqual(wb.getDependencies('sheet2', 'B1'), [
    makeKey('sheet1', 'A1'),
    makeKey('sheet1', 'A2'),
    makeKey('sheet1', 'A3'),
  ]);
  // Editing a cell inside the range on sheet1 recomputes sheet2!B1.
  const r = wb.applyBatch([{ sheetId: 'sheet1', address: 'A2', value: '20', formula: null }]);
  assert.ok(r.recalculated.includes(makeKey('sheet2', 'B1')));
  assert.equal(wb.getValue('sheet2', 'B1'), '24');
});

test('sheet rename does not break dependencies (stable ids)', () => {
  const wb = wbWith();
  wb.load([
    { sheetId: 'sheet1', address: 'A1', value: '5', formula: null },
    { sheetId: 'sheet2', address: 'B1', value: '', formula: '=Sheet1!A1*2' },
  ]);
  assert.equal(wb.getValue('sheet2', 'B1'), '10');
  // Rename Sheet1's display name; stable id is unchanged.
  wb.registerSheet({ id: 'sheet1', name: 'Renamed' });
  const r = wb.applyBatch([{ sheetId: 'sheet1', address: 'A1', value: '7', formula: null }]);
  assert.ok(r.recalculated.includes(makeKey('sheet2', 'B1')));
  assert.equal(wb.getValue('sheet2', 'B1'), '14');
});

test('formula replaced by constant removes dependency edges', () => {
  const wb = wbWith();
  wb.load([
    { sheetId: 'sheet1', address: 'A1', value: '1', formula: null },
    { sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1+1' },
    { sheetId: 'sheet1', address: 'A3', value: '', formula: '=A2+1' },
  ]);
  assert.deepEqual(wb.getDependencies('sheet1', 'A2'), [makeKey('sheet1', 'A1')]);
  // Turn A2 into a constant.
  wb.applyBatch([{ sheetId: 'sheet1', address: 'A2', value: '100', formula: null }]);
  assert.deepEqual(wb.getDependencies('sheet1', 'A2'), []);
  assert.equal(wb.getValue('sheet1', 'A3'), '101');
  // Now editing A1 must NOT recompute A2 (edge gone), so A3 stays.
  const r = wb.applyBatch([{ sheetId: 'sheet1', address: 'A1', value: '50', formula: null }]);
  assert.ok(!r.recalculated.includes(makeKey('sheet1', 'A2')));
  assert.equal(wb.getValue('sheet1', 'A2'), '100');
  assert.equal(wb.getValue('sheet1', 'A3'), '101');
});

test('batch paste adds and removes dependencies correctly', () => {
  const wb = wbWith();
  wb.load([
    { sheetId: 'sheet1', address: 'A1', value: '1', formula: null },
    { sheetId: 'sheet1', address: 'A2', value: '2', formula: null },
    { sheetId: 'sheet1', address: 'A3', value: '3', formula: null },
  ]);
  // Paste a block of formulas in one atomic batch.
  const r = wb.applyBatch([
    { sheetId: 'sheet1', address: 'B1', value: '', formula: '=A1*10' },
    { sheetId: 'sheet1', address: 'B2', value: '', formula: '=A2*10' },
    { sheetId: 'sheet1', address: 'B3', value: '', formula: '=A3*10' },
    { sheetId: 'sheet1', address: 'C1', value: '', formula: '=SUM(B1:B3)' },
  ]);
  assert.equal(r.version, 1);
  assert.equal(wb.getValue('sheet1', 'C1'), '60');
  assert.deepEqual(wb.getDependencies('sheet1', 'C1'), [
    makeKey('sheet1', 'B1'),
    makeKey('sheet1', 'B2'),
    makeKey('sheet1', 'B3'),
  ]);
  // Overwrite B2 with a constant via paste; edge B2<-A2 must vanish.
  wb.applyBatch([{ sheetId: 'sheet1', address: 'B2', value: '999', formula: null }]);
  assert.deepEqual(wb.getDependencies('sheet1', 'B2'), []);
  assert.equal(wb.getValue('sheet1', 'C1'), String(10 + 999 + 30));
});

test('direct cycle returns full locatable path and uniform error', () => {
  const wb = wbWith();
  const r = wb.applyBatch([
    { sheetId: 'sheet1', address: 'A1', value: '', formula: '=A2' },
    { sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1' },
  ]);
  assert.deepEqual(r.cyclic.sort(), [makeKey('sheet1', 'A1'), makeKey('sheet1', 'A2')].sort());
  assert.equal(wb.getComputed('sheet1', 'A1')?.error, '#CIRCULAR!');
  assert.equal(wb.getComputed('sheet1', 'A2')?.error, '#CIRCULAR!');
  assert.ok(r.cyclePaths.length >= 1);
  const path = r.cyclePaths[0];
  // Path must close on itself.
  assert.equal(path[0], path[path.length - 1]);
});

test('cross-sheet indirect cycle detected with full path', () => {
  const wb = wbWith();
  const r = wb.applyBatch([
    { sheetId: 'sheet1', address: 'A1', value: '', formula: '=Sheet2!B1+1' },
    { sheetId: 'sheet2', address: 'B1', value: '', formula: '=Sheet1!A1+1' },
  ]);
  assert.ok(r.cyclic.includes(makeKey('sheet1', 'A1')));
  assert.ok(r.cyclic.includes(makeKey('sheet2', 'B1')));
  const path = r.cyclePaths[0];
  assert.ok(path.includes(makeKey('sheet1', 'A1')));
  assert.ok(path.includes(makeKey('sheet2', 'B1')));
});

test('range self-inclusion cycle detected', () => {
  const wb = wbWith();
  // A1 sums a range that contains A1 itself.
  const r = wb.applyBatch([
    { sheetId: 'sheet1', address: 'A1', value: '', formula: '=SUM(A1:A3)' },
    { sheetId: 'sheet1', address: 'A2', value: '2', formula: null },
    { sheetId: 'sheet1', address: 'A3', value: '3', formula: null },
  ]);
  assert.ok(r.cyclic.includes(makeKey('sheet1', 'A1')));
  assert.equal(wb.getComputed('sheet1', 'A1')?.error, '#CIRCULAR!');
});

test('cycle does not block unrelated subgraph', () => {
  const wb = wbWith();
  const r = wb.applyBatch([
    { sheetId: 'sheet1', address: 'A1', value: '', formula: '=A2' },
    { sheetId: 'sheet1', address: 'A2', value: '', formula: '=A1' },
    { sheetId: 'sheet1', address: 'B1', value: '4', formula: null },
    { sheetId: 'sheet1', address: 'B2', value: '', formula: '=B1*3' },
  ]);
  // Unrelated B2 still computes correctly despite the A1/A2 cycle.
  assert.equal(wb.getValue('sheet1', 'B2'), '12');
  assert.ok(!r.cyclic.includes(makeKey('sheet1', 'B2')));
});

test('volatile functions share one evaluation context per version', () => {
  const wb = wbWith();
  wb.applyBatch([
    { sheetId: 'sheet1', address: 'A1', value: '', formula: '=NOW()' },
    { sheetId: 'sheet1', address: 'A2', value: '', formula: '=NOW()' },
    { sheetId: 'sheet1', address: 'A3', value: '', formula: '=NOW()' },
  ]);
  // All NOW() in the same version must be identical.
  assert.equal(wb.getValue('sheet1', 'A1'), wb.getValue('sheet1', 'A2'));
  assert.equal(wb.getValue('sheet1', 'A2'), wb.getValue('sheet1', 'A3'));
});

test('calculationVersion increases monotonically per batch', () => {
  const wb = wbWith();
  const v1 = wb.applyBatch([{ sheetId: 'sheet1', address: 'A1', value: '1', formula: null }]).version;
  const v2 = wb.applyBatch([{ sheetId: 'sheet1', address: 'A1', value: '2', formula: null }]).version;
  const v3 = wb.applyBatch([{ sheetId: 'sheet1', address: 'A1', value: '3', formula: null }]).version;
  assert.ok(v1 < v2 && v2 < v3);
});
