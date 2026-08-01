import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, CellEdit } from '../src/engine/workbook';

/**
 * Performance scenario: build a workbook with well over 10,000 formula cells
 * and compare a full recalculation against a single incremental edit. The test
 * asserts that the incremental path touches only the true transitive downstream
 * (a tiny fraction of the sheet) and reports the real measured numbers.
 */
test('performance: 10k+ formula cells, full vs incremental recalc', () => {
  const COLS = 40;
  const ROWS = 300; // 40 * 300 = 12,000 cells; ~11,960 are formulas
  const colLetter = (c: number): string => {
    let s = '';
    let i = c;
    while (i >= 0) { s = String.fromCharCode(65 + (i % 26)) + s; i = Math.floor(i / 26) - 1; }
    return s;
  };

  const wb = new Workbook([{ id: 'sheet1', name: 'Sheet1' }]);
  const edits: CellEdit[] = [];
  // Column A is a chain of constants+formulas; every other column depends on
  // the cell to its left, so a change in A ripples across the whole row-band.
  for (let r = 1; r <= ROWS; r++) {
    edits.push({ sheetId: 'sheet1', address: `A${r}`, value: String(r), formula: null });
    for (let c = 1; c < COLS; c++) {
      const cur = `${colLetter(c)}${r}`;
      const left = `${colLetter(c - 1)}${r}`;
      edits.push({ sheetId: 'sheet1', address: cur, value: '', formula: `=${left}+1` });
    }
  }

  const totalFormulas = ROWS * (COLS - 1);
  assert.ok(totalFormulas >= 10000, `expected >=10k formulas, got ${totalFormulas}`);

  const tLoadStart = performance.now();
  wb.load(edits);
  const tFullStart = performance.now();
  const full = wb.fullRecalculate();
  const fullMs = performance.now() - tFullStart;
  const loadMs = tFullStart - tLoadStart;

  // Sanity: last column of row 1 == A1(=1) + 39 increments.
  assert.equal(wb.getValue('sheet1', `${colLetter(COLS - 1)}1`), String(1 + (COLS - 1)));

  // Incremental: change a single cell in column A of ONE row.
  const tIncStart = performance.now();
  const r = wb.applyBatch([{ sheetId: 'sheet1', address: 'A150', value: '1000', formula: null }]);
  const incMs = performance.now() - tIncStart;

  // Only that row's band (A150 + its 39 downstream formulas) should recompute.
  assert.equal(r.recalculated.length, COLS, `incremental recalc touched ${r.recalculated.length} nodes`);
  assert.equal(wb.getValue('sheet1', `${colLetter(COLS - 1)}150`), String(1000 + (COLS - 1)));

  console.log('\n=== PERFORMANCE REPORT ===');
  console.log(`Total cells:            ${ROWS * COLS}`);
  console.log(`Formula cells:          ${totalFormulas}`);
  console.log(`Initial load:           ${loadMs.toFixed(2)} ms`);
  console.log(`Full recalculation:     ${fullMs.toFixed(2)} ms (${full.count} nodes)`);
  console.log(`Incremental edit:       ${incMs.toFixed(2)} ms (${r.recalculated.length} nodes recomputed)`);
  console.log(`Incremental speedup:    ${(fullMs / Math.max(incMs, 0.001)).toFixed(1)}x fewer time, ` +
    `${(full.count / r.recalculated.length).toFixed(1)}x fewer nodes`);
  console.log('==========================\n');

  // The whole point: incremental recomputes a tiny fraction of the sheet.
  assert.ok(r.recalculated.length < full.count / 100,
    'incremental recalc must touch far fewer nodes than a full recalc');
});
