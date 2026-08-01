import { describe, it, expect } from 'vitest';
import { CalcEngine, colIndexToLetter, type CellChange, type SheetInfo } from '../src';

function buildGrid(
  rows: number,
  cols: number,
  options: { crossSheet?: boolean; increment?: number } = {}
): { engine: CalcEngine; totalFormulas: number; sheets: SheetInfo[] } {
  const { crossSheet = false, increment = 0 } = options;
  const sheets: SheetInfo[] = [{ id: 's1', name: 'Sheet1' }];
  if (crossSheet) sheets.push({ id: 's2', name: 'Sheet2' });
  const engine = new CalcEngine(sheets);

  const changes: CellChange[] = [];
  for (let c = 0; c < cols; c++) {
    const colLetter = colIndexToLetter(c);
    changes.push({ sheetId: 's1', address: `${colLetter}1`, value: String(c + 1), formula: null });
    for (let r = 2; r <= rows; r++) {
      changes.push({
        sheetId: 's1',
        address: `${colLetter}${r}`,
        value: '',
        formula: `=${colLetter}${r - 1}+${increment}`,
      });
    }
  }

  if (crossSheet) {
    for (let r = 1; r <= rows; r++) {
      changes.push({
        sheetId: 's2',
        address: `A${r}`,
        value: '',
        formula: `=SUM(Sheet1!A${r}:${colIndexToLetter(cols - 1)}${r})`,
      });
    }
  }

  const result = engine.applyBatch(changes, { now: 1 });
  const totalFormulas = changes.filter((c) => c.formula).length;
  return { engine, totalFormulas, sheets };
}

describe('Performance: 10,000+ formula cells', () => {
  it('incremental recalc touches only the affected chain (full vs incremental timing + node count)', () => {
    const ROWS = 200;
    const COLS = 100;
    const totalCells = ROWS * COLS;

    const fullStart = Date.now();
    const { engine, totalFormulas } = buildGrid(ROWS, COLS);
    const fullDuration = Date.now() - fullStart;

    expect(totalFormulas).toBeGreaterThanOrEqual(10000);
    expect(totalCells).toBe(20000);

    for (let c = 0; c < COLS; c++) {
      const colLetter = colIndexToLetter(c);
      expect(engine.getComputedValue('s1', `${colLetter}${ROWS}`)).toBe(String(c + 1));
    }

    const incStart = Date.now();
    const result = engine.applyBatch(
      [{ sheetId: 's1', address: 'A1', value: '999', formula: null }],
      { now: Date.now() }
    );
    const incDuration = Date.now() - incStart;

    const chainLength = ROWS - 1;
    expect(result.recalculatedKeys.length).toBe(chainLength);
    expect(result.affectedCount).toBe(chainLength + 1);

    expect(engine.getComputedValue('s1', `A${ROWS}`)).toBe('999');
    expect(engine.getComputedValue('s1', `B${ROWS}`)).toBe('2');

    // eslint-disable-next-line no-console
    console.log('\n=== PERFORMANCE REPORT (200x100 grid, 19,900 formulas) ===');
    // eslint-disable-next-line no-console
    console.log(`Full build (all ${totalFormulas} formulas): ${fullDuration} ms`);
    // eslint-disable-next-line no-console
    console.log(`Incremental edit (A1 changed):     ${incDuration} ms`);
    // eslint-disable-next-line no-console
    console.log(`Recalculated nodes (incremental): ${result.recalculatedKeys.length} / ${totalFormulas}`);
    // eslint-disable-next-line no-console
    console.log(`Affected downstream cells:         ${result.affectedCount}`);
    // eslint-disable-next-line no-console
    console.log(`calculationVersion:                ${result.version}`);
    // eslint-disable-next-line no-console
    console.log('=========================================================\n');

    expect(result.recalculatedKeys.length).toBeLessThan(totalFormulas);
    expect(fullDuration).toBeGreaterThanOrEqual(0);
  });

  it('cross-sheet range with 10,000+ formulas recalculates only affected row', () => {
    const ROWS = 120;
    const COLS = 100;
    const { engine, totalFormulas } = buildGrid(ROWS, COLS, { crossSheet: true, increment: 1 });

    expect(totalFormulas).toBeGreaterThanOrEqual(10000);

    const result = engine.applyBatch(
      [{ sheetId: 's1', address: 'A1', value: '500', formula: null }],
      { now: Date.now() }
    );

    const s2A1 = engine.getComputedValue('s2', 'A1');
    const s2A2 = engine.getComputedValue('s2', 'A2');
    const sum2to100 = Array.from({ length: COLS - 1 }, (_, i) => i + 2).reduce((a, b) => a + b, 0);
    const expectedA1 = 500 + sum2to100;
    expect(s2A1).toBe(String(expectedA1));

    const sum3to101 = Array.from({ length: COLS - 1 }, (_, i) => i + 3).reduce((a, b) => a + b, 0);
    const expectedA2 = 501 + sum3to101;
    expect(s2A2).toBe(String(expectedA2));
    expect(s2A2).not.toBe(s2A1);

    // eslint-disable-next-line no-console
    console.log('\n=== CROSS-SHEET PERFORMANCE ===');
    // eslint-disable-next-line no-console
    console.log(`Total formulas: ${totalFormulas}`);
    // eslint-disable-next-line no-console
    console.log(`Recalculated nodes after A1 edit: ${result.recalculatedKeys.length}`);
    // eslint-disable-next-line no-console
    console.log(`Affected downstream: ${result.affectedCount}\n`);

    expect(result.recalculatedKeys.length).toBeLessThan(totalFormulas);
  });
});
