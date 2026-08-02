import { describe, it } from 'node:test';
import assert from 'node:assert';
import { CalculationEngine } from '../src/calculationEngine';
import { colIndexToLetter } from '../src/cellRef';
import type { SheetLike } from '../src/types';

describe('performance scenario with 10000+ formula cells', () => {
  it('incremental recalculation touches only the affected chain', () => {
    const ROWS = 200;
    const CHAIN_COLS = 10;
    const INDEPENDENT_COLS = 45;
    const cells: Record<string, { value: string; formula: string | null }> = {};

    cells['A1'] = { value: '1', formula: null };
    for (let r = 2; r <= ROWS; r++) {
      cells[`A${r}`] = { value: '', formula: `=A${r - 1}+1` };
    }

    for (let c = 1; c < CHAIN_COLS; c++) {
      const letter = colIndexToLetter(c);
      const prevLetter = colIndexToLetter(c - 1);
      cells[`${letter}1`] = { value: '', formula: `=${prevLetter}1+0` };
      for (let r = 2; r <= ROWS; r++) {
        cells[`${letter}${r}`] = { value: '', formula: `=${letter}${r - 1}+${prevLetter}${r}` };
      }
    }

    for (let c = CHAIN_COLS; c < CHAIN_COLS + INDEPENDENT_COLS; c++) {
      const letter = colIndexToLetter(c);
      for (let r = 1; r <= ROWS; r++) {
        cells[`${letter}${r}`] = { value: '', formula: `=${r}*${c + 1}` };
      }
    }

    let formulaCount = 0;
    for (const cell of Object.values(cells)) {
      if (cell.formula) formulaCount++;
    }

    const sheet: SheetLike = { id: 'perf', name: 'Perf', cells };
    assert.ok(formulaCount >= 10000, `test setup must contain >=10000 formulas, got ${formulaCount}`);

    const engine = new CalculationEngine();
    engine.loadSheets([sheet]);

    const fullStart = Date.now();
    const fullResult = engine.recalculateAll();
    const fullDuration = Date.now() - fullStart;

    assert.strictEqual(fullResult.recalculatedKeys.length, formulaCount);

    engine.setCell('perf', 'A1', '2', null);
    const allAffected = engine.graph.getTransitiveDependents(['perf!A1']);
    const incrStart = Date.now();
    const incrResult = engine.recalculate(['perf!A1', ...allAffected.keys]);
    const incrDuration = Date.now() - incrStart;

    assert.ok(
      incrResult.recalculatedKeys.length < fullResult.recalculatedKeys.length,
      `incremental (${incrResult.recalculatedKeys.length}) must be less than full (${fullResult.recalculatedKeys.length})`
    );

    console.log('\n=== PERFORMANCE REPORT ===');
    console.log(`Total formula cells: ${formulaCount}`);
    console.log(`Full recalculation: ${fullResult.durationMs}ms (engine-measured), wall clock ${fullDuration}ms`);
    console.log(`Incremental recalculation: ${incrResult.durationMs}ms (engine-measured), wall clock ${incrDuration}ms`);
    console.log(`Nodes recalculated (full): ${fullResult.recalculatedKeys.length}`);
    console.log(`Nodes recalculated (incremental): ${incrResult.recalculatedKeys.length}`);
    console.log(`Ratio (incremental/full): ${(incrResult.recalculatedKeys.length / formulaCount).toFixed(4)}`);
    console.log('==========================\n');
  });
});
