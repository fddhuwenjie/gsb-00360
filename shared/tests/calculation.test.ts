import { describe, it } from 'node:test';
import assert from 'node:assert';
import { CalculationEngine } from '../src/calculationEngine';
import type { SheetLike } from '../src/types';

function makeEmptySheet(id: string, name: string): SheetLike {
  return { id, name, cells: {} };
}

describe('dependency graph and incremental recalculation', () => {
  it('long chain recalculates all downstream and only downstream', () => {
    const sheet = makeEmptySheet('s1', 'Sheet1');
    sheet.cells['A1'] = { value: '1', formula: null };
    sheet.cells['A2'] = { value: '', formula: '=A1+1' };
    sheet.cells['A3'] = { value: '', formula: '=A2+1' };
    sheet.cells['A4'] = { value: '', formula: '=A3+1' };
    sheet.cells['A5'] = { value: '', formula: '=A4+1' };
    sheet.cells['B1'] = { value: '100', formula: null };

    const engine = new CalculationEngine();
    engine.upsertSheet(sheet);
    engine.loadSheets([sheet]);
    const initial = engine.recalculateAll();

    assert.strictEqual(initial.calculationVersion, 1);
    assert.strictEqual(engine.getValue('s1!A5'), '5');

    engine.setCell('s1', 'A1', '10', null);
    const incremental = engine.recalculate(['s1!A1']);

    assert.strictEqual(engine.getValue('s1!A5'), '14');
    const recalcSet = new Set(incremental.recalculatedKeys);
    assert.ok(recalcSet.has('s1!A2'));
    assert.ok(recalcSet.has('s1!A3'));
    assert.ok(recalcSet.has('s1!A4'));
    assert.ok(recalcSet.has('s1!A5'));
    assert.ok(!recalcSet.has('s1!B1'), 'unrelated cell must not be recalculated');
    assert.strictEqual(incremental.calculationVersion, 2);
  });

  it('diamond dependency recalculates merge node once', () => {
    const sheet = makeEmptySheet('s1', 'Sheet1');
    sheet.cells['A1'] = { value: '2', formula: null };
    sheet.cells['B1'] = { value: '', formula: '=A1*2' };
    sheet.cells['C1'] = { value: '', formula: '=A1*3' };
    sheet.cells['D1'] = { value: '', formula: '=B1+C1' };

    const engine = new CalculationEngine();
    engine.upsertSheet(sheet);
    engine.loadSheets([sheet]);
    engine.recalculateAll();
    assert.strictEqual(engine.getValue('s1!D1'), '10');

    engine.setCell('s1', 'A1', '3', null);
    const result = engine.recalculate(['s1!A1']);

    const d1Count = result.recalculatedKeys.filter((k) => k === 's1!D1').length;
    assert.strictEqual(d1Count, 1, 'diamond merge node D1 must be evaluated once');
    assert.strictEqual(engine.getValue('s1!D1'), '15');
  });

  it('cross-sheet range references are resolved by stable sheet id', () => {
    const s1 = makeEmptySheet('sheet-alpha', 'Sales');
    const s2 = makeEmptySheet('sheet-beta', 'Summary');
    s1.cells['A1'] = { value: '10', formula: null };
    s1.cells['A2'] = { value: '20', formula: null };
    s1.cells['A3'] = { value: '30', formula: null };
    s2.cells['A1'] = { value: '', formula: '=SUM(Sales!A1:A3)' };

    const engine = new CalculationEngine();
    engine.loadSheets([s1, s2]);
    engine.recalculateAll();
    assert.strictEqual(engine.getValue('sheet-beta!A1'), '60');

    engine.updateSheetName('sheet-alpha', 'RenamedSales');
    const setResult = engine.setCell('sheet-alpha', 'A2', '25', null);
    const result = engine.recalculate(['sheet-alpha!A2', ...setResult.affectedDependents]);
    assert.strictEqual(engine.getValue('sheet-beta!A1'), '65');
    assert.ok(result.recalculatedKeys.includes('sheet-beta!A1'));
  });

  it('converting formula to constant removes dependencies and does not recalculate old downstream', () => {
    const sheet = makeEmptySheet('s1', 'Sheet1');
    sheet.cells['A1'] = { value: '1', formula: null };
    sheet.cells['A2'] = { value: '', formula: '=A1+1' };
    sheet.cells['A3'] = { value: '', formula: '=A2+1' };

    const engine = new CalculationEngine();
    engine.loadSheets([sheet]);
    engine.recalculateAll();
    assert.strictEqual(engine.getValue('s1!A3'), '3');

    const setResult = engine.setCell('s1', 'A2', '100', null);
    engine.recalculate(['s1!A2', ...setResult.affectedDependents]);

    assert.strictEqual(engine.getValue('s1!A2'), '100');
    assert.strictEqual(engine.getValue('s1!A3'), '101');

    const setResult2 = engine.setCell('s1', 'A1', '999', null);
    const result = engine.recalculate(['s1!A1', ...setResult2.affectedDependents]);
    assert.ok(!result.recalculatedKeys.includes('s1!A2'), 'A2 is now a constant and must not recalc');
    assert.strictEqual(engine.getValue('s1!A3'), '101');
    assert.ok(!engine.graph.getDependencies('s1!A2').length);
  });

  it('batch paste adds and removes dependencies in one atomic version', () => {
    const sheet = makeEmptySheet('s1', 'Sheet1');
    sheet.cells['A1'] = { value: '1', formula: null };
    sheet.cells['A2'] = { value: '2', formula: null };
    sheet.cells['A3'] = { value: '', formula: '=A1+A2' };
    sheet.cells['B1'] = { value: '10', formula: null };
    sheet.cells['B2'] = { value: '20', formula: null };

    const engine = new CalculationEngine();
    engine.loadSheets([sheet]);
    engine.recalculateAll();

    engine.setCell('s1', 'A1', '=B1', '=B1');
    engine.setCell('s1', 'A2', '=B2', '=B2');
    const result = engine.recalculate(['s1!A1', 's1!A2']);
    assert.strictEqual(engine.getValue('s1!A3'), '30');
    assert.strictEqual(result.calculationVersion, 2);
    assert.deepStrictEqual(
      engine.graph.getDependencies('s1!A1').sort(),
      ['s1!B1']
    );
    assert.deepStrictEqual(
      engine.graph.getDependencies('s1!A2').sort(),
      ['s1!B2']
    );
  });

  it('volatile NOW/TODAY share one context within a single calculationVersion', () => {
    const sheet = makeEmptySheet('s1', 'Sheet1');
    sheet.cells['A1'] = { value: '', formula: '=NOW()' };
    sheet.cells['A2'] = { value: '', formula: '=NOW()' };
    sheet.cells['A3'] = { value: '', formula: '=TODAY()' };
    sheet.cells['A4'] = { value: '', formula: '=TODAY()' };

    const fixedNow = new Date('2025-03-15T12:30:45.000Z');
    const engine = new CalculationEngine({ now: fixedNow });
    engine.loadSheets([sheet]);
    const result = engine.recalculateAll();

    assert.strictEqual(engine.getValue('s1!A1'), engine.getValue('s1!A2'));
    assert.strictEqual(engine.getValue('s1!A3'), engine.getValue('s1!A4'));
    assert.strictEqual(engine.getValue('s1!A3'), '2025-03-15');
    assert.strictEqual(result.calculationVersion, 1);
  });
});
