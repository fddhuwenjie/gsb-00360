import { describe, it, expect } from 'vitest';
import {
  CalcEngine,
  makeKey,
  CIRCULAR_ERROR,
  type CellChange,
  type SheetInfo,
} from '../src';

const sheets: SheetInfo[] = [
  { id: 's1', name: 'Sheet1' },
  { id: 's2', name: 'Sheet2' },
];

function engine(): CalcEngine {
  return new CalcEngine(sheets);
}

function set(e: CalcEngine, sheetId: string, address: string, formula: string | null, value = '') {
  return e.applyBatch([{ sheetId, address, value, formula }], { now: 1000 });
}

function val(e: CalcEngine, sheetId: string, address: string): string {
  return e.getComputedValue(sheetId, address);
}

describe('CalcEngine - long dependency chain', () => {
  it('recalculates only the downstream chain incrementally', () => {
    const e = engine();
    e.applyBatch([
      { sheetId: 's1', address: 'A1', value: '1', formula: null },
      { sheetId: 's1', address: 'A2', value: '', formula: '=A1+1' },
      { sheetId: 's1', address: 'A3', value: '', formula: '=A2+1' },
      { sheetId: 's1', address: 'A4', value: '', formula: '=A3+1' },
      { sheetId: 's1', address: 'A5', value: '', formula: '=A4+1' },
      { sheetId: 's1', address: 'B1', value: '100', formula: null },
    ]);

    expect(val(e, 's1', 'A5')).toBe('5');

    const result = set(e, 's1', 'A1', null, '10');
    expect(val(e, 's1', 'A2')).toBe('11');
    expect(val(e, 's1', 'A3')).toBe('12');
    expect(val(e, 's1', 'A4')).toBe('13');
    expect(val(e, 's1', 'A5')).toBe('14');
    expect(val(e, 's1', 'B1')).toBe('100');

    const recalculated = new Set(result.recalculatedKeys);
    expect(recalculated.has(makeKey('s1', 'A1'))).toBe(false);
    expect(recalculated.has(makeKey('s1', 'A2'))).toBe(true);
    expect(recalculated.has(makeKey('s1', 'A3'))).toBe(true);
    expect(recalculated.has(makeKey('s1', 'A4'))).toBe(true);
    expect(recalculated.has(makeKey('s1', 'A5'))).toBe(true);
    expect(recalculated.has(makeKey('s1', 'B1'))).toBe(false);
    expect(result.recalculatedKeys.length).toBe(4);
  });

  it('assigns a monotonically increasing calculationVersion', () => {
    const e = engine();
    const r1 = set(e, 's1', 'A1', null, '1');
    const r2 = set(e, 's1', 'A2', '=A1+1');
    const r3 = set(e, 's1', 'A1', null, '5');
    expect(r2.version).toBeGreaterThan(r1.version);
    expect(r3.version).toBeGreaterThan(r2.version);
    expect(e.version).toBe(r3.version);
  });
});

describe('CalcEngine - diamond dependency', () => {
  it('recalculates each node once in topological order', () => {
    const e = engine();
    e.applyBatch([
      { sheetId: 's1', address: 'A1', value: '2', formula: null },
      { sheetId: 's1', address: 'B1', value: '', formula: '=A1*2' },
      { sheetId: 's1', address: 'C1', value: '', formula: '=A1*3' },
      { sheetId: 's1', address: 'D1', value: '', formula: '=B1+C1' },
    ]);
    expect(val(e, 's1', 'D1')).toBe('10');

    const result = set(e, 's1', 'A1', null, '3');
    expect(val(e, 's1', 'B1')).toBe('6');
    expect(val(e, 's1', 'C1')).toBe('9');
    expect(val(e, 's1', 'D1')).toBe('15');

    const counts: Record<string, number> = {};
    for (const k of result.recalculatedKeys) counts[k] = (counts[k] ?? 0) + 1;
    expect(counts[makeKey('s1', 'D1')]).toBe(1);
    expect(counts[makeKey('s1', 'B1')]).toBe(1);
    expect(counts[makeKey('s1', 'C1')]).toBe(1);
  });
});

describe('CalcEngine - cross-sheet references and ranges', () => {
  it('resolves cross-sheet references via stable sheetId (not display name)', () => {
    const e = engine();
    set(e, 's2', 'A1', null, '50');
    set(e, 's1', 'A1', '=Sheet2!A1+10');
    expect(val(e, 's1', 'A1')).toBe('60');

    e.setSheets([{ id: 's1', name: 'Sheet1' }, { id: 's2', name: 'Renamed' }]);
    set(e, 's2', 'A1', null, '60');
    expect(val(e, 's1', 'A1')).toBe('70');

    const graph = e.graph;
    const deps = graph.getDependencies(makeKey('s1', 'A1'));
    expect([...deps]).toContain(makeKey('s2', 'A1'));
  });

  it('supports cross-sheet range SUM', () => {
    const e = engine();
    e.applyBatch([
      { sheetId: 's2', address: 'A1', value: '1', formula: null },
      { sheetId: 's2', address: 'A2', value: '2', formula: null },
      { sheetId: 's2', address: 'A3', value: '3', formula: null },
      { sheetId: 's1', address: 'A1', value: '', formula: '=SUM(Sheet2!A1:A3)' },
    ]);
    expect(val(e, 's1', 'A1')).toBe('6');

    const result = set(e, 's2', 'A2', null, '20');
    expect(val(e, 's1', 'A1')).toBe('24');
    expect(result.recalculatedKeys).toContain(makeKey('s1', 'A1'));
  });
});

describe('CalcEngine - formula changed to constant', () => {
  it('removes dependencies and does not recalculate downstream from old deps', () => {
    const e = engine();
    e.applyBatch([
      { sheetId: 's1', address: 'A1', value: '1', formula: null },
      { sheetId: 's1', address: 'B1', value: '', formula: '=A1+1' },
      { sheetId: 's1', address: 'C1', value: '', formula: '=B1+1' },
    ]);
    expect(val(e, 's1', 'C1')).toBe('3');

    set(e, 's1', 'B1', null, '100');
    expect(val(e, 's1', 'B1')).toBe('100');
    expect(val(e, 's1', 'C1')).toBe('101');

    const deps = e.graph.getDependencies(makeKey('s1', 'B1'));
    expect(deps.size).toBe(0);

    const result = set(e, 's1', 'A1', null, '999');
    expect(val(e, 's1', 'B1')).toBe('100');
    expect(val(e, 's1', 'C1')).toBe('101');
    expect(result.recalculatedKeys).not.toContain(makeKey('s1', 'B1'));
    expect(result.recalculatedKeys).not.toContain(makeKey('s1', 'C1'));
  });
});

describe('CalcEngine - batch paste dependency add/remove', () => {
  it('adds and removes range dependencies in a single atomic batch', () => {
    const e = engine();
    e.applyBatch([
      { sheetId: 's1', address: 'A1', value: '1', formula: null },
      { sheetId: 's1', address: 'A2', value: '2', formula: null },
      { sheetId: 's1', address: 'A3', value: '3', formula: null },
    ]);

    const paste: CellChange[] = [
      { sheetId: 's1', address: 'B1', value: '', formula: '=SUM(A1:A3)' },
      { sheetId: 's1', address: 'B2', value: '', formula: '=A1+A2' },
    ];
    const r1 = e.applyBatch(paste);
    expect(val(e, 's1', 'B1')).toBe('6');
    expect(val(e, 's1', 'B2')).toBe('3');
    expect(r1.version).toBeGreaterThan(0);

    const overwrite: CellChange[] = [
      { sheetId: 's1', address: 'B1', value: '999', formula: null },
      { sheetId: 's1', address: 'B2', value: '999', formula: null },
    ];
    e.applyBatch(overwrite);
    expect(e.graph.getDependencies(makeKey('s1', 'B1')).size).toBe(0);

    const r3 = set(e, 's1', 'A1', null, '100');
    expect(val(e, 's1', 'B1')).toBe('999');
    expect(val(e, 's1', 'B2')).toBe('999');
    expect(r3.recalculatedKeys).not.toContain(makeKey('s1', 'B1'));
  });
});

describe('CalcEngine - cycle detection', () => {
  it('detects a direct cycle and reports the path', () => {
    const e = engine();
    set(e, 's1', 'A1', null, '1');
    const result = e.applyBatch([
      { sheetId: 's1', address: 'A1', value: '', formula: '=A1+1' },
    ]);
    expect(val(e, 's1', 'A1')).toBe(CIRCULAR_ERROR);
    expect(result.cyclePaths.length).toBeGreaterThan(0);
    const path = result.cyclePaths[0];
    expect(path[0]).toBe(makeKey('s1', 'A1'));
    expect(path[path.length - 1]).toBe(makeKey('s1', 'A1'));
  });

  it('detects an indirect cross-sheet cycle and does not block unrelated subgraph', () => {
    const e = engine();
    set(e, 's1', 'A1', '=Sheet2!A1');
    const cycleResult = set(e, 's2', 'A1', '=Sheet1!A1');
    set(e, 's1', 'B1', null, '42');
    set(e, 's1', 'C1', '=B1*2');

    expect(val(e, 's1', 'A1')).toBe(CIRCULAR_ERROR);
    expect(val(e, 's2', 'A1')).toBe(CIRCULAR_ERROR);
    expect(val(e, 's1', 'B1')).toBe('42');
    expect(val(e, 's1', 'C1')).toBe('84');

    expect(cycleResult.cyclePaths.length).toBeGreaterThan(0);
    const allKeys = cycleResult.cyclePaths.flat();
    expect(allKeys.some((k) => k.startsWith('s1::'))).toBe(true);
    expect(allKeys.some((k) => k.startsWith('s2::'))).toBe(true);
  });

  it('detects range self-containment cycle', () => {
    const e = engine();
    const result = e.applyBatch([
      { sheetId: 's1', address: 'A1', value: '1', formula: null },
      { sheetId: 's1', address: 'A2', value: '2', formula: null },
      { sheetId: 's1', address: 'A3', value: '', formula: '=SUM(A1:A3)' },
    ]);
    expect(val(e, 's1', 'A3')).toBe(CIRCULAR_ERROR);
    expect(result.cyclePaths.length).toBeGreaterThan(0);
    expect(val(e, 's1', 'A1')).toBe('1');
    expect(val(e, 's1', 'A2')).toBe('2');
  });
});

describe('CalcEngine - volatile functions', () => {
  it('shares one NOW/TODAY context within a single calculationVersion', () => {
    const e = engine();
    const fixedNow = new Date('2024-06-15T12:00:00Z').getTime();
    e.applyBatch([
      { sheetId: 's1', address: 'A1', value: '', formula: '=NOW()' },
      { sheetId: 's1', address: 'A2', value: '', formula: '=NOW()' },
      { sheetId: 's1', address: 'A3', value: '', formula: '=TODAY()' },
    ], { now: fixedNow });

    expect(val(e, 's1', 'A1')).toBe(String(fixedNow));
    expect(val(e, 's1', 'A2')).toBe(String(fixedNow));
    expect(val(e, 's1', 'A3')).toBe('2024-06-15');
  });

  it('produces distinct timestamps in different versions when time advances', () => {
    const e = engine();
    set(e, 's1', 'A1', '=NOW()');
    const first = val(e, 's1', 'A1');
    const r = e.applyBatch([
      { sheetId: 's1', address: 'A1', value: '', formula: '=NOW()' },
    ], { now: 9999999 });
    const second = val(e, 's1', 'A1');
    expect(second).not.toBe(first);
    expect(r.version).toBeGreaterThan(0);
  });
});

describe('CalcEngine - affected set and dependency edges', () => {
  it('reports correct transitive affected count and dependency edges', () => {
    const e = engine();
    e.applyBatch([
      { sheetId: 's1', address: 'A1', value: '1', formula: null },
      { sheetId: 's1', address: 'A2', value: '', formula: '=A1' },
      { sheetId: 's1', address: 'A3', value: '', formula: '=A2' },
      { sheetId: 's1', address: 'A4', value: '', formula: '=A3' },
    ]);
    const r = set(e, 's1', 'A1', null, '5');
    expect(r.affectedCount).toBe(4);

    const deps = e.graph.getDependencies(makeKey('s1', 'A3'));
    expect([...deps]).toEqual([makeKey('s1', 'A2')]);
    const dependents = e.graph.getDependents(makeKey('s1', 'A1'));
    expect(dependents.has(makeKey('s1', 'A2'))).toBe(true);
  });
});
