import { describe, it } from 'node:test';
import assert from 'node:assert';
import { CalculationEngine } from '../src/calculationEngine';
import type { SheetLike } from '../src/types';

function sheet(id: string, name: string, cells: Record<string, { value: string; formula: string | null }>): SheetLike {
  return { id, name, cells };
}

describe('cycle detection', () => {
  it('detects direct cycle and returns complete locatable path', () => {
    const s = sheet('s1', 'S1', {
      A1: { value: '', formula: '=B1' },
      B1: { value: '', formula: '=A1' },
    });
    const engine = new CalculationEngine();
    engine.loadSheets([s]);
    const result = engine.recalculateAll();

    assert.ok(result.cycles.length >= 1, 'must report at least one cycle');
    const cycle = result.cycles[0];
    assert.ok(cycle.path.length >= 3, 'cycle path must include start and return edge');
    assert.ok(cycle.path[0] === cycle.path[cycle.path.length - 1], 'cycle path must be closed');
    assert.strictEqual(engine.getError('s1!A1'), '#CIRCULAR!');
    assert.strictEqual(engine.getError('s1!B1'), '#CIRCULAR!');
  });

  it('detects indirect cross-sheet cycle but leaves unrelated subgraph usable', () => {
    const s1 = sheet('s1', 'Sheet1', {
      A1: { value: '', formula: "=Sheet2!A1" },
      A2: { value: '42', formula: null },
      A3: { value: '', formula: '=A2*2' },
    });
    const s2 = sheet('s2', 'Sheet2', {
      A1: { value: '', formula: '=Sheet1!A1' },
    });
    const engine = new CalculationEngine();
    engine.loadSheets([s1, s2]);
    const result = engine.recalculateAll();

    assert.ok(result.cycles.length >= 1);
    const allNodes = result.cycles.flatMap((c) => c.nodes);
    assert.ok(allNodes.includes('s1!A1'));
    assert.ok(allNodes.includes('s2!A1'));
    assert.strictEqual(engine.getError('s1!A1'), '#CIRCULAR!');
    assert.strictEqual(engine.getError('s2!A1'), '#CIRCULAR!');
    assert.strictEqual(engine.getValue('s1!A3'), '84', 'unrelated formula must still calculate');
    assert.strictEqual(engine.getError('s1!A3'), undefined);
  });

  it('detects range self-containment cycle', () => {
    const s = sheet('s1', 'S1', {
      A1: { value: '1', formula: null },
      A2: { value: '2', formula: null },
      A3: { value: '', formula: '=SUM(A1:A3)' },
    });
    const engine = new CalculationEngine();
    engine.loadSheets([s]);
    const result = engine.recalculateAll();

    assert.ok(result.cycles.length >= 1, 'self-contained range must be detected as a cycle');
    const nodes = result.cycles.flatMap((c) => c.nodes);
    assert.ok(nodes.includes('s1!A3'));
    assert.strictEqual(engine.getError('s1!A3'), '#CIRCULAR!');
  });
});
