import { describe, expect, it } from 'vitest';
import { CalcEngine } from '../engine';
import { posToAddr } from '../refs';

function time<T>(fn: () => T): { result: T; ms: number } {
  const start = performance.now();
  const result = fn();
  return { result, ms: performance.now() - start };
}

describe('性能场景：10,000 公式单元格', () => {
  it('全量 vs 增量重算', () => {
    // ---------- 场景 1：单条 10,000 节点长链 ----------
    const chainCells: Record<string, { value: string; formula: string | null }> = {
      A1: { value: '1', formula: null },
    };
    const CHAIN = 10_000;
    for (let i = 2; i <= CHAIN; i++) {
      chainCells[`A${i}`] = { value: '', formula: `=A${i - 1}+1` };
    }

    const engine = new CalcEngine();
    const full = time(() => engine.loadSheets([{ id: 's1', name: 'Sheet1', cells: chainCells }]));
    expect(full.result.recalculated).toHaveLength(CHAIN - 1);
    expect(engine.getDisplayValue(`s1!A${CHAIN}`)).toBe(String(CHAIN));

    // 增量：编辑链头 -> 传递下游为全部 9,999 个公式
    const incFull = time(() =>
      engine.applyEdits([{ sheetId: 's1', addr: 'A1', value: '2', formula: null }])
    );
    expect(incFull.result.recalculated).toHaveLength(CHAIN - 1);
    expect(engine.getDisplayValue(`s1!A${CHAIN}`)).toBe(String(CHAIN + 1));

    // ---------- 场景 2：100 条独立链 × 100 节点（共 10,000 公式） ----------
    const CHAINS = 100;
    const LEN = 100;
    const gridCells: Record<string, { value: string; formula: string | null }> = {};
    for (let cIdx = 0; cIdx < CHAINS; cIdx++) {
      gridCells[posToAddr(0, cIdx)] = { value: '1', formula: null };
      for (let row = 1; row <= LEN - 1; row++) {
        gridCells[posToAddr(row, cIdx)] = {
          value: '',
          formula: `=${posToAddr(row - 1, cIdx)}+1`,
        };
      }
    }
    const formulaCount = Object.values(gridCells).filter((c) => c.formula).length;
    expect(formulaCount).toBe(CHAINS * (LEN - 1)); // 9,900 公式 + 100 常量头

    const engine2 = new CalcEngine();
    const full2 = time(() =>
      engine2.loadSheets([{ id: 's1', name: 'Sheet1', cells: gridCells }])
    );
    expect(full2.result.recalculated).toHaveLength(formulaCount);

    // 增量：编辑第 50 条链的头 -> 只重算该链的 99 个下游公式
    const incPartial = time(() =>
      engine2.applyEdits([{ sheetId: 's1', addr: posToAddr(0, 49), value: '500', formula: null }])
    );
    expect(incPartial.result.recalculated).toHaveLength(LEN - 1);
    expect(engine2.getDisplayValue(`s1!${posToAddr(LEN - 1, 49)}`)).toBe(String(500 + LEN - 1));

    // ---------- 报告 ----------
    // eslint-disable-next-line no-console
    console.log(
      [
        '[perf] 场景1 单链 10,000 公式:',
        `  全量重算: ${full.ms.toFixed(1)}ms, 重算节点 ${full.result.recalculated.length}`,
        `  增量重算(编辑链头): ${incFull.ms.toFixed(1)}ms, 重算节点 ${incFull.result.recalculated.length}`,
        '[perf] 场景2 100链×100节点 (9,900 公式):',
        `  全量重算: ${full2.ms.toFixed(1)}ms, 重算节点 ${full2.result.recalculated.length}`,
        `  增量重算(编辑单链头): ${incPartial.ms.toFixed(1)}ms, 重算节点 ${incPartial.result.recalculated.length}`,
        `  增量/全量 节点比: ${(incPartial.result.recalculated.length / full2.result.recalculated.length * 100).toFixed(2)}%`,
      ].join('\n')
    );

    // 增量只应触及受影响子图
    expect(incPartial.result.recalculated.length).toBeLessThan(formulaCount / 50);
  }, 60_000);
});
