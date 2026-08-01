import { describe, expect, it } from 'vitest';
import { CalcEngine } from '../engine';
import type { CellEdit } from '../engine';

const S1 = 's1';
const S2 = 's2';

function sheets(
  s1Cells: Record<string, { value: string; formula: string | null }>,
  s2Cells: Record<string, { value: string; formula: string | null }> = {}
) {
  return [
    { id: S1, name: 'Sheet1', cells: s1Cells },
    { id: S2, name: 'Sheet2', cells: s2Cells },
  ];
}

const c = (value: string, formula: string | null = null) => ({ value, formula });
const f = (formula: string) => ({ value: '', formula });

describe('增量计算引擎', () => {
  it('长链依赖：编辑头部只按拓扑序重算传递下游', () => {
    const cells: Record<string, { value: string; formula: string | null }> = {
      A1: c('1'),
    };
    const N = 20;
    for (let i = 2; i <= N; i++) {
      cells[`A${i}`] = f(`=A${i - 1}+1`);
    }
    const engine = new CalcEngine();
    engine.loadSheets(sheets(cells));
    expect(engine.getDisplayValue('s1!A20')).toBe('20');

    const result = engine.applyEdits([{ sheetId: S1, addr: 'A1', value: '100', formula: null }]);

    // 重算集合恰好是 A2..A20，且严格拓扑有序
    expect(result.recalculated).toHaveLength(N - 1);
    expect(new Set(result.recalculated)).toEqual(
      new Set(Array.from({ length: N - 1 }, (_, i) => `s1!A${i + 2}`))
    );
    const indexOf = (id: string) => result.recalculated.indexOf(id);
    for (let i = 2; i < N; i++) {
      expect(indexOf(`s1!A${i}`)).toBeLessThan(indexOf(`s1!A${i + 1}`));
    }
    expect(engine.getDisplayValue('s1!A20')).toBe('119');
    // 无关单元格不被波及
    expect(result.recalculated).not.toContain('s1!A1');
  });

  it('菱形依赖：汇合节点只重算一次且在其两个上游之后', () => {
    const engine = new CalcEngine();
    engine.loadSheets(
      sheets({
        A1: c('1'),
        B1: f('=A1+1'),
        C1: f('=A1*10'),
        D1: f('=B1+C1'),
      })
    );
    expect(engine.getDisplayValue('s1!D1')).toBe('12');

    const result = engine.applyEdits([{ sheetId: S1, addr: 'A1', value: '2', formula: null }]);
    expect(new Set(result.recalculated)).toEqual(new Set(['s1!B1', 's1!C1', 's1!D1']));
    expect(result.recalculated.indexOf('s1!D1')).toBeGreaterThan(
      result.recalculated.indexOf('s1!B1')
    );
    expect(result.recalculated.indexOf('s1!D1')).toBeGreaterThan(
      result.recalculated.indexOf('s1!C1')
    );
    expect(engine.getDisplayValue('s1!D1')).toBe('23'); // 3 + 20

    // 编辑无关单元格：无重算
    const noopResult = engine.applyEdits([{ sheetId: S1, addr: 'Z9', value: 'x', formula: null }]);
    expect(noopResult.recalculated).toHaveLength(0);
  });

  it('跨工作表引用与范围引用：依赖边使用稳定 sheetId', () => {
    const engine = new CalcEngine();
    engine.loadSheets(
      sheets(
        { A1: f('=SUM(Sheet2!A1:A3)'), B1: f('=Sheet2!B1*2') },
        { A1: c('1'), A2: c('2'), A3: c('3'), B1: c('5') }
      )
    );
    expect(engine.getDisplayValue('s1!A1')).toBe('6');
    expect(engine.getDisplayValue('s1!B1')).toBe('10');

    // 边键为 sheetId（s2），不是显示名 Sheet2
    expect(engine.graph.hasEdge('s2!A2', 's1!A1')).toBe(true);
    expect(engine.graph.hasEdge('s2!B1', 's1!B1')).toBe(true);

    // 修改 Sheet2 范围内单元格：只有 s1!A1 重算
    const result = engine.applyEdits([{ sheetId: S2, addr: 'A2', value: '10', formula: null }]);
    expect(new Set(result.recalculated)).toEqual(new Set(['s1!A1']));
    expect(engine.getDisplayValue('s1!A1')).toBe('14');
    expect(engine.getDisplayValue('s1!B1')).toBe('10');
  });

  it('公式改常量：删除依赖边，后续编辑不再触发重算', () => {
    const engine = new CalcEngine();
    engine.loadSheets(sheets({ A1: c('1'), B1: f('=A1+1'), C1: f('=B1+1') }));
    expect(engine.graph.hasEdge('s1!A1', 's1!B1')).toBe(true);

    engine.applyEdits([{ sheetId: S1, addr: 'B1', value: '42', formula: null }]);
    expect(engine.graph.hasEdge('s1!A1', 's1!B1')).toBe(false);
    // B1 变常量后 C1=B1+1 仍成立，且已被重算
    expect(engine.getDisplayValue('s1!C1')).toBe('43');

    const result = engine.applyEdits([{ sheetId: S1, addr: 'A1', value: '99', formula: null }]);
    expect(result.recalculated).toHaveLength(0);
    expect(engine.getDisplayValue('s1!B1')).toBe('42');
  });

  it('批量粘贴：依赖的新增与删除', () => {
    const engine = new CalcEngine();
    engine.loadSheets(
      sheets({
        A1: c('1'),
        A2: c('2'),
        A3: c('3'),
        D1: f('=SUM(C1:C3)'),
      })
    );

    // 模拟粘贴一列公式到 C1:C3
    const pasteEdits: CellEdit[] = [
      { sheetId: S1, addr: 'C1', value: '', formula: '=A1*2' },
      { sheetId: S1, addr: 'C2', value: '', formula: '=A2*2' },
      { sheetId: S1, addr: 'C3', value: '', formula: '=A3*2' },
    ];
    const pasteResult = engine.applyEdits(pasteEdits);
    expect(new Set(pasteResult.recalculated)).toEqual(
      new Set(['s1!C1', 's1!C2', 's1!C3', 's1!D1'])
    );
    expect(engine.graph.hasEdge('s1!A2', 's1!C2')).toBe(true);
    expect(engine.graph.hasEdge('s1!C2', 's1!D1')).toBe(true);
    expect(engine.getDisplayValue('s1!D1')).toBe('12');

    // 再用常量覆盖粘贴区域：依赖边删除
    engine.applyEdits([
      { sheetId: S1, addr: 'C1', value: '7', formula: null },
      { sheetId: S1, addr: 'C2', value: '8', formula: null },
      { sheetId: S1, addr: 'C3', value: '9', formula: null },
    ]);
    expect(engine.graph.hasEdge('s1!A2', 's1!C2')).toBe(false);
    expect(engine.getDisplayValue('s1!D1')).toBe('24');

    const result = engine.applyEdits([{ sheetId: S1, addr: 'A1', value: '100', formula: null }]);
    expect(result.recalculated).toHaveLength(0);
  });

  it('重复重放相同编辑：noop，不触发任何重算', () => {
    const engine = new CalcEngine();
    engine.loadSheets(sheets({ A1: c('1'), B1: f('=A1+1') }));
    engine.applyEdits([{ sheetId: S1, addr: 'A1', value: '5', formula: null }]);
    const replay = engine.applyEdits([{ sheetId: S1, addr: 'A1', value: '5', formula: null }]);
    expect(replay.noop).toBe(true);
    expect(replay.recalculated).toHaveLength(0);
    expect(engine.getDisplayValue('s1!B1')).toBe('6');
  });

  describe('循环依赖', () => {
    it('直接循环：返回可定位的完整循环路径', () => {
      const engine = new CalcEngine();
      engine.loadSheets(sheets({ A1: f('=A1+1'), Z1: c('10'), Z2: f('=Z1*2') }));
      const values = engine.snapshotValues();
      void values;

      // 初次加载即检测循环；做一次无关编辑触发显式结果
      const result = engine.applyEdits([{ sheetId: S1, addr: 'A1', value: '', formula: '=A1+2' }]);
      expect(result.cycles).toHaveLength(1);
      expect(result.cycles[0].path).toEqual(['s1!A1', 's1!A1']);
      expect(engine.getError('s1!A1')).toBe('#CYCLE!');
      expect(engine.getDisplayValue('s1!A1')).toBe('#CYCLE!');
      // 无关子图不阻塞
      expect(engine.getDisplayValue('s1!Z2')).toBe('20');
    });

    it('跨表间接循环：路径覆盖两个工作表', () => {
      const engine = new CalcEngine();
      engine.loadSheets(
        sheets(
          { A1: f('=Sheet2!B1+1'), K1: f('=A1+100') },
          { B1: f('=Sheet1!A1+1') }
        )
      );
      const result = engine.applyEdits([
        { sheetId: S1, addr: 'A1', value: '', formula: '=Sheet2!B1+2' },
      ]);
      expect(result.cycles).toHaveLength(1);
      const path = result.cycles[0].path;
      expect(path[0]).toBe(path[path.length - 1]); // 首尾相同形成闭环
      expect(new Set(path)).toEqual(new Set(['s1!A1', 's2!B1']));
      expect(engine.getError('s1!A1')).toBe('#CYCLE!');
      expect(engine.getError('s2!B1')).toBe('#CYCLE!');
      // 循环下游被错误值阻断但不崩溃
      expect(engine.getError('s1!K1')).toBe('#CYCLE!');
    });

    it('范围自包含：SUM 包含自身', () => {
      const engine = new CalcEngine();
      engine.loadSheets(
        sheets({
          A1: f('=SUM(A1:B2)'),
          B2: c('5'),
          OK1: c('3'),
          OK2: f('=OK1+1'),
        })
      );
      const result = engine.applyEdits([{ sheetId: S1, addr: 'B2', value: '6', formula: null }]);
      expect(result.cycles.length).toBeGreaterThanOrEqual(1);
      const path = result.cycles[0].path;
      expect(path[0]).toBe('s1!A1');
      expect(path[path.length - 1]).toBe('s1!A1');
      expect(engine.getError('s1!A1')).toBe('#CYCLE!');
      // 无关子图正常
      expect(engine.getDisplayValue('s1!OK2')).toBe('4');
    });

    it('循环解除后恢复正常计算', () => {
      const engine = new CalcEngine();
      engine.loadSheets(sheets({ A1: f('=A1+1') }));
      expect(engine.getError('s1!A1')).toBe('#CYCLE!');

      engine.applyEdits([{ sheetId: S1, addr: 'A1', value: '', formula: '=B1+1' }]);
      expect(engine.getError('s1!A1')).toBeNull();
      expect(engine.getDisplayValue('s1!A1')).toBe('1'); // B1 空 -> 0 + 1
    });
  });

  describe('易变函数', () => {
    it('NOW/TODAY 在同一计算批次内共享求值上下文', () => {
      const fixed = new Date('2026-08-01T10:00:00').getTime();
      const engine = new CalcEngine({ now: () => fixed });
      engine.loadSheets(
        sheets({
          A1: f('=NOW()'),
          B1: f('=NOW()'),
          C1: f('=TODAY()'),
        })
      );
      // 同一 calculationVersion（同一批次）内 NOW 完全一致
      expect(engine.getValue('s1!A1')).toBe(fixed);
      expect(engine.getValue('s1!B1')).toBe(fixed);
      expect(engine.getDisplayValue('s1!C1')).toBe('2026-08-01');
    });

    it('不同批次使用各自的上下文（易变单元格每批次自动重算）', () => {
      let t = 1000;
      const engine = new CalcEngine({ now: () => t });
      engine.loadSheets(sheets({ A1: f('=NOW()'), B1: f('=A1+1') }));
      expect(engine.getValue('s1!A1')).toBe(1000);

      // 任意编辑开启新批次：易变节点用新上下文重算
      t = 2000;
      engine.applyEdits([{ sheetId: S1, addr: 'Z1', value: 'x', formula: null }]);
      expect(engine.getValue('s1!A1')).toBe(2000);
      expect(engine.getValue('s1!B1')).toBe(2001);
    });
  });
});
