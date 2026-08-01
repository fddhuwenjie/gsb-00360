/**
 * 增量公式计算引擎（纯 TypeScript，不依赖 React / 网络层）。
 *
 * 核心语义：
 * - 依赖节点使用稳定 sheetId + cellAddress；
 * - applyEdits 只按拓扑序重算受影响的传递下游；
 * - 直接循环 / 跨表间接循环 / 范围自包含返回完整循环路径，
 *   循环单元格统一显示 #CYCLE!，不阻塞无关子图；
 * - NOW / TODAY 等易变函数在一次计算批次内共享同一个求值上下文。
 */

import { extractDependencies, parseFormula } from './parser';
import type { ASTNode, RawDependency } from './parser';
import { DependencyGraph } from './graph';
import type { NodeDependencies } from './graph';
import {
  addrToPos,
  iterateRange,
  makeRange,
  nodeId,
  parseNodeId,
  posToAddr,
} from './refs';
import type { NodeId, RangeRef } from './refs';

export type Scalar = number | string | boolean;

export interface CellInput {
  value: string;
  formula: string | null;
}

export interface SheetInput {
  id: string;
  name?: string;
  cells: Record<string, CellInput>;
}

export interface CellEdit extends CellInput {
  sheetId: string;
  addr: string;
}

export interface CycleInfo {
  /** 完整循环路径，首尾为同一节点，如 ['s1!A1', 's2!B1', 's1!A1'] */
  path: NodeId[];
}

/** 单个节点在批次前后的值/错误摘要（审计用，值已格式化为字符串） */
export interface ValueChange {
  node: NodeId;
  before: { value: string; error: string | null };
  after: { value: string; error: string | null };
}

export interface ApplyResult {
  /** 本批次实际重算的公式节点（拓扑序） */
  recalculated: NodeId[];
  /** 受影响集合（recalculated 的无序全集，含循环节点） */
  affected: NodeId[];
  /** 值或错误状态发生变化的节点 */
  changed: NodeId[];
  /** 变化节点的值/错误前后摘要 */
  valueChanges: ValueChange[];
  /** 本批次后处于错误状态的节点 -> 错误码 */
  errors: Record<NodeId, string>;
  /** 检测到的循环（含完整路径） */
  cycles: CycleInfo[];
  /** 本批次的统一求值上下文（NOW/TODAY 共享） */
  evalContext: { now: number };
  /** 所有编辑均为无变化重放时为 true（未触发任何重算） */
  noop: boolean;
}

interface CellState {
  formula: string | null;
  raw: string;
  value: Scalar;
  error: string | null;
}

interface EvalContext {
  /** 本计算批次的统一时间戳（NOW/TODAY 共享） */
  now: number;
}

const CYCLE_ERROR = '#CYCLE!';

class EvaluationError extends Error {
  code: string;

  constructor(code: string) {
    super(code);
    this.code = code;
  }
}

export class CalcEngine {
  readonly graph = new DependencyGraph();

  private cells = new Map<NodeId, CellState>();
  private astCache = new Map<NodeId, ASTNode>();
  private volatileNodes = new Set<NodeId>(); // 含 NOW/TODAY 的公式：每个批次都重算
  private sheetNames = new Map<string, string>(); // sheetId -> name
  private nowFn: () => number;

  constructor(opts?: { now?: () => number }) {
    this.nowFn = opts?.now ?? (() => Date.now());
  }

  // ------------------------------------------------------------------ public

  /** 全量加载（初始快照 / 断线重连重建依赖图）。 */
  loadSheets(sheets: SheetInput[], opts?: { now?: number }): ApplyResult {
    this.cells.clear();
    this.astCache.clear();
    this.volatileNodes.clear();
    this.graph.clear();
    this.sheetNames.clear();

    for (const sheet of sheets) {
      this.sheetNames.set(sheet.id, sheet.name ?? sheet.id);
    }
    for (const sheet of sheets) {
      for (const [addr, cell] of Object.entries(sheet.cells)) {
        const id = nodeId(sheet.id, addr);
        this.cells.set(id, {
          formula: cell.formula,
          raw: cell.value,
          value: cell.formula ? '' : cell.value,
          error: null,
        });
      }
    }
    for (const sheet of sheets) {
      for (const [addr, cell] of Object.entries(sheet.cells)) {
        if (cell.formula) this.registerFormula(nodeId(sheet.id, addr), cell.formula);
      }
    }
    const allFormulas = [...this.astCache.keys()];
    return this.recompute(allFormulas, opts?.now ?? this.nowFn());
  }

  /**
   * 应用一组编辑（同一批次共享一个求值上下文）。
   * 仅重算受影响下游，返回实际重算集合与循环信息。
   * opts.now 可注入历史批次的统一时间戳（审计重放用），缺省取当前时钟。
   */
  applyEdits(edits: CellEdit[], opts?: { now?: number }): ApplyResult {
    const changedSources: NodeId[] = [];
    const beforeMap = new Map<NodeId, { value: string; error: string | null }>();

    for (const edit of edits) {
      const id = nodeId(edit.sheetId, edit.addr);
      const prev = this.cells.get(id);
      const prevFormula = prev?.formula ?? null;
      const prevRaw = prev?.raw ?? '';

      // 完全相同的值与公式：视为重复重放，不触发重算
      if (prev && prevFormula === edit.formula && prevRaw === edit.value) {
        continue;
      }

      beforeMap.set(id, {
        value: prev ? (prev.formula ? scalarToDisplay(prev.value) : prev.raw) : '',
        error: prev?.error ?? null,
      });

      const state: CellState = prev ?? { formula: null, raw: '', value: '', error: null };
      state.formula = edit.formula;
      state.raw = edit.value;
      if (!edit.formula) {
        state.value = edit.value;
        state.error = null;
        this.unregisterFormula(id);
      } else {
        this.registerFormula(id, edit.formula);
      }
      this.cells.set(id, state);
      changedSources.push(id);
    }

    if (changedSources.length === 0) {
      return {
        recalculated: [],
        affected: [],
        changed: [],
        valueChanges: [],
        errors: {},
        cycles: [],
        evalContext: { now: opts?.now ?? this.nowFn() },
        noop: true,
      };
    }

    // 受影响集合 = (被编辑节点 + 易变节点) 的传递下游中的公式节点
    // 易变函数（NOW/TODAY）每个计算批次都用新上下文重算，其下游一并波及
    const allSources = [...changedSources, ...this.volatileNodes];
    const affected = this.graph.transitiveDependents(allSources);
    const recomputeSet = new Set<NodeId>();
    for (const id of allSources) {
      if (this.cells.get(id)?.formula) recomputeSet.add(id);
    }
    for (const id of affected) {
      if (this.cells.get(id)?.formula) recomputeSet.add(id);
    }

    // 被编辑的常量节点本身也算 changed
    const result = this.recompute([...recomputeSet], opts?.now ?? this.nowFn(), beforeMap);
    for (const id of changedSources) {
      const state = this.cells.get(id);
      if (state && !state.formula && !result.changed.includes(id)) {
        result.changed.push(id);
        result.valueChanges.push({
          node: id,
          before: beforeMap.get(id) ?? { value: '', error: null },
          after: { value: state.raw, error: null },
        });
      }
    }
    return result;
  }

  getValue(id: NodeId): Scalar {
    return this.cells.get(id)?.value ?? '';
  }

  getError(id: NodeId): string | null {
    return this.cells.get(id)?.error ?? null;
  }

  getDisplayValue(id: NodeId): string {
    const state = this.cells.get(id);
    if (!state) return '';
    if (state.error) return state.error;
    if (state.formula) return scalarToDisplay(state.value);
    return state.raw;
  }

  snapshotValues(): Record<NodeId, string> {
    const out: Record<NodeId, string> = {};
    for (const [id, state] of this.cells) {
      out[id] = state.formula ? scalarToDisplay(state.value) : state.raw;
    }
    return out;
  }

  snapshotErrors(): Record<NodeId, string> {
    const out: Record<NodeId, string> = {};
    for (const [id, state] of this.cells) {
      if (state.error) out[id] = state.error;
    }
    return out;
  }

  /** 原始输入快照（公式原文与常量值），用于分支间输入/公式对比。 */
  snapshotInputs(): Record<NodeId, { value: string; formula: string | null }> {
    const out: Record<NodeId, { value: string; formula: string | null }> = {};
    for (const [id, state] of this.cells) {
      out[id] = { value: state.raw, formula: state.formula };
    }
    return out;
  }

  hasSheet(id: string): boolean {
    return this.sheetNames.has(id);
  }

  /** 依赖图摘要：稳定排序的边列表（sheetId!addr 节点 + 范围边），用于审计对比。 */
  graphSummary(): string[] {
    return this.graph.edges();
  }

  registerSheet(id: string, name?: string): void {
    this.sheetNames.set(id, name ?? id);
  }

  // ----------------------------------------------------------------- private

  private resolveSheet(token: string | undefined, currentSheetId: string): string | undefined {
    if (!token) return currentSheetId;
    if (this.sheetNames.has(token)) return token;
    for (const [id, name] of this.sheetNames) {
      if (name === token || name.toLowerCase() === token.toLowerCase()) return id;
    }
    return undefined;
  }

  private registerFormula(id: NodeId, formula: string): void {
    const { sheetId } = parseNodeId(id);
    try {
      const ast = parseFormula(formula);
      this.astCache.set(id, ast);
      if (containsVolatile(ast)) this.volatileNodes.add(id);
      else this.volatileNodes.delete(id);
      const rawDeps = extractDependencies(ast);
      const deps: NodeDependencies = { cellDeps: new Set(), rangeDeps: [] };
      for (const dep of rawDeps) {
        const resolved = this.resolveSheet(dep.sheetToken, sheetId);
        if (!resolved) continue; // 未解析的工作表在求值阶段报 #REF!
        if (dep.kind === 'cell') {
          deps.cellDeps.add(nodeId(resolved, dep.ref!));
        } else {
          const start = addrToPos(dep.startRef!);
          const end = addrToPos(dep.endRef!);
          deps.rangeDeps.push(
            makeRange(resolved, start.row, start.col, end.row, end.col)
          );
        }
      }
      this.graph.setDependencies(id, deps);
    } catch {
      // 解析失败：节点保留错误，求值阶段统一报错；无依赖边
      this.astCache.delete(id);
      this.graph.removeNode(id);
      const state = this.cells.get(id);
      if (state) {
        state.error = '#VALUE!';
        state.value = '';
      }
    }
  }

  private unregisterFormula(id: NodeId): void {
    this.astCache.delete(id);
    this.volatileNodes.delete(id);
    this.graph.removeNode(id);
  }

  /**
   * 对给定公式节点集合做拓扑重算。
   * 集合内部的循环节点标记 #CYCLE! 并记录路径；其余节点按序求值。
   * nowMs 为本批次统一求值时间戳；beforeMap 用于收集审计用前后摘要。
   */
  private recompute(
    targets: NodeId[],
    nowMs: number,
    beforeMap?: Map<NodeId, { value: string; error: string | null }>
  ): ApplyResult {
    const ctx: EvalContext = { now: nowMs };
    const targetSet = new Set(targets);

    // Kahn 拓扑排序：边方向 dep -> dependent（仅考虑两端都在集合内的边）
    const indegree = new Map<NodeId, number>();
    const successors = new Map<NodeId, NodeId[]>();
    for (const id of targetSet) {
      indegree.set(id, 0);
    }
    for (const id of targetSet) {
      for (const dep of this.graph.dependentsOf(id)) {
        if (!targetSet.has(dep)) continue;
        // 自环边也必须计入：否则直接循环（A1=A1+1）无法被拓扑剩余检测出来
        indegree.set(dep, (indegree.get(dep) ?? 0) + 1);
        let list = successors.get(id);
        if (!list) {
          list = [];
          successors.set(id, list);
        }
        list.push(dep);
      }
    }

    const queue = [...targetSet].filter((id) => indegree.get(id) === 0).sort();
    const topoOrder: NodeId[] = [];
    while (queue.length > 0) {
      const current = queue.shift()!;
      topoOrder.push(current);
      for (const next of successors.get(current) ?? []) {
        const d = (indegree.get(next) ?? 0) - 1;
        indegree.set(next, d);
        if (d === 0) {
          // 插入保持确定性顺序
          const idx = queue.findIndex((q) => q > next);
          if (idx === -1) queue.push(next);
          else queue.splice(idx, 0, next);
        }
      }
    }

    // 剩余未排序节点 = 循环节点 + 被循环阻塞的下游
    const ordered = new Set(topoOrder);
    const leftover = new Set([...targetSet].filter((id) => !ordered.has(id)));
    const cycles: CycleInfo[] = [];
    const cyclicNodes = new Set<NodeId>();

    for (const id of leftover) {
      const path = this.findCyclePath(id, leftover);
      if (path) {
        cyclicNodes.add(id);
        if (!cycles.some((c) => sameCycle(c.path, path))) {
          cycles.push({ path });
        }
      }
    }

    // 循环节点：统一错误值，作为已解决节点释放其下游
    const errors: Record<NodeId, string> = {};
    const changed: NodeId[] = [];
    const valueChanges: ValueChange[] = [];

    const recordBefore = (id: NodeId, state: CellState): void => {
      if (beforeMap && !beforeMap.has(id)) {
        beforeMap.set(id, {
          value: state.formula ? scalarToDisplay(state.value) : state.raw,
          error: state.error,
        });
      }
    };
    const pushChange = (id: NodeId, state: CellState): void => {
      changed.push(id);
      if (beforeMap) {
        valueChanges.push({
          node: id,
          before: beforeMap.get(id) ?? { value: '', error: null },
          after: {
            value: state.formula ? scalarToDisplay(state.value) : state.raw,
            error: state.error,
          },
        });
      }
    };

    for (const id of cyclicNodes) {
      const state = this.cells.get(id)!;
      recordBefore(id, state);
      const alreadyCyclic = state.error === CYCLE_ERROR;
      state.error = CYCLE_ERROR;
      state.value = '';
      if (!alreadyCyclic) {
        pushChange(id, state);
      }
      errors[id] = CYCLE_ERROR;
    }

    // 被阻塞但自身不在环上的节点：循环已赋错误值，可继续按依赖求值
    const blocked = [...leftover].filter((id) => !cyclicNodes.has(id));
    const blockedOrder = this.topoAmongBlocked(blocked, cyclicNodes);

    const evaluateList = [...topoOrder, ...blockedOrder];
    for (const id of evaluateList) {
      const state = this.cells.get(id);
      if (!state || !state.formula) continue;
      const ast = this.astCache.get(id);
      if (!ast) {
        // 解析阶段已记录错误
        if (state.error) errors[id] = state.error;
        continue;
      }
      const prevValue = state.value;
      const prevError = state.error;
      recordBefore(id, state);
      try {
        const value = this.evaluateAST(ast, parseNodeId(id).sheetId, ctx);
        state.value = value;
        state.error = null;
      } catch (e) {
        state.value = '';
        state.error = e instanceof EvaluationError ? e.code : '#VALUE!';
      }
      if (state.error) errors[id] = state.error;
      if (prevValue !== state.value || prevError !== state.error) {
        pushChange(id, state);
      }
    }

    return {
      recalculated: evaluateList,
      affected: [...targetSet].sort(),
      changed,
      valueChanges,
      errors,
      cycles,
      evalContext: { now: ctx.now },
      noop: false,
    };
  }

  /** 在 leftover 集合内寻找从 start 出发回到 start 的依赖路径。 */
  private findCyclePath(start: NodeId, scope: Set<NodeId>): NodeId[] | null {
    const path: NodeId[] = [start];
    const onPath = new Set<NodeId>([start]);

    const dfs = (node: NodeId): boolean => {
      for (const dep of this.cellLevelDepsIn(node, scope)) {
        if (dep === start) {
          path.push(start);
          return true;
        }
        if (!onPath.has(dep)) {
          onPath.add(dep);
          path.push(dep);
          if (dfs(dep)) return true;
          path.pop();
          onPath.delete(dep);
        }
      }
      return false;
    };

    return dfs(start) ? path : null;
  }

  /** 节点声明的依赖中，落在 scope 内的单元格级节点。 */
  private *cellLevelDepsIn(node: NodeId, scope: Set<NodeId>): Generator<NodeId> {
    const deps = this.graph.getDependencies(node);
    if (!deps) return;
    for (const dep of deps.cellDeps) {
      if (scope.has(dep)) yield dep;
    }
    for (const range of deps.rangeDeps) {
      for (const { addr } of iterateRange(range)) {
        const id = nodeId(range.sheetId, addr);
        if (scope.has(id)) yield id;
      }
    }
  }

  /** 循环节点标记完成后，对被阻塞下游再做一次拓扑排序。 */
  private topoAmongBlocked(blocked: NodeId[], resolvedCycles: Set<NodeId>): NodeId[] {
    const set = new Set(blocked);
    const indegree = new Map<NodeId, number>();
    for (const id of blocked) indegree.set(id, 0);
    for (const id of blocked) {
      for (const dep of this.cellLevelDepsIn(id, new Set([...set, ...resolvedCycles]))) {
        if (set.has(dep)) indegree.set(id, (indegree.get(id) ?? 0) + 1);
      }
    }
    const queue = blocked.filter((id) => indegree.get(id) === 0).sort();
    const order: NodeId[] = [];
    const seen = new Set<NodeId>();
    while (queue.length > 0) {
      const current = queue.shift()!;
      if (seen.has(current)) continue;
      seen.add(current);
      order.push(current);
      for (const next of this.graph.dependentsOf(current)) {
        if (!set.has(next) || seen.has(next)) continue;
        const d = (indegree.get(next) ?? 0) - 1;
        indegree.set(next, d);
        if (d === 0) queue.push(next);
      }
    }
    // 兜底：理论上不该剩余，若有则按字典序附加
    for (const id of blocked) {
      if (!seen.has(id)) order.push(id);
    }
    return order;
  }

  // -------------------------------------------------------------- evaluator

  private readCell(id: NodeId): Scalar {
    const state = this.cells.get(id);
    if (!state) return 0;
    if (state.error) throw new EvaluationError(state.error);
    if (!state.formula) {
      if (state.raw === '') return 0;
      const num = parseFloat(state.raw);
      return isNaN(num) ? state.raw : num;
    }
    return state.value;
  }

  private evaluateAST(node: ASTNode, currentSheetId: string, ctx: EvalContext): Scalar {
    switch (node.type) {
      case 'Number':
        return node.value;
      case 'String':
        return node.value;
      case 'Boolean':
        return node.value;
      case 'CellRef': {
        const sheetId = this.resolveSheet(node.sheetToken, currentSheetId);
        if (!sheetId) throw new EvaluationError('#REF!');
        return this.readCell(nodeId(sheetId, node.ref));
      }
      case 'Range': {
        // 范围作为标量使用时取第一个数值
        const values = this.rangeValues(node, currentSheetId);
        return values.length > 0 ? values[0] : 0;
      }
      case 'UnaryOp': {
        const val = this.evaluateAST(node.operand, currentSheetId, ctx);
        if (typeof val !== 'number') throw new EvaluationError('#VALUE!');
        return node.op === '-' ? -val : val;
      }
      case 'BinaryOp':
        return this.evaluateBinary(node, currentSheetId, ctx);
      case 'Function':
        return this.evaluateFunction(node, currentSheetId, ctx);
    }
  }

  private evaluateBinary(
    node: { op: string; left: ASTNode; right: ASTNode },
    sheetId: string,
    ctx: EvalContext
  ): Scalar {
    const left = this.evaluateAST(node.left, sheetId, ctx);
    const right = this.evaluateAST(node.right, sheetId, ctx);

    if (['>', '<', '>=', '<=', '=', '!='].includes(node.op)) {
      switch (node.op) {
        case '>': return left > right;
        case '<': return left < right;
        case '>=': return left >= right;
        case '<=': return left <= right;
        case '=': return left === right;
        case '!=': return left !== right;
      }
    }

    const l = toNumber(left);
    const r = toNumber(right);
    switch (node.op) {
      case '+': return l + r;
      case '-': return l - r;
      case '*': return l * r;
      case '/':
        if (r === 0) throw new EvaluationError('#DIV/0!');
        return l / r;
      default:
        throw new EvaluationError('#VALUE!');
    }
  }

  private resolveRange(
    node: { startRef: string; endRef: string; sheetToken?: string },
    currentSheetId: string
  ): RangeRef {
    const sheetId = this.resolveSheet(node.sheetToken, currentSheetId);
    if (!sheetId) throw new EvaluationError('#REF!');
    const start = addrToPos(node.startRef);
    const end = addrToPos(node.endRef);
    return makeRange(sheetId, start.row, start.col, end.row, end.col);
  }

  private rangeValues(
    node: { startRef: string; endRef: string; sheetToken?: string },
    currentSheetId: string
  ): Scalar[] {
    const range = this.resolveRange(node, currentSheetId);
    const values: Scalar[] = [];
    for (const { addr } of iterateRange(range)) {
      const id = nodeId(range.sheetId, addr);
      const state = this.cells.get(id);
      if (!state) continue;
      if (state.error) throw new EvaluationError(state.error);
      if (state.formula) {
        values.push(state.value);
      } else if (state.raw !== '') {
        const num = parseFloat(state.raw);
        values.push(isNaN(num) ? state.raw : num);
      }
    }
    return values;
  }

  private numericRangeValues(
    node: { startRef: string; endRef: string; sheetToken?: string },
    currentSheetId: string
  ): number[] {
    return this.rangeValues(node, currentSheetId)
      .map((v) => (typeof v === 'number' ? v : NaN))
      .filter((v) => !isNaN(v));
  }

  private evaluateFunction(
    node: { name: string; args: ASTNode[] },
    sheetId: string,
    ctx: EvalContext
  ): Scalar {
    const args = node.args;
    const evalArg = (i: number): Scalar => this.evaluateAST(args[i], sheetId, ctx);
    const rangeArg = (i: number): RangeRef => {
      const arg = args[i];
      if (arg.type !== 'Range') throw new EvaluationError('#VALUE!');
      return this.resolveRange(arg, sheetId);
    };

    switch (node.name) {
      case 'SUM': {
        if (args.length !== 1) throw new EvaluationError('#VALUE!');
        if (args[0].type === 'Range') {
          return this.numericRangeValues(args[0] as any, sheetId).reduce((a, b) => a + b, 0);
        }
        return toNumber(evalArg(0));
      }
      case 'AVERAGE': {
        if (args.length !== 1) throw new EvaluationError('#VALUE!');
        if (args[0].type === 'Range') {
          const values = this.numericRangeValues(args[0] as any, sheetId);
          return values.length === 0 ? 0 : values.reduce((a, b) => a + b, 0) / values.length;
        }
        return toNumber(evalArg(0));
      }
      case 'MAX': {
        const values = this.numericRangeValues(args[0] as any, sheetId);
        return values.length === 0 ? 0 : Math.max(...values);
      }
      case 'MIN': {
        const values = this.numericRangeValues(args[0] as any, sheetId);
        return values.length === 0 ? 0 : Math.min(...values);
      }
      case 'COUNT': {
        if (args[0].type === 'Range') return this.numericRangeValues(args[0] as any, sheetId).length;
        const v = evalArg(0);
        return typeof v === 'number' ? 1 : 0;
      }
      case 'IF': {
        if (args.length !== 3) throw new EvaluationError('#VALUE!');
        const cond = evalArg(0);
        const truthy = typeof cond === 'boolean' ? cond : typeof cond === 'number' ? cond !== 0 : cond === 'true';
        return truthy ? evalArg(1) : evalArg(2);
      }
      case 'ROUND': {
        const num = toNumber(evalArg(0));
        const decimals = toNumber(evalArg(1));
        const factor = Math.pow(10, Math.floor(decimals));
        return Math.round(num * factor) / factor;
      }
      case 'CONCATENATE': {
        if (args.length === 0) throw new EvaluationError('#VALUE!');
        return args.map((_, i) => scalarToDisplay(evalArg(i))).join('');
      }
      case 'LEFT': {
        const text = scalarToDisplay(evalArg(0));
        const len = Math.floor(toNumber(evalArg(1)));
        if (len < 0) throw new EvaluationError('#VALUE!');
        return text.substring(0, len);
      }
      case 'RIGHT': {
        const text = scalarToDisplay(evalArg(0));
        const len = Math.floor(toNumber(evalArg(1)));
        if (len < 0) throw new EvaluationError('#VALUE!');
        return text.substring(Math.max(0, text.length - len));
      }
      case 'MID': {
        const text = scalarToDisplay(evalArg(0));
        const start = Math.floor(toNumber(evalArg(1)));
        const len = Math.floor(toNumber(evalArg(2)));
        if (start < 1 || len < 0) throw new EvaluationError('#VALUE!');
        return text.substring(start - 1, start - 1 + len);
      }
      case 'NOW': {
        if (args.length !== 0) throw new EvaluationError('#VALUE!');
        return ctx.now;
      }
      case 'TODAY': {
        if (args.length !== 0) throw new EvaluationError('#VALUE!');
        const d = new Date(ctx.now);
        const mm = String(d.getMonth() + 1).padStart(2, '0');
        const dd = String(d.getDate()).padStart(2, '0');
        return `${d.getFullYear()}-${mm}-${dd}`;
      }
      case 'SUMIF':
        return this.evaluateSumIf(args, sheetId, ctx, rangeArg);
      case 'COUNTIF':
        return this.evaluateCountIf(args, sheetId, ctx, rangeArg);
      case 'VLOOKUP':
        return this.evaluateVLookup(args, sheetId, ctx, rangeArg);
      default:
        throw new EvaluationError('#NAME?');
    }
  }

  private evaluateSumIf(
    args: ASTNode[],
    sheetId: string,
    ctx: EvalContext,
    rangeArg: (i: number) => RangeRef
  ): Scalar {
    if (args.length < 2 || args.length > 3) throw new EvaluationError('#VALUE!');
    const range = rangeArg(0);
    const condition = scalarToDisplay(this.evaluateAST(args[1], sheetId, ctx));
    const sumRange = args.length === 3 ? rangeArg(2) : range;

    const rangeCells = [...iterateRange(range)];
    const sumCells = [...iterateRange(sumRange)];
    let sum = 0;
    for (let i = 0; i < Math.min(rangeCells.length, sumCells.length); i++) {
      const cellVal = this.readCellLoose(nodeId(range.sheetId, rangeCells[i].addr));
      if (matchCondition(cellVal, condition)) {
        const sumVal = this.readCellLoose(nodeId(sumRange.sheetId, sumCells[i].addr));
        const num = parseFloat(sumVal);
        if (!isNaN(num)) sum += num;
      }
    }
    return sum;
  }

  private evaluateCountIf(
    args: ASTNode[],
    sheetId: string,
    ctx: EvalContext,
    rangeArg: (i: number) => RangeRef
  ): Scalar {
    if (args.length !== 2) throw new EvaluationError('#VALUE!');
    const range = rangeArg(0);
    const condition = scalarToDisplay(this.evaluateAST(args[1], sheetId, ctx));
    let count = 0;
    for (const { addr } of iterateRange(range)) {
      if (matchCondition(this.readCellLoose(nodeId(range.sheetId, addr)), condition)) count++;
    }
    return count;
  }

  private evaluateVLookup(
    args: ASTNode[],
    sheetId: string,
    ctx: EvalContext,
    rangeArg: (i: number) => RangeRef
  ): Scalar {
    if (args.length < 3 || args.length > 4) throw new EvaluationError('#VALUE!');
    const lookupStr = scalarToDisplay(this.evaluateAST(args[0], sheetId, ctx));
    const range = rangeArg(1);
    const colIndex = toNumber(this.evaluateAST(args[2], sheetId, ctx));
    const exact =
      args.length === 4 ? !toBooleanLoose(this.evaluateAST(args[3], sheetId, ctx)) : false;

    if (colIndex < 1) throw new EvaluationError('#VALUE!');
    const colCount = range.endCol - range.startCol + 1;
    if (colIndex > colCount) throw new EvaluationError('#REF!');

    const resultCol = range.startCol + colIndex - 1;
    let bestRow = -1;
    let bestNum = -Infinity;

    for (let row = range.startRow; row <= range.endRow; row++) {
      const cellVal = this.readCellLoose(nodeId(range.sheetId, posToAddr(row, range.startCol)));
      if (exact) {
        if (cellVal === lookupStr) {
          return this.readCellLoose(nodeId(range.sheetId, posToAddr(row, resultCol)));
        }
      } else {
        const numCell = parseFloat(cellVal);
        const numLookup = parseFloat(lookupStr);
        if (!isNaN(numCell) && !isNaN(numLookup) && numCell <= numLookup && numCell > bestNum) {
          bestNum = numCell;
          bestRow = row;
        }
      }
    }
    if (!exact && bestRow >= 0) {
      return this.readCellLoose(nodeId(range.sheetId, posToAddr(bestRow, resultCol)));
    }
    return '#N/A';
  }

  /** 读取单元格用于条件匹配：不抛错，返回字符串形式。 */
  private readCellLoose(id: NodeId): string {
    const state = this.cells.get(id);
    if (!state) return '';
    if (state.error) return state.error;
    return state.formula ? scalarToDisplay(state.value) : state.raw;
  }
}

// ---------------------------------------------------------------- helpers

function containsVolatile(ast: ASTNode): boolean {
  switch (ast.type) {
    case 'Function':
      if (ast.name === 'NOW' || ast.name === 'TODAY') return true;
      return ast.args.some(containsVolatile);
    case 'BinaryOp':
      return containsVolatile(ast.left) || containsVolatile(ast.right);
    case 'UnaryOp':
      return containsVolatile(ast.operand);
    default:
      return false;
  }
}

function toNumber(val: Scalar): number {
  if (typeof val === 'number') return val;
  if (typeof val === 'boolean') return val ? 1 : 0;
  const num = parseFloat(val);
  if (isNaN(num)) throw new EvaluationError('#VALUE!');
  return num;
}

function toBooleanLoose(val: Scalar): boolean {
  if (typeof val === 'boolean') return val;
  if (typeof val === 'number') return val !== 0;
  return val.toLowerCase() === 'true';
}

export function scalarToDisplay(value: Scalar): string {
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  return String(value);
}

function matchCondition(cellValue: string, condition: string): boolean {
  const match = condition.match(/^(>=|<=|>|<|=|!=)?(.*)$/);
  if (!match) return false;
  const operator = match[1] || '=';
  const criteria = match[2];

  if (criteria.includes('*') || criteria.includes('?')) {
    const regexPattern = criteria
      .replace(/\./g, '\\.')
      .replace(/\*/g, '.*')
      .replace(/\?/g, '.');
    return new RegExp(`^${regexPattern}$`, 'i').test(cellValue);
  }

  const numValue = parseFloat(cellValue);
  const numCriteria = parseFloat(criteria);
  if (!isNaN(numValue) && !isNaN(numCriteria)) {
    switch (operator) {
      case '>': return numValue > numCriteria;
      case '<': return numValue < numCriteria;
      case '>=': return numValue >= numCriteria;
      case '<=': return numValue <= numCriteria;
      case '!=': return numValue !== numCriteria;
      default: return numValue === numCriteria;
    }
  }
  return cellValue.toLowerCase() === criteria.toLowerCase();
}

function sameCycle(a: NodeId[], b: NodeId[]): boolean {
  const setA = new Set(a);
  const setB = new Set(b);
  if (setA.size !== setB.size) return false;
  for (const n of setA) if (!setB.has(n)) return false;
  return true;
}

export type { NodeId, RawDependency };
export { nodeId, parseNodeId };
