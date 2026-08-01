/**
 * Incremental calculation engine.
 *
 * A `Workbook` owns the authoritative cell inputs, the dependency graph, and
 * the computed values. A batch edit:
 *   1. applies the raw inputs and re-parses affected formulas,
 *   2. updates dependency edges (using stable sheetId::address keys),
 *   3. computes ONLY the transitive downstream of the edited cells in
 *      topological order,
 *   4. assigns a server-side, monotonically increasing calculationVersion,
 *   5. shares a single volatile evaluation context (NOW/TODAY/...) across the
 *      whole version so no two cells see different times,
 *   6. flags cyclic cells with a uniform error without blocking unrelated
 *      subgraphs.
 *
 * The engine is pure TypeScript and has no React/network dependencies.
 */

import {
  makeKey,
  splitKey,
  expandRange,
  addressToPosition,
  positionToAddress,
  NodeKey,
} from './address';
import {
  parseFormula,
  extractDependencies,
  ASTNode,
  ParseResult,
} from './parser';
import { DependencyGraph } from './dependencyGraph';

export const CIRCULAR_ERROR = '#CIRCULAR!';

export interface CellInput {
  value: string;
  formula: string | null;
}

export interface ComputedCell {
  value: string;
  error?: string;
}

export interface SheetMeta {
  id: string;
  name: string;
}

export interface CellEdit {
  sheetId: string;
  address: string;
  value: string;
  formula: string | null;
}

export interface RecalcResult {
  version: number;
  /** Node keys actually (re)computed in this batch, in evaluation order. */
  recalculated: NodeKey[];
  /** Final computed values for the recomputed nodes. */
  values: Record<NodeKey, ComputedCell>;
  /** Node keys detected as part of a cycle in this batch. */
  cyclic: NodeKey[];
  /** Full locatable cycle paths (each closes on itself). */
  cyclePaths: NodeKey[][];
  /** Whether any volatile function participated this version. */
  volatile: boolean;
  /** True when the batch changed no input (no version bump was needed). */
  isNoOp: boolean;
  /**
   * Per-node before/after summary of the direct input changes carried by this
   * batch (value + formula), keyed by stable node key.
   */
  directChanges: Record<NodeKey, DirectChange>;
  /**
   * Per-node before/after computed value+error summary for every affected node
   * (the recomputed set), keyed by stable node key.
   */
  nodeSummaries: Record<NodeKey, NodeSummary>;
  /** Wall-clock time used as the single shared volatile context this version. */
  volatileContextTime: string;
}

/** Before/after of a single directly-edited input cell. */
export interface DirectChange {
  before: CellInput | null;
  after: CellInput | null;
}

/** Before/after computed value+error for one affected node. */
export interface NodeSummary {
  before: ComputedCell | null;
  after: ComputedCell;
}

export interface VolatileContext {
  now: Date;
}

export class Workbook {
  private cells = new Map<NodeKey, CellInput>();
  private computed = new Map<NodeKey, ComputedCell>();
  private parsed = new Map<NodeKey, ParseResult>();
  private graph = new DependencyGraph();
  private sheetsById = new Map<string, SheetMeta>();
  private sheetIdByName = new Map<string, string>();
  private version = 0;

  constructor(sheets: SheetMeta[] = []) {
    for (const s of sheets) this.registerSheet(s);
  }

  registerSheet(sheet: SheetMeta): void {
    this.sheetsById.set(sheet.id, sheet);
    this.sheetIdByName.set(sheet.name.toLowerCase(), sheet.id);
  }

  get calculationVersion(): number {
    return this.version;
  }

  private resolveSheet = (nameOrId: string): string | undefined => {
    if (this.sheetsById.has(nameOrId)) return nameOrId;
    return this.sheetIdByName.get(nameOrId.toLowerCase());
  };

  /** Whether a formula string transitively invokes a volatile function. */
  private formulaIsVolatile(formula: string): boolean {
    try {
      return parseFormula(formula.slice(1).trim()).volatile;
    } catch {
      return false;
    }
  }

  /** Load initial cell inputs (no version bump) and do a full compute. */
  load(edits: CellEdit[]): void {
    for (const e of edits) {
      this.applyInput(e);
    }
    this.fullRecalculate();
  }

  private applyInput(edit: CellEdit): NodeKey {
    const key = makeKey(edit.sheetId, edit.address);
    const isFormula = typeof edit.formula === 'string' && edit.formula.startsWith('=');

    if (!isFormula && (edit.value === '' || edit.value == null) && !edit.formula) {
      // Cleared cell.
      this.cells.delete(key);
      this.parsed.delete(key);
      this.graph.clearDependencies(key);
      return key;
    }

    this.cells.set(key, { value: edit.value, formula: edit.formula });

    if (isFormula) {
      try {
        const result = parseFormula(edit.formula!.slice(1).trim());
        this.parsed.set(key, result);
        const deps = extractDependencies(result.ast, edit.sheetId, this.resolveSheet);
        this.graph.setDependencies(key, deps);
      } catch {
        // Unparseable formula: no dependencies, evaluates to #VALUE! later.
        this.parsed.set(key, { ast: { type: 'String', value: '#VALUE!' }, volatile: false });
        this.graph.clearDependencies(key);
      }
    } else {
      // Formula -> constant: drop parse + edges so downstream is recomputed.
      this.parsed.delete(key);
      this.graph.clearDependencies(key);
    }
    return key;
  }

  /**
   * Apply a batch of edits atomically and incrementally recompute. Returns the
   * assigned version, the recomputed node set, and final values.
   *
   * `ctx` may be injected to make the shared volatile evaluation context
   * deterministic (used by audit replay). When omitted a fresh `now` is used.
   *
   * No-op batches (every edit leaves the stored input unchanged and involves no
   * volatile formula) are detected up front: they do NOT bump the version and
   * return `isNoOp: true` so no audit version is produced.
   */
  applyBatch(edits: CellEdit[], ctx?: VolatileContext): RecalcResult {
    // 1. Resolve keys, capture before-inputs, and decide whether anything
    //    actually changes. Register unknown sheets defensively.
    const seeds: NodeKey[] = [];
    const directChanges: Record<NodeKey, DirectChange> = {};
    let anyChange = false;

    interface Prepared { key: NodeKey; edit: CellEdit; before: CellInput | null; after: CellInput | null; changed: boolean; }
    const prepared: Prepared[] = [];

    for (const e of edits) {
      if (!this.sheetsById.has(e.sheetId)) {
        this.registerSheet({ id: e.sheetId, name: e.sheetId });
      }
      const key = makeKey(e.sheetId, e.address);
      const before = this.cells.get(key) ? { ...this.cells.get(key)! } : null;
      const isFormula = typeof e.formula === 'string' && e.formula.startsWith('=');
      const cleared = !isFormula && (e.value === '' || e.value == null) && !e.formula;
      const after: CellInput | null = cleared ? null : { value: e.value, formula: e.formula };
      const volatileEdit = isFormula ? this.formulaIsVolatile(e.formula!) : false;
      const changed = !inputsEqual(before, after) || volatileEdit;
      if (changed) anyChange = true;
      prepared.push({ key, edit: e, before, after, changed });
    }

    // 2. No-op batch: no version advance, no recompute, no audit version.
    if (!anyChange) {
      return {
        version: this.version,
        recalculated: [],
        values: {},
        cyclic: [],
        cyclePaths: [],
        volatile: false,
        isNoOp: true,
        directChanges: {},
        nodeSummaries: {},
        volatileContextTime: '',
      };
    }

    // 3. Apply the inputs and record the direct changes.
    for (const p of prepared) {
      this.applyInput(p.edit);
      seeds.push(p.key);
      if (p.changed) {
        directChanges[p.key] = { before: p.before, after: p.after };
      }
    }

    this.version++;
    const context: VolatileContext = ctx ?? { now: new Date() };

    const { order, cyclic } = this.graph.computeRecalcOrder(seeds);

    // Locatable cycle paths only if a cycle is actually involved this batch.
    let cyclePaths: NodeKey[][] = [];
    if (cyclic.size > 0) {
      const info = this.graph.findCycles();
      cyclePaths = info.paths.filter((p) => p.some((n) => cyclic.has(n)));
    }

    let volatile = false;
    const values: Record<NodeKey, ComputedCell> = {};
    const nodeSummaries: Record<NodeKey, NodeSummary> = {};

    for (const key of order) {
      if (cyclic.has(key)) continue; // handled below, don't block acyclic nodes
      const before = this.computed.get(key) ?? null;
      const computed = this.evaluateNode(key, context);
      if (this.parsed.get(key)?.volatile) volatile = true;
      this.computed.set(key, computed);
      values[key] = computed;
      nodeSummaries[key] = { before, after: computed };
    }

    // Cyclic cells get a uniform error value; unrelated subgraph already done.
    for (const key of cyclic) {
      const before = this.computed.get(key) ?? null;
      const computed: ComputedCell = { value: CIRCULAR_ERROR, error: CIRCULAR_ERROR };
      this.computed.set(key, computed);
      values[key] = computed;
      nodeSummaries[key] = { before, after: computed };
    }

    const recalculated = [...order.filter((k) => !cyclic.has(k)), ...cyclic];

    return {
      version: this.version,
      recalculated,
      values,
      cyclic: [...cyclic],
      cyclePaths,
      volatile,
      isNoOp: false,
      directChanges,
      nodeSummaries,
      volatileContextTime: context.now.toISOString(),
    };
  }

  /** Full recompute of every formula cell (used for benchmarking & load). */
  fullRecalculate(ctx?: VolatileContext): { count: number; version: number } {
    const context = ctx ?? { now: new Date() };
    // Order all formula cells topologically via a synthetic "all seeds".
    const allKeys = [...this.cells.keys()];
    const { order, cyclic } = this.graph.computeRecalcOrder(allKeys);

    for (const key of order) {
      if (cyclic.has(key)) continue;
      this.computed.set(key, this.evaluateNode(key, context));
    }
    for (const key of cyclic) {
      this.computed.set(key, { value: CIRCULAR_ERROR, error: CIRCULAR_ERROR });
    }
    return { count: order.length + cyclic.size, version: this.version };
  }

  private evaluateNode(key: NodeKey, ctx: VolatileContext): ComputedCell {
    const cell = this.cells.get(key);
    if (!cell) return { value: '' };

    const parsed = this.parsed.get(key);
    if (!parsed) {
      // Plain constant.
      return { value: cell.value };
    }

    const { sheetId } = splitKey(key);
    try {
      const result = this.evaluateAST(parsed.ast, sheetId, ctx);
      if (typeof result === 'boolean') {
        return { value: result ? 'TRUE' : 'FALSE' };
      }
      return { value: String(result) };
    } catch (e) {
      const msg = e instanceof Error ? e.message : '#VALUE!';
      return { value: msg, error: msg };
    }
  }

  // ---- Evaluation --------------------------------------------------------

  private evaluateAST(node: ASTNode, sheetId: string, ctx: VolatileContext): number | string | boolean {
    switch (node.type) {
      case 'Number':
        return node.value;
      case 'String':
        return node.value;
      case 'Boolean':
        return node.value;
      case 'CellRef':
        return this.readCell(this.refKey(node.ref, node.sheetName, sheetId));
      case 'Range':
        // A bare range in scalar position resolves to its first cell.
        return this.readCell(
          this.refKey(node.start, node.sheetName, sheetId)
        );
      case 'UnaryOp': {
        const v = this.evaluateAST(node.operand, sheetId, ctx);
        return node.op === '-' ? -this.toNumber(v) : this.toNumber(v);
      }
      case 'BinaryOp':
        return this.evaluateBinary(node, sheetId, ctx);
      case 'Function':
        return this.evaluateFunction(node, sheetId, ctx);
    }
  }

  private refKey(ref: string, sheetName: string | undefined, defaultSheetId: string): NodeKey {
    const sid = sheetName ? this.resolveSheet(sheetName) ?? sheetName : defaultSheetId;
    return makeKey(sid, ref);
  }

  /** Read a computed cell as a scalar; propagate errors, empty -> 0/''. */
  private readCell(key: NodeKey): number | string {
    const c = this.computed.get(key);
    if (!c) {
      const cell = this.cells.get(key);
      if (!cell) return 0;
      const n = parseFloat(cell.value);
      return isNaN(n) ? cell.value : n;
    }
    if (c.error) throw new Error(c.error);
    const n = parseFloat(c.value);
    return c.value !== '' && !isNaN(n) ? n : c.value === '' ? 0 : c.value;
  }

  private readRangeNumbers(startAddr: string, endAddr: string, sheetName: string | undefined, defaultSheetId: string): number[] {
    const sid = sheetName ? this.resolveSheet(sheetName) ?? sheetName : defaultSheetId;
    const out: number[] = [];
    for (const addr of expandRange(startAddr, endAddr)) {
      const key = makeKey(sid, addr);
      const c = this.computed.get(key);
      const raw = c ? (c.error ? undefined : c.value) : this.cells.get(key)?.value;
      if (raw == null) continue;
      const n = parseFloat(raw);
      if (!isNaN(n) && raw !== '') out.push(n);
    }
    return out;
  }

  private readRangeStrings(startAddr: string, endAddr: string, sheetName: string | undefined, defaultSheetId: string): string[] {
    const sid = sheetName ? this.resolveSheet(sheetName) ?? sheetName : defaultSheetId;
    const out: string[] = [];
    for (const addr of expandRange(startAddr, endAddr)) {
      const key = makeKey(sid, addr);
      const c = this.computed.get(key);
      const raw = c ? c.value : this.cells.get(key)?.value ?? '';
      out.push(raw);
    }
    return out;
  }

  private evaluateBinary(node: { op: string; left: ASTNode; right: ASTNode }, sheetId: string, ctx: VolatileContext): number | boolean | string {
    const left = this.evaluateAST(node.left, sheetId, ctx);
    const right = this.evaluateAST(node.right, sheetId, ctx);

    if (['>', '<', '>=', '<=', '=', '<>'].includes(node.op)) {
      return this.compare(left, right, node.op);
    }
    if (node.op === '&') {
      return this.toStr(left) + this.toStr(right);
    }
    const l = this.toNumber(left);
    const r = this.toNumber(right);
    switch (node.op) {
      case '+': return l + r;
      case '-': return l - r;
      case '*': return l * r;
      case '/':
        if (r === 0) throw new Error('#DIV/0!');
        return l / r;
      default: throw new Error('#VALUE!');
    }
  }

  private compare(l: number | string | boolean, r: number | string | boolean, op: string): boolean {
    switch (op) {
      case '>': return l > r;
      case '<': return l < r;
      case '>=': return l >= r;
      case '<=': return l <= r;
      case '=': return l === r;
      case '<>': return l !== r;
      default: throw new Error('#VALUE!');
    }
  }

  private evaluateFunction(node: { name: string; args: ASTNode[] }, sheetId: string, ctx: VolatileContext): number | string {
    const name = node.name.toUpperCase();
    const rangeNums = (arg: ASTNode): number[] => {
      if (arg.type === 'Range') return this.readRangeNumbers(arg.start, arg.end, arg.sheetName, sheetId);
      const v = this.evaluateAST(arg, sheetId, ctx);
      const n = this.toNumber(v);
      return isNaN(n) ? [] : [n];
    };
    const collectNums = (): number[] => node.args.flatMap(rangeNums);

    switch (name) {
      case 'SUM': return collectNums().reduce((a, b) => a + b, 0);
      case 'AVERAGE': {
        const v = collectNums();
        return v.length ? v.reduce((a, b) => a + b, 0) / v.length : 0;
      }
      case 'MAX': { const v = collectNums(); return v.length ? Math.max(...v) : 0; }
      case 'MIN': { const v = collectNums(); return v.length ? Math.min(...v) : 0; }
      case 'COUNT': return collectNums().length;
      case 'ABS': return Math.abs(this.toNumber(this.evaluateAST(node.args[0], sheetId, ctx)));
      case 'ROUND': {
        const num = this.toNumber(this.evaluateAST(node.args[0], sheetId, ctx));
        const dec = this.toNumber(this.evaluateAST(node.args[1], sheetId, ctx));
        const f = Math.pow(10, Math.floor(dec));
        return Math.round(num * f) / f;
      }
      case 'IF': {
        const cond = this.toBoolean(this.evaluateAST(node.args[0], sheetId, ctx));
        const branch = cond ? node.args[1] : node.args[2];
        const r = this.evaluateAST(branch, sheetId, ctx);
        return typeof r === 'boolean' ? (r ? 1 : 0) : r;
      }
      case 'CONCATENATE': return node.args.map((a) => this.toStr(this.evaluateAST(a, sheetId, ctx))).join('');
      case 'LEFT': {
        const t = this.toStr(this.evaluateAST(node.args[0], sheetId, ctx));
        const n = this.toNumber(this.evaluateAST(node.args[1], sheetId, ctx));
        return t.substring(0, Math.floor(n));
      }
      case 'RIGHT': {
        const t = this.toStr(this.evaluateAST(node.args[0], sheetId, ctx));
        const n = this.toNumber(this.evaluateAST(node.args[1], sheetId, ctx));
        return t.substring(Math.max(0, t.length - Math.floor(n)));
      }
      case 'MID': {
        const t = this.toStr(this.evaluateAST(node.args[0], sheetId, ctx));
        const s = this.toNumber(this.evaluateAST(node.args[1], sheetId, ctx));
        const n = this.toNumber(this.evaluateAST(node.args[2], sheetId, ctx));
        return t.substring(Math.floor(s) - 1, Math.floor(s) - 1 + Math.floor(n));
      }
      case 'TODAY': {
        const d = ctx.now;
        const y = d.getFullYear();
        const m = String(d.getMonth() + 1).padStart(2, '0');
        const day = String(d.getDate()).padStart(2, '0');
        return `${y}-${m}-${day}`;
      }
      case 'NOW': return ctx.now.toISOString();
      case 'COUNTIF': {
        if (node.args[0].type !== 'Range') throw new Error('#VALUE!');
        const vals = this.readRangeStrings(node.args[0].start, node.args[0].end, node.args[0].sheetName, sheetId);
        const cond = this.toStr(this.evaluateAST(node.args[1], sheetId, ctx));
        return vals.filter((v) => this.matchCondition(v, cond)).length;
      }
      case 'SUMIF': {
        if (node.args[0].type !== 'Range') throw new Error('#VALUE!');
        const crit = this.readRangeStrings(node.args[0].start, node.args[0].end, node.args[0].sheetName, sheetId);
        const cond = this.toStr(this.evaluateAST(node.args[1], sheetId, ctx));
        let sumVals = crit;
        if (node.args[2] && node.args[2].type === 'Range') {
          sumVals = this.readRangeStrings(node.args[2].start, node.args[2].end, node.args[2].sheetName, sheetId);
        }
        let sum = 0;
        for (let i = 0; i < crit.length; i++) {
          if (this.matchCondition(crit[i], cond)) {
            const n = parseFloat(sumVals[i]);
            if (!isNaN(n)) sum += n;
          }
        }
        return sum;
      }
      default:
        throw new Error('#NAME?');
    }
  }

  private matchCondition(value: string, condition: string): boolean {
    const m = /^(>=|<=|<>|>|<|=)?(.*)$/.exec(condition);
    const op = m?.[1] || '=';
    const crit = m?.[2] ?? '';
    const nv = parseFloat(value);
    const nc = parseFloat(crit);
    if (!isNaN(nv) && !isNaN(nc)) {
      switch (op) {
        case '>': return nv > nc;
        case '<': return nv < nc;
        case '>=': return nv >= nc;
        case '<=': return nv <= nc;
        case '<>': return nv !== nc;
        default: return nv === nc;
      }
    }
    return value.toLowerCase() === crit.toLowerCase();
  }

  private toNumber(v: number | string | boolean): number {
    if (typeof v === 'number') return v;
    if (typeof v === 'boolean') return v ? 1 : 0;
    if (v === '') return 0;
    const n = parseFloat(v);
    if (isNaN(n)) throw new Error('#VALUE!');
    return n;
  }

  private toStr(v: number | string | boolean): string {
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    return String(v);
  }

  private toBoolean(v: number | string | boolean): boolean {
    if (typeof v === 'boolean') return v;
    if (typeof v === 'number') return v !== 0;
    return v.toLowerCase() === 'true';
  }

  // ---- Introspection (for tests / snapshots) -----------------------------

  getComputed(sheetId: string, address: string): ComputedCell | undefined {
    return this.computed.get(makeKey(sheetId, address));
  }

  getValue(sheetId: string, address: string): string {
    return this.computed.get(makeKey(sheetId, address))?.value ?? '';
  }

  getDependencies(sheetId: string, address: string): NodeKey[] {
    return [...this.graph.getPrecedents(makeKey(sheetId, address))].sort();
  }

  getDependents(sheetId: string, address: string): NodeKey[] {
    return [...this.graph.getDependents(makeKey(sheetId, address))].sort();
  }

  /** All computed cells keyed by stable node key (for replay comparison). */
  getAllComputed(): Record<NodeKey, ComputedCell> {
    const out: Record<NodeKey, ComputedCell> = {};
    for (const [key, c] of this.computed) {
      out[key] = c.error ? { value: c.value, error: c.error } : { value: c.value };
    }
    return out;
  }

  /** All cycle nodes + full locatable paths currently present in the graph. */
  detectCycles(): { nodes: NodeKey[]; paths: NodeKey[][] } {
    const info = this.graph.findCycles();
    return { nodes: [...info.nodes].sort(), paths: info.paths };
  }

  /**
   * A stable, human-inspectable dependency-graph summary: node count, edge
   * count and a deterministic fingerprint over the sorted edge list. Keys are
   * stable `sheetId::address`, so it is invariant under sheet renames.
   */
  graphSummary(): { nodeCount: number; edgeCount: number; fingerprint: string; edges: string[] } {
    const edges = this.graph.edgeList();
    return {
      nodeCount: this.graph.allNodes().length,
      edgeCount: edges.length,
      fingerprint: djb2(edges.join('|')),
      edges,
    };
  }

  /**
   * Deterministic content hash over all cell inputs and their computed
   * value/error. Two workbooks with identical results share the same hash.
   */
  contentHash(): string {
    const parts: string[] = [];
    const keys = [...this.cells.keys()].sort();
    for (const key of keys) {
      const input = this.cells.get(key)!;
      const c = this.computed.get(key);
      parts.push(
        `${key}|${input.value}|${input.formula ?? ''}|${c?.value ?? ''}|${c?.error ?? ''}`
      );
    }
    return djb2(parts.join('\n'));
  }

  /** A stable snapshot of all inputs (for reconnect/persistence). */
  snapshot(): { version: number; cells: Array<CellEdit> } {
    const cells: CellEdit[] = [];
    for (const [key, input] of this.cells) {
      const { sheetId, address } = splitKey(key);
      cells.push({ sheetId, address, value: input.value, formula: input.formula });
    }
    return { version: this.version, cells };
  }

  /** All cell inputs keyed by stable node key (for 3-way diff/merge). */
  getInputs(): Map<NodeKey, CellInput> {
    const out = new Map<NodeKey, CellInput>();
    for (const [key, input] of this.cells) {
      out.set(key, { value: input.value, formula: input.formula });
    }
    return out;
  }

  /** Registered sheet metadata (id + display name). */
  getSheets(): SheetMeta[] {
    return [...this.sheetsById.values()].map((s) => ({ ...s }));
  }

  /** All formula-cell count for benchmarking. */
  get formulaCellCount(): number {
    return this.parsed.size;
  }

  setVersion(v: number): void {
    this.version = v;
  }
}

export { addressToPosition, positionToAddress };

/** Deterministic djb2 hash, formatted as `h-XXXXXXXX`. */
export function djb2(input: string): string {
  let hash = 5381;
  for (let i = 0; i < input.length; i++) {
    hash = ((hash << 5) + hash + input.charCodeAt(i)) >>> 0;
  }
  return `h-${hash.toString(16).padStart(8, '0')}`;
}

/** Structural equality of two cell inputs (value + formula), null-safe. */
function inputsEqual(a: CellInput | null, b: CellInput | null): boolean {
  if (a === null && b === null) return true;
  if (a === null || b === null) return false;
  return a.value === b.value && (a.formula ?? null) === (b.formula ?? null);
}
