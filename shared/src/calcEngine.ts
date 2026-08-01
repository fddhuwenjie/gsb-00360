import { DependencyGraph } from './dependencyGraph';
import { makeKey, parseKey } from './cellKey';
import {
  parseFormula,
  resolveAST,
  extractReferences,
  expandReference,
  FormulaEvaluator,
  FormulaParseError,
  isVolatileFormula,
  type ASTNode,
} from './formulaParser';
import { createVolatileContext } from './volatile';
import { AuditHistory } from './auditHistory';
import {
  CIRCULAR_ERROR,
  REF_ERROR,
  type CellChange,
  type CellState,
  type CalcResult,
  type EvaluationHost,
  type SheetInfo,
  type VolatileContext,
} from './types';

export interface CalcEngineSnapshot {
  version: number;
  cells: Record<string, CellState>;
  graph: ReturnType<DependencyGraph['toSnapshot']>;
  sheets: SheetInfo[];
}

export class CalcEngine implements EvaluationHost {
  public readonly graph = new DependencyGraph();
  public readonly cells: Map<string, CellState> = new Map();
  public readonly auditHistory = new AuditHistory();
  private astCache: Map<string, ASTNode> = new Map();
  private resolvedAstCache: Map<string, ASTNode> = new Map();
  private volatileFormulas: Set<string> = new Set();
  public version = 0;
  public sheets: SheetInfo[] = [];

  constructor(sheets: SheetInfo[] = []) {
    this.sheets = sheets;
  }

  volatile: VolatileContext = createVolatileContext(0);

  getCellState(sheetId: string, address: string): CellState | undefined {
    return this.cells.get(makeKey(sheetId, address));
  }

  getSheetName(sheetId: string): string | undefined {
    return this.sheets.find((s) => s.id === sheetId)?.name;
  }

  resolveSheetName(name: string): string | undefined {
    const lower = name.toLowerCase();
    return this.sheets.find((s) => s.name.toLowerCase() === lower)?.id;
  }

  setSheets(sheets: SheetInfo[]): void {
    this.sheets = sheets;
  }

  clear(): void {
    this.cells.clear();
    this.astCache.clear();
    this.resolvedAstCache.clear();
    this.volatileFormulas.clear();
    this.graph.clear();
    this.auditHistory.reset();
    this.version = 0;
    this.volatile = createVolatileContext(0);
  }

  private getAST(formula: string): ASTNode {
    const cached = this.astCache.get(formula);
    if (cached) return cached;
    const ast = parseFormula(formula);
    this.astCache.set(formula, ast);
    return ast;
  }

  private getResolvedAST(formula: string, currentSheetId: string): ASTNode {
    const cacheKey = `${currentSheetId}::${formula}`;
    const cached = this.resolvedAstCache.get(cacheKey);
    if (cached) return cached;
    const parsed = this.getAST(formula);
    const resolved = resolveAST(parsed, currentSheetId, (name) => this.resolveSheetName(name));
    this.resolvedAstCache.set(cacheKey, resolved);
    return resolved;
  }

  private resolveDeps(
    _key: string,
    formula: string | null,
    currentSheetId: string
  ): { deps: Set<string>; parseError: string | null } {
    if (!formula) return { deps: new Set(), parseError: null };
    try {
      const ast = this.getResolvedAST(formula, currentSheetId);
      const refs = extractReferences(ast);
      const deps = new Set<string>();
      for (const ref of refs) {
        const expanded = expandReference(ref);
        for (const cell of expanded) {
          deps.add(makeKey(cell.sheetId, cell.address));
        }
      }
      return { deps, parseError: null };
    } catch (e) {
      if (e instanceof FormulaParseError) {
        return { deps: new Set(), parseError: e.errorValue };
      }
      return { deps: new Set(), parseError: REF_ERROR };
    }
  }

  private ensureCell(key: string): CellState {
    let state = this.cells.get(key);
    if (!state) {
      state = { value: '', formula: null, computed: '', error: null, version: 0 };
      this.cells.set(key, state);
      this.graph.addNode(key);
    }
    return state;
  }

  applyBatch(changes: CellChange[], opts?: { now?: number }): CalcResult {
    const volatileNow = opts?.now ?? (this.version + 1) * 1000 + 1;

    const changedKeys = new Set<string>();
    const beforeStates: Record<string, CellState> = {};

    let hasActualChange = false;
    for (const change of changes) {
      const key = makeKey(change.sheetId, change.address);
      changedKeys.add(key);
      const existing = this.cells.get(key);
      if (existing) {
        beforeStates[key] = { ...existing };
        const valueChanged = existing.value !== change.value || existing.formula !== change.formula;
        const isVolatile = existing.formula
          ? isVolatileFormula(this.getAST(existing.formula))
          : false;
        const newIsVolatile = change.formula
          ? isVolatileFormula(this.getAST(change.formula))
          : false;
        if (valueChanged || isVolatile || newIsVolatile) {
          hasActualChange = true;
        }
      } else {
        beforeStates[key] = { value: '', formula: null, computed: '', error: null, version: this.version };
        if (change.value !== '' || change.formula !== null) {
          hasActualChange = true;
        }
      }
    }

    if (!hasActualChange) {
      const emptyResults: CalcResult = {
        version: this.version,
        changes,
        results: {},
        affectedCount: 0,
        cyclePaths: [],
        recalculatedKeys: [],
        recalculationOrder: [],
        beforeStates: {},
        afterStates: {},
        directChangeKeys: [],
        isNoOp: true,
        volatileNow,
        graphSummary: this.graph.summary(),
      };
      return emptyResults;
    }

    this.version += 1;
    this.volatile = createVolatileContext(volatileNow);

    const results: CalcResult['results'] = {};
    const directChangeKeys = [...changedKeys];

    for (const change of changes) {
      const key = makeKey(change.sheetId, change.address);
      const state = this.ensureCell(key);
      state.value = change.value;
      state.formula = change.formula;
      state.version = this.version;

      if (change.formula) {
        const { deps, parseError } = this.resolveDeps(key, change.formula, change.sheetId);
        this.graph.setDependencies(key, deps);
        if (parseError) {
          state.computed = '';
          state.error = parseError;
          results[key] = { computed: '', error: parseError };
          try {
            const ast = this.getAST(change.formula);
            if (isVolatileFormula(ast)) this.volatileFormulas.add(key);
            else this.volatileFormulas.delete(key);
          } catch {
            this.volatileFormulas.delete(key);
          }
          continue;
        }
        try {
          const ast = this.getAST(change.formula);
          if (isVolatileFormula(ast)) this.volatileFormulas.add(key);
          else this.volatileFormulas.delete(key);
        } catch {
          this.volatileFormulas.delete(key);
        }
        state.error = null;
      } else {
        this.graph.setDependencies(key, new Set());
        state.computed = change.value;
        state.error = null;
        this.volatileFormulas.delete(key);
        results[key] = { computed: change.value, error: null };
      }
    }

    const seeds = [...changedKeys];
    const { cycleMembers, cyclePaths } = this.graph.findCycles(seeds);

    for (const cycleKey of cycleMembers) {
      const state = this.ensureCell(cycleKey);
      state.error = CIRCULAR_ERROR;
      state.computed = '';
      results[cycleKey] = { computed: '', error: CIRCULAR_ERROR };
    }

    const order = this.graph.topologicalOrder(seeds, cycleMembers);

    const evaluator = new FormulaEvaluator(this);
    const recalculatedKeys: string[] = [];

    for (const key of order) {
      if (cycleMembers.has(key)) continue;
      const state = this.ensureCell(key);
      if (!state.formula) {
        continue;
      }
      try {
        const { sheetId } = parseKey(key);
        const ast = this.getResolvedAST(state.formula, sheetId);
        const value = evaluator.evaluate(ast, sheetId);
        const computed = typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : String(value);
        state.computed = computed;
        state.error = null;
        state.version = this.version;
        results[key] = { computed, error: null };
        recalculatedKeys.push(key);
      } catch (e) {
        const err = e instanceof FormulaParseError ? e.errorValue : '#VALUE!';
        state.computed = '';
        state.error = err;
        state.version = this.version;
        results[key] = { computed: '', error: err };
        recalculatedKeys.push(key);
      }
    }

    const affectedSet = new Set<string>([
      ...changedKeys,
      ...this.graph.getTransitiveDependents(seeds),
    ]);

    const afterStates: Record<string, CellState> = {};
    for (const key of affectedSet) {
      const state = this.cells.get(key);
      if (state) {
        afterStates[key] = { ...state };
      }
    }

    return {
      version: this.version,
      changes,
      results,
      affectedCount: affectedSet.size,
      cyclePaths,
      recalculatedKeys,
      recalculationOrder: order,
      beforeStates,
      afterStates,
      directChangeKeys,
      isNoOp: false,
      volatileNow,
      graphSummary: this.graph.summary(),
    };
  }

  recalculateVolatile(now?: number): CalcResult {
    this.version += 1;
    const volatileNow = now ?? Date.now();
    this.volatile = createVolatileContext(volatileNow);
    const evaluator = new FormulaEvaluator(this);
    const results: CalcResult['results'] = {};
    const recalculatedKeys: string[] = [];

    const order = this.graph.topologicalOrder([...this.volatileFormulas], new Set());
    for (const key of order) {
      if (this.volatileFormulas.has(key)) {
        const state = this.ensureCell(key);
        if (state.formula) {
          try {
            const { sheetId } = parseKey(key);
            const ast = this.getResolvedAST(state.formula, sheetId);
            const value = evaluator.evaluate(ast, sheetId);
            state.computed = String(value);
            state.error = null;
            state.version = this.version;
            results[key] = { computed: state.computed, error: null };
            recalculatedKeys.push(key);
          } catch (e) {
            const err = e instanceof FormulaParseError ? e.errorValue : '#VALUE!';
            state.error = err;
            results[key] = { computed: '', error: err };
            recalculatedKeys.push(key);
          }
        }
      }
    }

    return {
      version: this.version,
      changes: [],
      results,
      affectedCount: recalculatedKeys.length,
      cyclePaths: [],
      recalculatedKeys,
      recalculationOrder: order,
      beforeStates: {},
      afterStates: {},
      directChangeKeys: [],
      isNoOp: recalculatedKeys.length === 0,
      volatileNow,
      graphSummary: this.graph.summary(),
    };
  }

  getComputedValue(sheetId: string, address: string): string {
    const state = this.getCellState(sheetId, address);
    if (!state) return '';
    if (state.error) return state.error;
    return state.computed ?? state.value;
  }

  ingestResult(result: CalcResult): void {
    for (const change of result.changes) {
      const key = makeKey(change.sheetId, change.address);
      const state = this.ensureCell(key);
      state.value = change.value;
      state.formula = change.formula;
      const { deps, parseError } = this.resolveDeps(
        key,
        change.formula,
        change.sheetId
      );
      this.graph.setDependencies(key, deps);
      if (change.formula) {
        try {
          const ast = this.getAST(change.formula);
          if (isVolatileFormula(ast)) this.volatileFormulas.add(key);
          else this.volatileFormulas.delete(key);
        } catch {
          this.volatileFormulas.delete(key);
        }
      } else {
        this.volatileFormulas.delete(key);
      }
      if (parseError) {
        state.error = parseError;
        state.computed = '';
      }
    }
    for (const [key, r] of Object.entries(result.results)) {
      const state = this.ensureCell(key);
      state.computed = r.computed;
      state.error = r.error;
      state.version = result.version;
    }
    this.version = result.version;
  }

  loadSnapshot(snapshot: CalcEngineSnapshot): void {
    this.version = snapshot.version;
    this.sheets = snapshot.sheets;
    this.cells.clear();
    this.astCache.clear();
    this.resolvedAstCache.clear();
    this.volatileFormulas.clear();
    for (const [key, state] of Object.entries(snapshot.cells)) {
      this.cells.set(key, { ...state });
      if (state.formula) {
        try {
          const ast = this.getAST(state.formula);
          if (isVolatileFormula(ast)) this.volatileFormulas.add(key);
        } catch {
          // ignore
        }
      }
    }
    this.graph.loadSnapshot(snapshot.graph);
  }

  toSnapshot(): CalcEngineSnapshot {
    const cells: Record<string, CellState> = {};
    for (const [key, state] of this.cells) {
      cells[key] = { ...state };
    }
    return {
      version: this.version,
      cells,
      graph: this.graph.toSnapshot(),
      sheets: this.sheets,
    };
  }
}
