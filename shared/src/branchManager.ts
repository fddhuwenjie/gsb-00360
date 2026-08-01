import { CalcEngine } from './calcEngine';
import { AuditHistory } from './auditHistory';
import { parseKey } from './cellKey';
import type {
  CellChange,
  CellState,
  CalcResult,
  SheetInfo,
} from './types';

export interface BranchCellState {
  value: string;
  formula: string | null;
  computed: string;
  error: string | null;
}

export interface BranchConflict {
  sheetId: string;
  address: string;
  base: BranchCellState | null;
  branch: BranchCellState | null;
  main: BranchCellState | null;
}

export interface BranchDiff {
  branchOnly: string[];
  mainOnly: string[];
  same: string[];
  conflicts: BranchConflict[];
  inputChanges: string[];
  formulaChanges: string[];
  valueChanges: string[];
  errorChanges: string[];
  affectedNodes: string[];
}

export interface MergeResult {
  success: boolean;
  mergedVersion: number | null;
  conflicts: BranchConflict[];
  mergedChanges: CellChange[];
  result: CalcResult | null;
  alreadyMerged: boolean;
}

export interface BranchAuditEntry {
  branchVersion: number;
  timestamp: number;
  batchId: string | null;
  changes: CellChange[];
  results: Record<string, { computed: string; error: string | null }>;
  volatileNow: number;
}

export interface BranchSnapshot {
  id: string;
  name: string;
  baseVersion: number;
  createdAt: number;
  mergedAt: number | null;
  engineSnapshot: ReturnType<CalcEngine['toSnapshot']>;
  audit: BranchAuditEntry[];
}

export interface BranchManagerSnapshot {
  branches: BranchSnapshot[];
  mergedBranchIds: string[];
}

function toBranchCellState(state: CellState | undefined): BranchCellState | null {
  if (!state) return null;
  return {
    value: state.value,
    formula: state.formula,
    computed: state.computed,
    error: state.error,
  };
}

function sameState(a: CellState | undefined, b: CellState | undefined): boolean {
  if (!a && !b) return true;
  if (!a || !b) return false;
  return a.value === b.value && a.formula === b.formula;
}

export function computeContentHash(cells: Map<string, CellState>): string {
  const keys = [...cells.keys()].sort();
  let hash = 5381;
  for (const key of keys) {
    const state = cells.get(key)!;
    const str = `${key}|${state.value}|${state.formula ?? ''}|${state.computed}|${state.error ?? ''}`;
    for (let i = 0; i < str.length; i++) {
      hash = ((hash << 5) + hash + str.charCodeAt(i)) & 0xffffffff;
    }
  }
  return 'h-' + (hash >>> 0).toString(16).padStart(8, '0');
}

export function computeContentHashFromRecord(
  cells: Record<string, BranchCellState>
): string {
  const keys = Object.keys(cells).sort();
  let hash = 5381;
  for (const key of keys) {
    const state = cells[key];
    const str = `${key}|${state.value}|${state.formula ?? ''}|${state.computed}|${state.error ?? ''}`;
    for (let i = 0; i < str.length; i++) {
      hash = ((hash << 5) + hash + str.charCodeAt(i)) & 0xffffffff;
    }
  }
  return 'h-' + (hash >>> 0).toString(16).padStart(8, '0');
}

export class Branch {
  public readonly id: string;
  public name: string;
  public readonly baseVersion: number;
  public readonly createdAt: number;
  public readonly engine: CalcEngine;
  public mergedAt: number | null = null;
  private audit: BranchAuditEntry[] = [];

  constructor(
    id: string,
    name: string,
    baseVersion: number,
    engine: CalcEngine,
    createdAt?: number
  ) {
    this.id = id;
    this.name = name;
    this.baseVersion = baseVersion;
    this.engine = engine;
    this.createdAt = createdAt ?? Date.now();
    this.engine.version = baseVersion;
  }

  get version(): number {
    return this.engine.version;
  }

  applyBatch(changes: CellChange[], opts?: { now?: number; batchId?: string | null }): CalcResult {
    const result = this.engine.applyBatch(changes, opts);
    if (!result.isNoOp) {
      this.audit.push({
        branchVersion: result.version,
        timestamp: Date.now(),
        batchId: opts?.batchId ?? null,
        changes: changes.map((c) => ({ ...c })),
        results: Object.fromEntries(
          Object.entries(result.results).map(([k, v]) => [k, { ...v }])
        ),
        volatileNow: result.volatileNow,
      });
    }
    return result;
  }

  getAuditEntries(): readonly BranchAuditEntry[] {
    return this.audit;
  }

  getCellState(sheetId: string, address: string): BranchCellState | null {
    return toBranchCellState(this.engine.getCellState(sheetId, address));
  }

  getAllCells(): Record<string, BranchCellState> {
    const result: Record<string, BranchCellState> = {};
    for (const [key, state] of this.engine.cells) {
      result[key] = {
        value: state.value,
        formula: state.formula,
        computed: state.computed,
        error: state.error,
      };
    }
    return result;
  }

  contentHash(): string {
    return computeContentHash(this.engine.cells);
  }

  toSnapshot(): BranchSnapshot {
    return {
      id: this.id,
      name: this.name,
      baseVersion: this.baseVersion,
      createdAt: this.createdAt,
      mergedAt: this.mergedAt,
      engineSnapshot: this.engine.toSnapshot(),
      audit: this.audit.map((e) => ({
        ...e,
        changes: e.changes.map((c) => ({ ...c })),
        results: Object.fromEntries(
          Object.entries(e.results).map(([k, v]) => [k, { ...v }])
        ),
      })),
    };
  }

  static fromSnapshot(snapshot: BranchSnapshot, sheets: SheetInfo[]): Branch {
    const engine = new CalcEngine(sheets);
    engine.loadSnapshot(snapshot.engineSnapshot);
    const branch = new Branch(
      snapshot.id,
      snapshot.name,
      snapshot.baseVersion,
      engine,
      snapshot.createdAt
    );
    engine.version = snapshot.engineSnapshot.version;
    branch.mergedAt = snapshot.mergedAt;
    const branchAny = branch as unknown as { audit: BranchAuditEntry[] };
    branchAny.audit = snapshot.audit.map((e) => ({
      ...e,
      changes: e.changes.map((c) => ({ ...c })),
      results: Object.fromEntries(
        Object.entries(e.results).map(([k, v]) => [k, { ...v }])
      ),
    }));
    return branch;
  }
}

export class BranchManager {
  private branches: Map<string, Branch> = new Map();
  private mergedBranchIds: Set<string> = new Set();
  private idCounter = 0;
  private mainEngine: CalcEngine;
  private mainAuditHistory: AuditHistory;

  constructor(mainEngine: CalcEngine, mainAuditHistory: AuditHistory) {
    this.mainEngine = mainEngine;
    this.mainAuditHistory = mainAuditHistory;
  }

  createBranch(
    name: string,
    baseVersion: number,
    opts?: { id?: string; createdAt?: number }
  ): Branch {
    if (baseVersion < 0 || baseVersion > this.mainAuditHistory.latestVersion) {
      throw new Error(
        `Invalid base version ${baseVersion}; latest is ${this.mainAuditHistory.latestVersion}`
      );
    }

    const existingNames = new Set([...this.branches.values()].map((b) => b.name));
    if (existingNames.has(name)) {
      throw new Error(`Branch "${name}" already exists`);
    }

    const engine = this.mainAuditHistory.materializeEngine(baseVersion);
    const id = opts?.id ?? `branch-${++this.idCounter}`;
    const branch = new Branch(id, name, baseVersion, engine, opts?.createdAt);
    this.branches.set(id, branch);
    return branch;
  }

  getBranch(id: string): Branch | undefined {
    return this.branches.get(id);
  }

  getBranchByName(name: string): Branch | undefined {
    for (const branch of this.branches.values()) {
      if (branch.name === name) return branch;
    }
    return undefined;
  }

  listBranches(): Branch[] {
    return [...this.branches.values()];
  }

  deleteBranch(id: string): boolean {
    return this.branches.delete(id);
  }

  isMerged(branchId: string): boolean {
    return this.mergedBranchIds.has(branchId);
  }

  compareBranch(branchId: string): BranchDiff {
    const branch = this.branches.get(branchId);
    if (!branch) throw new Error(`Branch ${branchId} not found`);

    const baseEngine = this.mainAuditHistory.materializeEngine(branch.baseVersion);
    const baseCells = baseEngine.cells;
    const branchCells = branch.engine.cells;
    const mainCells = this.mainEngine.cells;

    const allKeys = new Set<string>([
      ...baseCells.keys(),
      ...branchCells.keys(),
      ...mainCells.keys(),
    ]);

    const branchOnly: string[] = [];
    const mainOnly: string[] = [];
    const same: string[] = [];
    const conflicts: BranchConflict[] = [];
    const inputChanges: string[] = [];
    const formulaChanges: string[] = [];
    const valueChanges: string[] = [];
    const errorChanges: string[] = [];
    const affectedSet = new Set<string>();

    for (const key of allKeys) {
      const baseState = baseCells.get(key);
      const branchState = branchCells.get(key);
      const mainState = mainCells.get(key);

      const branchChanged = !sameState(baseState, branchState);
      const mainChanged = !sameState(baseState, mainState);
      const branchAndMainSame = sameState(branchState, mainState);

      if (branchChanged && mainChanged && !branchAndMainSame) {
        conflicts.push({
          ...parseKey(key),
          base: toBranchCellState(baseState),
          branch: toBranchCellState(branchState),
          main: toBranchCellState(mainState),
        });
      } else if (branchChanged && !mainChanged) {
        branchOnly.push(key);
      } else if (!branchChanged && mainChanged) {
        mainOnly.push(key);
      } else if (branchChanged && mainChanged && branchAndMainSame) {
        same.push(key);
      } else {
        const bs = branchState;
        const ms = mainState;
        if (bs && ms) {
          if (bs.value !== ms.value) inputChanges.push(key);
          if (bs.formula !== ms.formula) formulaChanges.push(key);
          if (bs.computed !== ms.computed) valueChanges.push(key);
          if (bs.error !== ms.error) errorChanges.push(key);
          if (
            bs.value !== ms.value ||
            bs.formula !== ms.formula ||
            bs.computed !== ms.computed ||
            bs.error !== ms.error
          ) {
            affectedSet.add(key);
          }
        }
      }

      if (branchChanged) {
        affectedSet.add(key);
        const trans = this.mainEngine.graph.getTransitiveDependents([key]);
        for (const t of trans) affectedSet.add(t);
      }
    }

    return {
      branchOnly,
      mainOnly,
      same,
      conflicts,
      inputChanges,
      formulaChanges,
      valueChanges,
      errorChanges,
      affectedNodes: [...affectedSet],
    };
  }

  mergeBranch(
    branchId: string,
    opts?: { now?: number; batchId?: string | null; force?: boolean }
  ): MergeResult {
    const branch = this.branches.get(branchId);
    if (!branch) throw new Error(`Branch ${branchId} not found`);

    if (this.mergedBranchIds.has(branchId) && !opts?.force) {
      return {
        success: false,
        mergedVersion: null,
        conflicts: [],
        mergedChanges: [],
        result: null,
        alreadyMerged: true,
      };
    }

    const baseEngine = this.mainAuditHistory.materializeEngine(branch.baseVersion);
    const baseCells = baseEngine.cells;
    const branchCells = branch.engine.cells;
    const mainCells = this.mainEngine.cells;

    const allKeys = new Set<string>([
      ...baseCells.keys(),
      ...branchCells.keys(),
      ...mainCells.keys(),
    ]);

    const conflicts: BranchConflict[] = [];
    const mergedChanges: CellChange[] = [];

    for (const key of allKeys) {
      const baseState = baseCells.get(key);
      const branchState = branchCells.get(key);
      const mainState = mainCells.get(key);

      const branchChanged = !sameState(baseState, branchState);
      const mainChanged = !sameState(baseState, mainState);
      const branchAndMainSame = sameState(branchState, mainState);

      if (branchChanged && mainChanged && !branchAndMainSame) {
        conflicts.push({
          ...parseKey(key),
          base: toBranchCellState(baseState),
          branch: toBranchCellState(branchState),
          main: toBranchCellState(mainState),
        });
      } else if (branchChanged && !mainChanged) {
        const { sheetId, address } = parseKey(key);
        if (branchState) {
          mergedChanges.push({
            sheetId,
            address,
            value: branchState.value,
            formula: branchState.formula,
          });
        } else {
          mergedChanges.push({
            sheetId,
            address,
            value: '',
            formula: null,
          });
        }
      }
    }

    if (conflicts.length > 0) {
      return {
        success: false,
        mergedVersion: null,
        conflicts,
        mergedChanges: [],
        result: null,
        alreadyMerged: false,
      };
    }

    if (mergedChanges.length === 0) {
      this.mergedBranchIds.add(branchId);
      branch.mergedAt = Date.now();
      return {
        success: true,
        mergedVersion: this.mainEngine.version,
        conflicts: [],
        mergedChanges: [],
        result: null,
        alreadyMerged: false,
      };
    }

    const result = this.mainEngine.applyBatch(mergedChanges, {
      now: opts?.now,
    });

    this.mainAuditHistory.record({
      version: result.version,
      batchId: opts?.batchId ?? null,
      origin: 'branch-merge',
      changes: mergedChanges,
      results: result.results,
      result: {
        recalculatedKeys: result.recalculatedKeys,
        recalculationOrder: result.recalculationOrder,
        affectedCount: result.affectedCount,
        cyclePaths: result.cyclePaths,
        beforeStates: result.beforeStates,
        afterStates: result.afterStates,
        directChangeKeys: result.directChangeKeys,
        volatileNow: result.volatileNow,
        graphSummary: result.graphSummary,
      },
    });

    this.mergedBranchIds.add(branchId);
    branch.mergedAt = Date.now();

    return {
      success: true,
      mergedVersion: result.version,
      conflicts: [],
      mergedChanges,
      result,
      alreadyMerged: false,
    };
  }

  resolveConflictAndMerge(
    branchId: string,
    resolutions: Record<string, { value: string; formula: string | null }>,
    opts?: { now?: number; batchId?: string | null }
  ): MergeResult {
    const branch = this.branches.get(branchId);
    if (!branch) throw new Error(`Branch ${branchId} not found`);

    if (this.mergedBranchIds.has(branchId)) {
      return {
        success: false,
        mergedVersion: null,
        conflicts: [],
        mergedChanges: [],
        result: null,
        alreadyMerged: true,
      };
    }

    const baseEngine = this.mainAuditHistory.materializeEngine(branch.baseVersion);
    const baseCells = baseEngine.cells;
    const branchCells = branch.engine.cells;
    const mainCells = this.mainEngine.cells;

    const allKeys = new Set<string>([
      ...baseCells.keys(),
      ...branchCells.keys(),
      ...mainCells.keys(),
    ]);

    const unresolvedConflicts: BranchConflict[] = [];
    const mergedChanges: CellChange[] = [];

    for (const key of allKeys) {
      const baseState = baseCells.get(key);
      const branchState = branchCells.get(key);
      const mainState = mainCells.get(key);

      const branchChanged = !sameState(baseState, branchState);
      const mainChanged = !sameState(baseState, mainState);
      const branchAndMainSame = sameState(branchState, mainState);

      if (branchChanged && mainChanged && !branchAndMainSame) {
        const resolution = resolutions[key];
        if (!resolution) {
          unresolvedConflicts.push({
            ...parseKey(key),
            base: toBranchCellState(baseState),
            branch: toBranchCellState(branchState),
            main: toBranchCellState(mainState),
          });
        } else {
          const { sheetId, address } = parseKey(key);
          mergedChanges.push({
            sheetId,
            address,
            value: resolution.value,
            formula: resolution.formula,
          });
        }
      } else if (branchChanged && !mainChanged) {
        const { sheetId, address } = parseKey(key);
        if (branchState) {
          mergedChanges.push({
            sheetId,
            address,
            value: branchState.value,
            formula: branchState.formula,
          });
        } else {
          mergedChanges.push({
            sheetId,
            address,
            value: '',
            formula: null,
          });
        }
      }
    }

    if (unresolvedConflicts.length > 0) {
      return {
        success: false,
        mergedVersion: null,
        conflicts: unresolvedConflicts,
        mergedChanges: [],
        result: null,
        alreadyMerged: false,
      };
    }

    if (mergedChanges.length === 0) {
      this.mergedBranchIds.add(branchId);
      branch.mergedAt = Date.now();
      return {
        success: true,
        mergedVersion: this.mainEngine.version,
        conflicts: [],
        mergedChanges: [],
        result: null,
        alreadyMerged: false,
      };
    }

    const result = this.mainEngine.applyBatch(mergedChanges, {
      now: opts?.now,
    });

    this.mainAuditHistory.record({
      version: result.version,
      batchId: opts?.batchId ?? null,
      origin: 'branch-merge-resolved',
      changes: mergedChanges,
      results: result.results,
      result: {
        recalculatedKeys: result.recalculatedKeys,
        recalculationOrder: result.recalculationOrder,
        affectedCount: result.affectedCount,
        cyclePaths: result.cyclePaths,
        beforeStates: result.beforeStates,
        afterStates: result.afterStates,
        directChangeKeys: result.directChangeKeys,
        volatileNow: result.volatileNow,
        graphSummary: result.graphSummary,
      },
    });

    this.mergedBranchIds.add(branchId);
    branch.mergedAt = Date.now();

    return {
      success: true,
      mergedVersion: result.version,
      conflicts: [],
      mergedChanges,
      result,
      alreadyMerged: false,
    };
  }

  contentHash(): string {
    return computeContentHash(this.mainEngine.cells);
  }

  toSnapshot(): BranchManagerSnapshot {
    return {
      branches: this.listBranches().map((b) => b.toSnapshot()),
      mergedBranchIds: [...this.mergedBranchIds],
    };
  }

  restoreFromSnapshot(snapshot: BranchManagerSnapshot, sheets: SheetInfo[]): void {
    this.branches.clear();
    this.mergedBranchIds.clear();
    for (const bs of snapshot.branches) {
      const branch = Branch.fromSnapshot(bs, sheets);
      this.branches.set(branch.id, branch);
    }
    for (const id of snapshot.mergedBranchIds) {
      this.mergedBranchIds.add(id);
    }
    let maxCounter = 0;
    for (const bs of snapshot.branches) {
      const match = bs.id.match(/^branch-(\d+)$/);
      if (match) {
        maxCounter = Math.max(maxCounter, parseInt(match[1], 10));
      }
    }
    this.idCounter = maxCounter;
  }

  replayBranchAudit(
    branchId: string,
    entries: BranchAuditEntry[]
  ): Branch {
    const branch = this.branches.get(branchId);
    if (!branch) throw new Error(`Branch ${branchId} not found`);

    for (const entry of entries) {
      branch.engine.applyBatch(entry.changes, { now: entry.volatileNow });
    }
    return branch;
  }
}
