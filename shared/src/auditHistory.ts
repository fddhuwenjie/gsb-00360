import { CalcEngine } from './calcEngine';
import type { DependencyGraph } from './dependencyGraph';
import type { CellChange, CellState, SheetInfo } from './types';

export interface AuditCellState {
  value: string;
  formula: string | null;
  computed: string;
  error: string | null;
}

export interface AuditDirectChange {
  sheetId: string;
  address: string;
  before: AuditCellState | null;
  after: AuditCellState | null;
}

export interface AuditEntry {
  version: number;
  timestamp: number;
  batchId: string | null;
  origin: string | null;
  directChanges: AuditDirectChange[];
  affectedNodes: string[];
  recalculationOrder: string[];
  affectedCount: number;
  cyclePaths: string[][];
  volatileNow: number;
  graphSummary: { nodeCount: number; edgeCount: number; formulaNodeCount: number };
  changes: CellChange[];
  results: Record<string, { computed: string; error: string | null }>;
}

export interface AuditBaseline {
  version: 0;
  timestamp: number;
  cells: Record<string, AuditCellState>;
  sheets: SheetInfo[];
  graph: ReturnType<DependencyGraph['toSnapshot']>;
}

export interface MaterializedVersion {
  version: number;
  cells: Record<string, AuditCellState>;
  graphSummary: { nodeCount: number; edgeCount: number; formulaNodeCount: number };
  cyclePaths: string[][];
}

export interface AuditPage {
  entries: AuditEntry[];
  total: number;
  offset: number;
  limit: number;
  hasMore: boolean;
}

export interface AuditRecordInput {
  version: number;
  batchId: string | null;
  origin: string | null;
  changes: CellChange[];
  results: Record<string, { computed: string; error: string | null }>;
  result: {
    recalculatedKeys: string[];
    recalculationOrder: string[];
    affectedCount: number;
    cyclePaths: string[][];
    beforeStates: Record<string, CellState>;
    afterStates: Record<string, CellState>;
    directChangeKeys: string[];
    volatileNow: number;
    graphSummary: { nodeCount: number; edgeCount: number; formulaNodeCount: number };
  };
  timestamp?: number;
}

export function redactIdentity(clientId: string | null | undefined): string | null {
  if (!clientId) return null;
  let hash = 5381;
  for (let i = 0; i < clientId.length; i++) {
    hash = ((hash << 5) + hash + clientId.charCodeAt(i)) & 0xffffffff;
  }
  return 'u-' + (hash >>> 0).toString(16).padStart(8, '0');
}

function toAuditCellState(state: CellState | undefined): AuditCellState | null {
  if (!state) return null;
  return {
    value: state.value,
    formula: state.formula,
    computed: state.computed,
    error: state.error,
  };
}

export class AuditHistory {
  private entries: AuditEntry[] = [];
  private baseline: AuditBaseline | null = null;
  private processedBatchIds: Set<string> = new Set();

  setBaseline(
    cells: Map<string, CellState>,
    sheets: SheetInfo[],
    graph: DependencyGraph,
    timestamp?: number
  ): void {
    const cellSnapshots: Record<string, AuditCellState> = {};
    for (const [key, state] of cells) {
      cellSnapshots[key] = {
        value: state.value,
        formula: state.formula,
        computed: state.computed,
        error: state.error,
      };
    }
    this.baseline = {
      version: 0,
      timestamp: timestamp ?? Date.now(),
      cells: cellSnapshots,
      sheets: sheets.map((s) => ({ ...s })),
      graph: graph.toSnapshot(),
    };
    this.entries = [];
    this.processedBatchIds.clear();
  }

  reset(): void {
    this.entries = [];
    this.processedBatchIds.clear();
    this.baseline = null;
  }

  hasBaseline(): boolean {
    return this.baseline !== null;
  }

  isDuplicateBatch(batchId: string | null | undefined): boolean {
    if (!batchId) return false;
    return this.processedBatchIds.has(batchId);
  }

  record(input: AuditRecordInput): AuditEntry | null {
    if (input.batchId && this.processedBatchIds.has(input.batchId)) {
      return null;
    }

    const directChanges: AuditDirectChange[] = [];
    for (const key of input.result.directChangeKeys) {
      const change = input.changes.find((c) => `${c.sheetId}::${c.address.toUpperCase()}` === key);
      if (!change) continue;
      directChanges.push({
        sheetId: change.sheetId,
        address: change.address,
        before: toAuditCellState(input.result.beforeStates[key]),
        after: toAuditCellState(input.result.afterStates[key]),
      });
    }

    const entry: AuditEntry = {
      version: input.version,
      timestamp: input.timestamp ?? Date.now(),
      batchId: input.batchId,
      origin: redactIdentity(input.origin),
      directChanges,
      affectedNodes: [...input.result.recalculatedKeys],
      recalculationOrder: [...input.result.recalculationOrder],
      affectedCount: input.result.affectedCount,
      cyclePaths: input.result.cyclePaths.map((p) => [...p]),
      volatileNow: input.result.volatileNow,
      graphSummary: { ...input.result.graphSummary },
      changes: input.changes.map((c) => ({ ...c })),
      results: Object.fromEntries(
        Object.entries(input.results).map(([k, v]) => [k, { ...v }])
      ),
    };

    this.entries.push(entry);
    if (input.batchId) {
      this.processedBatchIds.add(input.batchId);
    }
    return entry;
  }

  getEntry(version: number): AuditEntry | undefined {
    return this.entries.find((e) => e.version === version);
  }

  get latestVersion(): number {
    if (this.entries.length === 0) return 0;
    return this.entries[this.entries.length - 1].version;
  }

  get size(): number {
    return this.entries.length;
  }

  listVersions(opts: { offset?: number; limit?: number } = {}): AuditPage {
    const offset = Math.max(0, opts.offset ?? 0);
    const limit = Math.max(1, Math.min(opts.limit ?? 100, 1000));
    const total = this.entries.length;
    const slice = this.entries.slice(offset, offset + limit);
    return {
      entries: slice,
      total,
      offset,
      limit,
      hasMore: offset + slice.length < total,
    };
  }

  listVersionsDesc(opts: { offset?: number; limit?: number } = {}): AuditPage {
    const offset = Math.max(0, opts.offset ?? 0);
    const limit = Math.max(1, Math.min(opts.limit ?? 100, 1000));
    const total = this.entries.length;
    const reversed = [...this.entries].reverse();
    const slice = reversed.slice(offset, offset + limit);
    return {
      entries: slice,
      total,
      offset,
      limit,
      hasMore: offset + slice.length < total,
    };
  }

  exportAll(): { baseline: AuditBaseline | null; entries: AuditEntry[]; exportedAt: number } {
    return {
      baseline: this.baseline
        ? {
            ...this.baseline,
            cells: { ...this.baseline.cells },
            sheets: this.baseline.sheets.map((s) => ({ ...s })),
          }
        : null,
      entries: this.entries.map((e) => ({
        ...e,
        directChanges: e.directChanges.map((d) => ({ ...d })),
        affectedNodes: [...e.affectedNodes],
        recalculationOrder: [...e.recalculationOrder],
        cyclePaths: e.cyclePaths.map((p) => [...p]),
        changes: e.changes.map((c) => ({ ...c })),
      })),
      exportedAt: Date.now(),
    };
  }

  materializeEngine(targetVersion: number): CalcEngine {
    if (!this.baseline) {
      throw new Error('No baseline set; cannot materialize');
    }
    if (targetVersion < 0) {
      throw new Error(`Invalid target version: ${targetVersion}`);
    }

    const engine = new CalcEngine(this.baseline.sheets.map((s) => ({ ...s })));

    for (const [key, cell] of Object.entries(this.baseline.cells)) {
      engine.cells.set(key, {
        value: cell.value,
        formula: cell.formula,
        computed: cell.computed,
        error: cell.error,
        version: 0,
      });
    }
    engine.graph.loadSnapshot(this.baseline.graph);

    for (const entry of this.entries) {
      if (entry.version > targetVersion) break;
      engine.applyBatch(entry.changes, { now: entry.volatileNow });
    }

    return engine;
  }

  materialize(targetVersion: number): MaterializedVersion {
    if (!this.baseline) {
      throw new Error('No baseline set; cannot materialize');
    }

    const engine = this.materializeEngine(targetVersion);

    const cells: Record<string, AuditCellState> = {};
    for (const [key, state] of engine.cells) {
      cells[key] = {
        value: state.value,
        formula: state.formula,
        computed: state.computed,
        error: state.error,
      };
    }

    const effectiveVersion = Math.min(targetVersion, this.latestVersion);
    const effectiveEntry = this.entries.find((e) => e.version === effectiveVersion);

    return {
      version: effectiveVersion,
      cells,
      graphSummary: engine.graph.summary(),
      cyclePaths: effectiveEntry ? effectiveEntry.cyclePaths : [],
    };
  }

  getEntries(): readonly AuditEntry[] {
    return this.entries;
  }

  getBaseline(): AuditBaseline | null {
    return this.baseline;
  }
}
