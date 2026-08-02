import type {
  AuditEntry,
  AuditPage,
  AuditQuery,
  BatchAck,
  CellDelta,
  CellKey,
  DependencyGraphSummary,
  SheetLike,
  WorkbookSnapshot,
  BranchEvent,
} from './types';
import { CalculationEngine } from './calculationEngine';

export interface AuditLogOptions {
  maxEntries?: number;
}

export class CalculationAuditLog {
  private entries: AuditEntry[] = [];
  private snapshots = new Map<number, { sheets: SheetLike[]; values: Record<CellKey, string>; errors: Record<CellKey, string> }>();
  private maxEntries: number;
  private seenBatchIds = new Set<string>();
  private seenClientOpIds = new Set<string>();
  private branchEvents: BranchEvent[] = [];

  constructor(opts: AuditLogOptions = {}) {
    this.maxEntries = opts.maxEntries ?? 2000;
  }

  size(): number {
    return this.entries.length;
  }

  recordInitial(
    engine: CalculationEngine,
    sheets: SheetLike[]
  ): AuditEntry {
    const version = engine.getVersion();
    const graphSummary = engine.getGraphSummary();
    const values = engine.getAllValues();
    const errors = engine.getAllErrors();
    const volatileCtx = engine.getVolatileContextSnapshot();
    const cycles = this.extractCycles(engine);

    const entry: AuditEntry = {
      version,
      batchId: `initial-v${version}`,
      baseVersion: 0,
      timestamp: new Date(volatileCtx.nowIso).toISOString(),
      directInputChanges: {},
      affectedNodes: [],
      recalculationOrder: [],
      cycles,
      valueDeltas: {},
      changedValueKeys: [],
      graphSummaryBefore: { nodeCount: 0, edgeCount: 0, formulaCount: 0, volatileCount: 0 },
      graphSummaryAfter: graphSummary,
      volatileContext: volatileCtx,
      durationMs: 0,
      noOp: false,
    };

    this.entries.push(entry);
    this.snapshots.set(version, {
      sheets: JSON.parse(JSON.stringify(sheets)),
      values: { ...values },
      errors: { ...errors },
    });
    this.trim();
    return entry;
  }

  recordBatch(
    ack: BatchAck,
    engine: CalculationEngine,
    beforeState: {
      values: Record<CellKey, string>;
      errors: Record<CellKey, string>;
      formulas: Record<CellKey, string | null>;
      graphSummary: DependencyGraphSummary;
    },
    sheets: SheetLike[]
  ): AuditEntry | null {
    if (this.seenBatchIds.has(ack.batchId)) {
      return null;
    }
    if (ack.clientOpId && this.seenClientOpIds.has(ack.clientOpId)) {
      return null;
    }

    const afterValues = engine.getAllValues();
    const afterErrors = engine.getAllErrors();
    const graphSummaryAfter = engine.getGraphSummary();

    const directInputChanges: Record<CellKey, CellDelta> = {};
    for (const [key, afterCell] of Object.entries(ack.appliedCells)) {
      const beforeValue = beforeState.values[key] ?? '';
      const beforeFormula = beforeState.formulas[key] ?? null;
      const beforeError = beforeState.errors[key];
      const afterError = afterErrors[key];
      const before = { value: beforeValue, formula: beforeFormula, error: beforeError };
      const after = { value: afterCell.value, formula: afterCell.formula, error: afterError };
      const changed =
        before.value !== after.value ||
        before.formula !== after.formula ||
        before.error !== after.error;
      if (changed) {
        directInputChanges[key] = { before, after };
      }
    }

    const valueDeltas: Record<CellKey, CellDelta> = {};
    const changedValueKeys: CellKey[] = [];
    const allKeys = new Set([...Object.keys(beforeState.values), ...Object.keys(afterValues)]);
    for (const key of allKeys) {
      const bv = beforeState.values[key] ?? '';
      const av = afterValues[key] ?? '';
      const be = beforeState.errors[key];
      const ae = afterErrors[key];
      const bf = beforeState.formulas[key] ?? null;
      const af = engine.getFormula(key);
      if (bv !== av || be !== ae || bf !== af) {
        valueDeltas[key] = {
          before: { value: bv, formula: bf, error: be },
          after: { value: av, formula: af, error: ae },
        };
        changedValueKeys.push(key);
      }
    }

    const noOp = changedValueKeys.length === 0 && Object.keys(directInputChanges).length === 0;

    const entry: AuditEntry = {
      version: ack.version,
      batchId: ack.batchId,
      clientOpId: ack.clientOpId,
      baseVersion: ack.baseVersion,
      timestamp: new Date().toISOString(),
      directInputChanges,
      affectedNodes: ack.result.recalculatedKeys.slice(),
      recalculationOrder: ack.result.recalculatedKeys.slice(),
      cycles: ack.result.cycles,
      valueDeltas,
      changedValueKeys,
      graphSummaryBefore: beforeState.graphSummary,
      graphSummaryAfter,
      volatileContext: engine.getVolatileContextSnapshot(),
      durationMs: ack.result.durationMs,
      noOp,
    };

    this.seenBatchIds.add(ack.batchId);
    if (ack.clientOpId) {
      this.seenClientOpIds.add(ack.clientOpId);
    }

    if (!noOp) {
      this.entries.push(entry);
      this.snapshots.set(ack.version, {
        sheets: JSON.parse(JSON.stringify(sheets)),
        values: { ...afterValues },
        errors: { ...afterErrors },
      });
      this.trim();
    }

    return entry;
  }

  private trim(): void {
    while (this.entries.length > this.maxEntries) {
      const removed = this.entries.shift();
      if (removed) {
        this.snapshots.delete(removed.version);
      }
    }
  }

  private extractCycles(engine: CalculationEngine): { path: CellKey[]; nodes: CellKey[] }[] {
    const cycles: { path: CellKey[]; nodes: CellKey[] }[] = [];
    for (const key of engine.getCycleKeys()) {
      cycles.push({ path: [key, key], nodes: [key] });
    }
    return cycles;
  }

  query(query: AuditQuery = {}): AuditPage {
    const limit = query.limit ?? 50;
    const offset = query.offset ?? 0;
    let filtered = this.entries;
    if (query.sinceVersion !== undefined) {
      filtered = filtered.filter((e) => e.version > query.sinceVersion!);
    }
    if (!query.includeNoOp) {
      filtered = filtered.filter((e) => !e.noOp);
    }
    const total = filtered.length;
    const paged = filtered.slice(offset, offset + limit);
    const oldest = this.entries.length > 0 ? this.entries[0].version : 0;
    const latest = this.entries.length > 0 ? this.entries[this.entries.length - 1].version : 0;
    return {
      entries: paged,
      total,
      offset,
      limit,
      hasMore: offset + paged.length < total,
      oldestVersion: oldest,
      latestVersion: latest,
    };
  }

  getEntry(version: number): AuditEntry | undefined {
    return this.entries.find((e) => e.version === version);
  }

  getSnapshot(version: number): WorkbookSnapshot | undefined {
    const snap = this.snapshots.get(version);
    const entry = this.getEntry(version);
    if (!snap || !entry) return undefined;
    const replayEngine = new CalculationEngine({ initialVersion: version });
    replayEngine.loadSheets(snap.sheets);
    const graphSummary = replayEngine.getGraphSummary();
    return {
      version,
      sheets: JSON.parse(JSON.stringify(snap.sheets)),
      values: { ...snap.values },
      errors: { ...snap.errors },
      graphSummary,
      cycles: entry.cycles,
      auditVersion: version,
    };
  }

  getLatestVersion(): number {
    return this.entries.length > 0 ? this.entries[this.entries.length - 1].version : 0;
  }

  getOldestVersion(): number {
    return this.entries.length > 0 ? this.entries[0].version : 0;
  }

  exportAll(): AuditEntry[] {
    return this.entries.map((e) => JSON.parse(JSON.stringify(e)));
  }

  exportRange(sinceVersion?: number, untilVersion?: number): AuditEntry[] {
    return this.entries
      .filter((e) => {
        if (sinceVersion !== undefined && e.version <= sinceVersion) return false;
        if (untilVersion !== undefined && e.version > untilVersion) return false;
        return true;
      })
      .map((e) => JSON.parse(JSON.stringify(e)));
  }

  isDuplicateBatch(batchId: string): boolean {
    return this.seenBatchIds.has(batchId);
  }

  isDuplicateClientOp(clientOpId: string): boolean {
    return this.seenClientOpIds.has(clientOpId);
  }

  recordBranchEvent(event: BranchEvent): void {
    this.branchEvents.push(event);
  }

  getBranchEvents(branchId?: string): BranchEvent[] {
    const events = branchId
      ? this.branchEvents.filter((e) => e.branchId === branchId)
      : this.branchEvents.slice();
    return events.map((e) => JSON.parse(JSON.stringify(e)));
  }

  exportBranchEvents(sinceTimestamp?: string): BranchEvent[] {
    let events = this.branchEvents;
    if (sinceTimestamp) {
      events = events.filter((e) => e.timestamp > sinceTimestamp);
    }
    return events.map((e) => JSON.parse(JSON.stringify(e)));
  }

  restoreBranchEvents(events: BranchEvent[]): void {
    this.branchEvents = events.map((e) => JSON.parse(JSON.stringify(e)));
  }
}
