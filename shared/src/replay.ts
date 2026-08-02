import { CalculationEngine } from './calculationEngine';
import type {
  AuditEntry,
  CellKey,
  DependencyGraphSummary,
  SheetLike,
  WorkbookSnapshot,
} from './types';

export interface ReplayResult {
  targetVersion: number;
  sheets: SheetLike[];
  values: Record<CellKey, string>;
  errors: Record<CellKey, string>;
  graphSummary: DependencyGraphSummary;
  cycles: { path: CellKey[]; nodes: CellKey[] }[];
  durationMs: number;
}

export interface ReplayVerification {
  matches: boolean;
  mismatchedValues: CellKey[];
  mismatchedErrors: CellKey[];
  graphSummaryMatches: boolean;
  targetVersion: number;
}

export function replayFromInitial(
  initialSheets: SheetLike[],
  entries: AuditEntry[],
  targetVersion?: number,
  fixedNow?: Date
): ReplayResult {
  const start = Date.now();
  const engine = new CalculationEngine({ now: fixedNow ?? new Date('2025-01-01T00:00:00Z') });
  const sheets: SheetLike[] = JSON.parse(JSON.stringify(initialSheets));
  engine.loadSheets(sheets);
  engine.recalculateAll(fixedNow ?? new Date('2025-01-01T00:00:00Z'));

  const targetEntries = targetVersion !== undefined
    ? entries.filter((e) => e.version <= targetVersion && !e.noOp)
    : entries.filter((e) => !e.noOp);

  for (const entry of targetEntries) {
    for (const key of Object.keys(entry.directInputChanges)) {
      const delta = entry.directInputChanges[key];
      const idx = key.indexOf('!');
      const sheetId = key.substring(0, idx);
      const addr = key.substring(idx + 1);
      let sheet = sheets.find((s) => s.id === sheetId);
      if (!sheet) {
        sheet = { id: sheetId, name: sheetId, cells: {} };
        sheets.push(sheet);
      }
      if (delta.after.value === '' && delta.after.formula === null) {
        delete sheet.cells[addr];
      } else {
        sheet.cells[addr] = { value: delta.after.value, formula: delta.after.formula };
      }
    }
    engine.loadSheets(sheets);
    engine.setVersion(entry.version - 1);
    const changedKeys = Object.keys(entry.directInputChanges);
    const allAffected = new Set<CellKey>(changedKeys);
    for (const key of changedKeys) {
      for (const dep of engine.graph.getDependents(key)) {
        allAffected.add(dep);
      }
    }
    engine.recalculate(Array.from(allAffected), fixedNow ?? new Date(entry.volatileContext.nowIso));
    engine.setVersion(entry.version);
  }

  const finalVersion = targetVersion ?? (targetEntries.length > 0 ? targetEntries[targetEntries.length - 1].version : engine.getVersion());

  return {
    targetVersion: finalVersion,
    sheets,
    values: engine.getAllValues(),
    errors: engine.getAllErrors(),
    graphSummary: engine.getGraphSummary(),
    cycles: entries.find((e) => e.version === finalVersion)?.cycles ?? [],
    durationMs: Date.now() - start,
  };
}

export function verifyReplay(
  initialSheets: SheetLike[],
  entries: AuditEntry[],
  expected: WorkbookSnapshot
): ReplayVerification {
  const replayed = replayFromInitial(initialSheets, entries, expected.version);

  const mismatchedValues: CellKey[] = [];
  const allValueKeys = new Set([...Object.keys(replayed.values), ...Object.keys(expected.values)]);
  for (const key of allValueKeys) {
    if ((replayed.values[key] ?? '') !== (expected.values[key] ?? '')) {
      mismatchedValues.push(key);
    }
  }

  const mismatchedErrors: CellKey[] = [];
  const allErrorKeys = new Set([...Object.keys(replayed.errors), ...Object.keys(expected.errors)]);
  for (const key of allErrorKeys) {
    if ((replayed.errors[key] ?? '') !== (expected.errors[key] ?? '')) {
      mismatchedErrors.push(key);
    }
  }

  const graphSummaryMatches =
    replayed.graphSummary.nodeCount === expected.graphSummary.nodeCount &&
    replayed.graphSummary.edgeCount === expected.graphSummary.edgeCount &&
    replayed.graphSummary.formulaCount === expected.graphSummary.formulaCount &&
    replayed.graphSummary.volatileCount === expected.graphSummary.volatileCount;

  return {
    matches: mismatchedValues.length === 0 && mismatchedErrors.length === 0 && graphSummaryMatches,
    mismatchedValues,
    mismatchedErrors,
    graphSummaryMatches,
    targetVersion: expected.version,
  };
}
