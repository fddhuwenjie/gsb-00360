import { createHash } from 'node:crypto';
import { CalculationEngine } from './calculationEngine';
import type {
  BatchOperation,
  CellKey,
  MergeConflict,
  MergeResult,
  ScenarioBranchMeta,
  SheetLike,
  BranchOperation,
  BranchComparison,
  BranchCellDiff,
  BranchStatus,
} from './types';

export interface ScenarioBranch {
  meta: ScenarioBranchMeta;
  baseSheets: SheetLike[];
  sheets: SheetLike[];
  engine: CalculationEngine;
  baseVersion: number;
  version: number;
  operations: BranchOperation[];
  baselineCells: Map<CellKey, { value: string; formula: string | null }>;
}

function cloneSheets(sheets: SheetLike[]): SheetLike[] {
  return JSON.parse(JSON.stringify(sheets));
}

function captureBaseline(sheets: SheetLike[]): Map<CellKey, { value: string; formula: string | null }> {
  const map = new Map<CellKey, { value: string; formula: string | null }>();
  for (const sheet of sheets) {
    for (const [addr, cell] of Object.entries(sheet.cells)) {
      map.set(`${sheet.id}!${addr.toUpperCase()}`, { value: cell.value, formula: cell.formula });
    }
  }
  return map;
}

function fingerprint(operations: BranchOperation[]): string {
  const hash = createHash('sha256');
  for (const op of operations) {
    hash.update(op.opId);
    hash.update(op.timestamp);
    hash.update(op.sheetId);
    const cellKeys = Object.keys(op.cells).sort();
    for (const k of cellKeys) {
      hash.update(k);
      hash.update(op.cells[k].value);
      hash.update(op.cells[k].formula ?? '');
    }
  }
  return hash.digest('hex').substring(0, 16);
}

let branchCounter = 0;
function generateBranchId(): string {
  branchCounter++;
  return `branch-${Date.now().toString(36)}-${branchCounter.toString(36)}`;
}

export function createBranch(
  name: string,
  baseVersion: number,
  baseSheets: SheetLike[]
): ScenarioBranch {
  const sheets = cloneSheets(baseSheets);
  const engine = new CalculationEngine({ initialVersion: 0 });
  engine.loadSheets(sheets);
  engine.recalculateAll();
  const baseline = captureBaseline(sheets);
  const now = new Date().toISOString();
  const meta: ScenarioBranchMeta = {
    id: generateBranchId(),
    name,
    baseVersion,
    createdAt: now,
    status: 'open',
    headVersion: 0,
    operationCount: 0,
    fingerprint: fingerprint([]),
  };
  return {
    meta,
    baseSheets: cloneSheets(baseSheets),
    sheets,
    engine,
    baseVersion,
    version: 0,
    operations: [],
    baselineCells: baseline,
  };
}

export function applyBranchOperation(
  branch: ScenarioBranch,
  op: Omit<BranchOperation, 'opId' | 'timestamp'> & { opId?: string; timestamp?: string }
): BranchOperation {
  if (branch.meta.status !== 'open') {
    throw new Error(`Branch ${branch.meta.id} is not open (status: ${branch.meta.status})`);
  }
  const operation: BranchOperation = {
    opId: op.opId ?? `bop-${Date.now().toString(36)}-${Math.random().toString(36).substring(2, 8)}`,
    timestamp: op.timestamp ?? new Date().toISOString(),
    sheetId: op.sheetId,
    cells: op.cells,
  };

  const changedKeys: CellKey[] = [];
  const affectedKeys: CellKey[] = [];
  for (const [addr, cell] of Object.entries(operation.cells)) {
    const result = branch.engine.setCellRaw(operation.sheetId, addr, cell);
    changedKeys.push(result.key);
    affectedKeys.push(...result.affectedDependents);
  }
  const allChanged = Array.from(new Set([...changedKeys, ...affectedKeys]));
  branch.engine.recalculate(allChanged);

  branch.version++;
  branch.meta.headVersion = branch.version;
  branch.operations.push(operation);
  branch.meta.operationCount = branch.operations.length;
  branch.meta.fingerprint = fingerprint(branch.operations);
  return operation;
}

function getCurrentCell(
  sheets: SheetLike[],
  key: CellKey
): { value: string; formula: string | null } | undefined {
  const idx = key.indexOf('!');
  const sheetId = key.substring(0, idx);
  const addr = key.substring(idx + 1);
  const sheet = sheets.find((s) => s.id === sheetId);
  if (!sheet) return undefined;
  const cell = sheet.cells[addr];
  if (!cell) return undefined;
  return { value: cell.value, formula: cell.formula };
}

function cellEquals(
  a?: { value: string; formula: string | null },
  b?: { value: string; formula: string | null }
): boolean {
  if (!a && !b) return true;
  if (!a || !b) return false;
  return a.value === b.value && a.formula === b.formula;
}

export function compareBranch(
  branch: ScenarioBranch,
  mainSheets: SheetLike[],
  mainVersion: number,
  mainValues: Record<CellKey, string>,
  mainErrors: Record<CellKey, string>
): BranchComparison {
  const diffs: BranchCellDiff[] = [];
  const branchOnlyChanges: CellKey[] = [];
  const mainOnlyChanges: CellKey[] = [];
  const conflicts: CellKey[] = [];

  const allKeys = new Set<CellKey>();
  for (const k of branch.baselineCells.keys()) allKeys.add(k);
  for (const sheet of branch.sheets) {
    for (const addr of Object.keys(sheet.cells)) allKeys.add(`${sheet.id}!${addr.toUpperCase()}`);
  }
  for (const sheet of mainSheets) {
    for (const addr of Object.keys(sheet.cells)) allKeys.add(`${sheet.id}!${addr.toUpperCase()}`);
  }

  for (const key of allKeys) {
    const base = branch.baselineCells.get(key);
    const branchCell = getCurrentCell(branch.sheets, key);
    const mainCell = getCurrentCell(mainSheets, key);
    const branchChanged = !cellEquals(base, branchCell);
    const mainChanged = !cellEquals(base, mainCell);

    let kind: BranchCellDiff['kind'] = 'same';
    if (branchChanged && mainChanged) {
      if (!cellEquals(branchCell, mainCell)) {
        kind = 'conflict';
        conflicts.push(key);
      } else {
        kind = 'same';
      }
    } else if (branchChanged) {
      if (base && !branchCell) kind = 'removed-on-branch';
      else if (!base && branchCell) kind = 'added-on-branch';
      else kind = 'changed-on-branch';
      branchOnlyChanges.push(key);
    } else if (mainChanged) {
      if (base && !mainCell) kind = 'removed-on-main';
      else if (!base && mainCell) kind = 'added-on-main';
      else kind = 'changed-on-main';
      mainOnlyChanges.push(key);
    }

    if (kind !== 'same') {
      diffs.push({
        key,
        base,
        main: mainCell,
        branch: branchCell,
        kind,
      });
    }
  }

  const affectedNodes = new Set<CellKey>();
  const queue: CellKey[] = [];
  for (const key of branchOnlyChanges) {
    for (const dep of branch.engine.graph.getDependents(key)) {
      if (!affectedNodes.has(dep)) {
        affectedNodes.add(dep);
        queue.push(dep);
      }
    }
  }
  let head = 0;
  while (head < queue.length) {
    const current = queue[head++];
    for (const dep of branch.engine.graph.getDependents(current)) {
      if (!affectedNodes.has(dep)) {
        affectedNodes.add(dep);
        queue.push(dep);
      }
    }
  }

  return {
    branchId: branch.meta.id,
    branchName: branch.meta.name,
    baseVersion: branch.baseVersion,
    mainVersion,
    branchVersion: branch.version,
    diffs,
    branchOnlyChanges,
    mainOnlyChanges,
    conflicts,
    branchValues: branch.engine.getAllValues(),
    branchErrors: branch.engine.getAllErrors(),
    mainValues,
    mainErrors,
    affectedNodes: Array.from(affectedNodes),
  };
}

export interface MergeInput {
  branch: ScenarioBranch;
  mainEngine: CalculationEngine;
  mainSheets: SheetLike[];
  mainVersion: number;
  branchOperations?: BranchOperation[];
}

export function mergeBranch(input: MergeInput): MergeResult {
  const { branch, mainEngine, mainSheets, mainVersion } = input;

  if (branch.meta.status === 'merged') {
    return {
      ok: false,
      conflicts: [],
      branch: branch.meta,
      recalculatedKeys: [],
      affectedNodes: [],
      appliedChanges: {},
    };
  }

  const comparison = compareBranch(
    branch,
    mainSheets,
    mainVersion,
    mainEngine.getAllValues(),
    mainEngine.getAllErrors()
  );

  const conflicts: MergeConflict[] = [];
  const appliedChanges: Record<CellKey, { value: string; formula: string | null }> = {};

  for (const diff of comparison.diffs) {
    if (diff.kind === 'conflict') {
      conflicts.push({
        key: diff.key,
        base: diff.base ?? { value: '', formula: null },
        main: diff.main ?? { value: '', formula: null },
        branch: diff.branch ?? { value: '', formula: null },
      });
    }
  }

  if (conflicts.length > 0) {
    return {
      ok: false,
      conflicts,
      branch: branch.meta,
      recalculatedKeys: [],
      affectedNodes: [],
      appliedChanges: {},
    };
  }

  const changedKeys: CellKey[] = [];
  const allAffected: CellKey[] = [];

  for (const key of comparison.branchOnlyChanges) {
    const branchCell = getCurrentCell(branch.sheets, key);
    const idx = key.indexOf('!');
    const sheetId = key.substring(0, idx);
    const addr = key.substring(idx + 1);
    if (branchCell) {
      const result = mainEngine.setCellRaw(sheetId, addr, branchCell);
      changedKeys.push(result.key);
      allAffected.push(...result.affectedDependents);
      appliedChanges[key] = branchCell;
    }
  }

  const toRecalc = Array.from(new Set([...changedKeys, ...allAffected]));
  const result = mainEngine.recalculate(toRecalc);
  mainEngine.setVersion(mainVersion + 1);

  for (const key of Object.keys(appliedChanges)) {
    const idx = key.indexOf('!');
    const sheetId = key.substring(0, idx);
    const addr = key.substring(idx + 1);
    const targetSheet = mainSheets.find((s) => s.id === sheetId);
    if (targetSheet) {
      const cell = appliedChanges[key];
      targetSheet.cells[addr] = { value: cell.value, formula: cell.formula };
    }
  }

  branch.meta.status = 'merged';
  branch.meta.mergedAt = new Date().toISOString();
  branch.meta.mergedIntoVersion = mainVersion + 1;

  return {
    ok: true,
    conflicts: [],
    mergedVersion: mainVersion + 1,
    branch: branch.meta,
    recalculatedKeys: result.recalculatedKeys,
    affectedNodes: comparison.affectedNodes,
    appliedChanges,
  };
}

export function abandonBranch(branch: ScenarioBranch): ScenarioBranchMeta {
  branch.meta.status = 'abandoned';
  return branch.meta;
}

export function restoreBranchFromOperations(
  name: string,
  id: string,
  baseVersion: number,
  baseSheets: SheetLike[],
  operations: BranchOperation[],
  createdAt: string,
  status: BranchStatus,
  mergedAt?: string,
  mergedIntoVersion?: number
): ScenarioBranch {
  const branch = createBranch(name, baseVersion, baseSheets);
  branch.meta.id = id;
  branch.meta.createdAt = createdAt;
  for (const op of operations) {
    applyBranchOperation(branch, {
      opId: op.opId,
      timestamp: op.timestamp,
      sheetId: op.sheetId,
      cells: op.cells,
    });
  }
  branch.meta.status = status;
  if (mergedAt) branch.meta.mergedAt = mergedAt;
  if (mergedIntoVersion !== undefined) branch.meta.mergedIntoVersion = mergedIntoVersion;
  branch.meta.fingerprint = fingerprint(operations);
  return branch;
}

export function computeBranchFingerprint(operations: BranchOperation[]): string {
  return fingerprint(operations);
}
