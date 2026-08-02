import { randomUUID } from 'node:crypto';
import { CalculationEngine } from './calculationEngine';
import { CalculationAuditLog } from './auditLog';
import { createApprovalSystem, type ApprovalSystemState } from './approvals';
import {
  createBranch,
  applyBranchOperation,
  compareBranch,
  mergeBranch,
  abandonBranch,
  restoreBranchFromOperations,
  computeBranchFingerprint,
  type ScenarioBranch,
} from './branches';
import type {
  BatchOperation,
  BatchAck,
  CellKey,
  SheetLike,
  AuditEntry,
  AuditPage,
  AuditQuery,
  WorkbookSnapshot,
  DependencyGraphSummary,
  ScenarioBranchMeta,
  BranchOperation,
  BranchComparison,
  MergeResult,
  BranchEvent,
} from './types';

export interface ServerWorkbook {
  id: string;
  engine: CalculationEngine;
  sheets: SheetLike[];
  version: number;
  batches: Map<string, { batchId: string; clientOpId?: string; version: number; baseVersion: number; cells: Record<CellKey, { value: string; formula: string | null }> }>;
  listeners: Set<(ack: BatchAck) => void>;
  history: { version: number; ack: BatchAck }[];
  auditLog: CalculationAuditLog;
  initialSnapshot: { sheets: SheetLike[] };
  branches: Map<string, ScenarioBranch>;
  approvals: ApprovalSystemState;
}

export function createWorkbook(id: string, sheets: SheetLike[]): ServerWorkbook {
  const engine = new CalculationEngine();
  const initialSheets = JSON.parse(JSON.stringify(sheets));
  for (const sheet of initialSheets) {
    engine.upsertSheet(sheet);
  }
  engine.loadSheets(initialSheets);
  const result = engine.recalculateAll();
  const auditLog = new CalculationAuditLog();
  auditLog.recordInitial(engine, initialSheets);
  const workbook: ServerWorkbook = {
    id,
    engine,
    sheets: initialSheets,
    version: result.calculationVersion,
    batches: new Map(),
    listeners: new Set(),
    history: [],
    auditLog,
    initialSnapshot: { sheets: JSON.parse(JSON.stringify(initialSheets)) },
    branches: new Map(),
    approvals: createApprovalSystem(),
  };
  return workbook;
}

export interface ApplyBatchResult {
  ack: BatchAck;
  workbook: ServerWorkbook;
  auditEntry: AuditEntry | null;
  skipped: boolean;
  skipReason?: string;
}

function captureBeforeState(engine: CalculationEngine, keys: CellKey[]): {
  values: Record<CellKey, string>;
  errors: Record<CellKey, string>;
  formulas: Record<CellKey, string | null>;
  graphSummary: DependencyGraphSummary;
} {
  const values: Record<CellKey, string> = {};
  const errors: Record<CellKey, string> = {};
  const formulas: Record<CellKey, string | null> = {};
  for (const key of keys) {
    const cell = engine.getCell(key);
    values[key] = cell.value;
    formulas[key] = cell.formula;
    const err = engine.getError(key);
    if (err) errors[key] = err;
  }
  return { values, errors, formulas, graphSummary: engine.getGraphSummary() };
}

export function applyBatch(workbook: ServerWorkbook, op: BatchOperation): ApplyBatchResult {
  if (op.clientOpId && workbook.auditLog.isDuplicateClientOp(op.clientOpId)) {
    const existing = Array.from(workbook.batches.values()).find(
      (b) => b.clientOpId === op.clientOpId
    );
    if (existing) {
      const existingAck = workbook.history.find((h) => h.version === existing.version)?.ack;
      if (existingAck) {
        return { ack: existingAck, workbook, auditEntry: null, skipped: true, skipReason: 'duplicate-client-op' };
      }
    }
  }

  const baseVersion = op.baseVersion ?? workbook.version;
  const candidateKeys: CellKey[] = [];
  for (const addr of Object.keys(op.cells)) {
    candidateKeys.push(`${op.sheetId}!${addr.toUpperCase()}`);
  }
  const beforeState = captureBeforeState(workbook.engine, candidateKeys);

  let hasActualChange = false;
  for (const [addr, cell] of Object.entries(op.cells)) {
    const key = `${op.sheetId}!${addr.toUpperCase()}`;
    const current = workbook.engine.getCell(key);
    if (current.value !== cell.value || current.formula !== cell.formula) {
      hasActualChange = true;
      break;
    }
  }

  if (!hasActualChange) {
    const noOpAck: BatchAck = {
      batchId: randomUUID(),
      clientOpId: op.clientOpId,
      baseVersion,
      version: workbook.version,
      result: {
        values: workbook.engine.getAllValues(),
        errors: workbook.engine.getAllErrors(),
        calculationVersion: workbook.version,
        recalculatedKeys: [],
        cycles: [],
        changedKeys: [],
        durationMs: 0,
      },
      appliedCells: {},
    };
    return {
      ack: noOpAck,
      workbook,
      auditEntry: null,
      skipped: true,
      skipReason: 'no-op',
    };
  }

  const changedKeys: CellKey[] = [];
  const allAffected: CellKey[] = [];
  const appliedCells: Record<CellKey, { value: string; formula: string | null }> = {};

  for (const [addr, cell] of Object.entries(op.cells)) {
    const result = workbook.engine.setCellRaw(op.sheetId, addr, cell);
    changedKeys.push(result.key);
    allAffected.push(...result.affectedDependents);
    appliedCells[result.key] = { value: cell.value, formula: cell.formula };
  }

  for (const dep of allAffected) {
    if (!changedKeys.includes(dep)) {
      changedKeys.push(dep);
    }
  }

  const result = workbook.engine.recalculate(changedKeys);
  workbook.version = result.calculationVersion;

  const batchId = randomUUID();
  const ack: BatchAck = {
    batchId,
    clientOpId: op.clientOpId,
    baseVersion,
    version: workbook.version,
    result,
    appliedCells,
  };

  workbook.batches.set(batchId, {
    batchId,
    clientOpId: op.clientOpId,
    version: workbook.version,
    baseVersion,
    cells: appliedCells,
  });
  workbook.history.push({ version: workbook.version, ack });
  if (workbook.history.length > 1000) {
    workbook.history.shift();
  }

  const auditEntry = workbook.auditLog.recordBatch(
    ack,
    workbook.engine,
    beforeState,
    workbook.sheets
  );

  if (auditEntry || hasActualChange) {
    for (const listener of workbook.listeners) {
      listener(ack);
    }
  }

  return {
    ack,
    workbook,
    auditEntry,
    skipped: !hasActualChange,
    skipReason: !hasActualChange ? 'no-op' : undefined,
  };
}

export function subscribe(workbook: ServerWorkbook, listener: (ack: BatchAck) => void): () => void {
  workbook.listeners.add(listener);
  return () => {
    workbook.listeners.delete(listener);
  };
}

export function getSnapshot(workbook: ServerWorkbook): {
  version: number;
  sheets: SheetLike[];
  values: Record<CellKey, string>;
  errors: Record<CellKey, string>;
} {
  return {
    version: workbook.version,
    sheets: JSON.parse(JSON.stringify(workbook.sheets)),
    values: workbook.engine.getAllValues(),
    errors: workbook.engine.getAllErrors(),
  };
}

export function getMissedBatches(workbook: ServerWorkbook, sinceVersion: number): BatchAck[] {
  return workbook.history
    .filter((h) => h.version > sinceVersion)
    .map((h) => h.ack);
}

export function queryAuditLog(workbook: ServerWorkbook, query: AuditQuery): AuditPage {
  return workbook.auditLog.query(query);
}

export function getAuditEntry(workbook: ServerWorkbook, version: number): AuditEntry | undefined {
  return workbook.auditLog.getEntry(version);
}

export function getWorkbookSnapshotAtVersion(workbook: ServerWorkbook, version: number): WorkbookSnapshot | undefined {
  return workbook.auditLog.getSnapshot(version);
}

export function exportAuditLog(workbook: ServerWorkbook, sinceVersion?: number, untilVersion?: number): AuditEntry[] {
  return workbook.auditLog.exportRange(sinceVersion, untilVersion);
}

function getSnapshotAtVersion(workbook: ServerWorkbook, version: number): { sheets: SheetLike[] } | null {
  const snap = workbook.auditLog.getSnapshot(version);
  if (snap) return { sheets: snap.sheets };
  if (version === 0 || version === 1) {
    return { sheets: JSON.parse(JSON.stringify(workbook.initialSnapshot.sheets)) };
  }
  return null;
}

export function createScenarioBranch(
  workbook: ServerWorkbook,
  name: string,
  baseVersion?: number
): { branch: ScenarioBranch; meta: ScenarioBranchMeta; baseSheets: SheetLike[] } {
  const version = baseVersion ?? workbook.version;
  const snapshot = getSnapshotAtVersion(workbook, version);
  if (!snapshot) {
    throw new Error(`Base version ${version} not found in audit log`);
  }
  const branch = createBranch(name, version, snapshot.sheets);
  workbook.branches.set(branch.meta.id, branch);

  const event: BranchEvent = {
    type: 'branch-created',
    branchId: branch.meta.id,
    branchName: name,
    baseVersion: version,
    timestamp: branch.meta.createdAt,
    fingerprint: branch.meta.fingerprint,
  };
  workbook.auditLog.recordBranchEvent(event);

  return { branch, meta: branch.meta, baseSheets: snapshot.sheets };
}

export function listBranches(workbook: ServerWorkbook): ScenarioBranchMeta[] {
  return Array.from(workbook.branches.values()).map((b) => ({ ...b.meta }));
}

export function getBranch(workbook: ServerWorkbook, branchId: string): ScenarioBranch | undefined {
  return workbook.branches.get(branchId);
}

export function applyBranchBatch(
  workbook: ServerWorkbook,
  branchId: string,
  op: Omit<BranchOperation, 'opId' | 'timestamp'> & { opId?: string; timestamp?: string }
): { operation: BranchOperation; meta: ScenarioBranchMeta } {
  const branch = workbook.branches.get(branchId);
  if (!branch) {
    throw new Error(`Branch ${branchId} not found`);
  }
  const operation = applyBranchOperation(branch, op);

  const event: BranchEvent = {
    type: 'branch-edited',
    branchId,
    branchName: branch.meta.name,
    baseVersion: branch.baseVersion,
    timestamp: operation.timestamp,
    fromVersion: branch.version - 1,
    toVersion: branch.version,
    operation,
    fingerprint: branch.meta.fingerprint,
  };
  workbook.auditLog.recordBranchEvent(event);

  return { operation, meta: { ...branch.meta } };
}

export function compareScenarioBranch(
  workbook: ServerWorkbook,
  branchId: string
): BranchComparison {
  const branch = workbook.branches.get(branchId);
  if (!branch) {
    throw new Error(`Branch ${branchId} not found`);
  }
  return compareBranch(
    branch,
    workbook.sheets,
    workbook.version,
    workbook.engine.getAllValues(),
    workbook.engine.getAllErrors()
  );
}

export function mergeScenarioBranch(
  workbook: ServerWorkbook,
  branchId: string
): MergeResult {
  const branch = workbook.branches.get(branchId);
  if (!branch) {
    throw new Error(`Branch ${branchId} not found`);
  }

  const result = mergeBranch({
    branch,
    mainEngine: workbook.engine,
    mainSheets: workbook.sheets,
    mainVersion: workbook.version,
  });

  if (result.ok && result.mergedVersion !== undefined) {
    workbook.version = result.mergedVersion;

    const beforeState: {
      values: Record<CellKey, string>;
      errors: Record<CellKey, string>;
      formulas: Record<CellKey, string | null>;
      graphSummary: DependencyGraphSummary;
    } = { values: {}, errors: {}, formulas: {}, graphSummary: workbook.engine.getGraphSummary() };
    const changedKeysList = Object.keys(result.appliedChanges);
    for (const key of changedKeysList) {
      beforeState.values[key] = '';
      beforeState.formulas[key] = null;
    }
    const syntheticAck: BatchAck = {
      batchId: `merge-${branchId}-${result.mergedVersion}`,
      baseVersion: branch.baseVersion,
      version: result.mergedVersion,
      result: {
        values: workbook.engine.getAllValues(),
        errors: workbook.engine.getAllErrors(),
        calculationVersion: result.mergedVersion,
        recalculatedKeys: result.recalculatedKeys,
        cycles: [],
        changedKeys: changedKeysList,
        durationMs: 0,
      },
      appliedCells: result.appliedChanges,
    };
    workbook.auditLog.recordBatch(syntheticAck, workbook.engine, beforeState, workbook.sheets);
    workbook.history.push({ version: result.mergedVersion, ack: syntheticAck });

    const event: BranchEvent = {
      type: 'branch-merged',
      branchId,
      branchName: branch.meta.name,
      baseVersion: branch.baseVersion,
      timestamp: branch.meta.mergedAt ?? new Date().toISOString(),
      mergedIntoVersion: result.mergedVersion,
      fingerprint: branch.meta.fingerprint,
    };
    workbook.auditLog.recordBranchEvent(event);
  }

  return result;
}

export function abandonScenarioBranch(
  workbook: ServerWorkbook,
  branchId: string
): ScenarioBranchMeta {
  const branch = workbook.branches.get(branchId);
  if (!branch) {
    throw new Error(`Branch ${branchId} not found`);
  }
  const meta = abandonBranch(branch);
  const event: BranchEvent = {
    type: 'branch-abandoned',
    branchId,
    branchName: branch.meta.name,
    baseVersion: branch.baseVersion,
    timestamp: new Date().toISOString(),
    fingerprint: branch.meta.fingerprint,
  };
  workbook.auditLog.recordBranchEvent(event);
  return meta;
}

export function restoreBranchesFromAuditLog(workbook: ServerWorkbook): void {
  const events = workbook.auditLog.getBranchEvents();
  const createdBranches = new Map<string, {
    name: string;
    baseVersion: number;
    createdAt: string;
    operations: BranchOperation[];
    status: 'open' | 'merged' | 'abandoned';
    mergedAt?: string;
    mergedIntoVersion?: number;
  }>();

  for (const event of events) {
    if (event.type === 'branch-created') {
      createdBranches.set(event.branchId, {
        name: event.branchName,
        baseVersion: event.baseVersion ?? 0,
        createdAt: event.timestamp,
        operations: [],
        status: 'open',
      });
    } else if (event.type === 'branch-edited' && event.operation) {
      const info = createdBranches.get(event.branchId);
      if (info) {
        info.operations.push(event.operation);
      }
    } else if (event.type === 'branch-merged') {
      const info = createdBranches.get(event.branchId);
      if (info) {
        info.status = 'merged';
        info.mergedAt = event.timestamp;
        info.mergedIntoVersion = event.mergedIntoVersion;
      }
    } else if (event.type === 'branch-abandoned') {
      const info = createdBranches.get(event.branchId);
      if (info) {
        info.status = 'abandoned';
      }
    }
  }

  for (const [id, info] of createdBranches) {
    const snapshot = getSnapshotAtVersion(workbook, info.baseVersion);
    if (!snapshot) continue;
    const restored = restoreBranchFromOperations(
      info.name,
      id,
      info.baseVersion,
      snapshot.sheets,
      info.operations,
      info.createdAt,
      info.status,
      info.mergedAt,
      info.mergedIntoVersion
    );
    workbook.branches.set(id, restored);
  }
}

export function exportBranchEvents(workbook: ServerWorkbook): BranchEvent[] {
  return workbook.auditLog.exportBranchEvents();
}

export function verifyBranchFingerprint(workbook: ServerWorkbook, branchId: string): {
  branchId: string;
  stored: string;
  computed: string;
  matches: boolean;
} {
  const branch = workbook.branches.get(branchId);
  if (!branch) {
    throw new Error(`Branch ${branchId} not found`);
  }
  const computed = computeBranchFingerprint(branch.operations);
  return {
    branchId,
    stored: branch.meta.fingerprint,
    computed,
    matches: computed === branch.meta.fingerprint,
  };
}

export {
  createApprovalSystem,
  addProtectedRange,
  removeProtectedRange,
  listProtectedRanges,
  cellIsProtected,
  createProposal,
  getProposal,
  listProposals,
  approveProposal,
  rejectProposal,
  withdrawProposal,
  expireProposal,
  markSuperseded,
  getApprovalEvents,
  restoreApprovalEvents,
  exportApprovalSystem,
  restoreApprovalSystem,
} from './approvals';
