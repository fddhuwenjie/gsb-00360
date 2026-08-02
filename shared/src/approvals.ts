import { randomUUID } from 'node:crypto';
import type {
  CellKey,
  ProtectedRange,
  FormulaApprovalProposal,
  ProposalChange,
  ProposalImpact,
  ProposalStatus,
  ApprovalRecord,
  ApprovalEvent,
  MergeConflict,
  CycleInfo,
  SheetLike,
} from './types';
import {
  type ServerWorkbook,
  createScenarioBranch,
  applyBranchBatch,
  compareScenarioBranch,
  mergeScenarioBranch,
  getBranch,
} from './serverCollab';
import { parseRangeAddress } from './cellRef';

let proposalCounter = 0;
function generateProposalId(): string {
  proposalCounter++;
  return `proposal-${Date.now().toString(36)}-${proposalCounter.toString(36)}`;
}

function addressInRange(sheetId: string, address: string, range: ProtectedRange): boolean {
  if (range.sheetId !== sheetId) return false;
  try {
    const cellPos = parseAddress(address);
    const parsed = parseRangeAddress(`${range.startAddress}:${range.endAddress}`);
    return (
      cellPos.row >= parsed.startRow &&
      cellPos.row <= parsed.endRow &&
      cellPos.col >= parsed.startCol &&
      cellPos.col <= parsed.endCol
    );
  } catch {
    return false;
  }
}

function parseAddress(addr: string): { row: number; col: number } {
  const match = addr.match(/^([A-Z]+)(\d+)$/);
  if (!match) throw new Error(`Invalid address: ${addr}`);
  let col = 0;
  for (let i = 0; i < match[1].length; i++) {
    col = col * 26 + (match[1].charCodeAt(i) - 64);
  }
  return { row: parseInt(match[2], 10) - 1, col: col - 1 };
}

function findProtectedRangesForCell(
  ranges: ProtectedRange[],
  sheetId: string,
  address: string
): ProtectedRange[] {
  return ranges.filter((r) => addressInRange(sheetId, address, r));
}

function computeProposalImpact(
  wb: ServerWorkbook,
  branch: ReturnType<typeof getBranch>,
  changes: ProposalChange[],
  protectedRanges: ProtectedRange[]
): ProposalImpact {
  const branchValues = branch!.engine.getAllValues();
  const branchErrors = branch!.engine.getAllErrors();
  const mainValues = wb.engine.getAllValues();
  const mainErrors = wb.engine.getAllErrors();

  const affectedNodesSet = new Set<CellKey>();
  for (const change of changes) {
    for (const dep of branch!.engine.graph.getDependents(change.key)) {
      affectedNodesSet.add(dep);
    }
  }
  let queue = Array.from(affectedNodesSet);
  let head = 0;
  while (head < queue.length) {
    const cur = queue[head++];
    for (const dep of branch!.engine.graph.getDependents(cur)) {
      if (!affectedNodesSet.has(dep)) {
        affectedNodesSet.add(dep);
        queue.push(dep);
      }
    }
  }

  const valueChanges: ProposalImpact['valueChanges'] = {};
  const errorChanges: ProposalImpact['errorChanges'] = {};
  const allCheckKeys = new Set<CellKey>([...changes.map((c) => c.key), ...affectedNodesSet]);
  for (const key of allCheckKeys) {
    const bv = branchValues[key] ?? '';
    const mv = mainValues[key] ?? '';
    const be = branchErrors[key];
    const me = mainErrors[key];
    if (bv !== mv || be !== me) {
      valueChanges[key] = { before: mv, after: bv, beforeError: me, afterError: be };
    }
    if (be !== me) {
      errorChanges[key] = { before: me, after: be };
    }
  }

  const cyclesBefore = computeCyclesForEngine(wb.engine);
  const cyclesAfter = computeCyclesForEngine(branch!.engine);
  const beforeKeys = new Set(cyclesBefore.map((c) => c.nodes.sort().join('|')));
  const afterKeys = new Set(cyclesAfter.map((c) => c.nodes.sort().join('|')));
  const newCycles = cyclesAfter.filter((c) => !beforeKeys.has(c.nodes.sort().join('|')));
  const resolvedCycles = cyclesBefore.filter((c) => !afterKeys.has(c.nodes.sort().join('|')));

  const touchedRangeIds = new Set<string>();
  const protectedRangeTouches: ProtectedRange[] = [];
  for (const change of changes) {
    const matching = findProtectedRangesForCell(protectedRanges, change.sheetId, change.address);
    for (const r of matching) {
      if (!touchedRangeIds.has(r.id)) {
        touchedRangeIds.add(r.id);
        protectedRangeTouches.push(r);
      }
    }
  }

  return {
    affectedNodes: Array.from(affectedNodesSet),
    recalculatedKeys: Array.from(allCheckKeys),
    cyclesBefore,
    cyclesAfter,
    newCycles,
    resolvedCycles,
    valueChanges,
    errorChanges,
    protectedRangeTouches,
  };
}

function computeCyclesForEngine(engine: { graph: { getAllFormulaKeys(): CellKey[]; topologicalOrder(keys: CellKey[]): { order: CellKey[]; cycles: CycleInfo[] } } }): CycleInfo[] {
  const allKeys = engine.graph.getAllFormulaKeys();
  const { cycles } = engine.graph.topologicalOrder(allKeys);
  return cycles;
}

export interface ApprovalSystemState {
  protectedRanges: ProtectedRange[];
  proposals: Map<string, FormulaApprovalProposal>;
  events: ApprovalEvent[];
}

export function createApprovalSystem(): ApprovalSystemState {
  return {
    protectedRanges: [],
    proposals: new Map(),
    events: [],
  };
}

export function addProtectedRange(
  state: ApprovalSystemState,
  range: Omit<ProtectedRange, 'id' | 'createdAt'> & { id?: string }
): ProtectedRange {
  const protectedRange: ProtectedRange = {
    id: range.id ?? randomUUID(),
    sheetId: range.sheetId,
    startAddress: range.startAddress.toUpperCase(),
    endAddress: range.endAddress.toUpperCase(),
    label: range.label,
    createdAt: new Date().toISOString(),
  };
  state.protectedRanges.push(protectedRange);
  return protectedRange;
}

export function removeProtectedRange(state: ApprovalSystemState, id: string): boolean {
  const idx = state.protectedRanges.findIndex((r) => r.id === id);
  if (idx < 0) return false;
  state.protectedRanges.splice(idx, 1);
  return true;
}

export function listProtectedRanges(state: ApprovalSystemState): ProtectedRange[] {
  return [...state.protectedRanges];
}

export function cellIsProtected(state: ApprovalSystemState, sheetId: string, address: string): boolean {
  return findProtectedRangesForCell(state.protectedRanges, sheetId, address).length > 0;
}

export interface CreateProposalInput {
  wb: ServerWorkbook;
  branchName: string;
  changes: { sheetId: string; address: string; value: string; formula: string | null }[];
  createdBy: string;
  baseVersion?: number;
}

export function createProposal(
  state: ApprovalSystemState,
  input: CreateProposalInput
): FormulaApprovalProposal {
  const baseVersion = input.baseVersion ?? input.wb.version;
  const { branch, meta } = createScenarioBranch(input.wb, input.branchName, baseVersion);

  const sheetIdByChange = new Map<string, string>();
  const cellsBySheet = new Map<string, Record<string, { value: string; formula: string | null }>>();
  for (const change of input.changes) {
    const existing = cellsBySheet.get(change.sheetId) ?? {};
    existing[change.address] = { value: change.value, formula: change.formula };
    cellsBySheet.set(change.sheetId, existing);
  }
  for (const [sheetId, cells] of cellsBySheet) {
    applyBranchBatch(input.wb, branch.meta.id, { sheetId, cells });
  }

  const branchAfter = getBranch(input.wb, branch.meta.id)!;

  const proposalChanges: ProposalChange[] = input.changes.map((c) => {
    const key = `${c.sheetId}!${c.address.toUpperCase()}`;
    const baselineCell = branchAfter.baselineCells.get(key);
    return {
      key,
      sheetId: c.sheetId,
      address: c.address.toUpperCase(),
      before: baselineCell ?? { value: '', formula: null },
      after: { value: c.value, formula: c.formula },
    };
  });

  const protectedRangeIds = new Set<string>();
  for (const change of proposalChanges) {
    for (const r of findProtectedRangesForCell(state.protectedRanges, change.sheetId, change.address)) {
      protectedRangeIds.add(r.id);
    }
  }

  const impact = computeProposalImpact(input.wb, branchAfter, proposalChanges, state.protectedRanges);

  const now = new Date().toISOString();
  const proposal: FormulaApprovalProposal = {
    id: generateProposalId(),
    branchId: meta.id,
    branchName: input.branchName,
    baseVersion,
    proposedAt: now,
    status: 'pending',
    changes: proposalChanges,
    impact,
    protectedRangeIds: Array.from(protectedRangeIds),
    createdBy: input.createdBy,
    approvals: [],
  };

  state.proposals.set(proposal.id, proposal);
  state.events.push({
    type: 'proposal-created',
    proposalId: proposal.id,
    branchId: meta.id,
    timestamp: now,
    baseVersion,
    status: 'pending',
  });

  return proposal;
}

export function getProposal(state: ApprovalSystemState, id: string): FormulaApprovalProposal | undefined {
  return state.proposals.get(id);
}

export function listProposals(
  state: ApprovalSystemState,
  filter?: { status?: ProposalStatus }
): FormulaApprovalProposal[] {
  const all = Array.from(state.proposals.values());
  if (filter?.status) {
    return all.filter((p) => p.status === filter.status);
  }
  return all;
}

export interface ApproveResult {
  ok: boolean;
  reason?: string;
  proposal?: FormulaApprovalProposal;
  mergedVersion?: number;
  conflicts?: MergeConflict[];
}

export function approveProposal(
  state: ApprovalSystemState,
  wb: ServerWorkbook,
  proposalId: string,
  approverId: string,
  comment?: string
): ApproveResult {
  const proposal = state.proposals.get(proposalId);
  if (!proposal) {
    return { ok: false, reason: 'proposal-not-found' };
  }
  if (proposal.status === 'approved') {
    return { ok: false, reason: 'already-approved', proposal };
  }
  if (proposal.status === 'rejected') {
    return { ok: false, reason: 'already-rejected', proposal };
  }
  if (proposal.status === 'withdrawn') {
    return { ok: false, reason: 'withdrawn', proposal };
  }
  if (proposal.status === 'expired') {
    return { ok: false, reason: 'expired', proposal };
  }
  if (proposal.status === 'conflict') {
    return { ok: false, reason: 'conflict', proposal, conflicts: proposal.conflictDetails };
  }
  if (proposal.status === 'superseded') {
    return { ok: false, reason: 'superseded', proposal };
  }
  if (proposal.status !== 'pending') {
    return { ok: false, reason: `invalid-status-${proposal.status}`, proposal };
  }

  if (wb.version !== proposal.baseVersion) {
    const branch = getBranch(wb, proposal.branchId);
    if (branch) {
      const comparison = compareScenarioBranch(wb, proposal.branchId);
      if (comparison.conflicts.length > 0) {
        proposal.status = 'conflict';
        proposal.conflictDetails = comparison.conflicts.map((key) => {
          const change = proposal.changes.find((c) => c.key === key);
          return {
            key,
            base: change?.before ?? { value: '', formula: null },
            main: wb.engine.getCell(key),
            branch: branch.engine.getCell(key),
          };
        });
        proposal.resolvedAt = new Date().toISOString();
        state.events.push({
          type: 'proposal-conflict',
          proposalId,
          branchId: proposal.branchId,
          timestamp: new Date().toISOString(),
          baseVersion: proposal.baseVersion,
          status: 'conflict',
          conflicts: proposal.conflictDetails,
        });
        return { ok: false, reason: 'conflict', proposal, conflicts: proposal.conflictDetails };
      }
    }
  }

  const record: ApprovalRecord = {
    approverId,
    timestamp: new Date().toISOString(),
    action: 'approve',
    comment,
    baseVersionAtApproval: wb.version,
  };
  proposal.approvals.push(record);

  const mergeResult = mergeScenarioBranch(wb, proposal.branchId);
  if (!mergeResult.ok) {
    proposal.status = 'conflict';
    proposal.conflictDetails = mergeResult.conflicts;
    proposal.resolvedAt = new Date().toISOString();
    state.events.push({
      type: 'proposal-conflict',
      proposalId,
      branchId: proposal.branchId,
      timestamp: new Date().toISOString(),
      baseVersion: proposal.baseVersion,
      status: 'conflict',
      conflicts: mergeResult.conflicts,
    });
    return { ok: false, reason: 'merge-conflict', proposal, conflicts: mergeResult.conflicts };
  }

  proposal.status = 'approved';
  proposal.mergedIntoVersion = mergeResult.mergedVersion;
  proposal.resolvedAt = record.timestamp;
  state.events.push({
    type: 'proposal-approved',
    proposalId,
    branchId: proposal.branchId,
    timestamp: record.timestamp,
    baseVersion: proposal.baseVersion,
    status: 'approved',
    approverId,
    mergedIntoVersion: mergeResult.mergedVersion,
    comment,
  });

  return { ok: true, proposal, mergedVersion: mergeResult.mergedVersion };
}

export function rejectProposal(
  state: ApprovalSystemState,
  proposalId: string,
  approverId: string,
  comment?: string
): { ok: boolean; reason?: string; proposal?: FormulaApprovalProposal } {
  const proposal = state.proposals.get(proposalId);
  if (!proposal) return { ok: false, reason: 'proposal-not-found' };
  if (proposal.status !== 'pending') {
    return { ok: false, reason: `invalid-status-${proposal.status}`, proposal };
  }
  const record: ApprovalRecord = {
    approverId,
    timestamp: new Date().toISOString(),
    action: 'reject',
    comment,
    baseVersionAtApproval: proposal.baseVersion,
  };
  proposal.rejection = record;
  proposal.status = 'rejected';
  proposal.resolvedAt = record.timestamp;
  state.events.push({
    type: 'proposal-rejected',
    proposalId,
    branchId: proposal.branchId,
    timestamp: record.timestamp,
    baseVersion: proposal.baseVersion,
    status: 'rejected',
    approverId,
    comment,
  });
  return { ok: true, proposal };
}

export function withdrawProposal(
  state: ApprovalSystemState,
  proposalId: string,
  reason?: string
): { ok: boolean; reason?: string; proposal?: FormulaApprovalProposal } {
  const proposal = state.proposals.get(proposalId);
  if (!proposal) return { ok: false, reason: 'proposal-not-found' };
  if (proposal.status !== 'pending') {
    return { ok: false, reason: `invalid-status-${proposal.status}`, proposal };
  }
  const now = new Date().toISOString();
  proposal.status = 'withdrawn';
  proposal.withdrawal = { timestamp: now, reason };
  proposal.resolvedAt = now;
  state.events.push({
    type: 'proposal-withdrawn',
    proposalId,
    branchId: proposal.branchId,
    timestamp: now,
    baseVersion: proposal.baseVersion,
    status: 'withdrawn',
    comment: reason,
  });
  return { ok: true, proposal };
}

export function expireProposal(
  state: ApprovalSystemState,
  proposalId: string,
  reason: string
): { ok: boolean; reason?: string; proposal?: FormulaApprovalProposal } {
  const proposal = state.proposals.get(proposalId);
  if (!proposal) return { ok: false, reason: 'proposal-not-found' };
  if (proposal.status !== 'pending') {
    return { ok: false, reason: `invalid-status-${proposal.status}`, proposal };
  }
  const now = new Date().toISOString();
  proposal.status = 'expired';
  proposal.expiration = { timestamp: now, reason };
  proposal.resolvedAt = now;
  state.events.push({
    type: 'proposal-expired',
    proposalId,
    branchId: proposal.branchId,
    timestamp: now,
    baseVersion: proposal.baseVersion,
    status: 'expired',
    comment: reason,
  });
  return { ok: true, proposal };
}

export function markSuperseded(
  state: ApprovalSystemState,
  proposalId: string,
  supersededBy: string
): { ok: boolean; reason?: string; proposal?: FormulaApprovalProposal } {
  const proposal = state.proposals.get(proposalId);
  if (!proposal) return { ok: false, reason: 'proposal-not-found' };
  if (proposal.status !== 'pending') {
    return { ok: false, reason: `invalid-status-${proposal.status}`, proposal };
  }
  const now = new Date().toISOString();
  proposal.status = 'superseded';
  proposal.supersededBy = supersededBy;
  proposal.resolvedAt = now;
  state.events.push({
    type: 'proposal-superseded',
    proposalId,
    branchId: proposal.branchId,
    timestamp: now,
    baseVersion: proposal.baseVersion,
    status: 'superseded',
    supersededBy,
  });
  return { ok: true, proposal };
}

export function getApprovalEvents(state: ApprovalSystemState): ApprovalEvent[] {
  return state.events.map((e) => JSON.parse(JSON.stringify(e)));
}

export function restoreApprovalEvents(state: ApprovalSystemState, events: ApprovalEvent[]): void {
  state.events = events.map((e) => JSON.parse(JSON.stringify(e)));
}

export interface ApprovalSystemSnapshot {
  protectedRanges: ProtectedRange[];
  proposals: FormulaApprovalProposal[];
  events: ApprovalEvent[];
}

export function exportApprovalSystem(state: ApprovalSystemState): ApprovalSystemSnapshot {
  return {
    protectedRanges: state.protectedRanges.map((r) => ({ ...r })),
    proposals: Array.from(state.proposals.values()).map((p) => JSON.parse(JSON.stringify(p))),
    events: state.events.map((e) => JSON.parse(JSON.stringify(e))),
  };
}

export function restoreApprovalSystem(state: ApprovalSystemState, snapshot: ApprovalSystemSnapshot): void {
  state.protectedRanges = snapshot.protectedRanges.map((r) => ({ ...r }));
  state.proposals = new Map();
  for (const p of snapshot.proposals) {
    state.proposals.set(p.id, JSON.parse(JSON.stringify(p)));
  }
  state.events = snapshot.events.map((e) => JSON.parse(JSON.stringify(e)));
}
