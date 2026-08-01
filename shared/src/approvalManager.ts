import { CalcEngine } from './calcEngine';
import { AuditHistory } from './auditHistory';
import { BranchManager, type Branch, type BranchConflict } from './branchManager';
import { makeKey, parseKey } from './cellKey';
import { letterToColIndex } from './cellRef';
import { redactIdentity } from './auditHistory';
import type {
  CellChange,
  CalcResult,
} from './types';

export type ProposalStatus =
  | 'pending'
  | 'approved'
  | 'rejected'
  | 'withdrawn'
  | 'expired'
  | 'stale';

export interface ProtectedRange {
  id: string;
  sheetId: string;
  startRow?: number;
  startCol?: number;
  endRow?: number;
  endCol?: number;
  description?: string;
}

export interface ProposalImpact {
  affectedNodes: string[];
  cyclePaths: string[][];
  recalculationOrder: string[];
  changedCells: Array<{
    sheetId: string;
    address: string;
    before: { value: string; formula: string | null; computed: string; error: string | null } | null;
    after: { value: string; formula: string | null; computed: string; error: string | null } | null;
  }>;
  newErrors: string[];
  resolvedErrors: string[];
  graphSummary: { nodeCount: number; edgeCount: number; formulaNodeCount: number };
}

export interface ApprovalRecord {
  approver: string;
  timestamp: number;
}

export interface Proposal {
  id: string;
  branchId: string;
  branchName: string;
  baseVersion: number;
  mainVersionAtCreation: number;
  status: ProposalStatus;
  createdAt: number;
  resolvedAt: number | null;
  proposer: string;
  title: string;
  description: string;
  changes: CellChange[];
  impact: ProposalImpact;
  requiredApprovals: number;
  approvals: ApprovalRecord[];
  rejectionReason: string | null;
  resolvedVersion: number | null;
  conflicts: BranchConflict[];
  touchedProtectedRanges: string[];
}

export interface ApprovalActionResult {
  ok: boolean;
  status: ProposalStatus;
  reason: string;
  proposal: Proposal;
  mergeResult?: {
    mergedVersion: number;
    mergedChanges: CellChange[];
    result: CalcResult;
  };
}

export interface ApprovalManagerSnapshot {
  protectedRanges: ProtectedRange[];
  proposals: Proposal[];
  idCounter: number;
}

function cellAddressToPosition(address: string): { row: number; col: number } | null {
  const m = address.toUpperCase().match(/^([A-Z]+)(\d+)$/);
  if (!m) return null;
  return { col: letterToColIndex(m[1]), row: parseInt(m[2], 10) - 1 };
}

export function isCellInRange(
  sheetId: string,
  address: string,
  range: ProtectedRange
): boolean {
  if (sheetId !== range.sheetId) return false;
  if (
    range.startRow === undefined ||
    range.startCol === undefined ||
    range.endRow === undefined ||
    range.endCol === undefined
  ) {
    return true;
  }
  const pos = cellAddressToPosition(address);
  if (!pos) return false;
  return (
    pos.row >= range.startRow &&
    pos.row <= range.endRow &&
    pos.col >= range.startCol &&
    pos.col <= range.endCol
  );
}

function computeImpact(
  branch: Branch,
  baseEngine: CalcEngine
): ProposalImpact {
  const branchCells = branch.engine.cells;
  const baseCells = baseEngine.cells;

  const allKeys = new Set<string>([...baseCells.keys(), ...branchCells.keys()]);
  const changedCells: ProposalImpact['changedCells'] = [];
  const affectedSet = new Set<string>();

  for (const key of allKeys) {
    const baseState = baseCells.get(key);
    const branchState = branchCells.get(key);
    const changed =
      (baseState?.value ?? '') !== (branchState?.value ?? '') ||
      (baseState?.formula ?? null) !== (branchState?.formula ?? null);
    if (changed) {
      const { sheetId, address } = parseKey(key);
      changedCells.push({
        sheetId,
        address,
        before: baseState
          ? {
              value: baseState.value,
              formula: baseState.formula,
              computed: baseState.computed,
              error: baseState.error,
            }
          : null,
        after: branchState
          ? {
              value: branchState.value,
              formula: branchState.formula,
              computed: branchState.computed,
              error: branchState.error,
            }
          : null,
      });
      affectedSet.add(key);
    }
  }

  for (const key of changedCells.map((c) => makeKey(c.sheetId, c.address))) {
    const trans = branch.engine.graph.getTransitiveDependents([key]);
    for (const t of trans) affectedSet.add(t);
  }

  const seeds = changedCells.map((c) => makeKey(c.sheetId, c.address));
  const { cyclePaths } = branch.engine.graph.findCycles(seeds);
  const order = branch.engine.graph.topologicalOrder(
    seeds,
    new Set(cyclePaths.flat().filter((v, i, arr) => arr.indexOf(v) === i && cyclePaths.some((p) => p.includes(v))))
  );

  const newErrors: string[] = [];
  const resolvedErrors: string[] = [];
  for (const key of affectedSet) {
    const baseState = baseCells.get(key);
    const branchState = branchCells.get(key);
    if (!baseState?.error && branchState?.error) newErrors.push(key);
    if (baseState?.error && !branchState?.error) resolvedErrors.push(key);
  }

  return {
    affectedNodes: [...affectedSet],
    cyclePaths,
    recalculationOrder: order,
    changedCells,
    newErrors,
    resolvedErrors,
    graphSummary: branch.engine.graph.summary(),
  };
}

export class ApprovalManager {
  private protectedRanges: Map<string, ProtectedRange> = new Map();
  private proposals: Map<string, Proposal> = new Map();
  private idCounter = 0;
  private mainEngine: CalcEngine;
  private mainAuditHistory: AuditHistory;
  private branchManager: BranchManager;
  private defaultRequiredApprovals: number;

  constructor(
    mainEngine: CalcEngine,
    mainAuditHistory: AuditHistory,
    branchManager: BranchManager,
    opts?: { defaultRequiredApprovals?: number }
  ) {
    this.mainEngine = mainEngine;
    this.mainAuditHistory = mainAuditHistory;
    this.branchManager = branchManager;
    this.defaultRequiredApprovals = opts?.defaultRequiredApprovals ?? 1;
  }

  addProtectedRange(range: Omit<ProtectedRange, 'id'> & { id?: string }): ProtectedRange {
    const id = range.id ?? `prot-${++this.idCounter}`;
    const full: ProtectedRange = {
      id,
      sheetId: range.sheetId,
      startRow: range.startRow,
      startCol: range.startCol,
      endRow: range.endRow,
      endCol: range.endCol,
      description: range.description,
    };
    this.protectedRanges.set(id, full);
    return full;
  }

  removeProtectedRange(id: string): boolean {
    return this.protectedRanges.delete(id);
  }

  getProtectedRanges(): ProtectedRange[] {
    return [...this.protectedRanges.values()];
  }

  isProtected(sheetId: string, address: string): boolean {
    for (const range of this.protectedRanges.values()) {
      if (isCellInRange(sheetId, address, range)) return true;
    }
    return false;
  }

  findProtectedChanges(changes: CellChange[]): CellChange[] {
    return changes.filter((c) => this.isProtected(c.sheetId, c.address));
  }

  createProposal(opts: {
    branchId: string;
    proposer: string;
    title: string;
    description?: string;
    requiredApprovals?: number;
    changes: CellChange[];
    now?: number;
    id?: string;
  }): Proposal {
    const branch = this.branchManager.getBranch(opts.branchId);
    if (!branch) throw new Error(`Branch ${opts.branchId} not found`);

    const protectedChanges = this.findProtectedChanges(opts.changes);
    if (protectedChanges.length === 0) {
      throw new Error('Proposal must contain at least one change in a protected range');
    }

    const touchedRangeIds = new Set<string>();
    for (const change of protectedChanges) {
      for (const range of this.protectedRanges.values()) {
        if (isCellInRange(change.sheetId, change.address, range)) {
          touchedRangeIds.add(range.id);
        }
      }
    }

    const baseEngine = this.mainAuditHistory.materializeEngine(branch.baseVersion);
    const impact = computeImpact(branch, baseEngine);

    const id = opts.id ?? `proposal-${++this.idCounter}`;
    const required = opts.requiredApprovals ?? this.defaultRequiredApprovals;
    const now = opts.now ?? Date.now();

    const proposal: Proposal = {
      id,
      branchId: branch.id,
      branchName: branch.name,
      baseVersion: branch.baseVersion,
      mainVersionAtCreation: this.mainEngine.version,
      status: 'pending',
      createdAt: now,
      resolvedAt: null,
      proposer: redactIdentity(opts.proposer) ?? 'unknown',
      title: opts.title,
      description: opts.description ?? '',
      changes: opts.changes.map((c) => ({ ...c })),
      impact,
      requiredApprovals: required,
      approvals: [],
      rejectionReason: null,
      resolvedVersion: null,
      conflicts: [],
      touchedProtectedRanges: [...touchedRangeIds],
    };

    this.proposals.set(id, proposal);
    return proposal;
  }

  getProposal(id: string): Proposal | undefined {
    return this.proposals.get(id);
  }

  listProposals(filter?: { status?: ProposalStatus; branchId?: string }): Proposal[] {
    let result = [...this.proposals.values()];
    if (filter?.status) result = result.filter((p) => p.status === filter.status);
    if (filter?.branchId) result = result.filter((p) => p.branchId === filter.branchId);
    return result;
  }

  approve(
    proposalId: string,
    approverId: string,
    opts?: { now?: number; batchId?: string | null; force?: boolean }
  ): ApprovalActionResult {
    const proposal = this.proposals.get(proposalId);
    if (!proposal) {
      throw new Error(`Proposal ${proposalId} not found`);
    }

    const now = opts?.now ?? Date.now();
    const redacted = redactIdentity(approverId) ?? 'unknown';

    if (proposal.status === 'approved') {
      return {
        ok: true,
        status: 'approved',
        reason: 'Proposal already approved; duplicate approval ignored',
        proposal,
      };
    }

    if (proposal.status === 'rejected') {
      return {
        ok: false,
        status: 'rejected',
        reason: 'Proposal was rejected; approval not allowed',
        proposal,
      };
    }

    if (proposal.status === 'withdrawn') {
      return {
        ok: false,
        status: 'withdrawn',
        reason: 'Proposal was withdrawn by proposer',
        proposal,
      };
    }

    if (proposal.status === 'expired') {
      return {
        ok: false,
        status: 'expired',
        reason: 'Proposal has expired',
        proposal,
      };
    }

    if (proposal.status === 'stale' && !opts?.force) {
      return {
        ok: false,
        status: 'stale',
        reason: 'Proposal base version is older than mainline; rebase required',
        proposal,
      };
    }

    if (this.mainEngine.version > proposal.baseVersion && !opts?.force) {
      proposal.status = 'stale';
      proposal.resolvedAt = now;
      return {
        ok: false,
        status: 'stale',
        reason: `Mainline advanced to v${this.mainEngine.version} since proposal base v${proposal.baseVersion}; rebase required`,
        proposal,
      };
    }

    const existing = proposal.approvals.find((a) => a.approver === redacted);
    if (!existing) {
      proposal.approvals.push({ approver: redacted, timestamp: now });
    }

    if (proposal.approvals.length < proposal.requiredApprovals) {
      return {
        ok: true,
        status: 'pending',
        reason: `Approval recorded (${proposal.approvals.length}/${proposal.requiredApprovals})`,
        proposal,
      };
    }

    const branch = this.branchManager.getBranch(proposal.branchId);
    if (!branch) {
      proposal.status = 'rejected';
      proposal.resolvedAt = now;
      proposal.rejectionReason = 'Branch was deleted';
      return {
        ok: false,
        status: 'rejected',
        reason: 'Branch was deleted before approval',
        proposal,
      };
    }

    const mergeResult = this.branchManager.mergeBranch(proposal.branchId, {
      now,
      batchId: opts?.batchId ?? `approval-${proposal.id}`,
      force: opts?.force,
    });

    if (mergeResult.alreadyMerged) {
      proposal.status = 'approved';
      proposal.resolvedAt = now;
      proposal.resolvedVersion = this.mainEngine.version;
      return {
        ok: true,
        status: 'approved',
        reason: 'Branch was already merged; proposal marked approved',
        proposal,
      };
    }

    if (!mergeResult.success) {
      if (mergeResult.conflicts.length > 0) {
        proposal.status = 'rejected';
        proposal.resolvedAt = now;
        proposal.conflicts = mergeResult.conflicts;
        proposal.rejectionReason = 'Merge conflicts detected';
        return {
          ok: false,
          status: 'rejected',
          reason: `Merge conflicts on ${mergeResult.conflicts.length} cell(s)`,
          proposal,
        };
      }
      return {
        ok: false,
        status: 'rejected',
        reason: 'Merge failed',
        proposal,
      };
    }

    proposal.status = 'approved';
    proposal.resolvedAt = now;
    proposal.resolvedVersion = mergeResult.mergedVersion;

    return {
      ok: true,
      status: 'approved',
      reason: 'Proposal approved and merged',
      proposal,
      mergeResult: {
        mergedVersion: mergeResult.mergedVersion!,
        mergedChanges: mergeResult.mergedChanges,
        result: mergeResult.result!,
      },
    };
  }

  reject(
    proposalId: string,
    rejecterId: string,
    reason?: string,
    now?: number
  ): Proposal {
    const proposal = this.proposals.get(proposalId);
    if (!proposal) throw new Error(`Proposal ${proposalId} not found`);
    if (proposal.status !== 'pending' && proposal.status !== 'stale') {
      return proposal;
    }
    proposal.status = 'rejected';
    proposal.resolvedAt = now ?? Date.now();
    proposal.rejectionReason = reason ?? `Rejected by ${redactIdentity(rejecterId)}`;
    return proposal;
  }

  withdraw(proposalId: string, now?: number): Proposal {
    const proposal = this.proposals.get(proposalId);
    if (!proposal) throw new Error(`Proposal ${proposalId} not found`);
    if (proposal.status !== 'pending') return proposal;
    proposal.status = 'withdrawn';
    proposal.resolvedAt = now ?? Date.now();
    return proposal;
  }

  expire(proposalId: string, now?: number): Proposal {
    const proposal = this.proposals.get(proposalId);
    if (!proposal) throw new Error(`Proposal ${proposalId} not found`);
    if (proposal.status !== 'pending') return proposal;
    proposal.status = 'expired';
    proposal.resolvedAt = now ?? Date.now();
    return proposal;
  }

  markStaleIfNeeded(proposalId: string, now?: number): Proposal | null {
    const proposal = this.proposals.get(proposalId);
    if (!proposal) return null;
    if (proposal.status !== 'pending') return proposal;
    if (this.mainEngine.version > proposal.baseVersion) {
      proposal.status = 'stale';
      proposal.resolvedAt = now ?? Date.now();
    }
    return proposal;
  }

  rebaseProposal(
    proposalId: string,
    newBranchId: string,
    opts?: { now?: number; requiredApprovals?: number }
  ): Proposal {
    const old = this.proposals.get(proposalId);
    if (!old) throw new Error(`Proposal ${proposalId} not found`);

    const newBranch = this.branchManager.getBranch(newBranchId);
    if (!newBranch) throw new Error(`Branch ${newBranchId} not found`);

    const baseEngine = this.mainAuditHistory.materializeEngine(newBranch.baseVersion);
    const impact = computeImpact(newBranch, baseEngine);

    old.branchId = newBranch.id;
    old.branchName = newBranch.name;
    old.baseVersion = newBranch.baseVersion;
    old.status = 'pending';
    old.resolvedAt = null;
    old.approvals = [];
    old.conflicts = [];
    old.rejectionReason = null;
    old.resolvedVersion = null;
    old.impact = impact;
    old.mainVersionAtCreation = this.mainEngine.version;
    if (opts?.requiredApprovals !== undefined) {
      old.requiredApprovals = opts.requiredApprovals;
    }
    return old;
  }

  toSnapshot(): ApprovalManagerSnapshot {
    return {
      protectedRanges: [...this.protectedRanges.values()].map((r) => ({ ...r })),
      proposals: [...this.proposals.values()].map((p) => ({
        ...p,
        changes: p.changes.map((c) => ({ ...c })),
        approvals: p.approvals.map((a) => ({ ...a })),
        impact: {
          ...p.impact,
          affectedNodes: [...p.impact.affectedNodes],
          cyclePaths: p.impact.cyclePaths.map((c) => [...c]),
          recalculationOrder: [...p.impact.recalculationOrder],
          changedCells: p.impact.changedCells.map((c) => ({
            ...c,
            before: c.before ? { ...c.before } : null,
            after: c.after ? { ...c.after } : null,
          })),
          newErrors: [...p.impact.newErrors],
          resolvedErrors: [...p.impact.resolvedErrors],
          graphSummary: { ...p.impact.graphSummary },
        },
        conflicts: p.conflicts.map((c) => ({
          ...c,
          base: c.base ? { ...c.base } : null,
          branch: c.branch ? { ...c.branch } : null,
          main: c.main ? { ...c.main } : null,
        })),
        touchedProtectedRanges: [...p.touchedProtectedRanges],
      })),
      idCounter: this.idCounter,
    };
  }

  restoreFromSnapshot(snapshot: ApprovalManagerSnapshot): void {
    this.protectedRanges.clear();
    this.proposals.clear();
    for (const r of snapshot.protectedRanges) {
      this.protectedRanges.set(r.id, { ...r });
    }
    for (const p of snapshot.proposals) {
      this.proposals.set(p.id, {
        ...p,
        changes: p.changes.map((c) => ({ ...c })),
        approvals: p.approvals.map((a) => ({ ...a })),
        impact: {
          ...p.impact,
          affectedNodes: [...p.impact.affectedNodes],
          cyclePaths: p.impact.cyclePaths.map((c) => [...c]),
          recalculationOrder: [...p.impact.recalculationOrder],
          changedCells: p.impact.changedCells.map((c) => ({
            ...c,
            before: c.before ? { ...c.before } : null,
            after: c.after ? { ...c.after } : null,
          })),
          newErrors: [...p.impact.newErrors],
          resolvedErrors: [...p.impact.resolvedErrors],
          graphSummary: { ...p.impact.graphSummary },
        },
        conflicts: p.conflicts.map((c) => ({
          ...c,
          base: c.base ? { ...c.base } : null,
          branch: c.branch ? { ...c.branch } : null,
          main: c.main ? { ...c.main } : null,
        })),
        touchedProtectedRanges: [...p.touchedProtectedRanges],
      });
    }
    this.idCounter = snapshot.idCounter;
  }
}
