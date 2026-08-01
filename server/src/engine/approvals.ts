/**
 * Critical-formula approvals for protected calculation regions.
 *
 * Users may mark whole sheets or A1-style ranges as PROTECTED. Any change to a
 * formula, range reference, or constant input inside a protected region cannot
 * be written to the mainline directly; it must first become a change PROPOSAL
 * built on a scenario branch. The proposal carries an impact preview
 * (dependency impact, cycles established/dissolved with full paths, and the
 * before/after recalculation result). Only once the proposal is approved is it
 * merged into the mainline as ONE atomic calculationVersion — and it still goes
 * through the normal mainline conflict check (approval never bypasses it).
 *
 * Every proposal references the prior audit version it was built against, the
 * branch base version, and stable `sheetId::address` cell IDs, so it stays
 * locatable after a sheet is renamed.
 *
 * Proposal lifecycle states are all deterministic:
 *   pending -> approved -> merged           (happy path)
 *   pending -> rejected                     (an approver rejects)
 *   pending -> withdrawn                    (proposer withdraws)
 *   pending -> expired                      (mainline advanced past a limit,
 *                                            or base version is too old)
 * Duplicate approvals from the same approver are idempotent. A stale approval
 * (referencing an older proposal revision / already-terminal proposal) is a
 * no-op. Reaching the required number of DISTINCT approvers triggers the merge.
 */

import { NodeKey, makeKey, splitKey, rangeContains } from './address';
import { Workbook, CellEdit, CellInput } from './workbook';

export type ProposalStatus =
  | 'pending'
  | 'approved'
  | 'rejected'
  | 'withdrawn'
  | 'expired'
  | 'merged';

export interface ProtectedRegion {
  sheetId: string;
  /** Optional range within the sheet; when omitted the whole sheet is protected. */
  range?: { start: string; end: string };
}

export interface ImpactPreview {
  /** Protected cells directly changed by the proposal. */
  directChanges: NodeKey[];
  /** All nodes that would recompute on the mainline if merged now. */
  affectedNodes: NodeKey[];
  /** Before/after computed value+error for affected nodes (branch preview). */
  recalc: Record<NodeKey, { before: string; beforeError?: string; after: string; afterError?: string }>;
  /** Cycles newly established by this proposal (present after, absent before). */
  cyclesEstablished: NodeKey[][];
  /** Cycles dissolved by this proposal (present before, absent after). */
  cyclesDissolved: NodeKey[][];
}

export interface ProposalRecord {
  id: string;
  branch: string;
  /** Common base: the mainline version the branch (and proposal) is bound to. */
  branchBaseVersion: number;
  /** The mainline audit version current when the proposal was created. */
  baseAuditVersion: number;
  proposer: string; // desensitized upstream
  status: ProposalStatus;
  createdAt: string;
  /** Stable protected cell IDs targeted by this proposal. */
  targetCells: NodeKey[];
  approvals: string[]; // distinct approver ids
  requiredApprovals: number;
  rejection?: { by: string; reason?: string };
  /** Mainline version produced when merged (set only on 'merged'). */
  mergedVersion?: number;
  /** Content fingerprint of the branch proposal at creation (revision guard). */
  revision: string;
  impact: ImpactPreview;
}

export interface ProposalOutcome {
  status: ProposalStatus;
  proposal: ProposalRecord;
  /** Present when the approval produced a merge. */
  mergedVersion?: number;
  /** Present when the merge hit a mainline conflict (approval cannot bypass). */
  conflicts?: NodeKey[];
  /** True when the action had no effect (duplicate / stale / terminal). */
  noop?: boolean;
  reason?: string;
}

/** Serializable approval state for restart replay. */
export interface ApprovalState {
  regions: ProtectedRegion[];
  proposals: ProposalRecord[];
}

/** Injected merge executor: applies the branch merge as one atomic mainline
 *  version, honoring the mainline conflict check. Returns the outcome. */
export interface MergeExecutor {
  (branch: string, approver: string): {
    ok: boolean;
    version?: number;
    conflicts: NodeKey[];
  };
}

function inputsEqual(a: CellInput | null, b: CellInput | null): boolean {
  if (a === null && b === null) return true;
  if (a === null || b === null) return false;
  return a.value === b.value && (a.formula ?? null) === (b.formula ?? null);
}

function djb2(input: string): string {
  let hash = 5381;
  for (let i = 0; i < input.length; i++) {
    hash = ((hash << 5) + hash + input.charCodeAt(i)) >>> 0;
  }
  return `r-${hash.toString(16).padStart(8, '0')}`;
}

function cycleKey(path: NodeKey[]): string {
  // Canonical key for a cycle: rotate so the smallest node is first (path is
  // closed, i.e. first === last), then join.
  const core = path.slice(0, -1);
  if (core.length === 0) return path.join('>');
  let minIdx = 0;
  for (let i = 1; i < core.length; i++) if (core[i] < core[minIdx]) minIdx = i;
  const rotated = [...core.slice(minIdx), ...core.slice(0, minIdx)];
  return rotated.join('>');
}

export class ApprovalManager {
  private regions: ProtectedRegion[] = [];
  private proposals = new Map<string, ProposalRecord>();
  private getMain: () => Workbook;
  private getBranch: (name: string) => Workbook;
  private getBranchBase: (name: string) => { baseVersion: number; baseCells: CellEdit[] };
  private getAuditVersion: () => number;
  private mergeExec: MergeExecutor;
  /** How many mainline versions a pending proposal may lag before expiring. */
  private maxMainlineLag: number;

  constructor(deps: {
    getMain: () => Workbook;
    getBranch: (name: string) => Workbook;
    getBranchBase: (name: string) => { baseVersion: number; baseCells: CellEdit[] };
    getAuditVersion: () => number;
    mergeExec: MergeExecutor;
    maxMainlineLag?: number;
  }) {
    this.getMain = deps.getMain;
    this.getBranch = deps.getBranch;
    this.getBranchBase = deps.getBranchBase;
    this.getAuditVersion = deps.getAuditVersion;
    this.mergeExec = deps.mergeExec;
    this.maxMainlineLag = deps.maxMainlineLag ?? Infinity;
  }

  // ---- Protected regions -------------------------------------------------

  markProtected(region: ProtectedRegion): void {
    this.regions.push({ sheetId: region.sheetId, range: region.range ? { ...region.range } : undefined });
  }

  isProtected(sheetId: string, address: string): boolean {
    for (const r of this.regions) {
      if (r.sheetId !== sheetId) continue;
      if (!r.range) return true; // whole sheet
      if (rangeContains(r.range.start, r.range.end, address)) return true;
    }
    return false;
  }

  /** Which of these edits touch a protected cell (stable keys). */
  protectedTargets(edits: CellEdit[]): NodeKey[] {
    const out: NodeKey[] = [];
    for (const e of edits) {
      if (this.isProtected(e.sheetId, e.address)) out.push(makeKey(e.sheetId, e.address));
    }
    return out;
  }

  listRegions(): ProtectedRegion[] {
    return this.regions.map((r) => ({ sheetId: r.sheetId, range: r.range ? { ...r.range } : undefined }));
  }

  // ---- Proposals ---------------------------------------------------------

  /**
   * Create a change proposal from a branch. The branch must already contain the
   * proposed edits (branch-local). Builds the impact preview by diffing the
   * branch against the branch base and comparing cycle sets.
   */
  propose(params: {
    id: string;
    branch: string;
    proposer: string;
    requiredApprovals?: number;
  }): ProposalRecord {
    const { id, branch, proposer } = params;
    if (this.proposals.has(id)) {
      throw new Error(`proposal already exists: ${id}`);
    }
    const base = this.getBranchBase(branch);
    const branchWb = this.getBranch(branch);

    // Base workbook reconstructed for cycle-before + value-before comparison.
    const baseWb = new Workbook(branchWb.getSheets());
    baseWb.load(base.baseCells);

    const baseInputs = new Map<NodeKey, CellInput>();
    for (const c of base.baseCells) baseInputs.set(makeKey(c.sheetId, c.address), { value: c.value, formula: c.formula });
    const branchInputs = branchWb.getInputs();

    // Direct changes = cells that differ between base and branch.
    const keys = new Set<NodeKey>([...baseInputs.keys(), ...branchInputs.keys()]);
    const directChanges: NodeKey[] = [];
    const targetCells: NodeKey[] = [];
    for (const key of [...keys].sort()) {
      const b = baseInputs.get(key) ?? null;
      const br = branchInputs.get(key) ?? null;
      if (!inputsEqual(b, br)) {
        directChanges.push(key);
        const { sheetId, address } = splitKey(key);
        if (this.isProtected(sheetId, address)) targetCells.push(key);
      }
    }

    // Impact: recompute preview on the branch (already computed) vs base.
    const recalc: ImpactPreview['recalc'] = {};
    const affected = new Set<NodeKey>(directChanges);
    for (const key of directChanges) {
      for (const dep of collectDependents(branchWb, key)) affected.add(dep);
    }
    for (const key of affected) {
      const { sheetId, address } = splitKey(key);
      const before = baseWb.getComputed(sheetId, address);
      const after = branchWb.getComputed(sheetId, address);
      recalc[key] = {
        before: before?.value ?? '',
        beforeError: before?.error,
        after: after?.value ?? '',
        afterError: after?.error,
      };
    }

    // Cycle deltas.
    const beforeCycles = new Map<string, NodeKey[]>();
    for (const p of baseWb.detectCycles().paths) beforeCycles.set(cycleKey(p), p);
    const afterCycles = new Map<string, NodeKey[]>();
    for (const p of branchWb.detectCycles().paths) afterCycles.set(cycleKey(p), p);
    const cyclesEstablished: NodeKey[][] = [];
    const cyclesDissolved: NodeKey[][] = [];
    for (const [k, p] of afterCycles) if (!beforeCycles.has(k)) cyclesEstablished.push(p);
    for (const [k, p] of beforeCycles) if (!afterCycles.has(k)) cyclesDissolved.push(p);

    const impact: ImpactPreview = {
      directChanges,
      affectedNodes: [...affected].sort(),
      recalc,
      cyclesEstablished,
      cyclesDissolved,
    };

    const record: ProposalRecord = {
      id,
      branch,
      branchBaseVersion: base.baseVersion,
      baseAuditVersion: this.getAuditVersion(),
      proposer,
      status: 'pending',
      createdAt: new Date().toISOString(),
      targetCells,
      approvals: [],
      requiredApprovals: Math.max(1, params.requiredApprovals ?? 1),
      revision: djb2(`${branch}:${base.baseVersion}:${branchWb.contentHash()}`),
      impact,
    };
    this.proposals.set(id, record);
    return record;
  }

  getProposal(id: string): ProposalRecord | undefined {
    return this.proposals.get(id);
  }

  listProposals(): ProposalRecord[] {
    return [...this.proposals.values()];
  }

  /**
   * Re-evaluate a pending proposal's expiry. A proposal expires when the
   * mainline has advanced more than `maxMainlineLag` versions past its base, or
   * (when a stricter policy is desired) when its base version is older than the
   * current audit version by that lag. Deterministic and idempotent.
   */
  private refreshExpiry(p: ProposalRecord): void {
    if (p.status !== 'pending') return;
    const lag = this.getMain().calculationVersion - p.branchBaseVersion;
    if (lag > this.maxMainlineLag) {
      p.status = 'expired';
    }
  }

  /** Explicitly expire a pending proposal (e.g. base too old). */
  expire(id: string): ProposalOutcome {
    const p = this.proposals.get(id);
    if (!p) return { status: 'expired', proposal: emptyProposal(id), noop: true, reason: 'not-found' };
    if (p.status !== 'pending') return { status: p.status, proposal: p, noop: true, reason: 'terminal' };
    p.status = 'expired';
    return { status: 'expired', proposal: p };
  }

  reject(id: string, approver: string, reason?: string): ProposalOutcome {
    const p = this.proposals.get(id);
    if (!p) return { status: 'rejected', proposal: emptyProposal(id), noop: true, reason: 'not-found' };
    this.refreshExpiry(p);
    if (p.status !== 'pending') return { status: p.status, proposal: p, noop: true, reason: 'terminal' };
    p.status = 'rejected';
    p.rejection = { by: approver, reason };
    return { status: 'rejected', proposal: p };
  }

  withdraw(id: string, by: string): ProposalOutcome {
    const p = this.proposals.get(id);
    if (!p) return { status: 'withdrawn', proposal: emptyProposal(id), noop: true, reason: 'not-found' };
    this.refreshExpiry(p);
    if (p.status !== 'pending') return { status: p.status, proposal: p, noop: true, reason: 'terminal' };
    p.status = 'withdrawn';
    return { status: 'withdrawn', proposal: p };
  }

  /**
   * Register an approval. Duplicate approvals from the same approver are
   * idempotent. A `revision` may be supplied to reject stale approval messages
   * (approving an out-of-date proposal revision). When the number of DISTINCT
   * approvers reaches `requiredApprovals`, the proposal is merged via the
   * injected executor — which still performs the mainline conflict check, so a
   * same-cell divergence yields locatable conflicts and NO new version.
   */
  approve(id: string, approver: string, revision?: string): ProposalOutcome {
    const p = this.proposals.get(id);
    if (!p) return { status: 'rejected', proposal: emptyProposal(id), noop: true, reason: 'not-found' };

    this.refreshExpiry(p);
    if (p.status === 'merged') {
      // Late / duplicate approval after a completed merge: no new version.
      return { status: 'merged', proposal: p, mergedVersion: p.mergedVersion, noop: true, reason: 'already-merged' };
    }
    if (p.status !== 'pending') {
      return { status: p.status, proposal: p, noop: true, reason: 'terminal' };
    }
    if (revision && revision !== p.revision) {
      // Stale approval message referencing an old proposal revision.
      return { status: 'pending', proposal: p, noop: true, reason: 'stale-revision' };
    }
    if (p.approvals.includes(approver)) {
      // Duplicate approval from the same approver: idempotent.
      return { status: 'pending', proposal: p, noop: true, reason: 'duplicate-approval' };
    }

    p.approvals.push(approver);

    if (p.approvals.length < p.requiredApprovals) {
      return { status: 'pending', proposal: p };
    }

    // Threshold reached: attempt the atomic merge (conflict check enforced).
    p.status = 'approved';
    const result = this.mergeExec(p.branch, approver);
    if (!result.ok) {
      // Mainline conflict: approval does NOT bypass it. Keep as approved but
      // surface conflicts; no new version was produced.
      return { status: 'approved', proposal: p, conflicts: result.conflicts };
    }
    p.status = 'merged';
    p.mergedVersion = result.version;
    return { status: 'merged', proposal: p, mergedVersion: result.version };
  }

  // ---- Export / restart --------------------------------------------------

  exportState(): ApprovalState {
    return {
      regions: this.listRegions(),
      proposals: this.listProposals().map((p) => structuredClone(p)),
    };
  }

  /** Restore protected regions + proposal records (post-merge state is final). */
  restoreState(state: ApprovalState): void {
    this.regions = state.regions.map((r) => ({ sheetId: r.sheetId, range: r.range ? { ...r.range } : undefined }));
    this.proposals.clear();
    for (const p of state.proposals) this.proposals.set(p.id, structuredClone(p));
  }
}

function collectDependents(wb: Workbook, key: NodeKey): NodeKey[] {
  const { sheetId, address } = splitKey(key);
  const out = new Set<NodeKey>();
  const stack = [...wb.getDependents(sheetId, address)];
  while (stack.length) {
    const cur = stack.pop()!;
    if (out.has(cur)) continue;
    out.add(cur);
    const { sheetId: s, address: a } = splitKey(cur);
    for (const d of wb.getDependents(s, a)) stack.push(d);
  }
  return [...out];
}

function emptyProposal(id: string): ProposalRecord {
  return {
    id,
    branch: '',
    branchBaseVersion: -1,
    baseAuditVersion: -1,
    proposer: '',
    status: 'rejected',
    createdAt: '',
    targetCells: [],
    approvals: [],
    requiredApprovals: 1,
    revision: '',
    impact: { directChanges: [], affectedNodes: [], recalc: {}, cyclesEstablished: [], cyclesDissolved: [] },
  };
}
