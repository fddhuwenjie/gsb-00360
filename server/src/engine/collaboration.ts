/**
 * Collaboration version protocol (transport-agnostic core).
 *
 * The server is the single source of truth for `calculationVersion`. Clients
 * submit *batches* of edits; every accepted batch is applied atomically and
 * receives one server-assigned, strictly increasing version. The server:
 *
 *   - Deduplicates by `batchId` (a resent/duplicated batch returns the SAME
 *     result and never produces a second version).
 *   - Serializes concurrent batches: two clients editing from the same base
 *     version are applied in arrival order. Edits to *different* cells merge;
 *     edits to the *same* cell are resolved by server order (the later batch,
 *     with the higher version, wins).
 *   - Returns the incremental recalc result (recomputed nodes, values,
 *     version, cycles) which is then broadcast to every client.
 *
 * The client core (`CollaborationClient`) enforces:
 *   - Apply a broadcast ONLY if its version is newer than the last applied
 *     version (older/late/out-of-order broadcasts are dropped; values never
 *     regress).
 *   - Duplicate broadcasts (same version/batchId) are idempotent.
 *   - On reconnect: adopt the server snapshot first, then replay only the
 *     local ops that were not yet acknowledged.
 */

import { Workbook, CellEdit, RecalcResult, SheetMeta, ComputedCell } from './workbook';
import { makeKey, NodeKey } from './address';
import { AuditLog, AuditEntry, AuditPage, AuditExport } from './audit';
import {
  BranchManager,
  BranchComparison,
  BranchState,
  ConflictResolution,
  MergeResult,
} from './branchManager';
import {
  ApprovalManager,
  ProtectedRegion,
  ProposalRecord,
  ProposalOutcome,
  ApprovalState,
} from './approvals';

export interface BatchOp {
  batchId: string;
  clientId: string;
  /** The version the client believed was current when it composed the batch. */
  baseVersion: number;
  edits: CellEdit[];
}

export interface BatchResult extends RecalcResult {
  batchId: string;
  clientId: string;
}

export interface Snapshot {
  version: number;
  cells: CellEdit[];
  /** Full computed values keyed by sheetId::address (for immediate display). */
  values: Record<NodeKey, ComputedCell>;
}

/** Server-side session managing one workbook and its version stream. */
export class CollaborationServer {
  private wb: Workbook;
  private appliedBatches = new Map<string, BatchResult>();
  /** History of results in version order (for late-joiner catch-up). */
  private history: BatchResult[] = [];
  private audit: AuditLog;
  private branchMgr: BranchManager;
  private approvalMgr: ApprovalManager;

  constructor(sheets: SheetMeta[], initial: CellEdit[] = [], opts: { maxMainlineLag?: number } = {}) {
    this.wb = new Workbook(sheets);
    this.wb.load(initial);
    this.audit = new AuditLog(sheets, initial);
    this.branchMgr = new BranchManager(this.audit, () => this.wb);
    this.approvalMgr = new ApprovalManager({
      getMain: () => this.wb,
      getBranch: (name) => this.branchMgr.getBranchWorkbook(name),
      getBranchBase: (name) => this.branchMgr.getBranchBase(name),
      getAuditVersion: () => this.version,
      mergeExec: (branch, approver) => {
        const r = this.mergeBranch(branch, approver);
        return { ok: r.ok, version: r.version, conflicts: r.conflicts.map((c) => c.key) };
      },
      maxMainlineLag: opts.maxMainlineLag,
    });
  }

  registerSheet(sheet: SheetMeta): void {
    this.wb.registerSheet(sheet);
  }

  get version(): number {
    return this.wb.calculationVersion;
  }

  get workbook(): Workbook {
    return this.wb;
  }

  get auditLog(): AuditLog {
    return this.audit;
  }

  /**
   * Apply an incoming batch. Idempotent on `batchId`: a duplicate returns the
   * original result and does NOT create a new version. No-op batches (no input
   * actually changed) also do NOT create a new version — and neither case
   * produces a duplicate audit entry.
   */
  submit(op: BatchOp, ctxTime?: string): BatchResult {
    const existing = this.appliedBatches.get(op.batchId);
    if (existing) {
      // Duplicate/resent batch: return the original result, no new audit version.
      return existing;
    }

    const recalc = ctxTime
      ? this.wb.applyBatch(op.edits, { now: new Date(ctxTime) })
      : this.wb.applyBatch(op.edits);
    const result: BatchResult = {
      ...recalc,
      batchId: op.batchId,
      clientId: op.clientId,
    };
    this.appliedBatches.set(op.batchId, result);

    // Only version-advancing (non-no-op) batches join history + audit trail.
    if (!recalc.isNoOp) {
      this.history.push(result);
      this.audit.record({
        result,
        clientId: op.clientId,
        edits: op.edits,
        contentHash: this.wb.contentHash(),
        graphSummary: (() => {
          const g = this.wb.graphSummary();
          return { nodeCount: g.nodeCount, edgeCount: g.edgeCount, fingerprint: g.fingerprint };
        })(),
      });
    }
    return result;
  }

  /** Full snapshot used by clients on connect/reconnect. */
  snapshot(): Snapshot {
    const snap = this.wb.snapshot();
    const values: Record<NodeKey, ComputedCell> = {};
    for (const c of snap.cells) {
      const key = makeKey(c.sheetId, c.address);
      const computed = this.wb.getComputed(c.sheetId, c.address);
      if (computed) values[key] = computed;
    }
    return { version: snap.version, cells: snap.cells, values };
  }

  /** All batch results strictly newer than `sinceVersion`, in order. */
  resultsSince(sinceVersion: number): BatchResult[] {
    return this.history.filter((r) => r.version > sinceVersion);
  }

  // ---- Audit history (read-only queries) ---------------------------------

  /** Paginated, newest-first list of audit entries. */
  listAudit(offset = 0, limit = 20): AuditPage {
    return this.audit.list(offset, limit);
  }

  /** A single version's audit entry. */
  getAudit(version: number): AuditEntry | undefined {
    return this.audit.getEntry(version);
  }

  /** Serializable export of the full audit trail + initial snapshot. */
  exportAudit(): AuditExport {
    return this.audit.export();
  }

  /**
   * A READ-ONLY historical view of the workbook as of `version`. Rebuilt by
   * deterministic replay from the initial snapshot using recorded volatile
   * contexts — it never advances the live version nor recomputes volatile
   * functions against the current clock.
   */
  viewAt(version: number): {
    version: number;
    values: Record<NodeKey, ComputedCell>;
    contentHash: string;
    graphSummary: { nodeCount: number; edgeCount: number; fingerprint: string };
    cyclePaths: NodeKey[][];
  } {
    const liveVersion = this.version;
    const replayed = this.audit.replayTo(version);
    // Guarantee the live session is untouched by the historical view.
    if (this.version !== liveVersion) {
      throw new Error('historical view must not advance the live version');
    }
    const g = replayed.graphSummary();
    return {
      version,
      values: replayed.getAllComputed(),
      contentHash: replayed.contentHash(),
      graphSummary: { nodeCount: g.nodeCount, edgeCount: g.edgeCount, fingerprint: g.fingerprint },
      cyclePaths: this.audit.cyclePathsAt(version),
    };
  }

  // ---- Named scenario branches -------------------------------------------

  /** Create a named branch forked from a committed mainline version. */
  createBranch(name: string, baseVersion: number): { name: string; baseVersion: number } {
    if (baseVersion < 0 || baseVersion > this.version) {
      throw new Error(`baseVersion out of range: ${baseVersion}`);
    }
    const b = this.branchMgr.createBranch(name, baseVersion);
    return { name: b.name, baseVersion: b.baseVersion };
  }

  listBranches() {
    return this.branchMgr.listBranches();
  }

  hasBranch(name: string): boolean {
    return this.branchMgr.hasBranch(name);
  }

  /** Apply an edit batch to a branch only (branch-local version sequence). */
  branchEdit(name: string, batchId: string, edits: CellEdit[]): number {
    return this.branchMgr.branchEdit(name, batchId, edits);
  }

  getBranchWorkbook(name: string): Workbook {
    return this.branchMgr.getBranchWorkbook(name);
  }

  /** Compare a branch against the current mainline. */
  compareBranch(name: string): BranchComparison {
    return this.branchMgr.compare(name);
  }

  /**
   * Merge a branch into the mainline as ONE atomic batch, bound to its common
   * base version. Unresolved same-cell conflicts are returned (locatable, no
   * silent overwrite) and nothing is applied. Otherwise the merge batch goes
   * through `submit` — so it recomputes against the mainline's LATEST graph,
   * gets a mainline version + audit entry, and is idempotent on repeated merge.
   */
  mergeBranch(
    name: string,
    clientId: string,
    resolutions: Record<NodeKey, ConflictResolution> = {}
  ): MergeResult {
    const { batchId, edits, conflicts } = this.branchMgr.prepareMerge(name, resolutions);

    if (conflicts.length > 0) {
      return { ok: false, batchId, applied: [], conflicts };
    }

    // Idempotent: this exact merge (same branch + base + branch content) was
    // already applied. Return the original result without a new version.
    const prior = this.appliedBatches.get(batchId);
    if (prior) {
      return {
        ok: true,
        version: prior.version,
        batchId,
        applied: Object.keys(prior.directChanges),
        conflicts: [],
        duplicate: true,
        recalculated: prior.recalculated,
      };
    }

    if (edits.length === 0) {
      // Nothing to merge (branch identical to main for changed cells).
      return { ok: true, batchId, applied: [], conflicts: [], version: this.version, recalculated: [], duplicate: true };
    }

    const result = this.submit({ batchId, clientId, baseVersion: this.version, edits });

    return {
      ok: true,
      version: result.version,
      batchId,
      applied: edits.map((e) => makeKey(e.sheetId, e.address)),
      conflicts: [],
      duplicate: result.isNoOp,
      recalculated: result.recalculated,
    };
  }

  // ---- Critical-formula approvals ----------------------------------------

  /** Mark a whole sheet or a range as a protected calculation region. */
  markProtected(region: ProtectedRegion): void {
    this.approvalMgr.markProtected(region);
  }

  listProtectedRegions(): ProtectedRegion[] {
    return this.approvalMgr.listRegions();
  }

  isProtected(sheetId: string, address: string): boolean {
    return this.approvalMgr.isProtected(sheetId, address);
  }

  /**
   * Mainline edit guarded by protected regions. If ANY edited cell lies in a
   * protected region the whole batch is rejected — such changes must go through
   * the proposal/approval workflow instead. Otherwise it is a normal submit.
   */
  guardedSubmit(op: BatchOp): BatchResult & { rejected?: boolean; protectedCells?: NodeKey[] } {
    const targets = this.approvalMgr.protectedTargets(op.edits);
    if (targets.length > 0) {
      return {
        version: this.version,
        recalculated: [],
        values: {},
        cyclic: [],
        cyclePaths: [],
        volatile: false,
        isNoOp: true,
        directChanges: {},
        nodeSummaries: {},
        volatileContextTime: '',
        batchId: op.batchId,
        clientId: op.clientId,
        rejected: true,
        protectedCells: targets,
      };
    }
    return this.submit(op);
  }

  /** Create a change proposal from a branch that carries the protected edits. */
  propose(params: { id: string; branch: string; proposer: string; requiredApprovals?: number }): ProposalRecord {
    return this.approvalMgr.propose(params);
  }

  getProposal(id: string): ProposalRecord | undefined {
    return this.approvalMgr.getProposal(id);
  }

  listProposals(): ProposalRecord[] {
    return this.approvalMgr.listProposals();
  }

  approveProposal(id: string, approver: string, revision?: string): ProposalOutcome {
    return this.approvalMgr.approve(id, approver, revision);
  }

  rejectProposal(id: string, approver: string, reason?: string): ProposalOutcome {
    return this.approvalMgr.reject(id, approver, reason);
  }

  withdrawProposal(id: string, by: string): ProposalOutcome {
    return this.approvalMgr.withdraw(id, by);
  }

  expireProposal(id: string): ProposalOutcome {
    return this.approvalMgr.expire(id);
  }

  // ---- Export / restart replay -------------------------------------------

  exportBranches(): BranchState[] {
    return this.branchMgr.exportBranches();
  }

  exportApprovals(): ApprovalState {
    return this.approvalMgr.exportState();
  }

  branchContentHash(name: string): string {
    return this.branchMgr.branchContentHash(name);
  }

  /**
   * Rebuild an equivalent session after a restart: replay the mainline audit
   * export, then restore branches from their exported state. Produces identical
   * mainline + branch workbooks and content hashes.
   */
  static restore(
    auditExport: AuditExport,
    branchStates: BranchState[],
    approvalState?: ApprovalState
  ): CollaborationServer {
    const server = new CollaborationServer(auditExport.sheets, auditExport.initialCells);
    // Re-apply each recorded mainline batch through submit to rebuild the
    // workbook, history, audit trail and dedup map consistently.
    for (const entry of auditExport.entries) {
      const edits: CellEdit[] = [];
      for (const [key, change] of Object.entries(entry.directChanges)) {
        const idx = key.indexOf('::');
        const sheetId = key.slice(0, idx);
        const address = key.slice(idx + 2);
        edits.push(
          change.after
            ? { sheetId, address, value: change.after.value, formula: change.after.formula }
            : { sheetId, address, value: '', formula: null }
        );
      }
      server.submit({ batchId: entry.batchId, clientId: entry.author, baseVersion: server.version, edits }, entry.volatileContextTime);
    }
    // Now restore branches (they replay against the rebuilt mainline audit).
    server.branchMgr.restoreBranches(branchStates);
    // Restore protected regions + proposal records (terminal states are final).
    if (approvalState) server.approvalMgr.restoreState(approvalState);
    return server;
  }
}

/**
 * Client-side protocol core. Holds the last applied version and the set of
 * locally-submitted-but-unacknowledged ops so a reconnect can replay them.
 */
export class CollaborationClient {
  readonly clientId: string;
  private appliedVersion = 0;
  private appliedBatchIds = new Set<string>();
  private pending = new Map<string, BatchOp>();
  /** Local materialized values keyed by node key. */
  private values = new Map<NodeKey, ComputedCell>();

  constructor(clientId: string) {
    this.clientId = clientId;
  }

  get currentVersion(): number {
    return this.appliedVersion;
  }

  get pendingOps(): BatchOp[] {
    return [...this.pending.values()];
  }

  getValue(sheetId: string, address: string): string {
    return this.values.get(makeKey(sheetId, address))?.value ?? '';
  }

  /** Compose a local batch, mark it pending until acknowledged. */
  createBatch(batchId: string, edits: CellEdit[]): BatchOp {
    const op: BatchOp = {
      batchId,
      clientId: this.clientId,
      baseVersion: this.appliedVersion,
      edits,
    };
    this.pending.set(batchId, op);
    return op;
  }

  /**
   * Apply a broadcast/ack result. Returns true if it advanced local state.
   * Enforces monotonicity: results at or below the current version are ignored
   * (late, duplicate, or out-of-order), so displayed values never regress.
   */
  applyResult(result: BatchResult): boolean {
    // Always clear our own pending op once acknowledged, regardless of order.
    if (result.clientId === this.clientId) {
      this.pending.delete(result.batchId);
    }

    if (this.appliedBatchIds.has(result.batchId)) {
      // Duplicate broadcast: idempotent.
      return false;
    }
    if (result.version <= this.appliedVersion) {
      // Stale / out-of-order broadcast: never move backwards.
      this.appliedBatchIds.add(result.batchId);
      return false;
    }

    for (const [key, val] of Object.entries(result.values)) {
      this.values.set(key, val);
    }
    this.appliedVersion = result.version;
    this.appliedBatchIds.add(result.batchId);
    return true;
  }

  /**
   * Adopt a server snapshot (on connect or reconnect). Rebuilds local values
   * from the snapshot; callers should afterwards replay `pendingOps` that were
   * not yet acknowledged by the server.
   */
  adoptSnapshot(snapshot: Snapshot): void {
    this.values.clear();
    this.appliedBatchIds.clear();
    for (const [key, val] of Object.entries(snapshot.values)) {
      this.values.set(key, val);
    }
    this.appliedVersion = snapshot.version;
  }
}
