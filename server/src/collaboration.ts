import { WebSocket } from 'ws';
import type Database from 'better-sqlite3';
import { v4 as uuidv4 } from 'uuid';
import {
  CalcEngine,
  type CellChange,
  type SheetInfo,
  type CalcResult,
  redactIdentity,
  type AuditEntry,
  type AuditPage,
  type MaterializedVersion,
  BranchManager,
  type Branch,
  type BranchDiff,
  type MergeResult,
  type BranchManagerSnapshot,
  ApprovalManager,
  type ProtectedRange,
  type Proposal,
  type ProposalStatus,
  type ApprovalActionResult,
  type ApprovalManagerSnapshot,
} from '../../shared/src';
import type {
  ClientMessage,
  BatchMessage,
  SubscribeMessage,
  ServerMessage,
} from '../../shared/src/protocol';

interface StoredSpreadsheet {
  id: string;
  name: string;
  data: string;
}

interface RawSheet {
  id: string;
  name: string;
  cells: Record<string, { value: string; formula: string | null }>;
}

function extractSheetInfos(rawData: { sheets: RawSheet[] }): SheetInfo[] {
  return rawData.sheets.map((s) => ({ id: s.id, name: s.name }));
}

export class WorkbookSession {
  public readonly engine: CalcEngine;
  public readonly branchManager: BranchManager;
  public readonly approvalManager: ApprovalManager;
  public readonly spreadsheetId: string;
  private subscribers: Set<WebSocket> = new Set();
  private db: Database.Database;
  private saveStmt: Database.Statement;
  private saveBranchesStmt: Database.Statement;
  private saveApprovalsStmt: Database.Statement;
  public lastBatchId: string | null = null;
  private processedBatchIds: Set<string> = new Set();

  constructor(spreadsheetId: string, db: Database.Database) {
    this.spreadsheetId = spreadsheetId;
    this.db = db;
    const row = db
      .prepare('SELECT id, name, data FROM spreadsheets WHERE id = ?')
      .get(spreadsheetId) as StoredSpreadsheet | undefined;
    if (!row) {
      throw new Error(`Spreadsheet ${spreadsheetId} not found`);
    }
    const raw = JSON.parse(row.data) as { sheets: RawSheet[] };
    this.engine = new CalcEngine(extractSheetInfos(raw));

    const changes: CellChange[] = [];
    for (const sheet of raw.sheets) {
      for (const [address, cell] of Object.entries(sheet.cells)) {
        changes.push({
          sheetId: sheet.id,
          address,
          value: cell.value,
          formula: cell.formula,
        });
      }
    }
    if (changes.length > 0) {
      this.engine.applyBatch(changes, { now: 1 });
      this.engine.version = 0;
    }

    this.engine.auditHistory.reset();
    this.engine.auditHistory.setBaseline(
      this.engine.cells,
      this.engine.sheets,
      this.engine.graph,
      Date.now()
    );

    this.branchManager = new BranchManager(this.engine, this.engine.auditHistory);

    this.saveStmt = db.prepare(
      'UPDATE spreadsheets SET data = ?, updated_at = CURRENT_TIMESTAMP WHERE id = ?'
    );

    db.exec(`
      CREATE TABLE IF NOT EXISTS branch_state (
        spreadsheet_id TEXT PRIMARY KEY,
        data TEXT NOT NULL,
        updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
      );
    `);

    this.saveBranchesStmt = db.prepare(
      'INSERT OR REPLACE INTO branch_state (spreadsheet_id, data, updated_at) VALUES (?, ?, CURRENT_TIMESTAMP)'
    );

    db.exec(`
      CREATE TABLE IF NOT EXISTS approval_state (
        spreadsheet_id TEXT PRIMARY KEY,
        data TEXT NOT NULL,
        updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
      );
    `);

    this.saveApprovalsStmt = db.prepare(
      'INSERT OR REPLACE INTO approval_state (spreadsheet_id, data, updated_at) VALUES (?, ?, CURRENT_TIMESTAMP)'
    );

    this.restoreBranches();

    this.approvalManager = new ApprovalManager(
      this.engine,
      this.engine.auditHistory,
      this.branchManager
    );
    this.restoreApprovals();
  }

  addSubscriber(ws: WebSocket): void {
    this.subscribers.add(ws);
  }

  removeSubscriber(ws: WebSocket): void {
    this.subscribers.delete(ws);
  }

  get subscriberCount(): number {
    return this.subscribers.size;
  }

  handleMessage(ws: WebSocket, msg: ClientMessage): void {
    if (msg.type === 'subscribe') {
      this.handleSubscribe(ws, msg);
    } else if (msg.type === 'batch') {
      this.handleBatch(ws, msg);
    } else if (msg.type === 'unsubscribe') {
      this.removeSubscriber(ws);
    }
  }

  private handleSubscribe(ws: WebSocket, msg: SubscribeMessage): void {
    this.addSubscriber(ws);
    const snapshot = this.engine.toSnapshot();
    const response: ServerMessage = {
      type: 'snapshot',
      version: snapshot.version,
      spreadsheetId: this.spreadsheetId,
      snapshot,
      serverTime: Date.now(),
    };
    this.send(ws, response);
  }

  private handleBatch(ws: WebSocket, msg: BatchMessage): void {
    if (msg.spreadsheetId !== this.spreadsheetId) return;

    if (msg.batchId && this.processedBatchIds.has(msg.batchId)) {
      const existing = this.engine.auditHistory
        .getEntries()
        .find((e) => e.batchId === msg.batchId);
      if (existing) {
        const ack: ServerMessage = {
          type: 'ack',
          version: existing.version,
          spreadsheetId: this.spreadsheetId,
          batchId: msg.batchId,
          result: {
            version: existing.version,
            changes: existing.changes,
            results: existing.results,
            affectedCount: existing.affectedCount,
            cyclePaths: existing.cyclePaths,
            recalculatedKeys: existing.affectedNodes,
            recalculationOrder: existing.recalculationOrder,
            beforeStates: {},
            afterStates: {},
            directChangeKeys: existing.directChanges.map((d) => `${d.sheetId}::${d.address.toUpperCase()}`),
            isNoOp: false,
            volatileNow: existing.volatileNow,
            graphSummary: existing.graphSummary,
          },
        };
        this.send(ws, ack);
      }
      return;
    }

    const result: CalcResult = this.engine.applyBatch(msg.changes, {
      now: Date.now(),
    });

    if (result.isNoOp) {
      const ack: ServerMessage = {
        type: 'ack',
        version: result.version,
        spreadsheetId: this.spreadsheetId,
        batchId: msg.batchId,
        result,
      };
      this.send(ws, ack);
      return;
    }

    if (msg.batchId) {
      this.processedBatchIds.add(msg.batchId);
    }
    this.lastBatchId = msg.batchId;

    this.engine.auditHistory.record({
      version: result.version,
      batchId: msg.batchId,
      origin: msg.clientId,
      changes: msg.changes,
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

    this.persist();

    for (const proposal of this.approvalManager.listProposals({ status: 'pending' })) {
      if (proposal.baseVersion < result.version) {
        this.approvalManager.markStaleIfNeeded(proposal.id);
      }
    }
    this.persistApprovals();

    const ack: ServerMessage = {
      type: 'ack',
      version: result.version,
      spreadsheetId: this.spreadsheetId,
      batchId: msg.batchId,
      result,
    };
    this.send(ws, ack);

    const broadcast: ServerMessage = {
      type: 'broadcast',
      version: result.version,
      spreadsheetId: this.spreadsheetId,
      result,
      originClientId: redactIdentity(msg.clientId) as string,
    };
    for (const sub of this.subscribers) {
      if (sub !== ws && sub.readyState === WebSocket.OPEN) {
        this.send(sub, broadcast);
      }
    }
  }

  private send(ws: WebSocket, msg: ServerMessage): void {
    if (ws.readyState === WebSocket.OPEN) {
      ws.send(JSON.stringify(msg));
    }
  }

  private persist(): void {
    const snapshot = this.engine.toSnapshot();
    const sheetsByIndex = new Map<string, RawSheet>();
    for (const info of snapshot.sheets) {
      sheetsByIndex.set(info.id, {
        id: info.id,
        name: info.name,
        cells: {},
      });
    }
    for (const [key, state] of Object.entries(snapshot.cells)) {
      const sepIdx = key.indexOf('::');
      const sheetId = key.substring(0, sepIdx);
      const address = key.substring(sepIdx + 2);
      const sheet = sheetsByIndex.get(sheetId);
      if (!sheet) continue;
      sheet.cells[address] = {
        value: state.value,
        formula: state.formula,
      };
    }
    const rawData = { sheets: [...sheetsByIndex.values()] };
    this.saveStmt.run(JSON.stringify(rawData), this.spreadsheetId);
  }

  rebuildGraphFromSnapshot(): void {
    const snapshot = this.engine.toSnapshot();
    this.engine.loadSnapshot(snapshot);
  }

  queryAuditVersion(version: number): AuditEntry | undefined {
    return this.engine.auditHistory.getEntry(version);
  }

  queryAuditList(opts: { offset?: number; limit?: number; desc?: boolean }): AuditPage {
    return opts.desc
      ? this.engine.auditHistory.listVersionsDesc(opts)
      : this.engine.auditHistory.listVersions(opts);
  }

  exportAudit() {
    return this.engine.auditHistory.exportAll();
  }

  materializeVersion(version: number): MaterializedVersion {
    return this.engine.auditHistory.materialize(version);
  }

  getAuditSize(): number {
    return this.engine.auditHistory.size;
  }

  private persistBranches(): void {
    const snapshot = this.branchManager.toSnapshot();
    this.saveBranchesStmt.run(this.spreadsheetId, JSON.stringify(snapshot));
  }

  private restoreBranches(): void {
    const row = this.db
      .prepare('SELECT data FROM branch_state WHERE spreadsheet_id = ?')
      .get(this.spreadsheetId) as { data: string } | undefined;
    if (row) {
      try {
        const snapshot = JSON.parse(row.data) as BranchManagerSnapshot;
        this.branchManager.restoreFromSnapshot(snapshot, this.engine.sheets);
      } catch {
        // corrupt branch state; start fresh
      }
    }
  }

  createBranch(name: string, baseVersion: number): Branch {
    const branch = this.branchManager.createBranch(name, baseVersion, {
      id: uuidv4(),
    });
    this.persistBranches();
    return branch;
  }

  listBranches() {
    return this.branchManager.listBranches().map((b) => ({
      id: b.id,
      name: b.name,
      baseVersion: b.baseVersion,
      version: b.version,
      createdAt: b.createdAt,
      mergedAt: b.mergedAt,
      isMerged: this.branchManager.isMerged(b.id),
      contentHash: b.contentHash(),
    }));
  }

  getBranchDetail(branchId: string) {
    const branch = this.branchManager.getBranch(branchId);
    if (!branch) return null;
    return {
      id: branch.id,
      name: branch.name,
      baseVersion: branch.baseVersion,
      version: branch.version,
      createdAt: branch.createdAt,
      mergedAt: branch.mergedAt,
      isMerged: this.branchManager.isMerged(branch.id),
      contentHash: branch.contentHash(),
      cells: branch.getAllCells(),
      audit: branch.getAuditEntries(),
      graphSummary: branch.engine.graph.summary(),
    };
  }

  applyBranchBatch(
    branchId: string,
    changes: CellChange[],
    opts?: { batchId?: string | null; now?: number }
  ): CalcResult | null {
    const branch = this.branchManager.getBranch(branchId);
    if (!branch) return null;
    const result = branch.applyBatch(changes, {
      now: opts?.now ?? Date.now(),
      batchId: opts?.batchId ?? null,
    });
    this.persistBranches();
    return result;
  }

  compareBranch(branchId: string): BranchDiff | null {
    if (!this.branchManager.getBranch(branchId)) return null;
    return this.branchManager.compareBranch(branchId);
  }

  mergeBranch(
    branchId: string,
    opts?: { batchId?: string | null; now?: number; force?: boolean }
  ): MergeResult | null {
    if (!this.branchManager.getBranch(branchId)) return null;
    const result = this.branchManager.mergeBranch(branchId, {
      now: opts?.now ?? Date.now(),
      batchId: opts?.batchId ?? null,
      force: opts?.force,
    });
    if (result.success) {
      this.persist();
      this.persistBranches();
      this.broadcastBranchMerged(branchId, result);
    }
    return result;
  }

  resolveConflictsAndMerge(
    branchId: string,
    resolutions: Record<string, { value: string; formula: string | null }>,
    opts?: { batchId?: string | null; now?: number }
  ): MergeResult | null {
    if (!this.branchManager.getBranch(branchId)) return null;
    const result = this.branchManager.resolveConflictAndMerge(
      branchId,
      resolutions,
      {
        now: opts?.now ?? Date.now(),
        batchId: opts?.batchId ?? null,
      }
    );
    if (result.success) {
      this.persist();
      this.persistBranches();
      this.broadcastBranchMerged(branchId, result);
    }
    return result;
  }

  private broadcastBranchMerged(branchId: string, result: MergeResult): void {
    if (!result.result) return;
    const broadcast: ServerMessage = {
      type: 'broadcast',
      version: result.mergedVersion!,
      spreadsheetId: this.spreadsheetId,
      result: result.result,
      originClientId: 'branch-merge',
    };
    for (const sub of this.subscribers) {
      if (sub.readyState === WebSocket.OPEN) {
        this.send(sub, broadcast);
      }
    }
  }

  deleteBranch(branchId: string): boolean {
    const deleted = this.branchManager.deleteBranch(branchId);
    if (deleted) this.persistBranches();
    return deleted;
  }

  getBranchManager(): BranchManager {
    return this.branchManager;
  }

  mainContentHash(): string {
    return this.branchManager.contentHash();
  }

  private persistApprovals(): void {
    const snapshot = this.approvalManager.toSnapshot();
    this.saveApprovalsStmt.run(this.spreadsheetId, JSON.stringify(snapshot));
  }

  private restoreApprovals(): void {
    const row = this.db
      .prepare('SELECT data FROM approval_state WHERE spreadsheet_id = ?')
      .get(this.spreadsheetId) as { data: string } | undefined;
    if (row) {
      try {
        const snapshot = JSON.parse(row.data) as ApprovalManagerSnapshot;
        this.approvalManager.restoreFromSnapshot(snapshot);
      } catch {
        // corrupt approval state; start fresh
      }
    }
  }

  addProtectedRange(range: {
    sheetId: string;
    startRow?: number;
    startCol?: number;
    endRow?: number;
    endCol?: number;
    description?: string;
  }): ProtectedRange {
    const created = this.approvalManager.addProtectedRange({
      ...range,
      id: uuidv4(),
    });
    this.persistApprovals();
    return created;
  }

  removeProtectedRange(id: string): boolean {
    const removed = this.approvalManager.removeProtectedRange(id);
    if (removed) this.persistApprovals();
    return removed;
  }

  getProtectedRanges(): ProtectedRange[] {
    return this.approvalManager.getProtectedRanges();
  }

  createProposal(opts: {
    branchId: string;
    proposer: string;
    title: string;
    description?: string;
    requiredApprovals?: number;
    changes: CellChange[];
  }): Proposal {
    const proposal = this.approvalManager.createProposal({
      ...opts,
      id: uuidv4(),
    });
    this.persistApprovals();
    return proposal;
  }

  getProposal(id: string): Proposal | undefined {
    return this.approvalManager.getProposal(id);
  }

  listProposals(filter?: { status?: ProposalStatus; branchId?: string }): Proposal[] {
    return this.approvalManager.listProposals(filter);
  }

  approveProposal(
    proposalId: string,
    approverId: string,
    opts?: { batchId?: string | null; force?: boolean }
  ): ApprovalActionResult {
    const result = this.approvalManager.approve(proposalId, approverId, {
      batchId: opts?.batchId,
      force: opts?.force,
    });
    this.persistApprovals();
    if (result.mergeResult) {
      this.persist();
      this.persistBranches();
      this.broadcastMergeResult(result.mergeResult.result);
    }
    return result;
  }

  rejectProposal(
    proposalId: string,
    rejecterId: string,
    reason?: string
  ): Proposal {
    const proposal = this.approvalManager.reject(proposalId, rejecterId, reason);
    this.persistApprovals();
    return proposal;
  }

  withdrawProposal(proposalId: string): Proposal {
    const proposal = this.approvalManager.withdraw(proposalId);
    this.persistApprovals();
    return proposal;
  }

  expireProposal(proposalId: string): Proposal {
    const proposal = this.approvalManager.expire(proposalId);
    this.persistApprovals();
    return proposal;
  }

  rebaseProposal(proposalId: string, newBranchId: string): Proposal {
    const proposal = this.approvalManager.rebaseProposal(proposalId, newBranchId);
    this.persistApprovals();
    return proposal;
  }

  getApprovalManager(): ApprovalManager {
    return this.approvalManager;
  }

  private broadcastMergeResult(result: CalcResult): void {
    const broadcast: ServerMessage = {
      type: 'broadcast',
      version: result.version,
      spreadsheetId: this.spreadsheetId,
      result,
      originClientId: 'approval-merge',
    };
    for (const sub of this.subscribers) {
      if (sub.readyState === WebSocket.OPEN) {
        this.send(sub, broadcast);
      }
    }
  }

  static generateBatchId(): string {
    return uuidv4();
  }
}

export class SessionManager {
  private sessions: Map<string, WorkbookSession> = new Map();

  constructor(private db: Database.Database) {}

  getSession(spreadsheetId: string): WorkbookSession {
    let session = this.sessions.get(spreadsheetId);
    if (!session) {
      session = new WorkbookSession(spreadsheetId, this.db);
      this.sessions.set(spreadsheetId, session);
    }
    return session;
  }

  removeSession(spreadsheetId: string): void {
    this.sessions.delete(spreadsheetId);
  }

  cleanup(): void {
    for (const [id, session] of this.sessions) {
      if (session.subscriberCount === 0) {
        this.sessions.delete(id);
      }
    }
  }
}
