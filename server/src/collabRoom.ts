/**
 * 协作房间：同一工作簿的权威操作日志与版本分配器。
 * 纯 TypeScript，不依赖 express / 网络层，可独立测试。
 *
 * 协议要点：
 * - calculationVersion 由服务端分配，单调递增，一批操作共享一个原子版本；
 * - batchId 去重：同一批次重复到达返回首次分配的版本，不产生新版本；
 * - 同一单元格的并发编辑由服务端提交顺序决定胜者（后到者胜），
 *   不同单元格的编辑直接合并；
 * - 快照 + getBatchesSince 支持断线重连恢复。
 */

export interface CellOp {
  sheetId: string;
  addr: string;
  value: string;
  formula: string | null;
}

export interface OpBatch {
  batchId: string;
  clientId: string;
  baseVersion: number;
  ops: CellOp[];
}

export interface CommittedBatch extends OpBatch {
  version: number;
}

export interface Snapshot {
  version: number;
  sheets: { id: string; name: string }[];
  /** nodeId(sheetId!addr) -> 单元格内容 */
  cells: Record<string, { value: string; formula: string | null }>;
  /** 已提交批次的 batchId -> version（用于重连时判断本地挂起操作是否已确认） */
  committedBatchIds: Record<string, number>;
}

export interface ApplyBatchResult {
  version: number;
  duplicate: boolean;
  /** 批次相对当前状态无任何变化：不分配新版本、不写审计 */
  noop: boolean;
  batch: CommittedBatch;
}

// ---------------------------------------------------------------------------
// 计算审计
// ---------------------------------------------------------------------------

export interface AuditValueChange {
  node: string;
  before: { value: string; error: string | null };
  after: { value: string; error: string | null };
}

/** 客户端计算引擎在提交批次时附带的实际计算轨迹 */
export interface AuditPayload {
  /** 实际受影响节点（sheetId!addr） */
  affectedNodes: string[];
  /** 拓扑重算顺序 */
  recomputeOrder: string[];
  /** 值与错误的前后摘要 */
  valueChanges: AuditValueChange[];
  /** 本批次的统一求值上下文（NOW/TODAY 共享的时间戳） */
  evalContext: { now: number };
  /** 完整循环路径 */
  cycles: { path: string[] }[];
}

export interface AuditRecord extends AuditPayload {
  version: number;
  batchId: string;
  /** 脱敏的协作者身份（单向哈希），绝不记录原始 clientId */
  actorHash: string;
  baseVersion: number;
  /** 原子编辑批次（直接输入变化） */
  ops: CellOp[];
  recordedAt: number;
}

export interface AuditPage {
  total: number;
  page: number;
  pageSize: number;
  records: AuditRecord[];
}

/** 平台无关的单向哈希（FNV-1a 64bit，加盐），用于协作者身份脱敏 */
function saltedHash(salt: string, input: string): string {
  const text = `${salt}${input}`;
  let h1 = 0x811c9dc5 ^ text.length;
  let h2 = 0x811c9dc5 ^ salt.length;
  for (let i = 0; i < text.length; i++) {
    h1 = Math.imul(h1 ^ text.charCodeAt(i), 0x01000193);
    h2 = Math.imul(h2 ^ text.charCodeAt(text.length - 1 - i), 0x01000193);
  }
  return `actor-${(h1 >>> 0).toString(16)}${(h2 >>> 0).toString(16)}`;
}

// ---------------------------------------------------------------------------
// 关键公式审批
// ---------------------------------------------------------------------------

/** 受保护计算区域：以稳定 sheetId + 坐标范围定位，工作表重命名不失效 */
export interface ProtectedRegion {
  regionId: string;
  sheetId: string;
  /** 缺省表示整个工作表 */
  range?: { startRow: number; startCol: number; endRow: number; endCol: number };
  label?: string;
  createdSeq: number;
}

export type ProposalStatus =
  | 'pending'
  | 'approved'
  | 'rejected'
  | 'withdrawn'
  | 'expired'
  | 'stale';

export interface ProposalChange {
  /** 稳定单元格 ID（sheetId!addr） */
  node: string;
  base: { value: string; formula: string | null } | null;
  proposed: { value: string; formula: string | null };
}

/** 客户端计算引擎产出的影响预览（随提案落账） */
export interface ProposalImpact {
  affectedNodes: string[];
  recomputeOrder: string[];
  valueChanges: AuditValueChange[];
  evalContext: { now: number };
  cycles: { path: string[] }[];
  /** 相对当前主线：提案将引入的循环节点 */
  newCycleNodes: string[];
  /** 相对当前主线：提案将解除的循环节点 */
  resolvedCycleNodes: string[];
}

export interface Proposal {
  proposalId: string;
  title: string;
  /** 分支基准：提案来源的分支与分支内版本 */
  branchId: string;
  branchVersion: number;
  /** 共同基准：分叉点主线 calculationVersion */
  baseVersion: number;
  changeset: ProposalChange[];
  impact?: ProposalImpact;
  proposerHash: string;
  status: ProposalStatus;
  createdSeq: number;
  /** 绝对过期线：主线版本超过该值后批准一律转为 expired */
  expiresAtMainVersion?: number;
  /** 基准过旧线：主线版本超过该值后批准一律转为 stale */
  staleAfterMainVersion?: number;
  decidedByHash?: string;
  decidedSeq?: number;
  /** 批准合入的主线 calculationVersion（引用审计版本） */
  mergedVersion?: number;
  reason?: string;
}

export type ApproveOutcome =
  | 'approved'
  | 'rejected'
  | 'withdrawn'
  | 'already-decided'
  | 'conflict'
  | 'expired'
  | 'stale'
  | 'noop';

export interface ApproveResult {
  outcome: ApproveOutcome;
  status: ProposalStatus;
  version: number;
  conflicts?: CellDiffEntry[];
  batch?: CommittedBatch;
}

function posInRange(
  row: number,
  col: number,
  range: { startRow: number; startCol: number; endRow: number; endCol: number }
): boolean {
  return row >= range.startRow && row <= range.endRow && col >= range.startCol && col <= range.endCol;
}

export interface BranchInfo {
  branchId: string;
  name: string;
  /** 分叉点：主线 calculationVersion */
  baseVersion: number;
  /** 分支内独立单调版本序列 */
  version: number;
  /** 确定性序号（事件回放位置），非墙钟时间，保证重放可重现 */
  createdSeq: number;
}

interface BranchState {
  info: BranchInfo;
  /** 分叉点主线单元格（分支继承的快照） */
  baseCells: Map<string, { value: string; formula: string | null }>;
  cells: Map<string, { value: string; formula: string | null }>;
  log: CommittedBatch[];
  batchVersions: Map<string, number>;
  auditLog: AuditRecord[];
}

export type CellDiffStatus = 'branch-only' | 'main-only' | 'both-same' | 'conflict';

export interface CellDiffEntry {
  node: string;
  base: { value: string; formula: string | null } | null;
  branch: { value: string; formula: string | null } | null;
  main: { value: string; formula: string | null } | null;
  status: CellDiffStatus;
}

export interface BranchDiff {
  branchId: string;
  baseVersion: number;
  mainVersion: number;
  branchVersion: number;
  cells: CellDiffEntry[];
}

export interface MergePreview {
  status: 'ok' | 'conflict' | 'noop';
  /** 可定位冲突：节点 + 基准/分支/主线三方内容 */
  conflicts: CellDiffEntry[];
  /** status=ok 时作为原子批次合并回主线的操作 */
  ops: CellOp[];
  branchVersion: number;
  mainVersion: number;
}

export interface MergeCommitResult {
  status: 'merged' | 'conflict' | 'noop';
  version: number;
  duplicate: boolean;
  conflicts?: CellDiffEntry[];
  batch?: CommittedBatch;
}

/** 事件日志：服务重启后重放恢复主线 + 全部分支 */
export type RoomEvent =
  | { type: 'batch'; batch: CommittedBatch; audit?: AuditRecord }
  | { type: 'branch-created'; branchId: string; name: string; baseVersion: number }
  | { type: 'branch-batch'; branchId: string; batch: CommittedBatch; audit?: AuditRecord }
  | { type: 'merge'; branchId: string; batch: CommittedBatch; audit?: AuditRecord }
  | { type: 'region-protected'; region: ProtectedRegion }
  | { type: 'proposal-created'; proposal: Proposal }
  | {
      type: 'proposal-decision';
      proposalId: string;
      decision: 'approved' | 'rejected' | 'withdrawn' | 'expired' | 'stale';
      decidedBy: string;
      reason?: string;
      batch?: CommittedBatch;
      audit?: AuditRecord;
    };

export interface EventLogDump {
  sheets: { id: string; name: string }[];
  base: Snapshot;
  events: RoomEvent[];
}

const EMPTY_CELL = { value: '', formula: null as string | null };

function cellsEqual(
  a: { value: string; formula: string | null },
  b: { value: string; formula: string | null }
): boolean {
  return a.value === b.value && a.formula === b.formula;
}

function nodeToOp(node: string, cell: { value: string; formula: string | null }): CellOp {
  const idx = node.indexOf('!');
  return { sheetId: node.slice(0, idx), addr: node.slice(idx + 1), value: cell.value, formula: cell.formula };
}

export class CollabRoom {
  private version = 0;
  private cells = new Map<string, { value: string; formula: string | null }>();
  private sheets: { id: string; name: string }[] = [];
  private log: CommittedBatch[] = [];
  private batchVersions = new Map<string, number>();
  private auditLog: AuditRecord[] = [];
  private auditByVersion = new Map<number, AuditRecord>();
  private baseSnapshot: Snapshot | null = null;
  private branches = new Map<string, BranchState>();
  private regions = new Map<string, ProtectedRegion>();
  private proposals = new Map<string, Proposal>();
  private regionSeq = 0;
  private proposalSeq = 0;
  private events: RoomEvent[] = [];
  private recordEvents = true;
  private branchSeq = 0;
  // 固定应用级盐：actorHash 在服务重启/事件重放后可重现
  private readonly salt = 'collab-audit-v1';

  /** 初始数据载入（版本归零）。 */
  loadSheets(
    sheets: { id: string; name?: string; cells: Record<string, { value: string; formula: string | null }> }[]
  ): void {
    this.cells.clear();
    this.log = [];
    this.batchVersions.clear();
    this.auditLog = [];
    this.auditByVersion.clear();
    this.version = 0;
    this.sheets = sheets.map((s) => ({ id: s.id, name: s.name ?? s.id }));
    for (const sheet of sheets) {
      for (const [addr, cell] of Object.entries(sheet.cells)) {
        this.cells.set(`${sheet.id}!${addr}`, { value: cell.value, formula: cell.formula });
      }
    }
    this.baseSnapshot = this.buildSnapshot();
  }

  currentVersion(): number {
    return this.version;
  }

  /**
   * 提交一批操作。整个批次原子地获得下一个版本号。
   * 重复的 batchId 直接返回首次提交结果（duplicate=true），不重复分配版本；
   * 相对当前状态无任何变化的批次为 noop，不分配新版本、不产生审计记录。
   * audit 为发起方计算引擎的实际计算轨迹，随首个版本一并落账。
   */
  applyBatch(batch: OpBatch, audit?: AuditPayload): ApplyBatchResult {
    const existing = this.batchVersions.get(batch.batchId);
    if (existing !== undefined) {
      const committed = this.log.find((b) => b.batchId === batch.batchId)!;
      return { version: existing, duplicate: true, noop: false, batch: committed };
    }

    const isNoop =
      batch.ops.length === 0 ||
      batch.ops.every((op) => {
        const cur = this.cells.get(`${op.sheetId}!${op.addr}`);
        return (cur?.value ?? '') === op.value && (cur?.formula ?? null) === op.formula;
      });
    if (isNoop) {
      return {
        version: this.version,
        duplicate: false,
        noop: true,
        batch: { ...batch, version: this.version },
      };
    }

    const { committed, record } = this.commitMain(batch, audit);
    if (this.recordEvents) {
      this.events.push({ type: 'batch', batch: committed, audit: record });
    }
    return { version: committed.version, duplicate: false, noop: false, batch: committed };
  }

  /** 主线落账（不记事件）：合并提交与事件回放共用 */
  private commitMain(batch: OpBatch, audit?: AuditPayload): { committed: CommittedBatch; record?: AuditRecord } {
    this.version += 1;
    for (const op of batch.ops) {
      // 同一单元格后到者胜；不同单元格天然合并
      this.cells.set(`${op.sheetId}!${op.addr}`, { value: op.value, formula: op.formula });
    }
    const committed: CommittedBatch = { ...batch, version: this.version };
    this.log.push(committed);
    this.batchVersions.set(batch.batchId, this.version);

    let record: AuditRecord | undefined;
    if (audit) {
      record = {
        ...audit,
        version: this.version,
        batchId: batch.batchId,
        actorHash: saltedHash(this.salt, batch.clientId),
        baseVersion: batch.baseVersion,
        ops: batch.ops.map((op) => ({ ...op })),
        recordedAt: Date.now(),
      };
      this.auditLog.push(record);
      this.auditByVersion.set(this.version, record);
    }
    return { committed, record };
  }

  /** version 之后的全部批次（严格大于，按版本升序）。 */
  getBatchesSince(version: number): CommittedBatch[] {
    return this.log.filter((b) => b.version > version);
  }

  getSnapshot(): Snapshot {
    return this.buildSnapshot();
  }

  /** v0 初始快照：历史视图重放的起点。 */
  getBaseSnapshot(): Snapshot {
    if (!this.baseSnapshot) throw new Error('Room not initialized');
    return this.baseSnapshot;
  }

  // ------------------------------------------------------------- audit 查询

  auditSize(): number {
    return this.auditLog.length;
  }

  getAuditVersion(version: number): AuditRecord | undefined {
    return this.auditByVersion.get(version);
  }

  /** 版本区间内的审计记录（升序，重放用）。 */
  getAuditRange(fromVersion: number, toVersion: number): AuditRecord[] {
    return this.auditLog.filter((r) => r.version >= fromVersion && r.version <= toVersion);
  }

  /** 分页查询（按版本升序，page 从 1 开始）。 */
  getAuditPage(page: number, pageSize: number): AuditPage {
    const p = Math.max(1, Math.floor(page));
    const size = Math.max(1, Math.min(500, Math.floor(pageSize)));
    const start = (p - 1) * size;
    return {
      total: this.auditLog.length,
      page: p,
      pageSize: size,
      records: this.auditLog.slice(start, start + size),
    };
  }

  /** 全量导出（JSON 数组，含全部版本审计记录）。 */
  exportAudit(): AuditRecord[] {
    return this.auditLog.map((r) => ({ ...r }));
  }

  // ------------------------------------------------------------- 场景分支

  /** 主线任意已提交版本的单元格状态（分叉点快照来源）。 */
  cellsAtVersion(version: number): Map<string, { value: string; formula: string | null }> {
    if (version < 0 || version > this.version) {
      throw new Error(`Version ${version} out of range [0, ${this.version}]`);
    }
    const cells = new Map<string, { value: string; formula: string | null }>();
    for (const [id, cell] of Object.entries(this.getBaseSnapshot().cells)) {
      cells.set(id, { ...cell });
    }
    for (const batch of this.log) {
      if (batch.version > version) break;
      for (const op of batch.ops) {
        cells.set(`${op.sheetId}!${op.addr}`, { value: op.value, formula: op.formula });
      }
    }
    return cells;
  }

  /**
   * 从任意已提交 calculationVersion 创建命名场景分支。
   * 分支继承该版本的完整快照（含公式，依赖图由客户端据此重建），
   * 后续编辑使用独立的单调版本序列，不影响主线。
   */
  createBranch(
    name: string,
    fromVersion: number,
    branchId?: string
  ): { info: BranchInfo; snapshot: Snapshot } {
    for (const b of this.branches.values()) {
      if (b.info.name === name) throw new Error(`Branch "${name}" already exists`);
    }
    const baseCells = this.cellsAtVersion(fromVersion);
    const id = branchId ?? `branch-${++this.branchSeq}`;
    const info: BranchInfo = {
      branchId: id,
      name,
      baseVersion: fromVersion,
      version: 0,
      createdSeq: this.events.length,
    };
    this.branches.set(id, {
      info,
      baseCells,
      cells: new Map([...baseCells].map(([k, v]) => [k, { ...v }])),
      log: [],
      batchVersions: new Map(),
      auditLog: [],
    });
    if (this.recordEvents) {
      this.events.push({ type: 'branch-created', branchId: id, name, baseVersion: fromVersion });
    }
    return { info: { ...info }, snapshot: this.branchSnapshot(id) };
  }

  listBranches(): BranchInfo[] {
    return [...this.branches.values()].map((b) => ({ ...b.info }));
  }

  getBranch(branchId: string): BranchState {
    const branch = this.branches.get(branchId);
    if (!branch) throw new Error(`Branch not found: ${branchId}`);
    return branch;
  }

  branchSnapshot(branchId: string): Snapshot {
    const branch = this.getBranch(branchId);
    const cells: Snapshot['cells'] = {};
    for (const [id, cell] of branch.cells) cells[id] = { ...cell };
    const committedBatchIds: Record<string, number> = {};
    for (const [batchId, version] of branch.batchVersions) committedBatchIds[batchId] = version;
    return {
      version: branch.info.version,
      sheets: [...this.sheets],
      cells,
      committedBatchIds,
    };
  }

  /** 分支批次：独立单调版本；batchId 去重；noop 不分配版本。不触碰主线。 */
  applyBranchBatch(branchId: string, batch: OpBatch, audit?: AuditPayload): ApplyBatchResult {
    const branch = this.getBranch(branchId);
    const existing = branch.batchVersions.get(batch.batchId);
    if (existing !== undefined) {
      const committed = branch.log.find((b) => b.batchId === batch.batchId)!;
      return { version: existing, duplicate: true, noop: false, batch: committed };
    }
    const isNoop =
      batch.ops.length === 0 ||
      batch.ops.every((op) => {
        const cur = branch.cells.get(`${op.sheetId}!${op.addr}`);
        return (cur?.value ?? '') === op.value && (cur?.formula ?? null) === op.formula;
      });
    if (isNoop) {
      return {
        version: branch.info.version,
        duplicate: false,
        noop: true,
        batch: { ...batch, version: branch.info.version },
      };
    }

    branch.info.version += 1;
    for (const op of batch.ops) {
      branch.cells.set(`${op.sheetId}!${op.addr}`, { value: op.value, formula: op.formula });
    }
    const committed: CommittedBatch = { ...batch, version: branch.info.version };
    branch.log.push(committed);
    branch.batchVersions.set(batch.batchId, branch.info.version);

    let record: AuditRecord | undefined;
    if (audit) {
      record = {
        ...audit,
        version: branch.info.version,
        batchId: batch.batchId,
        actorHash: saltedHash(this.salt, batch.clientId),
        baseVersion: batch.baseVersion,
        ops: batch.ops.map((op) => ({ ...op })),
        recordedAt: Date.now(),
      };
      branch.auditLog.push(record);
    }
    if (this.recordEvents) {
      this.events.push({ type: 'branch-batch', branchId, batch: committed, audit: record });
    }
    return { version: branch.info.version, duplicate: false, noop: false, batch: committed };
  }

  /** 三方对比：分叉基准 vs 分支当前 vs 主线当前（输入/公式级别）。 */
  getBranchDiff(branchId: string): BranchDiff {
    const branch = this.getBranch(branchId);
    const nodes = new Set<string>([
      ...branch.baseCells.keys(),
      ...branch.cells.keys(),
      ...this.cells.keys(),
    ]);
    const entries: CellDiffEntry[] = [];
    for (const node of nodes) {
      const base = branch.baseCells.get(node) ?? null;
      const br = branch.cells.get(node) ?? null;
      const mn = this.cells.get(node) ?? null;
      const baseC = base ?? EMPTY_CELL;
      const brC = br ?? EMPTY_CELL;
      const mnC = mn ?? EMPTY_CELL;
      const branchChanged = !cellsEqual(brC, baseC);
      const mainChanged = !cellsEqual(mnC, baseC);
      let status: CellDiffStatus | null = null;
      if (branchChanged && mainChanged) status = cellsEqual(brC, mnC) ? 'both-same' : 'conflict';
      else if (branchChanged) status = 'branch-only';
      else if (mainChanged) status = 'main-only';
      if (status) entries.push({ node, base, branch: br, main: mn, status });
    }
    entries.sort((a, b) => (a.node < b.node ? -1 : 1));
    return {
      branchId,
      baseVersion: branch.info.baseVersion,
      mainVersion: this.version,
      branchVersion: branch.info.version,
      cells: entries,
    };
  }

  /**
   * 合并预览（绑定共同基准版本）：
   * 不同单元格自动合并；同一单元格双方分歧且未被 resolutions 覆盖 → 冲突，拒绝静默覆盖。
   */
  previewMerge(branchId: string, resolutions: Record<string, 'branch' | 'main'> = {}): MergePreview {
    const diff = this.getBranchDiff(branchId);
    const branch = this.getBranch(branchId);
    const conflicts: CellDiffEntry[] = [];
    const ops: CellOp[] = [];

    for (const entry of diff.cells) {
      if (entry.status === 'conflict') {
        const resolution = resolutions[entry.node];
        if (!resolution) {
          conflicts.push(entry);
          continue;
        }
        if (resolution === 'branch') {
          ops.push(nodeToOp(entry.node, entry.branch ?? EMPTY_CELL));
        }
        // resolution === 'main'：保持主线，不产生 op
      } else if (entry.status === 'branch-only') {
        ops.push(nodeToOp(entry.node, entry.branch ?? EMPTY_CELL));
      }
    }

    if (conflicts.length > 0) {
      return {
        status: 'conflict',
        conflicts,
        ops: [],
        branchVersion: branch.info.version,
        mainVersion: this.version,
      };
    }
    if (ops.length === 0) {
      return {
        status: 'noop',
        conflicts: [],
        ops: [],
        branchVersion: branch.info.version,
        mainVersion: this.version,
      };
    }
    return {
      status: 'ok',
      conflicts: [],
      ops,
      branchVersion: branch.info.version,
      mainVersion: this.version,
    };
  }

  /**
   * 原子合并：预览通过后作为一个主线批次提交（单一 calculationVersion）。
   * mergeBatchId 去重 → 重复合并不产生新版本。
   */
  mergeBranch(
    branchId: string,
    opts: {
      mergeBatchId: string;
      clientId?: string;
      resolutions?: Record<string, 'branch' | 'main'>;
      audit?: AuditPayload;
    }
  ): MergeCommitResult {
    // 重复合并：mergeBatchId 已在主线提交过 → 直接返回既有版本
    const existing = this.batchVersions.get(opts.mergeBatchId);
    if (existing !== undefined) {
      const committed = this.log.find((b) => b.batchId === opts.mergeBatchId)!;
      return { status: 'merged', version: existing, duplicate: true, batch: committed };
    }

    const preview = this.previewMerge(branchId, opts.resolutions ?? {});
    if (preview.status === 'conflict') {
      return { status: 'conflict', version: this.version, duplicate: false, conflicts: preview.conflicts };
    }
    if (preview.status === 'noop') {
      return { status: 'noop', version: this.version, duplicate: false };
    }

    const { committed, record } = this.commitMain(
      {
        batchId: opts.mergeBatchId,
        clientId: opts.clientId ?? 'merge',
        baseVersion: this.version,
        ops: preview.ops,
      },
      opts.audit
    );
    if (this.recordEvents) {
      this.events.push({ type: 'merge', branchId, batch: committed, audit: record });
    }
    return { status: 'merged', version: committed.version, duplicate: false, batch: committed };
  }

  // ------------------------------------------------------- 事件日志 / 哈希

  // ------------------------------------------------------------- 审批工作流

  /** 标记受保护计算区域（整个工作表或坐标范围，稳定 sheetId 定位）。 */
  protectRegion(opts: {
    sheetId: string;
    range?: { startRow: number; startCol: number; endRow: number; endCol: number };
    label?: string;
  }): ProtectedRegion {
    const region: ProtectedRegion = {
      regionId: `region-${++this.regionSeq}`,
      sheetId: opts.sheetId,
      range: opts.range,
      label: opts.label,
      createdSeq: this.events.length,
    };
    this.regions.set(region.regionId, region);
    if (this.recordEvents) this.events.push({ type: 'region-protected', region });
    return { ...region };
  }

  listRegions(): ProtectedRegion[] {
    return [...this.regions.values()].map((r) => ({ ...r }));
  }

  /** 节点是否落在某个受保护区域内（sheetId!addr + 坐标判断）。 */
  isProtected(node: string): boolean {
    const idx = node.indexOf('!');
    const sheetId = node.slice(0, idx);
    const addr = node.slice(idx + 1);
    for (const region of this.regions.values()) {
      if (region.sheetId !== sheetId) continue;
      if (!region.range) return true;
      const m = addr.match(/^([A-Z]+)(\d+)$/);
      if (!m) continue;
      let col = 0;
      for (let i = 0; i < m[1].length; i++) col = col * 26 + (m[1].charCodeAt(i) - 64);
      const row = parseInt(m[2], 10) - 1;
      if (posInRange(row, col - 1, region.range)) return true;
    }
    return false;
  }

  /**
   * 基于分支版本创建变更提案。
   * 变更集 = 分支当前与分叉基准的差异，且必须全部落在受保护区域内
   * （区域外变更拒绝创建，绕过审批的直接保护单元格修改由调用方禁止）。
   */
  createProposal(opts: {
    title: string;
    branchId: string;
    proposerId: string;
    expiresAtMainVersion?: number;
    staleAfterMainVersion?: number;
    impact?: ProposalImpact;
  }): Proposal {
    const branch = this.getBranch(opts.branchId);
    const changeset: ProposalChange[] = [];
    const outside: string[] = [];

    const nodes = new Set([...branch.baseCells.keys(), ...branch.cells.keys()]);
    for (const node of nodes) {
      const base = branch.baseCells.get(node) ?? null;
      const current = branch.cells.get(node) ?? EMPTY_CELL;
      if (cellsEqual(base ?? EMPTY_CELL, current)) continue;
      if (!this.isProtected(node)) {
        outside.push(node);
        continue;
      }
      changeset.push({ node, base, proposed: { ...current } });
    }
    if (outside.length > 0) {
      throw new Error(`Proposal contains changes outside protected regions: ${outside.sort().join(', ')}`);
    }
    if (changeset.length === 0) {
      throw new Error('Proposal has no changes inside protected regions');
    }
    changeset.sort((a, b) => (a.node < b.node ? -1 : 1));

    const proposal: Proposal = {
      proposalId: `proposal-${++this.proposalSeq}`,
      title: opts.title,
      branchId: opts.branchId,
      branchVersion: branch.info.version,
      baseVersion: branch.info.baseVersion,
      changeset,
      impact: opts.impact,
      proposerHash: saltedHash(this.salt, opts.proposerId),
      status: 'pending',
      createdSeq: this.events.length,
      expiresAtMainVersion: opts.expiresAtMainVersion,
      staleAfterMainVersion: opts.staleAfterMainVersion,
    };
    this.proposals.set(proposal.proposalId, proposal);
    if (this.recordEvents) this.events.push({ type: 'proposal-created', proposal: { ...proposal } });
    return { ...proposal };
  }

  getProposal(proposalId: string): Proposal {
    const proposal = this.proposals.get(proposalId);
    if (!proposal) throw new Error(`Proposal not found: ${proposalId}`);
    return { ...proposal };
  }

  listProposals(): Proposal[] {
    return [...this.proposals.values()].map((p) => ({ ...p }));
  }

  /**
   * 批准提案：过期/基准过旧先判定（终态），随后走主线冲突检查
   * （绑定共同基准版本，冲突不绕过、不静默覆盖），通过后作为一个
   * 原子 calculationVersion 合入主线。重复批准为确定性 already-decided。
   */
  approveProposal(
    proposalId: string,
    approverId: string,
    audit?: AuditPayload
  ): ApproveResult {
    const proposal = this.proposals.get(proposalId);
    if (!proposal) throw new Error(`Proposal not found: ${proposalId}`);

    if (proposal.status !== 'pending') {
      return { outcome: 'already-decided', status: proposal.status, version: this.version };
    }
    if (proposal.expiresAtMainVersion !== undefined && this.version > proposal.expiresAtMainVersion) {
      this.decideProposal(proposal, 'expired', approverId);
      return { outcome: 'expired', status: 'expired', version: this.version };
    }
    if (proposal.staleAfterMainVersion !== undefined && this.version > proposal.staleAfterMainVersion) {
      this.decideProposal(proposal, 'stale', approverId);
      return { outcome: 'stale', status: 'stale', version: this.version };
    }

    // 主线冲突检查：相对共同基准（分叉点），主线已分歧且不一致 → 冲突
    const conflicts: CellDiffEntry[] = [];
    const ops: CellOp[] = [];
    for (const change of proposal.changeset) {
      const baseC = change.base ?? EMPTY_CELL;
      const mainC = this.cells.get(change.node) ?? EMPTY_CELL;
      if (!cellsEqual(mainC, baseC) && !cellsEqual(mainC, change.proposed)) {
        conflicts.push({
          node: change.node,
          base: change.base,
          branch: change.proposed,
          main: { ...mainC },
          status: 'conflict',
        });
        continue;
      }
      if (!cellsEqual(mainC, change.proposed)) {
        ops.push(nodeToOp(change.node, change.proposed));
      }
    }
    if (conflicts.length > 0) {
      // 保持 pending，可解决后重试或撤回；不提交、不覆盖
      return { outcome: 'conflict', status: 'pending', version: this.version, conflicts };
    }
    if (ops.length === 0) {
      // 变更已完全体现在主线：批准但不产生新版本
      this.decideProposal(proposal, 'approved', approverId, undefined, undefined, this.version);
      return { outcome: 'noop', status: 'approved', version: this.version };
    }

    const { committed, record } = this.commitMain(
      {
        batchId: `proposal:${proposalId}`,
        clientId: approverId,
        baseVersion: this.version,
        ops,
      },
      audit
    );
    this.decideProposal(proposal, 'approved', approverId, committed, record, committed.version);
    return {
      outcome: 'approved',
      status: 'approved',
      version: committed.version,
      batch: committed,
    };
  }

  rejectProposal(proposalId: string, approverId: string, reason?: string): ApproveResult {
    const proposal = this.proposals.get(proposalId);
    if (!proposal) throw new Error(`Proposal not found: ${proposalId}`);
    if (proposal.status !== 'pending') {
      return { outcome: 'already-decided', status: proposal.status, version: this.version };
    }
    this.decideProposal(proposal, 'rejected', approverId, undefined, undefined, undefined, reason);
    return { outcome: 'rejected', status: 'rejected', version: this.version };
  }

  withdrawProposal(proposalId: string, actorId: string): ApproveResult {
    const proposal = this.proposals.get(proposalId);
    if (!proposal) throw new Error(`Proposal not found: ${proposalId}`);
    if (proposal.status !== 'pending') {
      return { outcome: 'already-decided', status: proposal.status, version: this.version };
    }
    this.decideProposal(proposal, 'withdrawn', actorId);
    return { outcome: 'withdrawn', status: 'withdrawn', version: this.version };
  }

  private decideProposal(
    proposal: Proposal,
    decision: 'approved' | 'rejected' | 'withdrawn' | 'expired' | 'stale',
    decidedBy: string,
    batch?: CommittedBatch,
    audit?: AuditRecord,
    mergedVersion?: number,
    reason?: string
  ): void {
    proposal.status = decision === 'approved' ? 'approved' : decision;
    proposal.decidedByHash = saltedHash(this.salt, decidedBy);
    proposal.decidedSeq = this.events.length;
    proposal.mergedVersion = mergedVersion;
    proposal.reason = reason;
    if (this.recordEvents) {
      this.events.push({
        type: 'proposal-decision',
        proposalId: proposal.proposalId,
        decision,
        decidedBy,
        reason,
        batch,
        audit,
      });
    }
  }

  // ------------------------------------------------------- 事件日志 / 哈希

  /** 导出完整事件日志（含 v0 基线），用于持久化与服务重启恢复。 */
  exportEventLog(): EventLogDump {
    return {
      sheets: [...this.sheets],
      base: this.getBaseSnapshot(),
      events: this.events.map((e) => ({ ...e })),
    };
  }

  /** 从事件日志重放恢复主线与全部分支（确定性）。 */
  static restoreEventLog(dump: EventLogDump): CollabRoom {
    const room = new CollabRoom();
    const bySheet = new Map<string, Record<string, { value: string; formula: string | null }>>();
    for (const sheet of dump.sheets) bySheet.set(sheet.id, {});
    for (const [id, cell] of Object.entries(dump.base.cells)) {
      const idx = id.indexOf('!');
      const sheetId = id.slice(0, idx);
      const addr = id.slice(idx + 1);
      const cells = bySheet.get(sheetId) ?? {};
      cells[addr] = cell;
      bySheet.set(sheetId, cells);
    }
    room.loadSheets(
      dump.sheets.map((s) => ({ id: s.id, name: s.name, cells: bySheet.get(s.id) ?? {} }))
    );

    room.recordEvents = false;
    let maxBranchSeq = 0;
    dump.events.forEach((event, eventIndex) => {
      switch (event.type) {
        case 'batch':
          room.applyBatch(event.batch, event.audit);
          break;
        case 'branch-created': {
          const { info } = room.createBranch(event.name, event.baseVersion, event.branchId);
          // 重放时 events 为空，createdSeq 以事件索引恢复，保证确定性
          room.branches.get(info.branchId)!.info.createdSeq = eventIndex;
          const m = event.branchId.match(/^branch-(\d+)$/);
          if (m) maxBranchSeq = Math.max(maxBranchSeq, parseInt(m[1], 10));
          break;
        }
        case 'branch-batch':
          room.applyBranchBatch(event.branchId, event.batch, event.audit);
          break;
        case 'merge':
          // 原合并可能携带 resolutions，重放时按记录的批次直接落账，不重新预览
          room.commitMain(event.batch, event.audit);
          break;
        case 'region-protected': {
          room.regions.set(event.region.regionId, { ...event.region });
          const m = event.region.regionId.match(/^region-(\d+)$/);
          if (m) room.regionSeq = Math.max(room.regionSeq, parseInt(m[1], 10));
          break;
        }
        case 'proposal-created': {
          room.proposals.set(event.proposal.proposalId, { ...event.proposal });
          const m = event.proposal.proposalId.match(/^proposal-(\d+)$/);
          if (m) room.proposalSeq = Math.max(room.proposalSeq, parseInt(m[1], 10));
          break;
        }
        case 'proposal-decision': {
          const proposal = room.proposals.get(event.proposalId);
          if (proposal) {
            proposal.status = event.decision;
            proposal.decidedByHash = saltedHash(room.salt, event.decidedBy);
            proposal.decidedSeq = eventIndex;
            proposal.reason = event.reason;
            if (event.batch) {
              const { committed } = room.commitMain(event.batch, event.audit);
              proposal.mergedVersion = committed.version;
            } else if (event.decision === 'approved') {
              proposal.mergedVersion = room.currentVersion();
            }
          }
          break;
        }
      }
    });
    room.branchSeq = maxBranchSeq;
    room.recordEvents = true;
    room.events = dump.events.map((e) => ({ ...e }));
    return room;
  }

  /**
   * 状态哈希：主线版本/单元格 + 全部分支 + 审计记录的规范化摘要。
   * 不含墙钟字段（recordedAt），重放后可重现。
   */
  stateHash(): string {
    const canonical = {
      version: this.version,
      cells: [...this.cells.entries()].sort(([a], [b]) => (a < b ? -1 : 1)),
      audit: this.auditLog.map((r) => ({ ...r, recordedAt: 0 })),
      branches: [...this.branches.values()]
        .map((b) => ({
          name: b.info.name,
          baseVersion: b.info.baseVersion,
          version: b.info.version,
          cells: [...b.cells.entries()].sort(([x], [y]) => (x < y ? -1 : 1)),
          audit: b.auditLog.map((r) => ({ ...r, recordedAt: 0 })),
        }))
        .sort((a, b) => (a.name < b.name ? -1 : 1)),
      regions: [...this.regions.values()].sort((a, b) =>
        a.regionId < b.regionId ? -1 : 1
      ),
      proposals: [...this.proposals.values()].sort((a, b) =>
        a.proposalId < b.proposalId ? -1 : 1
      ),
    };
    return saltedHash('state', JSON.stringify(canonical));
  }

  private buildSnapshot(): Snapshot {
    const cells: Snapshot['cells'] = {};
    for (const [id, cell] of this.cells) {
      cells[id] = { ...cell };
    }
    const committedBatchIds: Record<string, number> = {};
    for (const [batchId, version] of this.batchVersions) {
      committedBatchIds[batchId] = version;
    }
    return { version: this.version, sheets: [...this.sheets], cells, committedBatchIds };
  }
}
