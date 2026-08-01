/**
 * 场景分支客户端（纯 TypeScript）。
 *
 * - BranchSession：在分支快照上独立编辑，分支内单调版本，与主线互不污染；
 * - diffEngines：对比分支与主线的输入、公式、值、错误、依赖边与受影响节点；
 * - mergeBranchIntoMain：预览（绑定共同基准版本，冲突可定位、拒绝静默覆盖）
 *   → 在主线引擎上按最新依赖图增量重算 → 作为一个原子批次提交。
 *   mergeBatchId 确定性生成，重复合并由服务端去重，不产生新版本。
 */

import { CalcEngine } from './engine';
import type { ApplyResult, CellEdit } from './engine';
import type { AuditPayload, CommittedBatch, OpBatch, CellOp, Snapshot } from './collabSession';
import { snapshotToSheets, toAuditPayload } from './collabSession';
import type { CollabSession } from './collabSession';
import type { NodeId } from './refs';

// ---------------------------------------------------------------------------
// 传输层协议（与服务端分支端点对应）
// ---------------------------------------------------------------------------

export interface BranchInfo {
  branchId: string;
  name: string;
  baseVersion: number;
  version: number;
  createdSeq: number;
}

export interface CellDiffEntry {
  node: string;
  base: { value: string; formula: string | null } | null;
  branch: { value: string; formula: string | null } | null;
  main: { value: string; formula: string | null } | null;
  status: 'branch-only' | 'main-only' | 'both-same' | 'conflict';
}

export interface MergePreview {
  status: 'ok' | 'conflict' | 'noop';
  conflicts: CellDiffEntry[];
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

export interface BranchTransport {
  createBranch(
    name: string,
    fromVersion: number
  ): Promise<{ info: BranchInfo; snapshot: Snapshot }>;
  submitBranchBatch(
    branchId: string,
    batch: OpBatch,
    audit?: AuditPayload
  ): Promise<{ version: number; duplicate: boolean; noop: boolean; batch: CommittedBatch }>;
  fetchBranchSnapshot(branchId: string): Promise<Snapshot>;
  previewMerge(
    branchId: string,
    resolutions?: Record<string, 'branch' | 'main'>
  ): Promise<MergePreview>;
  mergeBranch(
    branchId: string,
    req: { mergeBatchId: string; resolutions?: Record<string, 'branch' | 'main'>; audit?: AuditPayload }
  ): Promise<MergeCommitResult>;
}

// ---------------------------------------------------------------------------
// BranchSession
// ---------------------------------------------------------------------------

export class BranchSession {
  readonly engine: CalcEngine;
  readonly info: BranchInfo;
  readonly clientId: string;

  private transport: BranchTransport;
  private version: number;
  private seq = 0;
  private readonly sessionTag = Math.random().toString(36).slice(2, 12);

  private constructor(
    transport: BranchTransport,
    clientId: string,
    info: BranchInfo,
    snapshot: Snapshot,
    engine?: CalcEngine
  ) {
    this.transport = transport;
    this.clientId = clientId;
    this.info = info;
    this.engine = engine ?? new CalcEngine();
    this.engine.loadSheets(snapshotToSheets(snapshot));
    this.version = snapshot.version;
  }

  /** 从主线任意已提交版本创建命名分支（继承该版本快照与公式依赖）。 */
  static async fork(
    transport: BranchTransport,
    opts: { name: string; fromVersion: number; clientId: string; engine?: CalcEngine }
  ): Promise<BranchSession> {
    const { info, snapshot } = await transport.createBranch(opts.name, opts.fromVersion);
    return new BranchSession(transport, opts.clientId, info, snapshot, opts.engine);
  }

  get branchVersion(): number {
    return this.version;
  }

  /** 分支内编辑：独立单调版本，noop/重复不产生新版本，不影响主线。 */
  async localEdit(ops: CellOp[]): Promise<ApplyResult> {
    const calcResult = this.engine.applyEdits(ops as CellEdit[]);
    const batch: OpBatch = {
      batchId: `${this.sessionTag}-${++this.seq}`,
      clientId: this.clientId,
      baseVersion: this.version,
      ops,
    };
    const res = await this.transport.submitBranchBatch(
      this.info.branchId,
      batch,
      toAuditPayload(calcResult)
    );
    if (res.noop || res.duplicate) return calcResult;
    this.version = res.version;
    return calcResult;
  }
}

// ---------------------------------------------------------------------------
// 分支 vs 主线对比（输入 / 公式 / 值 / 错误 / 依赖边 / 受影响节点）
// ---------------------------------------------------------------------------

export interface EngineDiff {
  /** 输入（常量值/公式原文）存在差异的节点 */
  inputs: {
    node: NodeId;
    main: { value: string; formula: string | null } | null;
    branch: { value: string; formula: string | null } | null;
  }[];
  /** 计算值存在差异的节点 */
  values: { node: NodeId; main: string; branch: string }[];
  /** 错误状态存在差异的节点 */
  errors: { node: NodeId; main: string | null; branch: string | null }[];
  /** 依赖边差异（稳定排序摘要的集合差） */
  graph: { onlyMain: string[]; onlyBranch: string[] };
  /** 受影响节点全集（值或错误存在差异的节点，排序） */
  affectedNodes: NodeId[];
}

export function diffEngines(main: CalcEngine, branch: CalcEngine): EngineDiff {
  const mainInputs = main.snapshotInputs();
  const branchInputs = branch.snapshotInputs();
  const mainValues = main.snapshotValues();
  const branchValues = branch.snapshotValues();
  const mainErrors = main.snapshotErrors();
  const branchErrors = branch.snapshotErrors();

  const nodes = new Set([...Object.keys(mainInputs), ...Object.keys(branchInputs)]);

  const inputs: EngineDiff['inputs'] = [];
  const values: EngineDiff['values'] = [];
  const errors: EngineDiff['errors'] = [];
  const affected = new Set<NodeId>();

  for (const node of nodes) {
    const mi = mainInputs[node] ?? null;
    const bi = branchInputs[node] ?? null;
    if ((mi?.value ?? '') !== (bi?.value ?? '') || (mi?.formula ?? null) !== (bi?.formula ?? null)) {
      inputs.push({ node, main: mi, branch: bi });
    }
    const mv = mainValues[node] ?? '';
    const bv = branchValues[node] ?? '';
    if (mv !== bv) {
      values.push({ node, main: mv, branch: bv });
      affected.add(node);
    }
    const me = mainErrors[node] ?? null;
    const be = branchErrors[node] ?? null;
    if (me !== be) {
      errors.push({ node, main: me, branch: be });
      affected.add(node);
    }
  }

  const mainEdges = new Set(main.graphSummary());
  const branchEdges = new Set(branch.graphSummary());
  const onlyMain = [...mainEdges].filter((e) => !branchEdges.has(e)).sort();
  const onlyBranch = [...branchEdges].filter((e) => !mainEdges.has(e)).sort();

  const byNode = <T extends { node: string }>(a: T, b: T) => (a.node < b.node ? -1 : 1);
  return {
    inputs: inputs.sort(byNode),
    values: values.sort(byNode),
    errors: errors.sort(byNode),
    graph: { onlyMain, onlyBranch },
    affectedNodes: [...affected].sort(),
  };
}

// ---------------------------------------------------------------------------
// 合并回主线
// ---------------------------------------------------------------------------

export interface MergeOutcome {
  status: 'merged' | 'conflict' | 'noop';
  version: number;
  duplicate?: boolean;
  conflicts?: CellDiffEntry[];
  /** 合并批次在主线引擎上的增量重算结果（按主线最新依赖图） */
  calcResult?: ApplyResult;
}

/**
 * 把分支变更作为一个原子批次合并回主线。
 * 1) 服务端预览（绑定共同基准版本）：不同单元格自动合并，同单元格分歧且无
 *    resolutions → 返回可定位冲突，不提交、不覆盖；
 * 2) 预览通过：先在主线会话引擎上按最新依赖图增量重算（附带审计轨迹），
 *    再以确定性 mergeBatchId 提交为单一 calculationVersion；
 * 3) 重复合并：预览为 noop 或服务端按 mergeBatchId 去重，不产生新版本。
 */
export async function mergeBranchIntoMain(
  mainSession: CollabSession,
  branch: BranchSession,
  transport: BranchTransport,
  opts?: { resolutions?: Record<string, 'branch' | 'main'>; mergeBatchId?: string }
): Promise<MergeOutcome> {
  const branchId = branch.info.branchId;
  const preview = await transport.previewMerge(branchId, opts?.resolutions ?? {});
  if (preview.status === 'conflict') {
    return { status: 'conflict', version: preview.mainVersion, conflicts: preview.conflicts };
  }
  if (preview.status === 'noop') {
    return { status: 'noop', version: preview.mainVersion };
  }

  // 主线引擎按最新依赖图增量重算（乐观应用 + 审计轨迹）
  const calcResult = mainSession.engine.applyEdits(preview.ops as CellEdit[]);
  const mergeBatchId =
    opts?.mergeBatchId ?? `merge:${branchId}:${preview.branchVersion}->${preview.mainVersion}`;

  const result = await transport.mergeBranch(branchId, {
    mergeBatchId,
    resolutions: opts?.resolutions ?? {},
    audit: toAuditPayload(calcResult),
  });

  if (result.status === 'merged' && result.batch && !result.duplicate) {
    // 服务端已提交：本地版本对齐（ops 已乐观应用，引擎对相同值 noop 去重）
    await mainSession.handleBroadcast(result.batch);
  }
  return {
    status: result.status,
    version: result.version,
    duplicate: result.duplicate,
    conflicts: result.conflicts,
    calcResult,
  };
}
