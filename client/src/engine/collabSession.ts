/**
 * 协作会话（客户端侧，纯 TypeScript，不依赖 React / 具体网络实现）。
 *
 * 版本协议：
 * - 服务端为每个批次分配单调递增的 calculationVersion，同批操作共享一个原子版本；
 * - 只应用比本地版本新的广播；旧广播晚到 / 同批重复到达直接丢弃；
 * - 版本出现空洞时先拉取缺失批次补齐，保证依赖图与提交顺序一致；
 * - 断线重连：先用服务器快照重建依赖图，再只重放尚未确认的本地操作。
 */

import { CalcEngine } from './engine';
import type { ApplyResult, CellEdit, SheetInput, ValueChange, CycleInfo } from './engine';
import { parseNodeId } from './refs';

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

/** 提交批次时附带的实际计算轨迹（由本地增量引擎产出） */
export interface AuditPayload {
  affectedNodes: string[];
  recomputeOrder: string[];
  valueChanges: ValueChange[];
  evalContext: { now: number };
  cycles: CycleInfo[];
}

function toAuditPayload(result: ApplyResult): AuditPayload {
  return {
    affectedNodes: result.affected,
    recomputeOrder: result.recalculated,
    valueChanges: result.valueChanges,
    evalContext: result.evalContext,
    cycles: result.cycles,
  };
}

export { toAuditPayload };

export interface Snapshot {
  version: number;
  sheets: { id: string; name: string }[];
  cells: Record<string, { value: string; formula: string | null }>;
  committedBatchIds: Record<string, number>;
}

export interface CollabTransport {
  fetchSnapshot(): Promise<Snapshot>;
  fetchBatchesSince(version: number): Promise<CommittedBatch[]>;
  submitBatch(
    batch: OpBatch,
    audit?: AuditPayload
  ): Promise<{ version: number; duplicate: boolean; noop: boolean; batch: CommittedBatch }>;
}

export type RemoteApplyReason = 'applied' | 'own-ack' | 'stale' | 'duplicate' | 'resynced';

export interface RemoteApplyResult {
  applied: boolean;
  reason: RemoteApplyReason;
  calcResult?: ApplyResult;
}

export function snapshotToSheets(snapshot: Snapshot): SheetInput[] {
  const bySheet = new Map<string, Record<string, { value: string; formula: string | null }>>();
  for (const sheet of snapshot.sheets) bySheet.set(sheet.id, {});
  for (const [id, cell] of Object.entries(snapshot.cells)) {
    const { sheetId, addr } = parseNodeId(id);
    let cells = bySheet.get(sheetId);
    if (!cells) {
      cells = {};
      bySheet.set(sheetId, cells);
    }
    cells[addr] = cell;
  }
  return [...bySheet.entries()].map(([id, cells]) => {
    const meta = snapshot.sheets.find((s) => s.id === id);
    return { id, name: meta?.name ?? id, cells };
  });
}

export class CollabSession {
  readonly engine: CalcEngine;
  readonly clientId: string;

  private transport: CollabTransport;
  private localVersion = 0;
  private pending = new Map<string, OpBatch>();
  private seq = 0;
  // batchId 使用不含 clientId 的随机会话标签，避免审计记录泄露协作者身份
  private readonly sessionTag = Math.random().toString(36).slice(2, 12);

  constructor(opts: { clientId: string; transport: CollabTransport; engine?: CalcEngine }) {
    this.clientId = opts.clientId;
    this.transport = opts.transport;
    this.engine = opts.engine ?? new CalcEngine();
  }

  get version(): number {
    return this.localVersion;
  }

  get pendingCount(): number {
    return this.pending.size;
  }

  /** 初始连接：快照重建依赖图。 */
  async connect(): Promise<void> {
    const snapshot = await this.transport.fetchSnapshot();
    this.engine.loadSheets(snapshotToSheets(snapshot));
    this.localVersion = snapshot.version;
    this.pending.clear();
  }

  /**
   * 本地编辑：先乐观应用到本地引擎（增量重算），
   * 再作为一个原子批次提交服务端分配版本。
   */
  async localEdit(ops: CellOp[]): Promise<ApplyResult> {
    const calcResult = this.engine.applyEdits(ops as CellEdit[]);
    const batch: OpBatch = {
      batchId: `${this.sessionTag}-${++this.seq}`,
      clientId: this.clientId,
      baseVersion: this.localVersion,
      ops,
    };
    this.pending.set(batch.batchId, batch);
    const res = await this.transport.submitBatch(batch, toAuditPayload(calcResult));
    if (res.noop) {
      // 无变化编辑：服务端不分配版本、不写审计；本地版本保持不变
      this.pending.delete(batch.batchId);
      return calcResult;
    }
    await this.handleBroadcast(res.batch);
    return calcResult;
  }

  /**
   * 处理服务端广播。只应用比本地新的版本；
   * 旧版本/重复批次不回落值、不重复计算；版本空洞自动补齐。
   */
  async handleBroadcast(batch: CommittedBatch): Promise<RemoteApplyResult> {
    if (batch.version <= this.localVersion) {
      const isOwn = this.pending.delete(batch.batchId);
      return {
        applied: false,
        reason: isOwn ? 'own-ack' : batch.version === this.localVersion ? 'duplicate' : 'stale',
      };
    }

    if (batch.version > this.localVersion + 1) {
      // 版本空洞：先按提交顺序补齐缺失批次，保证依赖图与最终提交顺序一致。
      // 注意：缺失区间内的自身批次也必须重放——更早的他人批次可能覆盖了本地乐观值，
      // 引擎对相同值/公式会做 noop 去重，因此不会重复计算。
      const missing = await this.transport.fetchBatchesSince(this.localVersion);
      let calcResult: ApplyResult | undefined;
      for (const b of missing) {
        if (b.version <= this.localVersion) continue;
        this.pending.delete(b.batchId);
        calcResult = this.engine.applyEdits(b.ops as CellEdit[]);
        this.localVersion = b.version;
      }
      return { applied: true, reason: 'resynced', calcResult };
    }

    if (this.pending.delete(batch.batchId)) {
      // 自己的批次回声：本地已乐观应用，只确认版本
      this.localVersion = batch.version;
      return { applied: false, reason: 'own-ack' };
    }

    const calcResult = this.engine.applyEdits(batch.ops as CellEdit[]);
    this.localVersion = batch.version;
    return { applied: true, reason: 'applied', calcResult };
  }

  /** 轮询驱动的一次性补齐。 */
  async resyncNow(): Promise<void> {
    const batches = await this.transport.fetchBatchesSince(this.localVersion);
    for (const batch of batches) await this.handleBroadcast(batch);
  }

  /**
   * 断线重连：先用服务器快照重建依赖图，
   * 再只重放快照中尚未确认的本地操作（服务端按 batchId 去重）。
   */
  async reconnect(): Promise<{ version: number; replayed: string[] }> {
    const snapshot = await this.transport.fetchSnapshot();
    this.engine.loadSheets(snapshotToSheets(snapshot));
    this.localVersion = snapshot.version;

    const replayed: string[] = [];
    for (const [batchId, batch] of [...this.pending.entries()]) {
      if (snapshot.committedBatchIds[batchId] !== undefined) {
        // 已包含在快照中，无需重放
        this.pending.delete(batchId);
        continue;
      }
      // 本地重放保持编辑可见，随后提交；服务端若已收到会按 batchId 去重
      const replayResult = this.engine.applyEdits(batch.ops as CellEdit[]);
      const res = await this.transport.submitBatch(batch, toAuditPayload(replayResult));
      this.pending.delete(batchId);
      if (!res.noop) {
        await this.handleBroadcast(res.batch);
      }
      replayed.push(batchId);
    }
    return { version: this.localVersion, replayed };
  }
}
