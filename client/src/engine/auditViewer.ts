/**
 * 审计历史视图（只读）。
 *
 * 从 v0 初始快照出发，按版本重放审计记录中的原子编辑批次，
 * 重建任意版本时刻的工作簿计算结果（值 / 错误 / 完整循环路径 / 依赖图摘要）。
 *
 * 只读保证：
 * - 使用独立的 CalcEngine 实例，不触碰当前会话引擎与服务端版本；
 * - 每个版本的重放都注入该版本记录的统一求值上下文（evalContext.now），
 *   NOW/TODAY 等易变函数在历史视图中只求出当时记录的值，绝不触发新的求值。
 */

import { CalcEngine } from './engine';
import type { CycleInfo } from './engine';
import type { AuditPayload } from './collabSession';
import { snapshotToSheets } from './collabSession';
import type { Snapshot } from './collabSession';
import type { NodeId } from './refs';

export interface AuditRecordView extends AuditPayload {
  version: number;
  batchId: string;
  actorHash: string;
  baseVersion: number;
  ops: { sheetId: string; addr: string; value: string; formula: string | null }[];
  recordedAt: number;
}

export interface AuditQueryTransport {
  /** v0 初始快照 */
  fetchBaseSnapshot(): Promise<Snapshot>;
  /** [fromVersion, toVersion] 区间内的审计记录（升序） */
  fetchAuditRange(fromVersion: number, toVersion: number): Promise<AuditRecordView[]>;
}

export interface VersionView {
  version: number;
  /** 该版本时刻全部单元格的显示值（sheetId!addr 键） */
  values: Record<NodeId, string>;
  /** 该版本时刻处于错误状态的节点 */
  errors: Record<NodeId, string>;
  /** 该版本时刻仍然存在的完整循环路径 */
  cycles: CycleInfo[];
  /** 该版本时刻的依赖图摘要（稳定排序的边列表） */
  graphSummary: string[];
  /** 重放所消耗的审计记录数 */
  replayedRecords: number;
}

const CYCLE_ERROR = '#CYCLE!';

/**
 * 构建指定版本的只读历史视图。
 * 从初始快照按版本顺序重放，每个批次使用其记录的 evalContext.now。
 */
export async function buildVersionView(
  transport: AuditQueryTransport,
  version: number
): Promise<VersionView> {
  if (version < 0) throw new Error(`Invalid version: ${version}`);

  const base = await transport.fetchBaseSnapshot();
  const engine = new CalcEngine({ now: () => 0 });
  engine.loadSheets(snapshotToSheets(base), { now: 0 });

  const records = await transport.fetchAuditRange(1, version);
  const cyclePaths: CycleInfo[] = [];
  for (const record of records) {
    // 冻结上下文：历史批次用当时记录的时间戳求值，不触发新的易变函数求值
    const result = engine.applyEdits(record.ops, { now: record.evalContext.now });
    for (const cycle of result.cycles) cyclePaths.push(cycle);
  }

  const errors = engine.snapshotErrors();
  // 只保留在该版本时刻仍处于循环状态的路径（节点当前错误均为 #CYCLE!）
  const activeCycles = cyclePaths.filter((c) =>
    c.path.slice(0, -1).every((node) => errors[node] === CYCLE_ERROR)
  );

  return {
    version,
    values: engine.snapshotValues(),
    errors,
    cycles: dedupeCycles(activeCycles),
    graphSummary: engine.graphSummary(),
    replayedRecords: records.length,
  };
}

function dedupeCycles(cycles: CycleInfo[]): CycleInfo[] {
  const seen = new Set<string>();
  const out: CycleInfo[] = [];
  for (const c of cycles) {
    const key = [...new Set(c.path)].sort().join('|');
    if (!seen.has(key)) {
      seen.add(key);
      out.push(c);
    }
  }
  return out;
}
