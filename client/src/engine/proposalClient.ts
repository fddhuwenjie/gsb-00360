/**
 * 关键公式审批（客户端侧，纯 TypeScript）。
 *
 * - buildProposalImpact：在主线快照的独立引擎上预演提案变更，
 *   产出依赖影响（受影响节点/重算顺序/前后摘要）、循环变化
 *   （新增/解除的循环节点）与重算结果，随提案一并提交落账；
 * - approveProposal：批准后在主线会话上对齐版本（只有有效批准
 *   才产生新 calculationVersion）。
 */

import { CalcEngine } from './engine';
import type { ApplyResult, CellEdit, CycleInfo } from './engine';
import { snapshotToSheets } from './collabSession';
import type { CellOp, CommittedBatch, Snapshot } from './collabSession';
import type { CollabSession } from './collabSession';
import type { NodeId } from './refs';

const CYCLE_ERROR = '#CYCLE!';

export interface ProposalImpact {
  affectedNodes: string[];
  recomputeOrder: string[];
  valueChanges: ApplyResult['valueChanges'];
  evalContext: { now: number };
  cycles: CycleInfo[];
  /** 相对当前主线：提案将引入的循环节点 */
  newCycleNodes: NodeId[];
  /** 相对当前主线：提案将解除的循环节点 */
  resolvedCycleNodes: NodeId[];
}

/** 在主线快照的独立引擎上预演提案（只读，不影响在线会话）。 */
export function buildProposalImpact(mainSnapshot: Snapshot, ops: CellOp[]): ProposalImpact {
  const engine = new CalcEngine();
  engine.loadSheets(snapshotToSheets(mainSnapshot));

  const cycleNodesBefore = new Set(
    Object.entries(engine.snapshotErrors())
      .filter(([, e]) => e === CYCLE_ERROR)
      .map(([n]) => n)
  );

  const result: ApplyResult = engine.applyEdits(ops as CellEdit[]);

  const cycleNodesAfter = new Set(
    Object.entries(engine.snapshotErrors())
      .filter(([, e]) => e === CYCLE_ERROR)
      .map(([n]) => n)
  );

  return {
    affectedNodes: result.affected,
    recomputeOrder: result.recalculated,
    valueChanges: result.valueChanges,
    evalContext: result.evalContext,
    cycles: result.cycles,
    newCycleNodes: [...cycleNodesAfter].filter((n) => !cycleNodesBefore.has(n)).sort(),
    resolvedCycleNodes: [...cycleNodesBefore].filter((n) => !cycleNodesAfter.has(n)).sort(),
  };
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
  status: string;
  version: number;
  conflicts?: unknown[];
  batch?: CommittedBatch;
}

export interface ApprovalTransport {
  approveProposal(
    proposalId: string,
    approverId: string,
    audit?: unknown
  ): Promise<ApproveResult>;
}

/**
 * 批准提案并对齐主线会话。
 * 只有 outcome === 'approved' 才携带新批次（新 calculationVersion）；
 * 重复批准 / 过期 / 基准过旧 / 冲突都不改变主线。
 */
export async function approveProposal(
  mainSession: CollabSession,
  transport: ApprovalTransport,
  proposalId: string,
  approverId: string,
  audit?: unknown
): Promise<ApproveResult> {
  const result = await transport.approveProposal(proposalId, approverId, audit);
  if (result.outcome === 'approved' && result.batch) {
    await mainSession.handleBroadcast(result.batch);
  }
  return result;
}
