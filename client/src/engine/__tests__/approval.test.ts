import { describe, expect, it } from 'vitest';
import { CollabRoom } from '../../../../server/src/collabRoom';
import { CalcEngine } from '../engine';
import { CollabSession } from '../collabSession';
import type {
  AuditPayload,
  CollabTransport,
  CommittedBatch,
  OpBatch,
  Snapshot,
} from '../collabSession';
import { BranchSession } from '../branchClient';
import type { BranchTransport } from '../branchClient';
import { buildProposalImpact, approveProposal } from '../proposalClient';

class MockHub implements CollabTransport, BranchTransport {
  room = new CollabRoom();

  constructor() {
    this.room.loadSheets([
      { id: 's1', name: 'Sheet1', cells: { A1: { value: '1', formula: null } } },
      { id: 's2', name: 'Sheet2', cells: {} },
    ]);
  }

  async fetchSnapshot(): Promise<Snapshot> {
    return this.room.getSnapshot();
  }
  async fetchBatchesSince(version: number): Promise<CommittedBatch[]> {
    return this.room.getBatchesSince(version);
  }
  async submitBatch(batch: OpBatch, audit?: AuditPayload) {
    return this.room.applyBatch(batch, audit);
  }
  async createBranch(name: string, fromVersion: number) {
    return this.room.createBranch(name, fromVersion);
  }
  async submitBranchBatch(branchId: string, batch: OpBatch, audit?: AuditPayload) {
    return this.room.applyBranchBatch(branchId, batch, audit);
  }
  async fetchBranchSnapshot(branchId: string): Promise<Snapshot> {
    return this.room.branchSnapshot(branchId);
  }
  async previewMerge(branchId: string, resolutions?: Record<string, 'branch' | 'main'>) {
    return this.room.previewMerge(branchId, resolutions ?? {});
  }
  async mergeBranch(
    branchId: string,
    req: { mergeBatchId: string; resolutions?: Record<string, 'branch' | 'main'>; audit?: AuditPayload }
  ) {
    return this.room.mergeBranch(branchId, req);
  }
  async approveProposal(proposalId: string, approverId: string, audit?: AuditPayload) {
    return this.room.approveProposal(proposalId, approverId, audit);
  }
}

const op = (addr: string, value: string, formula: string | null = null, sheetId = 's1') => ({
  sheetId,
  addr,
  value,
  formula,
});

async function makeSession(hub: MockHub, clientId: string, engine?: CalcEngine) {
  const session = new CollabSession({ clientId, transport: hub, engine });
  await session.connect();
  return session;
}

const toAudit = (impact: ReturnType<typeof buildProposalImpact>): AuditPayload => ({
  affectedNodes: impact.affectedNodes,
  recomputeOrder: impact.recomputeOrder,
  valueChanges: impact.valueChanges,
  evalContext: impact.evalContext,
  cycles: impact.cycles,
});

describe('关键公式审批（客户端端到端）', () => {
  it('影响预览：依赖影响、循环建立与解除、重算结果', async () => {
    const hub = new MockHub();
    const main = await makeSession(hub, 'main');

    await main.localEdit([op('A1', '10'), op('D1', '', '=A1+1')]); // v1
    hub.room.protectRegion({ sheetId: 's1' });

    // 提案 1：修改 A1 并引入循环（L1<->L2）
    const br1 = await BranchSession.fork(hub, { name: 'b1', fromVersion: 1, clientId: 'p' });
    await br1.localEdit([op('A1', '100'), op('L1', '', '=L2+1'), op('L2', '', '=L1+1')]);
    const snapshot = await hub.fetchSnapshot();
    const impact1 = buildProposalImpact(snapshot, [
      op('A1', '100'),
      op('L1', '', '=L2+1'),
      op('L2', '', '=L1+1'),
    ]);
    // 依赖影响：A1 的下游 D1 被波及
    expect(impact1.affectedNodes).toContain('s1!D1');
    expect(impact1.recomputeOrder).toContain('s1!D1');
    const d1 = impact1.valueChanges.find((c) => c.node === 's1!D1')!;
    expect(d1.before.value).toBe('11');
    expect(d1.after).toEqual({ value: '101', error: null }); // D1 依赖常量 A1，不在环上
    // 循环变化：L1/L2 为新增循环节点
    expect(impact1.newCycleNodes.sort()).toEqual(['s1!L1', 's1!L2']);
    expect(impact1.cycles).toHaveLength(1);
    expect(impact1.resolvedCycleNodes).toEqual([]);

    const proposal = hub.room.createProposal({
      title: 'A1改100+循环',
      branchId: br1.info.branchId,
      proposerId: 'p',
      impact: impact1,
    });
    const result = await approveProposal(main, hub, proposal.proposalId, 'approver-1', toAudit(impact1));
    expect(result.outcome).toBe('approved');
    expect(main.engine.getDisplayValue('s1!D1')).toBe('101');
    expect(main.engine.getError('s1!L1')).toBe('#CYCLE!');

    // 提案 2：解除循环（L2 改常量）
    const br2 = await BranchSession.fork(hub, { name: 'b2', fromVersion: 2, clientId: 'p' });
    await br2.localEdit([op('L2', '7')]);
    const snapshot2 = await hub.fetchSnapshot();
    const impact2 = buildProposalImpact(snapshot2, [op('L2', '7')]);
    expect(impact2.resolvedCycleNodes.sort()).toEqual(['s1!L1', 's1!L2']);
    expect(impact2.newCycleNodes).toEqual([]);

    const proposal2 = hub.room.createProposal({
      title: '解除循环',
      branchId: br2.info.branchId,
      proposerId: 'p',
      impact: impact2,
    });
    await approveProposal(main, hub, proposal2.proposalId, 'approver-1', toAudit(impact2));
    expect(main.engine.getError('s1!L1')).toBeNull();
    expect(main.engine.getDisplayValue('s1!L1')).toBe('8'); // L2+1
  });

  it('跨表公式提案：批准后主线跨表引用正确重算', async () => {
    const hub = new MockHub();
    const main = await makeSession(hub, 'main');

    await main.localEdit([op('A1', '5', null, 's2'), op('C1', '', '=Sheet2!A1*2')]); // v1
    hub.room.protectRegion({ sheetId: 's2' }); // 保护 s2 整表

    const br = await BranchSession.fork(hub, { name: 'xs', fromVersion: 1, clientId: 'p' });
    await br.localEdit([op('A1', '50', null, 's2')]);

    const impact = buildProposalImpact(await hub.fetchSnapshot(), [op('A1', '50', null, 's2')]);
    expect(impact.affectedNodes).toEqual(['s1!C1']);

    const proposal = hub.room.createProposal({
      title: 's2!A1 改 50',
      branchId: br.info.branchId,
      proposerId: 'p',
      impact,
    });
    // 审批记录：跨表节点以稳定 sheetId 定位
    expect(proposal.changeset[0].node).toBe('s2!A1');

    const result = await approveProposal(main, hub, proposal.proposalId, 'appr', toAudit(impact));
    expect(result.outcome).toBe('approved');
    expect(main.engine.getDisplayValue('s1!C1')).toBe('100');
  });

  it('两个审批者并发：只有有效批准产生新版本，所有客户端结果一致', async () => {
    const hub = new MockHub();
    const main1 = await makeSession(hub, 'main-1');
    const main2 = await makeSession(hub, 'main-2');

    await main1.localEdit([op('A1', '10')]); // v1
    await main2.resyncNow();
    hub.room.protectRegion({ sheetId: 's1' });

    const br = await BranchSession.fork(hub, { name: 'cc', fromVersion: 1, clientId: 'p' });
    await br.localEdit([op('A1', '42')]);
    const proposal = hub.room.createProposal({
      title: 'A1=42',
      branchId: br.info.branchId,
      proposerId: 'p',
    });

    // 两个审批者（不同会话）并发批准同一提案
    const impact = buildProposalImpact(await hub.fetchSnapshot(), [op('A1', '42')]);
    const [r1, r2] = await Promise.all([
      approveProposal(main1, hub, proposal.proposalId, 'approver-A', toAudit(impact)),
      approveProposal(main2, hub, proposal.proposalId, 'approver-B', toAudit(impact)),
    ]);
    const outcomes = [r1.outcome, r2.outcome].sort();
    // 恰好一个有效批准，另一个为确定性 already-decided
    expect(outcomes).toEqual(['already-decided', 'approved']);
    expect(hub.room.currentVersion()).toBe(2); // 只产生一个新版本
    expect(hub.room.auditSize()).toBe(2);

    // 旧批准消息再次到达：仍无新版本
    const late = await approveProposal(main1, hub, proposal.proposalId, 'approver-A');
    expect(late.outcome).toBe('already-decided');
    expect(hub.room.currentVersion()).toBe(2);

    // 所有客户端同步后最终结果一致
    await main1.resyncNow();
    await main2.resyncNow();
    expect(main1.version).toBe(2);
    expect(main2.version).toBe(2);
    expect(main1.engine.snapshotValues()).toEqual(main2.engine.snapshotValues());
    expect(main1.engine.getDisplayValue('s1!A1')).toBe('42');
    expect(main2.engine.getDisplayValue('s1!A1')).toBe('42');
    expect(main1.engine.graphSummary()).toEqual(main2.engine.graphSummary());
  });

  it('提案期间主线变化：冲突提案不绕过主线检查，客户端保持原值', async () => {
    const hub = new MockHub();
    const main = await makeSession(hub, 'main');

    await main.localEdit([op('K1', '', '=A1+1')]); // v1
    hub.room.protectRegion({ sheetId: 's1' });

    const br = await BranchSession.fork(hub, { name: 'cf', fromVersion: 1, clientId: 'p' });
    await br.localEdit([op('K1', '', '=A1+100')]);
    const proposal = hub.room.createProposal({
      title: '改 K1 公式',
      branchId: br.info.branchId,
      proposerId: 'p',
    });

    // 主线在提案期间修改同一公式
    await main.localEdit([op('K1', '', '=A1*2')]); // v2

    const result = await approveProposal(main, hub, proposal.proposalId, 'appr');
    expect(result.outcome).toBe('conflict');
    expect(hub.room.getProposal(proposal.proposalId).status).toBe('pending');
    expect(hub.room.currentVersion()).toBe(2); // 无新版本
    expect(main.engine.getDisplayValue('s1!K1')).toBe('2'); // 未被提案覆盖
  });
});
