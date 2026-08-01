import { describe, expect, it } from 'vitest';
import { CollabRoom } from '../../../../server/src/collabRoom';
import { CollabSession } from '../collabSession';
import type {
  AuditPayload,
  CollabTransport,
  CommittedBatch,
  OpBatch,
  Snapshot,
} from '../collabSession';
import {
  BranchSession,
  diffEngines,
  mergeBranchIntoMain,
} from '../branchClient';
import type { BranchTransport } from '../branchClient';

class MockHub implements CollabTransport, BranchTransport {
  room = new CollabRoom();

  constructor() {
    this.room.loadSheets([
      { id: 's1', name: 'Sheet1', cells: { A1: { value: '1', formula: null } } },
      { id: 's2', name: 'Sheet2', cells: {} },
    ]);
  }

  // CollabTransport（主线）
  async fetchSnapshot(): Promise<Snapshot> {
    return this.room.getSnapshot();
  }
  async fetchBatchesSince(version: number): Promise<CommittedBatch[]> {
    return this.room.getBatchesSince(version);
  }
  async submitBatch(batch: OpBatch, audit?: AuditPayload) {
    return this.room.applyBatch(batch, audit);
  }

  // BranchTransport（分支）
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
}

const op = (addr: string, value: string, formula: string | null = null, sheetId = 's1') => ({
  sheetId,
  addr,
  value,
  formula,
});

async function makeMain(hub: MockHub, clientId = 'main-client') {
  const session = new CollabSession({ clientId, transport: hub });
  await session.connect();
  return session;
}

describe('场景分支（客户端端到端）', () => {
  it('分支隔离 + 独立版本序列 + 合并时按主线最新依赖图增量重算', async () => {
    const hub = new MockHub();
    const main = await makeMain(hub);

    // 主线 v1
    await main.localEdit([op('A1', '10')]);
    const branch = await BranchSession.fork(hub, {
      name: 'scenario',
      fromVersion: 1,
      clientId: 'branch-client',
    });
    expect(branch.engine.getDisplayValue('s1!A1')).toBe('10'); // 继承分叉点

    // 主线继续前进：v2 引入新公式 B1=A1*2
    await main.localEdit([op('B1', '', '=A1*2')]);
    expect(hub.room.currentVersion()).toBe(2);

    // 分支编辑：独立版本，不污染主线
    await branch.localEdit([op('A1', '99')]);
    await branch.localEdit([op('D1', 'branch-only')]);
    expect(branch.branchVersion).toBe(2);
    expect(hub.room.currentVersion()).toBe(2);
    expect(main.engine.getDisplayValue('s1!A1')).toBe('10');

    // 对比：输入/公式/值/受影响节点
    const diff = diffEngines(main.engine, branch.engine);
    const a1Input = diff.inputs.find((i) => i.node === 's1!A1')!;
    expect(a1Input.main!.value).toBe('10');
    expect(a1Input.branch!.value).toBe('99');
    const b1Value = diff.values.find((v) => v.node === 's1!B1')!;
    expect(b1Value.main).toBe('20'); // 主线：10*2（B1 公式是主线 v2 新增的）
    expect(b1Value.branch).toBe(''); // 分支从 v1 分叉，快照中没有 B1 公式
    expect(diff.affectedNodes).toContain('s1!B1');
    // B1 公式为 main-only 差异
    const b1Input = diff.inputs.find((i) => i.node === 's1!B1')!;
    expect(b1Input.main!.formula).toBe('=A1*2');
    expect(b1Input.branch).toBeNull();

    // 合并：A1=99 回到主线，B1 按主线最新依赖图增量重算
    const outcome = await mergeBranchIntoMain(main, branch, hub);
    expect(outcome.status).toBe('merged');
    expect(hub.room.currentVersion()).toBe(3);
    // 增量重算：合并批次触及 A1、D1，B1 随 A1 变化被波及
    expect(outcome.calcResult!.recalculated).toEqual(['s1!B1']);
    expect(main.engine.getDisplayValue('s1!B1')).toBe('198');
    expect(main.engine.getDisplayValue('s1!D1')).toBe('branch-only');
    // 分支不受影响
    expect(branch.branchVersion).toBe(2);
  });

  it('公式冲突：预览可定位，不静默覆盖；按 resolution 合并', async () => {
    const hub = new MockHub();
    const main = await makeMain(hub);

    await main.localEdit([op('A1', '5'), op('B1', '', '=A1+1')]); // v1
    const branch = await BranchSession.fork(hub, {
      name: 'conflict-br',
      fromVersion: 1,
      clientId: 'bc',
    });

    await main.localEdit([op('B1', '', '=A1*2')]); // 主线 v2 改公式
    await branch.localEdit([op('B1', '', '=A1+100')]); // 分支也改

    // 未解决：冲突可定位，主线未被覆盖
    const conflict = await mergeBranchIntoMain(main, branch, hub);
    expect(conflict.status).toBe('conflict');
    expect(conflict.conflicts).toHaveLength(1);
    expect(conflict.conflicts![0].node).toBe('s1!B1');
    expect(conflict.conflicts![0].base!.formula).toBe('=A1+1');
    expect(conflict.conflicts![0].main!.formula).toBe('=A1*2');
    expect(conflict.conflicts![0].branch!.formula).toBe('=A1+100');
    expect(hub.room.currentVersion()).toBe(2);
    expect(main.engine.getDisplayValue('s1!B1')).toBe('10');

    // 按分支解决：合并后主线公式与值更新
    const resolved = await mergeBranchIntoMain(main, branch, hub, {
      resolutions: { 's1!B1': 'branch' },
    });
    expect(resolved.status).toBe('merged');
    expect(hub.room.getSnapshot().cells['s1!B1'].formula).toBe('=A1+100');
    expect(main.engine.getDisplayValue('s1!B1')).toBe('105');
  });

  it('跨表依赖：分支改 s2，主线合并后跨表公式增量重算', async () => {
    const hub = new MockHub();
    const main = await makeMain(hub);

    await main.localEdit([op('A1', '1'), op('A1', '7', null, 's2')]); // v1：基线含 s2!A1
    const branch = await BranchSession.fork(hub, {
      name: 'xsheet',
      fromVersion: 1,
      clientId: 'bc',
    });

    // 主线新增跨表公式（分支创建之后）
    await main.localEdit([op('C1', '', '=Sheet2!A1+1')]); // v2
    expect(main.engine.getDisplayValue('s1!C1')).toBe('8');

    // 分支在其继承的快照上修改 s2!A1（主线未动 → 自动合并）
    await branch.localEdit([op('A1', '100', null, 's2')]);

    const outcome = await mergeBranchIntoMain(main, branch, hub);
    expect(outcome.status).toBe('merged');
    // C1 引用 s2!A1 → 被增量波及
    expect(outcome.calcResult!.recalculated).toEqual(['s1!C1']);
    expect(main.engine.getDisplayValue('s1!C1')).toBe('101');
    // 服务端主线单元格已更新
    expect(hub.room.getSnapshot().cells['s2!A1'].value).toBe('100');
  });

  it('重复合并：不产生第二个主线版本与审计记录', async () => {
    const hub = new MockHub();
    const main = await makeMain(hub);

    await main.localEdit([op('A1', '10')]); // v1
    const branch = await BranchSession.fork(hub, {
      name: 'dup',
      fromVersion: 1,
      clientId: 'bc',
    });
    await branch.localEdit([op('B1', 'x')]);

    const auditBefore = hub.room.auditSize();
    const first = await mergeBranchIntoMain(main, branch, hub);
    expect(first.status).toBe('merged');
    expect(first.version).toBe(2);
    expect(hub.room.auditSize()).toBe(auditBefore + 1);

    // 第二次合并：预览 noop（分支与主线已无差异）→ 不提交
    const second = await mergeBranchIntoMain(main, branch, hub);
    expect(second.status).toBe('noop');
    expect(hub.room.currentVersion()).toBe(2);
    expect(hub.room.auditSize()).toBe(auditBefore + 1);

    // 服务端层面同一 mergeBatchId 重试：去重
    const retry = hub.room.mergeBranch(branch.info.branchId, {
      mergeBatchId: `merge:${branch.info.branchId}:1->1`,
    });
    expect(retry.duplicate).toBe(true);
    expect(hub.room.currentVersion()).toBe(2);
  });
});
