import { describe, expect, it } from 'vitest';
import { CollabRoom } from '../../../../server/src/collabRoom';
import { CollabSession } from '../collabSession';
import type { CollabTransport, CommittedBatch, OpBatch, Snapshot } from '../collabSession';

/** 内存传输层：直接对接权威 CollabRoom，可脚本化广播投递/丢弃/重排 */
class MockHub implements CollabTransport {
  room = new CollabRoom();
  failNextSubmit = false;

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

  async submitBatch(batch: OpBatch) {
    if (this.failNextSubmit) {
      this.failNextSubmit = false;
      throw new Error('network down');
    }
    return this.room.applyBatch(batch);
  }
}

const op = (addr: string, value: string, formula: string | null = null, sheetId = 's1') => ({
  sheetId,
  addr,
  value,
  formula,
});

async function makeSession(hub: MockHub, clientId: string): Promise<CollabSession> {
  const session = new CollabSession({ clientId, transport: hub });
  await session.connect();
  return session;
}

describe('协作版本协议', () => {
  it('批量操作具有原子版本，calculationVersion 单调递增', async () => {
    const hub = new MockHub();
    const a = await makeSession(hub, 'A');

    await a.localEdit([op('A1', '10'), op('B1', '20'), op('C1', '30')]);
    expect(a.version).toBe(1);

    await a.localEdit([op('D1', '40')]);
    expect(a.version).toBe(2);
    expect(hub.room.currentVersion()).toBe(2);

    // 一个批次的三条 op 共享同一个版本
    const batches = hub.room.getBatchesSince(0);
    expect(batches[0].version).toBe(1);
    expect(batches[0].ops).toHaveLength(3);
  });

  it('同一批次重复到达：不重复计算、不分配新版本', async () => {
    const hub = new MockHub();
    const a = await makeSession(hub, 'A');

    await a.localEdit([op('A1', '10'), op('F1', '', '=A1*2')]);
    const committed = hub.room.getBatchesSince(0)[0];

    // 服务端层面：重复 batchId 去重
    const again = hub.room.applyBatch(committed);
    expect(again.duplicate).toBe(true);
    expect(hub.room.currentVersion()).toBe(1);

    // 客户端层面：重复广播不重复计算、值不回落
    const dup = await a.handleBroadcast(committed);
    expect(dup.applied).toBe(false);
    expect(dup.calcResult).toBeUndefined();
    expect(a.version).toBe(1);
    expect(a.engine.getDisplayValue('s1!F1')).toBe('20');
  });

  it('旧广播晚到：被丢弃，值不回落', async () => {
    const hub = new MockHub();
    const a = await makeSession(hub, 'A');
    const b = await makeSession(hub, 'B');

    await a.localEdit([op('A1', '100')]); // v1
    await b.localEdit([op('A1', '200')]); // v2，服务端决定 B 胜
    const [v1, v2] = hub.room.getBatchesSince(0);

    // A 先收到 v2，再收到晚到的 v1
    await a.handleBroadcast(v2);
    const stale = await a.handleBroadcast(v1);
    expect(stale.applied).toBe(false);
    expect(stale.reason).toBe('stale');
    expect(a.engine.getDisplayValue('s1!A1')).toBe('200');
    expect(a.version).toBe(2);
  });

  it('两客户端基于同一旧版本编辑同一单元格：服务端版本决定胜者且双方收敛', async () => {
    const hub = new MockHub();
    const a = await makeSession(hub, 'A');
    const b = await makeSession(hub, 'B');

    // 双方均基于 v0 同时编辑 s1!A1
    await a.localEdit([op('A1', 'A-wins?')]); // v1
    await b.localEdit([op('A1', 'B-wins')]); // v2 —— 服务端提交顺序决定 B 胜
    const [v1, v2] = hub.room.getBatchesSince(0);
    expect(v1.baseVersion).toBe(0);
    expect(v2.baseVersion).toBe(0);

    // A 收到 B 的批次：覆盖本地乐观值
    await a.handleBroadcast(v2);
    // B 收到晚到的 A 批次：丢弃
    await b.handleBroadcast(v1);

    expect(a.engine.getDisplayValue('s1!A1')).toBe('B-wins');
    expect(b.engine.getDisplayValue('s1!A1')).toBe('B-wins');
    expect(a.version).toBe(2);
    expect(b.version).toBe(2);
  });

  it('两客户端编辑不同单元格：操作合并，双方收敛', async () => {
    const hub = new MockHub();
    const a = await makeSession(hub, 'A');
    const b = await makeSession(hub, 'B');

    await a.localEdit([op('A1', '10'), op('SUM1', '', '=A1+B1')]); // v1
    await b.localEdit([op('B1', '5')]); // v2
    const [v1, v2] = hub.room.getBatchesSince(0);

    await a.handleBroadcast(v2);
    await b.handleBroadcast(v1);

    // 合并结果：A 的 A1 与 B 的 B1 都在；公式在两侧一致收敛
    expect(a.engine.getDisplayValue('s1!A1')).toBe('10');
    expect(a.engine.getDisplayValue('s1!B1')).toBe('5');
    expect(a.engine.getDisplayValue('s1!SUM1')).toBe('15');
    expect(b.engine.getDisplayValue('s1!SUM1')).toBe('15');
    expect(a.version).toBe(b.version);
  });

  it('版本空洞：自动按提交顺序补齐缺失批次', async () => {
    const hub = new MockHub();
    const a = await makeSession(hub, 'A');
    const b = await makeSession(hub, 'B');

    await b.localEdit([op('X1', '1')]); // v1
    await b.localEdit([op('X2', '', '=X1+1')]); // v2
    const [, v2] = hub.room.getBatchesSince(0);

    // A 只收到 v2（v1 丢失）：触发补齐
    const result = await a.handleBroadcast(v2);
    expect(result.reason).toBe('resynced');
    expect(a.version).toBe(2);
    // 依赖图与提交顺序一致：X2 基于补齐后的 X1 计算
    expect(a.engine.getDisplayValue('s1!X1')).toBe('1');
    expect(a.engine.getDisplayValue('s1!X2')).toBe('2');
  });

  it('断线重连：快照重建依赖图，只重放未确认的本地操作', async () => {
    const hub = new MockHub();
    const a = await makeSession(hub, 'A');
    const b = await makeSession(hub, 'B');

    // A 的第一次编辑已提交（v1）
    await a.localEdit([op('A1', '10'), op('D1', '', '=A1*3')]);

    // A 断线期间的本地编辑未能提交（留在 pending）
    hub.failNextSubmit = true;
    await expect(a.localEdit([op('E1', 'offline')])).rejects.toThrow('network down');
    expect(a.pendingCount).toBe(1);

    // B 在 A 断线期间提交了 v2
    await b.localEdit([op('A1', '99')]);

    // A 重连：先快照重建（含 B 的 v2），再重放 pending
    const { version, replayed } = await a.reconnect();
    expect(replayed).toHaveLength(1);
    expect(version).toBe(3);

    // B 的覆盖生效（A1=99），D1 基于重建后的依赖图正确重算
    expect(a.engine.getDisplayValue('s1!A1')).toBe('99');
    expect(a.engine.getDisplayValue('s1!D1')).toBe('297');
    // 重放的本地操作生效
    expect(a.engine.getDisplayValue('s1!E1')).toBe('offline');
    expect(a.pendingCount).toBe(0);
  });

  it('断线重连：快照已包含的批次不重放', async () => {
    const hub = new MockHub();
    const a = await makeSession(hub, 'A');

    await a.localEdit([op('A1', '10')]); // v1，已提交
    // 手工塞入一个“其实已经提交”的 pending（模拟 ack 丢失）
    hub.failNextSubmit = false;
    const committed = hub.room.getBatchesSince(0)[0];
    // 模拟：客户端没收到回声就断线，pending 里仍挂着该批次
    (a as any).pending.set(committed.batchId, committed);

    const { replayed } = await a.reconnect();
    expect(replayed).toHaveLength(0); // 快照 committedBatchIds 命中，不重放
    expect(a.engine.getDisplayValue('s1!A1')).toBe('10');
    expect(hub.room.currentVersion()).toBe(1); // 没有产生新版本
  });
});
