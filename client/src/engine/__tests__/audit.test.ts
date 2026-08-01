import { describe, expect, it } from 'vitest';
import { CollabRoom } from '../../../../server/src/collabRoom';
import { CalcEngine } from '../engine';
import { CollabSession } from '../collabSession';
import type {
  CollabTransport,
  CommittedBatch,
  OpBatch,
  Snapshot,
  AuditPayload,
} from '../collabSession';
import { buildVersionView } from '../auditViewer';
import type { AuditQueryTransport, AuditRecordView } from '../auditViewer';

class MockHub implements CollabTransport, AuditQueryTransport {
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
  async fetchBaseSnapshot(): Promise<Snapshot> {
    return this.room.getBaseSnapshot();
  }
  async fetchAuditRange(from: number, to: number): Promise<AuditRecordView[]> {
    return this.room.getAuditRange(from, to) as AuditRecordView[];
  }
}

const op = (addr: string, value: string, formula: string | null = null, sheetId = 's1') => ({
  sheetId,
  addr,
  value,
  formula,
});

async function makeSession(hub: MockHub, clientId: string, now: () => number) {
  const session = new CollabSession({
    clientId,
    transport: hub,
    engine: new CalcEngine({ now }),
  });
  await session.connect();
  return session;
}

describe('计算审计历史', () => {
  async function buildScenario() {
    const hub = new MockHub();
    let t = 1000;
    const now = () => t;
    const a = await makeSession(hub, 'client-A', now);
    const b = await makeSession(hub, 'client-B', now);

    // v1: A 的输入 + 公式
    t = 1000;
    await a.localEdit([op('A1', '10'), op('B1', '', '=A1*2')]);
    // v2: B 的跨表引用
    t = 2000;
    await b.localEdit([op('A1', '5', null, 's2'), op('C1', '', '=Sheet2!A1+1')]);
    // v3: A 的易变函数
    t = 3000;
    await a.localEdit([op('N1', '', '=NOW()'), op('N2', '', '=N1+1')]);
    // v4: B 制造跨节点循环
    t = 4000;
    await b.localEdit([op('L1', '', '=L2+1'), op('L2', '', '=L1+1')]);

    // A 同步到最新版本（应用 v4 时易变函数按 v4 上下文重算为 4000）
    await a.resyncNow();

    return { hub, a, b };
  }

  it('每个版本记录原子批次、输入变化、受影响节点、重算顺序、前后摘要与求值上下文', async () => {
    const { hub } = await buildScenario();
    expect(hub.room.auditSize()).toBe(4);

    const v1 = hub.room.getAuditVersion(1)!;
    expect(typeof v1.batchId).toBe('string');
    expect(v1.batchId).not.toContain('client-A'); // batchId 不含原始身份
    expect(v1.baseVersion).toBe(0);
    // 原子编辑批次（直接输入变化）
    expect(v1.ops).toEqual([
      { sheetId: 's1', addr: 'A1', value: '10', formula: null },
      { sheetId: 's1', addr: 'B1', value: '', formula: '=A1*2' },
    ]);
    // 实际受影响节点 + 拓扑重算顺序（稳定 sheetId!addr 键）
    expect(v1.affectedNodes).toEqual(['s1!B1']);
    expect(v1.recomputeOrder).toEqual(['s1!B1']);
    // 值的前后摘要
    const b1Change = v1.valueChanges.find((c) => c.node === 's1!B1')!;
    expect(b1Change.before).toEqual({ value: '', error: null });
    expect(b1Change.after).toEqual({ value: '20', error: null });
    const a1Change = v1.valueChanges.find((c) => c.node === 's1!A1')!;
    expect(a1Change.before.value).toBe('1');
    expect(a1Change.after.value).toBe('10');
    // 统一求值上下文
    expect(v1.evalContext).toEqual({ now: 1000 });

    // 跨表引用的节点键为稳定 sheetId，而非显示名（公式原文中的名称 token 是用户输入，不在此列）
    const v2 = hub.room.getAuditVersion(2)!;
    expect(v2.evalContext).toEqual({ now: 2000 });
    expect(v2.recomputeOrder).toEqual(['s1!C1']);
    const nodeKeys = [
      ...v2.affectedNodes,
      ...v2.recomputeOrder,
      ...v2.valueChanges.map((c) => c.node),
      ...v2.cycles.flatMap((c) => c.path),
    ];
    for (const key of nodeKeys) {
      expect(key.startsWith('s1!') || key.startsWith('s2!')).toBe(true);
      expect(key).not.toContain('Sheet');
    }
    // ops 记录的是直接输入变化（含用户公式原文）
    expect(v2.ops.map((o) => o.sheetId)).toEqual(['s2', 's1']);

    // 循环版本记录完整循环路径
    const v4 = hub.room.getAuditVersion(4)!;
    expect(v4.cycles).toHaveLength(1);
    const path = v4.cycles[0].path;
    expect(path[0]).toBe(path[path.length - 1]);
    expect(new Set(path)).toEqual(new Set(['s1!L1', 's1!L2']));
  });

  it('审计记录不泄露协作者原始身份', async () => {
    const { hub } = await buildScenario();
    const records = hub.room.exportAudit();
    const hashes = new Set(records.map((r) => r.actorHash));
    for (const record of records) {
      expect(record.actorHash).toMatch(/^actor-[0-9a-f]+$/);
      expect(JSON.stringify(record)).not.toContain('client-A');
      expect(JSON.stringify(record)).not.toContain('client-B');
    }
    // 同一协作者哈希稳定，不同协作者不同
    expect(hashes.size).toBe(2);
  });

  it('重放到最新版本：值、错误、依赖图摘要与当前工作簿一致', async () => {
    const { hub, a } = await buildScenario();

    const view = await buildVersionView(hub, hub.room.currentVersion());
    expect(view.version).toBe(4);
    expect(view.replayedRecords).toBe(4);

    // 值与错误完全一致
    expect(view.values).toEqual(a.engine.snapshotValues());
    expect(view.errors).toEqual(a.engine.snapshotErrors());
    // 依赖图摘要完全一致
    expect(view.graphSummary).toEqual(a.engine.graphSummary());
    // 完整循环路径可定位
    expect(view.cycles).toHaveLength(1);
    expect(new Set(view.cycles[0].path)).toEqual(new Set(['s1!L1', 's1!L2']));
    expect(view.errors['s1!L1']).toBe('#CYCLE!');
  });

  it('可以查看任意历史版本的计算结果与循环路径', async () => {
    const { hub } = await buildScenario();

    const v2 = await buildVersionView(hub, 2);
    expect(v2.values['s1!B1']).toBe('20');
    expect(v2.values['s1!C1']).toBe('6'); // Sheet2!A1=5 + 1
    expect(v2.values['s1!N1']).toBeUndefined(); // v3 才存在
    expect(v2.cycles).toHaveLength(0);

    // v3 视图：易变函数冻结在 v3 记录的时间戳
    const v3 = await buildVersionView(hub, 3);
    expect(v3.values['s1!N1']).toBe('3000');
    expect(v3.values['s1!N2']).toBe('3001');

    const v4 = await buildVersionView(hub, 4);
    expect(v4.cycles).toHaveLength(1);
    expect(v4.errors['s1!L2']).toBe('#CYCLE!');
    // v4 批次应用时易变函数用 v4 记录的上下文，与当时在线会话一致
    expect(v4.values['s1!N1']).toBe('4000');
  });

  it('历史视图只读：不推进版本、不触发易变函数重算', async () => {
    const { hub, a } = await buildScenario();
    const versionBefore = hub.room.currentVersion();
    const nowBefore = a.engine.getValue('s1!N1');

    // 反复查看多个历史版本
    await buildVersionView(hub, 1);
    await buildVersionView(hub, 2);
    await buildVersionView(hub, 4);

    expect(hub.room.currentVersion()).toBe(versionBefore);
    expect(a.version).toBe(versionBefore);
    expect(a.engine.getValue('s1!N1')).toBe(nowBefore); // 当前会话的 NOW 未被重算
    expect(hub.room.auditSize()).toBe(4); // 不产生新审计
  });

  it('旧广播、重复批次、无变化编辑都不制造审计版本', async () => {
    const { hub, a, b } = await buildScenario();
    const auditBefore = hub.room.auditSize();
    const versionBefore = hub.room.currentVersion();

    // 1) 旧广播晚到（客户端忽略，服务端无写入）
    const oldBatch = hub.room.getBatchesSince(0)[0];
    await b.handleBroadcast(oldBatch);
    expect(hub.room.auditSize()).toBe(auditBefore);

    // 2) 重复批次提交：去重
    const dup = hub.room.applyBatch(oldBatch);
    expect(dup.duplicate).toBe(true);
    expect(hub.room.auditSize()).toBe(auditBefore);
    expect(hub.room.currentVersion()).toBe(versionBefore);

    // 3) 无变化编辑：客户端引擎 noop + 服务端 noop
    const result = await a.localEdit([op('A1', '10')]); // 与当前值相同
    expect(result.noop).toBe(true);
    expect(hub.room.auditSize()).toBe(auditBefore);
    expect(hub.room.currentVersion()).toBe(versionBefore);
    expect(a.version).toBe(versionBefore);
  });
});
