import { describe, expect, it } from 'vitest';
import { CollabRoom, AuditPayload, OpBatch } from '../src/collabRoom';

const op = (addr: string, value: string, formula: string | null = null): OpBatch['ops'][number] => ({
  sheetId: 's1',
  addr,
  value,
  formula,
});

function batch(batchId: string, ops: OpBatch['ops']): OpBatch {
  return { batchId, clientId: batchId.split('-')[0], baseVersion: 0, ops };
}

function payload(node: string, now: number): AuditPayload {
  return {
    affectedNodes: [node],
    recomputeOrder: [node],
    valueChanges: [
      { node, before: { value: '', error: null }, after: { value: '1', error: null } },
    ],
    evalContext: { now },
    cycles: [],
  };
}

describe('CollabRoom 审计日志', () => {
  it('重复 batchId 与无变化批次不产生审计版本', () => {
    const room = new CollabRoom();
    room.loadSheets([{ id: 's1', cells: {} }]);

    const b1 = batch('A-1', [op('A1', '1')]);
    room.applyBatch(b1, payload('s1!A1', 100));
    const dup = room.applyBatch(b1, payload('s1!A1', 100));
    expect(dup.duplicate).toBe(true);

    // 内容与当前状态完全一致：noop
    const noop = room.applyBatch(batch('A-2', [op('A1', '1')]), payload('s1!A1', 200));
    expect(noop.noop).toBe(true);
    expect(noop.version).toBe(1);

    // 空批次：noop
    const empty = room.applyBatch(batch('A-3', []));
    expect(empty.noop).toBe(true);

    expect(room.currentVersion()).toBe(1);
    expect(room.auditSize()).toBe(1);
    expect(room.exportAudit().map((r) => r.version)).toEqual([1]);
  });

  it('分页查询与单版本查询', () => {
    const room = new CollabRoom();
    room.loadSheets([{ id: 's1', cells: {} }]);
    for (let i = 1; i <= 25; i++) {
      room.applyBatch(batch(`A-${i}`, [op(`A${i}`, String(i))]), payload(`s1!A${i}`, i * 1000));
    }

    const page1 = room.getAuditPage(1, 10);
    expect(page1.total).toBe(25);
    expect(page1.records.map((r) => r.version)).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);

    const page2 = room.getAuditPage(2, 10);
    expect(page2.records.map((r) => r.version)).toEqual([
      11, 12, 13, 14, 15, 16, 17, 18, 19, 20,
    ]);

    const page3 = room.getAuditPage(3, 10);
    expect(page3.records).toHaveLength(5);

    const v7 = room.getAuditVersion(7)!;
    expect(v7.batchId).toBe('A-7');
    expect(v7.evalContext.now).toBe(7000);

    expect(room.getAuditRange(3, 5).map((r) => r.version)).toEqual([3, 4, 5]);
  });

  it('导出包含全部版本且不泄露原始 clientId', () => {
    const room = new CollabRoom();
    room.loadSheets([{ id: 's1', cells: {} }]);
    // batchId 为客户端生成的不透明去重 ID（不含身份）；clientId 只允许以哈希形式落账
    room.applyBatch(
      { batchId: 'x9f2-1', clientId: 'alice', baseVersion: 0, ops: [op('A1', '1')] },
      payload('s1!A1', 1)
    );
    room.applyBatch(
      { batchId: 'k71q-1', clientId: 'bob', baseVersion: 1, ops: [op('A2', '2')] },
      payload('s1!A2', 2)
    );
    room.applyBatch(
      { batchId: 'x9f2-2', clientId: 'alice', baseVersion: 2, ops: [op('A3', '3')] },
      payload('s1!A3', 3)
    );

    const exported = room.exportAudit();
    expect(exported).toHaveLength(3);
    expect(exported.map((r) => r.version)).toEqual([1, 2, 3]);

    const aliceHash = exported[0].actorHash;
    expect(exported[2].actorHash).toBe(aliceHash); // 同一协作者哈希稳定
    expect(exported[1].actorHash).not.toBe(aliceHash);
    expect(aliceHash).toMatch(/^actor-/);
    const raw = JSON.stringify(exported);
    expect(raw).not.toContain('alice');
    expect(raw).not.toContain('bob');
  });

  it('base 快照是重放起点，不受后续批次影响', () => {
    const room = new CollabRoom();
    room.loadSheets([
      { id: 's1', name: 'Sheet1', cells: { A1: { value: 'init', formula: null } } },
    ]);
    room.applyBatch(batch('A-1', [op('A1', 'changed')]), payload('s1!A1', 1));

    const base = room.getBaseSnapshot();
    expect(base.version).toBe(0);
    expect(base.cells['s1!A1'].value).toBe('init');
    expect(room.getSnapshot().cells['s1!A1'].value).toBe('changed');
  });
});
