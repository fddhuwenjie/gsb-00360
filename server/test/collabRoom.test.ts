import { describe, expect, it } from 'vitest';
import { CollabRoom, OpBatch } from '../src/collabRoom';

function batch(batchId: string, ops: OpBatch['ops'], baseVersion = 0): OpBatch {
  return { batchId, clientId: batchId.split('-')[0], baseVersion, ops };
}

const op = (addr: string, value: string, formula: string | null = null, sheetId = 's1') => ({
  sheetId,
  addr,
  value,
  formula,
});

describe('CollabRoom（服务端权威版本）', () => {
  it('批量操作原子版本 + 单调递增', () => {
    const room = new CollabRoom();
    room.loadSheets([{ id: 's1', cells: {} }]);

    const r1 = room.applyBatch(batch('A-1', [op('A1', '1'), op('A2', '2'), op('A3', '3')]));
    const r2 = room.applyBatch(batch('A-2', [op('B1', '4')]));
    const r3 = room.applyBatch(batch('B-1', [op('C1', '5')]));

    expect(r1.version).toBe(1);
    expect(r2.version).toBe(2);
    expect(r3.version).toBe(3);
    expect(room.currentVersion()).toBe(3);
    // 同批三条 op 一个版本
    expect(room.getBatchesSince(0)[0].ops).toHaveLength(3);
  });

  it('重复 batchId：去重，不分配新版本', () => {
    const room = new CollabRoom();
    room.loadSheets([{ id: 's1', cells: {} }]);

    const b = batch('A-1', [op('A1', '1')]);
    const first = room.applyBatch(b);
    const dup = room.applyBatch(b);

    expect(first.duplicate).toBe(false);
    expect(dup.duplicate).toBe(true);
    expect(dup.version).toBe(first.version);
    expect(room.currentVersion()).toBe(1);
    expect(room.getBatchesSince(0)).toHaveLength(1);
  });

  it('同一单元格并发：提交顺序决定胜者；不同单元格：合并', () => {
    const room = new CollabRoom();
    room.loadSheets([{ id: 's1', cells: {} }]);

    // A、B 基于同一旧版本 v0 并发
    room.applyBatch(batch('A-1', [op('X1', 'from-A'), op('A1', '1')], 0));
    room.applyBatch(batch('B-1', [op('X1', 'from-B'), op('B1', '2')], 0));

    const snap = room.getSnapshot();
    expect(snap.cells['s1!X1'].value).toBe('from-B'); // 后到者胜
    expect(snap.cells['s1!A1'].value).toBe('1'); // 不同单元格合并
    expect(snap.cells['s1!B1'].value).toBe('2');
    expect(snap.version).toBe(2);
  });

  it('快照与增量日志支持断线重连', () => {
    const room = new CollabRoom();
    room.loadSheets([
      { id: 's1', name: 'Sheet1', cells: { A1: { value: 'init', formula: null } } },
    ]);

    room.applyBatch(batch('A-1', [op('A1', 'v1-value')]));
    room.applyBatch(batch('A-2', [op('A2', '', '=A1*2')]));

    const snap = room.getSnapshot();
    expect(snap.version).toBe(2);
    expect(snap.sheets[0]).toEqual({ id: 's1', name: 'Sheet1' });
    expect(snap.cells['s1!A2'].formula).toBe('=A1*2');
    expect(snap.committedBatchIds).toEqual({ 'A-1': 1, 'A-2': 2 });

    expect(room.getBatchesSince(1).map((b) => b.batchId)).toEqual(['A-2']);
    expect(room.getBatchesSince(2)).toHaveLength(0);
  });
});
