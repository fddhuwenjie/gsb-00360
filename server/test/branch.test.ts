import { describe, expect, it } from 'vitest';
import { CollabRoom, AuditPayload, OpBatch } from '../src/collabRoom';

const op = (addr: string, value: string, formula: string | null = null, sheetId = 's1') => ({
  sheetId,
  addr,
  value,
  formula,
});

function batch(batchId: string, ops: OpBatch['ops'], clientId = 'tester'): OpBatch {
  return { batchId, clientId, baseVersion: 0, ops };
}

const audit = (nodes: string[] = []): AuditPayload => ({
  affectedNodes: nodes,
  recomputeOrder: nodes,
  valueChanges: [],
  evalContext: { now: 1000 },
  cycles: [],
});

function makeRoom() {
  const room = new CollabRoom();
  room.loadSheets([
    { id: 's1', name: 'Sheet1', cells: { A1: { value: '1', formula: null } } },
    { id: 's2', name: 'Sheet2', cells: {} },
  ]);
  return room;
}

describe('场景分支（服务端）', () => {
  it('分支隔离：独立单调版本，不污染主线', () => {
    const room = makeRoom();
    room.applyBatch(batch('m1', [op('A1', '10')]), audit()); // 主线 v1

    const { info, snapshot } = room.createBranch('scenario-x', 1);
    expect(info.baseVersion).toBe(1);
    expect(info.version).toBe(0);
    expect(snapshot.cells['s1!A1'].value).toBe('10'); // 继承分叉点快照

    // 分支编辑：独立版本序列
    const r1 = room.applyBranchBatch(info.branchId, batch('b1', [op('A1', '999')]), audit());
    const r2 = room.applyBranchBatch(info.branchId, batch('b2', [op('D1', 'x')]), audit());
    expect(r1.version).toBe(1);
    expect(r2.version).toBe(2);

    // 主线未被污染
    expect(room.currentVersion()).toBe(1);
    expect(room.getSnapshot().cells['s1!A1'].value).toBe('10');
    expect(room.getSnapshot().cells['s1!D1']).toBeUndefined();
    // 分支快照包含自己的编辑
    expect(room.branchSnapshot(info.branchId).cells['s1!A1'].value).toBe('999');
    // 重名分支被拒绝
    expect(() => room.createBranch('scenario-x', 1)).toThrow();
  });

  it('合并绑定共同基准：不同单元格自动合并；主线前进不阻断', () => {
    const room = makeRoom();
    room.applyBatch(batch('m1', [op('A1', '10')]), audit()); // v1
    const { info } = room.createBranch('br', 1);

    room.applyBatch(batch('m2', [op('M1', 'main-progress')]), audit()); // 主线 v2 前进
    room.applyBranchBatch(info.branchId, batch('b1', [op('B1', 'branch-work')]), audit());

    const diff = room.getBranchDiff(info.branchId);
    const m1Entry = diff.cells.find((c) => c.node === 's1!M1')!;
    const b1Entry = diff.cells.find((c) => c.node === 's1!B1')!;
    expect(m1Entry.status).toBe('main-only');
    expect(b1Entry.status).toBe('branch-only');
    expect(diff.baseVersion).toBe(1);
    expect(diff.mainVersion).toBe(2);

    const preview = room.previewMerge(info.branchId);
    expect(preview.status).toBe('ok');
    expect(preview.ops).toEqual([op('B1', 'branch-work')]);

    const merged = room.mergeBranch(info.branchId, {
      mergeBatchId: 'merge:br:1->2',
      audit: audit(['s1!B1']),
    });
    expect(merged.status).toBe('merged');
    expect(merged.version).toBe(3); // 单一原子版本
    expect(room.getSnapshot().cells['s1!M1'].value).toBe('main-progress');
    expect(room.getSnapshot().cells['s1!B1'].value).toBe('branch-work');
    expect(room.auditSize()).toBe(3);
  });

  it('公式冲突：可定位、拒绝静默覆盖，按 resolution 解决', () => {
    const room = makeRoom();
    room.applyBatch(batch('m1', [op('B1', '', '=A1+1')]), audit()); // v1
    const { info } = room.createBranch('br', 1);

    room.applyBatch(batch('m2', [op('B1', '', '=A1*2')]), audit()); // 主线改公式
    room.applyBranchBatch(info.branchId, batch('b1', [op('B1', '', '=A1+100')]), audit()); // 分支也改

    const preview = room.previewMerge(info.branchId);
    expect(preview.status).toBe('conflict');
    expect(preview.conflicts).toHaveLength(1);
    const conflict = preview.conflicts[0];
    expect(conflict.node).toBe('s1!B1'); // 可定位
    expect(conflict.base!.formula).toBe('=A1+1');
    expect(conflict.main!.formula).toBe('=A1*2');
    expect(conflict.branch!.formula).toBe('=A1+100');

    // 未解决：提交被拒绝，主线不变
    const rejected = room.mergeBranch(info.branchId, { mergeBatchId: 'mg1' });
    expect(rejected.status).toBe('conflict');
    expect(room.currentVersion()).toBe(2);
    expect(room.getSnapshot().cells['s1!B1'].formula).toBe('=A1*2');

    // 按 resolution 解决
    const ok = room.previewMerge(info.branchId, { 's1!B1': 'branch' });
    expect(ok.status).toBe('ok');
    expect(ok.ops).toEqual([{ sheetId: 's1', addr: 'B1', value: '', formula: '=A1+100' }]);
    const merged = room.mergeBranch(info.branchId, {
      mergeBatchId: 'mg1',
      resolutions: { 's1!B1': 'branch' },
      audit: audit(),
    });
    expect(merged.status).toBe('merged');
    expect(room.getSnapshot().cells['s1!B1'].formula).toBe('=A1+100');

    // resolution 为主线的场景
    const room2 = makeRoom();
    room2.applyBatch(batch('m1', [op('B1', '', '=A1+1')]));
    const b2 = room2.createBranch('br2', 1);
    room2.applyBatch(batch('m2', [op('B1', '', '=A1*2')]));
    room2.applyBranchBatch(b2.info.branchId, batch('b1', [op('B1', '', '=A1+100')]));
    const mergedMain = room2.mergeBranch(b2.info.branchId, {
      mergeBatchId: 'mg2',
      resolutions: { 's1!B1': 'main' },
    });
    expect(mergedMain.status).toBe('noop'); // 保持主线 → 无 op → 无新版本
    expect(room2.getSnapshot().cells['s1!B1'].formula).toBe('=A1*2');
  });

  it('重复合并：不产生第二个版本与审计记录', () => {
    const room = makeRoom();
    room.applyBatch(batch('m1', [op('A1', '10')]), audit());
    const { info } = room.createBranch('br', 1);
    room.applyBranchBatch(info.branchId, batch('b1', [op('B1', 'x')]), audit());

    const first = room.mergeBranch(info.branchId, { mergeBatchId: 'mg1', audit: audit() });
    expect(first.status).toBe('merged');
    expect(first.version).toBe(2);

    const again = room.mergeBranch(info.branchId, { mergeBatchId: 'mg1', audit: audit() });
    expect(again.status).toBe('merged');
    expect(again.duplicate).toBe(true);
    expect(again.version).toBe(2);
    expect(room.currentVersion()).toBe(2);
    expect(room.auditSize()).toBe(2);

    // 合并后再次预览：无新差异 → noop
    expect(room.previewMerge(info.branchId).status).toBe('noop');
  });

  it('服务重启：重放事件日志恢复相同分支与最终哈希', () => {
    const room = makeRoom();
    room.applyBatch(batch('m1', [op('A1', '10')]), audit(['s1!A1']));
    const { info } = room.createBranch('scenario-a', 1);
    room.applyBranchBatch(info.branchId, batch('b1', [op('B1', '', '=A1*3')]), audit(['s1!B1']));
    room.applyBatch(batch('m2', [op('C1', 'main')]), audit());
    room.mergeBranch(info.branchId, { mergeBatchId: 'mg1', audit: audit(['s1!B1']) });
    room.createBranch('scenario-b', 3);
    room.applyBranchBatch('branch-2', batch('x1', [op('Z1', 'later')]), audit());

    const hashBefore = room.stateHash();
    const dump = JSON.parse(JSON.stringify(room.exportEventLog())); // 模拟持久化

    // “重启”：全新房间从事件日志重放
    const restored = CollabRoom.restoreEventLog(dump);
    expect(restored.stateHash()).toBe(hashBefore);
    // 再次重放仍然一致（确定性）
    expect(CollabRoom.restoreEventLog(dump).stateHash()).toBe(hashBefore);

    // 分支完整恢复
    const branches = restored.listBranches().map((b) => b.name).sort();
    expect(branches).toEqual(['scenario-a', 'scenario-b']);
    expect(restored.branchSnapshot(info.branchId).cells['s1!B1'].formula).toBe('=A1*3');
    expect(restored.branchSnapshot('branch-2').cells['s1!Z1'].value).toBe('later');
    expect(restored.currentVersion()).toBe(3);
    // 恢复后的合并预览与恢复前一致
    expect(restored.previewMerge('branch-2').status).toBe('ok');
    expect(restored.previewMerge('branch-2').ops).toEqual([op('Z1', 'later')]);
    // 恢复后可继续编辑，版本序列不冲突
    const next = restored.applyBatch(batch('m3', [op('A2', 'y')]));
    expect(next.version).toBe(4);
  });
});
