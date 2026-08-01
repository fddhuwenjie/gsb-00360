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

const audit = (): AuditPayload => ({
  affectedNodes: [],
  recomputeOrder: [],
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

describe('关键公式审批（服务端）', () => {
  it('受保护区域：整表与范围，稳定 sheetId 定位', () => {
    const room = makeRoom();
    room.protectRegion({ sheetId: 's1', label: '关键公式表' });
    room.protectRegion({ sheetId: 's2', range: { startRow: 0, startCol: 0, endRow: 9, endCol: 3 } });

    expect(room.isProtected('s1!B2')).toBe(true); // 整表
    expect(room.isProtected('s2!A1')).toBe(true); // 范围内
    expect(room.isProtected('s2!E20')).toBe(false); // 范围外
    // 区域记录使用 sheetId（重命名后仍可定位），不含显示名
    for (const region of room.listRegions()) {
      expect(region.sheetId).toMatch(/^s[12]$/);
    }
  });

  it('提案必须落在受保护区域内；批准产生原子版本并引用审计', () => {
    const room = makeRoom();
    room.applyBatch(batch('m1', [op('A1', '10')]), audit()); // v1
    room.protectRegion({ sheetId: 's1' });

    const { info } = room.createBranch('br', 1);
    room.applyBranchBatch(info.branchId, batch('b1', [op('K1', '', '=A1*5')]), audit());

    const proposal = room.createProposal({
      title: '新增关键公式 K1',
      branchId: info.branchId,
      proposerId: 'carol',
    });
    // 审批记录引用分支基准与稳定单元格 ID
    expect(proposal.baseVersion).toBe(1);
    expect(proposal.branchVersion).toBe(1);
    expect(proposal.changeset[0].node).toBe('s1!K1');
    expect(proposal.status).toBe('pending');
    expect(JSON.stringify(proposal)).not.toContain('carol'); // 身份脱敏

    const result = room.approveProposal(proposal.proposalId, 'dave', audit());
    expect(result.outcome).toBe('approved');
    expect(result.version).toBe(2); // 只有一个新版本
    expect(room.getAuditVersion(2)!.batchId).toBe(`proposal:${proposal.proposalId}`);

    const decided = room.getProposal(proposal.proposalId);
    expect(decided.status).toBe('approved');
    expect(decided.mergedVersion).toBe(2); // 引用主线审计版本
  });

  it('区域外变更拒绝创建提案', () => {
    const room = makeRoom();
    room.applyBatch(batch('m1', [op('A1', '10')]));
    room.protectRegion({ sheetId: 's1', range: { startRow: 0, startCol: 0, endRow: 5, endCol: 5 } });

    const { info } = room.createBranch('br', 1);
    room.applyBranchBatch(info.branchId, batch('b1', [op('B1', 'in-range')]));
    room.applyBranchBatch(info.branchId, batch('b2', [op('Z9', 'out-of-range')]));

    expect(() =>
      room.createProposal({ title: 'x', branchId: info.branchId, proposerId: 'p' })
    ).toThrow(/outside protected regions.*s1!Z9/);
  });

  it('拒绝与撤回：终态确定，不产生新版本', () => {
    const room = makeRoom();
    room.applyBatch(batch('m1', [op('A1', '10')]));
    room.protectRegion({ sheetId: 's1' });
    const { info } = room.createBranch('br', 1);
    room.applyBranchBatch(info.branchId, batch('b1', [op('K1', 'x')]));

    const p1 = room.createProposal({ title: 'p1', branchId: info.branchId, proposerId: 'a' });
    const rejected = room.rejectProposal(p1.proposalId, 'dave', '不合适');
    expect(rejected.outcome).toBe('rejected');
    expect(room.getProposal(p1.proposalId).status).toBe('rejected');
    expect(room.getProposal(p1.proposalId).reason).toBe('不合适');
    expect(room.currentVersion()).toBe(1);

    const p2 = room.createProposal({ title: 'p2', branchId: info.branchId, proposerId: 'a' });
    const withdrawn = room.withdrawProposal(p2.proposalId, 'a');
    expect(withdrawn.outcome).toBe('withdrawn');
    expect(room.getProposal(p2.proposalId).status).toBe('withdrawn');
    expect(room.currentVersion()).toBe(1);

    // 已终态后再批准：确定性 already-decided，无新版本
    expect(room.approveProposal(p1.proposalId, 'dave').outcome).toBe('already-decided');
    expect(room.approveProposal(p2.proposalId, 'dave').outcome).toBe('already-decided');
    expect(room.currentVersion()).toBe(1);
  });

  it('过期与基准过旧：批准时转为确定终态', () => {
    const room = makeRoom();
    room.applyBatch(batch('m1', [op('A1', '10')])); // v1
    room.protectRegion({ sheetId: 's1' });
    const { info } = room.createBranch('br', 1);
    room.applyBranchBatch(info.branchId, batch('b1', [op('K1', 'x')]));

    const expiring = room.createProposal({
      title: 'exp',
      branchId: info.branchId,
      proposerId: 'a',
      expiresAtMainVersion: 2,
    });
    const staling = room.createProposal({
      title: 'stale',
      branchId: info.branchId,
      proposerId: 'a',
      staleAfterMainVersion: 2,
    });

    // 主线推进到 v3（超过两条线）
    room.applyBatch(batch('m2', [op('M1', '1')]));
    room.applyBatch(batch('m3', [op('M2', '2')]));

    const expired = room.approveProposal(expiring.proposalId, 'dave');
    expect(expired.outcome).toBe('expired');
    expect(room.getProposal(expiring.proposalId).status).toBe('expired');

    const stale = room.approveProposal(staling.proposalId, 'dave');
    expect(stale.outcome).toBe('stale');
    expect(room.getProposal(staling.proposalId).status).toBe('stale');

    expect(room.currentVersion()).toBe(3); // 均未产生新版本
    expect(room.getBatchesSince(0)).toHaveLength(3);
  });

  it('提案期间主线变化：不同单元格自动合并，同单元格冲突不绕过', () => {
    const room = makeRoom();
    room.applyBatch(batch('m1', [op('A1', '10')]), audit()); // v1
    room.protectRegion({ sheetId: 's1' });
    const { info } = room.createBranch('br', 1);
    room.applyBranchBatch(info.branchId, batch('b1', [op('K1', 'branch-val')]), audit());
    const proposal = room.createProposal({
      title: 'p',
      branchId: info.branchId,
      proposerId: 'a',
    });

    // 主线改另一个单元格：不冲突，可批准
    room.applyBatch(batch('m2', [op('M1', 'main-progress')]), audit());
    const ok = room.approveProposal(proposal.proposalId, 'dave', audit());
    expect(ok.outcome).toBe('approved');
    expect(ok.version).toBe(3);
    expect(room.getSnapshot().cells['s1!M1'].value).toBe('main-progress');
    expect(room.getSnapshot().cells['s1!K1'].value).toBe('branch-val');

    // 同单元格分歧：冲突，不覆盖
    room.applyBranchBatch(info.branchId, batch('b2', [op('C1', '', '=A1+1')]));
    const p2 = room.createProposal({ title: 'p2', branchId: info.branchId, proposerId: 'a' });
    room.applyBatch(batch('m4', [op('C1', '', '=A1*9')]), audit()); // 主线也改 C1
    const conflict = room.approveProposal(p2.proposalId, 'dave');
    expect(conflict.outcome).toBe('conflict');
    expect(conflict.conflicts![0].node).toBe('s1!C1');
    expect(conflict.conflicts![0].branch!.formula).toBe('=A1+1');
    expect(conflict.conflicts![0].main!.formula).toBe('=A1*9');
    expect(room.getProposal(p2.proposalId).status).toBe('pending'); // 保持待定
    expect(room.getSnapshot().cells['s1!C1'].formula).toBe('=A1*9'); // 未被覆盖
  });

  it('服务重启：重放恢复区域、提案与最终哈希', () => {
    const room = makeRoom();
    room.applyBatch(batch('m1', [op('A1', '10')]), audit());
    room.protectRegion({ sheetId: 's1' });
    const { info } = room.createBranch('br', 1);
    room.applyBranchBatch(info.branchId, batch('b1', [op('K1', '', '=A1*2')]), audit());
    const p1 = room.createProposal({ title: 'p1', branchId: info.branchId, proposerId: 'carol' });
    room.approveProposal(p1.proposalId, 'dave', audit());

    room.applyBranchBatch(info.branchId, batch('b2', [op('K2', 'later')]));
    const p2 = room.createProposal({ title: 'p2', branchId: info.branchId, proposerId: 'carol' });
    room.rejectProposal(p2.proposalId, 'dave', 'no');

    const hashBefore = room.stateHash();
    const dump = JSON.parse(JSON.stringify(room.exportEventLog()));

    const restored = CollabRoom.restoreEventLog(dump);
    expect(restored.stateHash()).toBe(hashBefore);
    expect(restored.listRegions()).toHaveLength(1);
    const rp1 = restored.getProposal(p1.proposalId);
    expect(rp1.status).toBe('approved');
    expect(rp1.mergedVersion).toBe(2);
    expect(restored.getProposal(p2.proposalId).status).toBe('rejected');
    // 恢复后批准已终态提案：already-decided，无新版本
    expect(restored.approveProposal(p1.proposalId, 'dave').outcome).toBe('already-decided');
    expect(restored.currentVersion()).toBe(2);
  });
});
