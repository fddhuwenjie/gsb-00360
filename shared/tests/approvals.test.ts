import { describe, it } from 'node:test';
import assert from 'node:assert';
import {
  createWorkbook,
  applyBatch,
  addProtectedRange,
  createProposal,
  approveProposal,
  rejectProposal,
  withdrawProposal,
  expireProposal,
  listProposals,
  getProposal,
  listProtectedRanges,
  getApprovalEvents,
  restoreApprovalEvents,
  exportApprovalSystem,
  restoreApprovalSystem,
  createApprovalSystem,
  cellIsProtected,
  type ServerWorkbook,
} from '../src/serverCollab';
import type { SheetLike } from '../src/types';

function makeWorkbook(): ServerWorkbook {
  const s1: SheetLike = {
    id: 's1',
    name: 'Sheet1',
    cells: {
      A1: { value: '10', formula: null },
      A2: { value: '', formula: '=A1+1' },
      A3: { value: '', formula: '=A2+1' },
      A4: { value: '', formula: '=A3+1' },
      B1: { value: '100', formula: null },
      C1: { value: '', formula: '=B1*2' },
    },
  };
  const s2: SheetLike = {
    id: 's2',
    name: 'Sheet2',
    cells: { A1: { value: '5', formula: null } },
  };
  return createWorkbook('wb-approval', [s1, s2]);
}

describe('formula approval workflow', () => {
  it('protected ranges are detected by stable sheetId+address', () => {
    const wb = makeWorkbook();
    addProtectedRange(wb.approvals, { sheetId: 's1', startAddress: 'A1', endAddress: 'A4', label: 'Key formulas' });

    assert.strictEqual(cellIsProtected(wb.approvals, 's1', 'A1'), true);
    assert.strictEqual(cellIsProtected(wb.approvals, 's1', 'A4'), true);
    assert.strictEqual(cellIsProtected(wb.approvals, 's1', 'B1'), false);

    wb.engine.updateSheetName('s1', 'Renamed');
    assert.strictEqual(cellIsProtected(wb.approvals, 's1', 'A1'), true, 'protection must survive sheet rename (uses stable sheetId)');
  });

  it('proposal shows impact (dependents, value changes) and only valid approval creates new main version', () => {
    const wb = makeWorkbook();
    addProtectedRange(wb.approvals, { sheetId: 's1', startAddress: 'A1', endAddress: 'A4' });

    const versionBefore = wb.version;
    const proposal = createProposal(wb.approvals, {
      wb,
      branchName: 'change-a1',
      changes: [{ sheetId: 's1', address: 'A1', value: '50', formula: null }],
      createdBy: 'alice',
    });

    assert.strictEqual(proposal.status, 'pending');
    assert.strictEqual(wb.version, versionBefore, 'creating a proposal must not advance main version');
    assert.ok(proposal.impact.affectedNodes.includes('s1!A4'));
    assert.strictEqual(proposal.impact.valueChanges['s1!A4'].after, '53');
    assert.strictEqual(proposal.protectedRangeIds.length, 1);

    const rejectResult = rejectProposal(wb.approvals, proposal.id, 'bob', 'not now');
    assert.strictEqual(rejectResult.ok, true);
    assert.strictEqual(getProposal(wb.approvals, proposal.id)!.status, 'rejected');
    assert.strictEqual(wb.version, versionBefore, 'rejected proposal must not advance main');

    const approveAfterReject = approveProposal(wb.approvals, wb, proposal.id, 'carol');
    assert.strictEqual(approveAfterReject.ok, false);
    assert.strictEqual(approveAfterReject.reason, 'already-rejected');
    assert.strictEqual(wb.version, versionBefore);

    const proposal2 = createProposal(wb.approvals, {
      wb,
      branchName: 'change-a1-v2',
      changes: [{ sheetId: 's1', address: 'A1', value: '60', formula: null }],
      createdBy: 'alice',
    });
    const approveResult = approveProposal(wb.approvals, wb, proposal2.id, 'carol');
    assert.strictEqual(approveResult.ok, true);
    assert.strictEqual(wb.version, versionBefore + 1, 'valid approval must advance main by one version');
    assert.strictEqual(wb.engine.getValue('s1!A4'), '63');
    assert.strictEqual(getProposal(wb.approvals, proposal2.id)!.status, 'approved');
  });

  it('two approvers concurrent: second approval of same proposal is rejected as duplicate', () => {
    const wb = makeWorkbook();
    const proposal = createProposal(wb.approvals, {
      wb,
      branchName: 'concurrent',
      changes: [{ sheetId: 's1', address: 'B1', value: '200', formula: null }],
      createdBy: 'alice',
    });
    const versionBefore = wb.version;

    const first = approveProposal(wb.approvals, wb, proposal.id, 'approver-1');
    const second = approveProposal(wb.approvals, wb, proposal.id, 'approver-2');

    assert.strictEqual(first.ok, true);
    assert.strictEqual(second.ok, false);
    assert.strictEqual(second.reason, 'already-approved');
    assert.strictEqual(wb.version, versionBefore + 1, 'only first approval must create a version');
    assert.strictEqual(proposal.approvals.length, 1, 'only one approval record');
  });

  it('proposal conflicts when main changes same cell during review', () => {
    const wb = makeWorkbook();
    addProtectedRange(wb.approvals, { sheetId: 's1', startAddress: 'A1', endAddress: 'A1' });

    const proposal = createProposal(wb.approvals, {
      wb,
      branchName: 'conflict-test',
      changes: [{ sheetId: 's1', address: 'A1', value: '999', formula: null }],
      createdBy: 'alice',
    });

    applyBatch(wb, {
      sheetId: 's1',
      cells: { A1: { value: '333', formula: null } },
      clientOpId: 'main-race',
    });

    const result = approveProposal(wb.approvals, wb, proposal.id, 'bob');
    assert.strictEqual(result.ok, false);
    assert.strictEqual(result.reason, 'conflict');
    assert.ok(result.conflicts && result.conflicts.length > 0);
    assert.strictEqual(result.conflicts![0].key, 's1!A1');
    assert.strictEqual(result.conflicts![0].main.value, '333');
    assert.strictEqual(result.conflicts![0].branch.value, '999');
    assert.strictEqual(getProposal(wb.approvals, proposal.id)!.status, 'conflict');
    assert.strictEqual(wb.engine.getValue('s1!A1'), '333', 'main value must not be overwritten');
  });

  it('proposal auto-merges when main changed a different cell', () => {
    const wb = makeWorkbook();
    const proposal = createProposal(wb.approvals, {
      wb,
      branchName: 'non-conflict',
      changes: [{ sheetId: 's1', address: 'A1', value: '77', formula: null }],
      createdBy: 'alice',
    });

    applyBatch(wb, {
      sheetId: 's1',
      cells: { B1: { value: '500', formula: null } },
      clientOpId: 'main-other',
    });

    const result = approveProposal(wb.approvals, wb, proposal.id, 'bob');
    assert.strictEqual(result.ok, true);
    assert.strictEqual(wb.engine.getValue('s1!A1'), '77');
    assert.strictEqual(wb.engine.getValue('s1!B1'), '500');
    assert.strictEqual(wb.engine.getValue('s1!C1'), '1000');
    assert.strictEqual(wb.engine.getValue('s1!A4'), '80');
  });

  it('cross-sheet formula proposal merges and recalculates cross-sheet dependents', () => {
    const wb = makeWorkbook();
    applyBatch(wb, {
      sheetId: 's1',
      cells: { D1: { value: '', formula: '=Sheet2!A1*3' } },
      clientOpId: 'add-cross',
    });
    addProtectedRange(wb.approvals, { sheetId: 's2', startAddress: 'A1', endAddress: 'A1' });

    const proposal = createProposal(wb.approvals, {
      wb,
      branchName: 'cross-sheet',
      changes: [{ sheetId: 's2', address: 'A1', value: '20', formula: null }],
      createdBy: 'alice',
    });

    const result = approveProposal(wb.approvals, wb, proposal.id, 'bob');
    assert.strictEqual(result.ok, true);
    assert.strictEqual(wb.engine.getValue('s2!A1'), '20');
    assert.strictEqual(wb.engine.getValue('s1!D1'), '60');
  });

  it('cycle creation is captured in impact and cycle resolution is tracked after approval', () => {
    const wb = makeWorkbook();
    const cycleProposal = createProposal(wb.approvals, {
      wb,
      branchName: 'cycle-create',
      changes: [{ sheetId: 's1', address: 'A1', value: '', formula: '=A2' }],
      createdBy: 'alice',
    });

    assert.ok(cycleProposal.impact.newCycles.length >= 1, 'new cycle must be detected in impact');
    assert.ok(cycleProposal.impact.errorChanges['s1!A1']);
    assert.strictEqual(cycleProposal.impact.valueChanges['s1!A1'].afterError, '#CIRCULAR!');

    const approved = approveProposal(wb.approvals, wb, cycleProposal.id, 'bob');
    assert.strictEqual(approved.ok, true);
    assert.strictEqual(wb.engine.getError('s1!A1'), '#CIRCULAR!');
    assert.strictEqual(wb.engine.getError('s1!A2'), '#CIRCULAR!');

    const resolveProposal = createProposal(wb.approvals, {
      wb,
      branchName: 'cycle-resolve',
      changes: [{ sheetId: 's1', address: 'A1', value: '1', formula: null }],
      createdBy: 'alice',
    });
    assert.ok(resolveProposal.impact.resolvedCycles.length >= 1, 'resolved cycle must be reported');
    const resolveResult = approveProposal(wb.approvals, wb, resolveProposal.id, 'carol');
    assert.strictEqual(resolveResult.ok, true);
    assert.strictEqual(wb.engine.getError('s1!A1'), undefined);
    assert.strictEqual(wb.engine.getValue('s1!A4'), '4');
  });

  it('withdraw and expired proposals cannot be approved', () => {
    const wb = makeWorkbook();
    const p1 = createProposal(wb.approvals, {
      wb, branchName: 'w1',
      changes: [{ sheetId: 's1', address: 'A1', value: '1', formula: null }],
      createdBy: 'alice',
    });
    withdrawProposal(wb.approvals, p1.id, 'changed my mind');
    assert.strictEqual(approveProposal(wb.approvals, wb, p1.id, 'bob').reason, 'withdrawn');

    const p2 = createProposal(wb.approvals, {
      wb, branchName: 'e1',
      changes: [{ sheetId: 's1', address: 'A1', value: '2', formula: null }],
      createdBy: 'alice',
    });
    expireProposal(wb.approvals, p2.id, 'timeout');
    assert.strictEqual(approveProposal(wb.approvals, wb, p2.id, 'bob').reason, 'expired');
  });

  it('stale approval message (old approve call after rejection) does not create version', () => {
    const wb = makeWorkbook();
    const proposal = createProposal(wb.approvals, {
      wb, branchName: 'stale',
      changes: [{ sheetId: 's1', address: 'A1', value: '5', formula: null }],
      createdBy: 'alice',
    });
    rejectProposal(wb.approvals, proposal.id, 'boss', 'denied');

    const stale = approveProposal(wb.approvals, wb, proposal.id, 'delayed-approver');
    assert.strictEqual(stale.ok, false);
    assert.strictEqual(stale.reason, 'already-rejected');
    assert.strictEqual(wb.engine.getValue('s1!A1'), '10');
  });

  it('service restart: approval system state restores from events and proposals list matches', () => {
    const wb = makeWorkbook();
    addProtectedRange(wb.approvals, { sheetId: 's1', startAddress: 'A1', endAddress: 'A4' });
    const p1 = createProposal(wb.approvals, {
      wb, branchName: 'restart-1',
      changes: [{ sheetId: 's1', address: 'A1', value: '15', formula: null }],
      createdBy: 'alice',
    });
    approveProposal(wb.approvals, wb, p1.id, 'bob');
    const p2 = createProposal(wb.approvals, {
      wb, branchName: 'restart-2',
      changes: [{ sheetId: 's1', address: 'A1', value: '25', formula: null }],
      createdBy: 'alice',
    });
    rejectProposal(wb.approvals, p2.id, 'carol');

    const snapshot = exportApprovalSystem(wb.approvals);

    const freshWb = makeWorkbook();
    restoreApprovalSystem(freshWb.approvals, snapshot);

    const proposals = listProposals(freshWb.approvals);
    assert.strictEqual(proposals.length, 2);
    const restoredP1 = proposals.find((p) => p.id === p1.id)!;
    const restoredP2 = proposals.find((p) => p.id === p2.id)!;
    assert.strictEqual(restoredP1.status, 'approved');
    assert.strictEqual(restoredP1.mergedIntoVersion, p1.mergedIntoVersion);
    assert.strictEqual(restoredP2.status, 'rejected');
    assert.strictEqual(restoredP2.rejection?.approverId, 'carol');
    assert.strictEqual(restoredP1.changes[0].key, 's1!A1', 'must use stable cell key');
  });

  it('all clients see same final result after approval regardless of approval order', () => {
    const wb = makeWorkbook();
    const proposal = createProposal(wb.approvals, {
      wb, branchName: 'consistency',
      changes: [{ sheetId: 's1', address: 'A1', value: '42', formula: null }],
      createdBy: 'alice',
    });

    const snapshots: number[] = [];
    for (let i = 0; i < 3; i++) {
      const result = approveProposal(wb.approvals, wb, proposal.id, `approver-${i}`);
      if (result.ok && result.mergedVersion) {
        snapshots.push(result.mergedVersion);
      }
    }

    assert.strictEqual(snapshots.length, 1, 'exactly one approval must produce a version');
    assert.strictEqual(wb.engine.getValue('s1!A1'), '42');
    assert.strictEqual(wb.engine.getValue('s1!A4'), '45');
    assert.strictEqual(listProposals(wb.approvals).filter((p) => p.status === 'approved').length, 1);
  });
});
