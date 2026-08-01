import { describe, it, expect } from 'vitest';
import {
  createVersionController,
  shouldApplyMessage,
  markApplied,
  addPending,
  removePending,
  applySnapshot,
  getPendingToReplay,
  type ServerMessage,
  type CalcResult,
} from '../src/protocol';
import type { CalcEngineSnapshot } from '../src/calcEngine';

function broadcast(version: number): ServerMessage {
  const result: CalcResult = {
    version,
    changes: [],
    results: {},
    affectedCount: 0,
    cyclePaths: [],
    recalculatedKeys: [],
  };
  return { type: 'broadcast', version, spreadsheetId: 'ss1', result, originClientId: 'other' };
}

function ack(version: number, batchId: string): ServerMessage {
  return {
    type: 'ack',
    version,
    spreadsheetId: 'ss1',
    batchId,
    result: { version, changes: [], results: {}, affectedCount: 0, cyclePaths: [], recalculatedKeys: [] },
  };
}

function snapshot(version: number) {
  return {
    type: 'snapshot' as const,
    version,
    spreadsheetId: 'ss1',
    snapshot: { version, cells: {}, graph: { dependencies: {} }, sheets: [] } as CalcEngineSnapshot,
    serverTime: Date.now(),
  };
}

describe('VersionController', () => {
  it('rejects stale broadcasts (version <= current)', () => {
    const vc = createVersionController();
    markApplied(vc, 5);
    expect(shouldApplyMessage(vc, broadcast(5)).apply).toBe(false);
    expect(shouldApplyMessage(vc, broadcast(4)).apply).toBe(false);
    expect(shouldApplyMessage(vc, broadcast(6)).apply).toBe(true);
  });

  it('rejects duplicate broadcasts (already applied version)', () => {
    const vc = createVersionController();
    const msg = broadcast(3);
    expect(shouldApplyMessage(vc, msg).apply).toBe(true);
    markApplied(vc, 3);
    expect(shouldApplyMessage(vc, msg).apply).toBe(false);
  });

  it('applies out-of-order messages only when newer, keeping monotonic currentVersion', () => {
    const vc = createVersionController();
    const m3 = broadcast(3);
    const m5 = broadcast(5);
    const m4 = broadcast(4);

    expect(shouldApplyMessage(vc, m5).apply).toBe(true);
    markApplied(vc, 5);
    expect(vc.currentVersion).toBe(5);

    expect(shouldApplyMessage(vc, m4).apply).toBe(false);
    expect(shouldApplyMessage(vc, m3).apply).toBe(false);
  });

  it('tracks pending batches and removes them on ack', () => {
    const vc = createVersionController();
    addPending(vc, { batchId: 'b1', baseVersion: 0, changes: [] });
    addPending(vc, { batchId: 'b2', baseVersion: 0, changes: [] });
    expect(vc.pending.length).toBe(2);
    removePending(vc, 'b1');
    expect(vc.pending.length).toBe(1);
    expect(vc.pending[0].batchId).toBe('b2');
  });

  it('on snapshot, rebuilds state and rebases pending batches to new baseVersion', () => {
    const vc = createVersionController();
    addPending(vc, { batchId: 'b1', baseVersion: 0, changes: [] });
    addPending(vc, { batchId: 'b2', baseVersion: 0, changes: [] });

    applySnapshot(vc, snapshot(10).snapshot);
    expect(vc.currentVersion).toBe(10);
    expect(vc.appliedVersions.has(10)).toBe(true);

    const replay = getPendingToReplay(vc);
    expect(replay.length).toBe(2);
    for (const b of replay) {
      expect(b.baseVersion).toBe(10);
    }
  });

  it('snapshot resets applied versions set', () => {
    const vc = createVersionController();
    markApplied(vc, 3);
    markApplied(vc, 4);
    applySnapshot(vc, snapshot(10).snapshot);
    expect(vc.appliedVersions.has(3)).toBe(false);
    expect(vc.appliedVersions.has(10)).toBe(true);
  });

  it('ack for pending batch removes it and advances version', () => {
    const vc = createVersionController();
    addPending(vc, { batchId: 'b1', baseVersion: 0, changes: [] });
    const msg = ack(7, 'b1');
    expect(shouldApplyMessage(vc, msg).apply).toBe(true);
    markApplied(vc, 7);
    removePending(vc, 'b1');
    expect(vc.pending.length).toBe(0);
    expect(vc.currentVersion).toBe(7);
  });

  it('never rolls back version when an older message arrives late', () => {
    const vc = createVersionController();
    markApplied(vc, 10);
    const late = broadcast(8);
    expect(shouldApplyMessage(vc, late).apply).toBe(false);
    expect(vc.currentVersion).toBe(10);
  });
});
