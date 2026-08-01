import type { CalcResult, CellChange } from './types';
import type { CalcEngineSnapshot } from './calcEngine';

export const PROTOCOL_VERSION = 1;

export interface ClientEnvelope {
  type: 'subscribe' | 'batch' | 'unsubscribe';
  spreadsheetId: string;
  clientId: string;
}

export interface SubscribeMessage extends ClientEnvelope {
  type: 'subscribe';
  lastVersion?: number;
}

export interface BatchMessage extends ClientEnvelope {
  type: 'batch';
  batchId: string;
  baseVersion: number;
  changes: CellChange[];
}

export interface UnsubscribeMessage extends ClientEnvelope {
  type: 'unsubscribe';
}

export type ClientMessage = SubscribeMessage | BatchMessage | UnsubscribeMessage;

export interface ServerEnvelope {
  type: 'snapshot' | 'ack' | 'broadcast' | 'error';
  version: number;
}

export interface SnapshotMessage extends ServerEnvelope {
  type: 'snapshot';
  spreadsheetId: string;
  snapshot: CalcEngineSnapshot;
  serverTime: number;
}

export interface AckMessage extends ServerEnvelope {
  type: 'ack';
  spreadsheetId: string;
  batchId: string;
  result: CalcResult;
}

export interface BroadcastMessage extends ServerEnvelope {
  type: 'broadcast';
  spreadsheetId: string;
  result: CalcResult;
  originClientId: string;
}

export interface ErrorMessage extends ServerEnvelope {
  type: 'error';
  message: string;
  batchId?: string;
}

export type ServerMessage =
  | SnapshotMessage
  | AckMessage
  | BroadcastMessage
  | ErrorMessage;

export interface PendingBatch {
  batchId: string;
  baseVersion: number;
  changes: CellChange[];
}

export interface VersionControllerState {
  currentVersion: number;
  appliedVersions: Set<number>;
  pending: PendingBatch[];
  snapshot: CalcEngineSnapshot | null;
}

export function createVersionController(): VersionControllerState {
  return {
    currentVersion: 0,
    appliedVersions: new Set<number>(),
    pending: [],
    snapshot: null,
  };
}

export function shouldApplyMessage(
  state: VersionControllerState,
  message: ServerMessage
): { apply: boolean; reason?: string } {
  if (message.type === 'error') return { apply: false, reason: 'error' };
  if (message.type === 'snapshot') {
    return { apply: true };
  }
  if (message.version <= state.currentVersion) {
    return { apply: false, reason: 'stale' };
  }
  if (state.appliedVersions.has(message.version)) {
    return { apply: false, reason: 'duplicate' };
  }
  return { apply: true };
}

export function markApplied(state: VersionControllerState, version: number): void {
  state.currentVersion = Math.max(state.currentVersion, version);
  state.appliedVersions.add(version);
  if (state.appliedVersions.size > 1000) {
    const sorted = [...state.appliedVersions].sort((a, b) => a - b);
    const keep = sorted.slice(-500);
    state.appliedVersions = new Set(keep);
  }
}

export function addPending(state: VersionControllerState, batch: PendingBatch): void {
  state.pending.push(batch);
}

export function removePending(state: VersionControllerState, batchId: string): void {
  state.pending = state.pending.filter((b) => b.batchId !== batchId);
}

export function getPendingToReplay(state: VersionControllerState): PendingBatch[] {
  return state.pending.map((b) => ({ ...b, baseVersion: state.currentVersion }));
}

export function applySnapshot(state: VersionControllerState, snapshot: CalcEngineSnapshot): void {
  state.snapshot = snapshot;
  state.currentVersion = snapshot.version;
  state.appliedVersions = new Set<number>([snapshot.version]);
  state.pending = state.pending.map((b) => ({ ...b, baseVersion: snapshot.version }));
}
