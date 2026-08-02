import { CalculationEngine } from './calculationEngine';
import type { BatchAck, BatchOperation, CellKey, SheetLike } from './types';

export interface PendingBatch {
  clientOpId: string;
  baseVersion: number;
  operation: BatchOperation;
  appliedKeys: CellKey[];
}

export class ClientCollabState {
  public engine: CalculationEngine;
  public sheets: SheetLike[];
  private serverVersion: number;
  private pending: PendingBatch[] = [];
  private seenBatchIds = new Set<string>();
  private confirmedClientOpIds = new Set<string>();
  private appliedServerVersions = new Set<number>();

  constructor(sheets: SheetLike[], serverVersion: number) {
    this.engine = new CalculationEngine({ initialVersion: serverVersion });
    this.sheets = JSON.parse(JSON.stringify(sheets));
    this.engine.loadSheets(this.sheets);
    this.engine.recalculateAll();
    this.serverVersion = serverVersion;
  }

  getVersion(): number {
    return this.serverVersion;
  }

  getPendingBatches(): PendingBatch[] {
    return [...this.pending];
  }

  hasPending(clientOpId: string): boolean {
    return this.pending.some((p) => p.clientOpId === clientOpId);
  }

  prepareLocalBatch(op: BatchOperation): { op: BatchOperation; pending: PendingBatch } {
    const clientOpId = op.clientOpId ?? `local-${Date.now()}-${Math.random().toString(36).substring(2)}`;
    const baseVersion = this.serverVersion;
    const appliedKeys: CellKey[] = [];
    const affectedKeys: CellKey[] = [];
    for (const [addr, cell] of Object.entries(op.cells)) {
      const result = this.engine.setCellRaw(op.sheetId, addr, cell);
      appliedKeys.push(result.key);
      affectedKeys.push(...result.affectedDependents);
    }
    const allChanged = Array.from(new Set([...appliedKeys, ...affectedKeys]));
    this.engine.recalculate(allChanged);

    const pending: PendingBatch = {
      clientOpId,
      baseVersion,
      operation: { ...op, clientOpId, baseVersion },
      appliedKeys,
    };
    this.pending.push(pending);

    return { op: pending.operation, pending };
  }

  applyServerAck(ack: BatchAck): { applied: boolean; reason?: string } {
    if (this.seenBatchIds.has(ack.batchId)) {
      return { applied: false, reason: 'duplicate' };
    }
    if (this.appliedServerVersions.has(ack.version)) {
      return { applied: false, reason: 'duplicate-version' };
    }
    if (ack.version <= this.serverVersion && ack.clientOpId && this.confirmedClientOpIds.has(ack.clientOpId)) {
      return { applied: false, reason: 'already-confirmed' };
    }
    if (ack.version < this.serverVersion && !ack.clientOpId) {
      return { applied: false, reason: 'stale' };
    }
    if (ack.version < this.serverVersion && ack.clientOpId && this.confirmedClientOpIds.has(ack.clientOpId)) {
      return { applied: false, reason: 'stale-confirmed' };
    }

    this.seenBatchIds.add(ack.batchId);
    this.appliedServerVersions.add(ack.version);

    if (ack.clientOpId) {
      this.confirmedClientOpIds.add(ack.clientOpId);
    }

    const matchingIndex = ack.clientOpId
      ? this.pending.findIndex((p) => p.clientOpId === ack.clientOpId)
      : -1;

    let remaining: PendingBatch[];
    if (matchingIndex >= 0) {
      remaining = this.pending.slice(matchingIndex + 1);
      this.pending = this.pending.slice(0, matchingIndex);
    } else {
      remaining = this.pending.slice();
      this.pending = [];
    }

    this.applyServerCells(ack);

    if (ack.version > this.serverVersion) {
      this.serverVersion = ack.version;
    }

    const serverChangedKeys = new Set<CellKey>(Object.keys(ack.appliedCells));
    const rebased: PendingBatch[] = [];
    for (const p of remaining) {
      const hasConflict = p.appliedKeys.some((k) => serverChangedKeys.has(k));
      if (hasConflict) {
        continue;
      }
      const keys: CellKey[] = [];
      const affected: CellKey[] = [];
      for (const [addr, cell] of Object.entries(p.operation.cells)) {
        const result = this.engine.setCellRaw(p.operation.sheetId, addr, cell);
        keys.push(result.key);
        affected.push(...result.affectedDependents);
      }
      this.engine.recalculate(Array.from(new Set([...keys, ...affected])));
      rebased.push({ ...p, appliedKeys: keys });
    }
    this.pending = rebased;

    return { applied: true };
  }

  private applyServerCells(ack: BatchAck): void {
    for (const [key, cell] of Object.entries(ack.appliedCells)) {
      const idx = key.indexOf('!');
      const sheetId = key.substring(0, idx);
      const addr = key.substring(idx + 1);
      let sheet = this.sheets.find((s) => s.id === sheetId);
      if (!sheet) {
        sheet = { id: sheetId, name: sheetId, cells: {} };
        this.sheets.push(sheet);
      }
      if (cell.value === '' && cell.formula === null) {
        delete sheet.cells[addr];
      } else {
        sheet.cells[addr] = { value: cell.value, formula: cell.formula };
      }
    }
    this.engine.loadSheets(this.sheets);
    this.engine.recalculateAll();
  }

  reconnectFromSnapshot(snapshot: { version: number; sheets: SheetLike[] }): PendingBatch[] {
    const toReplay = this.pending.slice();
    this.pending = [];
    this.sheets = JSON.parse(JSON.stringify(snapshot.sheets));
    this.engine.loadSheets(this.sheets);
    this.engine.recalculateAll();
    this.serverVersion = snapshot.version;

    const replayed: PendingBatch[] = [];
    for (const p of toReplay) {
      const keys: CellKey[] = [];
      const affected: CellKey[] = [];
      for (const [addr, cell] of Object.entries(p.operation.cells)) {
        const result = this.engine.setCellRaw(p.operation.sheetId, addr, cell);
        keys.push(result.key);
        affected.push(...result.affectedDependents);
      }
      this.engine.recalculate(Array.from(new Set([...keys, ...affected])));
      replayed.push({ ...p, appliedKeys: keys, baseVersion: snapshot.version });
    }
    this.pending = replayed;
    return replayed;
  }

  getValue(key: CellKey): string {
    return this.engine.getValue(key);
  }

  getError(key: CellKey): string | undefined {
    return this.engine.getError(key);
  }
}
