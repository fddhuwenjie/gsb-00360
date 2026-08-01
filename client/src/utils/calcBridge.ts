import {
  CalcEngine,
  type CellChange,
  type SheetInfo,
  makeKey,
} from '@shared/index';
import type { Sheet } from '../types';

export interface CalcSyncResult {
  values: Record<string, string>;
  errors: Record<string, string>;
  affectedCount: number;
  recalculatedKeys: string[];
}

export class CalcBridge {
  private engine: CalcEngine;
  private cellSignatures = new Map<string, string>();

  constructor(engine?: CalcEngine) {
    this.engine = engine ?? new CalcEngine([]);
  }

  getEngine(): CalcEngine {
    return this.engine;
  }

  reset(sheets: Sheet[]): CalcSyncResult {
    const infos: SheetInfo[] = sheets.map((s) => ({ id: s.id, name: s.name }));
    this.engine.setSheets(infos);
    this.engine.clear();
    this.cellSignatures.clear();
    const changes: CellChange[] = [];
    for (const sheet of sheets) {
      for (const [address, cell] of Object.entries(sheet.cells)) {
        changes.push({
          sheetId: sheet.id,
          address,
          value: cell.value,
          formula: cell.formula,
        });
      }
    }
    if (changes.length > 0) {
      this.engine.applyBatch(changes, { now: 1 });
      for (const c of changes) {
        this.cellSignatures.set(
          makeKey(c.sheetId, c.address),
          `${c.formula}|${c.value}`
        );
      }
    }
    this.engine.version = 0;
    return this.snapshot();
  }

  applyChanges(changes: CellChange[]): CalcSyncResult {
    const newChanges = changes.filter((c) => {
      const sig = `${c.formula}|${c.value}`;
      const key = makeKey(c.sheetId, c.address);
      if (this.cellSignatures.get(key) === sig) return false;
      this.cellSignatures.set(key, sig);
      return true;
    });
    if (newChanges.length === 0) {
      return this.snapshot();
    }
    this.engine.applyBatch(newChanges, { now: Date.now() });
    return this.snapshot();
  }

  rebuildFromSheets(sheets: Sheet[]): CalcSyncResult {
    return this.reset(sheets);
  }

  setSheets(sheets: Sheet[]): void {
    this.engine.setSheets(sheets.map((s) => ({ id: s.id, name: s.name })));
  }

  snapshot(): CalcSyncResult {
    const values: Record<string, string> = {};
    const errors: Record<string, string> = {};
    for (const [key, state] of this.engine.cells) {
      if (state.error) {
        errors[key] = state.error;
        values[key] = state.computed;
      } else {
        values[key] = state.computed || state.value;
      }
    }
    return {
      values,
      errors,
      affectedCount: 0,
      recalculatedKeys: [],
    };
  }

  getValue(sheetId: string, address: string): string {
    return this.engine.getComputedValue(sheetId, address);
  }
}
