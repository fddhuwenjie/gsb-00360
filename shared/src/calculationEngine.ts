import { DependencyGraph } from './dependencyGraph';
import { FormulaEvaluator, VolatileContext } from './formulaEvaluator';
import { parseFormula } from './formulaParser';
import type {
  Cell,
  CellKey,
  SheetLike,
  CalculationResult,
} from './types';

export interface CalculationEngineOptions {
  initialVersion?: number;
  now?: Date;
}

function escapeRegex(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

export class CalculationEngine {
  public graph: DependencyGraph;
  private sheets = new Map<string, SheetLike>();
  private values = new Map<CellKey, string>();
  private errors = new Map<CellKey, string>();
  private formulaRaw = new Map<CellKey, string>();
  private version: number;
  private cycleKeys = new Set<CellKey>();
  private volatileContext: VolatileContext;

  constructor(opts: CalculationEngineOptions = {}) {
    this.version = opts.initialVersion ?? 0;
    const fixedNow = opts.now ?? new Date();
    this.volatileContext = this.makeVolatileContext(fixedNow);
    this.graph = new DependencyGraph((nameOrId) => {
      const byId = this.sheets.get(nameOrId);
      if (byId) return byId;
      for (const sheet of this.sheets.values()) {
        if (sheet.name === nameOrId) return sheet;
      }
      return undefined;
    });
  }

  private makeVolatileContext(now: Date): VolatileContext {
    return {
      now,
      today: `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`,
    };
  }

  setNow(now: Date): void {
    this.volatileContext = this.makeVolatileContext(now);
  }

  getVersion(): number {
    return this.version;
  }

  setVersion(v: number): void {
    this.version = v;
  }

  loadSheets(sheets: SheetLike[]): void {
    this.sheets.clear();
    this.values.clear();
    this.errors.clear();
    this.formulaRaw.clear();
    for (const key of this.graph.getAllFormulaKeys()) {
      this.graph.removeNode(key);
    }

    for (const sheet of sheets) {
      this.sheets.set(sheet.id, sheet);
      for (const [addr, cell] of Object.entries(sheet.cells)) {
        const key = `${sheet.id}!${addr.toUpperCase()}`;
        this.values.set(key, cell.value);
        if (cell.formula) {
          this.formulaRaw.set(key, cell.formula);
        }
      }
    }

    for (const [key, formula] of this.formulaRaw) {
      const sheetId = key.substring(0, key.indexOf('!'));
      const res = this.graph.setFormula(key, formula, sheetId);
      if (res.error) {
        this.errors.set(key, res.error);
      }
    }
  }

  upsertSheet(sheet: SheetLike): void {
    this.sheets.set(sheet.id, sheet);
  }

  updateSheetName(sheetId: string, name: string): CellKey[] {
    const sheet = this.sheets.get(sheetId);
    if (!sheet) return [];
    const oldName = sheet.name;
    sheet.name = name;

    const affectedFormulas: CellKey[] = [];
    for (const [key, formula] of this.formulaRaw) {
      if (formula && formula.includes(oldName)) {
        const updatedFormula = formula.replace(
          new RegExp(`(?<![A-Za-z0-9_'])${escapeRegex(oldName)}(?=!)`, 'g'),
          name
        );
        if (updatedFormula !== formula) {
          this.formulaRaw.set(key, updatedFormula);
          const cellSheetId = key.substring(0, key.indexOf('!'));
          const addr = key.substring(key.indexOf('!') + 1);
          const cellSheet = this.sheets.get(cellSheetId);
          if (cellSheet?.cells[addr]) {
            cellSheet.cells[addr].formula = updatedFormula;
          }
          affectedFormulas.push(key);
        }
      }
    }

    for (const key of this.graph.getAllFormulaKeys()) {
      const formula = this.formulaRaw.get(key);
      if (formula) {
        const sid = key.substring(0, key.indexOf('!'));
        this.graph.setFormula(key, formula, sid, true);
      }
    }

    return affectedFormulas;
  }

  removeSheet(sheetId: string): void {
    this.sheets.delete(sheetId);
    const prefix = `${sheetId}!`;
    for (const key of Array.from(this.formulaRaw.keys())) {
      if (key.startsWith(prefix)) {
        this.formulaRaw.delete(key);
        this.values.delete(key);
        this.errors.delete(key);
      }
    }
    for (const key of this.graph.getAllFormulaKeys()) {
      if (key.startsWith(prefix)) {
        this.graph.removeNode(key);
      }
    }
  }

  getCell(key: CellKey): { value: string; formula: string | null } {
    return {
      value: this.values.get(key) ?? '',
      formula: this.formulaRaw.get(key) ?? null,
    };
  }

  setCell(sheetId: string, address: string, value: string, formula: string | null): { key: CellKey; affectedDependents: CellKey[] } {
    const upperAddr = address.toUpperCase();
    const key = `${sheetId}!${upperAddr}`;
    const sheet = this.sheets.get(sheetId);
    if (!sheet) {
      throw new Error(`Sheet not found: ${sheetId}`);
    }
    if (!sheet.cells[upperAddr] && !sheet.cells[address]) {
      sheet.cells[upperAddr] = { value, formula };
    } else {
      const existingKey = sheet.cells[upperAddr] ? upperAddr : address;
      sheet.cells[existingKey] = { value, formula };
      if (existingKey !== upperAddr) {
        sheet.cells[upperAddr] = sheet.cells[existingKey];
        delete sheet.cells[existingKey];
      }
    }
    this.values.set(key, value);

    let oldDependents: CellKey[] = [];
    const oldFormula = this.formulaRaw.get(key);
    if (oldFormula && oldFormula !== formula) {
      oldDependents = this.graph.getDependents(key);
    } else if (!formula && this.formulaRaw.has(key)) {
      oldDependents = this.graph.getDependents(key);
    }

    const newDepsBefore = formula ? new Set<string>() : null;
    if (formula) {
      this.formulaRaw.set(key, formula);
      const res = this.graph.setFormula(key, formula, sheetId);
      if (res.error) {
        this.errors.set(key, res.error);
      } else {
        this.errors.delete(key);
      }
    } else {
      if (this.formulaRaw.has(key)) {
        this.formulaRaw.delete(key);
        this.graph.removeNode(key);
      }
      this.errors.delete(key);
    }

    const affectedSet = new Set<CellKey>(oldDependents);
    if (formula) {
      for (const d of this.graph.getDependents(key)) {
        affectedSet.add(d);
      }
    }
    if (newDepsBefore) {
      // no-op, kept for clarity
    }

    return { key, affectedDependents: Array.from(affectedSet) };
  }

  setCellRaw(
    sheetId: string,
    address: string,
    cell: { value: string; formula: string | null }
  ): { key: CellKey; affectedDependents: CellKey[] } {
    return this.setCell(sheetId, address, cell.value, cell.formula);
  }

  private sheetResolver = (nameOrId: string): SheetLike | undefined => {
    const byId = this.sheets.get(nameOrId);
    if (byId) return byId;
    for (const sheet of this.sheets.values()) {
      if (sheet.name === nameOrId) return sheet;
    }
    return undefined;
  };

  private makeReader() {
    return (key: CellKey) => ({
      raw: this.values.get(key) ?? '',
      formula: this.formulaRaw.get(key) ?? null,
      error: this.errors.get(key),
      visiting: false,
    });
  }

  recalculateAll(now?: Date): CalculationResult {
    const start = Date.now();
    if (now) this.setNow(now);

    for (const [key, formula] of this.formulaRaw) {
      const sheetId = key.substring(0, key.indexOf('!'));
      const res = this.graph.setFormula(key, formula, sheetId);
      if (res.error) {
        this.errors.set(key, res.error);
      }
    }

    const allKeys = this.graph.getAllFormulaKeys();
    const { order, cycles } = this.graph.topologicalOrder(allKeys);
    const cycleSet = new Set<CellKey>();
    for (const c of cycles) {
      for (const n of c.nodes) cycleSet.add(n);
    }
    this.cycleKeys = cycleSet;

    const recalculated: CellKey[] = [];
    const changed = new Set<CellKey>();
    const evaluator = new FormulaEvaluator(
      this.makeReader(),
      this.sheetResolver,
      '',
      this.volatileContext
    );

    for (const key of order) {
      const info = this.graph.getFormulaInfo(key)!;
      recalculated.push(key);
      if (info.parseError || cycleSet.has(key)) {
        if (cycleSet.has(key)) {
          this.errors.set(key, '#CIRCULAR!');
        } else if (info.parseError) {
          this.errors.set(key, info.parseError);
        }
        continue;
      }

      let hasErrorDep = false;
      for (const dep of info.dependencies) {
        if (this.errors.get(dep)) {
          hasErrorDep = true;
          break;
        }
      }
      if (hasErrorDep) {
        const depError = info.dependencies
          .map((d) => this.errors.get(d))
          .find((e) => e === '#CIRCULAR!') || '#CIRCULAR!';
        this.errors.set(key, depError);
        continue;
      }

      const parsed = parseFormula(info.formula);
      const cellSheetId = key.substring(0, key.indexOf('!'));
      const result = evaluator.evaluateCell(key, parsed.ast, cellSheetId);
      const oldValue = this.values.get(key);
      const oldError = this.errors.get(key);
      if (result.value !== oldValue || result.error !== oldError) {
        changed.add(key);
      }
      this.values.set(key, result.value);
      if (result.error) {
        this.errors.set(key, result.error);
      } else {
        this.errors.delete(key);
      }
    }

    for (const key of cycleSet) {
      this.errors.set(key, '#CIRCULAR!');
      recalculated.push(key);
    }

    this.version++;
    return {
      values: this.exportValues(),
      errors: this.exportErrors(),
      calculationVersion: this.version,
      recalculatedKeys: recalculated,
      cycles,
      changedKeys: Array.from(changed),
      durationMs: Date.now() - start,
    };
  }

  recalculate(changedKeys: CellKey[], now?: Date): CalculationResult {
    const start = Date.now();
    if (now) this.setNow(now);

    const affectedResult = this.graph.getTransitiveDependents(changedKeys);
    const affectedSet = new Set<CellKey>(affectedResult.keys);
    for (const k of changedKeys) {
      if (this.graph.hasNode(k)) affectedSet.add(k);
    }

    const allKeys = this.graph.getAllFormulaKeys();
    let cycles: { path: CellKey[]; nodes: CellKey[] }[] = [];
    let order: CellKey[];

    if (affectedSet.size > allKeys.length * 0.5) {
      const topo = this.graph.topologicalOrder(allKeys);
      order = topo.order;
      cycles = topo.cycles;
    } else {
      const topo = this.graph.topologicalOrder(Array.from(affectedSet));
      order = topo.order.filter((k) => affectedSet.has(k));
      cycles = topo.cycles;
    }

    const cycleSet = new Set<CellKey>();
    for (const c of cycles) {
      for (const n of c.nodes) cycleSet.add(n);
    }
    this.cycleKeys = cycleSet;

    const recalculated: CellKey[] = [];
    const changed = new Set<CellKey>();
    const evaluator = new FormulaEvaluator(
      this.makeReader(),
      this.sheetResolver,
      '',
      this.volatileContext
    );

    for (const key of order) {
      const info = this.graph.getFormulaInfo(key);
      if (!info) continue;
      recalculated.push(key);
      if (info.parseError) {
        if (this.errors.get(key) !== info.parseError) changed.add(key);
        this.errors.set(key, info.parseError);
        continue;
      }
      if (cycleSet.has(key)) {
        if (this.errors.get(key) !== '#CIRCULAR!') changed.add(key);
        this.errors.set(key, '#CIRCULAR!');
        continue;
      }

      let hasErrorDep = false;
      let depError: string | undefined;
      for (const dep of info.dependencies) {
        const err = this.errors.get(dep);
        if (err) {
          hasErrorDep = true;
          depError = err;
          if (err === '#CIRCULAR!') break;
        }
      }
      if (hasErrorDep) {
        const finalError = depError === '#CIRCULAR!' ? '#CIRCULAR!' : '#CIRCULAR!';
        if (this.errors.get(key) !== finalError) changed.add(key);
        this.errors.set(key, finalError);
        continue;
      }

      const parsed = parseFormula(info.formula);
      const cellSheetId = key.substring(0, key.indexOf('!'));
      const result = evaluator.evaluateCell(key, parsed.ast, cellSheetId);
      const oldValue = this.values.get(key);
      const oldError = this.errors.get(key);
      if (result.value !== oldValue || result.error !== oldError) {
        changed.add(key);
      }
      this.values.set(key, result.value);
      if (result.error) {
        this.errors.set(key, result.error);
      } else {
        this.errors.delete(key);
      }
    }

    for (const key of cycleSet) {
      recalculated.push(key);
      this.errors.set(key, '#CIRCULAR!');
    }

    this.version++;
    return {
      values: this.exportValues(),
      errors: this.exportErrors(),
      calculationVersion: this.version,
      recalculatedKeys: recalculated,
      cycles,
      changedKeys: Array.from(changed),
      durationMs: Date.now() - start,
    };
  }

  private exportValues(): Record<CellKey, string> {
    const result: Record<CellKey, string> = {};
    for (const [k, v] of this.values) {
      result[k] = v;
    }
    return result;
  }

  private exportErrors(): Record<CellKey, string> {
    const result: Record<CellKey, string> = {};
    for (const [k, v] of this.errors) {
      result[k] = v;
    }
    return result;
  }

  getValue(key: CellKey): string {
    return this.values.get(key) ?? '';
  }

  getError(key: CellKey): string | undefined {
    return this.errors.get(key);
  }

  getAllValues(): Record<CellKey, string> {
    return this.exportValues();
  }

  getAllErrors(): Record<CellKey, string> {
    return this.exportErrors();
  }

  getCycleKeys(): CellKey[] {
    return Array.from(this.cycleKeys);
  }

  getGraphSummary(): { nodeCount: number; edgeCount: number; formulaCount: number; volatileCount: number } {
    let nodeCount = 0;
    let edgeCount = 0;
    let volatileCount = 0;
    for (const key of this.graph.getAllFormulaKeys()) {
      nodeCount++;
      const info = this.graph.getFormulaInfo(key);
      if (info) {
        edgeCount += info.dependencies.length;
        if (info.volatile) volatileCount++;
      }
    }
    return { nodeCount, edgeCount, formulaCount: nodeCount, volatileCount };
  }

  getVolatileContextSnapshot(): { nowIso: string; today: string } {
    return {
      nowIso: this.volatileContext.now.toISOString(),
      today: this.volatileContext.today,
    };
  }

  getFormula(key: CellKey): string | null {
    return this.formulaRaw.get(key) ?? null;
  }
}
