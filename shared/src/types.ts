export interface Cell {
  value: string;
  formula: string | null;
}

export type CellAddress = string;

export interface CellKey {
  sheetId: string;
  address: CellAddress;
}

export interface CellState {
  value: string;
  formula: string | null;
  computed: string;
  error: string | null;
  version: number;
}

export interface CellChange {
  sheetId: string;
  address: CellAddress;
  value: string;
  formula: string | null;
}

export interface FormulaReference {
  sheetId: string;
  startAddress: CellAddress;
  endAddress: CellAddress;
}

export interface CalcResult {
  version: number;
  changes: CellChange[];
  results: Record<string, { computed: string; error: string | null }>;
  affectedCount: number;
  cyclePaths: string[][];
  recalculatedKeys: string[];
  recalculationOrder: string[];
  beforeStates: Record<string, CellState>;
  afterStates: Record<string, CellState>;
  directChangeKeys: string[];
  isNoOp: boolean;
  volatileNow: number;
  graphSummary: { nodeCount: number; edgeCount: number; formulaNodeCount: number };
}

export interface VolatileContext {
  now: number;
}

export interface SheetInfo {
  id: string;
  name: string;
}

export type SheetNameResolver = (name: string) => string | undefined;

export interface EvaluationHost {
  getCellState(sheetId: string, address: CellAddress): CellState | undefined;
  getSheetName(sheetId: string): string | undefined;
  resolveSheetName(name: string): string | undefined;
  volatile: VolatileContext;
}

export const CIRCULAR_ERROR = '#CIRCULAR!';
export const REF_ERROR = '#REF!';
export const VALUE_ERROR = '#VALUE!';
export const NAME_ERROR = '#NAME?';
export const DIV0_ERROR = '#DIV/0!';
export const NA_ERROR = '#N/A';
