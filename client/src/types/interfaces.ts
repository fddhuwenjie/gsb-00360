export interface Cell {
  value: string;
  formula: string | null;
}

export interface Format {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string;
  bgColor?: string;
  fontSize?: number;
  fontFamily?: string;
  textAlign?: 'left' | 'center' | 'right';
  numberFormat?: 'general' | '#,##0' | '#,##0.00' | '0%' | '0.00%' | '¥#,##0' | '¥#,##0.00' | 'yyyy-mm-dd' | 'yyyy/mm/dd' | 'mm/dd/yyyy';
}

export interface MergedCell {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

export interface Chart {
  id: string;
  type: 'bar' | 'line' | 'pie';
  sheetId: string;
  range: string;
  title: string;
  position: { x: number; y: number };
  size: { width: number; height: number };
}

export type ConditionFormatType = 'greaterThan' | 'lessThan' | 'equal' | 'between' | 'contains';

export interface ConditionFormat {
  id: string;
  type: ConditionFormatType;
  range: string;
  values: string[];
  bgColor?: string;
  fontColor?: string;
  priority: number;
}

export type ValidationType = 'number' | 'textLength' | 'list' | 'date';

export interface DataValidation {
  type: ValidationType;
  min?: string;
  max?: string;
  options?: string[];
  errorMessage?: string;
}

export interface Comment {
  id: string;
  author: string;
  content: string;
  createdAt: string;
  updatedAt: string;
}

export interface Sheet {
  id: string;
  name: string;
  index: number;
  cells: Record<string, Cell>;
  formats: Record<string, Format>;
  mergedCells: MergedCell[];
  columnWidths: Record<string, number>;
  rowHeights: Record<string, number>;
  frozenRows: number;
  frozenCols: number;
  charts: Chart[];
  conditionFormats: ConditionFormat[];
  dataValidations: Record<string, DataValidation>;
  comments: Record<string, Comment>;
}

export interface SpreadsheetData {
  sheets: Sheet[];
}

export interface Spreadsheet {
  id: string;
  name: string;
  data: SpreadsheetData;
  created_at?: string;
  updated_at?: string;
}

export interface CellPosition {
  row: number;
  col: number;
}

export interface CellRange {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
  sheetId?: string;
}

export interface Selection {
  start: CellPosition;
  end: CellPosition;
}

export interface HistoryState {
  sheets: Sheet[];
  activeSheetId: string;
}

export interface FormulaError {
  message: string;
  type: 'circular' | 'parse' | 'reference' | 'value';
}
