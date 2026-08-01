import type { CellPosition, CellRange, Format, ConditionFormat, DataValidation, Sheet } from '../types';
import { ROW_COUNT, COL_COUNT, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from '../types';

export function colIndexToLetter(index: number): string {
  let letter = '';
  let i = index;
  while (i >= 0) {
    letter = String.fromCharCode(65 + (i % 26)) + letter;
    i = Math.floor(i / 26) - 1;
  }
  return letter;
}

export function letterToColIndex(letter: string): number {
  let index = 0;
  for (let i = 0; i < letter.length; i++) {
    index = index * 26 + (letter.charCodeAt(i) - 64);
  }
  return index - 1;
}

export function cellRefToPosition(ref: string): CellPosition {
  const match = ref.match(/^([A-Z]+)(\d+)$/);
  if (!match) {
    throw new Error(`Invalid cell reference: ${ref}`);
  }
  return {
    col: letterToColIndex(match[1]),
    row: parseInt(match[2], 10) - 1,
  };
}

export function positionToCellRef(row: number, col: number): string {
  return `${colIndexToLetter(col)}${row + 1}`;
}

export function parseRange(range: string): CellRange {
  const parts = range.split('!');
  let sheetId: string | undefined;
  let rangePart: string;
  
  if (parts.length === 2) {
    sheetId = parts[0];
    rangePart = parts[1];
  } else {
    rangePart = range;
  }
  
  const [start, end] = rangePart.split(':');
  const startPos = cellRefToPosition(start);
  
  if (end) {
    const endPos = cellRefToPosition(end);
    return {
      startRow: Math.min(startPos.row, endPos.row),
      startCol: Math.min(startPos.col, endPos.col),
      endRow: Math.max(startPos.row, endPos.row),
      endCol: Math.max(startPos.col, endPos.col),
      sheetId,
    };
  }
  
  return {
    startRow: startPos.row,
    startCol: startPos.col,
    endRow: startPos.row,
    endCol: startPos.col,
    sheetId,
  };
}

export function getRangeCells(range: string): string[] {
  const parsed = parseRange(range);
  const cells: string[] = [];
  
  for (let row = parsed.startRow; row <= parsed.endRow; row++) {
    for (let col = parsed.startCol; col <= parsed.endCol; col++) {
      cells.push(positionToCellRef(row, col));
    }
  }
  
  return cells;
}

export function isValidCellRef(ref: string): boolean {
  try {
    const pos = cellRefToPosition(ref);
    return pos.row >= 0 && pos.row < ROW_COUNT && pos.col >= 0 && pos.col < COL_COUNT;
  } catch {
    return false;
  }
}

export function adjustFormulaRef(formula: string, rowOffset: number, colOffset: number): string {
  return formula.replace(/([A-Z]+)(\d+)/g, (match, colLetter, rowNum) => {
    const col = letterToColIndex(colLetter) + colOffset;
    const row = parseInt(rowNum, 10) + rowOffset;
    if (col < 0 || col >= COL_COUNT || row < 1 || row > ROW_COUNT) {
      return match;
    }
    return `${colIndexToLetter(col)}${row}`;
  });
}

export function formatValue(value: string, format?: Format): string {
  if (!format || !format.numberFormat || format.numberFormat === 'general') {
    return value;
  }
  
  const num = parseFloat(value);
  if (isNaN(num)) {
    return value;
  }
  
  switch (format.numberFormat) {
    case '#,##0':
      return num.toLocaleString('en-US', { maximumFractionDigits: 0 });
    case '#,##0.00':
      return num.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    case '0%':
      return `${Math.round(num * 100)}%`;
    case '0.00%':
      return `${(num * 100).toFixed(2)}%`;
    case '¥#,##0':
      return `¥${num.toLocaleString('en-US', { maximumFractionDigits: 0 })}`;
    case '¥#,##0.00':
      return `¥${num.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    case 'yyyy-mm-dd': {
      const date = new Date(value);
      if (!isNaN(date.getTime())) {
        return date.toISOString().split('T')[0];
      }
      return value;
    }
    case 'yyyy/mm/dd': {
      const date = new Date(value);
      if (!isNaN(date.getTime())) {
        return date.toISOString().split('T')[0].replace(/-/g, '/');
      }
      return value;
    }
    case 'mm/dd/yyyy': {
      const date = new Date(value);
      if (!isNaN(date.getTime())) {
        const month = String(date.getMonth() + 1).padStart(2, '0');
        const day = String(date.getDate()).padStart(2, '0');
        return `${month}/${day}/${date.getFullYear()}`;
      }
      return value;
    }
    default:
      return value;
  }
}

export function getColumnWidth(colWidths: Record<string, number>, col: number): number {
  return colWidths[col.toString()] ?? DEFAULT_COL_WIDTH;
}

export function getRowHeight(rowHeights: Record<string, number>, row: number): number {
  return rowHeights[row.toString()] ?? DEFAULT_ROW_HEIGHT;
}

export function isInMergedCell(row: number, col: number, mergedCells: { startRow: number; startCol: number; endRow: number; endCol: number }[]): { isMerged: boolean; isMain: boolean; mergeInfo?: { startRow: number; startCol: number; endRow: number; endCol: number } } {
  for (const merge of mergedCells) {
    if (row >= merge.startRow && row <= merge.endRow && col >= merge.startCol && col <= merge.endCol) {
      return {
        isMerged: true,
        isMain: row === merge.startRow && col === merge.startCol,
        mergeInfo: merge,
      };
    }
  }
  return { isMerged: false, isMain: false };
}

export function cloneSheets(sheets: any[]): any[] {
  return JSON.parse(JSON.stringify(sheets));
}

export function evaluateConditionFormat(
  cellValue: string,
  condition: ConditionFormat
): boolean {
  const value = cellValue;
  const numValue = parseFloat(value);

  switch (condition.type) {
    case 'greaterThan': {
      const threshold = parseFloat(condition.values[0]);
      return !isNaN(numValue) && numValue > threshold;
    }
    case 'lessThan': {
      const threshold = parseFloat(condition.values[0]);
      return !isNaN(numValue) && numValue < threshold;
    }
    case 'equal': {
      const compareValue = condition.values[0];
      const numCompare = parseFloat(compareValue);
      if (!isNaN(numValue) && !isNaN(numCompare)) {
        return numValue === numCompare;
      }
      return value === compareValue;
    }
    case 'between': {
      const min = parseFloat(condition.values[0]);
      const max = parseFloat(condition.values[1]);
      return !isNaN(numValue) && numValue >= min && numValue <= max;
    }
    case 'contains': {
      const keyword = condition.values[0].toLowerCase();
      return value.toLowerCase().includes(keyword);
    }
    default:
      return false;
  }
}

export function getCellConditionFormat(
  sheet: Sheet,
  cellRef: string,
  cellValue: string
): { bgColor?: string; fontColor?: string } {
  const formats: { bgColor?: string; fontColor?: string } = {};

  const sortedConditions = [...sheet.conditionFormats].sort(
    (a, b) => b.priority - a.priority
  );

  for (const condition of sortedConditions) {
    const cellsInRange = getRangeCells(condition.range);
    if (cellsInRange.includes(cellRef)) {
      if (evaluateConditionFormat(cellValue, condition)) {
        if (condition.bgColor) {
          formats.bgColor = condition.bgColor;
        }
        if (condition.fontColor) {
          formats.fontColor = condition.fontColor;
        }
        break;
      }
    }
  }

  return formats;
}

export function validateCellValue(
  value: string,
  validation: DataValidation
): { valid: boolean; errorMessage?: string } {
  switch (validation.type) {
    case 'number': {
      const numValue = parseFloat(value);
      if (isNaN(numValue)) {
        return {
          valid: false,
          errorMessage: validation.errorMessage || '请输入有效的数字',
        };
      }
      if (validation.min !== undefined && numValue < parseFloat(validation.min)) {
        return {
          valid: false,
          errorMessage: validation.errorMessage || `数值不能小于 ${validation.min}`,
        };
      }
      if (validation.max !== undefined && numValue > parseFloat(validation.max)) {
        return {
          valid: false,
          errorMessage: validation.errorMessage || `数值不能大于 ${validation.max}`,
        };
      }
      return { valid: true };
    }
    case 'textLength': {
      const length = value.length;
      if (validation.min !== undefined && length < parseInt(validation.min, 10)) {
        return {
          valid: false,
          errorMessage:
            validation.errorMessage || `文本长度不能小于 ${validation.min}`,
        };
      }
      if (validation.max !== undefined && length > parseInt(validation.max, 10)) {
        return {
          valid: false,
          errorMessage:
            validation.errorMessage || `文本长度不能大于 ${validation.max}`,
        };
      }
      return { valid: true };
    }
    case 'list': {
      if (!validation.options || validation.options.length === 0) {
        return { valid: true };
      }
      if (!validation.options.includes(value)) {
        return {
          valid: false,
          errorMessage:
            validation.errorMessage ||
            `请从下拉列表中选择有效值: ${validation.options.join(', ')}`,
        };
      }
      return { valid: true };
    }
    case 'date': {
      const dateValue = new Date(value);
      if (isNaN(dateValue.getTime())) {
        return {
          valid: false,
          errorMessage: validation.errorMessage || '请输入有效的日期 (YYYY-MM-DD)',
        };
      }
      if (validation.min !== undefined) {
        const minDate = new Date(validation.min);
        if (dateValue < minDate) {
          return {
            valid: false,
            errorMessage:
              validation.errorMessage || `日期不能早于 ${validation.min}`,
          };
        }
      }
      if (validation.max !== undefined) {
        const maxDate = new Date(validation.max);
        if (dateValue > maxDate) {
          return {
            valid: false,
            errorMessage:
              validation.errorMessage || `日期不能晚于 ${validation.max}`,
          };
        }
      }
      return { valid: true };
    }
    default:
      return { valid: true };
  }
}
