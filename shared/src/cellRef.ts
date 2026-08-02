export const MAX_ROW = 10000;
export const MAX_COL = 702;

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
  const upper = letter.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    index = index * 26 + (upper.charCodeAt(i) - 64);
  }
  return index - 1;
}

export function isValidCellRef(ref: string): boolean {
  const match = ref.match(/^([A-Z]+)(\d+)$/i);
  if (!match) return false;
  const col = letterToColIndex(match[1]);
  const row = parseInt(match[2], 10) - 1;
  return col >= 0 && col < MAX_COL && row >= 0 && row < MAX_ROW;
}

export function cellRefToPosition(ref: string): { row: number; col: number } {
  const match = ref.match(/^([A-Z]+)(\d+)$/i);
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

export interface ParsedRange {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

export function parseRangeAddress(range: string): ParsedRange {
  const [start, end] = range.split(':');
  const startPos = cellRefToPosition(start);
  if (!end) {
    return { startRow: startPos.row, startCol: startPos.col, endRow: startPos.row, endCol: startPos.col };
  }
  const endPos = cellRefToPosition(end);
  return {
    startRow: Math.min(startPos.row, endPos.row),
    startCol: Math.min(startPos.col, endPos.col),
    endRow: Math.max(startPos.row, endPos.row),
    endCol: Math.max(startPos.col, endPos.col),
  };
}

export function expandRange(range: string): string[] {
  const parsed = parseRangeAddress(range);
  const cells: string[] = [];
  for (let row = parsed.startRow; row <= parsed.endRow; row++) {
    for (let col = parsed.startCol; col <= parsed.endCol; col++) {
      cells.push(positionToCellRef(row, col));
    }
  }
  return cells;
}

export function adjustFormulaRef(formula: string, rowOffset: number, colOffset: number): string {
  return formula.replace(/([A-Z]+)(\d+)/g, (match, colLetter, rowNum) => {
    const col = letterToColIndex(colLetter) + colOffset;
    const row = parseInt(rowNum, 10) + rowOffset;
    if (col < 0 || col >= MAX_COL || row < 1 || row > MAX_ROW) {
      return match;
    }
    return `${colIndexToLetter(col)}${row}`;
  });
}
