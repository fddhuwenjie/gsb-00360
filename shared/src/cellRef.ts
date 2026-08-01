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

export function cellRefToPosition(ref: string): { row: number; col: number } {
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

export function isValidCellRef(ref: string, maxRow = 100000, maxCol = 100000): boolean {
  try {
    const pos = cellRefToPosition(ref);
    return pos.row >= 0 && pos.row < maxRow && pos.col >= 0 && pos.col < maxCol;
  } catch {
    return false;
  }
}

export interface ParsedRange {
  sheetName?: string;
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

export function parseRangeRef(range: string): ParsedRange {
  let sheetName: string | undefined;
  let rangePart = range;

  const bangIdx = range.lastIndexOf('!');
  if (bangIdx !== -1) {
    let sheetPart = range.substring(0, bangIdx);
    rangePart = range.substring(bangIdx + 1);
    if (sheetPart.startsWith("'") && sheetPart.endsWith("'")) {
      sheetPart = sheetPart.substring(1, sheetPart.length - 1);
    }
    sheetName = sheetPart;
  }

  const parts = rangePart.split(':');
  const start = cellRefToPosition(parts[0]);
  if (parts.length === 1) {
    return {
      sheetName,
      startRow: start.row,
      startCol: start.col,
      endRow: start.row,
      endCol: start.col,
    };
  }
  const end = cellRefToPosition(parts[1]);
  return {
    sheetName,
    startRow: Math.min(start.row, end.row),
    startCol: Math.min(start.col, end.col),
    endRow: Math.max(start.row, end.row),
    endCol: Math.max(start.col, end.col),
  };
}

export function getRangeAddresses(
  startRow: number,
  startCol: number,
  endRow: number,
  endCol: number
): string[] {
  const cells: string[] = [];
  for (let row = startRow; row <= endRow; row++) {
    for (let col = startCol; col <= endCol; col++) {
      cells.push(positionToCellRef(row, col));
    }
  }
  return cells;
}

export function adjustFormulaRef(
  formula: string,
  rowOffset: number,
  colOffset: number,
  maxRow = 50,
  maxCol = 26
): string {
  return formula.replace(/([A-Z]+)(\d+)/g, (match, colLetter, rowNum) => {
    const col = letterToColIndex(colLetter) + colOffset;
    const row = parseInt(rowNum, 10) - 1 + rowOffset + 1;
    if (col < 0 || col >= maxCol || row < 1 || row > maxRow) {
      return match;
    }
    return `${colIndexToLetter(col)}${row}`;
  });
}
