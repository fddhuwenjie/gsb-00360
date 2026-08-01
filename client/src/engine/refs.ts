/**
 * 单元格引用与依赖节点工具。
 * 依赖节点的稳定标识为 `${sheetId}!${cellAddress}`，
 * 与工作表显示名无关。
 */

export type NodeId = string;

export interface CellPos {
  row: number; // 0-based
  col: number; // 0-based
}

export interface RangeRef {
  sheetId: string;
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

export function nodeId(sheetId: string, addr: string): NodeId {
  return `${sheetId}!${addr}`;
}

export function parseNodeId(id: NodeId): { sheetId: string; addr: string } {
  const idx = id.indexOf('!');
  return { sheetId: id.slice(0, idx), addr: id.slice(idx + 1) };
}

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

export function addrToPos(addr: string): CellPos {
  const m = addr.match(/^([A-Z]+)(\d+)$/);
  if (!m) throw new Error(`Invalid cell address: ${addr}`);
  return { col: letterToColIndex(m[1]), row: parseInt(m[2], 10) - 1 };
}

export function posToAddr(row: number, col: number): string {
  return `${colIndexToLetter(col)}${row + 1}`;
}

export function isValidAddr(addr: string): boolean {
  return /^[A-Z]+[0-9]+$/.test(addr);
}

export function makeRange(
  sheetId: string,
  startRow: number,
  startCol: number,
  endRow: number,
  endCol: number
): RangeRef {
  return {
    sheetId,
    startRow: Math.min(startRow, endRow),
    startCol: Math.min(startCol, endCol),
    endRow: Math.max(startRow, endRow),
    endCol: Math.max(startCol, endCol),
  };
}

export function rangeContains(range: RangeRef, row: number, col: number): boolean {
  return (
    row >= range.startRow && row <= range.endRow && col >= range.startCol && col <= range.endCol
  );
}

export function* iterateRange(range: RangeRef): Generator<{ row: number; col: number; addr: string }> {
  for (let row = range.startRow; row <= range.endRow; row++) {
    for (let col = range.startCol; col <= range.endCol; col++) {
      yield { row, col, addr: posToAddr(row, col) };
    }
  }
}

export function rangeSize(range: RangeRef): number {
  return (range.endRow - range.startRow + 1) * (range.endCol - range.startCol + 1);
}
