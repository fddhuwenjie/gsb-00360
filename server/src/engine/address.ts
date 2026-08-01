/**
 * Stable cell addressing for the incremental calculation engine.
 *
 * Node keys are ALWAYS `sheetId::address` (e.g. `sheet1::A1`). The stable
 * sheetId — never the human-facing sheet display name — is the primary key,
 * so renaming a sheet never invalidates the dependency graph.
 */

export type NodeKey = string; // `${sheetId}::${address}` e.g. "sheet1::A1"

export interface CellAddress {
  row: number; // 0-based
  col: number; // 0-based
}

/** Column index -> letters. 0 -> A, 25 -> Z, 26 -> AA. */
export function colIndexToLetter(index: number): string {
  let letter = '';
  let i = index;
  while (i >= 0) {
    letter = String.fromCharCode(65 + (i % 26)) + letter;
    i = Math.floor(i / 26) - 1;
  }
  return letter;
}

/** Letters -> column index. A -> 0, Z -> 25, AA -> 26. */
export function letterToColIndex(letter: string): number {
  let index = 0;
  for (let i = 0; i < letter.length; i++) {
    index = index * 26 + (letter.charCodeAt(i) - 64);
  }
  return index - 1;
}

/** "A1" -> { row: 0, col: 0 }. Throws on malformed input. */
export function addressToPosition(address: string): CellAddress {
  const match = /^([A-Z]+)(\d+)$/.exec(address);
  if (!match) {
    throw new Error(`Invalid cell address: ${address}`);
  }
  return {
    col: letterToColIndex(match[1]),
    row: parseInt(match[2], 10) - 1,
  };
}

/** { row: 0, col: 0 } -> "A1". */
export function positionToAddress(row: number, col: number): string {
  return `${colIndexToLetter(col)}${row + 1}`;
}

/** Compose the stable node key from a sheetId + A1-style address. */
export function makeKey(sheetId: string, address: string): NodeKey {
  return `${sheetId}::${address}`;
}

/** Split a node key back into its stable sheetId and address parts. */
export function splitKey(key: NodeKey): { sheetId: string; address: string } {
  const idx = key.indexOf('::');
  if (idx < 0) {
    throw new Error(`Invalid node key: ${key}`);
  }
  return { sheetId: key.slice(0, idx), address: key.slice(idx + 2) };
}

/** Expand a range like "A1:B3" into the list of contained addresses. */
export function expandRange(startAddr: string, endAddr: string): string[] {
  const start = addressToPosition(startAddr);
  const end = addressToPosition(endAddr);
  const minRow = Math.min(start.row, end.row);
  const maxRow = Math.max(start.row, end.row);
  const minCol = Math.min(start.col, end.col);
  const maxCol = Math.max(start.col, end.col);
  const cells: string[] = [];
  for (let r = minRow; r <= maxRow; r++) {
    for (let c = minCol; c <= maxCol; c++) {
      cells.push(positionToAddress(r, c));
    }
  }
  return cells;
}

/** True if `address` (e.g. "B2") falls inside the rectangle startAddr:endAddr. */
export function rangeContains(startAddr: string, endAddr: string, address: string): boolean {
  const start = addressToPosition(startAddr);
  const end = addressToPosition(endAddr);
  const pos = addressToPosition(address);
  const minRow = Math.min(start.row, end.row);
  const maxRow = Math.max(start.row, end.row);
  const minCol = Math.min(start.col, end.col);
  const maxCol = Math.max(start.col, end.col);
  return pos.row >= minRow && pos.row <= maxRow && pos.col >= minCol && pos.col <= maxCol;
}
