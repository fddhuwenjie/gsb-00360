import type { CellAddress, CellKey } from './types';

export const KEY_SEPARATOR = '::';

export function makeKey(sheetId: string, address: CellAddress): string {
  return `${sheetId}${KEY_SEPARATOR}${address.toUpperCase()}`;
}

export function keyToString(key: CellKey): string {
  return makeKey(key.sheetId, key.address);
}

export function parseKey(fullKey: string): CellKey {
  const idx = fullKey.indexOf(KEY_SEPARATOR);
  if (idx === -1) {
    throw new Error(`Invalid cell key: ${fullKey}`);
  }
  return {
    sheetId: fullKey.substring(0, idx),
    address: fullKey.substring(idx + KEY_SEPARATOR.length),
  };
}

export function displayKey(sheetId: string, address: CellAddress): string {
  return `${sheetId}!${address.toUpperCase()}`;
}
