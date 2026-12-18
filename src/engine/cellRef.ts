export function colIndexToLetters(colIndex: number): string {
  let n = colIndex + 1;
  let result = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result || 'A';
}

export function lettersToColIndex(letters: string): number {
  const upper = letters.trim().toUpperCase();
  let col = 0;
  for (let i = 0; i < upper.length; i++) {
    const code = upper.charCodeAt(i);
    if (code < 65 || code > 90) return -1;
    col = col * 26 + (code - 64);
  }
  return col - 1;
}

export function makeCellKey(row: number, col: number): string {
  return `${row}:${col}`;
}

export function formatA1Address(row: number, col: number): string {
  return `${colIndexToLetters(col)}${row + 1}`;
}

export function parseA1Address(address: string): { row: number; col: number } | null {
  const cleaned = address.replace(/\$/g, '').trim();
  const match = /^([A-Za-z]+)(\d+)$/.exec(cleaned);
  if (!match) return null;
  const col = lettersToColIndex(match[1] ?? '');
  const row = Number.parseInt(match[2] ?? '', 10) - 1;
  if (col < 0 || Number.isNaN(row) || row < 0) return null;
  return { row, col };
}

export interface ParsedRange {
  sheetName?: string;
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

export function parseA1Range(input: string): ParsedRange | null {
  const trimmed = input.trim();
  if (!trimmed) return null;
  let sheetName: string | undefined;
  let rangePart = trimmed;
  const bangIdx = trimmed.indexOf('!');
  if (bangIdx !== -1) {
    sheetName = trimmed.slice(0, bangIdx).replace(/^'|'$/g, '').trim();
    rangePart = trimmed.slice(bangIdx + 1).trim();
  }
  const parts = rangePart.split(':');
  if (parts.length === 1) {
    const single = parseA1Address(parts[0] ?? '');
    if (!single) return null;
    return {
      sheetName,
      startRow: single.row,
      startCol: single.col,
      endRow: single.row,
      endCol: single.col,
    };
  }
  if (parts.length !== 2) return null;
  const start = parseA1Address(parts[0] ?? '');
  const end = parseA1Address(parts[1] ?? '');
  if (!start || !end) return null;
  return {
    sheetName,
    startRow: Math.min(start.row, end.row),
    startCol: Math.min(start.col, end.col),
    endRow: Math.max(start.row, end.row),
    endCol: Math.max(start.col, end.col),
  };
}
