import { MergedRange, SelectionRange } from '../types/spreadsheet';

export function colIndexToLetter(col: number): string {
  let letter = '';
  let n = col;
  while (n >= 0) {
    letter = String.fromCharCode((n % 26) + 65) + letter;
    n = Math.floor(n / 26) - 1;
  }
  return letter;
}

export function letterToColIndex(letters: string): number {
  let col = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    col = col * 26 + (upper.charCodeAt(i) - 64);
  }
  return col - 1;
}

export function cellKey(row: number, col: number): string {
  return `${row},${col}`;
}

export function parseCellKey(key: string): { row: number; col: number } {
  const [r, c] = key.split(',').map(Number);
  return { row: r, col: c };
}

export function coordsToAddress(row: number, col: number, absRow = false, absCol = false): string {
  return `${absCol ? '$' : ''}${colIndexToLetter(col)}${absRow ? '$' : ''}${row + 1}`;
}

export function addressToCoords(
  addr: string
): { row: number; col: number; absRow: boolean; absCol: boolean } | null {
  const match = addr.trim().match(/^(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]*)$/);
  if (!match) return null;
  const absCol = match[1] === '$';
  const col = letterToColIndex(match[2]);
  const absRow = match[3] === '$';
  const row = parseInt(match[4], 10) - 1;
  if (row < 0 || col < 0) return null;
  return { row, col, absRow, absCol };
}

export function normalizeRange(range: SelectionRange): SelectionRange {
  return {
    startRow: Math.min(range.startRow, range.endRow),
    startCol: Math.min(range.startCol, range.endCol),
    endRow: Math.max(range.startRow, range.endRow),
    endCol: Math.max(range.startCol, range.endCol),
  };
}

export function rangeToA1(range: SelectionRange): string {
  const norm = normalizeRange(range);
  const start = coordsToAddress(norm.startRow, norm.startCol);
  if (norm.startRow === norm.endRow && norm.startCol === norm.endCol) {
    return start;
  }
  return `${start}:${coordsToAddress(norm.endRow, norm.endCol)}`;
}

export function parseA1Range(text: string): SelectionRange | null {
  const parts = text.trim().split(':');
  if (parts.length === 1) {
    const c = addressToCoords(parts[0]);
    if (!c) return null;
    return { startRow: c.row, startCol: c.col, endRow: c.row, endCol: c.col };
  }
  if (parts.length === 2) {
    const c1 = addressToCoords(parts[0]);
    const c2 = addressToCoords(parts[1]);
    if (!c1 || !c2) return null;
    return normalizeRange({
      startRow: c1.row,
      startCol: c1.col,
      endRow: c2.row,
      endCol: c2.col,
    });
  }
  return null;
}

export function isCellInRange(row: number, col: number, range: SelectionRange): boolean {
  const norm = normalizeRange(range);
  return row >= norm.startRow && row <= norm.endRow && col >= norm.startCol && col <= norm.endCol;
}

export function findMergeForCell(
  row: number,
  col: number,
  merges: MergedRange[]
): MergedRange | undefined {
  return merges.find(
    (m) => row >= m.startRow && row <= m.endRow && col >= m.startCol && col <= m.endCol
  );
}

/**
 * Adjusts relative cell references in a formula when copied or dragged by (rowDelta, colDelta).
 * Respects absolute references ($A$1, $A1, A$1) and skips string literals.
 */
export function adjustFormulaReferences(
  formula: string,
  rowDelta: number,
  colDelta: number
): string {
  if (!formula.startsWith('=')) return formula;
  let result = '';
  let inQuotes = false;
  let i = 0;

  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"') {
      inQuotes = !inQuotes;
      result += ch;
      i++;
      continue;
    }
    if (inQuotes) {
      result += ch;
      i++;
      continue;
    }

    // Check if we have a sheet prefix like 'Sheet 1'! or Sheet1!
    const slice = formula.slice(i);
    // Match optional sheet prefix + cell ref
    const refMatch = slice.match(/^(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]*)\b/);
    if (refMatch) {
      // Ensure previous character wasn't alphanumeric (part of a function name like LOG10)
      const prevChar = i > 0 ? formula[i - 1] : '';
      const nextChar = formula[i + refMatch[0].length] || '';
      if (!/[A-Za-z0-9_.]/.test(prevChar) && nextChar !== '(') {
        const absCol = refMatch[1] === '$';
        const colIdx = letterToColIndex(refMatch[2]);
        const absRow = refMatch[3] === '$';
        const rowIdx = parseInt(refMatch[4], 10) - 1;

        const newCol = absCol ? colIdx : Math.max(0, colIdx + colDelta);
        const newRow = absRow ? rowIdx : Math.max(0, rowIdx + rowDelta);

        result += coordsToAddress(newRow, newCol, absRow, absCol);
        i += refMatch[0].length;
        continue;
      }
    }

    result += ch;
    i++;
  }

  return result;
}
