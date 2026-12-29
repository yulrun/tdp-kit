/**
 * Pure cell & range addressing utilities for spreadsheets.
 * Zero React / DOM dependencies.
 */

import type { SCellRef, SRangeRef } from '../../types/sheets';

export const MAX_EXCEL_ROWS = 1_048_576;
export const MAX_EXCEL_COLS = 16_384;

const CELL_KEY_RE = /^(\d+):(\d+)$/;
const A1_CELL_RE = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})$/;
const FORMULA_REF_RE =
  /(?:'(?:[^']|'')*'!|[A-Za-z0-9_.\u0080-\uFFFF]+!)?(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_(])/g;

/** Converts a 0-based column index to Excel column letters (0 -> "A", 25 -> "Z", 26 -> "AA"). */
export function colToLetter(col: number): string {
  if (!Number.isInteger(col) || col < 0) {
    throw new Error(`Invalid column index: ${col}`);
  }
  let n = col;
  let result = '';
  while (n >= 0) {
    result = String.fromCharCode((n % 26) + 65) + result;
    n = Math.floor(n / 26) - 1;
  }
  return result;
}

/** Converts Excel column letters to a 0-based column index ("A" -> 0, "AA" -> 26). */
export function letterToCol(letters: string): number {
  const clean = letters.trim().toUpperCase();
  if (!/^[A-Z]{1,3}$/.test(clean)) {
    throw new Error(`Invalid column letters: "${letters}"`);
  }
  let result = 0;
  for (let i = 0; i < clean.length; i += 1) {
    result = result * 26 + (clean.charCodeAt(i) - 64);
  }
  return result - 1;
}

/** Sparse cell map key for a 0-based `(row, col)` coordinate. */
export function cellKey(row: number, col: number): string {
  return `${row}:${col}`;
}

/** Parses a `"row:col"` cell map key into `{ row, col }`. Returns `null` if invalid. */
export function parseCellKey(key: string): SCellRef | null {
  const match = CELL_KEY_RE.exec(key);
  if (!match) return null;
  const row = Number(match[1]);
  const col = Number(match[2]);
  if (!Number.isSafeInteger(row) || !Number.isSafeInteger(col)) return null;
  return { row, col };
}

/** Formats a 0-based `(row, col)` coordinate into A1 notation. */
export function formatA1(row: number, col: number, absCol = false, absRow = false): string {
  const colPrefix = absCol ? '$' : '';
  const rowPrefix = absRow ? '$' : '';
  return `${colPrefix}${colToLetter(col)}${rowPrefix}${row + 1}`;
}

/** Parses an A1 cell reference (optionally with `$` anchors) into 0-based `{ row, col }`. */
export function parseA1(ref: string): SCellRef | null {
  const match = A1_CELL_RE.exec(ref.trim());
  if (!match) return null;
  const col = letterToCol(match[2]);
  const row = Number(match[4]) - 1;
  if (!Number.isInteger(row) || row < 0 || row >= MAX_EXCEL_ROWS) return null;
  if (col < 0 || col >= MAX_EXCEL_COLS) return null;
  return { row, col };
}

/** Normalizes a range so `startRow <= endRow` and `startCol <= endCol`. */
export function normalizeRange(range: SRangeRef): SRangeRef {
  return {
    startRow: Math.min(range.startRow, range.endRow),
    startCol: Math.min(range.startCol, range.endCol),
    endRow: Math.max(range.startRow, range.endRow),
    endCol: Math.max(range.startCol, range.endCol),
  };
}

/** Parses an A1 range string (`"A1:C5"` or single cell `"B2"`). */
export function parseRangeA1(ref: string): SRangeRef | null {
  const clean = ref.trim();
  if (!clean) return null;
  const parts = clean.split(':');
  if (parts.length === 1) {
    const cell = parseA1(parts[0]);
    if (!cell) return null;
    return {
      startRow: cell.row,
      startCol: cell.col,
      endRow: cell.row,
      endCol: cell.col,
    };
  }
  if (parts.length !== 2) return null;
  const start = parseA1(parts[0]);
  const end = parseA1(parts[1]);
  if (!start || !end) return null;
  return normalizeRange({
    startRow: start.row,
    startCol: start.col,
    endRow: end.row,
    endCol: end.col,
  });
}

/** Formats a 0-based `SRangeRef` into A1 notation (`"A1:C5"` or `"A1"` for 1×1). */
export function formatRangeA1(range: SRangeRef): string {
  const norm = normalizeRange(range);
  const start = formatA1(norm.startRow, norm.startCol);
  if (norm.startRow === norm.endRow && norm.startCol === norm.endCol) {
    return start;
  }
  return `${start}:${formatA1(norm.endRow, norm.endCol)}`;
}

/** Expands a range into an array of `{ row, col }` coordinates (row-major). */
export function expandRange(range: SRangeRef): SCellRef[] {
  const norm = normalizeRange(range);
  const refs: SCellRef[] = [];
  for (let r = norm.startRow; r <= norm.endRow; r += 1) {
    for (let c = norm.startCol; c <= norm.endCol; c += 1) {
      refs.push({ row: r, col: c });
    }
  }
  return refs;
}

/** Checks whether a 0-based `(row, col)` cell lies inside `range` (inclusive). */
export function isCellInRange(row: number, col: number, range: SRangeRef): boolean {
  const norm = normalizeRange(range);
  return (
    row >= norm.startRow &&
    row <= norm.endRow &&
    col >= norm.startCol &&
    col <= norm.endCol
  );
}

/**
 * Shifts relative A1 cell references in a formula string by `(rowDelta, colDelta)`
 * while honoring `$` absolute anchors and skipping double-quoted string literals.
 * Used for OOXML shared-formula expansion and copy/paste formula translation.
 */
export function shiftFormulaRefs(formula: string, rowDelta: number, colDelta: number): string {
  if (rowDelta === 0 && colDelta === 0) return formula;

  // Split around double-quoted string literals (preserving escaped "")
  let out = '';
  let i = 0;
  let segmentStart = 0;
  while (i < formula.length) {
    if (formula[i] === '"') {
      if (i > segmentStart) {
        out += shiftFormulaSegment(formula.slice(segmentStart, i), rowDelta, colDelta);
      }
      const strStart = i;
      i += 1;
      while (i < formula.length) {
        if (formula[i] === '"') {
          if (formula[i + 1] === '"') {
            i += 2;
            continue;
          }
          i += 1;
          break;
        }
        i += 1;
      }
      out += formula.slice(strStart, i);
      segmentStart = i;
      continue;
    }
    i += 1;
  }
  if (segmentStart < formula.length) {
    out += shiftFormulaSegment(formula.slice(segmentStart), rowDelta, colDelta);
  }
  return out;
}

function shiftFormulaSegment(segment: string, rowDelta: number, colDelta: number): string {
  return segment.replace(
    FORMULA_REF_RE,
    (fullMatch, absCol: string, colLetters: string, absRow: string, rowDigits: string, offset: number) => {
      // Avoid matching suffixes inside identifiers like `LOG10` or `ATAN2`
      if (offset > 0) {
        const prev = segment[offset - 1];
        if (/[A-Za-z0-9_.]/.test(prev) && !fullMatch.includes('!')) {
          return fullMatch;
        }
      }

      let col: number;
      try {
        col = letterToCol(colLetters);
      } catch {
        return fullMatch;
      }
      const row = Number(rowDigits) - 1;
      if (col < 0 || col >= MAX_EXCEL_COLS || row < 0 || row >= MAX_EXCEL_ROWS) {
        return fullMatch;
      }

      const bangIdx = fullMatch.lastIndexOf('!');
      const sheetPrefix = bangIdx >= 0 ? fullMatch.slice(0, bangIdx + 1) : '';
      const nextCol = absCol ? col : Math.max(0, Math.min(MAX_EXCEL_COLS - 1, col + colDelta));
      const nextRow = absRow ? row : Math.max(0, Math.min(MAX_EXCEL_ROWS - 1, row + rowDelta));

      return `${sheetPrefix}${formatA1(nextRow, nextCol, Boolean(absCol), Boolean(absRow))}`;
    },
  );
}
