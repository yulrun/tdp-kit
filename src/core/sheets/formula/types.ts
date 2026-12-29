/**
 * Shared AST, value, error, and coercion types for the Excel & Google Sheets formula engine.
 * Pure TypeScript — zero React / DOM dependencies.
 */

import type { SCellErrorCode, SCellValue } from '../../../types/sheets';
import { parseDateString, parseTimeString } from '../dateSerial';

export interface FormulaError {
  kind: 'error';
  code: SCellErrorCode;
}

export interface FormulaMatrix {
  kind: 'array';
  rows: number;
  cols: number;
  values: FormulaScalar[][];
}

export interface FormulaRef {
  kind: 'ref';
  sheetId: string;
  /** Non-empty for 3D sheet spans like `Sheet1:Sheet3!A1`. */
  sheetIds?: string[];
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
  isFullCol?: boolean;
  isFullRow?: boolean;
}

export type FormulaScalar = string | number | boolean | null | FormulaError;
export type FormulaValue = FormulaScalar | FormulaMatrix | FormulaRef;

export type UnaryOp = '+' | '-' | '%';
export type BinaryOp =
  | '+'
  | '-'
  | '*'
  | '/'
  | '^'
  | '&'
  | '='
  | '<>'
  | '<'
  | '<='
  | '>'
  | '>=';

export type FormulaAstNode =
  | { type: 'number'; value: number }
  | { type: 'string'; value: string }
  | { type: 'boolean'; value: boolean }
  | { type: 'error'; code: SCellErrorCode }
  | { type: 'omitted' }
  | {
      type: 'cellRef';
      sheetName?: string;
      endSheetName?: string;
      row: number;
      col: number;
      absRow: boolean;
      absCol: boolean;
    }
  | {
      type: 'rangeRef';
      sheetName?: string;
      endSheetName?: string;
      startRow: number;
      startCol: number;
      endRow: number;
      endCol: number;
      isFullCol?: boolean;
      isFullRow?: boolean;
    }
  | { type: 'name'; name: string }
  | { type: 'array'; rows: FormulaAstNode[][] }
  | { type: 'unary'; op: UnaryOp; operand: FormulaAstNode }
  | { type: 'binary'; op: BinaryOp; left: FormulaAstNode; right: FormulaAstNode }
  | { type: 'call'; name: string; args: FormulaAstNode[] };

export interface SheetBounds {
  maxRow: number; // -1 if empty
  maxCol: number; // -1 if empty
}

export interface FormulaEvalContext {
  currentSheetId: string;
  currentRow: number;
  currentCol: number;
  date1904: boolean;
  now: Date;
  locals: ReadonlyMap<string, FormulaValue>;
  readCell(sheetId: string, row: number, col: number): FormulaScalar;
  isFormulaCell(sheetId: string, row: number, col: number): boolean;
  resolveSheetId(name: string): string | null;
  getSheetName(sheetId: string): string | null;
  resolveSheetSpan(startName: string, endName: string): string[] | null;
  getSheetBounds(sheetId: string): SheetBounds;
  resolveNamedRange(name: string, sheetId: string): { formula: string; sheetId?: string } | null;
  evalNode(node: FormulaAstNode, extraLocals?: ReadonlyMap<string, FormulaValue>): FormulaValue;
}

export function makeError(code: SCellErrorCode): FormulaError {
  return { kind: 'error', code };
}

export function isError(val: unknown): val is FormulaError {
  return (
    val !== null &&
    typeof val === 'object' &&
    'kind' in val &&
    (val as { kind?: unknown }).kind === 'error'
  );
}

export function isArrayValue(val: FormulaValue): val is FormulaMatrix {
  return val !== null && typeof val === 'object' && 'kind' in val && val.kind === 'array';
}

export function isRefValue(val: FormulaValue): val is FormulaRef {
  return val !== null && typeof val === 'object' && 'kind' in val && val.kind === 'ref';
}

export function makeMatrix(values: FormulaScalar[][]): FormulaMatrix {
  const rows = values.length;
  const cols = rows > 0 ? Math.max(...values.map((r) => r.length), 0) : 0;
  const rect: FormulaScalar[][] = values.map((row) => {
    if (row.length === cols) return row;
    const copy = row.slice();
    while (copy.length < cols) copy.push(null);
    return copy;
  });
  return { kind: 'array', rows, cols, values: rect };
}

export function normalizeZero(n: number): number {
  return Object.is(n, -0) || n === 0 ? 0 : n;
}

/** Dereferences a `FormulaRef` into a 2D `FormulaMatrix` using the evaluation context. */
export function refToMatrix(ref: FormulaRef, ctx: FormulaEvalContext): FormulaMatrix {
  if (ref.sheetIds && ref.sheetIds.length > 1) {
    // 3D reference flattened into rows across sheets
    const rows: FormulaScalar[][] = [];
    for (const sid of ref.sheetIds) {
      const bounds = ctx.getSheetBounds(sid);
      const rEnd = ref.isFullCol ? Math.max(ref.startRow, bounds.maxRow) : ref.endRow;
      const cEnd = ref.isFullRow ? Math.max(ref.startCol, bounds.maxCol) : ref.endCol;
      for (let r = ref.startRow; r <= rEnd; r += 1) {
        const line: FormulaScalar[] = [];
        for (let c = ref.startCol; c <= cEnd; c += 1) {
          line.push(ctx.readCell(sid, r, c));
        }
        rows.push(line);
      }
    }
    return makeMatrix(rows.length > 0 ? rows : [[null]]);
  }

  const bounds = ctx.getSheetBounds(ref.sheetId);
  const rStart = ref.startRow;
  const cStart = ref.startCol;
  const rEnd = ref.isFullCol ? Math.max(rStart, bounds.maxRow) : ref.endRow;
  const cEnd = ref.isFullRow ? Math.max(cStart, bounds.maxCol) : ref.endCol;

  if (bounds.maxRow < 0 && (ref.isFullCol || ref.isFullRow)) {
    return makeMatrix([[null]]);
  }

  const rows: FormulaScalar[][] = [];
  for (let r = rStart; r <= rEnd; r += 1) {
    const line: FormulaScalar[] = [];
    for (let c = cStart; c <= cEnd; c += 1) {
      line.push(ctx.readCell(ref.sheetId, r, c));
    }
    rows.push(line);
  }
  return makeMatrix(rows.length > 0 ? rows : [[null]]);
}

/** Converts any `FormulaValue` to a `FormulaMatrix`. */
export function toMatrix(val: FormulaValue, ctx: FormulaEvalContext): FormulaMatrix | FormulaError {
  if (isError(val)) return val;
  if (isArrayValue(val)) return val;
  if (isRefValue(val)) return refToMatrix(val, ctx);
  return makeMatrix([[val]]);
}

/** Converts any `FormulaValue` into a single `FormulaScalar` (top-left of arrays/refs). */
export function toScalar(val: FormulaValue, ctx: FormulaEvalContext): FormulaScalar {
  if (isError(val)) return val;
  if (isRefValue(val)) {
    if (val.startRow === val.endRow && val.startCol === val.endCol && (!val.sheetIds || val.sheetIds.length <= 1)) {
      return ctx.readCell(val.sheetId, val.startRow, val.startCol);
    }
    return ctx.readCell(val.sheetId, val.startRow, val.startCol);
  }
  if (isArrayValue(val)) {
    if (val.rows === 0 || val.cols === 0) return makeError('#VALUE!');
    return val.values[0][0] ?? null;
  }
  return val;
}

/** Converts a scalar to a number using Excel coercion rules. */
export function toNumber(
  scalar: FormulaScalar,
  date1904 = false,
): number | FormulaError {
  if (isError(scalar)) return scalar;
  if (scalar === null || scalar === '') return 0;
  if (typeof scalar === 'number') {
    return Number.isFinite(scalar) ? scalar : makeError('#NUM!');
  }
  if (typeof scalar === 'boolean') return scalar ? 1 : 0;

  const trimmed = scalar.trim();
  if (!trimmed) return 0;
  if (/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(trimmed)) {
    const num = Number(trimmed);
    return Number.isFinite(num) ? num : makeError('#NUM!');
  }
  if (trimmed.endsWith('%')) {
    const inner = trimmed.slice(0, -1).trim();
    if (/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(inner)) {
      return Number(inner) / 100;
    }
  }
  const dateSerial = parseDateString(trimmed, date1904);
  if (dateSerial !== null) return dateSerial;
  const timeSerial = parseTimeString(trimmed);
  if (timeSerial !== null) return timeSerial;

  return makeError('#VALUE!');
}

export function toStringValue(scalar: FormulaScalar): string | FormulaError {
  if (isError(scalar)) return scalar;
  if (scalar === null) return '';
  if (typeof scalar === 'boolean') return scalar ? 'TRUE' : 'FALSE';
  if (typeof scalar === 'number') {
    if (!Number.isFinite(scalar)) return makeError('#NUM!');
    const n = normalizeZero(Number(scalar.toPrecision(12)));
    return String(Object.is(n, -0) ? 0 : n);
  }
  return scalar;
}

export function toBoolean(scalar: FormulaScalar): boolean | FormulaError {
  if (isError(scalar)) return scalar;
  if (scalar === null) return false;
  if (typeof scalar === 'boolean') return scalar;
  if (typeof scalar === 'number') return scalar !== 0;
  const upper = scalar.trim().toUpperCase();
  if (upper === 'TRUE') return true;
  if (upper === 'FALSE') return false;
  return makeError('#VALUE!');
}

function scalarRank(scalar: FormulaScalar): number {
  if (typeof scalar === 'number') return 0;
  if (typeof scalar === 'string') return 1;
  if (typeof scalar === 'boolean') return 2;
  return -1;
}

/**
 * Excel scalar comparison (`< 0`, `0`, `> 0`).
 * Blank equals `0`, `""`, and `FALSE`! Strings compare case-insensitively.
 * Cross-type ordering follows Excel: `number < string < boolean`.
 */
export function compareScalars(a: FormulaScalar, b: FormulaScalar): number {
  const aBlank = a === null;
  const bBlank = b === null;
  if (aBlank && bBlank) return 0;
  if (aBlank) {
    if (typeof b === 'number') return 0 < b ? -1 : 0 > b ? 1 : 0;
    if (typeof b === 'string') return '' === b ? 0 : -1;
    if (typeof b === 'boolean') return b ? -1 : 0;
  }
  if (bBlank) {
    return -compareScalars(b, a);
  }

  if (typeof a === 'number' && typeof b === 'number') {
    if (Math.abs(a - b) <= 1e-12 * Math.max(1, Math.abs(a), Math.abs(b))) return 0;
    return a < b ? -1 : 1;
  }
  if (typeof a === 'string' && typeof b === 'string') {
    const la = a.toLowerCase();
    const lb = b.toLowerCase();
    if (la === lb) return 0;
    return la < lb ? -1 : 1;
  }
  if (typeof a === 'boolean' && typeof b === 'boolean') {
    return a === b ? 0 : a ? 1 : -1;
  }
  return scalarRank(a) - scalarRank(b);
}

/** Converts an Excel wildcard pattern (`*`, `?`, `~*`, `~?`, `~~`) to a case-insensitive RegExp. */
export function wildcardToRegExp(pattern: string): RegExp {
  let re = '^';
  for (let i = 0; i < pattern.length; i += 1) {
    const ch = pattern[i];
    if (ch === '~' && i + 1 < pattern.length) {
      re += pattern[i + 1].replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      i += 1;
    } else if (ch === '*') {
      re += '[\\s\\S]*';
    } else if (ch === '?') {
      re += '[\\s\\S]';
    } else {
      re += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }
  }
  re += '$';
  return new RegExp(re, 'i');
}

export function hasWildcard(pattern: string): boolean {
  for (let i = 0; i < pattern.length; i += 1) {
    if (pattern[i] === '~') {
      i += 1;
      continue;
    }
    if (pattern[i] === '*' || pattern[i] === '?') return true;
  }
  return false;
}

export function matchesWildcard(value: string, pattern: string): boolean {
  return wildcardToRegExp(pattern).test(value);
}

/**
 * Excel criteria matcher used by `SUMIF`, `COUNTIF`, `AVERAGEIF`, `MINIFS`, `MAXIFS`, etc.
 */
export function matchesCriteria(
  cellValue: FormulaScalar,
  criteria: FormulaScalar,
  date1904 = false,
): boolean {
  if (isError(criteria)) {
    return isError(cellValue) && cellValue.code === criteria.code;
  }
  if (criteria === null) {
    return cellValue === null || cellValue === '';
  }
  if (typeof criteria === 'number' || typeof criteria === 'boolean') {
    if (isError(cellValue) || cellValue === null) return false;
    return compareScalars(cellValue, criteria) === 0;
  }

  // String criteria: check leading operator
  const match = /^(>=|<=|<>|>|<|=)(.*)$/s.exec(criteria);
  if (match) {
    const op = match[1];
    const rhsRaw = match[2];

    // Special case: "=" matches blank cells; "<>" matches non-blank cells
    if (rhsRaw === '') {
      const isBlank = cellValue === null || cellValue === '';
      return op === '=' ? isBlank : op === '<>' ? !isBlank : false;
    }

    if (isError(cellValue)) {
      if (op === '=') return cellValue.code.toUpperCase() === rhsRaw.toUpperCase();
      if (op === '<>') return cellValue.code.toUpperCase() !== rhsRaw.toUpperCase();
      return false;
    }

    // Try numeric/boolean comparison first
    const rhsUpper = rhsRaw.trim().toUpperCase();
    let rhsScalar: FormulaScalar = rhsRaw;
    if (rhsUpper === 'TRUE') rhsScalar = true;
    else if (rhsUpper === 'FALSE') rhsScalar = false;
    else {
      const numCheck = toNumber(rhsRaw, date1904);
      if (!isError(numCheck)) rhsScalar = numCheck;
    }

    if ((op === '=' || op === '<>') && typeof rhsScalar === 'string' && hasWildcard(rhsScalar)) {
      const matched = typeof cellValue === 'string' && matchesWildcard(cellValue, rhsScalar);
      return op === '=' ? matched : !matched;
    }

    if (cellValue === null && op !== '<>' && op !== '=') {
      return false;
    }
    if (typeof cellValue === 'string' && typeof rhsScalar === 'number' && op !== '<>' && op !== '=') {
      return false;
    }
    const cmp = compareScalars(cellValue, rhsScalar);
    switch (op) {
      case '=':
        return cmp === 0;
      case '<>':
        return cmp !== 0;
      case '<':
        return cmp < 0;
      case '<=':
        return cmp <= 0;
      case '>':
        return cmp > 0;
      case '>=':
        return cmp >= 0;
    }
  }

  // Plain string criteria (may contain wildcards or represent a number)
  if (isError(cellValue)) {
    return cellValue.code.toUpperCase() === criteria.toUpperCase();
  }
  if (criteria === '') {
    return cellValue === null || cellValue === '';
  }
  if (hasWildcard(criteria)) {
    if (cellValue === null) return false;
    return matchesWildcard(String(cellValue), criteria);
  }
  const numCheck = toNumber(criteria, date1904);
  if (!isError(numCheck) && typeof cellValue === 'number') {
    return Math.abs(cellValue - numCheck) <= 1e-12 * Math.max(1, Math.abs(cellValue), Math.abs(numCheck));
  }
  if (typeof cellValue === 'string') {
    return cellValue.toLowerCase() === criteria.toLowerCase();
  }
  return false;
}

/** Converts a `FormulaScalar` to canonical `SCellValue` + `SCellValueType`. */
export function scalarToCellData(scalar: FormulaScalar): {
  value: SCellValue;
  type: 'empty' | 'string' | 'number' | 'boolean' | 'error';
} {
  if (isError(scalar)) {
    return { value: scalar.code, type: 'error' };
  }
  if (scalar === null) {
    return { value: 0, type: 'number' };
  }
  if (typeof scalar === 'number') {
    if (!Number.isFinite(scalar)) {
      return { value: '#NUM!', type: 'error' };
    }
    return { value: normalizeZero(scalar), type: 'number' };
  }
  if (typeof scalar === 'boolean') {
    return { value: scalar, type: 'boolean' };
  }
  return { value: scalar, type: 'string' };
}

/** Flattens a `FormulaValue` list into scalar elements (preserving numbers/strings/booleans/nulls/errors). */
export function flattenScalars(values: readonly FormulaValue[], ctx: FormulaEvalContext): FormulaScalar[] {
  const out: FormulaScalar[] = [];
  for (const val of values) {
    if (isError(val)) {
      out.push(val);
    } else if (isArrayValue(val)) {
      for (const row of val.values) {
        for (const item of row) out.push(item);
      }
    } else if (isRefValue(val)) {
      const m = refToMatrix(val, ctx);
      for (const row of m.values) {
        for (const item of row) out.push(item);
      }
    } else {
      out.push(val);
    }
  }
  return out;
}
