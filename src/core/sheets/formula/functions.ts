/**
 * Pure TypeScript Excel & Google Sheets function library.
 * Zero React / DOM dependencies.
 */

import type { SCellErrorCode } from '../../../types/sheets';
import { colToLetter, MAX_EXCEL_COLS, MAX_EXCEL_ROWS } from '../cellAddress';
import {
  dateToSerial,
  nowSerial,
  parseDateString,
  parseTimeString,
  serialToDateParts,
  timeToSerial,
  todaySerial,
} from '../dateSerial';
import { formatExcelNumber } from '../numberFormat';
import { parseFormula } from './parser';
import {
  compareScalars,
  flattenScalars,
  hasWildcard,
  isArrayValue,
  isError,
  isRefValue,
  makeError,
  makeMatrix,
  matchesCriteria,
  matchesWildcard,
  normalizeZero,
  refToMatrix,
  toBoolean,
  toMatrix,
  toNumber,
  toScalar,
  toStringValue,
  type FormulaAstNode,
  type FormulaError,
  type FormulaEvalContext,
  type FormulaMatrix,
  type FormulaRef,
  type FormulaScalar,
  type FormulaValue,
} from './types';

export interface SheetFunctionCatalogEntry {
  name: string;
  category: string;
  signature: string;
  description?: string;
}

export const VOLATILE_FUNCTIONS: ReadonlySet<string> = new Set([
  'RAND',
  'RANDBETWEEN',
  'TODAY',
  'NOW',
  'OFFSET',
  'INDIRECT',
]);

export function normalizeFunctionName(raw: string): string {
  return raw.replace(/^(_xlfn\.|_xlws\.)+/i, '').toUpperCase();
}

function isOmitted(node: FormulaAstNode | undefined): boolean {
  return !node || node.type === 'omitted';
}

function argNum(
  val: FormulaValue | undefined,
  ctx: FormulaEvalContext,
  defaultValue?: number,
): number | FormulaError {
  if (val === undefined) {
    return defaultValue !== undefined ? defaultValue : makeError('#VALUE!');
  }
  const s = toScalar(val, ctx);
  if (isError(s)) return s;
  if (s === null && defaultValue !== undefined) return defaultValue;
  return toNumber(s, ctx.date1904);
}

function argStr(
  val: FormulaValue | undefined,
  ctx: FormulaEvalContext,
  defaultValue?: string,
): string | FormulaError {
  if (val === undefined) {
    return defaultValue !== undefined ? defaultValue : makeError('#VALUE!');
  }
  const s = toScalar(val, ctx);
  if (isError(s)) return s;
  if (s === null && defaultValue !== undefined) return defaultValue;
  return toStringValue(s);
}

function argBool(
  val: FormulaValue | undefined,
  ctx: FormulaEvalContext,
  defaultValue?: boolean,
): boolean | FormulaError {
  if (val === undefined) {
    return defaultValue !== undefined ? defaultValue : makeError('#VALUE!');
  }
  const s = toScalar(val, ctx);
  if (isError(s)) return s;
  if (s === null && defaultValue !== undefined) return defaultValue;
  return toBoolean(s);
}

/** Collects numeric values from arguments (Excel ignores text/booleans inside ranges/arrays). */
function collectNumbers(
  args: readonly FormulaValue[],
  ctx: FormulaEvalContext,
  includeAll = false,
): { nums: number[]; error?: FormulaError } {
  const nums: number[] = [];
  for (const arg of args) {
    if (isError(arg)) return { nums, error: arg };
    if (isRefValue(arg) || isArrayValue(arg)) {
      const mat = isRefValue(arg) ? refToMatrix(arg, ctx) : arg;
      for (const row of mat.values) {
        for (const item of row) {
          if (isError(item)) return { nums, error: item };
          if (typeof item === 'number') {
            nums.push(item);
          } else if (includeAll) {
            if (typeof item === 'boolean') nums.push(item ? 1 : 0);
            else if (typeof item === 'string') nums.push(0);
          }
        }
      }
    } else {
      if (arg === null) continue;
      const n = toNumber(arg, ctx.date1904);
      if (isError(n)) return { nums, error: n };
      nums.push(n);
    }
  }
  return { nums };
}

function roundTo(val: number, digits: number, mode: 'nearest' | 'up' | 'down' | 'trunc'): number {
  const d = Math.trunc(digits);
  if (d === 0) {
    if (mode === 'nearest') {
      const sign = val < 0 ? -1 : 1;
      return normalizeZero(sign * Math.floor(Math.abs(val) + 0.5 + 1e-12));
    }
    if (mode === 'up') return normalizeZero(val >= 0 ? Math.ceil(val - 1e-12) : Math.floor(val + 1e-12));
    return normalizeZero(Math.trunc(val));
  }
  if (d > 0) {
    const f = Math.pow(10, Math.min(d, 15));
    const scaled = val * f;
    let r: number;
    if (mode === 'nearest') {
      const sign = scaled < 0 ? -1 : 1;
      r = sign * Math.floor(Math.abs(scaled) + 0.5 + 1e-12);
    } else if (mode === 'up') {
      r = scaled >= 0 ? Math.ceil(scaled - 1e-12) : Math.floor(scaled + 1e-12);
    } else {
      r = Math.trunc(scaled);
    }
    return normalizeZero(r / f);
  }
  const f = Math.pow(10, Math.min(-d, 15));
  const scaled = val / f;
  let r: number;
  if (mode === 'nearest') {
    const sign = scaled < 0 ? -1 : 1;
    r = sign * Math.floor(Math.abs(scaled) + 0.5 + 1e-12);
  } else if (mode === 'up') {
    r = scaled >= 0 ? Math.ceil(scaled - 1e-12) : Math.floor(scaled + 1e-12);
  } else {
    r = Math.trunc(scaled);
  }
  return normalizeZero(r * f);
}

function gcdTwo(a: number, b: number): number {
  let x = Math.abs(Math.floor(a));
  let y = Math.abs(Math.floor(b));
  while (y !== 0) {
    const t = y;
    y = x % y;
    x = t;
  }
  return x;
}

function factorial(n: number): number | FormulaError {
  const k = Math.trunc(n);
  if (k < 0 || k > 170) return makeError('#NUM!');
  let acc = 1;
  for (let i = 2; i <= k; i += 1) acc *= i;
  return acc;
}

function combinations(n: number, k: number): number | FormulaError {
  const ni = Math.trunc(n);
  const ki = Math.trunc(k);
  if (ni < 0 || ki < 0 || ki > ni) return makeError('#NUM!');
  const m = Math.min(ki, ni - ki);
  let res = 1;
  for (let i = 1; i <= m; i += 1) {
    res = (res * (ni - m + i)) / i;
  }
  return Math.round(res);
}

function variance(nums: number[], sample: boolean): number | FormulaError {
  const denom = sample ? nums.length - 1 : nums.length;
  if (denom <= 0) return makeError('#DIV/0!');
  const mean = nums.reduce((a, b) => a + b, 0) / nums.length;
  const ss = nums.reduce((acc, v) => acc + (v - mean) * (v - mean), 0);
  return ss / denom;
}

function percentileInc(nums: number[], k: number): number | FormulaError {
  if (nums.length === 0) return makeError('#NUM!');
  if (k < 0 || k > 1) return makeError('#NUM!');
  const sorted = nums.slice().sort((a, b) => a - b);
  if (sorted.length === 1) return sorted[0];
  const idx = k * (sorted.length - 1);
  const lo = Math.floor(idx);
  const hi = Math.ceil(idx);
  if (lo === hi) return sorted[lo];
  return sorted[lo] + (sorted[hi] - sorted[lo]) * (idx - lo);
}

function pairedStats(
  yVal: FormulaValue,
  xVal: FormulaValue,
  ctx: FormulaEvalContext,
): { ys: number[]; xs: number[] } | FormulaError {
  const yMat = toMatrix(yVal, ctx);
  if (isError(yMat)) return yMat;
  const xMat = toMatrix(xVal, ctx);
  if (isError(xMat)) return xMat;
  const yFlat: FormulaScalar[] = [];
  const xFlat: FormulaScalar[] = [];
  for (const r of yMat.values) for (const v of r) yFlat.push(v);
  for (const r of xMat.values) for (const v of r) xFlat.push(v);
  if (yFlat.length !== xFlat.length) return makeError('#N/A');
  const ys: number[] = [];
  const xs: number[] = [];
  for (let i = 0; i < yFlat.length; i += 1) {
    if (isError(yFlat[i])) return yFlat[i] as FormulaError;
    if (isError(xFlat[i])) return xFlat[i] as FormulaError;
    if (typeof yFlat[i] === 'number' && typeof xFlat[i] === 'number') {
      ys.push(yFlat[i] as number);
      xs.push(xFlat[i] as number);
    }
  }
  return { ys, xs };
}

function buildCriteriaMask(
  pairs: Array<{ range: FormulaMatrix; criteria: FormulaScalar }>,
  date1904: boolean,
): { rows: number; cols: number; mask: boolean[][] } | FormulaError {
  if (pairs.length === 0) return makeError('#VALUE!');
  const rows = pairs[0].range.rows;
  const cols = pairs[0].range.cols;
  for (const p of pairs) {
    if (p.range.rows !== rows || p.range.cols !== cols) return makeError('#VALUE!');
  }
  const mask: boolean[][] = Array.from({ length: rows }, () => new Array<boolean>(cols).fill(true));
  for (const p of pairs) {
    for (let r = 0; r < rows; r += 1) {
      for (let c = 0; c < cols; c += 1) {
        if (mask[r][c] && !matchesCriteria(p.range.values[r][c], p.criteria, date1904)) {
          mask[r][c] = false;
        }
      }
    }
  }
  return { rows, cols, mask };
}

function scalarKey(s: FormulaScalar): string {
  if (isError(s)) return `E:${s.code}`;
  if (s === null) return 'N:';
  if (typeof s === 'number') return `D:${normalizeZero(s)}`;
  if (typeof s === 'boolean') return `B:${s ? 1 : 0}`;
  return `S:${s.toLowerCase()}`;
}

function scalarEqualsExact(a: FormulaScalar, b: FormulaScalar): boolean {
  if (isError(a) || isError(b)) return isError(a) && isError(b) && a.code === b.code;
  return compareScalars(a, b) === 0;
}

function matchScalarInVector(
  lookup: FormulaScalar,
  vector: FormulaScalar[],
  matchMode: number,
  searchMode = 1,
): number {
  const isWild =
    typeof lookup === 'string' &&
    (matchMode === 2 || (matchMode === 0 && hasWildcard(lookup)));

  if (matchMode === 0 || matchMode === 2) {
    const start = searchMode === -1 ? vector.length - 1 : 0;
    const end = searchMode === -1 ? -1 : vector.length;
    const step = searchMode === -1 ? -1 : 1;
    for (let i = start; i !== end; i += step) {
      const candidate = vector[i];
      if (isError(candidate)) continue;
      if (isWild) {
        if (candidate !== null && matchesWildcard(String(candidate), String(lookup))) return i;
      } else if (matchMode === 2 && typeof lookup === 'string') {
        if (typeof candidate === 'string' && candidate.toLowerCase() === lookup.toLowerCase()) return i;
      } else if (candidate !== null && scalarEqualsExact(candidate, lookup)) {
        return i;
      } else if (candidate === null && (lookup === null || lookup === '')) {
        return i;
      }
    }
    return -1;
  }

  if (matchMode === 1 || matchMode === -1) {
    // Match modes: 1 = ascending (largest <= lookup for MATCH, smallest >= lookup for XMATCH/XLOOKUP)
    // Handled explicitly by caller via helper below
    return -1;
  }

  return -1;
}

function xLookupMatch(
  lookup: FormulaScalar,
  vector: FormulaScalar[],
  matchMode: number,
  searchMode: number,
): number {
  if (matchMode === 0 || matchMode === 2) {
    return matchScalarInVector(lookup, vector, matchMode, searchMode);
  }
  const exact = matchScalarInVector(lookup, vector, 0, searchMode);
  if (exact >= 0) return exact;

  // -1: next smaller item (largest value < lookup)
  //  1: next larger item (smallest value > lookup)
  let bestIdx = -1;
  let bestVal: FormulaScalar = null;
  for (let i = 0; i < vector.length; i += 1) {
    const cand = vector[i];
    if (cand === null || isError(cand)) continue;
    const cmp = compareScalars(cand, lookup);
    if (matchMode === -1 && cmp < 0) {
      if (bestIdx < 0 || compareScalars(cand, bestVal) > 0) {
        bestIdx = i;
        bestVal = cand;
      }
    } else if (matchMode === 1 && cmp > 0) {
      if (bestIdx < 0 || compareScalars(cand, bestVal) < 0) {
        bestIdx = i;
        bestVal = cand;
      }
    }
  }
  return bestIdx;
}

function classicMatch(
  lookup: FormulaScalar,
  vector: FormulaScalar[],
  matchType: number,
): number {
  if (matchType === 0) {
    return matchScalarInVector(lookup, vector, 0, 1);
  }
  if (matchType > 0) {
    // Sorted ascending: return last index <= lookup
    let best = -1;
    for (let i = 0; i < vector.length; i += 1) {
      const cand = vector[i];
      if (cand === null || isError(cand)) continue;
      if (typeof cand !== typeof lookup && !(cand === null)) continue;
      const cmp = compareScalars(cand, lookup);
      if (cmp <= 0) best = i;
      else if (best >= 0) break;
    }
    return best;
  }
  // Sorted descending: return last index >= lookup
  let best = -1;
  for (let i = 0; i < vector.length; i += 1) {
    const cand = vector[i];
    if (cand === null || isError(cand)) continue;
    if (typeof cand !== typeof lookup) continue;
    const cmp = compareScalars(cand, lookup);
    if (cmp >= 0) best = i;
    else if (best >= 0) break;
  }
  return best;
}

function daysInMonth(year: number, month: number): number {
  return new Date(Date.UTC(year, month, 0)).getUTCDate();
}

function addMonths(serial: number, months: number, date1904: boolean, endOfMonth: boolean): number {
  const parts = serialToDateParts(serial, date1904);
  const totalMonths = parts.year * 12 + (parts.month - 1) + Math.trunc(months);
  const newYear = Math.floor(totalMonths / 12);
  const newMonth = ((totalMonths % 12) + 12) % 12 + 1;
  const maxDay = daysInMonth(newYear, newMonth);
  const newDay = endOfMonth ? maxDay : Math.min(parts.day, maxDay);
  return dateToSerial(newYear, newMonth, newDay, date1904);
}

function isWeekendOrHoliday(serial: number, holidays: Set<number>, date1904: boolean): boolean {
  const dow = serialToDateParts(serial, date1904).dayOfWeek;
  if (dow === 0 || dow === 6) return true;
  return holidays.has(Math.floor(serial));
}

function collectHolidaySet(arg: FormulaValue | undefined, ctx: FormulaEvalContext): Set<number> | FormulaError {
  const set = new Set<number>();
  if (!arg) return set;
  const items = flattenScalars([arg], ctx);
  for (const s of items) {
    if (isError(s)) return s;
    if (s === null || s === '') continue;
    const n = toNumber(s, ctx.date1904);
    if (isError(n)) return n;
    set.add(Math.floor(n));
  }
  return set;
}

function pmtCalc(rate: number, nper: number, pv: number, fv = 0, type = 0): number | FormulaError {
  if (nper === 0) return makeError('#NUM!');
  if (rate === 0) return -(pv + fv) / nper;
  const r1 = Math.pow(1 + rate, nper);
  if (!Number.isFinite(r1) || r1 === 1) return makeError('#NUM!');
  return (-(pv * r1 + fv) * rate) / ((1 + rate * type) * (r1 - 1));
}

function fvCalc(rate: number, nper: number, pmt: number, pv = 0, type = 0): number {
  if (rate === 0) return -(pv + pmt * nper);
  const r1 = Math.pow(1 + rate, nper);
  return -(pv * r1 + (pmt * (1 + rate * type) * (r1 - 1)) / rate);
}

function pvCalc(rate: number, nper: number, pmt: number, fv = 0, type = 0): number {
  if (rate === 0) return -(fv + pmt * nper);
  const r1 = Math.pow(1 + rate, nper);
  return -(fv + (pmt * (1 + rate * type) * (r1 - 1)) / rate) / r1;
}

function irrCalc(flows: number[], guess = 0.1): number | FormulaError {
  let hasPos = false;
  let hasNeg = false;
  for (const f of flows) {
    if (f > 0) hasPos = true;
    if (f < 0) hasNeg = true;
  }
  if (!hasPos || !hasNeg) return makeError('#NUM!');

  let rate = guess;
  for (let iter = 0; iter < 100; iter += 1) {
    if (rate <= -1) return makeError('#NUM!');
    let npv = 0;
    let dnpv = 0;
    for (let t = 0; t < flows.length; t += 1) {
      const denom = Math.pow(1 + rate, t);
      npv += flows[t] / denom;
      if (t > 0) dnpv -= (t * flows[t]) / (denom * (1 + rate));
    }
    if (Math.abs(npv) < 1e-10) return rate;
    if (Math.abs(dnpv) < 1e-14) break;
    const next = rate - npv / dnpv;
    if (!Number.isFinite(next)) break;
    if (Math.abs(next - rate) < 1e-10) return next;
    rate = next;
  }
  return makeError('#NUM!');
}

function parseAddressText(raw: string, currentSheetId: string, ctx: FormulaEvalContext): FormulaRef | FormulaError {
  const cleaned = raw.trim();
  if (!cleaned) return makeError('#REF!');
  try {
    const ast = parseFormula(cleaned);
    if (ast.type === 'cellRef') {
      const sid = ast.sheetName ? ctx.resolveSheetId(ast.sheetName) : currentSheetId;
      if (!sid) return makeError('#REF!');
      return {
        kind: 'ref',
        sheetId: sid,
        startRow: ast.row,
        startCol: ast.col,
        endRow: ast.row,
        endCol: ast.col,
      };
    }
    if (ast.type === 'rangeRef') {
      const sid = ast.sheetName ? ctx.resolveSheetId(ast.sheetName) : currentSheetId;
      if (!sid) return makeError('#REF!');
      return {
        kind: 'ref',
        sheetId: sid,
        startRow: ast.startRow,
        startCol: ast.startCol,
        endRow: ast.endRow,
        endCol: ast.endCol,
        isFullCol: ast.isFullCol,
        isFullRow: ast.isFullRow,
      };
    }
    if (ast.type === 'name') {
      const named = ctx.resolveNamedRange(ast.name, currentSheetId);
      if (!named) return makeError('#REF!');
      return parseAddressText(named.formula, named.sheetId ?? currentSheetId, ctx);
    }
    return makeError('#REF!');
  } catch {
    return makeError('#REF!');
  }
}

function sortMatrix(
  mat: FormulaMatrix,
  sortIndex: number,
  sortOrder: number,
  byCol: boolean,
): FormulaMatrix | FormulaError {
  const order = sortOrder < 0 ? -1 : 1;
  if (byCol) {
    const rIdx = sortIndex - 1;
    if (rIdx < 0 || rIdx >= mat.rows) return makeError('#VALUE!');
    const colIndices = Array.from({ length: mat.cols }, (_, i) => i);
    colIndices.sort((a, b) => {
      const va = mat.values[rIdx][a];
      const vb = mat.values[rIdx][b];
      if (va === null && vb === null) return 0;
      if (va === null) return 1;
      if (vb === null) return -1;
      return compareScalars(va, vb) * order;
    });
    return makeMatrix(mat.values.map((row) => colIndices.map((ci) => row[ci])));
  }

  const cIdx = sortIndex - 1;
  if (cIdx < 0 || cIdx >= mat.cols) return makeError('#VALUE!');
  const rowIndices = Array.from({ length: mat.rows }, (_, i) => i);
  rowIndices.sort((a, b) => {
    const va = mat.values[a][cIdx];
    const vb = mat.values[b][cIdx];
    if (va === null && vb === null) return 0;
    if (va === null) return 1;
    if (vb === null) return -1;
    return compareScalars(va, vb) * order;
  });
  return makeMatrix(rowIndices.map((ri) => mat.values[ri].slice()));
}

function normalizeErrorCode(err: FormulaError): SCellErrorCode {
  return err.code;
}

function invokeSpecialForm(
  name: string,
  rawArgs: readonly FormulaAstNode[],
  ctx: FormulaEvalContext,
): FormulaValue | undefined {
  switch (name) {
    case 'IF': {
      if (rawArgs.length < 2 || rawArgs.length > 3) return makeError('#VALUE!');
      const cond = toBoolean(toScalar(ctx.evalNode(rawArgs[0]), ctx));
      if (isError(cond)) return cond;
      if (cond) {
        return isOmitted(rawArgs[1]) ? 0 : ctx.evalNode(rawArgs[1]);
      }
      if (rawArgs.length < 3) return false;
      return isOmitted(rawArgs[2]) ? 0 : ctx.evalNode(rawArgs[2]);
    }
    case 'IFS': {
      if (rawArgs.length < 2 || rawArgs.length % 2 !== 0) return makeError('#VALUE!');
      for (let i = 0; i < rawArgs.length; i += 2) {
        const cond = toBoolean(toScalar(ctx.evalNode(rawArgs[i]), ctx));
        if (isError(cond)) return cond;
        if (cond) return ctx.evalNode(rawArgs[i + 1]);
      }
      return makeError('#N/A');
    }
    case 'IFERROR': {
      if (rawArgs.length !== 2) return makeError('#VALUE!');
      const val = ctx.evalNode(rawArgs[0]);
      if (isError(val)) return isOmitted(rawArgs[1]) ? '' : ctx.evalNode(rawArgs[1]);
      if (isArrayValue(val)) {
        let hasErr = false;
        for (const r of val.values) for (const v of r) if (isError(v)) hasErr = true;
        if (hasErr) {
          const fallback = toScalar(ctx.evalNode(rawArgs[1]), ctx);
          return makeMatrix(val.values.map((r) => r.map((v) => (isError(v) ? fallback : v))));
        }
      }
      return val;
    }
    case 'IFNA': {
      if (rawArgs.length !== 2) return makeError('#VALUE!');
      const val = ctx.evalNode(rawArgs[0]);
      if (isError(val) && val.code === '#N/A') {
        return isOmitted(rawArgs[1]) ? '' : ctx.evalNode(rawArgs[1]);
      }
      if (isArrayValue(val)) {
        let hasNa = false;
        for (const r of val.values) {
          for (const v of r) if (isError(v) && v.code === '#N/A') hasNa = true;
        }
        if (hasNa) {
          const fallback = toScalar(ctx.evalNode(rawArgs[1]), ctx);
          return makeMatrix(
            val.values.map((r) => r.map((v) => (isError(v) && v.code === '#N/A' ? fallback : v))),
          );
        }
      }
      return val;
    }
    case 'SWITCH': {
      if (rawArgs.length < 3) return makeError('#VALUE!');
      const exprVal = toScalar(ctx.evalNode(rawArgs[0]), ctx);
      if (isError(exprVal)) return exprVal;
      const hasDefault = rawArgs.length % 2 === 0;
      const pairEnd = hasDefault ? rawArgs.length - 1 : rawArgs.length;
      for (let i = 1; i < pairEnd; i += 2) {
        const matchVal = toScalar(ctx.evalNode(rawArgs[i]), ctx);
        if (isError(matchVal)) return matchVal;
        if (scalarEqualsExact(exprVal, matchVal)) {
          return ctx.evalNode(rawArgs[i + 1]);
        }
      }
      return hasDefault ? ctx.evalNode(rawArgs[rawArgs.length - 1]) : makeError('#N/A');
    }
    case 'LET': {
      if (rawArgs.length < 3 || rawArgs.length % 2 === 0) return makeError('#VALUE!');
      const bindings = new Map<string, FormulaValue>(ctx.locals);
      for (let i = 0; i < rawArgs.length - 1; i += 2) {
        const nameNode = rawArgs[i];
        if (nameNode.type !== 'name') return makeError('#NAME?');
        const boundVal = ctx.evalNode(rawArgs[i + 1], bindings);
        bindings.set(nameNode.name.toUpperCase(), boundVal);
      }
      return ctx.evalNode(rawArgs[rawArgs.length - 1], bindings);
    }
    case 'ISERROR': {
      if (rawArgs.length !== 1) return makeError('#VALUE!');
      const val = ctx.evalNode(rawArgs[0]);
      if (isRefValue(val)) {
        const s = ctx.readCell(val.sheetId, val.startRow, val.startCol);
        return isError(s);
      }
      return isError(val);
    }
    case 'ISERR': {
      if (rawArgs.length !== 1) return makeError('#VALUE!');
      const val = ctx.evalNode(rawArgs[0]);
      const s = isRefValue(val) ? ctx.readCell(val.sheetId, val.startRow, val.startCol) : val;
      return isError(s) && s.code !== '#N/A';
    }
    case 'ISNA': {
      if (rawArgs.length !== 1) return makeError('#VALUE!');
      const val = ctx.evalNode(rawArgs[0]);
      const s = isRefValue(val) ? ctx.readCell(val.sheetId, val.startRow, val.startCol) : val;
      return isError(s) && s.code === '#N/A';
    }
    case 'ISFORMULA': {
      if (rawArgs.length !== 1) return makeError('#VALUE!');
      const val = ctx.evalNode(rawArgs[0]);
      if (!isRefValue(val)) return makeError('#VALUE!');
      return ctx.isFormulaCell(val.sheetId, val.startRow, val.startCol);
    }
    case 'ISREF': {
      if (rawArgs.length !== 1) return makeError('#VALUE!');
      const val = ctx.evalNode(rawArgs[0]);
      return isRefValue(val);
    }
    case 'ROW': {
      if (rawArgs.length === 0 || isOmitted(rawArgs[0])) return ctx.currentRow + 1;
      const val = ctx.evalNode(rawArgs[0]);
      if (isError(val)) return val;
      if (!isRefValue(val)) return makeError('#VALUE!');
      const bounds = ctx.getSheetBounds(val.sheetId);
      const rEnd = val.isFullCol ? Math.max(val.startRow, bounds.maxRow) : val.endRow;
      if (val.startRow === rEnd) return val.startRow + 1;
      const rows: FormulaScalar[][] = [];
      for (let r = val.startRow; r <= rEnd; r += 1) rows.push([r + 1]);
      return makeMatrix(rows);
    }
    case 'COLUMN': {
      if (rawArgs.length === 0 || isOmitted(rawArgs[0])) return ctx.currentCol + 1;
      const val = ctx.evalNode(rawArgs[0]);
      if (isError(val)) return val;
      if (!isRefValue(val)) return makeError('#VALUE!');
      const bounds = ctx.getSheetBounds(val.sheetId);
      const cEnd = val.isFullRow ? Math.max(val.startCol, bounds.maxCol) : val.endCol;
      if (val.startCol === cEnd) return val.startCol + 1;
      const line: FormulaScalar[] = [];
      for (let c = val.startCol; c <= cEnd; c += 1) line.push(c + 1);
      return makeMatrix([line]);
    }
    case 'ROWS': {
      if (rawArgs.length !== 1) return makeError('#VALUE!');
      const val = ctx.evalNode(rawArgs[0]);
      if (isError(val)) return val;
      if (isRefValue(val)) {
        return val.endRow - val.startRow + 1;
      }
      if (isArrayValue(val)) return val.rows;
      return 1;
    }
    case 'COLUMNS': {
      if (rawArgs.length !== 1) return makeError('#VALUE!');
      const val = ctx.evalNode(rawArgs[0]);
      if (isError(val)) return val;
      if (isRefValue(val)) {
        return val.endCol - val.startCol + 1;
      }
      if (isArrayValue(val)) return val.cols;
      return 1;
    }
    case 'OFFSET': {
      if (rawArgs.length < 3 || rawArgs.length > 5) return makeError('#VALUE!');
      const base = ctx.evalNode(rawArgs[0]);
      if (isError(base)) return base;
      if (!isRefValue(base)) return makeError('#VALUE!');
      const rOff = argNum(ctx.evalNode(rawArgs[1]), ctx);
      if (isError(rOff)) return rOff;
      const cOff = argNum(ctx.evalNode(rawArgs[2]), ctx);
      if (isError(cOff)) return cOff;
      const baseH = base.endRow - base.startRow + 1;
      const baseW = base.endCol - base.startCol + 1;
      const h =
        rawArgs.length >= 4 && !isOmitted(rawArgs[3]) ? argNum(ctx.evalNode(rawArgs[3]), ctx) : baseH;
      if (isError(h)) return h;
      const w =
        rawArgs.length >= 5 && !isOmitted(rawArgs[4]) ? argNum(ctx.evalNode(rawArgs[4]), ctx) : baseW;
      if (isError(w)) return w;
      const ht = Math.trunc(h);
      const wd = Math.trunc(w);
      if (ht <= 0 || wd <= 0) return makeError('#REF!');
      const startRow = base.startRow + Math.trunc(rOff);
      const startCol = base.startCol + Math.trunc(cOff);
      const endRow = startRow + ht - 1;
      const endCol = startCol + wd - 1;
      if (startRow < 0 || startCol < 0 || endRow >= MAX_EXCEL_ROWS || endCol >= MAX_EXCEL_COLS) {
        return makeError('#REF!');
      }
      return { kind: 'ref', sheetId: base.sheetId, startRow, startCol, endRow, endCol };
    }
    case 'INDIRECT': {
      if (rawArgs.length < 1 || rawArgs.length > 2) return makeError('#VALUE!');
      const text = argStr(ctx.evalNode(rawArgs[0]), ctx);
      if (isError(text)) return text;
      const a1 =
        rawArgs.length >= 2 && !isOmitted(rawArgs[1]) ? argBool(ctx.evalNode(rawArgs[1]), ctx) : true;
      if (isError(a1)) return a1;
      if (!a1) return makeError('#REF!');
      return parseAddressText(text, ctx.currentSheetId, ctx);
    }
    case 'INDEX': {
      if (rawArgs.length < 2 || rawArgs.length > 4) return makeError('#VALUE!');
      const target = ctx.evalNode(rawArgs[0]);
      if (isError(target)) return target;
      const rArg = !isOmitted(rawArgs[1]) ? argNum(ctx.evalNode(rawArgs[1]), ctx) : 0;
      if (isError(rArg)) return rArg;
      const hasColArg = rawArgs.length >= 3 && !isOmitted(rawArgs[2]);
      const cArg = hasColArg ? argNum(ctx.evalNode(rawArgs[2]), ctx) : undefined;
      if (cArg !== undefined && isError(cArg)) return cArg;

      if (isRefValue(target)) {
        const bounds = ctx.getSheetBounds(target.sheetId);
        const rStart = target.startRow;
        const cStart = target.startCol;
        const rEnd = target.isFullCol ? Math.max(rStart, bounds.maxRow) : target.endRow;
        const cEnd = target.isFullRow ? Math.max(cStart, bounds.maxCol) : target.endCol;
        const totalRows = rEnd - rStart + 1;
        const totalCols = cEnd - cStart + 1;

        let rIdx = Math.trunc(rArg);
        let cIdx = cArg !== undefined ? Math.trunc(cArg) : 0;

        // 1D horizontal vector: INDEX(A1:E1, 3) selects column 3
        if (totalRows === 1 && !hasColArg) {
          cIdx = rIdx;
          rIdx = 1;
        } else if (totalCols === 1 && !hasColArg) {
          cIdx = 1;
        }

        if (rIdx < 0 || rIdx > totalRows || cIdx < 0 || cIdx > totalCols) {
          return makeError('#REF!');
        }
        const outStartRow = rIdx === 0 ? rStart : rStart + rIdx - 1;
        const outEndRow = rIdx === 0 ? rEnd : outStartRow;
        const outStartCol = cIdx === 0 ? cStart : cStart + cIdx - 1;
        const outEndCol = cIdx === 0 ? cEnd : outStartCol;
        return {
          kind: 'ref',
          sheetId: target.sheetId,
          startRow: outStartRow,
          startCol: outStartCol,
          endRow: outEndRow,
          endCol: outEndCol,
        };
      }

      const mat = toMatrix(target, ctx);
      if (isError(mat)) return mat;
      let rIdx = Math.trunc(rArg);
      let cIdx = cArg !== undefined ? Math.trunc(cArg) : 0;
      if (mat.rows === 1 && !hasColArg) {
        cIdx = rIdx;
        rIdx = 1;
      } else if (mat.cols === 1 && !hasColArg) {
        cIdx = 1;
      }
      if (rIdx < 0 || rIdx > mat.rows || cIdx < 0 || cIdx > mat.cols) return makeError('#REF!');
      if (rIdx === 0 && cIdx === 0) return mat;
      if (rIdx === 0) return makeMatrix(mat.values.map((r) => [r[cIdx - 1]]));
      if (cIdx === 0) return makeMatrix([mat.values[rIdx - 1].slice()]);
      return mat.values[rIdx - 1][cIdx - 1];
    }
    case 'ARRAYFORMULA': {
      if (rawArgs.length !== 1) return makeError('#VALUE!');
      return ctx.evalNode(rawArgs[0]);
    }
    case 'AREAS': {
      if (rawArgs.length !== 1) return makeError('#VALUE!');
      const val = ctx.evalNode(rawArgs[0]);
      if (isError(val)) return val;
      if (!isRefValue(val)) return makeError('#VALUE!');
      return 1;
    }
    default:
      return undefined;
  }
}

export function invokeSheetFunction(
  rawName: string,
  rawArgs: readonly FormulaAstNode[],
  ctx: FormulaEvalContext,
): FormulaValue {
  const name = normalizeFunctionName(rawName);

  // Lazy / special forms that need raw AST or FormulaRef preservation
  const special = invokeSpecialForm(name, rawArgs, ctx);
  if (special !== undefined) return special;

  // Evaluate all arguments eagerly for standard functions
  const args: FormulaValue[] = rawArgs.map((a) => (isOmitted(a) ? null : ctx.evalNode(a)));

  switch (name) {
    // ── Math & Aggregates ──────────────────────────────────────────────
    case 'SUM': {
      const { nums, error } = collectNumbers(args, ctx);
      if (error) return error;
      return normalizeZero(nums.reduce((a, b) => a + b, 0));
    }
    case 'SUMSQ': {
      const { nums, error } = collectNumbers(args, ctx);
      if (error) return error;
      return normalizeZero(nums.reduce((a, b) => a + b * b, 0));
    }
    case 'PRODUCT': {
      const { nums, error } = collectNumbers(args, ctx);
      if (error) return error;
      if (nums.length === 0) return 0;
      return normalizeZero(nums.reduce((a, b) => a * b, 1));
    }
    case 'SUMPRODUCT': {
      if (args.length === 0) return makeError('#VALUE!');
      const mats: FormulaMatrix[] = [];
      for (const a of args) {
        const m = toMatrix(a, ctx);
        if (isError(m)) return m;
        mats.push(m);
      }
      const rows = mats[0].rows;
      const cols = mats[0].cols;
      for (const m of mats) {
        if (m.rows !== rows || m.cols !== cols) return makeError('#VALUE!');
      }
      let sum = 0;
      for (let r = 0; r < rows; r += 1) {
        for (let c = 0; c < cols; c += 1) {
          let prod = 1;
          for (const m of mats) {
            const v = m.values[r][c];
            if (isError(v)) return v;
            prod *= typeof v === 'number' ? v : 0;
          }
          sum += prod;
        }
      }
      return normalizeZero(sum);
    }
    case 'SUMIF': {
      if (args.length < 2 || args.length > 3) return makeError('#VALUE!');
      const range = toMatrix(args[0], ctx);
      if (isError(range)) return range;
      const criteria = toScalar(args[1], ctx);
      if (isError(criteria)) return criteria;
      const sumRange = args.length >= 3 && rawArgs[2].type !== 'omitted' ? toMatrix(args[2], ctx) : range;
      if (isError(sumRange)) return sumRange;
      let total = 0;
      for (let r = 0; r < range.rows; r += 1) {
        for (let c = 0; c < range.cols; c += 1) {
          if (matchesCriteria(range.values[r][c], criteria, ctx.date1904)) {
            const val = sumRange.values[r]?.[c];
            if (typeof val === 'number') total += val;
          }
        }
      }
      return normalizeZero(total);
    }
    case 'SUMIFS': {
      if (args.length < 3 || args.length % 2 === 0) return makeError('#VALUE!');
      const sumRange = toMatrix(args[0], ctx);
      if (isError(sumRange)) return sumRange;
      const pairs: Array<{ range: FormulaMatrix; criteria: FormulaScalar }> = [];
      for (let i = 1; i < args.length; i += 2) {
        const cr = toMatrix(args[i], ctx);
        if (isError(cr)) return cr;
        const crit = toScalar(args[i + 1], ctx);
        if (isError(crit)) return crit;
        pairs.push({ range: cr, criteria: crit });
      }
      const res = buildCriteriaMask(pairs, ctx.date1904);
      if (isError(res)) return res;
      if (sumRange.rows !== res.rows || sumRange.cols !== res.cols) return makeError('#VALUE!');
      let total = 0;
      for (let r = 0; r < res.rows; r += 1) {
        for (let c = 0; c < res.cols; c += 1) {
          if (res.mask[r][c]) {
            const val = sumRange.values[r][c];
            if (typeof val === 'number') total += val;
          }
        }
      }
      return normalizeZero(total);
    }
    case 'AVERAGE':
    case 'AVERAGEA': {
      const { nums, error } = collectNumbers(args, ctx, name === 'AVERAGEA');
      if (error) return error;
      if (nums.length === 0) return makeError('#DIV/0!');
      return normalizeZero(nums.reduce((a, b) => a + b, 0) / nums.length);
    }
    case 'AVERAGEIF': {
      if (args.length < 2 || args.length > 3) return makeError('#VALUE!');
      const range = toMatrix(args[0], ctx);
      if (isError(range)) return range;
      const criteria = toScalar(args[1], ctx);
      if (isError(criteria)) return criteria;
      const avgRange = args.length >= 3 && rawArgs[2].type !== 'omitted' ? toMatrix(args[2], ctx) : range;
      if (isError(avgRange)) return avgRange;
      let total = 0;
      let count = 0;
      for (let r = 0; r < range.rows; r += 1) {
        for (let c = 0; c < range.cols; c += 1) {
          if (matchesCriteria(range.values[r][c], criteria, ctx.date1904)) {
            const val = avgRange.values[r]?.[c];
            if (typeof val === 'number') {
              total += val;
              count += 1;
            }
          }
        }
      }
      return count === 0 ? makeError('#DIV/0!') : normalizeZero(total / count);
    }
    case 'AVERAGEIFS': {
      if (args.length < 3 || args.length % 2 === 0) return makeError('#VALUE!');
      const avgRange = toMatrix(args[0], ctx);
      if (isError(avgRange)) return avgRange;
      const pairs: Array<{ range: FormulaMatrix; criteria: FormulaScalar }> = [];
      for (let i = 1; i < args.length; i += 2) {
        const cr = toMatrix(args[i], ctx);
        if (isError(cr)) return cr;
        const crit = toScalar(args[i + 1], ctx);
        if (isError(crit)) return crit;
        pairs.push({ range: cr, criteria: crit });
      }
      const res = buildCriteriaMask(pairs, ctx.date1904);
      if (isError(res)) return res;
      if (avgRange.rows !== res.rows || avgRange.cols !== res.cols) return makeError('#VALUE!');
      let total = 0;
      let count = 0;
      for (let r = 0; r < res.rows; r += 1) {
        for (let c = 0; c < res.cols; c += 1) {
          if (res.mask[r][c]) {
            const val = avgRange.values[r][c];
            if (typeof val === 'number') {
              total += val;
              count += 1;
            }
          }
        }
      }
      return count === 0 ? makeError('#DIV/0!') : normalizeZero(total / count);
    }
    case 'COUNT': {
      let count = 0;
      for (const a of args) {
        if (isRefValue(a) || isArrayValue(a)) {
          const mat = isRefValue(a) ? refToMatrix(a, ctx) : a;
          for (const row of mat.values) {
            for (const v of row) if (typeof v === 'number') count += 1;
          }
        } else if (!isError(a) && a !== null) {
          if (!isError(toNumber(a, ctx.date1904))) count += 1;
        }
      }
      return count;
    }
    case 'COUNTA': {
      let count = 0;
      for (const a of args) {
        if (isRefValue(a) || isArrayValue(a)) {
          const mat = isRefValue(a) ? refToMatrix(a, ctx) : a;
          for (const row of mat.values) {
            for (const v of row) if (v !== null) count += 1;
          }
        } else if (a !== null) {
          count += 1;
        }
      }
      return count;
    }
    case 'COUNTBLANK': {
      let count = 0;
      for (const a of args) {
        const items = flattenScalars([a], ctx);
        for (const v of items) {
          if (v === null || v === '') count += 1;
        }
      }
      return count;
    }
    case 'COUNTIF': {
      if (args.length !== 2) return makeError('#VALUE!');
      const range = toMatrix(args[0], ctx);
      if (isError(range)) return range;
      const criteria = toScalar(args[1], ctx);
      if (isError(criteria)) return criteria;
      let count = 0;
      for (const row of range.values) {
        for (const v of row) {
          if (matchesCriteria(v, criteria, ctx.date1904)) count += 1;
        }
      }
      return count;
    }
    case 'COUNTIFS': {
      if (args.length < 2 || args.length % 2 !== 0) return makeError('#VALUE!');
      const pairs: Array<{ range: FormulaMatrix; criteria: FormulaScalar }> = [];
      for (let i = 0; i < args.length; i += 2) {
        const cr = toMatrix(args[i], ctx);
        if (isError(cr)) return cr;
        const crit = toScalar(args[i + 1], ctx);
        if (isError(crit)) return crit;
        pairs.push({ range: cr, criteria: crit });
      }
      const res = buildCriteriaMask(pairs, ctx.date1904);
      if (isError(res)) return res;
      let count = 0;
      for (const row of res.mask) for (const hit of row) if (hit) count += 1;
      return count;
    }
    case 'MIN':
    case 'MINA': {
      const { nums, error } = collectNumbers(args, ctx, name === 'MINA');
      if (error) return error;
      if (nums.length === 0) return 0;
      return Math.min(...nums);
    }
    case 'MAX':
    case 'MAXA': {
      const { nums, error } = collectNumbers(args, ctx, name === 'MAXA');
      if (error) return error;
      if (nums.length === 0) return 0;
      return Math.max(...nums);
    }
    case 'MINIFS':
    case 'MAXIFS': {
      if (args.length < 3 || args.length % 2 === 0) return makeError('#VALUE!');
      const target = toMatrix(args[0], ctx);
      if (isError(target)) return target;
      const pairs: Array<{ range: FormulaMatrix; criteria: FormulaScalar }> = [];
      for (let i = 1; i < args.length; i += 2) {
        const cr = toMatrix(args[i], ctx);
        if (isError(cr)) return cr;
        const crit = toScalar(args[i + 1], ctx);
        if (isError(crit)) return crit;
        pairs.push({ range: cr, criteria: crit });
      }
      const res = buildCriteriaMask(pairs, ctx.date1904);
      if (isError(res)) return res;
      if (target.rows !== res.rows || target.cols !== res.cols) return makeError('#VALUE!');
      const hits: number[] = [];
      for (let r = 0; r < res.rows; r += 1) {
        for (let c = 0; c < res.cols; c += 1) {
          if (res.mask[r][c] && typeof target.values[r][c] === 'number') {
            hits.push(target.values[r][c] as number);
          }
        }
      }
      if (hits.length === 0) return 0;
      return name === 'MINIFS' ? Math.min(...hits) : Math.max(...hits);
    }
    case 'MEDIAN': {
      const { nums, error } = collectNumbers(args, ctx);
      if (error) return error;
      if (nums.length === 0) return makeError('#NUM!');
      nums.sort((a, b) => a - b);
      const mid = Math.floor(nums.length / 2);
      return nums.length % 2 === 0 ? (nums[mid - 1] + nums[mid]) / 2 : nums[mid];
    }
    case 'MODE':
    case 'MODE.SNGL': {
      const { nums, error } = collectNumbers(args, ctx);
      if (error) return error;
      const counts = new Map<number, number>();
      let bestVal: number | null = null;
      let bestCount = 1;
      for (const n of nums) {
        const c = (counts.get(n) ?? 0) + 1;
        counts.set(n, c);
        if (c > bestCount) {
          bestCount = c;
          bestVal = n;
        }
      }
      return bestVal === null ? makeError('#N/A') : bestVal;
    }
    case 'STDEV':
    case 'STDEV.S': {
      const { nums, error } = collectNumbers(args, ctx);
      if (error) return error;
      const v = variance(nums, true);
      return isError(v) ? v : Math.sqrt(v);
    }
    case 'STDEVP':
    case 'STDEV.P': {
      const { nums, error } = collectNumbers(args, ctx);
      if (error) return error;
      const v = variance(nums, false);
      return isError(v) ? v : Math.sqrt(v);
    }
    case 'VAR':
    case 'VAR.S': {
      const { nums, error } = collectNumbers(args, ctx);
      if (error) return error;
      return variance(nums, true);
    }
    case 'VARP':
    case 'VAR.P': {
      const { nums, error } = collectNumbers(args, ctx);
      if (error) return error;
      return variance(nums, false);
    }
    case 'PERCENTILE':
    case 'PERCENTILE.INC': {
      if (args.length !== 2) return makeError('#VALUE!');
      const { nums, error } = collectNumbers([args[0]], ctx);
      if (error) return error;
      const k = argNum(args[1], ctx);
      if (isError(k)) return k;
      return percentileInc(nums, k);
    }
    case 'QUARTILE':
    case 'QUARTILE.INC': {
      if (args.length !== 2) return makeError('#VALUE!');
      const { nums, error } = collectNumbers([args[0]], ctx);
      if (error) return error;
      const q = argNum(args[1], ctx);
      if (isError(q)) return q;
      const qi = Math.trunc(q);
      if (qi < 0 || qi > 4) return makeError('#NUM!');
      return percentileInc(nums, qi / 4);
    }
    case 'LARGE':
    case 'SMALL': {
      if (args.length !== 2) return makeError('#VALUE!');
      const { nums, error } = collectNumbers([args[0]], ctx);
      if (error) return error;
      const k = argNum(args[1], ctx);
      if (isError(k)) return k;
      const ki = Math.trunc(k);
      if (ki < 1 || ki > nums.length) return makeError('#NUM!');
      nums.sort((a, b) => (name === 'LARGE' ? b - a : a - b));
      return nums[ki - 1];
    }
    case 'RANK':
    case 'RANK.EQ': {
      if (args.length < 2 || args.length > 3) return makeError('#VALUE!');
      const num = argNum(args[0], ctx);
      if (isError(num)) return num;
      const { nums, error } = collectNumbers([args[1]], ctx);
      if (error) return error;
      const order = args.length >= 3 ? argNum(args[2], ctx, 0) : 0;
      if (isError(order)) return order;
      const sorted = nums.slice().sort((a, b) => (order === 0 ? b - a : a - b));
      const idx = sorted.findIndex((v) => Math.abs(v - num) <= 1e-12);
      return idx < 0 ? makeError('#N/A') : idx + 1;
    }
    case 'CORREL': {
      if (args.length !== 2) return makeError('#VALUE!');
      const p = pairedStats(args[0], args[1], ctx);
      if (isError(p)) return p;
      const n = p.xs.length;
      if (n === 0) return makeError('#DIV/0!');
      const mx = p.xs.reduce((a, b) => a + b, 0) / n;
      const my = p.ys.reduce((a, b) => a + b, 0) / n;
      let num = 0;
      let dx = 0;
      let dy = 0;
      for (let i = 0; i < n; i += 1) {
        const a = p.xs[i] - mx;
        const b = p.ys[i] - my;
        num += a * b;
        dx += a * a;
        dy += b * b;
      }
      if (dx === 0 || dy === 0) return makeError('#DIV/0!');
      return num / Math.sqrt(dx * dy);
    }
    case 'SLOPE':
    case 'INTERCEPT': {
      if (args.length !== 2) return makeError('#VALUE!');
      const p = pairedStats(args[0], args[1], ctx);
      if (isError(p)) return p;
      const n = p.xs.length;
      if (n === 0) return makeError('#DIV/0!');
      const mx = p.xs.reduce((a, b) => a + b, 0) / n;
      const my = p.ys.reduce((a, b) => a + b, 0) / n;
      let num = 0;
      let den = 0;
      for (let i = 0; i < n; i += 1) {
        const dx = p.xs[i] - mx;
        num += dx * (p.ys[i] - my);
        den += dx * dx;
      }
      if (den === 0) return makeError('#DIV/0!');
      const slope = num / den;
      return name === 'SLOPE' ? slope : my - slope * mx;
    }
    case 'SUBTOTAL': {
      if (args.length < 2) return makeError('#VALUE!');
      const fnNum = argNum(args[0], ctx);
      if (isError(fnNum)) return fnNum;
      const code = Math.trunc(fnNum) > 100 ? Math.trunc(fnNum) - 100 : Math.trunc(fnNum);
      const rest = args.slice(1);
      const { nums, error } = collectNumbers(rest, ctx);
      if (error) return error;
      switch (code) {
        case 1:
          return nums.length === 0 ? makeError('#DIV/0!') : nums.reduce((a, b) => a + b, 0) / nums.length;
        case 2:
          return nums.length;
        case 3:
          return flattenScalars(rest, ctx).filter((v) => v !== null).length;
        case 4:
          return nums.length === 0 ? 0 : Math.max(...nums);
        case 5:
          return nums.length === 0 ? 0 : Math.min(...nums);
        case 6:
          return nums.length === 0 ? 0 : nums.reduce((a, b) => a * b, 1);
        case 7: {
          const v = variance(nums, true);
          return isError(v) ? v : Math.sqrt(v);
        }
        case 8: {
          const v = variance(nums, false);
          return isError(v) ? v : Math.sqrt(v);
        }
        case 9:
          return normalizeZero(nums.reduce((a, b) => a + b, 0));
        case 10:
          return variance(nums, true);
        case 11:
          return variance(nums, false);
        default:
          return makeError('#VALUE!');
      }
    }
    case 'ABS': {
      const n = argNum(args[0], ctx);
      return isError(n) ? n : Math.abs(n);
    }
    case 'SIGN': {
      const n = argNum(args[0], ctx);
      return isError(n) ? n : n > 0 ? 1 : n < 0 ? -1 : 0;
    }
    case 'ROUND': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      const d = argNum(args[1], ctx, 0);
      return isError(d) ? d : roundTo(n, d, 'nearest');
    }
    case 'ROUNDUP': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      const d = argNum(args[1], ctx, 0);
      return isError(d) ? d : roundTo(n, d, 'up');
    }
    case 'ROUNDDOWN': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      const d = argNum(args[1], ctx, 0);
      return isError(d) ? d : roundTo(n, d, 'down');
    }
    case 'TRUNC': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      const d = args.length >= 2 ? argNum(args[1], ctx, 0) : 0;
      return isError(d) ? d : roundTo(n, d, 'trunc');
    }
    case 'INT': {
      const n = argNum(args[0], ctx);
      return isError(n) ? n : normalizeZero(Math.floor(n));
    }
    case 'MROUND': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      const mult = argNum(args[1], ctx);
      if (isError(mult)) return mult;
      if (mult === 0) return 0;
      if ((n > 0 && mult < 0) || (n < 0 && mult > 0)) return makeError('#NUM!');
      return normalizeZero(Math.round(n / mult) * mult);
    }
    case 'CEILING':
    case 'CEILING.MATH': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      const sig = args.length >= 2 && rawArgs[1].type !== 'omitted' ? argNum(args[1], ctx) : 1;
      if (isError(sig)) return sig;
      if (sig === 0) return 0;
      if (name === 'CEILING' && n > 0 && sig < 0) return makeError('#NUM!');
      const step = Math.abs(sig);
      return normalizeZero(Math.ceil(n / step - 1e-12) * step);
    }
    case 'FLOOR':
    case 'FLOOR.MATH': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      const sig = args.length >= 2 && rawArgs[1].type !== 'omitted' ? argNum(args[1], ctx) : 1;
      if (isError(sig)) return sig;
      if (sig === 0) return name === 'FLOOR' ? makeError('#DIV/0!') : 0;
      if (name === 'FLOOR' && n > 0 && sig < 0) return makeError('#NUM!');
      const step = Math.abs(sig);
      return normalizeZero(Math.floor(n / step + 1e-12) * step);
    }
    case 'MOD': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      const d = argNum(args[1], ctx);
      if (isError(d)) return d;
      if (d === 0) return makeError('#DIV/0!');
      return normalizeZero(n - d * Math.floor(n / d));
    }
    case 'QUOTIENT': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      const d = argNum(args[1], ctx);
      if (isError(d)) return d;
      if (d === 0) return makeError('#DIV/0!');
      return normalizeZero(Math.trunc(n / d));
    }
    case 'POWER': {
      const base = argNum(args[0], ctx);
      if (isError(base)) return base;
      const exp = argNum(args[1], ctx);
      if (isError(exp)) return exp;
      const res = Math.pow(base, exp);
      return Number.isFinite(res) ? normalizeZero(res) : makeError('#NUM!');
    }
    case 'SQRT': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      return n < 0 ? makeError('#NUM!') : Math.sqrt(n);
    }
    case 'EXP': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      const res = Math.exp(n);
      return Number.isFinite(res) ? res : makeError('#NUM!');
    }
    case 'LN': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      return n <= 0 ? makeError('#NUM!') : Math.log(n);
    }
    case 'LOG': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      const base = args.length >= 2 ? argNum(args[1], ctx, 10) : 10;
      if (isError(base)) return base;
      if (n <= 0 || base <= 0 || base === 1) return makeError('#NUM!');
      return Math.log(n) / Math.log(base);
    }
    case 'LOG10': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      return n <= 0 ? makeError('#NUM!') : Math.log10(n);
    }
    case 'PI':
      return Math.PI;
    case 'SIN': {
      const n = argNum(args[0], ctx);
      return isError(n) ? n : Math.sin(n);
    }
    case 'COS': {
      const n = argNum(args[0], ctx);
      return isError(n) ? n : Math.cos(n);
    }
    case 'TAN': {
      const n = argNum(args[0], ctx);
      return isError(n) ? n : Math.tan(n);
    }
    case 'ASIN': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      return n < -1 || n > 1 ? makeError('#NUM!') : Math.asin(n);
    }
    case 'ACOS': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      return n < -1 || n > 1 ? makeError('#NUM!') : Math.acos(n);
    }
    case 'ATAN': {
      const n = argNum(args[0], ctx);
      return isError(n) ? n : Math.atan(n);
    }
    case 'ATAN2': {
      const x = argNum(args[0], ctx);
      if (isError(x)) return x;
      const y = argNum(args[1], ctx);
      if (isError(y)) return y;
      if (x === 0 && y === 0) return makeError('#DIV/0!');
      return Math.atan2(y, x);
    }
    case 'DEGREES': {
      const n = argNum(args[0], ctx);
      return isError(n) ? n : (n * 180) / Math.PI;
    }
    case 'RADIANS': {
      const n = argNum(args[0], ctx);
      return isError(n) ? n : (n * Math.PI) / 180;
    }
    case 'FACT': {
      const n = argNum(args[0], ctx);
      return isError(n) ? n : factorial(n);
    }
    case 'COMBIN': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      const k = argNum(args[1], ctx);
      return isError(k) ? k : combinations(n, k);
    }
    case 'PERMUT': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      const k = argNum(args[1], ctx);
      if (isError(k)) return k;
      const ni = Math.trunc(n);
      const ki = Math.trunc(k);
      if (ni < 0 || ki < 0 || ki > ni) return makeError('#NUM!');
      let res = 1;
      for (let i = 0; i < ki; i += 1) res *= ni - i;
      return res;
    }
    case 'GCD': {
      const { nums, error } = collectNumbers(args, ctx);
      if (error) return error;
      if (nums.length === 0) return makeError('#VALUE!');
      let acc = 0;
      for (const v of nums) {
        if (v < 0) return makeError('#NUM!');
        acc = gcdTwo(acc, v);
      }
      return acc;
    }
    case 'LCM': {
      const { nums, error } = collectNumbers(args, ctx);
      if (error) return error;
      if (nums.length === 0) return makeError('#VALUE!');
      let acc = Math.floor(Math.abs(nums[0]));
      for (const v of nums) {
        if (v < 0) return makeError('#NUM!');
        const iv = Math.floor(v);
        if (iv === 0 || acc === 0) {
          acc = 0;
        } else {
          acc = (acc / gcdTwo(acc, iv)) * iv;
        }
      }
      return acc;
    }
    case 'EVEN': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      if (n === 0) return 0;
      const sign = n < 0 ? -1 : 1;
      return sign * Math.ceil(Math.abs(n) / 2) * 2;
    }
    case 'ODD': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      if (n === 0) return 1;
      const sign = n < 0 ? -1 : 1;
      const abs = Math.ceil(Math.abs(n));
      return sign * (abs % 2 === 0 ? abs + 1 : abs);
    }
    case 'RAND':
      return Math.random();
    case 'RANDBETWEEN': {
      const lo = argNum(args[0], ctx);
      if (isError(lo)) return lo;
      const hi = argNum(args[1], ctx);
      if (isError(hi)) return hi;
      const l = Math.ceil(lo);
      const h = Math.floor(hi);
      if (l > h) return makeError('#NUM!');
      return l + Math.floor(Math.random() * (h - l + 1));
    }

    // ── Logical ────────────────────────────────────────────────────────
    case 'TRUE':
      return true;
    case 'FALSE':
      return false;
    case 'NOT': {
      const b = argBool(args[0], ctx);
      return isError(b) ? b : !b;
    }
    case 'AND': {
      const items = flattenScalars(args, ctx);
      let sawBool = false;
      for (const s of items) {
        if (isError(s)) return s;
        if (s === null) continue;
        if (typeof s === 'string') continue;
        sawBool = true;
        if (s === false || s === 0) return false;
      }
      return sawBool ? true : makeError('#VALUE!');
    }
    case 'OR': {
      const items = flattenScalars(args, ctx);
      let sawBool = false;
      for (const s of items) {
        if (isError(s)) return s;
        if (s === null) continue;
        if (typeof s === 'string') continue;
        sawBool = true;
        if (s === true || (typeof s === 'number' && s !== 0)) return true;
      }
      return sawBool ? false : makeError('#VALUE!');
    }
    case 'XOR': {
      const items = flattenScalars(args, ctx);
      let trueCount = 0;
      let sawBool = false;
      for (const s of items) {
        if (isError(s)) return s;
        if (s === null || typeof s === 'string') continue;
        sawBool = true;
        if (s === true || (typeof s === 'number' && s !== 0)) trueCount += 1;
      }
      return sawBool ? trueCount % 2 === 1 : makeError('#VALUE!');
    }

    // ── Lookup & Reference ─────────────────────────────────────────────
    case 'VLOOKUP': {
      if (args.length < 3 || args.length > 4) return makeError('#VALUE!');
      const lookup = toScalar(args[0], ctx);
      if (isError(lookup)) return lookup;
      const table = toMatrix(args[1], ctx);
      if (isError(table)) return table;
      const colIdxNum = argNum(args[2], ctx);
      if (isError(colIdxNum)) return colIdxNum;
      const colIdx = Math.trunc(colIdxNum);
      if (colIdx < 1 || colIdx > table.cols) return makeError('#REF!');
      const approx = args.length >= 4 && rawArgs[3].type !== 'omitted' ? argBool(args[3], ctx, true) : true;
      if (isError(approx)) return approx;
      const col0 = table.values.map((r) => r[0]);
      const matchIdx = classicMatch(lookup, col0, approx ? 1 : 0);
      if (matchIdx < 0) return makeError('#N/A');
      return table.values[matchIdx][colIdx - 1];
    }
    case 'HLOOKUP': {
      if (args.length < 3 || args.length > 4) return makeError('#VALUE!');
      const lookup = toScalar(args[0], ctx);
      if (isError(lookup)) return lookup;
      const table = toMatrix(args[1], ctx);
      if (isError(table)) return table;
      const rowIdxNum = argNum(args[2], ctx);
      if (isError(rowIdxNum)) return rowIdxNum;
      const rowIdx = Math.trunc(rowIdxNum);
      if (rowIdx < 1 || rowIdx > table.rows) return makeError('#REF!');
      const approx = args.length >= 4 && rawArgs[3].type !== 'omitted' ? argBool(args[3], ctx, true) : true;
      if (isError(approx)) return approx;
      const row0 = table.values[0] ?? [];
      const matchIdx = classicMatch(lookup, row0, approx ? 1 : 0);
      if (matchIdx < 0) return makeError('#N/A');
      return table.values[rowIdx - 1][matchIdx];
    }
    case 'XLOOKUP': {
      if (args.length < 3 || args.length > 6) return makeError('#VALUE!');
      const lookup = toScalar(args[0], ctx);
      if (isError(lookup)) return lookup;
      const lookupArr = toMatrix(args[1], ctx);
      if (isError(lookupArr)) return lookupArr;
      const returnArr = toMatrix(args[2], ctx);
      if (isError(returnArr)) return returnArr;
      const matchModeNum = args.length >= 5 && rawArgs[4].type !== 'omitted' ? argNum(args[4], ctx, 0) : 0;
      if (isError(matchModeNum)) return matchModeNum;
      const searchModeNum = args.length >= 6 && rawArgs[5].type !== 'omitted' ? argNum(args[5], ctx, 1) : 1;
      if (isError(searchModeNum)) return searchModeNum;

      const vertical = lookupArr.cols === 1;
      const vector = vertical ? lookupArr.values.map((r) => r[0]) : lookupArr.values[0] ?? [];
      if (vertical && returnArr.rows !== lookupArr.rows) return makeError('#VALUE!');
      if (!vertical && returnArr.cols !== lookupArr.cols) return makeError('#VALUE!');

      const idx = xLookupMatch(lookup, vector, Math.trunc(matchModeNum), Math.trunc(searchModeNum));
      if (idx < 0) {
        if (args.length >= 4 && rawArgs[3].type !== 'omitted') return args[3];
        return makeError('#N/A');
      }
      if (vertical) {
        return returnArr.cols === 1 ? returnArr.values[idx][0] : makeMatrix([returnArr.values[idx].slice()]);
      }
      return returnArr.rows === 1
        ? returnArr.values[0][idx]
        : makeMatrix(returnArr.values.map((r) => [r[idx]]));
    }
    case 'XMATCH': {
      if (args.length < 2 || args.length > 4) return makeError('#VALUE!');
      const lookup = toScalar(args[0], ctx);
      if (isError(lookup)) return lookup;
      const arr = toMatrix(args[1], ctx);
      if (isError(arr)) return arr;
      if (arr.rows > 1 && arr.cols > 1) return makeError('#N/A');
      const matchModeNum = args.length >= 3 && rawArgs[2].type !== 'omitted' ? argNum(args[2], ctx, 0) : 0;
      if (isError(matchModeNum)) return matchModeNum;
      const searchModeNum = args.length >= 4 && rawArgs[3].type !== 'omitted' ? argNum(args[3], ctx, 1) : 1;
      if (isError(searchModeNum)) return searchModeNum;
      const vector = arr.cols === 1 ? arr.values.map((r) => r[0]) : arr.values[0] ?? [];
      const idx = xLookupMatch(lookup, vector, Math.trunc(matchModeNum), Math.trunc(searchModeNum));
      return idx < 0 ? makeError('#N/A') : idx + 1;
    }
    case 'MATCH': {
      if (args.length < 2 || args.length > 3) return makeError('#VALUE!');
      const lookup = toScalar(args[0], ctx);
      if (isError(lookup)) return lookup;
      const arr = toMatrix(args[1], ctx);
      if (isError(arr)) return arr;
      if (arr.rows > 1 && arr.cols > 1) return makeError('#N/A');
      const matchTypeNum = args.length >= 3 && rawArgs[2].type !== 'omitted' ? argNum(args[2], ctx, 1) : 1;
      if (isError(matchTypeNum)) return matchTypeNum;
      const vector = arr.cols === 1 ? arr.values.map((r) => r[0]) : arr.values[0] ?? [];
      const idx = classicMatch(lookup, vector, Math.trunc(matchTypeNum));
      return idx < 0 ? makeError('#N/A') : idx + 1;
    }
    case 'LOOKUP': {
      if (args.length < 2 || args.length > 3) return makeError('#VALUE!');
      const lookup = toScalar(args[0], ctx);
      if (isError(lookup)) return lookup;
      const vec = toMatrix(args[1], ctx);
      if (isError(vec)) return vec;
      if (args.length === 3) {
        const res = toMatrix(args[2], ctx);
        if (isError(res)) return res;
        const lv = vec.cols === 1 ? vec.values.map((r) => r[0]) : vec.values[0] ?? [];
        const rv = res.cols === 1 ? res.values.map((r) => r[0]) : res.values[0] ?? [];
        const idx = classicMatch(lookup, lv, 1);
        return idx < 0 || idx >= rv.length ? makeError('#N/A') : rv[idx];
      }
      if (vec.cols > vec.rows) {
        const idx = classicMatch(lookup, vec.values[0] ?? [], 1);
        return idx < 0 ? makeError('#N/A') : vec.values[vec.rows - 1][idx];
      }
      const idx = classicMatch(lookup, vec.values.map((r) => r[0]), 1);
      return idx < 0 ? makeError('#N/A') : vec.values[idx][vec.cols - 1];
    }
    case 'CHOOSE': {
      if (args.length < 2) return makeError('#VALUE!');
      const idxNum = argNum(args[0], ctx);
      if (isError(idxNum)) return idxNum;
      const idx = Math.trunc(idxNum);
      if (idx < 1 || idx >= args.length) return makeError('#VALUE!');
      return args[idx];
    }
    case 'ADDRESS': {
      if (args.length < 2 || args.length > 5) return makeError('#VALUE!');
      const rNum = argNum(args[0], ctx);
      if (isError(rNum)) return rNum;
      const cNum = argNum(args[1], ctx);
      if (isError(cNum)) return cNum;
      const absNum = args.length >= 3 && rawArgs[2].type !== 'omitted' ? argNum(args[2], ctx, 1) : 1;
      if (isError(absNum)) return absNum;
      const a1 = args.length >= 4 && rawArgs[3].type !== 'omitted' ? argBool(args[3], ctx, true) : true;
      if (isError(a1)) return a1;
      const sheet = args.length >= 5 && rawArgs[4].type !== 'omitted' ? argStr(args[4], ctx, '') : '';
      if (isError(sheet)) return sheet;
      const r = Math.trunc(rNum);
      const c = Math.trunc(cNum);
      if (r < 1 || c < 1) return makeError('#VALUE!');
      const mode = Math.trunc(absNum);
      const colStr = colToLetter(c - 1);
      const refBody = a1
        ? mode === 1
          ? `$${colStr}$${r}`
          : mode === 2
            ? `${colStr}$${r}`
            : mode === 3
              ? `$${colStr}${r}`
              : `${colStr}${r}`
        : `R${r}C${c}`;
      if (!sheet) return refBody;
      const quoted = /[^A-Za-z0-9_]/.test(sheet) ? `'${sheet.replace(/'/g, "''")}'` : sheet;
      return `${quoted}!${refBody}`;
    }
    case 'TRANSPOSE': {
      if (args.length !== 1) return makeError('#VALUE!');
      const mat = toMatrix(args[0], ctx);
      if (isError(mat)) return mat;
      const out: FormulaScalar[][] = Array.from({ length: mat.cols }, (_, c) =>
        Array.from({ length: mat.rows }, (__, r) => mat.values[r][c]),
      );
      return makeMatrix(out);
    }

    // ── Dynamic Arrays & Google Sheets ─────────────────────────────────
    case 'UNIQUE': {
      if (args.length < 1 || args.length > 3) return makeError('#VALUE!');
      const mat = toMatrix(args[0], ctx);
      if (isError(mat)) return mat;
      const byCol = args.length >= 2 && rawArgs[1].type !== 'omitted' ? argBool(args[1], ctx, false) : false;
      if (isError(byCol)) return byCol;
      const exactlyOnce =
        args.length >= 3 && rawArgs[2].type !== 'omitted' ? argBool(args[2], ctx, false) : false;
      if (isError(exactlyOnce)) return exactlyOnce;

      if (byCol) {
        const cols: FormulaScalar[][] = [];
        const keys: string[] = [];
        const counts = new Map<string, number>();
        for (let c = 0; c < mat.cols; c += 1) {
          const col = mat.values.map((r) => r[c]);
          const key = col.map(scalarKey).join('\u0001');
          cols.push(col);
          keys.push(key);
          counts.set(key, (counts.get(key) ?? 0) + 1);
        }
        const seen = new Set<string>();
        const keptCols: FormulaScalar[][] = [];
        for (let c = 0; c < cols.length; c += 1) {
          const k = keys[c];
          if (exactlyOnce && counts.get(k) !== 1) continue;
          if (!seen.has(k)) {
            seen.add(k);
            keptCols.push(cols[c]);
          }
        }
        if (keptCols.length === 0) return makeError('#CALC!');
        return makeMatrix(
          Array.from({ length: mat.rows }, (_, r) => keptCols.map((col) => col[r])),
        );
      }

      const keys = mat.values.map((r) => r.map(scalarKey).join('\u0001'));
      const counts = new Map<string, number>();
      for (const k of keys) counts.set(k, (counts.get(k) ?? 0) + 1);
      const seen = new Set<string>();
      const out: FormulaScalar[][] = [];
      for (let r = 0; r < mat.rows; r += 1) {
        const k = keys[r];
        if (exactlyOnce && counts.get(k) !== 1) continue;
        if (!seen.has(k)) {
          seen.add(k);
          out.push(mat.values[r].slice());
        }
      }
      return out.length === 0 ? makeError('#CALC!') : makeMatrix(out);
    }
    case 'FILTER': {
      if (args.length < 2 || args.length > 3) return makeError('#VALUE!');
      const mat = toMatrix(args[0], ctx);
      if (isError(mat)) return mat;
      const include = toMatrix(args[1], ctx);
      if (isError(include)) return include;
      const ifEmpty = args.length >= 3 && rawArgs[2].type !== 'omitted' ? args[2] : makeError('#CALC!');

      if (include.cols === 1 && include.rows === mat.rows) {
        const out: FormulaScalar[][] = [];
        for (let r = 0; r < mat.rows; r += 1) {
          const b = toBoolean(include.values[r][0]);
          if (isError(b)) continue;
          if (b) out.push(mat.values[r].slice());
        }
        return out.length === 0 ? ifEmpty : makeMatrix(out);
      }
      if (include.rows === 1 && include.cols === mat.cols) {
        const keptCols: number[] = [];
        for (let c = 0; c < mat.cols; c += 1) {
          const b = toBoolean(include.values[0][c]);
          if (!isError(b) && b) keptCols.push(c);
        }
        if (keptCols.length === 0) return ifEmpty;
        return makeMatrix(mat.values.map((r) => keptCols.map((c) => r[c])));
      }
      return makeError('#VALUE!');
    }
    case 'SORT': {
      if (args.length < 1 || args.length > 4) return makeError('#VALUE!');
      const mat = toMatrix(args[0], ctx);
      if (isError(mat)) return mat;
      const sortIdx = args.length >= 2 && rawArgs[1].type !== 'omitted' ? argNum(args[1], ctx, 1) : 1;
      if (isError(sortIdx)) return sortIdx;
      const sortOrd = args.length >= 3 && rawArgs[2].type !== 'omitted' ? argNum(args[2], ctx, 1) : 1;
      if (isError(sortOrd)) return sortOrd;
      const byCol = args.length >= 4 && rawArgs[3].type !== 'omitted' ? argBool(args[3], ctx, false) : false;
      if (isError(byCol)) return byCol;
      return sortMatrix(mat, Math.trunc(sortIdx), Math.trunc(sortOrd), byCol);
    }
    case 'SORTBY': {
      if (args.length < 2) return makeError('#VALUE!');
      const mat = toMatrix(args[0], ctx);
      if (isError(mat)) return mat;
      const keys: Array<{ values: FormulaScalar[]; order: number }> = [];
      for (let i = 1; i < args.length; i += 2) {
        const keyMat = toMatrix(args[i], ctx);
        if (isError(keyMat)) return keyMat;
        if (keyMat.rows !== mat.rows || keyMat.cols !== 1) return makeError('#VALUE!');
        const ord =
          i + 1 < args.length && rawArgs[i + 1].type !== 'omitted'
            ? argNum(args[i + 1], ctx, 1)
            : 1;
        if (isError(ord)) return ord;
        keys.push({ values: keyMat.values.map((r) => r[0]), order: ord < 0 ? -1 : 1 });
      }
      const indices = Array.from({ length: mat.rows }, (_, i) => i);
      indices.sort((a, b) => {
        for (const k of keys) {
          const va = k.values[a];
          const vb = k.values[b];
          if (va === null && vb === null) continue;
          if (va === null) return 1;
          if (vb === null) return -1;
          const cmp = compareScalars(va, vb);
          if (cmp !== 0) return cmp * k.order;
        }
        return 0;
      });
      return makeMatrix(indices.map((ri) => mat.values[ri].slice()));
    }
    case 'SEQUENCE': {
      if (args.length < 1 || args.length > 4) return makeError('#VALUE!');
      const rowsN = argNum(args[0], ctx);
      if (isError(rowsN)) return rowsN;
      const colsN = args.length >= 2 && rawArgs[1].type !== 'omitted' ? argNum(args[1], ctx, 1) : 1;
      if (isError(colsN)) return colsN;
      const startN = args.length >= 3 && rawArgs[2].type !== 'omitted' ? argNum(args[2], ctx, 1) : 1;
      if (isError(startN)) return startN;
      const stepN = args.length >= 4 && rawArgs[3].type !== 'omitted' ? argNum(args[3], ctx, 1) : 1;
      if (isError(stepN)) return stepN;
      const rows = Math.trunc(rowsN);
      const cols = Math.trunc(colsN);
      if (rows <= 0 || cols <= 0 || rows * cols > 50_000) return makeError('#CALC!');
      const out: FormulaScalar[][] = [];
      let cur = startN;
      for (let r = 0; r < rows; r += 1) {
        const line: FormulaScalar[] = [];
        for (let c = 0; c < cols; c += 1) {
          line.push(normalizeZero(cur));
          cur += stepN;
        }
        out.push(line);
      }
      return makeMatrix(out);
    }
    case 'TAKE': {
      if (args.length < 2 || args.length > 3) return makeError('#VALUE!');
      const mat = toMatrix(args[0], ctx);
      if (isError(mat)) return mat;
      const rowsN = !isOmitted(rawArgs[1]) ? argNum(args[1], ctx) : mat.rows;
      if (isError(rowsN)) return rowsN;
      const colsN =
        args.length >= 3 && !isOmitted(rawArgs[2]) ? argNum(args[2], ctx) : mat.cols;
      if (isError(colsN)) return colsN;
      const rTake = Math.trunc(rowsN);
      const cTake = Math.trunc(colsN);
      if (rTake === 0 || cTake === 0) return makeError('#CALC!');
      const slicedRows =
        rTake > 0 ? mat.values.slice(0, rTake) : mat.values.slice(Math.max(0, mat.rows + rTake));
      return makeMatrix(
        slicedRows.map((row) =>
          cTake > 0 ? row.slice(0, cTake) : row.slice(Math.max(0, row.length + cTake)),
        ),
      );
    }
    case 'DROP': {
      if (args.length < 2 || args.length > 3) return makeError('#VALUE!');
      const mat = toMatrix(args[0], ctx);
      if (isError(mat)) return mat;
      const rowsN = !isOmitted(rawArgs[1]) ? argNum(args[1], ctx) : 0;
      if (isError(rowsN)) return rowsN;
      const colsN = args.length >= 3 && !isOmitted(rawArgs[2]) ? argNum(args[2], ctx) : 0;
      if (isError(colsN)) return colsN;
      const rDrop = Math.trunc(rowsN);
      const cDrop = Math.trunc(colsN);
      const slicedRows =
        rDrop >= 0
          ? mat.values.slice(rDrop)
          : mat.values.slice(0, Math.max(0, mat.rows + rDrop));
      if (slicedRows.length === 0) return makeError('#CALC!');
      const out = slicedRows.map((row) =>
        cDrop >= 0 ? row.slice(cDrop) : row.slice(0, Math.max(0, row.length + cDrop)),
      );
      if (out[0].length === 0) return makeError('#CALC!');
      return makeMatrix(out);
    }
    case 'CHOOSEROWS': {
      if (args.length < 2) return makeError('#VALUE!');
      const mat = toMatrix(args[0], ctx);
      if (isError(mat)) return mat;
      const out: FormulaScalar[][] = [];
      for (let i = 1; i < args.length; i += 1) {
        const idxN = argNum(args[i], ctx);
        if (isError(idxN)) return idxN;
        const idx = Math.trunc(idxN);
        const zeroIdx = idx > 0 ? idx - 1 : mat.rows + idx;
        if (idx === 0 || zeroIdx < 0 || zeroIdx >= mat.rows) return makeError('#VALUE!');
        out.push(mat.values[zeroIdx].slice());
      }
      return makeMatrix(out);
    }
    case 'CHOOSECOLS': {
      if (args.length < 2) return makeError('#VALUE!');
      const mat = toMatrix(args[0], ctx);
      if (isError(mat)) return mat;
      const colIndices: number[] = [];
      for (let i = 1; i < args.length; i += 1) {
        const idxN = argNum(args[i], ctx);
        if (isError(idxN)) return idxN;
        const idx = Math.trunc(idxN);
        const zeroIdx = idx > 0 ? idx - 1 : mat.cols + idx;
        if (idx === 0 || zeroIdx < 0 || zeroIdx >= mat.cols) return makeError('#VALUE!');
        colIndices.push(zeroIdx);
      }
      return makeMatrix(mat.values.map((r) => colIndices.map((ci) => r[ci])));
    }
    case 'VSTACK': {
      if (args.length === 0) return makeError('#VALUE!');
      const mats: FormulaMatrix[] = [];
      let maxCols = 0;
      for (const a of args) {
        const m = toMatrix(a, ctx);
        if (isError(m)) return m;
        mats.push(m);
        if (m.cols > maxCols) maxCols = m.cols;
      }
      const out: FormulaScalar[][] = [];
      for (const m of mats) {
        for (const r of m.values) {
          const line = r.slice();
          while (line.length < maxCols) line.push(makeError('#N/A'));
          out.push(line);
        }
      }
      return makeMatrix(out);
    }
    case 'HSTACK': {
      if (args.length === 0) return makeError('#VALUE!');
      const mats: FormulaMatrix[] = [];
      let maxRows = 0;
      for (const a of args) {
        const m = toMatrix(a, ctx);
        if (isError(m)) return m;
        mats.push(m);
        if (m.rows > maxRows) maxRows = m.rows;
      }
      const out: FormulaScalar[][] = [];
      for (let r = 0; r < maxRows; r += 1) {
        const line: FormulaScalar[] = [];
        for (const m of mats) {
          if (r < m.rows) {
            line.push(...m.values[r]);
          } else {
            for (let c = 0; c < m.cols; c += 1) line.push(makeError('#N/A'));
          }
        }
        out.push(line);
      }
      return makeMatrix(out);
    }
    case 'TOCOL':
    case 'TOROW':
    case 'FLATTEN': {
      const items = flattenScalars(name === 'FLATTEN' ? args : [args[0]], ctx);
      const ignore =
        name !== 'FLATTEN' && args.length >= 2 && !isOmitted(rawArgs[1])
          ? argNum(args[1], ctx, 0)
          : 0;
      if (isError(ignore)) return ignore;
      const mode = Math.trunc(ignore);
      const filtered = items.filter((v) => {
        if (mode === 1) return v !== null;
        if (mode === 2) return !isError(v);
        if (mode === 3) return v !== null && !isError(v);
        return true;
      });
      if (filtered.length === 0) return makeError('#CALC!');
      return name === 'TOROW'
        ? makeMatrix([filtered])
        : makeMatrix(filtered.map((v) => [v]));
    }
    case 'WRAPROWS':
    case 'WRAPCOLS': {
      if (args.length < 2 || args.length > 3) return makeError('#VALUE!');
      const items = flattenScalars([args[0]], ctx);
      const wrapCountN = argNum(args[1], ctx);
      if (isError(wrapCountN)) return wrapCountN;
      const wrapCount = Math.trunc(wrapCountN);
      if (wrapCount <= 0) return makeError('#VALUE!');
      const pad: FormulaScalar =
        args.length >= 3 && !isOmitted(rawArgs[2]) ? toScalar(args[2], ctx) : makeError('#N/A');
      if (name === 'WRAPROWS') {
        const out: FormulaScalar[][] = [];
        for (let i = 0; i < items.length; i += wrapCount) {
          const line = items.slice(i, i + wrapCount);
          while (line.length < wrapCount) line.push(pad);
          out.push(line);
        }
        return makeMatrix(out);
      }
      const cols = Math.ceil(items.length / wrapCount);
      const out: FormulaScalar[][] = Array.from({ length: wrapCount }, () =>
        new Array<FormulaScalar>(cols).fill(pad),
      );
      for (let i = 0; i < items.length; i += 1) {
        out[i % wrapCount][Math.floor(i / wrapCount)] = items[i];
      }
      return makeMatrix(out);
    }
    case 'ARRAY_CONSTRAIN': {
      if (args.length !== 3) return makeError('#VALUE!');
      const mat = toMatrix(args[0], ctx);
      if (isError(mat)) return mat;
      const rN = argNum(args[1], ctx);
      if (isError(rN)) return rN;
      const cN = argNum(args[2], ctx);
      if (isError(cN)) return cN;
      const rMax = Math.min(mat.rows, Math.max(0, Math.trunc(rN)));
      const cMax = Math.min(mat.cols, Math.max(0, Math.trunc(cN)));
      if (rMax === 0 || cMax === 0) return makeError('#VALUE!');
      return makeMatrix(mat.values.slice(0, rMax).map((r) => r.slice(0, cMax)));
    }

    // ── Text & Regex ───────────────────────────────────────────────────
    case 'CONCAT':
    case 'CONCATENATE': {
      const items = flattenScalars(args, ctx);
      let out = '';
      for (const s of items) {
        const str = toStringValue(s);
        if (isError(str)) return str;
        out += str;
      }
      return out;
    }
    case 'TEXTJOIN': {
      if (args.length < 3) return makeError('#VALUE!');
      const delim = argStr(args[0], ctx);
      if (isError(delim)) return delim;
      const ignoreEmpty = argBool(args[1], ctx);
      if (isError(ignoreEmpty)) return ignoreEmpty;
      const items = flattenScalars(args.slice(2), ctx);
      const parts: string[] = [];
      for (const s of items) {
        const str = toStringValue(s);
        if (isError(str)) return str;
        if (ignoreEmpty && str === '') continue;
        parts.push(str);
      }
      return parts.join(delim);
    }
    case 'JOIN': {
      if (args.length < 2) return makeError('#VALUE!');
      const delim = argStr(args[0], ctx);
      if (isError(delim)) return delim;
      const items = flattenScalars(args.slice(1), ctx);
      const parts: string[] = [];
      for (const s of items) {
        const str = toStringValue(s);
        if (isError(str)) return str;
        parts.push(str);
      }
      return parts.join(delim);
    }
    case 'SPLIT': {
      if (args.length < 2 || args.length > 4) return makeError('#VALUE!');
      const text = argStr(args[0], ctx);
      if (isError(text)) return text;
      const delim = argStr(args[1], ctx);
      if (isError(delim)) return delim;
      const splitByEach =
        args.length >= 3 && !isOmitted(rawArgs[2]) ? argBool(args[2], ctx, true) : true;
      if (isError(splitByEach)) return splitByEach;
      const removeEmpty =
        args.length >= 4 && !isOmitted(rawArgs[3]) ? argBool(args[3], ctx, true) : true;
      if (isError(removeEmpty)) return removeEmpty;
      if (delim === '') return text;
      let parts: string[];
      if (splitByEach) {
        const escaped = delim.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        parts = text.split(new RegExp(`[${escaped}]`));
      } else {
        parts = text.split(delim);
      }
      if (removeEmpty) parts = parts.filter((p) => p !== '');
      return makeMatrix([parts.length > 0 ? parts : ['']]);
    }
    case 'TEXTSPLIT': {
      if (args.length < 2 || args.length > 6) return makeError('#VALUE!');
      const text = argStr(args[0], ctx);
      if (isError(text)) return text;
      const colDelim = !isOmitted(rawArgs[1]) ? argStr(args[1], ctx) : '';
      if (isError(colDelim)) return colDelim;
      const rowDelim = args.length >= 3 && !isOmitted(rawArgs[2]) ? argStr(args[2], ctx) : '';
      if (isError(rowDelim)) return rowDelim;
      const ignoreEmpty =
        args.length >= 4 && !isOmitted(rawArgs[3]) ? argBool(args[3], ctx, false) : false;
      if (isError(ignoreEmpty)) return ignoreEmpty;
      const pad: FormulaScalar =
        args.length >= 6 && !isOmitted(rawArgs[5]) ? toScalar(args[5], ctx) : makeError('#N/A');

      let rawRows = rowDelim ? text.split(rowDelim) : [text];
      if (ignoreEmpty) rawRows = rawRows.filter((r) => r !== '');
      const splitRows = rawRows.map((row) => {
        if (!colDelim) return [row];
        const parts = row.split(colDelim);
        return ignoreEmpty ? parts.filter((p) => p !== '') : parts;
      });
      const maxCols = Math.max(1, ...splitRows.map((r) => r.length));
      return makeMatrix(
        splitRows.map((row) => {
          const line: FormulaScalar[] = row.slice();
          while (line.length < maxCols) line.push(pad);
          return line;
        }),
      );
    }
    case 'LEFT': {
      const text = argStr(args[0], ctx);
      if (isError(text)) return text;
      const count = args.length >= 2 ? argNum(args[1], ctx, 1) : 1;
      if (isError(count)) return count;
      if (count < 0) return makeError('#VALUE!');
      return text.slice(0, Math.trunc(count));
    }
    case 'RIGHT': {
      const text = argStr(args[0], ctx);
      if (isError(text)) return text;
      const count = args.length >= 2 ? argNum(args[1], ctx, 1) : 1;
      if (isError(count)) return count;
      if (count < 0) return makeError('#VALUE!');
      const n = Math.trunc(count);
      return n === 0 ? '' : text.slice(-n);
    }
    case 'MID': {
      const text = argStr(args[0], ctx);
      if (isError(text)) return text;
      const start = argNum(args[1], ctx);
      if (isError(start)) return start;
      const count = argNum(args[2], ctx);
      if (isError(count)) return count;
      const s = Math.trunc(start);
      const c = Math.trunc(count);
      if (s < 1 || c < 0) return makeError('#VALUE!');
      return text.slice(s - 1, s - 1 + c);
    }
    case 'LEN': {
      const text = argStr(args[0], ctx);
      return isError(text) ? text : text.length;
    }
    case 'TRIM': {
      const text = argStr(args[0], ctx);
      return isError(text) ? text : text.trim().replace(/ +/g, ' ');
    }
    case 'CLEAN': {
      const text = argStr(args[0], ctx);
      return isError(text) ? text : text.replace(/[\x00-\x1F]/g, '');
    }
    case 'LOWER': {
      const text = argStr(args[0], ctx);
      return isError(text) ? text : text.toLowerCase();
    }
    case 'UPPER': {
      const text = argStr(args[0], ctx);
      return isError(text) ? text : text.toUpperCase();
    }
    case 'PROPER': {
      const text = argStr(args[0], ctx);
      return isError(text)
        ? text
        : text.toLowerCase().replace(/(^|[^a-zA-Z])([a-zA-Z])/g, (_, pre: string, ch: string) => pre + ch.toUpperCase());
    }
    case 'FIND': {
      const findText = argStr(args[0], ctx);
      if (isError(findText)) return findText;
      const within = argStr(args[1], ctx);
      if (isError(within)) return within;
      const start = args.length >= 3 ? argNum(args[2], ctx, 1) : 1;
      if (isError(start)) return start;
      const s = Math.trunc(start);
      if (s < 1 || s > within.length + 1) return makeError('#VALUE!');
      const idx = within.indexOf(findText, s - 1);
      return idx < 0 ? makeError('#VALUE!') : idx + 1;
    }
    case 'SEARCH': {
      const findText = argStr(args[0], ctx);
      if (isError(findText)) return findText;
      const within = argStr(args[1], ctx);
      if (isError(within)) return within;
      const start = args.length >= 3 ? argNum(args[2], ctx, 1) : 1;
      if (isError(start)) return start;
      const s = Math.trunc(start);
      if (s < 1 || s > within.length + 1) return makeError('#VALUE!');
      const slice = within.slice(s - 1);
      if (hasWildcard(findText)) {
        let pattern = '';
        for (let i = 0; i < findText.length; i += 1) {
          const ch = findText[i];
          if (ch === '~' && i + 1 < findText.length) {
            pattern += findText[i + 1].replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
            i += 1;
          } else if (ch === '*') pattern += '[\\s\\S]*?';
          else if (ch === '?') pattern += '[\\s\\S]';
          else pattern += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        }
        const m = new RegExp(pattern, 'i').exec(slice);
        return m ? s + m.index : makeError('#VALUE!');
      }
      const idx = slice.toLowerCase().indexOf(findText.toLowerCase());
      return idx < 0 ? makeError('#VALUE!') : s + idx;
    }
    case 'SUBSTITUTE': {
      if (args.length < 3 || args.length > 4) return makeError('#VALUE!');
      const text = argStr(args[0], ctx);
      if (isError(text)) return text;
      const oldText = argStr(args[1], ctx);
      if (isError(oldText)) return oldText;
      const newText = argStr(args[2], ctx);
      if (isError(newText)) return newText;
      if (!oldText) return text;
      if (args.length >= 4 && !isOmitted(rawArgs[3])) {
        const instN = argNum(args[3], ctx);
        if (isError(instN)) return instN;
        const inst = Math.trunc(instN);
        if (inst < 1) return makeError('#VALUE!');
        let count = 0;
        let idx = 0;
        while ((idx = text.indexOf(oldText, idx)) >= 0) {
          count += 1;
          if (count === inst) {
            return text.slice(0, idx) + newText + text.slice(idx + oldText.length);
          }
          idx += oldText.length;
        }
        return text;
      }
      return text.split(oldText).join(newText);
    }
    case 'REPLACE': {
      if (args.length !== 4) return makeError('#VALUE!');
      const oldText = argStr(args[0], ctx);
      if (isError(oldText)) return oldText;
      const start = argNum(args[1], ctx);
      if (isError(start)) return start;
      const numChars = argNum(args[2], ctx);
      if (isError(numChars)) return numChars;
      const newText = argStr(args[3], ctx);
      if (isError(newText)) return newText;
      const s = Math.trunc(start);
      const n = Math.trunc(numChars);
      if (s < 1 || n < 0) return makeError('#VALUE!');
      return oldText.slice(0, s - 1) + newText + oldText.slice(s - 1 + n);
    }
    case 'REPT': {
      const text = argStr(args[0], ctx);
      if (isError(text)) return text;
      const times = argNum(args[1], ctx);
      if (isError(times)) return times;
      const t = Math.trunc(times);
      if (t < 0 || text.length * t > 32_767) return makeError('#VALUE!');
      return text.repeat(t);
    }
    case 'EXACT': {
      const a = argStr(args[0], ctx);
      if (isError(a)) return a;
      const b = argStr(args[1], ctx);
      if (isError(b)) return b;
      return a === b;
    }
    case 'VALUE': {
      const s = toScalar(args[0], ctx);
      return toNumber(s, ctx.date1904);
    }
    case 'NUMBERVALUE': {
      const text = argStr(args[0], ctx);
      if (isError(text)) return text;
      const decSep = args.length >= 2 && !isOmitted(rawArgs[1]) ? argStr(args[1], ctx, '.') : '.';
      if (isError(decSep)) return decSep;
      const grpSep = args.length >= 3 && !isOmitted(rawArgs[2]) ? argStr(args[2], ctx, ',') : ',';
      if (isError(grpSep)) return grpSep;
      let cleaned = text.replace(/\s+/g, '');
      let pctCount = 0;
      while (cleaned.endsWith('%')) {
        cleaned = cleaned.slice(0, -1);
        pctCount += 1;
      }
      if (grpSep) cleaned = cleaned.split(grpSep).join('');
      if (decSep && decSep !== '.') cleaned = cleaned.replace(decSep, '.');
      const num = Number(cleaned);
      if (!Number.isFinite(num)) return makeError('#VALUE!');
      return num / Math.pow(100, pctCount);
    }
    case 'T': {
      const s = toScalar(args[0], ctx);
      if (isError(s)) return s;
      return typeof s === 'string' ? s : '';
    }
    case 'N': {
      const s = toScalar(args[0], ctx);
      if (isError(s)) return s;
      if (typeof s === 'number') return s;
      if (typeof s === 'boolean') return s ? 1 : 0;
      return 0;
    }
    case 'CHAR':
    case 'UNICHAR': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      const code = Math.trunc(n);
      if (code < 1 || (name === 'CHAR' && code > 255) || code > 0x10ffff) return makeError('#VALUE!');
      return String.fromCodePoint(code);
    }
    case 'CODE':
    case 'UNICODE': {
      const text = argStr(args[0], ctx);
      if (isError(text)) return text;
      if (!text) return makeError('#VALUE!');
      return text.codePointAt(0) ?? makeError('#VALUE!');
    }
    case 'FIXED': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      const dec = args.length >= 2 && !isOmitted(rawArgs[1]) ? argNum(args[1], ctx, 2) : 2;
      if (isError(dec)) return dec;
      const noCommas =
        args.length >= 3 && !isOmitted(rawArgs[2]) ? argBool(args[2], ctx, false) : false;
      if (isError(noCommas)) return noCommas;
      const rounded = roundTo(n, dec, 'nearest');
      const fixed = dec > 0 ? rounded.toFixed(Math.trunc(dec)) : String(Math.trunc(rounded));
      if (noCommas) return fixed;
      const [intPart, fracPart] = fixed.split('.');
      const grouped = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
      return fracPart !== undefined ? `${grouped}.${fracPart}` : grouped;
    }
    case 'DOLLAR': {
      const n = argNum(args[0], ctx);
      if (isError(n)) return n;
      const dec = args.length >= 2 && !isOmitted(rawArgs[1]) ? argNum(args[1], ctx, 2) : 2;
      if (isError(dec)) return dec;
      const d = Math.max(0, Math.trunc(dec));
      const fmt = d > 0 ? `$#,##0.${'0'.repeat(d)};($#,##0.${'0'.repeat(d)})` : '$#,##0;($#,##0)';
      return formatExcelNumber(roundTo(n, dec, 'nearest'), 'number', fmt, { date1904: ctx.date1904 }).text;
    }
    case 'TEXT': {
      if (args.length !== 2) return makeError('#VALUE!');
      const val = toScalar(args[0], ctx);
      if (isError(val)) return val;
      const fmt = argStr(args[1], ctx);
      if (isError(fmt)) return fmt;
      if (typeof val === 'number') {
        return formatExcelNumber(val, 'number', fmt, { date1904: ctx.date1904 }).text;
      }
      if (typeof val === 'boolean') {
        return val ? 'TRUE' : 'FALSE';
      }
      if (val === null) {
        return formatExcelNumber(0, 'number', fmt, { date1904: ctx.date1904 }).text;
      }
      const numCheck = toNumber(val, ctx.date1904);
      if (!isError(numCheck)) {
        return formatExcelNumber(numCheck, 'number', fmt, { date1904: ctx.date1904 }).text;
      }
      return formatExcelNumber(val, 'string', fmt, { date1904: ctx.date1904 }).text;
    }
    case 'TEXTBEFORE':
    case 'TEXTAFTER': {
      if (args.length < 2) return makeError('#VALUE!');
      const text = argStr(args[0], ctx);
      if (isError(text)) return text;
      const delim = argStr(args[1], ctx);
      if (isError(delim)) return delim;
      const instN = args.length >= 3 && !isOmitted(rawArgs[2]) ? argNum(args[2], ctx, 1) : 1;
      if (isError(instN)) return instN;
      const matchMode = args.length >= 4 && !isOmitted(rawArgs[3]) ? argNum(args[3], ctx, 0) : 0;
      if (isError(matchMode)) return matchMode;
      const inst = Math.trunc(instN);
      if (inst === 0) return makeError('#VALUE!');
      if (delim === '') return name === 'TEXTBEFORE' ? '' : text;

      const hay = matchMode === 1 ? text.toLowerCase() : text;
      const needle = matchMode === 1 ? delim.toLowerCase() : delim;
      const hits: number[] = [];
      let pos = 0;
      while ((pos = hay.indexOf(needle, pos)) >= 0) {
        hits.push(pos);
        pos += needle.length;
      }
      const targetIdx = inst > 0 ? inst - 1 : hits.length + inst;
      if (targetIdx < 0 || targetIdx >= hits.length) {
        return args.length >= 6 && !isOmitted(rawArgs[5]) ? args[5] : makeError('#N/A');
      }
      const foundAt = hits[targetIdx];
      return name === 'TEXTBEFORE' ? text.slice(0, foundAt) : text.slice(foundAt + delim.length);
    }
    case 'REGEXMATCH': {
      if (args.length !== 2) return makeError('#VALUE!');
      const text = argStr(args[0], ctx);
      if (isError(text)) return text;
      const pattern = argStr(args[1], ctx);
      if (isError(pattern)) return pattern;
      try {
        return new RegExp(pattern).test(text);
      } catch {
        return makeError('#VALUE!');
      }
    }
    case 'REGEXEXTRACT': {
      if (args.length !== 2) return makeError('#VALUE!');
      const text = argStr(args[0], ctx);
      if (isError(text)) return text;
      const pattern = argStr(args[1], ctx);
      if (isError(pattern)) return pattern;
      try {
        const m = new RegExp(pattern).exec(text);
        if (!m) return makeError('#N/A');
        if (m.length === 1) return m[0];
        if (m.length === 2) return m[1] ?? '';
        return makeMatrix([m.slice(1).map((g) => g ?? '')]);
      } catch {
        return makeError('#VALUE!');
      }
    }
    case 'REGEXREPLACE': {
      if (args.length !== 3) return makeError('#VALUE!');
      const text = argStr(args[0], ctx);
      if (isError(text)) return text;
      const pattern = argStr(args[1], ctx);
      if (isError(pattern)) return pattern;
      const repl = argStr(args[2], ctx);
      if (isError(repl)) return repl;
      try {
        return text.replace(new RegExp(pattern, 'g'), repl);
      } catch {
        return makeError('#VALUE!');
      }
    }

    // ── Date & Time ────────────────────────────────────────────────────
    case 'DATE': {
      if (args.length !== 3) return makeError('#VALUE!');
      const y = argNum(args[0], ctx);
      if (isError(y)) return y;
      const m = argNum(args[1], ctx);
      if (isError(m)) return m;
      const d = argNum(args[2], ctx);
      if (isError(d)) return d;
      return dateToSerial(y, m, d, ctx.date1904);
    }
    case 'TIME': {
      if (args.length !== 3) return makeError('#VALUE!');
      const h = argNum(args[0], ctx);
      if (isError(h)) return h;
      const m = argNum(args[1], ctx);
      if (isError(m)) return m;
      const s = argNum(args[2], ctx);
      if (isError(s)) return s;
      const ser = timeToSerial(h, m, s);
      return ser === null ? makeError('#NUM!') : ser;
    }
    case 'DATEVALUE': {
      const text = argStr(args[0], ctx);
      if (isError(text)) return text;
      const ser = parseDateString(text, ctx.date1904);
      return ser === null ? makeError('#VALUE!') : Math.floor(ser);
    }
    case 'TIMEVALUE': {
      const text = argStr(args[0], ctx);
      if (isError(text)) return text;
      const ser = parseTimeString(text);
      if (ser !== null) return ser;
      const dt = parseDateString(text, ctx.date1904);
      if (dt !== null) return dt - Math.floor(dt);
      return makeError('#VALUE!');
    }
    case 'TODAY':
      return todaySerial(ctx.date1904, ctx.now);
    case 'NOW':
      return nowSerial(ctx.date1904, ctx.now);
    case 'YEAR': {
      const s = argNum(args[0], ctx);
      return isError(s) ? s : serialToDateParts(s, ctx.date1904).year;
    }
    case 'MONTH': {
      const s = argNum(args[0], ctx);
      return isError(s) ? s : serialToDateParts(s, ctx.date1904).month;
    }
    case 'DAY': {
      const s = argNum(args[0], ctx);
      return isError(s) ? s : serialToDateParts(s, ctx.date1904).day;
    }
    case 'HOUR': {
      const s = argNum(args[0], ctx);
      return isError(s) ? s : serialToDateParts(s, ctx.date1904).hours;
    }
    case 'MINUTE': {
      const s = argNum(args[0], ctx);
      return isError(s) ? s : serialToDateParts(s, ctx.date1904).minutes;
    }
    case 'SECOND': {
      const s = argNum(args[0], ctx);
      return isError(s) ? s : serialToDateParts(s, ctx.date1904).seconds;
    }
    case 'WEEKDAY': {
      const s = argNum(args[0], ctx);
      if (isError(s)) return s;
      const rt = args.length >= 2 ? argNum(args[1], ctx, 1) : 1;
      if (isError(rt)) return rt;
      const dow = serialToDateParts(s, ctx.date1904).dayOfWeek; // 0=Sun..6=Sat
      switch (Math.trunc(rt)) {
        case 1:
          return dow + 1; // 1=Sun..7=Sat
        case 2:
          return dow === 0 ? 7 : dow; // 1=Mon..7=Sun
        case 3:
          return dow === 0 ? 6 : dow - 1; // 0=Mon..6=Sun
        default:
          return dow + 1;
      }
    }
    case 'WEEKNUM': {
      const s = argNum(args[0], ctx);
      if (isError(s)) return s;
      const parts = serialToDateParts(s, ctx.date1904);
      const jan1 = dateToSerial(parts.year, 1, 1, ctx.date1904);
      const jan1Dow = serialToDateParts(jan1, ctx.date1904).dayOfWeek;
      const rt = args.length >= 2 ? Math.trunc(argNum(args[1], ctx, 1) as number) : 1;
      const weekStartOffset = rt === 2 ? (jan1Dow + 6) % 7 : jan1Dow;
      const dayOfYear = Math.floor(s) - Math.floor(jan1);
      return Math.floor((dayOfYear + weekStartOffset) / 7) + 1;
    }
    case 'ISOWEEKNUM': {
      const s = argNum(args[0], ctx);
      if (isError(s)) return s;
      const p = serialToDateParts(s, ctx.date1904);
      const d = new Date(Date.UTC(p.year, p.month - 1, p.day));
      const dayNum = d.getUTCDay() || 7;
      d.setUTCDate(d.getUTCDate() + 4 - dayNum);
      const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
      return Math.ceil(((d.getTime() - yearStart.getTime()) / 86_400_000 + 1) / 7);
    }
    case 'EDATE': {
      const s = argNum(args[0], ctx);
      if (isError(s)) return s;
      const m = argNum(args[1], ctx);
      if (isError(m)) return m;
      return addMonths(s, m, ctx.date1904, false);
    }
    case 'EOMONTH': {
      const s = argNum(args[0], ctx);
      if (isError(s)) return s;
      const m = argNum(args[1], ctx);
      if (isError(m)) return m;
      return addMonths(s, m, ctx.date1904, true);
    }
    case 'DAYS': {
      const end = argNum(args[0], ctx);
      if (isError(end)) return end;
      const start = argNum(args[1], ctx);
      if (isError(start)) return start;
      return Math.floor(end) - Math.floor(start);
    }
    case 'DATEDIF': {
      if (args.length !== 3) return makeError('#VALUE!');
      const start = argNum(args[0], ctx);
      if (isError(start)) return start;
      const end = argNum(args[1], ctx);
      if (isError(end)) return end;
      const unit = argStr(args[2], ctx);
      if (isError(unit)) return unit;
      if (start > end) return makeError('#NUM!');
      const sp = serialToDateParts(start, ctx.date1904);
      const ep = serialToDateParts(end, ctx.date1904);
      switch (unit.toUpperCase()) {
        case 'D':
          return Math.floor(end) - Math.floor(start);
        case 'M': {
          let months = (ep.year - sp.year) * 12 + (ep.month - sp.month);
          if (ep.day < sp.day) months -= 1;
          return Math.max(0, months);
        }
        case 'Y': {
          let years = ep.year - sp.year;
          if (ep.month < sp.month || (ep.month === sp.month && ep.day < sp.day)) years -= 1;
          return Math.max(0, years);
        }
        case 'YM': {
          let months = (ep.year - sp.year) * 12 + (ep.month - sp.month);
          if (ep.day < sp.day) months -= 1;
          return Math.max(0, months) % 12;
        }
        default:
          return makeError('#NUM!');
      }
    }
    case 'YEARFRAC': {
      if (args.length < 2 || args.length > 3) return makeError('#VALUE!');
      const start = argNum(args[0], ctx);
      if (isError(start)) return start;
      const end = argNum(args[1], ctx);
      if (isError(end)) return end;
      return Math.abs(end - start) / 365;
    }
    case 'NETWORKDAYS': {
      if (args.length < 2 || args.length > 3) return makeError('#VALUE!');
      const start = argNum(args[0], ctx);
      if (isError(start)) return start;
      const end = argNum(args[1], ctx);
      if (isError(end)) return end;
      const holidays = collectHolidaySet(args[2], ctx);
      if (isError(holidays)) return holidays;
      const s = Math.floor(start);
      const e = Math.floor(end);
      const sign = e >= s ? 1 : -1;
      const lo = Math.min(s, e);
      const hi = Math.max(s, e);
      let count = 0;
      for (let d = lo; d <= hi; d += 1) {
        if (!isWeekendOrHoliday(d, holidays, ctx.date1904)) count += 1;
      }
      return sign * count;
    }
    case 'WORKDAY': {
      if (args.length < 2 || args.length > 3) return makeError('#VALUE!');
      const start = argNum(args[0], ctx);
      if (isError(start)) return start;
      const daysN = argNum(args[1], ctx);
      if (isError(daysN)) return daysN;
      const holidays = collectHolidaySet(args[2], ctx);
      if (isError(holidays)) return holidays;
      let cur = Math.floor(start);
      let remaining = Math.trunc(daysN);
      if (remaining === 0) return cur;
      const step = remaining > 0 ? 1 : -1;
      while (remaining !== 0) {
        cur += step;
        if (!isWeekendOrHoliday(cur, holidays, ctx.date1904)) {
          remaining -= step;
        }
      }
      return cur;
    }

    // ── Information ────────────────────────────────────────────────────
    case 'ISBLANK': {
      if (args.length !== 1) return makeError('#VALUE!');
      return toScalar(args[0], ctx) === null;
    }
    case 'ISNUMBER': {
      const s = toScalar(args[0], ctx);
      return typeof s === 'number';
    }
    case 'ISTEXT': {
      const s = toScalar(args[0], ctx);
      return typeof s === 'string';
    }
    case 'ISNONTEXT': {
      const s = toScalar(args[0], ctx);
      return typeof s !== 'string';
    }
    case 'ISLOGICAL': {
      const s = toScalar(args[0], ctx);
      return typeof s === 'boolean';
    }
    case 'ISEVEN':
    case 'ISODD': {
      const s = toScalar(args[0], ctx);
      if (isError(s)) return s;
      if (typeof s === 'boolean') return makeError('#VALUE!');
      const n = toNumber(s, ctx.date1904);
      if (isError(n)) return n;
      const even = Math.trunc(n) % 2 === 0;
      return name === 'ISEVEN' ? even : !even;
    }
    case 'ERROR.TYPE': {
      const s = toScalar(args[0], ctx);
      if (!isError(s)) return makeError('#N/A');
      const code = normalizeErrorCode(s);
      switch (code) {
        case '#NULL!':
          return 1;
        case '#DIV/0!':
          return 2;
        case '#VALUE!':
          return 3;
        case '#REF!':
          return 4;
        case '#NAME?':
          return 5;
        case '#NUM!':
          return 6;
        case '#N/A':
          return 7;
        case '#SPILL!':
          return 9;
        case '#CALC!':
          return 14;
      }
    }
    case 'TYPE': {
      if (args.length !== 1) return makeError('#VALUE!');
      if (isArrayValue(args[0])) return 64;
      const s = toScalar(args[0], ctx);
      if (isError(s)) return 16;
      if (typeof s === 'number' || s === null) return 1;
      if (typeof s === 'string') return 2;
      if (typeof s === 'boolean') return 4;
      return 1;
    }
    case 'NA':
      return makeError('#N/A');

    // ── Financial ──────────────────────────────────────────────────────
    case 'PMT': {
      const rate = argNum(args[0], ctx);
      if (isError(rate)) return rate;
      const nper = argNum(args[1], ctx);
      if (isError(nper)) return nper;
      const pv = argNum(args[2], ctx);
      if (isError(pv)) return pv;
      const fv = args.length >= 4 && !isOmitted(rawArgs[3]) ? argNum(args[3], ctx, 0) : 0;
      if (isError(fv)) return fv;
      const type = args.length >= 5 && !isOmitted(rawArgs[4]) ? argNum(args[4], ctx, 0) : 0;
      if (isError(type)) return type;
      return pmtCalc(rate, nper, pv, fv, type);
    }
    case 'FV': {
      const rate = argNum(args[0], ctx);
      if (isError(rate)) return rate;
      const nper = argNum(args[1], ctx);
      if (isError(nper)) return nper;
      const pmt = argNum(args[2], ctx);
      if (isError(pmt)) return pmt;
      const pv = args.length >= 4 && !isOmitted(rawArgs[3]) ? argNum(args[3], ctx, 0) : 0;
      if (isError(pv)) return pv;
      const type = args.length >= 5 && !isOmitted(rawArgs[4]) ? argNum(args[4], ctx, 0) : 0;
      if (isError(type)) return type;
      return fvCalc(rate, nper, pmt, pv, type);
    }
    case 'PV': {
      const rate = argNum(args[0], ctx);
      if (isError(rate)) return rate;
      const nper = argNum(args[1], ctx);
      if (isError(nper)) return nper;
      const pmt = argNum(args[2], ctx);
      if (isError(pmt)) return pmt;
      const fv = args.length >= 4 && !isOmitted(rawArgs[3]) ? argNum(args[3], ctx, 0) : 0;
      if (isError(fv)) return fv;
      const type = args.length >= 5 && !isOmitted(rawArgs[4]) ? argNum(args[4], ctx, 0) : 0;
      if (isError(type)) return type;
      return pvCalc(rate, nper, pmt, fv, type);
    }
    case 'NPV': {
      if (args.length < 2) return makeError('#VALUE!');
      const rate = argNum(args[0], ctx);
      if (isError(rate)) return rate;
      if (rate === -1) return makeError('#DIV/0!');
      const { nums, error } = collectNumbers(args.slice(1), ctx);
      if (error) return error;
      let total = 0;
      for (let i = 0; i < nums.length; i += 1) {
        total += nums[i] / Math.pow(1 + rate, i + 1);
      }
      return total;
    }
    case 'IRR': {
      if (args.length < 1 || args.length > 2) return makeError('#VALUE!');
      const { nums, error } = collectNumbers([args[0]], ctx);
      if (error) return error;
      const guess = args.length >= 2 && !isOmitted(rawArgs[1]) ? argNum(args[1], ctx, 0.1) : 0.1;
      if (isError(guess)) return guess;
      return irrCalc(nums, guess);
    }
    case 'NPER': {
      const rate = argNum(args[0], ctx);
      if (isError(rate)) return rate;
      const pmt = argNum(args[1], ctx);
      if (isError(pmt)) return pmt;
      const pv = argNum(args[2], ctx);
      if (isError(pv)) return pv;
      const fv = args.length >= 4 && !isOmitted(rawArgs[3]) ? argNum(args[3], ctx, 0) : 0;
      if (isError(fv)) return fv;
      const type = args.length >= 5 && !isOmitted(rawArgs[4]) ? argNum(args[4], ctx, 0) : 0;
      if (isError(type)) return type;
      if (rate === 0) return pmt === 0 ? makeError('#DIV/0!') : -(pv + fv) / pmt;
      const z = (pmt * (1 + rate * type)) / rate;
      const ratio = (z - fv) / (pv + z);
      if (ratio <= 0) return makeError('#NUM!');
      return Math.log(ratio) / Math.log(1 + rate);
    }
    case 'RATE': {
      const nper = argNum(args[0], ctx);
      if (isError(nper)) return nper;
      const pmt = argNum(args[1], ctx);
      if (isError(pmt)) return pmt;
      const pv = argNum(args[2], ctx);
      if (isError(pv)) return pv;
      const fv = args.length >= 4 && !isOmitted(rawArgs[3]) ? argNum(args[3], ctx, 0) : 0;
      if (isError(fv)) return fv;
      const type = args.length >= 5 && !isOmitted(rawArgs[4]) ? argNum(args[4], ctx, 0) : 0;
      if (isError(type)) return type;
      const guessVal = args.length >= 6 && !isOmitted(rawArgs[5]) ? argNum(args[5], ctx, 0.1) : 0.1;
      if (isError(guessVal)) return guessVal;
      let rate: number = guessVal;
      if (nper <= 0) return makeError('#NUM!');

      for (let i = 0; i < 100; i += 1) {
        const y = fvCalc(rate, nper, pmt, pv, type) - fv;
        if (Math.abs(y) < 1e-10) return rate;
        const eps = 1e-6;
        const dy = (fvCalc(rate + eps, nper, pmt, pv, type) - fv - y) / eps;
        if (Math.abs(dy) < 1e-14) break;
        const next: number = rate - y / dy;
        if (!Number.isFinite(next) || next <= -1) return makeError('#NUM!');
        if (Math.abs(next - rate) < 1e-10) return next;
        rate = next;
      }
      return makeError('#NUM!');
    }
    case 'SLN': {
      const cost = argNum(args[0], ctx);
      if (isError(cost)) return cost;
      const salvage = argNum(args[1], ctx);
      if (isError(salvage)) return salvage;
      const life = argNum(args[2], ctx);
      if (isError(life)) return life;
      if (life === 0) return makeError('#DIV/0!');
      return (cost - salvage) / life;
    }

    default:
      return makeError('#NAME?');
  }
}

export const SHEET_FUNCTION_CATALOG: readonly SheetFunctionCatalogEntry[] = [
  // Logical
  { name: 'IF', category: 'Logical', signature: 'IF(logical_test, value_if_true, [value_if_false])', description: 'Checks whether a condition is met and returns one value if TRUE and another if FALSE' },
  { name: 'IFS', category: 'Logical', signature: 'IFS(test1, value1, [test2, value2], ...)', description: 'Checks one or more conditions and returns the first matching value' },
  { name: 'IFERROR', category: 'Logical', signature: 'IFERROR(value, value_if_error)', description: 'Returns a fallback value if the expression evaluates to an error' },
  { name: 'IFNA', category: 'Logical', signature: 'IFNA(value, value_if_na)', description: 'Returns a fallback value if the expression evaluates to #N/A' },
  { name: 'SWITCH', category: 'Logical', signature: 'SWITCH(expr, val1, res1, ..., [default])', description: 'Matches an expression against a list of values and returns the corresponding result' },
  { name: 'LET', category: 'Logical', signature: 'LET(name1, val1, ..., calculation)', description: 'Assigns names to calculation results for reuse inside a formula' },
  { name: 'TRUE', category: 'Logical', signature: 'TRUE()', description: 'Returns the logical value TRUE' },
  { name: 'FALSE', category: 'Logical', signature: 'FALSE()', description: 'Returns the logical value FALSE' },
  { name: 'NOT', category: 'Logical', signature: 'NOT(logical)', description: 'Reverses the logic of its argument' },
  { name: 'AND', category: 'Logical', signature: 'AND(logical1, [logical2], ...)', description: 'Returns TRUE if all arguments evaluate to TRUE' },
  { name: 'OR', category: 'Logical', signature: 'OR(logical1, [logical2], ...)', description: 'Returns TRUE if any argument evaluates to TRUE' },
  { name: 'XOR', category: 'Logical', signature: 'XOR(logical1, [logical2], ...)', description: 'Returns a logical Exclusive Or of all arguments' },

  // Math & Trig
  { name: 'SUM', category: 'Math', signature: 'SUM(number1, [number2], ...)', description: 'Adds all the numbers in a range of cells' },
  { name: 'SUMIF', category: 'Math', signature: 'SUMIF(range, criteria, [sum_range])', description: 'Adds the cells specified by a given condition' },
  { name: 'SUMIFS', category: 'Math', signature: 'SUMIFS(sum_range, criteria_range1, criteria1, ...)', description: 'Adds the cells specified by multiple conditions' },
  { name: 'SUMSQ', category: 'Math', signature: 'SUMSQ(number1, [number2], ...)', description: 'Returns the sum of the squares of the arguments' },
  { name: 'PRODUCT', category: 'Math', signature: 'PRODUCT(number1, [number2], ...)', description: 'Multiplies all numbers given as arguments' },
  { name: 'SUMPRODUCT', category: 'Math', signature: 'SUMPRODUCT(array1, [array2], ...)', description: 'Returns the sum of products of corresponding array components' },
  { name: 'SUBTOTAL', category: 'Math', signature: 'SUBTOTAL(function_num, ref1, [ref2], ...)', description: 'Returns a subtotal in a list or database' },
  { name: 'ABS', category: 'Math', signature: 'ABS(number)', description: 'Returns the absolute value of a number' },
  { name: 'SIGN', category: 'Math', signature: 'SIGN(number)', description: 'Returns the sign of a number (-1, 0, or 1)' },
  { name: 'ROUND', category: 'Math', signature: 'ROUND(number, num_digits)', description: 'Rounds a number to a specified number of digits' },
  { name: 'ROUNDUP', category: 'Math', signature: 'ROUNDUP(number, num_digits)', description: 'Rounds a number up, away from zero' },
  { name: 'ROUNDDOWN', category: 'Math', signature: 'ROUNDDOWN(number, num_digits)', description: 'Rounds a number down, toward zero' },
  { name: 'TRUNC', category: 'Math', signature: 'TRUNC(number, [num_digits])', description: 'Truncates a number to an integer or specified decimal places' },
  { name: 'INT', category: 'Math', signature: 'INT(number)', description: 'Rounds a number down to the nearest integer' },
  { name: 'MROUND', category: 'Math', signature: 'MROUND(number, multiple)', description: 'Returns a number rounded to the desired multiple' },
  { name: 'CEILING', category: 'Math', signature: 'CEILING(number, significance)', description: 'Rounds a number up to the nearest multiple of significance' },
  { name: 'CEILING.MATH', category: 'Math', signature: 'CEILING.MATH(number, [significance], [mode])', description: 'Rounds a number up to the nearest integer or multiple' },
  { name: 'FLOOR', category: 'Math', signature: 'FLOOR(number, significance)', description: 'Rounds a number down to the nearest multiple of significance' },
  { name: 'FLOOR.MATH', category: 'Math', signature: 'FLOOR.MATH(number, [significance], [mode])', description: 'Rounds a number down to the nearest integer or multiple' },
  { name: 'MOD', category: 'Math', signature: 'MOD(number, divisor)', description: 'Returns the remainder after a number is divided by a divisor' },
  { name: 'QUOTIENT', category: 'Math', signature: 'QUOTIENT(numerator, denominator)', description: 'Returns the integer portion of a division' },
  { name: 'POWER', category: 'Math', signature: 'POWER(number, power)', description: 'Returns the result of a number raised to a power' },
  { name: 'SQRT', category: 'Math', signature: 'SQRT(number)', description: 'Returns a positive square root' },
  { name: 'EXP', category: 'Math', signature: 'EXP(number)', description: 'Returns e raised to the power of a given number' },
  { name: 'LN', category: 'Math', signature: 'LN(number)', description: 'Returns the natural logarithm of a number' },
  { name: 'LOG', category: 'Math', signature: 'LOG(number, [base])', description: 'Returns the logarithm of a number to a specified base' },
  { name: 'LOG10', category: 'Math', signature: 'LOG10(number)', description: 'Returns the base-10 logarithm of a number' },
  { name: 'PI', category: 'Math', signature: 'PI()', description: 'Returns the value of pi (3.14159265358979)' },
  { name: 'SIN', category: 'Math', signature: 'SIN(number)', description: 'Returns the sine of an angle in radians' },
  { name: 'COS', category: 'Math', signature: 'COS(number)', description: 'Returns the cosine of an angle in radians' },
  { name: 'TAN', category: 'Math', signature: 'TAN(number)', description: 'Returns the tangent of an angle in radians' },
  { name: 'ASIN', category: 'Math', signature: 'ASIN(number)', description: 'Returns the arcsine of a number in radians' },
  { name: 'ACOS', category: 'Math', signature: 'ACOS(number)', description: 'Returns the arccosine of a number in radians' },
  { name: 'ATAN', category: 'Math', signature: 'ATAN(number)', description: 'Returns the arctangent of a number in radians' },
  { name: 'ATAN2', category: 'Math', signature: 'ATAN2(x_num, y_num)', description: 'Returns the arctangent from x- and y-coordinates' },
  { name: 'DEGREES', category: 'Math', signature: 'DEGREES(angle)', description: 'Converts radians to degrees' },
  { name: 'RADIANS', category: 'Math', signature: 'RADIANS(angle)', description: 'Converts degrees to radians' },
  { name: 'FACT', category: 'Math', signature: 'FACT(number)', description: 'Returns the factorial of a number' },
  { name: 'COMBIN', category: 'Math', signature: 'COMBIN(number, number_chosen)', description: 'Returns the number of combinations for a given number of items' },
  { name: 'PERMUT', category: 'Math', signature: 'PERMUT(number, number_chosen)', description: 'Returns the number of permutations for a given number of objects' },
  { name: 'GCD', category: 'Math', signature: 'GCD(number1, [number2], ...)', description: 'Returns the greatest common divisor' },
  { name: 'LCM', category: 'Math', signature: 'LCM(number1, [number2], ...)', description: 'Returns the least common multiple' },
  { name: 'EVEN', category: 'Math', signature: 'EVEN(number)', description: 'Rounds a number up to the nearest even integer' },
  { name: 'ODD', category: 'Math', signature: 'ODD(number)', description: 'Rounds a number up to the nearest odd integer' },
  { name: 'RAND', category: 'Math', signature: 'RAND()', description: 'Returns a random number between 0 and 1' },
  { name: 'RANDBETWEEN', category: 'Math', signature: 'RANDBETWEEN(bottom, top)', description: 'Returns a random integer between the numbers you specify' },

  // Statistical
  { name: 'AVERAGE', category: 'Stats', signature: 'AVERAGE(number1, [number2], ...)', description: 'Returns the average (arithmetic mean) of its arguments' },
  { name: 'AVERAGEA', category: 'Stats', signature: 'AVERAGEA(value1, [value2], ...)', description: 'Returns the average including text and logical values' },
  { name: 'AVERAGEIF', category: 'Stats', signature: 'AVERAGEIF(range, criteria, [average_range])', description: 'Returns the average of cells that meet a single criterion' },
  { name: 'AVERAGEIFS', category: 'Stats', signature: 'AVERAGEIFS(avg_range, criteria_range1, criteria1, ...)', description: 'Returns the average of cells that meet multiple criteria' },
  { name: 'COUNT', category: 'Stats', signature: 'COUNT(value1, [value2], ...)', description: 'Counts how many numbers are in the list of arguments' },
  { name: 'COUNTA', category: 'Stats', signature: 'COUNTA(value1, [value2], ...)', description: 'Counts how many non-empty values are in the list of arguments' },
  { name: 'COUNTBLANK', category: 'Stats', signature: 'COUNTBLANK(range)', description: 'Counts empty cells in a range' },
  { name: 'COUNTIF', category: 'Stats', signature: 'COUNTIF(range, criteria)', description: 'Counts cells within a range that meet a single condition' },
  { name: 'COUNTIFS', category: 'Stats', signature: 'COUNTIFS(criteria_range1, criteria1, ...)', description: 'Counts cells across ranges that meet multiple conditions' },
  { name: 'MIN', category: 'Stats', signature: 'MIN(number1, [number2], ...)', description: 'Returns the minimum numeric value' },
  { name: 'MINA', category: 'Stats', signature: 'MINA(value1, [value2], ...)', description: 'Returns the smallest value including text and logical values' },
  { name: 'MAX', category: 'Stats', signature: 'MAX(number1, [number2], ...)', description: 'Returns the maximum numeric value' },
  { name: 'MAXA', category: 'Stats', signature: 'MAXA(value1, [value2], ...)', description: 'Returns the largest value including text and logical values' },
  { name: 'MINIFS', category: 'Stats', signature: 'MINIFS(min_range, criteria_range1, criteria1, ...)', description: 'Returns the minimum value among cells matching criteria' },
  { name: 'MAXIFS', category: 'Stats', signature: 'MAXIFS(max_range, criteria_range1, criteria1, ...)', description: 'Returns the maximum value among cells matching criteria' },
  { name: 'MEDIAN', category: 'Stats', signature: 'MEDIAN(number1, [number2], ...)', description: 'Returns the median of the given numbers' },
  { name: 'MODE', category: 'Stats', signature: 'MODE(number1, [number2], ...)', description: 'Returns the most frequently occurring value' },
  { name: 'MODE.SNGL', category: 'Stats', signature: 'MODE.SNGL(number1, [number2], ...)', description: 'Returns the single most frequently occurring value' },
  { name: 'STDEV', category: 'Stats', signature: 'STDEV(number1, [number2], ...)', description: 'Estimates standard deviation based on a sample' },
  { name: 'STDEV.S', category: 'Stats', signature: 'STDEV.S(number1, [number2], ...)', description: 'Estimates standard deviation based on a sample' },
  { name: 'STDEVP', category: 'Stats', signature: 'STDEVP(number1, [number2], ...)', description: 'Calculates standard deviation based on the entire population' },
  { name: 'STDEV.P', category: 'Stats', signature: 'STDEV.P(number1, [number2], ...)', description: 'Calculates standard deviation based on the entire population' },
  { name: 'VAR', category: 'Stats', signature: 'VAR(number1, [number2], ...)', description: 'Estimates variance based on a sample' },
  { name: 'VAR.S', category: 'Stats', signature: 'VAR.S(number1, [number2], ...)', description: 'Estimates variance based on a sample' },
  { name: 'VARP', category: 'Stats', signature: 'VARP(number1, [number2], ...)', description: 'Calculates variance based on the entire population' },
  { name: 'VAR.P', category: 'Stats', signature: 'VAR.P(number1, [number2], ...)', description: 'Calculates variance based on the entire population' },
  { name: 'PERCENTILE', category: 'Stats', signature: 'PERCENTILE(array, k)', description: 'Returns the k-th percentile of values in a range' },
  { name: 'PERCENTILE.INC', category: 'Stats', signature: 'PERCENTILE.INC(array, k)', description: 'Returns the k-th percentile (0..1 inclusive)' },
  { name: 'QUARTILE', category: 'Stats', signature: 'QUARTILE(array, quart)', description: 'Returns the quartile of a data set' },
  { name: 'QUARTILE.INC', category: 'Stats', signature: 'QUARTILE.INC(array, quart)', description: 'Returns the quartile of a data set (inclusive)' },
  { name: 'LARGE', category: 'Stats', signature: 'LARGE(array, k)', description: 'Returns the k-th largest value in a data set' },
  { name: 'SMALL', category: 'Stats', signature: 'SMALL(array, k)', description: 'Returns the k-th smallest value in a data set' },
  { name: 'RANK', category: 'Stats', signature: 'RANK(number, ref, [order])', description: 'Returns the rank of a number in a list of numbers' },
  { name: 'RANK.EQ', category: 'Stats', signature: 'RANK.EQ(number, ref, [order])', description: 'Returns the rank of a number in a list (ties share top rank)' },
  { name: 'CORREL', category: 'Stats', signature: 'CORREL(array1, array2)', description: 'Returns the correlation coefficient between two data sets' },
  { name: 'SLOPE', category: 'Stats', signature: 'SLOPE(known_y_s, known_x_s)', description: 'Returns the slope of the linear regression line' },
  { name: 'INTERCEPT', category: 'Stats', signature: 'INTERCEPT(known_y_s, known_x_s)', description: 'Returns the y-intercept of the linear regression line' },

  // Lookup & Reference
  { name: 'VLOOKUP', category: 'Lookup', signature: 'VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])', description: 'Searches the first column of a table and returns a value in the same row' },
  { name: 'HLOOKUP', category: 'Lookup', signature: 'HLOOKUP(lookup_value, table_array, row_index_num, [range_lookup])', description: 'Searches the top row of a table and returns a value in the same column' },
  { name: 'XLOOKUP', category: 'Lookup', signature: 'XLOOKUP(lookup, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])', description: 'Searches a range or array and returns the corresponding item' },
  { name: 'XMATCH', category: 'Lookup', signature: 'XMATCH(lookup_value, lookup_array, [match_mode], [search_mode])', description: 'Returns the relative position of an item in an array' },
  { name: 'INDEX', category: 'Lookup', signature: 'INDEX(array, row_num, [column_num])', description: 'Returns the value at a given row and column position' },
  { name: 'MATCH', category: 'Lookup', signature: 'MATCH(lookup_value, lookup_array, [match_type])', description: 'Searches for a specified item in a range and returns its relative position' },
  { name: 'LOOKUP', category: 'Lookup', signature: 'LOOKUP(lookup_value, lookup_vector, [result_vector])', description: 'Looks up a value in a sorted vector or array' },
  { name: 'CHOOSE', category: 'Lookup', signature: 'CHOOSE(index_num, value1, [value2], ...)', description: 'Chooses a value from a list based on an index number' },
  { name: 'ADDRESS', category: 'Lookup', signature: 'ADDRESS(row_num, column_num, [abs_num], [a1], [sheet_text])', description: 'Creates a cell reference text from row and column numbers' },
  { name: 'ROW', category: 'Lookup', signature: 'ROW([reference])', description: 'Returns the row number of a reference' },
  { name: 'COLUMN', category: 'Lookup', signature: 'COLUMN([reference])', description: 'Returns the column number of a reference' },
  { name: 'ROWS', category: 'Lookup', signature: 'ROWS(array)', description: 'Returns the number of rows in a reference or array' },
  { name: 'COLUMNS', category: 'Lookup', signature: 'COLUMNS(array)', description: 'Returns the number of columns in a reference or array' },
  { name: 'AREAS', category: 'Lookup', signature: 'AREAS(reference)', description: 'Returns the number of areas in a reference' },
  { name: 'OFFSET', category: 'Lookup', signature: 'OFFSET(reference, rows, cols, [height], [width])', description: 'Returns a reference offset from a given starting cell or range' },
  { name: 'INDIRECT', category: 'Lookup', signature: 'INDIRECT(ref_text, [a1])', description: 'Returns the reference specified by a text string' },

  // Dynamic Arrays & Google Sheets
  { name: 'TRANSPOSE', category: 'Array', signature: 'TRANSPOSE(array)', description: 'Swaps the rows and columns of an array' },
  { name: 'UNIQUE', category: 'Array', signature: 'UNIQUE(array, [by_col], [exactly_once])', description: 'Returns a list of unique values in a range or array' },
  { name: 'FILTER', category: 'Array', signature: 'FILTER(array, include, [if_empty])', description: 'Filters a range of data based on criteria you define' },
  { name: 'SORT', category: 'Array', signature: 'SORT(array, [sort_index], [sort_order], [by_col])', description: 'Sorts the contents of a range or array' },
  { name: 'SORTBY', category: 'Array', signature: 'SORTBY(array, by_array1, [sort_order1], ...)', description: 'Sorts a range based on values in one or more corresponding ranges' },
  { name: 'SEQUENCE', category: 'Array', signature: 'SEQUENCE(rows, [columns], [start], [step])', description: 'Generates a list of sequential numbers in an array' },
  { name: 'TAKE', category: 'Array', signature: 'TAKE(array, rows, [columns])', description: 'Returns a specified number of contiguous rows or columns from the start or end' },
  { name: 'DROP', category: 'Array', signature: 'DROP(array, rows, [columns])', description: 'Excludes a specified number of rows or columns from the start or end' },
  { name: 'CHOOSEROWS', category: 'Array', signature: 'CHOOSEROWS(array, row_num1, [row_num2], ...)', description: 'Returns the specified rows from an array' },
  { name: 'CHOOSECOLS', category: 'Array', signature: 'CHOOSECOLS(array, col_num1, [col_num2], ...)', description: 'Returns the specified columns from an array' },
  { name: 'VSTACK', category: 'Array', signature: 'VSTACK(array1, [array2], ...)', description: 'Appends arrays vertically into a single array' },
  { name: 'HSTACK', category: 'Array', signature: 'HSTACK(array1, [array2], ...)', description: 'Appends arrays horizontally into a single array' },
  { name: 'TOCOL', category: 'Array', signature: 'TOCOL(array, [ignore], [scan_by_column])', description: 'Transforms an array into a single column' },
  { name: 'TOROW', category: 'Array', signature: 'TOROW(array, [ignore], [scan_by_column])', description: 'Transforms an array into a single row' },
  { name: 'FLATTEN', category: 'Sheets', signature: 'FLATTEN(range1, [range2], ...)', description: 'Flattens all values from one or more ranges into a single column' },
  { name: 'WRAPROWS', category: 'Array', signature: 'WRAPROWS(vector, wrap_count, [pad_with])', description: 'Wraps a row or column vector into rows of a specified length' },
  { name: 'WRAPCOLS', category: 'Array', signature: 'WRAPCOLS(vector, wrap_count, [pad_with])', description: 'Wraps a row or column vector into columns of a specified length' },
  { name: 'ARRAYFORMULA', category: 'Sheets', signature: 'ARRAYFORMULA(expression)', description: 'Enables array evaluation across ranges (Google Sheets)' },
  { name: 'ARRAY_CONSTRAIN', category: 'Sheets', signature: 'ARRAY_CONSTRAIN(input_range, num_rows, num_cols)', description: 'Constrains an array result to a specified size' },
  { name: 'JOIN', category: 'Sheets', signature: 'JOIN(delimiter, value_or_array1, ...)', description: 'Concatenates elements of arrays using a delimiter' },
  { name: 'SPLIT', category: 'Sheets', signature: 'SPLIT(text, delimiter, [split_by_each], [remove_empty_text])', description: 'Divides text around a specified character or string (Google Sheets)' },

  // Text & Regex
  { name: 'CONCAT', category: 'Text', signature: 'CONCAT(text1, [text2], ...)', description: 'Combines text from multiple ranges or strings' },
  { name: 'CONCATENATE', category: 'Text', signature: 'CONCATENATE(text1, [text2], ...)', description: 'Joins two or more text strings into one' },
  { name: 'TEXTJOIN', category: 'Text', signature: 'TEXTJOIN(delimiter, ignore_empty, text1, ...)', description: 'Combines text from multiple ranges with a delimiter' },
  { name: 'TEXTSPLIT', category: 'Text', signature: 'TEXTSPLIT(text, col_delimiter, [row_delimiter], [ignore_empty])', description: 'Splits text strings into rows and columns using delimiters' },
  { name: 'TEXTBEFORE', category: 'Text', signature: 'TEXTBEFORE(text, delimiter, [instance_num])', description: 'Returns text that occurs before a given delimiter' },
  { name: 'TEXTAFTER', category: 'Text', signature: 'TEXTAFTER(text, delimiter, [instance_num])', description: 'Returns text that occurs after a given delimiter' },
  { name: 'LEFT', category: 'Text', signature: 'LEFT(text, [num_chars])', description: 'Returns the leftmost characters from a text value' },
  { name: 'RIGHT', category: 'Text', signature: 'RIGHT(text, [num_chars])', description: 'Returns the rightmost characters from a text value' },
  { name: 'MID', category: 'Text', signature: 'MID(text, start_num, num_chars)', description: 'Returns a specific number of characters starting at a position' },
  { name: 'LEN', category: 'Text', signature: 'LEN(text)', description: 'Returns the number of characters in a text string' },
  { name: 'TRIM', category: 'Text', signature: 'TRIM(text)', description: 'Removes extra spaces from text' },
  { name: 'CLEAN', category: 'Text', signature: 'CLEAN(text)', description: 'Removes nonprintable characters from text' },
  { name: 'LOWER', category: 'Text', signature: 'LOWER(text)', description: 'Converts text to lowercase' },
  { name: 'UPPER', category: 'Text', signature: 'UPPER(text)', description: 'Converts text to uppercase' },
  { name: 'PROPER', category: 'Text', signature: 'PROPER(text)', description: 'Capitalizes the first letter in each word of a text value' },
  { name: 'FIND', category: 'Text', signature: 'FIND(find_text, within_text, [start_num])', description: 'Finds one text value within another (case-sensitive)' },
  { name: 'SEARCH', category: 'Text', signature: 'SEARCH(find_text, within_text, [start_num])', description: 'Finds one text value within another (case-insensitive, wildcards)' },
  { name: 'SUBSTITUTE', category: 'Text', signature: 'SUBSTITUTE(text, old_text, new_text, [instance_num])', description: 'Substitutes new text for old text in a text string' },
  { name: 'REPLACE', category: 'Text', signature: 'REPLACE(old_text, start_num, num_chars, new_text)', description: 'Replaces characters within text by position' },
  { name: 'REPT', category: 'Text', signature: 'REPT(text, number_times)', description: 'Repeats text a given number of times' },
  { name: 'EXACT', category: 'Text', signature: 'EXACT(text1, text2)', description: 'Checks to see if two text values are identical (case-sensitive)' },
  { name: 'VALUE', category: 'Text', signature: 'VALUE(text)', description: 'Converts a text argument to a number' },
  { name: 'NUMBERVALUE', category: 'Text', signature: 'NUMBERVALUE(text, [decimal_sep], [group_sep])', description: 'Converts text to a number in a locale-independent way' },
  { name: 'T', category: 'Text', signature: 'T(value)', description: 'Returns text if the value is text, otherwise an empty string' },
  { name: 'N', category: 'Text', signature: 'N(value)', description: 'Converts a value to a number' },
  { name: 'CHAR', category: 'Text', signature: 'CHAR(number)', description: 'Returns the character specified by a code number' },
  { name: 'UNICHAR', category: 'Text', signature: 'UNICHAR(number)', description: 'Returns the Unicode character referenced by a numeric value' },
  { name: 'CODE', category: 'Text', signature: 'CODE(text)', description: 'Returns a numeric code for the first character in a text string' },
  { name: 'UNICODE', category: 'Text', signature: 'UNICODE(text)', description: 'Returns the Unicode code point of the first character' },
  { name: 'FIXED', category: 'Text', signature: 'FIXED(number, [decimals], [no_commas])', description: 'Formats a number as text with a fixed number of decimals' },
  { name: 'DOLLAR', category: 'Text', signature: 'DOLLAR(number, [decimals])', description: 'Formats a number as currency text' },
  { name: 'TEXT', category: 'Text', signature: 'TEXT(value, format_text)', description: 'Formats a number and converts it to text' },
  { name: 'REGEXMATCH', category: 'Regex', signature: 'REGEXMATCH(text, regular_expression)', description: 'Returns TRUE if text matches a regular expression' },
  { name: 'REGEXEXTRACT', category: 'Regex', signature: 'REGEXEXTRACT(text, regular_expression)', description: 'Extracts the first matching substring using a regular expression' },
  { name: 'REGEXREPLACE', category: 'Regex', signature: 'REGEXREPLACE(text, regular_expression, replacement)', description: 'Replaces part of a text string using a regular expression' },

  // Date & Time
  { name: 'DATE', category: 'Date', signature: 'DATE(year, month, day)', description: 'Returns the serial number of a particular date' },
  { name: 'TIME', category: 'Date', signature: 'TIME(hour, minute, second)', description: 'Returns the serial number of a particular time' },
  { name: 'DATEVALUE', category: 'Date', signature: 'DATEVALUE(date_text)', description: 'Converts a date stored as text to a serial number' },
  { name: 'TIMEVALUE', category: 'Date', signature: 'TIMEVALUE(time_text)', description: 'Converts a time stored as text to a serial number' },
  { name: 'TODAY', category: 'Date', signature: 'TODAY()', description: 'Returns the serial number of today\'s date' },
  { name: 'NOW', category: 'Date', signature: 'NOW()', description: 'Returns the serial number of the current date and time' },
  { name: 'YEAR', category: 'Date', signature: 'YEAR(serial_number)', description: 'Returns the year corresponding to a date' },
  { name: 'MONTH', category: 'Date', signature: 'MONTH(serial_number)', description: 'Returns the month of a date (1-12)' },
  { name: 'DAY', category: 'Date', signature: 'DAY(serial_number)', description: 'Returns the day of a month (1-31)' },
  { name: 'HOUR', category: 'Date', signature: 'HOUR(serial_number)', description: 'Returns the hour of a time value (0-23)' },
  { name: 'MINUTE', category: 'Date', signature: 'MINUTE(serial_number)', description: 'Returns the minute of a time value (0-59)' },
  { name: 'SECOND', category: 'Date', signature: 'SECOND(serial_number)', description: 'Returns the second of a time value (0-59)' },
  { name: 'WEEKDAY', category: 'Date', signature: 'WEEKDAY(serial_number, [return_type])', description: 'Returns the day of the week corresponding to a date' },
  { name: 'WEEKNUM', category: 'Date', signature: 'WEEKNUM(serial_number, [return_type])', description: 'Returns the week number of a date' },
  { name: 'ISOWEEKNUM', category: 'Date', signature: 'ISOWEEKNUM(date)', description: 'Returns the ISO week number of the year for a given date' },
  { name: 'EDATE', category: 'Date', signature: 'EDATE(start_date, months)', description: 'Returns a date a specified number of months before or after start_date' },
  { name: 'EOMONTH', category: 'Date', signature: 'EOMONTH(start_date, months)', description: 'Returns the last day of the month before or after a specified number of months' },
  { name: 'DAYS', category: 'Date', signature: 'DAYS(end_date, start_date)', description: 'Returns the number of days between two dates' },
  { name: 'DATEDIF', category: 'Date', signature: 'DATEDIF(start_date, end_date, unit)', description: 'Calculates the number of days, months, or years between two dates' },
  { name: 'YEARFRAC', category: 'Date', signature: 'YEARFRAC(start_date, end_date, [basis])', description: 'Returns the fraction of the year represented by whole days between two dates' },
  { name: 'NETWORKDAYS', category: 'Date', signature: 'NETWORKDAYS(start_date, end_date, [holidays])', description: 'Returns the number of whole working days between two dates' },
  { name: 'WORKDAY', category: 'Date', signature: 'WORKDAY(start_date, days, [holidays])', description: 'Returns a date a specified number of working days before or after start_date' },

  // Information
  { name: 'ISBLANK', category: 'Info', signature: 'ISBLANK(value)', description: 'Returns TRUE if the value is blank' },
  { name: 'ISNUMBER', category: 'Info', signature: 'ISNUMBER(value)', description: 'Returns TRUE if the value is a number' },
  { name: 'ISTEXT', category: 'Info', signature: 'ISTEXT(value)', description: 'Returns TRUE if the value is text' },
  { name: 'ISNONTEXT', category: 'Info', signature: 'ISNONTEXT(value)', description: 'Returns TRUE if the value is not text' },
  { name: 'ISLOGICAL', category: 'Info', signature: 'ISLOGICAL(value)', description: 'Returns TRUE if the value is a logical value (TRUE/FALSE)' },
  { name: 'ISERROR', category: 'Info', signature: 'ISERROR(value)', description: 'Returns TRUE if the value is any error value' },
  { name: 'ISERR', category: 'Info', signature: 'ISERR(value)', description: 'Returns TRUE if the value is any error value except #N/A' },
  { name: 'ISNA', category: 'Info', signature: 'ISNA(value)', description: 'Returns TRUE if the value is the #N/A error value' },
  { name: 'ISFORMULA', category: 'Info', signature: 'ISFORMULA(reference)', description: 'Returns TRUE if the referenced cell contains a formula' },
  { name: 'ISREF', category: 'Info', signature: 'ISREF(value)', description: 'Returns TRUE if the value is a cell reference' },
  { name: 'ISEVEN', category: 'Info', signature: 'ISEVEN(number)', description: 'Returns TRUE if the number is even' },
  { name: 'ISODD', category: 'Info', signature: 'ISODD(number)', description: 'Returns TRUE if the number is odd' },
  { name: 'ERROR.TYPE', category: 'Info', signature: 'ERROR.TYPE(error_val)', description: 'Returns a number corresponding to an error type' },
  { name: 'TYPE', category: 'Info', signature: 'TYPE(value)', description: 'Returns a number indicating the data type of a value' },
  { name: 'NA', category: 'Info', signature: 'NA()', description: 'Returns the error value #N/A' },

  // Financial
  { name: 'PMT', category: 'Financial', signature: 'PMT(rate, nper, pv, [fv], [type])', description: 'Calculates the periodic payment for a loan based on constant payments' },
  { name: 'FV', category: 'Financial', signature: 'FV(rate, nper, pmt, [pv], [type])', description: 'Returns the future value of an investment' },
  { name: 'PV', category: 'Financial', signature: 'PV(rate, nper, pmt, [fv], [type])', description: 'Returns the present value of a loan or investment' },
  { name: 'NPV', category: 'Financial', signature: 'NPV(rate, value1, [value2], ...)', description: 'Calculates the net present value of an investment' },
  { name: 'IRR', category: 'Financial', signature: 'IRR(values, [guess])', description: 'Returns the internal rate of return for a series of cash flows' },
  { name: 'NPER', category: 'Financial', signature: 'NPER(rate, pmt, pv, [fv], [type])', description: 'Returns the number of periods for an investment' },
  { name: 'RATE', category: 'Financial', signature: 'RATE(nper, pmt, pv, [fv], [type], [guess])', description: 'Returns the interest rate per period of an annuity' },
  { name: 'SLN', category: 'Financial', signature: 'SLN(cost, salvage, life)', description: 'Returns the straight-line depreciation of an asset for one period' },
];
