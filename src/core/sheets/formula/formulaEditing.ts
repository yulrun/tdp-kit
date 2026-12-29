/**
 * Pure TypeScript Formula Bar editing helpers:
 * - colored cell/range reference highlighting
 * - function autocomplete token detection & catalog filtering
 * - active function call parameter context
 * - click-to-insert cell/range references while editing a formula
 * Zero React / DOM dependencies.
 */

import type { SRangeRef } from '../../../types/sheets';
import { parseRangeA1 } from '../cellAddress';
import { SHEET_FUNCTION_CATALOG, type SheetFunctionCatalogEntry } from './functions';

export const FORMULA_REF_COLORS: readonly string[] = [
  '#0070C0',
  '#C00000',
  '#7030A0',
  '#008000',
  '#C55A11',
  '#008B8B',
];

export interface FormulaHighlightSpan {
  start: number; // inclusive char index in formulaText (with leading '=')
  end: number; // exclusive char index
  text: string;
  sheetName: string | null; // null = current sheet
  range: SRangeRef;
  color: string;
  isCurrentSheet: boolean;
}

const REF_SCAN_RE =
  /((?:'(?:[^']|'')*'!|[A-Za-z0-9_.\u0080-\uFFFF]+!))?(\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?)(?![A-Za-z0-9_(])/g;

function normalizeSheetPrefix(rawPrefix: string): string {
  const withoutBang = rawPrefix.slice(0, -1);
  if (withoutBang.startsWith("'") && withoutBang.endsWith("'")) {
    return withoutBang.slice(1, -1).replace(/''/g, "'");
  }
  return withoutBang;
}

/**
 * Finds cell/range references in `formulaText` outside double-quoted string literals
 * and assigns consistent Excel-style highlight colors per unique reference.
 */
export function extractFormulaHighlights(
  formulaText: string,
  activeSheetName: string,
): FormulaHighlightSpan[] {
  if (!formulaText.startsWith('=')) return [];

  const spans: FormulaHighlightSpan[] = [];
  const colorByKey = new Map<string, string>();
  let nextColorIdx = 0;

  let i = 1;
  while (i < formulaText.length) {
    if (formulaText[i] === '"') {
      i += 1;
      while (i < formulaText.length) {
        if (formulaText[i] === '"') {
          if (formulaText[i + 1] === '"') {
            i += 2;
            continue;
          }
          i += 1;
          break;
        }
        i += 1;
      }
      continue;
    }

    const segStart = i;
    while (i < formulaText.length && formulaText[i] !== '"') {
      i += 1;
    }
    const segment = formulaText.slice(segStart, i);

    REF_SCAN_RE.lastIndex = 0;
    let m: RegExpExecArray | null;
    while ((m = REF_SCAN_RE.exec(segment)) !== null) {
      const localOffset = m.index;
      const prefix = m[1] ?? '';
      const addrPart = m[2];
      // Guard against suffixes inside identifiers like LOG10 or ATAN2
      if (!prefix && localOffset > 0) {
        const prev = segment[localOffset - 1];
        if (/[A-Za-z0-9_.]/.test(prev)) continue;
      }
      const range = parseRangeA1(addrPart);
      if (!range) continue;

      const sheetName = prefix ? normalizeSheetPrefix(prefix) : null;
      const isCurrentSheet =
        sheetName === null || sheetName.toLowerCase() === activeSheetName.toLowerCase();

      const key = `${(sheetName ?? activeSheetName).toLowerCase()}!${addrPart.replace(/\$/g, '').toUpperCase()}`;
      let color = colorByKey.get(key);
      if (!color) {
        color = FORMULA_REF_COLORS[nextColorIdx % FORMULA_REF_COLORS.length];
        colorByKey.set(key, color);
        nextColorIdx += 1;
      }

      const start = segStart + localOffset;
      const end = start + m[0].length;
      spans.push({
        start,
        end,
        text: m[0],
        sheetName,
        range,
        color,
        isCurrentSheet,
      });
    }
  }

  return spans;
}

function isInsideStringLiteral(text: string, pos: number): boolean {
  let inQuotes = false;
  let i = 0;
  while (i < pos && i < text.length) {
    if (text[i] === '"') {
      if (inQuotes && text[i + 1] === '"') {
        i += 2;
        continue;
      }
      inQuotes = !inQuotes;
    }
    i += 1;
  }
  return inQuotes;
}

const PURE_CELL_REF_RE = /^[A-Za-z]{1,3}\d+$/;

export interface ActiveFunctionToken {
  prefix: string;
  start: number;
  end: number;
}

/**
 * Detects when the caret is typing a function name inside a formula (for autocomplete).
 */
export function findActiveFunctionToken(
  formulaText: string,
  cursorPos: number,
): ActiveFunctionToken | null {
  if (!formulaText.startsWith('=')) return null;
  const pos = Math.max(1, Math.min(formulaText.length, cursorPos));
  if (isInsideStringLiteral(formulaText, pos)) return null;

  let start = pos;
  while (start > 1 && /[A-Za-z0-9_.]/.test(formulaText[start - 1])) {
    start -= 1;
  }
  let end = pos;
  while (end < formulaText.length && /[A-Za-z0-9_.]/.test(formulaText[end])) {
    end += 1;
  }

  if (start === pos) return null;
  const prefix = formulaText.slice(start, pos);
  if (!/^[A-Za-z_]/.test(prefix)) return null;
  if (PURE_CELL_REF_RE.test(prefix)) return null;

  const prevChar = formulaText[start - 1];
  // Do not autocomplete sheet-qualified references like Sheet1!VAL
  if (prevChar === '!' || prevChar === '$') return null;
  // Valid leading delimiters before a function name
  if (
    prevChar !== '=' &&
    prevChar !== '(' &&
    prevChar !== ',' &&
    prevChar !== ';' &&
    prevChar !== ' ' &&
    prevChar !== '+' &&
    prevChar !== '-' &&
    prevChar !== '*' &&
    prevChar !== '/' &&
    prevChar !== '^' &&
    prevChar !== '&' &&
    prevChar !== '<' &&
    prevChar !== '>' &&
    prevChar !== '{'
  ) {
    return null;
  }

  return { prefix, start, end };
}

export interface ActiveFunctionCallContext {
  fnName: string;
  argIndex: number;
  entry: SheetFunctionCatalogEntry | null;
}

/**
 * Finds the innermost enclosing function call at `cursorPos` and the active 0-based argument index.
 */
export function findActiveFunctionCallContext(
  formulaText: string,
  cursorPos: number,
): ActiveFunctionCallContext | null {
  if (!formulaText.startsWith('=')) return null;
  const pos = Math.max(1, Math.min(formulaText.length, cursorPos));
  if (isInsideStringLiteral(formulaText, pos)) return null;

  const stack: Array<{ fnName: string; argIndex: number }> = [];
  let inQuotes = false;

  for (let i = 1; i < pos; i += 1) {
    const ch = formulaText[i];
    if (ch === '"') {
      if (inQuotes && formulaText[i + 1] === '"') {
        i += 1;
        continue;
      }
      inQuotes = !inQuotes;
      continue;
    }
    if (inQuotes) continue;

    if (ch === '(') {
      let nameEnd = i;
      let nameStart = nameEnd;
      while (nameStart > 1 && /[A-Za-z0-9_.]/.test(formulaText[nameStart - 1])) {
        nameStart -= 1;
      }
      const fnName = formulaText.slice(nameStart, nameEnd).toUpperCase();
      stack.push({ fnName, argIndex: 0 });
    } else if (ch === ')') {
      stack.pop();
    } else if ((ch === ',' || ch === ';') && stack.length > 0) {
      stack[stack.length - 1].argIndex += 1;
    }
  }

  for (let i = stack.length - 1; i >= 0; i -= 1) {
    const frame = stack[i];
    if (!frame.fnName) continue;
    const entry =
      SHEET_FUNCTION_CATALOG.find((item) => item.name.toUpperCase() === frame.fnName) ?? null;
    return { fnName: frame.fnName, argIndex: frame.argIndex, entry };
  }
  return null;
}

/**
 * Filters `SHEET_FUNCTION_CATALOG` with prefix matches first, then substring matches.
 */
export function filterFunctionCatalog(
  prefix: string,
  limit = 12,
): SheetFunctionCatalogEntry[] {
  const query = prefix.trim().toUpperCase();
  if (!query) return SHEET_FUNCTION_CATALOG.slice(0, limit);

  const startsWith: SheetFunctionCatalogEntry[] = [];
  const contains: SheetFunctionCatalogEntry[] = [];

  for (const entry of SHEET_FUNCTION_CATALOG) {
    const upper = entry.name.toUpperCase();
    if (upper.startsWith(query)) {
      startsWith.push(entry);
    } else if (upper.includes(query)) {
      contains.push(entry);
    }
  }

  startsWith.sort((a, b) => a.name.length - b.name.length || a.name.localeCompare(b.name));
  contains.sort((a, b) => a.name.localeCompare(b.name));

  return [...startsWith, ...contains].slice(0, limit);
}

/**
 * Returns `true` when clicking a cell on the grid should insert a reference into the active formula.
 */
export function canInsertCellRefAtCursor(formulaText: string, cursorPos: number): boolean {
  if (!formulaText.startsWith('=')) return false;
  const pos = Math.max(1, Math.min(formulaText.length, cursorPos));
  if (isInsideStringLiteral(formulaText, pos)) return false;

  let i = pos - 1;
  while (i >= 0 && (formulaText[i] === ' ' || formulaText[i] === '\t')) {
    i -= 1;
  }
  if (i < 0) return false;
  const prev = formulaText[i];
  return (
    prev === '=' ||
    prev === '(' ||
    prev === ',' ||
    prev === ';' ||
    prev === '+' ||
    prev === '-' ||
    prev === '*' ||
    prev === '/' ||
    prev === '^' ||
    prev === '&' ||
    prev === '<' ||
    prev === '>' ||
    prev === ':'
  );
}

/**
 * Inserts or replaces a cell/range reference inside `formulaText` and returns the updated text & caret.
 */
export function insertOrReplaceRefInFormula(
  formulaText: string,
  cursorPos: number,
  refText: string,
  replaceSpan?: { start: number; end: number },
): { text: string; caretPos: number; span: { start: number; end: number } } {
  const start = replaceSpan
    ? Math.max(0, Math.min(formulaText.length, replaceSpan.start))
    : Math.max(0, Math.min(formulaText.length, cursorPos));
  const end = replaceSpan
    ? Math.max(start, Math.min(formulaText.length, replaceSpan.end))
    : start;
  const text = `${formulaText.slice(0, start)}${refText}${formulaText.slice(end)}`;
  const newEnd = start + refText.length;
  return {
    text,
    caretPos: newEnd,
    span: { start, end: newEnd },
  };
}
