/**
 * Excel & Google Sheets formula lexer.
 * Pure TypeScript — zero React / DOM dependencies.
 */

import type { SCellErrorCode } from '../../../types/sheets';
import { letterToCol, MAX_EXCEL_COLS, MAX_EXCEL_ROWS } from '../cellAddress';

export type FormulaTokenType =
  | 'number'
  | 'string'
  | 'boolean'
  | 'error'
  | 'sheetRef' // e.g. Sheet1! or 'My Sheet'! or Sheet1:Sheet3!
  | 'cellRef' // e.g. A1, $A$1
  | 'colRef' // e.g. A, $A (when part of A:C)
  | 'rowRef' // e.g. 1, $1 (when part of 1:5)
  | 'ident' // function name, named range, etc.
  | 'op' // +, -, *, /, ^, &, =, <>, <, <=, >, >=, %
  | 'colon'
  | 'comma'
  | 'semi'
  | 'lparen'
  | 'rparen'
  | 'lbrace'
  | 'rbrace'
  | 'eof';

export interface FormulaToken {
  type: FormulaTokenType;
  raw: string;
  numValue?: number;
  strValue?: string;
  boolValue?: boolean;
  errCode?: SCellErrorCode;
  sheetName?: string;
  endSheetName?: string;
  row?: number;
  col?: number;
  absRow?: boolean;
  absCol?: boolean;
}

const KNOWN_ERRORS = new Set<string>([
  '#DIV/0!',
  '#N/A',
  '#NAME?',
  '#NULL!',
  '#NUM!',
  '#REF!',
  '#VALUE!',
  '#SPILL!',
  '#CALC!',
]);

const CELL_REF_FULL_RE = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})$/;
const COL_ONLY_RE = /^(\$?)([A-Za-z]{1,3})$/;
const ROW_ONLY_RE = /^(\$?)(\d{1,7})$/;

function isDigit(ch: string): boolean {
  return ch >= '0' && ch <= '9';
}

function isIdentStart(ch: string): boolean {
  return (
    (ch >= 'A' && ch <= 'Z') ||
    (ch >= 'a' && ch <= 'z') ||
    ch === '_' ||
    ch === '\\' ||
    ch.charCodeAt(0) >= 0x80
  );
}

function isIdentChar(ch: string): boolean {
  return isIdentStart(ch) || isDigit(ch) || ch === '.';
}

function parseCellRefToken(raw: string): Omit<FormulaToken, 'type' | 'raw'> | null {
  const m = CELL_REF_FULL_RE.exec(raw);
  if (!m) return null;
  let col: number;
  try {
    col = letterToCol(m[2]);
  } catch {
    return null;
  }
  const row = Number(m[4]) - 1;
  if (col < 0 || col >= MAX_EXCEL_COLS || row < 0 || row >= MAX_EXCEL_ROWS) return null;
  return {
    col,
    row,
    absCol: m[1] === '$',
    absRow: m[3] === '$',
  };
}

function parseSheetPrefix(rawPrefix: string): { sheetName: string; endSheetName?: string } {
  const colonIdx = rawPrefix.indexOf(':');
  if (colonIdx >= 0) {
    return {
      sheetName: rawPrefix.slice(0, colonIdx),
      endSheetName: rawPrefix.slice(colonIdx + 1),
    };
  }
  return { sheetName: rawPrefix };
}

/**
 * Tokenizes an Excel/Google Sheets formula string (leading `=` optional).
 */
export function tokenizeFormula(formula: string): FormulaToken[] {
  const input = formula.trimStart().startsWith('=') ? formula.trimStart().slice(1) : formula;
  const tokens: FormulaToken[] = [];
  let i = 0;
  const len = input.length;

  while (i < len) {
    const ch = input[i];

    // Whitespace
    if (ch === ' ' || ch === '\t' || ch === '\r' || ch === '\n') {
      i += 1;
      continue;
    }

    // Double-quoted string literal ("" escapes a literal quote)
    if (ch === '"') {
      const start = i;
      i += 1;
      let val = '';
      let closed = false;
      while (i < len) {
        if (input[i] === '"') {
          if (input[i + 1] === '"') {
            val += '"';
            i += 2;
            continue;
          }
          i += 1;
          closed = true;
          break;
        }
        val += input[i];
        i += 1;
      }
      if (!closed) {
        throw new Error(`Unterminated string literal at position ${start}`);
      }
      tokens.push({ type: 'string', raw: input.slice(start, i), strValue: val });
      continue;
    }

    // Single-quoted sheet name: 'My Sheet'! or 'It''s'! or 'Sheet 1:Sheet 3'!
    if (ch === "'") {
      const start = i;
      i += 1;
      let name = '';
      let closed = false;
      while (i < len) {
        if (input[i] === "'") {
          if (input[i + 1] === "'") {
            name += "'";
            i += 2;
            continue;
          }
          i += 1;
          closed = true;
          break;
        }
        name += input[i];
        i += 1;
      }
      if (!closed) {
        throw new Error(`Unterminated quoted sheet name at position ${start}`);
      }
      // Handle 'Sheet1':'Sheet3'! just in case
      if (input[i] === '!') {
        i += 1;
        const { sheetName, endSheetName } = parseSheetPrefix(name);
        tokens.push({
          type: 'sheetRef',
          raw: input.slice(start, i),
          sheetName,
          endSheetName,
        });
        continue;
      }
      if (input[i] === ':' && input[i + 1] === "'") {
        i += 2;
        let endName = '';
        while (i < len) {
          if (input[i] === "'") {
            if (input[i + 1] === "'") {
              endName += "'";
              i += 2;
              continue;
            }
            i += 1;
            break;
          }
          endName += input[i];
          i += 1;
        }
        if (input[i] === '!') {
          i += 1;
          tokens.push({
            type: 'sheetRef',
            raw: input.slice(start, i),
            sheetName: name,
            endSheetName: endName,
          });
          continue;
        }
      }
      throw new Error(`Expected '!' after quoted sheet name at position ${start}`);
    }

    // Error literal (#DIV/0!, #N/A, #NAME?, #NULL!, #NUM!, #REF!, #VALUE!, #SPILL!, #CALC!)
    if (ch === '#') {
      const start = i;
      let matched: string | null = null;
      const upperRest = input.slice(i, i + 10).toUpperCase();
      for (const code of KNOWN_ERRORS) {
        if (upperRest.startsWith(code)) {
          matched = code;
          break;
        }
      }
      if (matched) {
        i += matched.length;
        tokens.push({
          type: 'error',
          raw: input.slice(start, i),
          errCode: matched as SCellErrorCode,
        });
        continue;
      }
      throw new Error(`Unknown error literal near position ${start}`);
    }

    // Multi-char operators
    const two = input.slice(i, i + 2);
    if (two === '<>' || two === '<=' || two === '>=') {
      tokens.push({ type: 'op', raw: two });
      i += 2;
      continue;
    }

    // Single-char punctuation & operators
    if (
      ch === '+' ||
      ch === '-' ||
      ch === '*' ||
      ch === '/' ||
      ch === '^' ||
      ch === '&' ||
      ch === '=' ||
      ch === '<' ||
      ch === '>' ||
      ch === '%'
    ) {
      tokens.push({ type: 'op', raw: ch });
      i += 1;
      continue;
    }
    if (ch === ':') {
      tokens.push({ type: 'colon', raw: ch });
      i += 1;
      continue;
    }
    if (ch === ',') {
      tokens.push({ type: 'comma', raw: ch });
      i += 1;
      continue;
    }
    if (ch === ';') {
      tokens.push({ type: 'semi', raw: ch });
      i += 1;
      continue;
    }
    if (ch === '(') {
      tokens.push({ type: 'lparen', raw: ch });
      i += 1;
      continue;
    }
    if (ch === ')') {
      tokens.push({ type: 'rparen', raw: ch });
      i += 1;
      continue;
    }
    if (ch === '{') {
      tokens.push({ type: 'lbrace', raw: ch });
      i += 1;
      continue;
    }
    if (ch === '}') {
      tokens.push({ type: 'rbrace', raw: ch });
      i += 1;
      continue;
    }

    // Absolute ref prefix `$` (e.g. $A$1, $A1, $A:B, $1:$5)
    if (ch === '$') {
      const start = i;
      i += 1;
      while (i < len && ((input[i] >= 'A' && input[i] <= 'Z') || (input[i] >= 'a' && input[i] <= 'z'))) {
        i += 1;
      }
      if (i < len && input[i] === '$') {
        i += 1;
      }
      while (i < len && isDigit(input[i])) {
        i += 1;
      }
      const raw = input.slice(start, i);
      const cellInfo = parseCellRefToken(raw);
      if (cellInfo) {
        tokens.push({ type: 'cellRef', raw, ...cellInfo });
        continue;
      }
      const colMatch = COL_ONLY_RE.exec(raw);
      if (colMatch) {
        const col = letterToCol(colMatch[2]);
        if (col >= 0 && col < MAX_EXCEL_COLS) {
          tokens.push({ type: 'colRef', raw, col, absCol: true });
          continue;
        }
      }
      const rowMatch = ROW_ONLY_RE.exec(raw);
      if (rowMatch) {
        const row = Number(rowMatch[2]) - 1;
        if (row >= 0 && row < MAX_EXCEL_ROWS) {
          tokens.push({ type: 'rowRef', raw, row, absRow: true });
          continue;
        }
      }
      throw new Error(`Invalid absolute reference "${raw}" at position ${start}`);
    }

    // Number literal (integer, decimal, scientific notation) or sheet name starting with digits
    if (isDigit(ch) || (ch === '.' && i + 1 < len && isDigit(input[i + 1]))) {
      const start = i;
      while (i < len && isDigit(input[i])) i += 1;
      if (i < len && input[i] === '.') {
        i += 1;
        while (i < len && isDigit(input[i])) i += 1;
      }
      // Scientific notation only if e/E followed by optional sign and digits
      if (i < len && (input[i] === 'e' || input[i] === 'E')) {
        let j = i + 1;
        if (j < len && (input[j] === '+' || input[j] === '-')) j += 1;
        const digitStart = j;
        while (j < len && isDigit(input[j])) j += 1;
        if (j > digitStart) {
          i = j;
        }
      }
      // Check for unquoted sheet name like `2025!A1`
      if (i < len && input[i] === '!') {
        const rawSheet = input.slice(start, i);
        i += 1;
        tokens.push({
          type: 'sheetRef',
          raw: `${rawSheet}!`,
          sheetName: rawSheet,
        });
        continue;
      }
      // Check for unquoted 3D sheet ref starting with digits like `2024:2025!A1`
      const rawNum = input.slice(start, i);
      const numVal = Number(rawNum);
      if (!Number.isFinite(numVal)) {
        throw new Error(`Invalid numeric literal "${rawNum}" at position ${start}`);
      }
      tokens.push({ type: 'number', raw: rawNum, numValue: numVal });
      continue;
    }

    // Identifier, boolean, sheet reference (`Sheet1!` / `Sheet1:Sheet3!`), or A1 cell ref
    if (isIdentStart(ch)) {
      const start = i;
      while (i < len && isIdentChar(input[i])) i += 1;

      // Check for unquoted 3D sheet prefix: `Sheet1:Sheet3!`
      if (i < len && input[i] === ':') {
        let j = i + 1;
        while (j < len && isIdentChar(input[j])) j += 1;
        if (j > i + 1 && j < len && input[j] === '!') {
          const sheetName = input.slice(start, i);
          const endSheetName = input.slice(i + 1, j);
          i = j + 1;
          tokens.push({
            type: 'sheetRef',
            raw: input.slice(start, i),
            sheetName,
            endSheetName,
          });
          continue;
        }
      }

      // Check for unquoted sheet prefix: `Sheet1!`
      if (i < len && input[i] === '!') {
        const sheetName = input.slice(start, i);
        i += 1;
        tokens.push({
          type: 'sheetRef',
          raw: `${sheetName}!`,
          sheetName,
        });
        continue;
      }

      // Check for mixed relative-col + absolute-row ref like `A$1`
      if (i < len && input[i] === '$') {
        let j = i + 1;
        while (j < len && isDigit(input[j])) j += 1;
        if (j > i + 1) {
          const candidate = input.slice(start, j);
          const cellInfo = parseCellRefToken(candidate);
          if (cellInfo) {
            i = j;
            tokens.push({ type: 'cellRef', raw: candidate, ...cellInfo });
            continue;
          }
        }
      }

      const raw = input.slice(start, i);
      const upper = raw.toUpperCase();

      // Check if immediately followed by `(` -> ALWAYS a function call identifier (e.g. LOG10(, ATAN2()
      let lookahead = i;
      while (lookahead < len && input[lookahead] === ' ') lookahead += 1;
      const isCall = lookahead < len && input[lookahead] === '(';

      if (isCall) {
        tokens.push({ type: 'ident', raw });
        continue;
      }

      if (upper === 'TRUE') {
        tokens.push({ type: 'boolean', raw, boolValue: true });
        continue;
      }
      if (upper === 'FALSE') {
        tokens.push({ type: 'boolean', raw, boolValue: false });
        continue;
      }

      // Check plain A1 cell reference (`A1`, `XFD1048576`)
      const cellInfo = parseCellRefToken(raw);
      if (cellInfo) {
        tokens.push({ type: 'cellRef', raw, ...cellInfo });
        continue;
      }

      tokens.push({ type: 'ident', raw });
      continue;
    }

    throw new Error(`Unexpected character "${ch}" at position ${i}`);
  }

  tokens.push({ type: 'eof', raw: '' });
  return tokens;
}
