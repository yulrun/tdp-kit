/**
 * Recursive-descent parser & AST reference extractor for Excel / Google Sheets formulas.
 * Pure TypeScript — zero React / DOM dependencies.
 */

import { letterToCol, MAX_EXCEL_COLS, MAX_EXCEL_ROWS } from '../cellAddress';
import { tokenizeFormula, type FormulaToken } from './lexer';
import type { BinaryOp, FormulaAstNode } from './types';

const MAX_AST_CACHE = 2000;
const astCache = new Map<string, FormulaAstNode>();

const COL_LETTERS_RE = /^[A-Za-z]{1,3}$/;

class FormulaParser {
  private readonly tokens: FormulaToken[];
  private pos = 0;

  constructor(tokens: FormulaToken[]) {
    this.tokens = tokens;
  }

  parse(): FormulaAstNode {
    if (this.peek().type === 'eof') {
      return { type: 'string', value: '' };
    }
    const expr = this.parseComparison();
    if (this.peek().type !== 'eof') {
      throw new Error(`Unexpected token "${this.peek().raw}" in formula`);
    }
    return expr;
  }

  private peek(offset = 0): FormulaToken {
    const idx = this.pos + offset;
    if (idx >= this.tokens.length) return this.tokens[this.tokens.length - 1];
    return this.tokens[idx];
  }

  private consume(): FormulaToken {
    const tok = this.peek();
    if (this.pos < this.tokens.length - 1) {
      this.pos += 1;
    }
    return tok;
  }

  private matchOp(...ops: string[]): FormulaToken | null {
    const tok = this.peek();
    if (tok.type === 'op' && ops.includes(tok.raw)) {
      return this.consume();
    }
    return null;
  }

  // Precedence 1 (lowest): =, <>, <, <=, >, >=
  private parseComparison(): FormulaAstNode {
    let left = this.parseConcat();
    while (true) {
      const op = this.matchOp('=', '<>', '<', '<=', '>', '>=');
      if (!op) break;
      const right = this.parseConcat();
      left = { type: 'binary', op: op.raw as BinaryOp, left, right };
    }
    return left;
  }

  // Precedence 2: &
  private parseConcat(): FormulaAstNode {
    let left = this.parseAdditive();
    while (true) {
      const op = this.matchOp('&');
      if (!op) break;
      const right = this.parseAdditive();
      left = { type: 'binary', op: '&', left, right };
    }
    return left;
  }

  // Precedence 3: +, -
  private parseAdditive(): FormulaAstNode {
    let left = this.parseMultiplicative();
    while (true) {
      const op = this.matchOp('+', '-');
      if (!op) break;
      const right = this.parseMultiplicative();
      left = { type: 'binary', op: op.raw as BinaryOp, left, right };
    }
    return left;
  }

  // Precedence 4: *, /
  private parseMultiplicative(): FormulaAstNode {
    let left = this.parsePower();
    while (true) {
      const op = this.matchOp('*', '/');
      if (!op) break;
      const right = this.parsePower();
      left = { type: 'binary', op: op.raw as BinaryOp, left, right };
    }
    return left;
  }

  // Precedence 5: ^ (left-associative in Excel; allows unary RHS like 2^-3)
  private parsePower(): FormulaAstNode {
    let left = this.parseUnary();
    while (true) {
      const op = this.matchOp('^');
      if (!op) break;
      const right = this.parseUnary();
      left = { type: 'binary', op: '^', left, right };
    }
    return left;
  }

  // Precedence 6: unary +, - (binds tighter than ^ in Excel: -2^2 === (-2)^2 === 4)
  private parseUnary(): FormulaAstNode {
    const op = this.matchOp('+', '-');
    if (op) {
      const operand = this.parseUnary();
      return { type: 'unary', op: op.raw as '+' | '-', operand };
    }
    return this.parsePostfix();
  }

  // Precedence 7: postfix %
  private parsePostfix(): FormulaAstNode {
    let node = this.parseRange();
    while (this.peek().type === 'op' && this.peek().raw === '%') {
      this.consume();
      node = { type: 'unary', op: '%', operand: node };
    }
    return node;
  }

  // Precedence 8 (tightest binary): range operator `:`
  private parseRange(): FormulaAstNode {
    const left = this.parsePrimary();
    if (this.peek().type !== 'colon') {
      return left;
    }
    this.consume(); // ':'
    const right = this.parsePrimary();

    // Cell:Cell -> RangeRef
    if (left.type === 'cellRef' && right.type === 'cellRef') {
      return {
        type: 'rangeRef',
        sheetName: left.sheetName,
        endSheetName: left.endSheetName ?? right.endSheetName,
        startRow: Math.min(left.row, right.row),
        startCol: Math.min(left.col, right.col),
        endRow: Math.max(left.row, right.row),
        endCol: Math.max(left.col, right.col),
      };
    }

    // Dynamic range like INDEX(A1:A5,2):A4 or A1:INDEX(A1:A5,3)
    return {
      type: 'call',
      name: '__RANGE__',
      args: [left, right],
    };
  }

  private tryParseFullColRange(sheetName?: string, endSheetName?: string): FormulaAstNode | null {
    const first = this.peek();
    const second = this.peek(1);
    const third = this.peek(2);
    if (second.type !== 'colon') return null;

    const extractCol = (tok: FormulaToken): number | null => {
      if (tok.type === 'colRef' && tok.col !== undefined) return tok.col;
      if (tok.type === 'ident' && COL_LETTERS_RE.test(tok.raw)) {
        try {
          const c = letterToCol(tok.raw);
          return c >= 0 && c < MAX_EXCEL_COLS ? c : null;
        } catch {
          return null;
        }
      }
      return null;
    };

    const c1 = extractCol(first);
    const c2 = extractCol(third);
    if (c1 !== null && c2 !== null) {
      this.consume();
      this.consume();
      this.consume();
      return {
        type: 'rangeRef',
        sheetName,
        endSheetName,
        startRow: 0,
        startCol: Math.min(c1, c2),
        endRow: MAX_EXCEL_ROWS - 1,
        endCol: Math.max(c1, c2),
        isFullCol: true,
      };
    }
    return null;
  }

  private tryParseFullRowRange(sheetName?: string, endSheetName?: string): FormulaAstNode | null {
    const first = this.peek();
    const second = this.peek(1);
    const third = this.peek(2);
    if (second.type !== 'colon') return null;

    const extractRow = (tok: FormulaToken): number | null => {
      if (tok.type === 'rowRef' && tok.row !== undefined) return tok.row;
      if (tok.type === 'number' && tok.numValue !== undefined && Number.isInteger(tok.numValue)) {
        const r = tok.numValue - 1;
        return r >= 0 && r < MAX_EXCEL_ROWS ? r : null;
      }
      return null;
    };

    const r1 = extractRow(first);
    const r2 = extractRow(third);
    if (r1 !== null && r2 !== null) {
      this.consume();
      this.consume();
      this.consume();
      return {
        type: 'rangeRef',
        sheetName,
        endSheetName,
        startRow: Math.min(r1, r2),
        startCol: 0,
        endRow: Math.max(r1, r2),
        endCol: MAX_EXCEL_COLS - 1,
        isFullRow: true,
      };
    }
    return null;
  }

  private parsePrimary(): FormulaAstNode {
    const tok = this.peek();

    // Sheet-qualified reference (`Sheet1!A1`, `Sheet1!A1:B2`, `Sheet1!A:C`, `Sheet1!1:5`, `Sheet1:Sheet3!A1`)
    if (tok.type === 'sheetRef') {
      this.consume();
      const { sheetName, endSheetName } = tok;
      const fullCol = this.tryParseFullColRange(sheetName, endSheetName);
      if (fullCol) return fullCol;
      const fullRow = this.tryParseFullRowRange(sheetName, endSheetName);
      if (fullRow) return fullRow;

      const next = this.peek();
      if (next.type === 'cellRef') {
        this.consume();
        return {
          type: 'cellRef',
          sheetName,
          endSheetName,
          row: next.row!,
          col: next.col!,
          absRow: Boolean(next.absRow),
          absCol: Boolean(next.absCol),
        };
      }
      if (next.type === 'ident') {
        this.consume();
        return { type: 'name', name: `${sheetName}!${next.raw}` };
      }
      if (next.type === 'error' && next.errCode) {
        this.consume();
        return { type: 'error', code: next.errCode };
      }
      throw new Error(`Expected reference after "${tok.raw}"`);
    }

    // Full-column (`A:C`, `$A:$C`) or full-row (`1:5`, `$1:$5`) unqualified ranges
    const fullCol = this.tryParseFullColRange();
    if (fullCol) return fullCol;
    const fullRow = this.tryParseFullRowRange();
    if (fullRow) return fullRow;

    if (tok.type === 'number') {
      this.consume();
      return { type: 'number', value: tok.numValue! };
    }
    if (tok.type === 'string') {
      this.consume();
      return { type: 'string', value: tok.strValue! };
    }
    if (tok.type === 'boolean') {
      this.consume();
      return { type: 'boolean', value: tok.boolValue! };
    }
    if (tok.type === 'error') {
      this.consume();
      return { type: 'error', code: tok.errCode! };
    }
    if (tok.type === 'cellRef') {
      this.consume();
      return {
        type: 'cellRef',
        row: tok.row!,
        col: tok.col!,
        absRow: Boolean(tok.absRow),
        absCol: Boolean(tok.absCol),
      };
    }

    // Identifier or function call
    if (tok.type === 'ident') {
      this.consume();
      if (this.peek().type === 'lparen') {
        this.consume(); // '('
        const args: FormulaAstNode[] = [];
        if (this.peek().type !== 'rparen') {
          while (true) {
            if (this.peek().type === 'comma' || this.peek().type === 'rparen') {
              args.push({ type: 'omitted' });
            } else {
              args.push(this.parseComparison());
            }
            if (this.peek().type === 'comma') {
              this.consume();
              continue;
            }
            break;
          }
        }
        if (this.peek().type !== 'rparen') {
          throw new Error(`Expected ')' closing call to ${tok.raw}`);
        }
        this.consume(); // ')'
        return { type: 'call', name: tok.raw, args };
      }
      return { type: 'name', name: tok.raw };
    }

    // Parenthesized expression
    if (tok.type === 'lparen') {
      this.consume();
      const expr = this.parseComparison();
      if (this.peek().type !== 'rparen') {
        throw new Error("Expected closing ')'");
      }
      this.consume();
      return expr;
    }

    // Array literal `{1,2;3,4}`
    if (tok.type === 'lbrace') {
      this.consume();
      const rows: FormulaAstNode[][] = [];
      let currentRow: FormulaAstNode[] = [];
      if (this.peek().type !== 'rbrace') {
        while (true) {
          currentRow.push(this.parseComparison());
          const sep = this.peek();
          if (sep.type === 'comma') {
            this.consume();
            continue;
          }
          if (sep.type === 'semi') {
            this.consume();
            rows.push(currentRow);
            currentRow = [];
            continue;
          }
          break;
        }
      }
      if (currentRow.length > 0) rows.push(currentRow);
      if (this.peek().type !== 'rbrace') {
        throw new Error("Expected closing '}' in array literal");
      }
      this.consume();
      return { type: 'array', rows };
    }

    throw new Error(`Unexpected token "${tok.raw || tok.type}" in formula`);
  }
}

/**
 * Parses an Excel/Google Sheets formula string (leading `=` optional) into an AST.
 * Caches up to 2,000 parsed ASTs.
 */
export function parseFormula(formula: string): FormulaAstNode {
  const key = formula.trim();
  const cached = astCache.get(key);
  if (cached) return cached;

  const tokens = tokenizeFormula(key);
  const ast = new FormulaParser(tokens).parse();

  if (astCache.size >= MAX_AST_CACHE) {
    const oldest = astCache.keys().next().value;
    if (oldest !== undefined) astCache.delete(oldest);
  }
  astCache.set(key, ast);
  return ast;
}

export interface ExtractedReferences {
  cellRefs: Array<{
    sheetName?: string;
    endSheetName?: string;
    row: number;
    col: number;
  }>;
  rangeRefs: Array<{
    sheetName?: string;
    endSheetName?: string;
    startRow: number;
    startCol: number;
    endRow: number;
    endCol: number;
    isFullCol?: boolean;
    isFullRow?: boolean;
  }>;
  names: string[];
  hasVolatileOrDynamic: boolean;
}

const DYNAMIC_REF_FUNCS = new Set(['INDIRECT', 'OFFSET', 'RAND', 'RANDBETWEEN', 'TODAY', 'NOW']);

/** Collects static cell, range, and named-range references from a parsed AST for DAG construction. */
export function extractAstReferences(ast: FormulaAstNode): ExtractedReferences {
  const cellRefs: ExtractedReferences['cellRefs'] = [];
  const rangeRefs: ExtractedReferences['rangeRefs'] = [];
  const names: string[] = [];
  let hasVolatileOrDynamic = false;

  const visit = (node: FormulaAstNode, scoped: ReadonlySet<string>): void => {
    switch (node.type) {
      case 'cellRef':
        cellRefs.push({
          sheetName: node.sheetName,
          endSheetName: node.endSheetName,
          row: node.row,
          col: node.col,
        });
        break;
      case 'rangeRef':
        rangeRefs.push({
          sheetName: node.sheetName,
          endSheetName: node.endSheetName,
          startRow: node.startRow,
          startCol: node.startCol,
          endRow: node.endRow,
          endCol: node.endCol,
          isFullCol: node.isFullCol,
          isFullRow: node.isFullRow,
        });
        break;
      case 'name':
        if (!scoped.has(node.name.toLowerCase())) {
          names.push(node.name);
        }
        break;
      case 'unary':
        visit(node.operand, scoped);
        break;
      case 'binary':
        visit(node.left, scoped);
        visit(node.right, scoped);
        break;
      case 'array':
        for (const row of node.rows) {
          for (const item of row) visit(item, scoped);
        }
        break;
      case 'call': {
        const cleanName = node.name.replace(/^(_xlfn\.|_xlws\.)+/i, '').toUpperCase();
        if (DYNAMIC_REF_FUNCS.has(cleanName)) {
          hasVolatileOrDynamic = true;
        }
        // Track LET local binding names so neither declarations nor usages leak as external refs
        if (cleanName === 'LET') {
          const nextScoped = new Set(scoped);
          for (let i = 0; i < node.args.length; i += 1) {
            if (i < node.args.length - 1 && i % 2 === 0 && node.args[i].type === 'name') {
              const nameNode = node.args[i];
              if (nameNode.type === 'name') {
                nextScoped.add(nameNode.name.toLowerCase());
              }
              continue;
            }
            visit(node.args[i], nextScoped);
          }
          break;
        }
        for (const arg of node.args) visit(arg, scoped);
        break;
      }
      case 'number':
      case 'string':
      case 'boolean':
      case 'error':
      case 'omitted':
        break;
    }
  };

  visit(ast, new Set<string>());
  return { cellRefs, rangeRefs, names, hasVolatileOrDynamic };
}
