/**
 * Dependency DAG builder, cycle detector, topological evaluator, and dynamic-array spiller
 * for Excel & Google Sheets workbooks.
 * Pure TypeScript — zero React / DOM dependencies.
 */

import type { SCell, SCellErrorCode, SWorkbook, SWorksheet } from '../../../types/sheets';
import { cellKey, formatA1, parseCellKey } from '../cellAddress';
import { cloneWorksheet } from '../workbookFactory';
import { invokeSheetFunction } from './functions';
import { extractAstReferences, parseFormula } from './parser';
import {
  compareScalars,
  isArrayValue,
  isError,
  isRefValue,
  makeError,
  makeMatrix,
  normalizeZero,
  scalarToCellData,
  toMatrix,
  toNumber,
  toScalar,
  toStringValue,
  type BinaryOp,
  type FormulaAstNode,
  type FormulaError,
  type FormulaEvalContext,
  type FormulaRef,
  type FormulaScalar,
  type FormulaValue,
  type SheetBounds,
  type UnaryOp,
} from './types';

export interface FormulaEvalOptions {
  /** Retain prior cached non-error value if a formula uses an unimplemented function (`#NAME?`). */
  preserveCachedOnUnknownName?: boolean;
  /** Clock override for volatile date/time functions (`TODAY`, `NOW`). */
  now?: Date;
}

export interface FormulaEvalReport {
  /** Human-readable cell addresses involved in circular references (e.g. `Sheet1!A1`). */
  circularCells: string[];
  /** Number of formula cells evaluated in this pass. */
  evaluatedCount: number;
  /** Number of formula cells whose final value is an error. */
  errorCount: number;
  /** Number of spilled child cells written by dynamic array formulas. */
  spillCount: number;
  /** Map from `${sheetId}!${row}:${col}` -> precedent node keys. */
  precedents: Record<string, string[]>;
  /** Map from `${sheetId}!${row}:${col}` -> dependent node keys. */
  dependents: Record<string, string[]>;
}

interface FormulaEntry {
  nodeKey: string;
  sheetId: string;
  row: number;
  col: number;
  formula: string;
  ast: FormulaAstNode | null;
  parseError?: SCellErrorCode;
  priorValue: SCell['value'];
  priorType: SCell['type'];
}

function makeNodeKey(sheetId: string, row: number, col: number): string {
  return `${sheetId}!${row}:${col}`;
}

function formatNodeAddress(wsMap: Map<string, SWorksheet>, sheetId: string, row: number, col: number): string {
  const ws = wsMap.get(sheetId);
  const name = ws?.name ?? sheetId;
  const safeName = /[^A-Za-z0-9_]/.test(name) ? `'${name.replace(/'/g, "''")}'` : name;
  return `${safeName}!${formatA1(row, col)}`;
}

function computeSheetBounds(ws: SWorksheet): SheetBounds {
  let maxRow = -1;
  let maxCol = -1;
  for (const [k, cell] of Object.entries(ws.cells)) {
    if (cell.type === 'empty' && cell.formula === undefined) continue;
    const pos = parseCellKey(k);
    if (!pos) continue;
    if (pos.row > maxRow) maxRow = pos.row;
    if (pos.col > maxCol) maxCol = pos.col;
  }
  return { maxRow, maxCol };
}

function cellToScalar(cell: SCell | undefined): FormulaScalar {
  if (!cell || cell.type === 'empty' || cell.value === null || cell.value === undefined) {
    return null;
  }
  if (cell.type === 'error') {
    const code = (String(cell.value) || '#VALUE!') as SCellErrorCode;
    return makeError(code);
  }
  if (cell.type === 'boolean') {
    return Boolean(cell.value);
  }
  if (cell.type === 'number') {
    return typeof cell.value === 'number' ? cell.value : Number(cell.value);
  }
  return String(cell.value);
}

function applyUnaryOp(op: UnaryOp, scalar: FormulaScalar, date1904: boolean): FormulaScalar {
  if (isError(scalar)) return scalar;
  const num = toNumber(scalar, date1904);
  if (isError(num)) return num;
  if (op === '+') return num;
  if (op === '-') return normalizeZero(-num);
  return normalizeZero(num / 100);
}

function applyBinaryOp(
  op: BinaryOp,
  left: FormulaScalar,
  right: FormulaScalar,
  date1904: boolean,
): FormulaScalar {
  if (isError(left)) return left;
  if (isError(right)) return right;

  if (op === '&') {
    const ls = toStringValue(left);
    if (isError(ls)) return ls;
    const rs = toStringValue(right);
    if (isError(rs)) return rs;
    return ls + rs;
  }

  if (op === '=' || op === '<>' || op === '<' || op === '<=' || op === '>' || op === '>=') {
    const cmp = compareScalars(left, right);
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

  const ln = toNumber(left, date1904);
  if (isError(ln)) return ln;
  const rn = toNumber(right, date1904);
  if (isError(rn)) return rn;

  switch (op) {
    case '+':
      return normalizeZero(ln + rn);
    case '-':
      return normalizeZero(ln - rn);
    case '*':
      return normalizeZero(ln * rn);
    case '/':
      if (rn === 0) return makeError('#DIV/0!');
      return normalizeZero(ln / rn);
    case '^': {
      const res = Math.pow(ln, rn);
      return Number.isFinite(res) ? normalizeZero(res) : makeError('#NUM!');
    }
  }
}

function isMultiCell(val: FormulaValue): boolean {
  if (isArrayValue(val)) return val.rows > 1 || val.cols > 1;
  if (isRefValue(val)) {
    if (val.sheetIds && val.sheetIds.length > 1) return true;
    return val.startRow !== val.endRow || val.startCol !== val.endCol || Boolean(val.isFullCol || val.isFullRow);
  }
  return false;
}

function broadcastBinary(
  op: BinaryOp,
  left: FormulaValue,
  right: FormulaValue,
  ctx: FormulaEvalContext,
): FormulaValue {
  if (!isMultiCell(left) && !isMultiCell(right)) {
    return applyBinaryOp(op, toScalar(left, ctx), toScalar(right, ctx), ctx.date1904);
  }

  const lMat = toMatrix(left, ctx);
  if (isError(lMat)) return lMat;
  const rMat = toMatrix(right, ctx);
  if (isError(rMat)) return rMat;

  const rows = Math.max(lMat.rows, rMat.rows);
  const cols = Math.max(lMat.cols, rMat.cols);
  const out: FormulaScalar[][] = [];
  for (let r = 0; r < rows; r += 1) {
    const line: FormulaScalar[] = [];
    for (let c = 0; c < cols; c += 1) {
      const lv =
        lMat.rows === 1 && lMat.cols === 1
          ? lMat.values[0][0]
          : r < lMat.rows && c < lMat.cols
            ? lMat.values[r][c]
            : lMat.rows === 1 && c < lMat.cols
              ? lMat.values[0][c]
              : lMat.cols === 1 && r < lMat.rows
                ? lMat.values[r][0]
                : makeError('#N/A');
      const rv =
        rMat.rows === 1 && rMat.cols === 1
          ? rMat.values[0][0]
          : r < rMat.rows && c < rMat.cols
            ? rMat.values[r][c]
            : rMat.rows === 1 && c < rMat.cols
              ? rMat.values[0][c]
              : rMat.cols === 1 && r < rMat.rows
                ? rMat.values[r][0]
                : makeError('#N/A');
      line.push(applyBinaryOp(op, lv, rv, ctx.date1904));
    }
    out.push(line);
  }
  return makeMatrix(out);
}

function broadcastUnary(op: UnaryOp, val: FormulaValue, ctx: FormulaEvalContext): FormulaValue {
  if (!isMultiCell(val)) {
    return applyUnaryOp(op, toScalar(val, ctx), ctx.date1904);
  }
  const mat = toMatrix(val, ctx);
  if (isError(mat)) return mat;
  return makeMatrix(mat.values.map((row) => row.map((v) => applyUnaryOp(op, v, ctx.date1904))));
}

function evaluateWorkbookContext(
  workbook: SWorkbook,
  sheets: SWorksheet[],
  wsMap: Map<string, SWorksheet>,
  wsByNameLower: Map<string, SWorksheet>,
  boundsCache: Map<string, SheetBounds>,
  date1904: boolean,
  now: Date,
) {
  const resolveSheetId = (name: string): string | null => {
    const clean = name.replace(/^'|'$/g, '').replace(/''/g, "'").toLowerCase();
    return wsByNameLower.get(clean)?.id ?? null;
  };

  const getSheetName = (sheetId: string): string | null => {
    return wsMap.get(sheetId)?.name ?? null;
  };

  const resolveSheetSpan = (startName: string, endName: string): string[] | null => {
    const sid1 = resolveSheetId(startName);
    const sid2 = resolveSheetId(endName);
    if (!sid1 || !sid2) return null;
    const i1 = sheets.findIndex((s) => s.id === sid1);
    const i2 = sheets.findIndex((s) => s.id === sid2);
    if (i1 < 0 || i2 < 0) return null;
    const lo = Math.min(i1, i2);
    const hi = Math.max(i1, i2);
    return sheets.slice(lo, hi + 1).map((s) => s.id);
  };

  const getSheetBounds = (sheetId: string): SheetBounds => {
    let b = boundsCache.get(sheetId);
    if (!b) {
      const ws = wsMap.get(sheetId);
      b = ws ? computeSheetBounds(ws) : { maxRow: -1, maxCol: -1 };
      boundsCache.set(sheetId, b);
    }
    return b;
  };

  const resolveNamedRange = (
    name: string,
    sheetId: string,
  ): { formula: string; sheetId?: string } | null => {
    const raw = name.trim();
    const bangIdx = raw.lastIndexOf('!');
    let targetSheetId = sheetId;
    let lookupName = raw;
    if (bangIdx > 0) {
      const prefix = raw.slice(0, bangIdx);
      const resolved = resolveSheetId(prefix);
      if (resolved) targetSheetId = resolved;
      lookupName = raw.slice(bangIdx + 1);
    }
    const lower = lookupName.toLowerCase();
    // Prefer sheet-scoped match first
    const scoped = workbook.namedRanges.find(
      (nr) => nr.sheetId === targetSheetId && nr.name.toLowerCase() === lower,
    );
    if (scoped) return { formula: scoped.formula, sheetId: scoped.sheetId ?? targetSheetId };
    const global = workbook.namedRanges.find(
      (nr) => !nr.sheetId && nr.name.toLowerCase() === lower,
    );
    if (global) return { formula: global.formula, sheetId: targetSheetId };
    return null;
  };

  const readCell = (sheetId: string, row: number, col: number): FormulaScalar => {
    const ws = wsMap.get(sheetId);
    if (!ws) return makeError('#REF!');
    return cellToScalar(ws.cells[cellKey(row, col)]);
  };

  const isFormulaCell = (sheetId: string, row: number, col: number): boolean => {
    const ws = wsMap.get(sheetId);
    if (!ws) return false;
    return ws.cells[cellKey(row, col)]?.formula !== undefined;
  };

  const createEvalContext = (
    currentSheetId: string,
    currentRow: number,
    currentCol: number,
    locals: ReadonlyMap<string, FormulaValue>,
    depth: number,
  ): FormulaEvalContext => {
    const ctx: FormulaEvalContext = {
      currentSheetId,
      currentRow,
      currentCol,
      date1904,
      now,
      locals,
      readCell,
      isFormulaCell,
      resolveSheetId,
      getSheetName,
      resolveSheetSpan,
      getSheetBounds,
      resolveNamedRange,
      evalNode(node: FormulaAstNode, extraLocals?: ReadonlyMap<string, FormulaValue>): FormulaValue {
        if (depth > 64) return makeError('#REF!');
        const activeLocals = extraLocals ?? locals;
        const innerCtx =
          extraLocals || depth === 0
            ? createEvalContext(currentSheetId, currentRow, currentCol, activeLocals, depth + 1)
            : createEvalContext(currentSheetId, currentRow, currentCol, locals, depth + 1);
        return evalAstNode(node, innerCtx);
      },
    };
    return ctx;
  };

  return {
    resolveSheetId,
    getSheetName,
    resolveSheetSpan,
    getSheetBounds,
    resolveNamedRange,
    readCell,
    isFormulaCell,
    createEvalContext,
  };
}

function evalAstNode(node: FormulaAstNode, ctx: FormulaEvalContext): FormulaValue {
  switch (node.type) {
    case 'number':
      return node.value;
    case 'string':
      return node.value;
    case 'boolean':
      return node.value;
    case 'error':
      return makeError(node.code);
    case 'omitted':
      return null;
    case 'cellRef': {
      if (node.sheetName && node.endSheetName) {
        const span = ctx.resolveSheetSpan(node.sheetName, node.endSheetName);
        if (!span) return makeError('#REF!');
        return {
          kind: 'ref',
          sheetId: span[0],
          sheetIds: span,
          startRow: node.row,
          startCol: node.col,
          endRow: node.row,
          endCol: node.col,
        };
      }
      const sid = node.sheetName ? ctx.resolveSheetId(node.sheetName) : ctx.currentSheetId;
      if (!sid) return makeError('#REF!');
      return {
        kind: 'ref',
        sheetId: sid,
        startRow: node.row,
        startCol: node.col,
        endRow: node.row,
        endCol: node.col,
      };
    }
    case 'rangeRef': {
      if (node.sheetName && node.endSheetName) {
        const span = ctx.resolveSheetSpan(node.sheetName, node.endSheetName);
        if (!span) return makeError('#REF!');
        return {
          kind: 'ref',
          sheetId: span[0],
          sheetIds: span,
          startRow: node.startRow,
          startCol: node.startCol,
          endRow: node.endRow,
          endCol: node.endCol,
          isFullCol: node.isFullCol,
          isFullRow: node.isFullRow,
        };
      }
      const sid = node.sheetName ? ctx.resolveSheetId(node.sheetName) : ctx.currentSheetId;
      if (!sid) return makeError('#REF!');
      return {
        kind: 'ref',
        sheetId: sid,
        startRow: node.startRow,
        startCol: node.startCol,
        endRow: node.endRow,
        endCol: node.endCol,
        isFullCol: node.isFullCol,
        isFullRow: node.isFullRow,
      };
    }
    case 'name': {
      const upper = node.name.toUpperCase();
      if (ctx.locals.has(upper)) {
        return ctx.locals.get(upper) ?? null;
      }
      const named = ctx.resolveNamedRange(node.name, ctx.currentSheetId);
      if (!named) return makeError('#NAME?');
      try {
        const ast = parseFormula(named.formula);
        return ctx.evalNode(ast);
      } catch {
        return makeError('#REF!');
      }
    }
    case 'array': {
      const rows: FormulaScalar[][] = [];
      for (const astRow of node.rows) {
        const row: FormulaScalar[] = [];
        for (const item of astRow) {
          row.push(toScalar(ctx.evalNode(item), ctx));
        }
        rows.push(row);
      }
      return makeMatrix(rows);
    }
    case 'unary': {
      const val = ctx.evalNode(node.operand);
      return broadcastUnary(node.op, val, ctx);
    }
    case 'binary': {
      const left = ctx.evalNode(node.left);
      const right = ctx.evalNode(node.right);
      return broadcastBinary(node.op, left, right, ctx);
    }
    case 'call': {
      if (node.name === '__RANGE__') {
        if (node.args.length !== 2) return makeError('#VALUE!');
        const left = ctx.evalNode(node.args[0]);
        if (isError(left)) return left;
        const right = ctx.evalNode(node.args[1]);
        if (isError(right)) return right;
        if (!isRefValue(left) || !isRefValue(right)) return makeError('#VALUE!');
        if (left.sheetId !== right.sheetId) return makeError('#REF!');
        const combined: FormulaRef = {
          kind: 'ref',
          sheetId: left.sheetId,
          startRow: Math.min(left.startRow, right.startRow),
          startCol: Math.min(left.startCol, right.startCol),
          endRow: Math.max(left.endRow, right.endRow),
          endCol: Math.max(left.endCol, right.endCol),
        };
        return combined;
      }
      return invokeSheetFunction(node.name, node.args, ctx);
    }
  }
}

/**
 * Evaluates all formulas across a workbook using topological DAG ordering,
 * detects circular references, and writes spilled dynamic-array outputs.
 */
export function evaluateWorkbook(
  workbook: SWorkbook,
  options?: FormulaEvalOptions,
): { workbook: SWorkbook; report: FormulaEvalReport } {
  const preserveCachedOnUnknownName = options?.preserveCachedOnUnknownName ?? false;
  const now = options?.now ?? new Date();
  const date1904 = Boolean(workbook.date1904);

  // Clone only worksheets containing formula cells or prior spilled cells
  const nextSheets: SWorksheet[] = workbook.sheets.map((ws) => {
    let needsClone = false;
    for (const cell of Object.values(ws.cells)) {
      if (cell.formula !== undefined || cell.spilledFrom !== undefined) {
        needsClone = true;
        break;
      }
    }
    if (!needsClone) return ws;
    const cloned = cloneWorksheet(ws);
    // Clear prior spilled child cells before re-evaluation
    for (const [key, cell] of Object.entries(cloned.cells)) {
      if (cell.spilledFrom !== undefined && cell.formula === undefined) {
        if (cell.styleId || cell.comment || cell.hyperlink) {
          cloned.cells[key] = {
            value: null,
            type: 'empty',
            ...(cell.styleId ? { styleId: cell.styleId } : {}),
            ...(cell.comment ? { comment: cell.comment } : {}),
            ...(cell.hyperlink ? { hyperlink: cell.hyperlink } : {}),
          };
        } else {
          delete cloned.cells[key];
        }
      }
    }
    return cloned;
  });

  const wsMap = new Map<string, SWorksheet>();
  const wsByNameLower = new Map<string, SWorksheet>();
  for (const ws of nextSheets) {
    wsMap.set(ws.id, ws);
    wsByNameLower.set(ws.name.toLowerCase(), ws);
  }

  const boundsCache = new Map<string, SheetBounds>();
  const helper = evaluateWorkbookContext(
    workbook,
    nextSheets,
    wsMap,
    wsByNameLower,
    boundsCache,
    date1904,
    now,
  );

  // Collect all formula cells
  const formulaMap = new Map<string, FormulaEntry>();
  const formulasBySheet = new Map<string, FormulaEntry[]>();
  for (const ws of nextSheets) {
    const list: FormulaEntry[] = [];
    for (const [key, cell] of Object.entries(ws.cells)) {
      if (cell.formula === undefined) continue;
      const pos = parseCellKey(key);
      if (!pos) continue;
      const nodeKey = makeNodeKey(ws.id, pos.row, pos.col);
      let ast: FormulaAstNode | null = null;
      let parseError: SCellErrorCode | undefined;
      try {
        ast = parseFormula(cell.formula);
      } catch {
        parseError = '#VALUE!';
      }
      const entry: FormulaEntry = {
        nodeKey,
        sheetId: ws.id,
        row: pos.row,
        col: pos.col,
        formula: cell.formula,
        ast,
        parseError,
        priorValue: cell.value,
        priorType: cell.type,
      };
      formulaMap.set(nodeKey, entry);
      list.push(entry);
    }
    if (list.length > 0) formulasBySheet.set(ws.id, list);
  }

  // Short-circuit when workbook has zero formulas
  if (formulaMap.size === 0) {
    const nextWb: SWorkbook = { ...workbook, sheets: nextSheets };
    return {
      workbook: nextWb,
      report: {
        circularCells: [],
        evaluatedCount: 0,
        errorCount: 0,
        spillCount: 0,
        precedents: {},
        dependents: {},
      },
    };
  }

  // Build precedent / dependent DAG over formula cells
  const precedents: Record<string, string[]> = {};
  const dependents: Record<string, string[]> = {};
  const addEdge = (fromNode: string, depNode: string) => {
    if (!precedents[fromNode]) precedents[fromNode] = [];
    if (!precedents[fromNode].includes(depNode)) precedents[fromNode].push(depNode);
    if (!dependents[depNode]) dependents[depNode] = [];
    if (!dependents[depNode].includes(fromNode)) dependents[depNode].push(fromNode);
  };

  const collectAstDeps = (
    ownerKey: string,
    ast: FormulaAstNode,
    contextSheetId: string,
    visitedNames: Set<string>,
  ) => {
    const refs = extractAstReferences(ast);
    for (const ref of refs.cellRefs) {
      const targetSheets =
        ref.sheetName && ref.endSheetName
          ? helper.resolveSheetSpan(ref.sheetName, ref.endSheetName) ?? []
          : [ref.sheetName ? helper.resolveSheetId(ref.sheetName) : contextSheetId].filter(
              (id): id is string => id !== null,
            );
      for (const sid of targetSheets) {
        const depKey = makeNodeKey(sid, ref.row, ref.col);
        if (formulaMap.has(depKey)) addEdge(ownerKey, depKey);
      }
    }

    for (const rng of refs.rangeRefs) {
      const targetSheets =
        rng.sheetName && rng.endSheetName
          ? helper.resolveSheetSpan(rng.sheetName, rng.endSheetName) ?? []
          : [rng.sheetName ? helper.resolveSheetId(rng.sheetName) : contextSheetId].filter(
              (id): id is string => id !== null,
            );
      for (const sid of targetSheets) {
        const bounds = helper.getSheetBounds(sid);
        const rStart = rng.startRow;
        const cStart = rng.startCol;
        const rEnd = rng.isFullCol ? Math.max(rStart, bounds.maxRow) : rng.endRow;
        const cEnd = rng.isFullRow ? Math.max(cStart, bounds.maxCol) : rng.endCol;
        const sheetFormulas = formulasBySheet.get(sid);
        if (!sheetFormulas || sheetFormulas.length === 0) continue;
        // Fast scan against formula entries on this sheet
        for (const fEntry of sheetFormulas) {
          if (
            fEntry.row >= rStart &&
            fEntry.row <= rEnd &&
            fEntry.col >= cStart &&
            fEntry.col <= cEnd
          ) {
            addEdge(ownerKey, fEntry.nodeKey);
          }
        }
      }
    }

    for (const name of refs.names) {
      const normName = name.toUpperCase();
      if (visitedNames.has(normName)) continue;
      const named = helper.resolveNamedRange(name, contextSheetId);
      if (!named) continue;
      try {
        const namedAst = parseFormula(named.formula);
        const nextVisited = new Set(visitedNames);
        nextVisited.add(normName);
        collectAstDeps(ownerKey, namedAst, named.sheetId ?? contextSheetId, nextVisited);
      } catch {
        // Ignore unparseable named range in dep graph
      }
    }
  };

  for (const entry of formulaMap.values()) {
    precedents[entry.nodeKey] = [];
    if (entry.ast) {
      collectAstDeps(entry.nodeKey, entry.ast, entry.sheetId, new Set<string>());
    }
  }

  // 3-color DFS topological sort + cycle detection
  const color = new Map<string, 0 | 1 | 2>(); // 0=unvisited, 1=visiting, 2=visited
  const cycleNodeKeys = new Set<string>();
  const evalOrder: FormulaEntry[] = [];
  const stack: string[] = [];

  const dfs = (nodeKey: string) => {
    const state = color.get(nodeKey) ?? 0;
    if (state === 2) return;
    if (state === 1) {
      const idx = stack.indexOf(nodeKey);
      if (idx >= 0) {
        for (let i = idx; i < stack.length; i += 1) {
          cycleNodeKeys.add(stack[i]);
        }
      } else {
        cycleNodeKeys.add(nodeKey);
      }
      return;
    }
    color.set(nodeKey, 1);
    stack.push(nodeKey);
    const deps = precedents[nodeKey] ?? [];
    for (const dep of deps) {
      dfs(dep);
    }
    stack.pop();
    color.set(nodeKey, 2);
    const entry = formulaMap.get(nodeKey);
    if (entry) evalOrder.push(entry);
  };

  for (const key of formulaMap.keys()) {
    if ((color.get(key) ?? 0) === 0) dfs(key);
  }

  const circularCells: string[] = [];
  for (const nodeKey of cycleNodeKeys) {
    const entry = formulaMap.get(nodeKey);
    if (!entry) continue;
    circularCells.push(formatNodeAddress(wsMap, entry.sheetId, entry.row, entry.col));
    const ws = wsMap.get(entry.sheetId);
    if (!ws) continue;
    const ck = cellKey(entry.row, entry.col);
    const prev = ws.cells[ck];
    ws.cells[ck] = {
      ...prev,
      value: '#REF!',
      type: 'error',
      formula: entry.formula,
    };
  }
  circularCells.sort();

  let evaluatedCount = 0;
  let errorCount = cycleNodeKeys.size;
  let spillCount = 0;

  for (const entry of evalOrder) {
    if (cycleNodeKeys.has(entry.nodeKey)) continue;
    const ws = wsMap.get(entry.sheetId);
    if (!ws) continue;
    const ck = cellKey(entry.row, entry.col);
    const existingCell = ws.cells[ck];
    if (!existingCell) continue;

    evaluatedCount += 1;

    if (entry.parseError || !entry.ast) {
      ws.cells[ck] = {
        ...existingCell,
        value: entry.parseError ?? '#VALUE!',
        type: 'error',
        formula: entry.formula,
      };
      errorCount += 1;
      continue;
    }

    const ctx = helper.createEvalContext(
      entry.sheetId,
      entry.row,
      entry.col,
      new Map<string, FormulaValue>(),
      0,
    );

    let result: FormulaValue;
    try {
      result = ctx.evalNode(entry.ast);
    } catch {
      result = makeError('#VALUE!');
    }

    // Preserve cached value on unknown function (#NAME?) during initial open if requested
    if (
      preserveCachedOnUnknownName &&
      isError(result) &&
      result.code === '#NAME?' &&
      entry.priorValue !== null &&
      entry.priorValue !== undefined &&
      entry.priorType !== 'error' &&
      entry.priorType !== 'empty'
    ) {
      ws.cells[ck] = {
        ...existingCell,
        value: entry.priorValue,
        type: entry.priorType,
        formula: entry.formula,
      };
      continue;
    }

    // Handle multi-cell dynamic array spill
    if (isArrayValue(result) && (result.rows > 1 || result.cols > 1)) {
      let blocked = false;
      for (let dr = 0; dr < result.rows && !blocked; dr += 1) {
        for (let dc = 0; dc < result.cols; dc += 1) {
          if (dr === 0 && dc === 0) continue;
          const tk = cellKey(entry.row + dr, entry.col + dc);
          const target = ws.cells[tk];
          if (target && (target.type !== 'empty' || target.formula !== undefined)) {
            blocked = true;
            break;
          }
        }
      }

      if (blocked) {
        ws.cells[ck] = {
          ...existingCell,
          value: '#SPILL!',
          type: 'error',
          formula: entry.formula,
        };
        errorCount += 1;
        continue;
      }

      const anchorData = scalarToCellData(result.values[0]?.[0] ?? null);
      ws.cells[ck] = {
        ...existingCell,
        value: anchorData.value,
        type: anchorData.type,
        formula: entry.formula,
      };
      if (anchorData.type === 'error') errorCount += 1;

      const endRow = entry.row + result.rows - 1;
      const endCol = entry.col + result.cols - 1;
      if (endRow + 1 > ws.rowCount) ws.rowCount = endRow + 1;
      if (endCol + 1 > ws.colCount) ws.colCount = endCol + 1;

      for (let dr = 0; dr < result.rows; dr += 1) {
        for (let dc = 0; dc < result.cols; dc += 1) {
          if (dr === 0 && dc === 0) continue;
          const tk = cellKey(entry.row + dr, entry.col + dc);
          const prevTarget = ws.cells[tk];
          const spillData = scalarToCellData(result.values[dr]?.[dc] ?? null);
          ws.cells[tk] = {
            ...(prevTarget?.styleId ? { styleId: prevTarget.styleId } : {}),
            ...(prevTarget?.comment ? { comment: prevTarget.comment } : {}),
            ...(prevTarget?.hyperlink ? { hyperlink: prevTarget.hyperlink } : {}),
            value: spillData.value,
            type: spillData.type,
            spilledFrom: ck,
          };
          spillCount += 1;
        }
      }
      boundsCache.delete(entry.sheetId);
      continue;
    }

    // Scalar result (or 1x1 array/ref)
    const scalar = toScalar(result, ctx);
    const data = scalarToCellData(scalar);
    ws.cells[ck] = {
      ...existingCell,
      value: data.value,
      type: data.type,
      formula: entry.formula,
    };
    if (data.type === 'error') errorCount += 1;
  }

  return {
    workbook: { ...workbook, sheets: nextSheets },
    report: {
      circularCells,
      evaluatedCount,
      errorCount,
      spillCount,
      precedents,
      dependents,
    },
  };
}

/**
 * Evaluates a single formula expression against a workbook without mutating it.
 */
export function evaluateFormulaExpression(
  formula: string,
  workbook: SWorkbook,
  sheetId?: string,
  cellRef?: { row: number; col: number },
  now?: Date,
): FormulaValue {
  const wsMap = new Map<string, SWorksheet>();
  const wsByNameLower = new Map<string, SWorksheet>();
  for (const ws of workbook.sheets) {
    wsMap.set(ws.id, ws);
    wsByNameLower.set(ws.name.toLowerCase(), ws);
  }
  const activeSheetId = sheetId ?? workbook.activeSheetId ?? workbook.sheets[0]?.id;
  if (!activeSheetId) return makeError('#REF!');

  const helper = evaluateWorkbookContext(
    workbook,
    workbook.sheets,
    wsMap,
    wsByNameLower,
    new Map<string, SheetBounds>(),
    Boolean(workbook.date1904),
    now ?? new Date(),
  );

  let ast: FormulaAstNode;
  try {
    ast = parseFormula(formula);
  } catch {
    return makeError('#VALUE!');
  }

  const ctx = helper.createEvalContext(
    activeSheetId,
    cellRef?.row ?? 0,
    cellRef?.col ?? 0,
    new Map<string, FormulaValue>(),
    0,
  );
  try {
    return ctx.evalNode(ast);
  } catch {
    return makeError('#VALUE!');
  }
}

export function isFormulaError(value: FormulaValue): value is FormulaError {
  return isError(value);
}
