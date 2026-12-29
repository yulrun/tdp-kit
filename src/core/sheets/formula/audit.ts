/**
 * Pure TypeScript Formula Auditing: Precedents and Dependents tracer.
 * Reuses `parseFormula` & `extractAstReferences` from the formula parser.
 * Zero React / DOM dependencies.
 */

import type { SRangeRef, SWorkbook } from '../../../types/sheets';
import { cellKey, formatA1, formatRangeA1, parseCellKey } from '../cellAddress';
import { extractAstReferences, parseFormula } from './parser';

export interface AuditCellLink {
  sheetId: string;
  sheetName: string;
  row: number;
  col: number;
  a1: string;
  range?: SRangeRef;
}

function resolveSheetIdByName(wb: SWorkbook, rawName: string): string | null {
  const clean = rawName.replace(/^'|'$/g, '').replace(/''/g, "'").toLowerCase();
  return wb.sheets.find((s) => s.name.toLowerCase() === clean)?.id ?? null;
}

function resolveNamedRange(
  wb: SWorkbook,
  name: string,
  contextSheetId: string,
): { formula: string; sheetId: string } | null {
  const lower = name.trim().toLowerCase();
  const scoped = wb.namedRanges.find(
    (nr) => nr.sheetId === contextSheetId && nr.name.toLowerCase() === lower,
  );
  if (scoped) return { formula: scoped.formula, sheetId: scoped.sheetId ?? contextSheetId };
  const global = wb.namedRanges.find((nr) => !nr.sheetId && nr.name.toLowerCase() === lower);
  if (global) return { formula: global.formula, sheetId: contextSheetId };
  return null;
}

function collectPrecedentsFromFormula(
  wb: SWorkbook,
  formula: string,
  contextSheetId: string,
  visitedNames: Set<string>,
  out: AuditCellLink[],
  seenKeys: Set<string>,
): void {
  let ast;
  try {
    ast = parseFormula(formula);
  } catch {
    return;
  }
  const refs = extractAstReferences(ast);
  const sheetById = new Map(wb.sheets.map((s) => [s.id, s]));

  for (const ref of refs.cellRefs) {
    const sid = ref.sheetName ? resolveSheetIdByName(wb, ref.sheetName) : contextSheetId;
    if (!sid) continue;
    const ws = sheetById.get(sid);
    if (!ws) continue;
    const dedup = `${sid}!${ref.row}:${ref.col}`;
    if (seenKeys.has(dedup)) continue;
    seenKeys.add(dedup);
    const localA1 = formatA1(ref.row, ref.col);
    out.push({
      sheetId: sid,
      sheetName: ws.name,
      row: ref.row,
      col: ref.col,
      a1: sid === contextSheetId ? localA1 : `${ws.name}!${localA1}`,
    });
  }

  for (const rng of refs.rangeRefs) {
    const sid = rng.sheetName ? resolveSheetIdByName(wb, rng.sheetName) : contextSheetId;
    if (!sid) continue;
    const ws = sheetById.get(sid);
    if (!ws) continue;
    const range: SRangeRef = {
      startRow: rng.startRow,
      startCol: rng.startCol,
      endRow: rng.isFullCol ? Math.max(rng.startRow, ws.rowCount - 1) : rng.endRow,
      endCol: rng.isFullRow ? Math.max(rng.startCol, ws.colCount - 1) : rng.endCol,
    };
    const dedup = `${sid}!${range.startRow}:${range.startCol}-${range.endRow}:${range.endCol}`;
    if (seenKeys.has(dedup)) continue;
    seenKeys.add(dedup);
    const localRange = formatRangeA1(range);
    out.push({
      sheetId: sid,
      sheetName: ws.name,
      row: range.startRow,
      col: range.startCol,
      a1: sid === contextSheetId ? localRange : `${ws.name}!${localRange}`,
      range,
    });
  }

  for (const name of refs.names) {
    const key = name.toUpperCase();
    if (visitedNames.has(key)) continue;
    const nr = resolveNamedRange(wb, name, contextSheetId);
    if (!nr) continue;
    const nextVisited = new Set(visitedNames);
    nextVisited.add(key);
    collectPrecedentsFromFormula(wb, nr.formula, nr.sheetId, nextVisited, out, seenKeys);
  }
}

/**
 * Returns every cell/range referenced directly (or via named range) by the formula at `(sheetId, row, col)`.
 */
export function traceCellPrecedents(
  wb: SWorkbook,
  sheetId: string,
  row: number,
  col: number,
): AuditCellLink[] {
  const ws = wb.sheets.find((s) => s.id === sheetId);
  if (!ws) return [];
  const cell = ws.cells[cellKey(row, col)];
  if (!cell?.formula) return [];

  const out: AuditCellLink[] = [];
  const seenKeys = new Set<string>();
  collectPrecedentsFromFormula(wb, cell.formula, sheetId, new Set(), out, seenKeys);
  return out;
}

/**
 * Returns every formula cell across the workbook whose precedents include `(sheetId, row, col)`.
 */
export function traceCellDependents(
  wb: SWorkbook,
  sheetId: string,
  row: number,
  col: number,
): AuditCellLink[] {
  const dependents: AuditCellLink[] = [];

  for (const ws of wb.sheets) {
    for (const [k, cell] of Object.entries(ws.cells)) {
      if (!cell.formula) continue;
      const pos = parseCellKey(k);
      if (!pos) continue;
      if (ws.id === sheetId && pos.row === row && pos.col === col) continue;

      const precs = traceCellPrecedents(wb, ws.id, pos.row, pos.col);
      const hitsTarget = precs.some((p) => {
        if (p.sheetId !== sheetId) return false;
        if (p.range) {
          return (
            row >= p.range.startRow &&
            row <= p.range.endRow &&
            col >= p.range.startCol &&
            col <= p.range.endCol
          );
        }
        return p.row === row && p.col === col;
      });
      if (hitsTarget) {
        const localA1 = formatA1(pos.row, pos.col);
        dependents.push({
          sheetId: ws.id,
          sheetName: ws.name,
          row: pos.row,
          col: pos.col,
          a1: ws.id === sheetId ? localA1 : `${ws.name}!${localA1}`,
        });
      }
    }
  }

  dependents.sort((a, b) => {
    if (a.sheetName !== b.sheetName) return a.sheetName.localeCompare(b.sheetName);
    if (a.row !== b.row) return a.row - b.row;
    return a.col - b.col;
  });

  return dependents;
}
