/**
 * Pure TypeScript Sort, AutoFilter, Remove Duplicates, and Find & Replace engine.
 * Zero React / DOM dependencies.
 */

import type {
  SAutoFilterState,
  SCell,
  SCellRef,
  SCellStyle,
  SRangeRef,
  SRowMeta,
  SWorksheet,
} from '../../types/sheets';
import { cellKey, normalizeRange, parseCellKey, shiftFormulaRefs } from './cellAddress';
import { formatCellValueWithStyle } from './numberFormat';

export interface SortKey {
  col: number;
  direction: 'asc' | 'desc';
}

export interface CellBatchEntry {
  row: number;
  col: number;
  cell: SCell | undefined;
}

export const BLANK_FILTER_TOKEN = '(Blanks)';

function cellSortRank(cell: SCell | undefined): number {
  if (!cell || cell.type === 'empty' || cell.value === null || cell.value === undefined || cell.value === '') {
    return 4; // Blanks always sort last regardless of direction
  }
  if (cell.type === 'number') return 0;
  if (cell.type === 'string') return 1;
  if (cell.type === 'boolean') return 2;
  return 3; // errors
}

function compareCellsForSort(
  a: SCell | undefined,
  b: SCell | undefined,
  direction: 'asc' | 'desc',
): number {
  const rankA = cellSortRank(a);
  const rankB = cellSortRank(b);
  if (rankA === 4 && rankB === 4) return 0;
  if (rankA === 4) return 1;
  if (rankB === 4) return -1;

  let cmp = 0;
  if (rankA !== rankB) {
    cmp = rankA - rankB;
  } else if (rankA === 0) {
    cmp = Number(a!.value) - Number(b!.value);
  } else if (rankA === 1) {
    cmp = String(a!.value).localeCompare(String(b!.value), undefined, {
      numeric: true,
      sensitivity: 'base',
    });
  } else if (rankA === 2) {
    cmp = Number(Boolean(a!.value)) - Number(Boolean(b!.value));
  } else {
    cmp = String(a!.value).localeCompare(String(b!.value));
  }
  return direction === 'asc' ? cmp : -cmp;
}

/**
 * Sorts rows within `range` by one or more `keys`, shifting relative row references inside formulas.
 */
export function computeSortedRangeCells(
  ws: SWorksheet,
  range: SRangeRef,
  keys: readonly SortKey[],
  hasHeader = false,
): CellBatchEntry[] {
  const norm = normalizeRange(range);
  const dataStartRow = hasHeader ? norm.startRow + 1 : norm.startRow;
  if (dataStartRow >= norm.endRow || keys.length === 0) return [];

  interface RowSnapshot {
    srcRow: number;
    cells: Array<SCell | undefined>;
  }

  const rows: RowSnapshot[] = [];
  for (let r = dataStartRow; r <= norm.endRow; r += 1) {
    const cells: Array<SCell | undefined> = [];
    for (let c = norm.startCol; c <= norm.endCol; c += 1) {
      const cell = ws.cells[cellKey(r, c)];
      cells.push(cell ? { ...cell } : undefined);
    }
    rows.push({ srcRow: r, cells });
  }

  rows.sort((ra, rb) => {
    for (const k of keys) {
      const colOffset = k.col - norm.startCol;
      if (colOffset < 0 || colOffset >= ra.cells.length) continue;
      const cmp = compareCellsForSort(ra.cells[colOffset], rb.cells[colOffset], k.direction);
      if (cmp !== 0) return cmp;
    }
    return ra.srcRow - rb.srcRow;
  });

  const entries: CellBatchEntry[] = [];
  for (let i = 0; i < rows.length; i += 1) {
    const destRow = dataStartRow + i;
    const snap = rows[i];
    const rowDelta = destRow - snap.srcRow;
    for (let c = norm.startCol; c <= norm.endCol; c += 1) {
      const colOffset = c - norm.startCol;
      const srcCell = snap.cells[colOffset];
      const nextCell: SCell | undefined = srcCell
        ? {
            ...srcCell,
            ...(srcCell.formula !== undefined && rowDelta !== 0
              ? { formula: shiftFormulaRefs(srcCell.formula, rowDelta, 0) }
              : {}),
          }
        : undefined;
      entries.push({ row: destRow, col: c, cell: nextCell });
    }
  }
  return entries;
}

function isPopulatedCell(ws: SWorksheet, r: number, c: number): boolean {
  const cell = ws.cells[cellKey(r, c)];
  return Boolean(cell && (cell.type !== 'empty' || cell.formula !== undefined));
}

/**
 * Expands a single-cell selection to its contiguous table block for Sort / AutoFilter.
 * Multi-cell selections are returned normalized as-is.
 */
export function detectFilterTableRange(
  ws: SWorksheet,
  activeCell: SCellRef,
  selection: SRangeRef,
): SRangeRef | null {
  const norm = normalizeRange(selection);
  if (norm.endRow > norm.startRow || norm.endCol > norm.startCol) {
    return norm;
  }

  let startRow = activeCell.row;
  let endRow = activeCell.row;
  let startCol = activeCell.col;
  let endCol = activeCell.col;

  if (isPopulatedCell(ws, activeCell.row, activeCell.col)) {
    let changed = true;
    let guard = 0;
    while (changed && guard < 200) {
      changed = false;
      guard += 1;
      // Expand up
      if (startRow > 0) {
        let hit = false;
        for (let c = startCol; c <= endCol; c += 1) {
          if (isPopulatedCell(ws, startRow - 1, c)) {
            hit = true;
            break;
          }
        }
        if (hit) {
          startRow -= 1;
          changed = true;
        }
      }
      // Expand down
      let hitDown = false;
      for (let c = startCol; c <= endCol; c += 1) {
        if (isPopulatedCell(ws, endRow + 1, c)) {
          hitDown = true;
          break;
        }
      }
      if (hitDown) {
        endRow += 1;
        changed = true;
      }
      // Expand left
      if (startCol > 0) {
        let hitLeft = false;
        for (let r = startRow; r <= endRow; r += 1) {
          if (isPopulatedCell(ws, r, startCol - 1)) {
            hitLeft = true;
            break;
          }
        }
        if (hitLeft) {
          startCol -= 1;
          changed = true;
        }
      }
      // Expand right
      let hitRight = false;
      for (let r = startRow; r <= endRow; r += 1) {
        if (isPopulatedCell(ws, r, endCol + 1)) {
          hitRight = true;
          break;
        }
      }
      if (hitRight) {
        endCol += 1;
        changed = true;
      }
    }
    return { startRow, startCol, endRow, endCol };
  }

  // Fallback to worksheet used bounds if active cell is blank
  let minR = Infinity;
  let minC = Infinity;
  let maxR = -1;
  let maxC = -1;
  for (const [k, cell] of Object.entries(ws.cells)) {
    if (cell.type === 'empty' && cell.formula === undefined) continue;
    const ref = parseCellKey(k);
    if (!ref) continue;
    if (ref.row < minR) minR = ref.row;
    if (ref.col < minC) minC = ref.col;
    if (ref.row > maxR) maxR = ref.row;
    if (ref.col > maxC) maxC = ref.col;
  }
  if (maxR < 0 || maxC < 0) return null;
  return { startRow: minR, startCol: minC, endRow: maxR, endCol: maxC };
}

export function getFilterCellToken(
  ws: SWorksheet,
  row: number,
  col: number,
  styles: Record<string, SCellStyle>,
  date1904?: boolean,
): string {
  const cell = ws.cells[cellKey(row, col)];
  if (!cell || cell.type === 'empty' || cell.value === null || cell.value === undefined) {
    return BLANK_FILTER_TOKEN;
  }
  const formatted = formatCellValueWithStyle(cell, styles, { date1904 }).text;
  return formatted === '' ? BLANK_FILTER_TOKEN : formatted;
}

/**
 * Returns unique sorted display tokens for a column inside an AutoFilter range (excluding header row).
 */
export function collectFilterColumnValues(
  ws: SWorksheet,
  range: SRangeRef,
  col: number,
  styles: Record<string, SCellStyle>,
  date1904?: boolean,
): string[] {
  const norm = normalizeRange(range);
  const set = new Set<string>();
  for (let r = norm.startRow + 1; r <= norm.endRow; r += 1) {
    set.add(getFilterCellToken(ws, r, col, styles, date1904));
  }
  const list = Array.from(set);
  list.sort((a, b) => {
    if (a === BLANK_FILTER_TOKEN) return 1;
    if (b === BLANK_FILTER_TOKEN) return -1;
    return a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' });
  });
  return list;
}

/**
 * Computes rowMeta visibility updates for an AutoFilter state.
 */
export function computeAutoFilterHiddenRows(
  ws: SWorksheet,
  filter: SAutoFilterState | undefined,
  prevRange: SRangeRef | undefined,
  styles: Record<string, SCellStyle>,
  date1904?: boolean,
): Array<{ row: number; meta: SRowMeta | undefined }> {
  const updates = new Map<number, SRowMeta | undefined>();

  // First unhide rows from any previous filter range
  if (prevRange) {
    const pNorm = normalizeRange(prevRange);
    for (let r = pNorm.startRow + 1; r <= pNorm.endRow; r += 1) {
      const existing = ws.rowMeta[r];
      if (!existing?.hidden) continue;
      const next: SRowMeta = { ...existing };
      delete next.hidden;
      updates.set(r, Object.keys(next).length > 0 ? next : undefined);
    }
  }

  if (!filter) {
    return Array.from(updates.entries()).map(([row, meta]) => ({ row, meta }));
  }

  const norm = normalizeRange(filter.range);
  const activeCols = Object.entries(filter.columns).filter(
    ([, cfg]) => cfg.allowedValues !== undefined || Boolean(cfg.search && cfg.search.trim() !== ''),
  );

  for (let r = norm.startRow + 1; r <= norm.endRow; r += 1) {
    let matches = true;
    for (const [colKey, cfg] of activeCols) {
      const col = Number(colKey);
      const token = getFilterCellToken(ws, r, col, styles, date1904);
      if (cfg.allowedValues !== undefined && !cfg.allowedValues.includes(token)) {
        matches = false;
        break;
      }
      if (cfg.search && cfg.search.trim() !== '') {
        if (!token.toLowerCase().includes(cfg.search.trim().toLowerCase())) {
          matches = false;
          break;
        }
      }
    }

    const existing = ws.rowMeta[r];
    if (!matches) {
      updates.set(r, { ...(existing ?? {}), hidden: true });
    } else if (existing?.hidden) {
      const next: SRowMeta = { ...existing };
      delete next.hidden;
      updates.set(r, Object.keys(next).length > 0 ? next : undefined);
    }
  }

  return Array.from(updates.entries()).map(([row, meta]) => ({ row, meta }));
}

export function countAutoFilterRecords(
  ws: SWorksheet,
  filter: SAutoFilterState,
): { visible: number; total: number } {
  const norm = normalizeRange(filter.range);
  const total = Math.max(0, norm.endRow - norm.startRow);
  let visible = 0;
  for (let r = norm.startRow + 1; r <= norm.endRow; r += 1) {
    if (!ws.rowMeta[r]?.hidden) visible += 1;
  }
  return { visible, total };
}

/**
 * Removes duplicate rows inside `range`, shifting kept rows up and clearing vacated bottom rows.
 */
export function computeRemoveDuplicates(
  ws: SWorksheet,
  range: SRangeRef,
  keyCols: readonly number[],
  hasHeader = true,
): { entries: CellBatchEntry[]; removedCount: number; keptCount: number } {
  const norm = normalizeRange(range);
  const dataStartRow = hasHeader ? norm.startRow + 1 : norm.startRow;
  if (dataStartRow > norm.endRow || keyCols.length === 0) {
    return { entries: [], removedCount: 0, keptCount: 0 };
  }

  const seen = new Set<string>();
  const keptRows: Array<{ srcRow: number; cells: Array<SCell | undefined> }> = [];
  let removedCount = 0;

  for (let r = dataStartRow; r <= norm.endRow; r += 1) {
    const sigParts = keyCols.map((c) => {
      const cell = ws.cells[cellKey(r, c)];
      if (!cell || cell.type === 'empty') return '';
      return `${cell.type}:${String(cell.value ?? '')}`;
    });
    const sig = sigParts.join('\x1f');
    if (seen.has(sig)) {
      removedCount += 1;
      continue;
    }
    seen.add(sig);
    const cells: Array<SCell | undefined> = [];
    for (let c = norm.startCol; c <= norm.endCol; c += 1) {
      const cell = ws.cells[cellKey(r, c)];
      cells.push(cell ? { ...cell } : undefined);
    }
    keptRows.push({ srcRow: r, cells });
  }

  if (removedCount === 0) {
    return { entries: [], removedCount: 0, keptCount: keptRows.length };
  }

  const entries: CellBatchEntry[] = [];
  for (let i = 0; i < keptRows.length; i += 1) {
    const destRow = dataStartRow + i;
    const rowDelta = destRow - keptRows[i].srcRow;
    for (let c = norm.startCol; c <= norm.endCol; c += 1) {
      const srcCell = keptRows[i].cells[c - norm.startCol];
      entries.push({
        row: destRow,
        col: c,
        cell: srcCell
          ? {
              ...srcCell,
              ...(srcCell.formula !== undefined && rowDelta !== 0
                ? { formula: shiftFormulaRefs(srcCell.formula, rowDelta, 0) }
                : {}),
            }
          : undefined,
      });
    }
  }

  // Clear vacated rows at bottom
  for (let r = dataStartRow + keptRows.length; r <= norm.endRow; r += 1) {
    for (let c = norm.startCol; c <= norm.endCol; c += 1) {
      if (ws.cells[cellKey(r, c)]) {
        entries.push({ row: r, col: c, cell: undefined });
      }
    }
  }

  return { entries, removedCount, keptCount: keptRows.length };
}

export interface FindOptions {
  matchCase?: boolean;
  entireCell?: boolean;
  searchFormulas?: boolean;
}

export function findMatchingCells(
  ws: SWorksheet,
  query: string,
  options?: FindOptions,
): SCellRef[] {
  if (!query) return [];
  const matchCase = Boolean(options?.matchCase);
  const entireCell = Boolean(options?.entireCell);
  const searchFormulas = Boolean(options?.searchFormulas);
  const needle = matchCase ? query : query.toLowerCase();

  const matches: SCellRef[] = [];
  for (const [k, cell] of Object.entries(ws.cells)) {
    const ref = parseCellKey(k);
    if (!ref) continue;
    const raw =
      searchFormulas && cell.formula !== undefined
        ? `=${cell.formula}`
        : cell.value !== null && cell.value !== undefined
          ? String(cell.value)
          : '';
    if (!raw) continue;
    const hay = matchCase ? raw : raw.toLowerCase();
    const hit = entireCell ? hay === needle : hay.includes(needle);
    if (hit) matches.push(ref);
  }

  matches.sort((a, b) => (a.row !== b.row ? a.row - b.row : a.col - b.col));
  return matches;
}

export function computeReplaceEntries(
  ws: SWorksheet,
  query: string,
  replacement: string,
  options?: FindOptions,
  targetCell?: SCellRef,
): Array<{ row: number; col: number; rawInput: string }> {
  if (!query) return [];
  const matchCase = Boolean(options?.matchCase);
  const entireCell = Boolean(options?.entireCell);
  const searchFormulas = Boolean(options?.searchFormulas);

  const refs = targetCell ? [targetCell] : findMatchingCells(ws, query, options);
  const escaped = query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const re = new RegExp(escaped, matchCase ? 'g' : 'gi');

  const out: Array<{ row: number; col: number; rawInput: string }> = [];
  for (const ref of refs) {
    const cell = ws.cells[cellKey(ref.row, ref.col)];
    if (!cell) continue;
    const raw =
      searchFormulas && cell.formula !== undefined
        ? `=${cell.formula}`
        : cell.value !== null && cell.value !== undefined
          ? String(cell.value)
          : '';
    if (!raw) continue;
    const next = entireCell
      ? (matchCase ? raw === query : raw.toLowerCase() === query.toLowerCase())
        ? replacement
        : raw
      : raw.replace(re, replacement);
    if (next !== raw) {
      out.push({ row: ref.row, col: ref.col, rawInput: next });
    }
  }
  return out;
}
