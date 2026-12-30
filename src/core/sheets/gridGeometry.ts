/**
 * Pure TypeScript grid geometry, cumulative offset layout, virtualization binary search,
 * merge lookup, and auto-fit width/height estimators.
 * Zero React / DOM dependencies.
 */

import type { SCellRef, SCellStyle, SMergedRange, SRangeRef, SWorksheet } from '../../types/sheets';
import { cellKey, MAX_EXCEL_COLS, MAX_EXCEL_ROWS, normalizeRange, parseCellKey } from './cellAddress';
import { formatCellValueWithStyle } from './numberFormat';
import { getWorksheetUsedBounds } from './workbookFactory';

export const DEFAULT_COL_WIDTH_CHARS = 11.5;
export const COL_CHAR_PX = 7.5;
export const DEFAULT_ROW_HEIGHT_PT = 16.5;
export const PT_TO_PX = 4 / 3;
export const ROW_HEADER_WIDTH_PX = 46;
export const COL_HEADER_HEIGHT_PX = 24;
export const MIN_COL_WIDTH_PX = 24;
export const MAX_COL_WIDTH_PX = 800;
export const MIN_ROW_HEIGHT_PX = 16;
export const MAX_ROW_HEIGHT_PX = 600;
export const MIN_VIRTUAL_ROWS = 200;
export const MIN_VIRTUAL_COLS = 52;

export function colWidthUnitsToPx(widthUnits: number, zoom = 1): number {
  if (widthUnits <= 0) return 0;
  return Math.max(
    MIN_COL_WIDTH_PX,
    Math.min(MAX_COL_WIDTH_PX, Math.round(widthUnits * COL_CHAR_PX * zoom)),
  );
}

export function pxToColWidthUnits(px: number, zoom = 1): number {
  const safeZoom = Math.max(0.1, zoom);
  const clampedPx = Math.max(MIN_COL_WIDTH_PX, Math.min(MAX_COL_WIDTH_PX, px));
  const units = clampedPx / (COL_CHAR_PX * safeZoom);
  return Math.round(units * 100) / 100;
}

export function rowHeightPtToPx(heightPt: number, zoom = 1): number {
  if (heightPt <= 0) return 0;
  return Math.max(
    MIN_ROW_HEIGHT_PX,
    Math.min(MAX_ROW_HEIGHT_PX, Math.round(heightPt * PT_TO_PX * zoom)),
  );
}

export function pxToRowHeightPt(px: number, zoom = 1): number {
  const safeZoom = Math.max(0.1, zoom);
  const clampedPx = Math.max(MIN_ROW_HEIGHT_PX, Math.min(MAX_ROW_HEIGHT_PX, px));
  const pt = clampedPx / (PT_TO_PX * safeZoom);
  return Math.round(pt * 10) / 10;
}

export function getColWidthPx(ws: SWorksheet, col: number, zoom = 1): number {
  const meta = ws.colMeta[col];
  if (meta?.hidden) return 0;
  if (meta?.width !== undefined) {
    return colWidthUnitsToPx(meta.width, zoom);
  }
  return colWidthUnitsToPx(ws.defaultColWidth ?? DEFAULT_COL_WIDTH_CHARS, zoom);
}

export function getRowHeightPx(ws: SWorksheet, row: number, zoom = 1): number {
  const meta = ws.rowMeta[row];
  if (meta?.hidden) return 0;
  if (meta?.height !== undefined) {
    return rowHeightPtToPx(meta.height, zoom);
  }
  return rowHeightPtToPx(ws.defaultRowHeight ?? DEFAULT_ROW_HEIGHT_PT, zoom);
}

export interface VirtualDimensions {
  rowCount: number;
  colCount: number;
}

export function computeVirtualDimensions(ws: SWorksheet): VirtualDimensions {
  const bounds = getWorksheetUsedBounds(ws);
  const rowCount = Math.min(
    MAX_EXCEL_ROWS,
    Math.max(MIN_VIRTUAL_ROWS, ws.rowCount, bounds.maxRow >= 0 ? bounds.maxRow + 100 : 0),
  );
  const colCount = Math.min(
    MAX_EXCEL_COLS,
    Math.max(MIN_VIRTUAL_COLS, ws.colCount, bounds.maxCol >= 0 ? bounds.maxCol + 26 : 0),
  );
  return { rowCount, colCount };
}

/**
 * Cumulative offset array of length `count + 1`.
 * `offsets[i]` is the start pixel of index `i`; `offsets[i + 1] - offsets[i]` is its size.
 */
export interface AxisLayout {
  offsets: Float64Array;
  totalSize: number;
  count: number;
}

export function buildAxisLayout(count: number, sizeAt: (index: number) => number): AxisLayout {
  const safeCount = Math.max(0, Math.floor(count));
  const offsets = new Float64Array(safeCount + 1);
  let acc = 0;
  for (let i = 0; i < safeCount; i += 1) {
    offsets[i] = acc;
    const sz = sizeAt(i);
    if (sz > 0) acc += sz;
  }
  offsets[safeCount] = acc;
  return { offsets, totalSize: acc, count: safeCount };
}

export function findIndexAtOffset(
  layout: AxisLayout,
  offsetPx: number,
  minIndex = 0,
): number {
  const { offsets, count } = layout;
  if (count <= 0) return 0;
  const start = Math.max(0, Math.min(count - 1, minIndex));
  if (offsetPx <= offsets[start]) return start;
  if (offsetPx >= offsets[count]) return count - 1;

  let lo = start;
  let hi = count - 1;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (offsets[mid + 1] <= offsetPx) {
      lo = mid + 1;
    } else {
      hi = mid;
    }
  }
  return lo;
}

export interface VisibleRange {
  start: number;
  end: number; // inclusive
}

/**
 * Finds the visible `[start, end]` range in `[startIndex, count - 1]` for a scroll offset
 * (measured relative to the start of the scrollable region after any frozen band).
 */
export function findVisibleRange(
  layout: AxisLayout,
  scrollStart: number,
  viewportSize: number,
  startIndex = 0,
  overscan = 4,
): VisibleRange {
  const { offsets, count } = layout;
  if (count <= 0 || startIndex >= count) {
    return { start: startIndex, end: startIndex - 1 };
  }
  const baseOffset = offsets[Math.max(0, Math.min(count, startIndex))];
  const absStart = baseOffset + Math.max(0, scrollStart);
  const absEnd = absStart + Math.max(0, viewportSize);

  const first = findIndexAtOffset(layout, absStart, startIndex);
  const last = findIndexAtOffset(layout, absEnd, first);

  return {
    start: Math.max(startIndex, first - overscan),
    end: Math.min(count - 1, last + overscan),
  };
}

export interface MergeLookup {
  origins: Map<string, SMergedRange>;
  coveredToOrigin: Map<string, SMergedRange>;
}

export function buildMergeLookup(merges: readonly SMergedRange[]): MergeLookup {
  const origins = new Map<string, SMergedRange>();
  const coveredToOrigin = new Map<string, SMergedRange>();
  for (const raw of merges) {
    const m: SMergedRange = {
      startRow: Math.min(raw.startRow, raw.endRow),
      startCol: Math.min(raw.startCol, raw.endCol),
      endRow: Math.max(raw.startRow, raw.endRow),
      endCol: Math.max(raw.startCol, raw.endCol),
    };
    origins.set(cellKey(m.startRow, m.startCol), m);
    for (let r = m.startRow; r <= m.endRow; r += 1) {
      for (let c = m.startCol; c <= m.endCol; c += 1) {
        if (r === m.startRow && c === m.startCol) continue;
        coveredToOrigin.set(cellKey(r, c), m);
      }
    }
  }
  return { origins, coveredToOrigin };
}

export function resolveCellToMergeOrigin(
  row: number,
  col: number,
  lookup: MergeLookup,
): SCellRef {
  const covered = lookup.coveredToOrigin.get(cellKey(row, col));
  if (covered) {
    return { row: covered.startRow, col: covered.startCol };
  }
  return { row, col };
}

export function getMergeContainingCell(
  row: number,
  col: number,
  lookup: MergeLookup,
): SMergedRange | undefined {
  const k = cellKey(row, col);
  const direct = lookup.origins.get(k);
  if (direct) return direct;
  const covered = lookup.coveredToOrigin.get(k);
  if (covered) {
    return lookup.origins.get(cellKey(covered.startRow, covered.startCol)) ?? covered;
  }
  return undefined;
}

/**
 * Iteratively expands a range until every merged range it intersects is fully enclosed.
 */
export function expandRangeForMerges(
  range: SRangeRef,
  merges: readonly SMergedRange[],
): SRangeRef {
  let { startRow, startCol, endRow, endCol } = normalizeRange(range);
  if (merges.length === 0) {
    return { startRow, startCol, endRow, endCol };
  }

  let changed = true;
  while (changed) {
    changed = false;
    for (const raw of merges) {
      const mStartRow = Math.min(raw.startRow, raw.endRow);
      const mEndRow = Math.max(raw.startRow, raw.endRow);
      const mStartCol = Math.min(raw.startCol, raw.endCol);
      const mEndCol = Math.max(raw.startCol, raw.endCol);
      const intersects =
        mStartRow <= endRow &&
        mEndRow >= startRow &&
        mStartCol <= endCol &&
        mEndCol >= startCol;
      if (!intersects) continue;

      if (mStartRow < startRow) {
        startRow = mStartRow;
        changed = true;
      }
      if (mEndRow > endRow) {
        endRow = mEndRow;
        changed = true;
      }
      if (mStartCol < startCol) {
        startCol = mStartCol;
        changed = true;
      }
      if (mEndCol > endCol) {
        endCol = mEndCol;
        changed = true;
      }
    }
  }

  return { startRow, startCol, endRow, endCol };
}

/**
 * Snaps `active` to its merge origin and expands `range` (defaulting to the snapped
 * active cell) so no merged range is ever partially selected.
 * Full-column and full-row selections are preserved without merge expansion so
 * clicking a column/row header on a sheet with merged cells does not cascade
 * across the entire sheet.
 */
export function normalizeSelectionForMerges(
  active: SCellRef,
  range: SRangeRef | undefined,
  merges: readonly SMergedRange[],
  lookup?: MergeLookup,
  dimensions?: { rowCount: number; colCount: number },
): { activeCell: SCellRef; selection: SRangeRef } {
  const resolvedLookup = lookup ?? buildMergeLookup(merges);
  const baseRange = range ? normalizeRange(range) : undefined;
  const isFullColOrRow =
    dimensions !== undefined &&
    baseRange !== undefined &&
    ((baseRange.startRow === 0 && baseRange.endRow >= dimensions.rowCount - 1) ||
      (baseRange.startCol === 0 && baseRange.endCol >= dimensions.colCount - 1));

  if (isFullColOrRow && baseRange) {
    return {
      activeCell: { row: active.row, col: active.col },
      selection: baseRange,
    };
  }

  const activeCell = resolveCellToMergeOrigin(active.row, active.col, resolvedLookup);
  const resolvedBase = baseRange ?? {
    startRow: activeCell.row,
    startCol: activeCell.col,
    endRow: activeCell.row,
    endCol: activeCell.col,
  };
  const selection = expandRangeForMerges(resolvedBase, merges);
  return { activeCell, selection };
}

/**
 * Steps from `active` by `(dRow, dCol)`, starting outside the active cell's merged
 * bounds when moving in a non-zero direction, then snaps the landing cell to its merge origin.
 */
export function stepSelectionCell(
  active: SCellRef,
  dRow: number,
  dCol: number,
  maxRow: number,
  maxCol: number,
  lookup: MergeLookup,
): SCellRef {
  const origin = resolveCellToMergeOrigin(active.row, active.col, lookup);
  const merge = lookup.origins.get(cellKey(origin.row, origin.col));

  const targetRowRaw =
    dRow > 0
      ? (merge ? merge.endRow : origin.row) + dRow
      : dRow < 0
        ? (merge ? merge.startRow : origin.row) + dRow
        : origin.row;
  const targetColRaw =
    dCol > 0
      ? (merge ? merge.endCol : origin.col) + dCol
      : dCol < 0
        ? (merge ? merge.startCol : origin.col) + dCol
        : origin.col;

  const targetRow = Math.max(0, Math.min(Math.max(0, maxRow), targetRowRaw));
  const targetCol = Math.max(0, Math.min(Math.max(0, maxCol), targetColRaw));
  return resolveCellToMergeOrigin(targetRow, targetCol, lookup);
}

function estimateCharWidthFactor(ch: string): number {
  if (ch === 'i' || ch === 'l' || ch === 'I' || ch === '!' || ch === '.' || ch === ',' || ch === ':' || ch === ';' || ch === "'" || ch === '|') {
    return 0.45;
  }
  if (ch === 'f' || ch === 'j' || ch === 'r' || ch === 't' || ch === ' ' || ch === '(' || ch === ')' || ch === '-') {
    return 0.55;
  }
  if (ch === 'W' || ch === 'M' || ch === 'm' || ch === 'w' || ch === '@' || ch === '%' || ch === '&') {
    return 1.25;
  }
  if (ch >= 'A' && ch <= 'Z') {
    return 1.05;
  }
  return 0.85;
}

function estimateLineWidthUnits(line: string, fontSizePt: number, bold: boolean): number {
  let raw = 0;
  for (let i = 0; i < line.length; i += 1) {
    raw += estimateCharWidthFactor(line[i]);
  }
  const sizeScale = fontSizePt / 11;
  const boldScale = bold ? 1.08 : 1;
  return raw * sizeScale * boldScale;
}

/**
 * Estimates an auto-fit Excel column width (in character units) by inspecting
 * all populated non-horizontally-merged cells in `col`. Clamped to `[4, 80]`.
 */
export function computeAutoFitColWidthUnits(
  ws: SWorksheet,
  col: number,
  styles: Record<string, SCellStyle>,
  options?: { date1904?: boolean },
): number {
  const mergeLookup = buildMergeLookup(ws.merges);
  let maxUnits = 4;

  const colSuffix = `:${col}`;
  for (const [key, cell] of Object.entries(ws.cells)) {
    if (!key.endsWith(colSuffix)) continue;
    const colonIdx = key.indexOf(':');
    const row = Number(key.slice(0, colonIdx));
    if (!Number.isInteger(row)) continue;

    // Skip covered merge cells or cells spanning multiple columns
    if (mergeLookup.coveredToOrigin.has(key)) continue;
    const originMerge = mergeLookup.origins.get(key);
    if (originMerge && originMerge.endCol > originMerge.startCol) continue;

    const style = cell.styleId ? styles[cell.styleId] : undefined;
    const formatted = formatCellValueWithStyle(cell, styles, { date1904: options?.date1904 });
    if (!formatted.text) continue;

    const fontSize = style?.font?.size ?? 11;
    const bold = Boolean(style?.font?.bold);
    const lines = formatted.text.split(/\r?\n/);
    for (const line of lines) {
      const estimated = estimateLineWidthUnits(line, fontSize, bold) + 2.2; // cell padding
      if (estimated > maxUnits) maxUnits = estimated;
    }
  }

  return Math.round(Math.max(4, Math.min(80, maxUnits)) * 100) / 100;
}

/**
 * Estimates an auto-fit row height (in points) by inspecting all populated cells
 * in `row`, accounting for font size, explicit newlines, and wrapped text.
 * Clamped to `[14, 400]`.
 */
export function computeAutoFitRowHeightPt(
  ws: SWorksheet,
  row: number,
  styles: Record<string, SCellStyle>,
  options?: { date1904?: boolean },
): number {
  const mergeLookup = buildMergeLookup(ws.merges);
  const baseDefault = ws.defaultRowHeight ?? DEFAULT_ROW_HEIGHT_PT;
  let maxPt = Math.max(14, baseDefault);

  const rowPrefix = `${row}:`;
  for (const [key, cell] of Object.entries(ws.cells)) {
    if (!key.startsWith(rowPrefix)) continue;
    const col = Number(key.slice(rowPrefix.length));
    if (!Number.isInteger(col)) continue;

    if (mergeLookup.coveredToOrigin.has(key)) continue;
    const originMerge = mergeLookup.origins.get(key);
    if (originMerge && originMerge.endRow > originMerge.startRow) continue;

    const style = cell.styleId ? styles[cell.styleId] : undefined;
    const fontSize = style?.font?.size ?? 11;
    const lineHeightPt = fontSize * 1.35;
    const formatted = formatCellValueWithStyle(cell, styles, { date1904: options?.date1904 });
    if (!formatted.text) {
      maxPt = Math.max(maxPt, lineHeightPt + 4);
      continue;
    }

    const explicitLines = formatted.text.split(/\r?\n/);
    let totalLines = 0;
    const wrap = Boolean(style?.alignment?.wrapText);
    const colSpanEnd = originMerge ? originMerge.endCol : col;
    let availableUnits = 0;
    if (wrap) {
      for (let c = col; c <= colSpanEnd; c += 1) {
        const meta = ws.colMeta[c];
        if (meta?.hidden) continue;
        availableUnits += meta?.width ?? ws.defaultColWidth ?? DEFAULT_COL_WIDTH_CHARS;
      }
      availableUnits = Math.max(4, availableUnits - 1.5);
    }

    for (const line of explicitLines) {
      if (!wrap || line.length === 0) {
        totalLines += 1;
      } else {
        const widthUnits = estimateLineWidthUnits(line, fontSize, Boolean(style?.font?.bold));
        totalLines += Math.max(1, Math.ceil(widthUnits / availableUnits));
      }
    }

    const requiredPt = totalLines * lineHeightPt + 5;
    if (requiredPt > maxPt) maxPt = requiredPt;
  }

  return Math.round(Math.max(14, Math.min(400, maxPt)) * 10) / 10;
}

const EMU_PER_PX_96DPI = 9525;

export interface WorksheetUsedRange {
  minRow: number;
  maxRow: number;
  minCol: number;
  maxCol: number;
}

/**
 * Computes the tight 0-based bounding range of active/used content on a worksheet
 * across populated/styled cells, merged ranges, and DrawingML shapes.
 * Returns `null` when the worksheet is completely empty.
 */
export function getWorksheetUsedRange(ws: SWorksheet): WorksheetUsedRange | null {
  let minRow = Infinity;
  let maxRow = -1;
  let minCol = Infinity;
  let maxCol = -1;

  const expand = (r0: number, c0: number, r1 = r0, c1 = c0) => {
    const loR = Math.max(0, Math.min(r0, r1));
    const hiR = Math.max(0, Math.max(r0, r1));
    const loC = Math.max(0, Math.min(c0, c1));
    const hiC = Math.max(0, Math.max(c0, c1));
    if (loR < minRow) minRow = loR;
    if (hiR > maxRow) maxRow = hiR;
    if (loC < minCol) minCol = loC;
    if (hiC > maxCol) maxCol = hiC;
  };

  for (const [key, cell] of Object.entries(ws.cells)) {
    if (
      cell.type === 'empty' &&
      !cell.formula &&
      (!cell.styleId || cell.styleId === 'default') &&
      !cell.comment &&
      !cell.hyperlink
    ) {
      continue;
    }
    const ref = parseCellKey(key);
    if (!ref) continue;
    expand(ref.row, ref.col);
  }

  for (const merge of ws.merges) {
    expand(merge.startRow, merge.startCol, merge.endRow, merge.endCol);
  }

  const defaultColPx = Math.max(1, colWidthUnitsToPx(ws.defaultColWidth ?? DEFAULT_COL_WIDTH_CHARS, 1));
  const defaultRowPx = Math.max(1, rowHeightPtToPx(ws.defaultRowHeight ?? DEFAULT_ROW_HEIGHT_PT, 1));

  for (const shape of ws.drawings ?? []) {
    if (shape.anchor.type === 'twoCell') {
      expand(
        shape.anchor.from.row,
        shape.anchor.from.col,
        shape.anchor.to.row,
        shape.anchor.to.col,
      );
    } else if (shape.anchor.type === 'oneCell') {
      const widthPx = Math.max(0, shape.anchor.widthEmu / EMU_PER_PX_96DPI);
      const heightPx = Math.max(0, shape.anchor.heightEmu / EMU_PER_PX_96DPI);
      const colSpan = Math.max(1, Math.ceil(widthPx / defaultColPx));
      const rowSpan = Math.max(1, Math.ceil(heightPx / defaultRowPx));
      expand(
        shape.anchor.from.row,
        shape.anchor.from.col,
        shape.anchor.from.row + rowSpan - 1,
        shape.anchor.from.col + colSpan - 1,
      );
    } else if (shape.anchor.type === 'absolute') {
      const startCol = Math.max(0, Math.floor(shape.anchor.xEmu / EMU_PER_PX_96DPI / defaultColPx));
      const startRow = Math.max(0, Math.floor(shape.anchor.yEmu / EMU_PER_PX_96DPI / defaultRowPx));
      const endCol = Math.max(
        startCol,
        Math.ceil((shape.anchor.xEmu + shape.anchor.widthEmu) / EMU_PER_PX_96DPI / defaultColPx) - 1,
      );
      const endRow = Math.max(
        startRow,
        Math.ceil((shape.anchor.yEmu + shape.anchor.heightEmu) / EMU_PER_PX_96DPI / defaultRowPx) - 1,
      );
      expand(startRow, startCol, endRow, endCol);
    }
  }

  if (maxRow < 0 || maxCol < 0 || !Number.isFinite(minRow) || !Number.isFinite(minCol)) {
    return null;
  }

  return { minRow, maxRow, minCol, maxCol };
}

export interface FitUsedSheetOptions {
  worksheet: SWorksheet;
  viewportWidth: number;
  viewportHeight: number;
  showHeadings: boolean;
  paddingPx?: number;
  minZoom?: number;
  maxZoom?: number;
}

export interface FitUsedSheetResult {
  zoom: number;
  scrollLeft: number;
  scrollTop: number;
  usedRange: WorksheetUsedRange | null;
}

/**
 * Computes the zoom level (clamped to `[minZoom, maxZoom]`, defaulting to `[0.25, 1]`)
 * and scroll offsets needed to fit and center a worksheet's active/used space inside a viewport.
 */
export function computeFitUsedSheetLayout(options: FitUsedSheetOptions): FitUsedSheetResult {
  const {
    worksheet,
    viewportWidth,
    viewportHeight,
    showHeadings,
    paddingPx = 24,
    minZoom = 0.25,
    maxZoom = 1,
  } = options;

  const usedRange = getWorksheetUsedRange(worksheet);
  if (!usedRange || viewportWidth <= 0 || viewportHeight <= 0) {
    return { zoom: 1, scrollLeft: 0, scrollTop: 0, usedRange };
  }

  const { rowCount, colCount } = computeVirtualDimensions(worksheet);
  const frozenRows = Math.min(Math.max(0, worksheet.frozenRows), Math.max(0, rowCount - 1));
  const frozenCols = Math.min(Math.max(0, worksheet.frozenCols), Math.max(0, colCount - 1));
  const axisRows = Math.max(usedRange.maxRow + 1, frozenRows);
  const axisCols = Math.max(usedRange.maxCol + 1, frozenCols);

  const measureAtZoom = (z: number) => {
    const rowHeaderW = showHeadings ? Math.max(32, Math.round(ROW_HEADER_WIDTH_PX * z)) : 0;
    const colHeaderH = showHeadings ? Math.max(20, Math.round(COL_HEADER_HEIGHT_PX * z)) : 0;
    const rowLayout = buildAxisLayout(axisRows, (r) => getRowHeightPx(worksheet, r, z));
    const colLayout = buildAxisLayout(axisCols, (c) => getColWidthPx(worksheet, c, z));
    const frozenW = colLayout.offsets[frozenCols] ?? 0;
    const frozenH = rowLayout.offsets[frozenRows] ?? 0;
    const scrollStartCol = Math.max(usedRange.minCol, frozenCols);
    const scrollStartRow = Math.max(usedRange.minRow, frozenRows);
    const usedScrollW =
      usedRange.maxCol >= frozenCols
        ? Math.max(0, colLayout.offsets[usedRange.maxCol + 1] - colLayout.offsets[scrollStartCol])
        : 0;
    const usedScrollH =
      usedRange.maxRow >= frozenRows
        ? Math.max(0, rowLayout.offsets[usedRange.maxRow + 1] - rowLayout.offsets[scrollStartRow])
        : 0;
    const fitW =
      usedRange.maxCol < frozenCols
        ? Math.max(0, colLayout.offsets[usedRange.maxCol + 1] - colLayout.offsets[usedRange.minCol])
        : frozenW + usedScrollW;
    const fitH =
      usedRange.maxRow < frozenRows
        ? Math.max(0, rowLayout.offsets[usedRange.maxRow + 1] - rowLayout.offsets[usedRange.minRow])
        : frozenH + usedScrollH;
    const availW = Math.max(1, viewportWidth - rowHeaderW - paddingPx * 2);
    const availH = Math.max(1, viewportHeight - colHeaderH - paddingPx * 2);
    return {
      rowHeaderW,
      colHeaderH,
      rowLayout,
      colLayout,
      frozenW,
      frozenH,
      scrollStartCol,
      scrollStartRow,
      usedScrollW,
      usedScrollH,
      fitW,
      fitH,
      availW,
      availH,
    };
  };

  const clampZ = (z: number) => Math.max(minZoom, Math.min(maxZoom, Math.round(z * 100) / 100));

  const m1 = measureAtZoom(1);
  let zoom =
    m1.fitW <= 0 || m1.fitH <= 0
      ? 1
      : clampZ(Math.min(maxZoom, m1.availW / m1.fitW, m1.availH / m1.fitH));

  let m = measureAtZoom(zoom);
  for (let i = 0; i < 2; i += 1) {
    if ((m.fitW <= m.availW && m.fitH <= m.availH) || zoom <= minZoom) break;
    const ratio = Math.min(
      m.fitW > 0 ? m.availW / m.fitW : 1,
      m.fitH > 0 ? m.availH / m.fitH : 1,
    );
    const nextZ = Math.max(minZoom, Math.floor(zoom * ratio * 100) / 100);
    if (nextZ >= zoom) break;
    zoom = nextZ;
    m = measureAtZoom(zoom);
  }

  let scrollLeft = 0;
  if (usedRange.maxCol >= frozenCols && m.usedScrollW > 0) {
    const availScrollW = Math.max(0, viewportWidth - (m.rowHeaderW + m.frozenW));
    const usedLeft = m.colLayout.offsets[m.scrollStartCol] - m.frozenW;
    const usedRight = m.colLayout.offsets[usedRange.maxCol + 1] - m.frozenW;
    if (usedRight - usedLeft <= availScrollW) {
      scrollLeft = Math.max(0, Math.round((usedLeft + usedRight) / 2 - availScrollW / 2));
    } else {
      scrollLeft = Math.max(0, Math.round(usedLeft - Math.min(paddingPx, availScrollW * 0.1)));
    }
  }

  let scrollTop = 0;
  if (usedRange.maxRow >= frozenRows && m.usedScrollH > 0) {
    const availScrollH = Math.max(0, viewportHeight - (m.colHeaderH + m.frozenH));
    const usedTop = m.rowLayout.offsets[m.scrollStartRow] - m.frozenH;
    const usedBottom = m.rowLayout.offsets[usedRange.maxRow + 1] - m.frozenH;
    if (usedBottom - usedTop <= availScrollH) {
      scrollTop = Math.max(0, Math.round((usedTop + usedBottom) / 2 - availScrollH / 2));
    } else {
      scrollTop = Math.max(0, Math.round(usedTop - Math.min(paddingPx, availScrollH * 0.1)));
    }
  }

  return { zoom, scrollLeft, scrollTop, usedRange };
}
