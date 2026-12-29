/**
 * Pure TypeScript shared-edge border layout engine for spreadsheets.
 * Resolves border inheritance (cell -> row -> col -> merge anchor), collapses
 * shared borders between adjacent cells using Excel priority rules, coalesces
 * contiguous runs, and outputs zoom-scaled pixel-snapped SVG line geometry.
 *
 * Zero React / DOM imports.
 */

import type {
  SBorderStyle,
  SBorderWeight,
  SCellBorderSide,
  SCellStyle,
  SMergedRange,
  SWorksheet,
} from '../../types/sheets';
import { cellKey } from './cellAddress';
import { buildMergeLookup, type MergeLookup } from './gridGeometry';
import { getBorderSideWeight } from './styleUtils';

export interface BorderRenderLine {
  x1: number;
  y1: number;
  x2: number;
  y2: number;
  stroke: string;
  strokeWidth: number;
  strokeDasharray?: string;
  strokeLinecap: 'butt';
  opacity?: number;
  priority: number;
}

export interface BorderSvgBox {
  top: number;
  left: number;
  width: number;
  height: number;
}

export interface QuadrantBorderLayout {
  svgBox: BorderSvgBox;
  lines: BorderRenderLine[];
  /** Cell keys (`row:col`) whose right gridline is covered by a rendered border. */
  coveredRightEdges: Set<string>;
  /** Cell keys (`row:col`) whose bottom gridline is covered by a rendered border. */
  coveredBottomEdges: Set<string>;
  startRow: number;
  endRow: number;
  startCol: number;
  endCol: number;
}

export interface ComputeQuadrantBorderLayoutParams {
  worksheet: SWorksheet;
  styles: Record<string, SCellStyle>;
  rowOffsets: Float64Array | readonly number[];
  colOffsets: Float64Array | readonly number[];
  rowCount: number;
  colCount: number;
  startRow: number;
  endRow: number;
  startCol: number;
  endCol: number;
  zoom: number;
  mergeLookup?: MergeLookup;
  /** Lower bound row for cross-boundary lookups (prevents scrollable panes from borrowing frozen borders). */
  minRow?: number;
  /** Lower bound col for cross-boundary lookups (prevents scrollable panes from borrowing frozen borders). */
  minCol?: number;
  /** Snap the bottom edge of the last visible row inward so thick borders aren't clipped by overflow-hidden. */
  clampEndRow?: boolean;
  /** Snap the right edge of the last visible col inward so thick borders aren't clipped by overflow-hidden. */
  clampEndCol?: boolean;
}

type BorderSideName = 'top' | 'right' | 'bottom' | 'left';

/**
 * Resolves the effective styleId for a cell using Excel precedence:
 * cell styleId -> row default styleId -> column default styleId.
 */
export function getEffectiveCellStyleId(
  worksheet: SWorksheet,
  row: number,
  col: number,
): string | undefined {
  return (
    worksheet.cells[cellKey(row, col)]?.styleId ??
    worksheet.rowMeta[row]?.styleId ??
    worksheet.colMeta[col]?.styleId
  );
}

/**
 * Returns the Excel shared-edge conflict priority for a border side.
 * Higher values win; ties break to the bottom / right cell.
 */
export function getBorderSidePriority(side: SCellBorderSide): number {
  const weight = getBorderSideWeight(side);
  switch (side.style) {
    case 'thick':
      return 100;
    case 'double':
      return weight === 'thick' ? 95 : weight === 'medium' ? 92 : 90;
    case 'medium':
      return 70;
    case 'dashed':
      return weight === 'thick' ? 86 : weight === 'medium' ? 66 : 35;
    case 'dashDot':
      return weight === 'thick' ? 85 : weight === 'medium' ? 65 : 33;
    case 'dashDotDot':
      return weight === 'thick' ? 84 : weight === 'medium' ? 64 : 31;
    case 'slantDashDot':
      return weight === 'thick' ? 83 : weight === 'medium' ? 63 : 30;
    case 'dotted':
      return weight === 'thick' ? 82 : weight === 'medium' ? 62 : 25;
    case 'hair':
      return 10;
    case 'thin':
    default:
      return weight === 'thick' ? 100 : weight === 'medium' ? 70 : 40;
  }
}

/**
 * Picks the winning border side for a shared edge between cell A (top/left)
 * and cell B (bottom/right). Higher priority wins; ties break to `sideB`.
 */
export function resolveSharedBorderSide(
  sideA?: SCellBorderSide,
  sideB?: SCellBorderSide,
): SCellBorderSide | undefined {
  if (!sideA) return sideB;
  if (!sideB) return sideA;
  const pA = getBorderSidePriority(sideA);
  const pB = getBorderSidePriority(sideB);
  return pB >= pA ? sideB : sideA;
}

function getStrokeWidth(weight: SBorderWeight, zoom: number): number {
  if (weight === 'thick') return Math.max(2, Math.round(3 * zoom));
  if (weight === 'medium') return Math.max(1, Math.round(2 * zoom));
  return Math.max(1, Math.round(1 * zoom));
}

function snapCenter(offset: number, isOrigin: boolean, strokeW: number): number {
  if (isOrigin) return strokeW / 2;
  return strokeW % 2 === 1 ? offset - 0.5 : offset;
}

function getDashArray(style: SBorderStyle, strokeW: number, zoom: number): string | undefined {
  const z = Math.max(0.5, zoom);
  switch (style) {
    case 'hair': {
      const d = Math.max(1, Math.round(1 * z));
      return `${d} ${d}`;
    }
    case 'dotted':
      return `${Math.max(1, strokeW)} ${Math.max(1, Math.round(2 * z))}`;
    case 'dashed': {
      const dash = Math.max(2, Math.round((strokeW >= 2 ? 6 : 4) * z));
      const gap = Math.max(1, Math.round(2 * z));
      return `${dash} ${gap}`;
    }
    case 'dashDot': {
      const dash = Math.max(3, Math.round(6 * z));
      const gap = Math.max(1, Math.round(2 * z));
      const dot = Math.max(1, strokeW);
      return `${dash} ${gap} ${dot} ${gap}`;
    }
    case 'dashDotDot': {
      const dash = Math.max(3, Math.round(6 * z));
      const gap = Math.max(1, Math.round(2 * z));
      const dot = Math.max(1, strokeW);
      return `${dash} ${gap} ${dot} ${gap} ${dot} ${gap}`;
    }
    case 'slantDashDot': {
      const dash = Math.max(3, Math.round(5 * z));
      const gap = Math.max(1, Math.round(2 * z));
      const dot = Math.max(1, Math.round(2 * z));
      return `${dash} ${gap} ${dot} ${gap}`;
    }
    default:
      return undefined;
  }
}

function isSolidSingleStyle(style: SBorderStyle): boolean {
  return style === 'thin' || style === 'medium' || style === 'thick';
}

function sideSignature(side: SCellBorderSide): string {
  const weight = getBorderSideWeight(side);
  const color = (side.color ?? '#000000').toUpperCase();
  return `${side.style}:${weight}:${color}`;
}

function getMergeAt(lookup: MergeLookup, row: number, col: number): SMergedRange | undefined {
  const k = cellKey(row, col);
  return lookup.origins.get(k) ?? lookup.coveredToOrigin.get(k);
}

function isOnMergePerimeter(m: SMergedRange, row: number, col: number, side: BorderSideName): boolean {
  switch (side) {
    case 'top':
      return row === m.startRow;
    case 'bottom':
      return row === m.endRow;
    case 'left':
      return col === m.startCol;
    case 'right':
      return col === m.endCol;
  }
}

interface BorderRun {
  side: SCellBorderSide;
  sig: string;
  startPx: number;
  endPx: number;
}

/**
 * Computes deduplicated, priority-resolved, run-coalesced SVG border lines
 * for a rectangular range of cells in a sheet quadrant.
 */
export function computeQuadrantBorderLayout(
  params: ComputeQuadrantBorderLayoutParams,
): QuadrantBorderLayout {
  const {
    worksheet,
    styles,
    rowOffsets,
    colOffsets,
    rowCount,
    colCount,
    zoom,
  } = params;

  const coveredRightEdges = new Set<string>();
  const coveredBottomEdges = new Set<string>();
  const lines: BorderRenderLine[] = [];

  const startRow = Math.max(0, Math.floor(params.startRow));
  const endRow = Math.min(rowCount - 1, Math.floor(params.endRow));
  const startCol = Math.max(0, Math.floor(params.startCol));
  const endCol = Math.min(colCount - 1, Math.floor(params.endCol));

  if (startRow > endRow || startCol > endCol || rowCount <= 0 || colCount <= 0) {
    return {
      svgBox: { top: 0, left: 0, width: 0, height: 0 },
      lines,
      coveredRightEdges,
      coveredBottomEdges,
      startRow,
      endRow,
      startCol,
      endCol,
    };
  }

  const mergeLookup = params.mergeLookup ?? buildMergeLookup(worksheet.merges);

  const isRowVisible = (r: number) => r >= 0 && r < rowCount && rowOffsets[r + 1] - rowOffsets[r] > 0;
  const isColVisible = (c: number) => c >= 0 && c < colCount && colOffsets[c + 1] - colOffsets[c] > 0;

  const visRows: number[] = [];
  for (let r = startRow; r <= endRow; r += 1) {
    if (isRowVisible(r)) visRows.push(r);
  }
  const visCols: number[] = [];
  for (let c = startCol; c <= endCol; c += 1) {
    if (isColVisible(c)) visCols.push(c);
  }

  if (visRows.length === 0 || visCols.length === 0) {
    return {
      svgBox: { top: 0, left: 0, width: 0, height: 0 },
      lines,
      coveredRightEdges,
      coveredBottomEdges,
      startRow,
      endRow,
      startCol,
      endCol,
    };
  }

  const floorRow = Math.max(0, Math.floor(params.minRow ?? 0));
  const floorCol = Math.max(0, Math.floor(params.minCol ?? 0));

  const prevVisibleRow = (r: number): number => {
    for (let i = r - 1; i >= floorRow; i -= 1) {
      if (isRowVisible(i)) return i;
    }
    return -1;
  };
  const nextVisibleRow = (r: number): number => {
    for (let i = r + 1; i < rowCount; i += 1) {
      if (isRowVisible(i)) return i;
    }
    return -1;
  };
  const prevVisibleCol = (c: number): number => {
    for (let i = c - 1; i >= floorCol; i -= 1) {
      if (isColVisible(i)) return i;
    }
    return -1;
  };
  const nextVisibleCol = (c: number): number => {
    for (let i = c + 1; i < colCount; i += 1) {
      if (isColVisible(i)) return i;
    }
    return -1;
  };

  const getCellBorderSide = (
    row: number,
    col: number,
    sideName: BorderSideName,
  ): SCellBorderSide | undefined => {
    if (row < 0 || row >= rowCount || col < 0 || col >= colCount) return undefined;
    const k = cellKey(row, col);

    // 1. Own explicit cell style
    const ownStyleId = worksheet.cells[k]?.styleId;
    const ownCellSide = ownStyleId ? styles[ownStyleId]?.borders?.[sideName] : undefined;
    if (ownCellSide) return ownCellSide;

    // 2. Merge anchor explicit cell style (when this covered cell lies on the merge perimeter)
    const coveredMerge = mergeLookup.coveredToOrigin.get(k);
    const onPerimeter =
      coveredMerge !== undefined && isOnMergePerimeter(coveredMerge, row, col, sideName);
    if (onPerimeter && coveredMerge) {
      const anchorKey = cellKey(coveredMerge.startRow, coveredMerge.startCol);
      const anchorOwnStyleId = worksheet.cells[anchorKey]?.styleId;
      const anchorOwnSide = anchorOwnStyleId
        ? styles[anchorOwnStyleId]?.borders?.[sideName]
        : undefined;
      if (anchorOwnSide) return anchorOwnSide;
    }

    // 3. Own row / column default styles
    const rowStyleId = worksheet.rowMeta[row]?.styleId;
    const rowSide = rowStyleId ? styles[rowStyleId]?.borders?.[sideName] : undefined;
    if (rowSide) return rowSide;

    const colStyleId = worksheet.colMeta[col]?.styleId;
    const colSide = colStyleId ? styles[colStyleId]?.borders?.[sideName] : undefined;
    if (colSide) return colSide;

    // 4. Merge anchor row / column default styles
    if (onPerimeter && coveredMerge) {
      const anchorRowStyleId = worksheet.rowMeta[coveredMerge.startRow]?.styleId;
      const anchorRowSide = anchorRowStyleId
        ? styles[anchorRowStyleId]?.borders?.[sideName]
        : undefined;
      if (anchorRowSide) return anchorRowSide;

      const anchorColStyleId = worksheet.colMeta[coveredMerge.startCol]?.styleId;
      const anchorColSide = anchorColStyleId
        ? styles[anchorColStyleId]?.borders?.[sideName]
        : undefined;
      if (anchorColSide) return anchorColSide;
    }

    return undefined;
  };

  const emitRun = (
    orientation: 'h' | 'v',
    crossOffset: number,
    isOrigin: boolean,
    run: BorderRun,
    clampEnd = false,
  ) => {
    const { side, startPx, endPx } = run;
    const weight = getBorderSideWeight(side);
    const stroke = side.color ?? '#000000';
    const priority = getBorderSidePriority(side);
    const s0 = startPx === 0 ? 0 : startPx - 1;

    if (side.style === 'double') {
      const lineW =
        weight === 'thick' ? Math.max(1, Math.round(2 * zoom)) : Math.max(1, Math.round(1 * zoom));
      const gapW =
        weight === 'medium' ? Math.max(1, Math.round(2 * zoom)) : Math.max(1, Math.round(1 * zoom));
      let c1: number;
      let c2: number;
      if (clampEnd) {
        c2 = crossOffset - lineW / 2;
        c1 = c2 - gapW - lineW;
      } else if (isOrigin) {
        c1 = lineW / 2;
        c2 = lineW + gapW + lineW / 2;
      } else {
        const gapCenter = gapW % 2 === 1 ? crossOffset - 0.5 : crossOffset;
        c1 = gapCenter - (gapW + lineW) / 2;
        c2 = gapCenter + (gapW + lineW) / 2;
      }
      if (orientation === 'h') {
        lines.push(
          { x1: s0, y1: c1, x2: endPx, y2: c1, stroke, strokeWidth: lineW, strokeLinecap: 'butt', priority },
          { x1: s0, y1: c2, x2: endPx, y2: c2, stroke, strokeWidth: lineW, strokeLinecap: 'butt', priority },
        );
      } else {
        lines.push(
          { x1: c1, y1: s0, x2: c1, y2: endPx, stroke, strokeWidth: lineW, strokeLinecap: 'butt', priority },
          { x1: c2, y1: s0, x2: c2, y2: endPx, stroke, strokeWidth: lineW, strokeLinecap: 'butt', priority },
        );
      }
      return;
    }

    const strokeW = getStrokeWidth(weight, zoom);
    const center = clampEnd ? crossOffset - strokeW / 2 : snapCenter(crossOffset, isOrigin, strokeW);

    if (isSolidSingleStyle(side.style)) {
      let spanStart: number;
      let spanEnd: number;
      if (strokeW === 1) {
        spanStart = s0;
        spanEnd = endPx;
      } else if (strokeW === 2) {
        spanStart = s0;
        spanEnd = endPx + 1;
      } else {
        spanStart = startPx === 0 ? 0 : startPx - Math.floor((strokeW + 1) / 2);
        spanEnd = endPx + Math.floor(strokeW / 2);
      }
      if (orientation === 'h') {
        lines.push({
          x1: spanStart,
          y1: center,
          x2: spanEnd,
          y2: center,
          stroke,
          strokeWidth: strokeW,
          strokeLinecap: 'butt',
          priority,
        });
      } else {
        lines.push({
          x1: center,
          y1: spanStart,
          x2: center,
          y2: spanEnd,
          stroke,
          strokeWidth: strokeW,
          strokeLinecap: 'butt',
          priority,
        });
      }
      return;
    }

    // Patterned single-line styles (hair, dotted, dashed, dashDot, dashDotDot, slantDashDot)
    const dasharray = getDashArray(side.style, strokeW, zoom);
    const opacity = side.style === 'hair' ? 0.75 : undefined;
    if (orientation === 'h') {
      lines.push({
        x1: s0,
        y1: center,
        x2: endPx,
        y2: center,
        stroke,
        strokeWidth: strokeW,
        strokeDasharray: dasharray,
        strokeLinecap: 'butt',
        opacity,
        priority,
      });
    } else {
      lines.push({
        x1: center,
        y1: s0,
        x2: center,
        y2: endPx,
        stroke,
        strokeWidth: strokeW,
        strokeDasharray: dasharray,
        strokeLinecap: 'butt',
        opacity,
        priority,
      });
    }
  };

  const processHorizontalBoundary = (
    aboveRow: number,
    belowRow: number,
    yOffset: number,
    clampEnd = false,
  ) => {
    const isOrigin = yOffset === 0;
    let activeRun: BorderRun | null = null;

    for (const c of visCols) {
      let side: SCellBorderSide | undefined;
      if (aboveRow >= 0 && belowRow >= 0) {
        const mAbove = getMergeAt(mergeLookup, aboveRow, c);
        const mBelow = getMergeAt(mergeLookup, belowRow, c);
        if (mAbove && mBelow && mAbove === mBelow) {
          side = undefined;
        } else {
          side = resolveSharedBorderSide(
            getCellBorderSide(aboveRow, c, 'bottom'),
            getCellBorderSide(belowRow, c, 'top'),
          );
        }
      } else if (aboveRow >= 0) {
        side = getCellBorderSide(aboveRow, c, 'bottom');
      } else if (belowRow >= 0) {
        side = getCellBorderSide(belowRow, c, 'top');
      }

      if (!side) {
        if (activeRun) {
          emitRun('h', yOffset, isOrigin, activeRun, clampEnd);
          activeRun = null;
        }
        continue;
      }

      if (aboveRow >= 0) {
        coveredBottomEdges.add(cellKey(aboveRow, c));
      }

      const segStart = colOffsets[c];
      const segEnd = colOffsets[c + 1];
      const sig = sideSignature(side);

      if (activeRun && activeRun.sig === sig && activeRun.endPx === segStart) {
        activeRun.endPx = segEnd;
      } else {
        if (activeRun) emitRun('h', yOffset, isOrigin, activeRun, clampEnd);
        activeRun = { side, sig, startPx: segStart, endPx: segEnd };
      }
    }

    if (activeRun) {
      emitRun('h', yOffset, isOrigin, activeRun, clampEnd);
    }
  };

  const processVerticalBoundary = (
    leftCol: number,
    rightCol: number,
    xOffset: number,
    clampEnd = false,
  ) => {
    const isOrigin = xOffset === 0;
    let activeRun: BorderRun | null = null;

    for (const r of visRows) {
      let side: SCellBorderSide | undefined;
      if (leftCol >= 0 && rightCol >= 0) {
        const mLeft = getMergeAt(mergeLookup, r, leftCol);
        const mRight = getMergeAt(mergeLookup, r, rightCol);
        if (mLeft && mRight && mLeft === mRight) {
          side = undefined;
        } else {
          side = resolveSharedBorderSide(
            getCellBorderSide(r, leftCol, 'right'),
            getCellBorderSide(r, rightCol, 'left'),
          );
        }
      } else if (leftCol >= 0) {
        side = getCellBorderSide(r, leftCol, 'right');
      } else if (rightCol >= 0) {
        side = getCellBorderSide(r, rightCol, 'left');
      }

      if (!side) {
        if (activeRun) {
          emitRun('v', xOffset, isOrigin, activeRun, clampEnd);
          activeRun = null;
        }
        continue;
      }

      if (leftCol >= 0) {
        coveredRightEdges.add(cellKey(r, leftCol));
      }

      const segStart = rowOffsets[r];
      const segEnd = rowOffsets[r + 1];
      const sig = sideSignature(side);

      if (activeRun && activeRun.sig === sig && activeRun.endPx === segStart) {
        activeRun.endPx = segEnd;
      } else {
        if (activeRun) emitRun('v', xOffset, isOrigin, activeRun, clampEnd);
        activeRun = { side, sig, startPx: segStart, endPx: segEnd };
      }
    }

    if (activeRun) {
      emitRun('v', xOffset, isOrigin, activeRun, clampEnd);
    }
  };

  // Horizontal boundaries: top edge of first visible row, then bottom edge of each visible row.
  const lastVisRow = visRows[visRows.length - 1];
  processHorizontalBoundary(prevVisibleRow(visRows[0]), visRows[0], rowOffsets[visRows[0]]);
  for (const r of visRows) {
    processHorizontalBoundary(
      r,
      nextVisibleRow(r),
      rowOffsets[r + 1],
      r === lastVisRow && Boolean(params.clampEndRow),
    );
  }

  // Vertical boundaries: left edge of first visible col, then right edge of each visible col.
  const lastVisCol = visCols[visCols.length - 1];
  processVerticalBoundary(prevVisibleCol(visCols[0]), visCols[0], colOffsets[visCols[0]]);
  for (const c of visCols) {
    processVerticalBoundary(
      c,
      nextVisibleCol(c),
      colOffsets[c + 1],
      c === lastVisCol && Boolean(params.clampEndCol),
    );
  }

  // Sort ascending by priority so higher-priority borders paint on top.
  lines.sort((a, b) => a.priority - b.priority);

  const pad = Math.max(4, Math.ceil(4 * zoom));
  const rawLeft = colOffsets[visCols[0]];
  const rawTop = rowOffsets[visRows[0]];
  const rawRight = colOffsets[visCols[visCols.length - 1] + 1];
  const rawBottom = rowOffsets[visRows[visRows.length - 1] + 1];

  const boxLeft = Math.max(0, rawLeft - pad);
  const boxTop = Math.max(0, rawTop - pad);
  const boxRight = rawRight + pad;
  const boxBottom = rawBottom + pad;

  return {
    svgBox: {
      top: boxTop,
      left: boxLeft,
      width: Math.max(0, boxRight - boxLeft),
      height: Math.max(0, boxBottom - boxTop),
    },
    lines,
    coveredRightEdges,
    coveredBottomEdges,
    startRow,
    endRow,
    startCol,
    endCol,
  };
}
