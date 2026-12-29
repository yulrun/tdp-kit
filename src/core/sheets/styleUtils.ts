/**
 * Pure TypeScript style merging, number format presets, border presets,
 * merge/unmerge helpers, AutoSum detection, and Freeze Panes target resolution.
 * Zero React / DOM dependencies.
 */

import type {
  SBorderLineStyle,
  SBorderWeight,
  SCell,
  SCellAlignment,
  SCellBorders,
  SCellBorderSide,
  SCellFill,
  SCellFont,
  SCellRef,
  SCellStyle,
  SMergedRange,
  SRangeRef,
  SWorksheet,
} from '../../types/sheets';
import { cellKey, colToLetter, normalizeRange } from './cellAddress';
import { DEFAULT_CELL_STYLE } from './workbookFactory';

export interface NumberFormatPreset {
  id: string;
  label: string;
  numFmt: string;
  numFmtId?: number;
  example: string;
}

export const NUMBER_FORMAT_PRESETS: readonly NumberFormatPreset[] = [
  { id: 'general', label: 'General', numFmt: 'General', numFmtId: 0, example: '1234.5' },
  { id: 'number', label: 'Number', numFmt: '#,##0.00', numFmtId: 4, example: '1,234.50' },
  { id: 'currency', label: 'Currency', numFmt: '$#,##0.00', example: '$1,234.50' },
  {
    id: 'accounting',
    label: 'Accounting',
    numFmt: '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)',
    example: '$ 1,234.50',
  },
  { id: 'shortDate', label: 'Short Date', numFmt: 'mm/dd/yyyy', numFmtId: 14, example: '12/29/2026' },
  { id: 'longDate', label: 'Long Date', numFmt: 'mmmm d, yyyy', example: 'December 29, 2026' },
  { id: 'time', label: 'Time', numFmt: 'h:mm:ss AM/PM', numFmtId: 19, example: '2:30:00 PM' },
  { id: 'percentage', label: 'Percentage', numFmt: '0.00%', numFmtId: 10, example: '25.00%' },
  { id: 'fraction', label: 'Fraction', numFmt: '# ?/?', numFmtId: 12, example: '1/4' },
  { id: 'scientific', label: 'Scientific', numFmt: '0.00E+00', numFmtId: 11, example: '1.23E+03' },
  { id: 'text', label: 'Text', numFmt: '@', numFmtId: 49, example: '00123' },
];

export const FONT_FAMILY_OPTIONS: readonly string[] = [
  'Calibri',
  'Arial',
  'Segoe UI',
  'Helvetica',
  'Verdana',
  'Tahoma',
  'Georgia',
  'Times New Roman',
  'Courier New',
  'Consolas',
];

export const FONT_SIZE_OPTIONS: readonly number[] = [
  8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 28, 36, 48, 72,
];

export interface SStylePatch {
  numFmt?: string | null;
  numFmtId?: number | null;
  font?: Partial<{ [K in keyof SCellFont]: SCellFont[K] | null }>;
  fill?: SCellFill | null;
  borders?: Partial<{ [K in keyof SCellBorders]: SCellBorderSide | null }> | null;
  alignment?: Partial<{ [K in keyof SCellAlignment]: SCellAlignment[K] | null }>;
}

/**
 * Merges a partial style patch onto an existing cell style (or default),
 * stripping null/undefined properties so style deduplication produces canonical keys.
 */
export function mergeCellStyle(
  base: SCellStyle | undefined,
  patch: SStylePatch,
): Omit<SCellStyle, 'id'> {
  const src = base ?? DEFAULT_CELL_STYLE;
  const out: Omit<SCellStyle, 'id'> = {
    numFmt: src.numFmt ?? 'General',
    numFmtId: src.numFmtId ?? 0,
  };

  if (patch.numFmt === null) {
    out.numFmt = 'General';
    out.numFmtId = 0;
  } else if (patch.numFmt !== undefined) {
    out.numFmt = patch.numFmt;
    out.numFmtId = patch.numFmtId === null ? undefined : patch.numFmtId ?? undefined;
  } else if (patch.numFmtId !== undefined) {
    out.numFmtId = patch.numFmtId === null ? undefined : patch.numFmtId;
  }

  // Font
  const nextFont: SCellFont = src.font ? { ...src.font } : {};
  if (patch.font) {
    for (const [k, v] of Object.entries(patch.font) as Array<[keyof SCellFont, SCellFont[keyof SCellFont] | null | undefined]>) {
      if (v === null || v === undefined || v === false) {
        delete nextFont[k];
      } else {
        (nextFont as Record<string, unknown>)[k] = v;
      }
    }
  }
  if (Object.keys(nextFont).length > 0) {
    out.font = nextFont;
  }

  // Fill
  if (patch.fill === null) {
    delete out.fill;
  } else if (patch.fill !== undefined) {
    if (patch.fill.pattern === 'none' || !patch.fill.color) {
      delete out.fill;
    } else {
      out.fill = { pattern: patch.fill.pattern ?? 'solid', color: patch.fill.color };
    }
  } else if (src.fill && src.fill.pattern !== 'none' && src.fill.color) {
    out.fill = { ...src.fill };
  }

  // Borders
  if (patch.borders === null) {
    delete out.borders;
  } else {
    const nextBorders: SCellBorders = src.borders
      ? {
          top: src.borders.top ? { ...src.borders.top } : undefined,
          right: src.borders.right ? { ...src.borders.right } : undefined,
          bottom: src.borders.bottom ? { ...src.borders.bottom } : undefined,
          left: src.borders.left ? { ...src.borders.left } : undefined,
        }
      : {};
    if (patch.borders) {
      for (const side of ['top', 'right', 'bottom', 'left'] as const) {
        const val = patch.borders[side];
        if (val === null) delete nextBorders[side];
        else if (val !== undefined) nextBorders[side] = { ...val };
      }
    }
    const cleanBorders: SCellBorders = {};
    if (nextBorders.top) cleanBorders.top = nextBorders.top;
    if (nextBorders.right) cleanBorders.right = nextBorders.right;
    if (nextBorders.bottom) cleanBorders.bottom = nextBorders.bottom;
    if (nextBorders.left) cleanBorders.left = nextBorders.left;
    if (Object.keys(cleanBorders).length > 0) {
      out.borders = cleanBorders;
    }
  }

  // Alignment
  const nextAlign: SCellAlignment = src.alignment ? { ...src.alignment } : {};
  if (patch.alignment) {
    for (const [k, v] of Object.entries(patch.alignment) as Array<
      [keyof SCellAlignment, SCellAlignment[keyof SCellAlignment] | null | undefined]
    >) {
      if (v === null || v === undefined || v === false || (k === 'indent' && v === 0) || (k === 'textRotation' && v === 0)) {
        delete nextAlign[k];
      } else {
        (nextAlign as Record<string, unknown>)[k] = v;
      }
    }
  }
  if (Object.keys(nextAlign).length > 0) {
    out.alignment = nextAlign;
  }

  return out;
}

/**
 * Increments or decrements decimal places on an Excel number format string.
 * Clamped to `[0, 10]`.
 */
export function adjustNumberFormatDecimals(
  currentNumFmt: string | undefined,
  delta: 1 | -1,
): string {
  const raw = (currentNumFmt ?? 'General').trim();
  if (!raw || raw.toLowerCase() === 'general' || raw === '@') {
    return delta > 0 ? '0.0' : '0';
  }

  // Update the first numeric section before any ';' separator
  const sections = raw.split(';');
  const first = sections[0];
  const updated = sections.map((sec) => adjustSingleFormatSectionDecimals(sec, delta));
  if (updated[0] === first) {
    // Fallback for exotic formats without explicit 0/# placeholder
    return delta > 0 ? '0.00' : '0';
  }
  return updated.join(';');
}

function adjustSingleFormatSectionDecimals(section: string, delta: 1 | -1): string {
  // Find the primary numeric core outside quoted literals
  const match = section.match(/([#0,]+)(?:\.(0+))?/);
  if (!match || match.index === undefined) return section;
  const intPart = match[1];
  const decPart = match[2] ?? '';
  const nextDecimals = Math.max(0, Math.min(10, decPart.length + delta));
  const replacement = nextDecimals > 0 ? `${intPart}.${'0'.repeat(nextDecimals)}` : intPart;
  return section.slice(0, match.index) + replacement + section.slice(match.index + match[0].length);
}

export type BorderPreset =
  | 'all'
  | 'outside'
  | 'thickOutside'
  | 'inside'
  | 'bottom'
  | 'top'
  | 'left'
  | 'right'
  | 'topAndBottom'
  | 'none';

export interface BorderApplyOptions {
  color?: string;
  lineStyle?: SBorderLineStyle;
  weight?: SBorderWeight;
}

export function resolveBorderSide(
  lineStyle: SBorderLineStyle,
  weight: SBorderWeight,
  color = '#000000',
): SCellBorderSide {
  if (lineStyle === 'solid') {
    return { style: weight, color, weight };
  }
  return { style: lineStyle, color, weight };
}

export function getBorderSideWeight(side: SCellBorderSide): SBorderWeight {
  if (side.weight) return side.weight;
  if (side.style === 'thick') return 'thick';
  if (side.style === 'medium' || side.style === 'slantDashDot') return 'medium';
  return 'thin';
}

export function formatBorderSideCss(side?: SCellBorderSide): string | undefined {
  if (!side) return undefined;
  const color = side.color ?? '#000000';
  if (side.style === 'hair') {
    return `1px dotted ${color}`;
  }
  const weight = getBorderSideWeight(side);
  const cssStyle =
    side.style === 'dashed' ||
    side.style === 'dashDot' ||
    side.style === 'dashDotDot' ||
    side.style === 'slantDashDot'
      ? 'dashed'
      : side.style === 'dotted' || side.style === 'double'
        ? side.style
        : 'solid';
  const px =
    cssStyle === 'double'
      ? weight === 'thick'
        ? 5
        : weight === 'medium'
          ? 4
          : 3
      : weight === 'thick'
        ? 3
        : weight === 'medium'
          ? 2
          : 1;
  return `${px}px ${cssStyle} ${color}`;
}

/**
 * Computes per-cell border updates for a range preset (e.g. All Borders, Thick Outside, Inside, None).
 * Keys are `${row}:${col}`; value `null` clears borders.
 */
export function computeRangeBorderPatches(
  range: SRangeRef,
  preset: BorderPreset,
  colorOrOptions: string | BorderApplyOptions = '#000000',
): Map<string, SCellBorders | null> {
  const norm = normalizeRange(range);
  const patches = new Map<string, SCellBorders | null>();
  const opts: BorderApplyOptions =
    typeof colorOrOptions === 'string' ? { color: colorOrOptions } : colorOrOptions;
  const color = opts.color ?? '#000000';
  const lineStyle = opts.lineStyle ?? 'solid';
  const weight = opts.weight ?? 'thin';
  const side = resolveBorderSide(lineStyle, weight, color);
  const thickSide = resolveBorderSide(lineStyle, weight === 'thick' ? 'thick' : 'medium', color);

  for (let r = norm.startRow; r <= norm.endRow; r += 1) {
    for (let c = norm.startCol; c <= norm.endCol; c += 1) {
      const k = cellKey(r, c);
      if (preset === 'none') {
        patches.set(k, null);
        continue;
      }
      const b: SCellBorders = {};
      switch (preset) {
        case 'all':
          b.top = side;
          b.right = side;
          b.bottom = side;
          b.left = side;
          break;
        case 'outside':
          if (r === norm.startRow) b.top = side;
          if (r === norm.endRow) b.bottom = side;
          if (c === norm.startCol) b.left = side;
          if (c === norm.endCol) b.right = side;
          break;
        case 'thickOutside':
          if (r === norm.startRow) b.top = thickSide;
          if (r === norm.endRow) b.bottom = thickSide;
          if (c === norm.startCol) b.left = thickSide;
          if (c === norm.endCol) b.right = thickSide;
          break;
        case 'inside':
          if (r < norm.endRow) b.bottom = side;
          if (r > norm.startRow) b.top = side;
          if (c < norm.endCol) b.right = side;
          if (c > norm.startCol) b.left = side;
          break;
        case 'top':
          if (r === norm.startRow) b.top = side;
          break;
        case 'bottom':
          if (r === norm.endRow) b.bottom = side;
          break;
        case 'left':
          if (c === norm.startCol) b.left = side;
          break;
        case 'right':
          if (c === norm.endCol) b.right = side;
          break;
        case 'topAndBottom':
          if (r === norm.startRow) b.top = side;
          if (r === norm.endRow) b.bottom = side;
          break;
      }
      if (Object.keys(b).length > 0) {
        patches.set(k, b);
      }
    }
  }
  return patches;
}

function rangesOverlap(a: SRangeRef, b: SRangeRef): boolean {
  return (
    a.startRow <= b.endRow &&
    a.endRow >= b.startRow &&
    a.startCol <= b.endCol &&
    a.endCol >= b.startCol
  );
}

/**
 * Computes updated merges and cell entries when merging a range.
 * Keeps the first non-empty cell's value/formula in the top-left anchor cell and clears others.
 */
export function computeMergeRangeUpdate(
  ws: SWorksheet,
  range: SRangeRef,
): { merges: SMergedRange[]; cellEntries: Array<{ row: number; col: number; cell: SCell | undefined }> } | null {
  const norm = normalizeRange(range);
  if (norm.startRow === norm.endRow && norm.startCol === norm.endCol) {
    return null;
  }

  // Remove any overlapping merges first
  const remainingMerges = ws.merges.filter((m) => !rangesOverlap(m, norm));
  remainingMerges.push({
    startRow: norm.startRow,
    startCol: norm.startCol,
    endRow: norm.endRow,
    endCol: norm.endCol,
  });

  const anchorKey = cellKey(norm.startRow, norm.startCol);
  const anchorCell = ws.cells[anchorKey];
  let keptCell: SCell | undefined =
    anchorCell && (anchorCell.type !== 'empty' || anchorCell.formula !== undefined)
      ? { ...anchorCell }
      : undefined;

  const cellEntries: Array<{ row: number; col: number; cell: SCell | undefined }> = [];

  for (let r = norm.startRow; r <= norm.endRow; r += 1) {
    for (let c = norm.startCol; c <= norm.endCol; c += 1) {
      if (r === norm.startRow && c === norm.startCol) continue;
      const k = cellKey(r, c);
      const cell = ws.cells[k];
      if (!cell) continue;
      if (!keptCell && (cell.type !== 'empty' || cell.formula !== undefined)) {
        keptCell = {
          ...cell,
          styleId: anchorCell?.styleId ?? cell.styleId,
        };
      }
      if (cell.type !== 'empty' || cell.formula !== undefined) {
        cellEntries.push({
          row: r,
          col: c,
          cell: cell.styleId
            ? { value: null, type: 'empty', styleId: cell.styleId }
            : undefined,
        });
      }
    }
  }

  if (keptCell) {
    cellEntries.unshift({ row: norm.startRow, col: norm.startCol, cell: keptCell });
  }

  return { merges: remainingMerges, cellEntries };
}

/**
 * Removes all merges overlapping `range`.
 */
export function computeUnmergeRangeUpdate(ws: SWorksheet, range: SRangeRef): SMergedRange[] {
  const norm = normalizeRange(range);
  return ws.merges.filter((m) => !rangesOverlap(m, norm)).map((m) => ({ ...m }));
}

/**
 * Detects a contiguous numeric range directly above or left of `activeCell` for AutoSum.
 */
export function detectAutoSumRange(ws: SWorksheet, activeCell: SCellRef): SRangeRef | null {
  const isNumericOrFormulaNum = (r: number, c: number): boolean => {
    const cell = ws.cells[cellKey(r, c)];
    if (!cell) return false;
    return cell.type === 'number';
  };

  // Scan directly above
  let upStart = -1;
  let upEnd = -1;
  let r = activeCell.row - 1;
  // Allow skipping at most 1 blank row immediately above
  if (r >= 0 && !isNumericOrFormulaNum(r, activeCell.col)) {
    r -= 1;
  }
  while (r >= 0 && isNumericOrFormulaNum(r, activeCell.col)) {
    if (upEnd < 0) upEnd = r;
    upStart = r;
    r -= 1;
  }
  if (upStart >= 0 && upEnd >= upStart) {
    return { startRow: upStart, startCol: activeCell.col, endRow: upEnd, endCol: activeCell.col };
  }

  // Fallback: scan directly left
  let leftStart = -1;
  let leftEnd = -1;
  let c = activeCell.col - 1;
  if (c >= 0 && !isNumericOrFormulaNum(activeCell.row, c)) {
    c -= 1;
  }
  while (c >= 0 && isNumericOrFormulaNum(activeCell.row, c)) {
    if (leftEnd < 0) leftEnd = c;
    leftStart = c;
    c -= 1;
  }
  if (leftStart >= 0 && leftEnd >= leftStart) {
    return { startRow: activeCell.row, startCol: leftStart, endRow: activeCell.row, endCol: leftEnd };
  }

  return null;
}

export interface FreezePanesTarget {
  frozenRows: number;
  frozenCols: number;
  description: string;
}

function formatAxisSummary(frozenRows: number, frozenCols: number): string {
  const parts: string[] = [];
  if (frozenRows === 1) {
    parts.push('row 1');
  } else if (frozenRows > 1) {
    parts.push(`rows 1–${frozenRows}`);
  }
  if (frozenCols === 1) {
    parts.push('column A');
  } else if (frozenCols > 1) {
    parts.push(`columns A–${colToLetter(frozenCols - 1)}`);
  }
  return parts.length > 0 ? `Keep ${parts.join(' and ')} visible` : 'Unfreeze all panes';
}

/**
 * Resolves the target frozen rows/columns for the Excel "Freeze Panes" command:
 * - Full-row selection (not full sheet): freeze above the selected row (or row 1 if row 1 selected).
 * - Full-col selection (not full sheet): freeze left of the selected column (or col A if col A selected).
 * - Default A1 (0, 0): freeze Row 1 and Column A (1, 1) so the button never acts as a silent no-op.
 * - Any other cell (r, c): freeze rows above (r) and columns left (c) of the active cell.
 */
export function resolveFreezePanesTarget(
  activeCell: SCellRef,
  selection: SRangeRef,
  rowCount: number,
  colCount: number,
): FreezePanesTarget {
  const norm = normalizeRange(selection);
  const safeRowCount = Math.max(1, rowCount);
  const safeColCount = Math.max(1, colCount);

  const isFullRowSel = norm.startCol === 0 && norm.endCol >= safeColCount - 1;
  const isFullColSel = norm.startRow === 0 && norm.endRow >= safeRowCount - 1;

  let frozenRows = 0;
  let frozenCols = 0;

  if (isFullRowSel && !isFullColSel) {
    frozenRows = norm.startRow > 0 ? norm.startRow : 1;
    frozenCols = 0;
  } else if (isFullColSel && !isFullRowSel) {
    frozenRows = 0;
    frozenCols = norm.startCol > 0 ? norm.startCol : 1;
  } else if (activeCell.row === 0 && activeCell.col === 0) {
    frozenRows = 1;
    frozenCols = 1;
  } else {
    frozenRows = Math.max(0, Math.floor(activeCell.row));
    frozenCols = Math.max(0, Math.floor(activeCell.col));
  }

  return {
    frozenRows,
    frozenCols,
    description: formatAxisSummary(frozenRows, frozenCols),
  };
}
