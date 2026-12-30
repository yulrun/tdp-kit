/**
 * Pure spreadsheet factory, style deduplication, bounds, and input parsing helpers.
 * Zero React / DOM dependencies.
 */

import type {
  SCell,
  SCellErrorCode,
  SCellStyle,
  SDrawingShape,
  SWorkbook,
  SWorksheet,
  WorkbookSourceFormat,
} from '../../types/sheets';
import { parseCellKey } from './cellAddress';
import { formatExcelNumber } from './numberFormat';

export const DEFAULT_STYLE_ID = 's0';

export const DEFAULT_CELL_STYLE: SCellStyle = {
  id: DEFAULT_STYLE_ID,
  numFmt: 'General',
  numFmtId: 0,
  font: {
    family: 'Calibri',
    size: 11,
  },
};

export const EXCEL_ERROR_CODES = new Set<SCellErrorCode>([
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

let factoryWorkbookSeq = 1;
let factoryWorksheetSeq = 1;

function nextId(prefix: 'wb' | 'ws'): string {
  return prefix === 'wb' ? `wb-${factoryWorkbookSeq++}` : `ws-${factoryWorksheetSeq++}`;
}

export function getBaseWorkbookTitle(fileName: string): string {
  return fileName.replace(/\.[^.]+$/, '').trim() || fileName;
}

export function cloneDrawingShape(shape: SDrawingShape): SDrawingShape {
  const anchor: SDrawingShape['anchor'] =
    shape.anchor.type === 'twoCell'
      ? {
          ...shape.anchor,
          from: { ...shape.anchor.from },
          to: { ...shape.anchor.to },
        }
      : shape.anchor.type === 'oneCell'
        ? {
            ...shape.anchor,
            from: { ...shape.anchor.from },
          }
        : { ...shape.anchor };

  return {
    ...shape,
    anchor,
    groupSubBox: shape.groupSubBox ? { ...shape.groupSubBox } : undefined,
    adjustValues: shape.adjustValues ? { ...shape.adjustValues } : undefined,
    stroke: shape.stroke
      ? {
          ...shape.stroke,
          headEnd: shape.stroke.headEnd ? { ...shape.stroke.headEnd } : undefined,
          tailEnd: shape.stroke.tailEnd ? { ...shape.stroke.tailEnd } : undefined,
        }
      : undefined,
    fill: shape.fill ? { ...shape.fill } : undefined,
  };
}

export function createEmptyWorksheet(
  id?: string,
  name = 'Sheet1',
  sheetId = 1,
  options?: Partial<SWorksheet>,
): SWorksheet {
  return {
    id: id ?? nextId('ws'),
    name,
    rowCount: options?.rowCount ?? 100,
    colCount: options?.colCount ?? 26,
    showGridlines: options?.showGridlines ?? true,
    showHeadings: options?.showHeadings ?? true,
    frozenRows: options?.frozenRows ?? 0,
    frozenCols: options?.frozenCols ?? 0,
    tabColor: options?.tabColor,
    cells: options?.cells ? { ...options.cells } : {},
    merges: options?.merges ? options.merges.map((m) => ({ ...m })) : [],
    colMeta: options?.colMeta ? { ...options.colMeta } : {},
    rowMeta: options?.rowMeta ? { ...options.rowMeta } : {},
    defaultColWidth: options?.defaultColWidth,
    defaultRowHeight: options?.defaultRowHeight,
    printSetup: options?.printSetup
      ? { ...options.printSetup }
      : {
          orientation: 'portrait',
          paperSize: 1,
          marginLeft: 0.25,
          marginRight: 0.25,
          marginTop: 0.25,
          marginBottom: 0.25,
          fitToWidth: 1,
          fitToHeight: 1,
          horizontalCentered: true,
          verticalCentered: true,
          gridLines: false,
          headings: false,
        },
    conditionalFormats: options?.conditionalFormats
      ? options.conditionalFormats.map((r) => ({
          ...r,
          range: { ...r.range },
          style: { ...r.style },
        }))
      : undefined,
    autoFilter: options?.autoFilter
      ? {
          range: { ...options.autoFilter.range },
          columns: Object.fromEntries(
            Object.entries(options.autoFilter.columns).map(([k, v]) => [
              Number(k),
              {
                ...v,
                allowedValues: v.allowedValues ? [...v.allowedValues] : undefined,
              },
            ]),
          ),
        }
      : undefined,
    drawings: options?.drawings ? options.drawings.map(cloneDrawingShape) : undefined,
    drawingPath: options?.drawingPath,
    drawingRelId: options?.drawingRelId,
    xmlPath: options?.xmlPath,
    sheetId: options?.sheetId ?? sheetId,
    rId: options?.rId,
    hidden: options?.hidden,
  };
}

export function createEmptyWorkbook(
  fileName = 'Book1.xlsx',
  sourceFormat: WorkbookSourceFormat = 'new',
  id?: string,
): SWorkbook {
  const now = new Date().toISOString();
  const ws = createEmptyWorksheet(undefined, 'Sheet1', 1);
  return {
    id: id ?? nextId('wb'),
    metadata: {
      fileName,
      title: getBaseWorkbookTitle(fileName),
      creator: 'TDP Office',
      createdAt: now,
      modifiedAt: now,
      sourceFormat,
      hasMacros: sourceFormat === 'xlsm',
    },
    sheets: [ws],
    activeSheetId: ws.id,
    styles: {
      [DEFAULT_STYLE_ID]: {
        ...DEFAULT_CELL_STYLE,
        font: DEFAULT_CELL_STYLE.font ? { ...DEFAULT_CELL_STYLE.font } : undefined,
      },
    },
    namedRanges: [],
    warnings: [],
    parseWarnings: [],
  };
}

export function cloneCellStyle(style: SCellStyle): SCellStyle {
  return {
    id: style.id,
    numFmt: style.numFmt,
    numFmtId: style.numFmtId,
    font: style.font ? { ...style.font } : undefined,
    fill: style.fill ? { ...style.fill } : undefined,
    borders: style.borders
      ? {
          top: style.borders.top ? { ...style.borders.top } : undefined,
          right: style.borders.right ? { ...style.borders.right } : undefined,
          bottom: style.borders.bottom ? { ...style.borders.bottom } : undefined,
          left: style.borders.left ? { ...style.borders.left } : undefined,
        }
      : undefined,
    alignment: style.alignment ? { ...style.alignment } : undefined,
  };
}

export function cloneWorksheet(ws: SWorksheet): SWorksheet {
  const cells: Record<string, SCell> = {};
  for (const [k, cell] of Object.entries(ws.cells)) {
    cells[k] = { ...cell };
  }
  const colMeta: SWorksheet['colMeta'] = {};
  for (const [k, meta] of Object.entries(ws.colMeta)) {
    colMeta[Number(k)] = { ...meta };
  }
  const rowMeta: SWorksheet['rowMeta'] = {};
  for (const [k, meta] of Object.entries(ws.rowMeta)) {
    rowMeta[Number(k)] = { ...meta };
  }
  return {
    ...ws,
    cells,
    merges: ws.merges.map((m) => ({ ...m })),
    colMeta,
    rowMeta,
    printSetup: ws.printSetup ? { ...ws.printSetup } : undefined,
    conditionalFormats: ws.conditionalFormats
      ? ws.conditionalFormats.map((r) => ({
          ...r,
          range: { ...r.range },
          style: { ...r.style },
        }))
      : undefined,
    autoFilter: ws.autoFilter
      ? {
          range: { ...ws.autoFilter.range },
          columns: Object.fromEntries(
            Object.entries(ws.autoFilter.columns).map(([k, v]) => [
              Number(k),
              {
                ...v,
                allowedValues: v.allowedValues ? [...v.allowedValues] : undefined,
              },
            ]),
          ),
        }
      : undefined,
    drawings: ws.drawings ? ws.drawings.map(cloneDrawingShape) : undefined,
    drawingsDirty: ws.drawingsDirty,
    drawingPath: ws.drawingPath,
    drawingRelId: ws.drawingRelId,
  };
}

/** Deep-clones a workbook while safely copying `rawArchiveBytes` if present. */
export function cloneWorkbook(wb: SWorkbook): SWorkbook {
  const styles: Record<string, SCellStyle> = {};
  for (const [id, style] of Object.entries(wb.styles)) {
    styles[id] = cloneCellStyle(style);
  }
  return {
    ...wb,
    metadata: { ...wb.metadata },
    sheets: wb.sheets.map(cloneWorksheet),
    styles,
    namedRanges: wb.namedRanges.map((nr) => ({ ...nr })),
    rawArchiveBytes: wb.rawArchiveBytes ? wb.rawArchiveBytes.slice() : undefined,
    preservedParts: wb.preservedParts ? wb.preservedParts.slice() : undefined,
    warnings: wb.warnings.slice(),
    parseWarnings: wb.parseWarnings ? wb.parseWarnings.map((w) => ({ ...w })) : undefined,
  };
}

/** Produces a canonical string signature for style deduplication (ignoring `id`). */
export function serializeStyleKey(style: Omit<SCellStyle, 'id'>): string {
  const normalized = {
    numFmt: style.numFmt ?? null,
    numFmtId: style.numFmtId ?? null,
    font: style.font
      ? {
          family: style.font.family ?? null,
          size: style.font.size ?? null,
          bold: Boolean(style.font.bold),
          italic: Boolean(style.font.italic),
          underline: Boolean(style.font.underline),
          strike: Boolean(style.font.strike),
          color: style.font.color?.toUpperCase() ?? null,
        }
      : null,
    fill: style.fill
      ? {
          color: style.fill.color?.toUpperCase() ?? null,
          pattern: style.fill.pattern ?? null,
        }
      : null,
    borders: style.borders
      ? {
          top: style.borders.top
            ? `${style.borders.top.style}:${style.borders.top.weight ?? ''}:${style.borders.top.color?.toUpperCase() ?? ''}`
            : null,
          right: style.borders.right
            ? `${style.borders.right.style}:${style.borders.right.weight ?? ''}:${style.borders.right.color?.toUpperCase() ?? ''}`
            : null,
          bottom: style.borders.bottom
            ? `${style.borders.bottom.style}:${style.borders.bottom.weight ?? ''}:${style.borders.bottom.color?.toUpperCase() ?? ''}`
            : null,
          left: style.borders.left
            ? `${style.borders.left.style}:${style.borders.left.weight ?? ''}:${style.borders.left.color?.toUpperCase() ?? ''}`
            : null,
        }
      : null,
    alignment: style.alignment
      ? {
          horizontal: style.alignment.horizontal ?? null,
          vertical: style.alignment.vertical ?? null,
          wrapText: Boolean(style.alignment.wrapText),
          indent: style.alignment.indent ?? 0,
          textRotation: style.alignment.textRotation ?? 0,
        }
      : null,
  };
  return JSON.stringify(normalized);
}

/**
 * Returns an existing matching style ID or creates and registers a new one on `wb.styles`.
 * Mutates `wb.styles` directly — use on a fresh/draft workbook object.
 */
export function getOrCreateStyleId(wb: SWorkbook, styleInput: Omit<SCellStyle, 'id'>): string {
  const targetKey = serializeStyleKey(styleInput);
  for (const [id, existing] of Object.entries(wb.styles)) {
    if (serializeStyleKey(existing) === targetKey) {
      return id;
    }
  }
  let idx = Object.keys(wb.styles).length;
  while (wb.styles[`s${idx}`]) {
    idx += 1;
  }
  const newId = `s${idx}`;
  wb.styles[newId] = {
    ...cloneCellStyle({ ...styleInput, id: newId }),
    id: newId,
  };
  return newId;
}

export interface WorksheetUsedBounds {
  maxRow: number; // -1 if empty
  maxCol: number; // -1 if empty
  cellCount: number;
}

/** Computes the 0-based used bounds and populated cell count of a worksheet. */
export function getWorksheetUsedBounds(ws: SWorksheet): WorksheetUsedBounds {
  let maxRow = -1;
  let maxCol = -1;
  let cellCount = 0;

  for (const [key, cell] of Object.entries(ws.cells)) {
    if (cell.type === 'empty' && !cell.formula && !cell.styleId && !cell.comment && !cell.hyperlink) {
      continue;
    }
    const ref = parseCellKey(key);
    if (!ref) continue;
    if (cell.type !== 'empty' || cell.formula) {
      cellCount += 1;
    }
    if (ref.row > maxRow) maxRow = ref.row;
    if (ref.col > maxCol) maxCol = ref.col;
  }

  for (const merge of ws.merges) {
    if (merge.endRow > maxRow) maxRow = merge.endRow;
    if (merge.endCol > maxCol) maxCol = merge.endCol;
  }

  for (const shape of ws.drawings ?? []) {
    if (shape.anchor.type === 'twoCell') {
      if (shape.anchor.from.row > maxRow) maxRow = shape.anchor.from.row;
      if (shape.anchor.to.row > maxRow) maxRow = shape.anchor.to.row;
      if (shape.anchor.from.col > maxCol) maxCol = shape.anchor.from.col;
      if (shape.anchor.to.col > maxCol) maxCol = shape.anchor.to.col;
    } else if (shape.anchor.type === 'oneCell') {
      if (shape.anchor.from.row > maxRow) maxRow = shape.anchor.from.row;
      if (shape.anchor.from.col > maxCol) maxCol = shape.anchor.from.col;
    }
  }

  return { maxRow, maxCol, cellCount };
}

/** Safely parses a raw string token from CSV/TSV or user input into value + type. */
export function parseLiteralValue(raw: string): { value: SCell['value']; type: SCell['type'] } {
  if (raw === '') {
    return { value: null, type: 'empty' };
  }
  const upper = raw.toUpperCase();
  if (EXCEL_ERROR_CODES.has(upper as SCellErrorCode)) {
    return { value: upper, type: 'error' };
  }
  if (upper === 'TRUE') {
    return { value: true, type: 'boolean' };
  }
  if (upper === 'FALSE') {
    return { value: false, type: 'boolean' };
  }

  const trimmed = raw.trim();
  // Preserve leading-zero numeric codes (e.g. ZIP codes "00123", IDs "0123") as strings
  if (/^-?0\d+$/.test(trimmed)) {
    return { value: raw, type: 'string' };
  }
  // Parse standard finite numbers (no whitespace-only, no hex/octal prefixes)
  if (/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(trimmed)) {
    const num = Number(trimmed);
    if (Number.isFinite(num)) {
      return { value: num, type: 'number' };
    }
  }
  return { value: raw, type: 'string' };
}

/** Parses user input from the Formula Bar or cell editor (supports `=...` formulas). */
export function parseUserCellInput(raw: string, existingStyleId?: string): SCell {
  if (raw === '') {
    return {
      value: null,
      type: 'empty',
      ...(existingStyleId ? { styleId: existingStyleId } : {}),
    };
  }
  if (raw.startsWith('=')) {
    const formulaBody = raw.slice(1).trim();
    return {
      value: null,
      type: 'string',
      formula: formulaBody,
      ...(existingStyleId ? { styleId: existingStyleId } : {}),
    };
  }
  const parsed = parseLiteralValue(raw);
  return {
    value: parsed.value,
    type: parsed.type,
    ...(existingStyleId ? { styleId: existingStyleId } : {}),
  };
}

/** Formats a cell's raw editable string for the Formula Bar. */
export function formatCellInput(cell: SCell | undefined): string {
  if (!cell) return '';
  if (cell.formula !== undefined) return `=${cell.formula}`;
  if (cell.type === 'empty' || cell.value === null) return '';
  if (cell.type === 'boolean') return cell.value ? 'TRUE' : 'FALSE';
  return String(cell.value);
}

/** Formats a cell's display value using the Excel custom number/date/currency formatter. */
export function formatCellDisplayValue(
  cell: SCell | undefined,
  style?: SCellStyle,
  options?: { date1904?: boolean },
): string {
  if (!cell) return '';
  if (cell.value === null && cell.type === 'empty' && cell.formula !== undefined) {
    return `=${cell.formula}`;
  }
  return formatExcelNumber(cell.value, cell.type, style?.numFmt, {
    date1904: options?.date1904,
    numFmtId: style?.numFmtId,
  }).text;
}

/** Ensures a unique worksheet name inside a workbook (case-insensitive check). */
export function getNextWorksheetName(sheets: readonly SWorksheet[]): string {
  const existing = new Set(sheets.map((s) => s.name.toLowerCase()));
  let idx = sheets.length + 1;
  while (existing.has(`sheet${idx}`)) {
    idx += 1;
  }
  return `Sheet${idx}`;
}
