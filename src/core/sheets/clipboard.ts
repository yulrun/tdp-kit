/**
 * Pure TypeScript spreadsheet clipboard serialization/deserialization (TSV + HTML + internal rich payload).
 * Zero React / DOM dependencies.
 */

import type {
  SCell,
  SCellRef,
  SCellStyle,
  SRangeRef,
  SWorkbook,
  SWorksheet,
} from '../../types/sheets';
import { cellKey, normalizeRange, shiftFormulaRefs } from './cellAddress';
import type { CellPatch } from './commandStack';
import { formatCellValueWithStyle } from './numberFormat';
import { cloneCellStyle, getOrCreateStyleId, parseUserCellInput } from './workbookFactory';

export interface SheetClipboardCell {
  rOffset: number;
  cOffset: number;
  cell: SCell;
  style?: SCellStyle;
}

export interface SheetClipboardPayload {
  sourceWorkbookId: string;
  sourceSheetId: string;
  sourceRange: SRangeRef;
  mode: 'copy' | 'cut';
  cells: SheetClipboardCell[];
  tsv: string;
}

function escapeHtml(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function decodeHtmlEntities(raw: string): string {
  return raw
    .replace(/&nbsp;/gi, ' ')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;|&apos;/gi, "'")
    .replace(/&#x([0-9a-f]+);/gi, (_, hex: string) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_, dec: string) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&amp;/gi, '&');
}

function formatTsvField(val: string): string {
  if (/[\t\r\n"]/.test(val)) {
    return `"${val.replace(/"/g, '""')}"`;
  }
  return val;
}

function styleToInlineCss(style: SCellStyle | undefined): string {
  if (!style) return '';
  const parts: string[] = [];
  if (style.font?.bold) parts.push('font-weight:bold');
  if (style.font?.italic) parts.push('font-style:italic');
  const decos: string[] = [];
  if (style.font?.underline) decos.push('underline');
  if (style.font?.strike) decos.push('line-through');
  if (decos.length > 0) parts.push(`text-decoration:${decos.join(' ')}`);
  if (style.font?.color) parts.push(`color:${style.font.color}`);
  if (style.font?.family) parts.push(`font-family:${style.font.family}`);
  if (style.font?.size) parts.push(`font-size:${style.font.size}pt`);
  if (style.fill?.pattern !== 'none' && style.fill?.color) {
    parts.push(`background-color:${style.fill.color}`);
  }
  if (style.alignment?.horizontal) parts.push(`text-align:${style.alignment.horizontal}`);
  if (style.alignment?.vertical) parts.push(`vertical-align:${style.alignment.vertical}`);
  return parts.join(';');
}

/**
 * Serializes a worksheet range into TSV, inline-styled HTML `<table>`, and an internal rich payload.
 */
export function serializeSelectionToClipboard(
  wb: SWorkbook,
  ws: SWorksheet,
  range: SRangeRef,
  mode: 'copy' | 'cut',
): { tsv: string; html: string; payload: SheetClipboardPayload } {
  const norm = normalizeRange(range);
  const cells: SheetClipboardCell[] = [];
  const tsvLines: string[] = [];
  const htmlRows: string[] = [];

  const mergeOrigins = new Map<string, SRangeRef>();
  const mergeCovered = new Set<string>();
  for (const m of ws.merges) {
    if (
      m.startRow >= norm.startRow &&
      m.endRow <= norm.endRow &&
      m.startCol >= norm.startCol &&
      m.endCol <= norm.endCol
    ) {
      mergeOrigins.set(cellKey(m.startRow, m.startCol), m);
      for (let r = m.startRow; r <= m.endRow; r += 1) {
        for (let c = m.startCol; c <= m.endCol; c += 1) {
          if (r === m.startRow && c === m.startCol) continue;
          mergeCovered.add(cellKey(r, c));
        }
      }
    }
  }

  for (let r = norm.startRow; r <= norm.endRow; r += 1) {
    const tsvRow: string[] = [];
    const htmlCells: string[] = [];
    for (let c = norm.startCol; c <= norm.endCol; c += 1) {
      const key = cellKey(r, c);
      const cell = ws.cells[key];
      const style = cell?.styleId ? wb.styles[cell.styleId] : undefined;
      if (cell) {
        cells.push({
          rOffset: r - norm.startRow,
          cOffset: c - norm.startCol,
          cell: { ...cell },
          style: style ? cloneCellStyle(style) : undefined,
        });
      }
      const display = formatCellValueWithStyle(cell, wb.styles, { date1904: wb.date1904 }).text;
      tsvRow.push(formatTsvField(display));

      if (!mergeCovered.has(key)) {
        const m = mergeOrigins.get(key);
        const attrs: string[] = [];
        if (m && m.endCol > m.startCol) attrs.push(`colspan="${m.endCol - m.startCol + 1}"`);
        if (m && m.endRow > m.startRow) attrs.push(`rowspan="${m.endRow - m.startRow + 1}"`);
        const css = styleToInlineCss(style);
        if (css) attrs.push(`style="${escapeHtml(css)}"`);
        const attrStr = attrs.length > 0 ? ` ${attrs.join(' ')}` : '';
        htmlCells.push(`<td${attrStr}>${escapeHtml(display)}</td>`);
      }
    }
    tsvLines.push(tsvRow.join('\t'));
    htmlRows.push(`<tr>${htmlCells.join('')}</tr>`);
  }

  const tsv = tsvLines.join('\n');
  const html = `<table><tbody>${htmlRows.join('')}</tbody></table>`;

  return {
    tsv,
    html,
    payload: {
      sourceWorkbookId: wb.id,
      sourceSheetId: ws.id,
      sourceRange: norm,
      mode,
      cells,
      tsv,
    },
  };
}

/**
 * RFC-style TSV parser handling `\r\n` / `\n`, tabs, and double-quoted multiline fields.
 */
export function parseClipboardTextToMatrix(text: string): string[][] {
  if (!text) return [];
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let inQuotes = false;
  let i = 0;

  while (i < text.length) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i += 2;
          continue;
        }
        inQuotes = false;
        i += 1;
        continue;
      }
      field += ch;
      i += 1;
      continue;
    }

    if (ch === '"' && field.length === 0) {
      inQuotes = true;
      i += 1;
      continue;
    }
    if (ch === '\t') {
      row.push(field);
      field = '';
      i += 1;
      continue;
    }
    if (ch === '\r') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
      i += text[i + 1] === '\n' ? 2 : 1;
      continue;
    }
    if (ch === '\n') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
      i += 1;
      continue;
    }
    field += ch;
    i += 1;
  }

  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }

  // Strip a single trailing completely empty row produced by a trailing newline
  if (rows.length > 1) {
    const last = rows[rows.length - 1];
    if (last.length === 1 && last[0] === '') {
      rows.pop();
    }
  }

  return rows;
}

/**
 * Pure-TS HTML `<table>` extractor (no DOMParser required). Returns `null` if no table rows exist.
 */
export function parseClipboardHtmlToMatrix(html: string): string[][] | null {
  if (!html || !/<tr[\s>]/i.test(html)) return null;
  const rows: string[][] = [];
  const trRe = /<tr\b[^>]*>([\s\S]*?)<\/tr>/gi;
  const cellRe = /<(td|th)\b([^>]*)>([\s\S]*?)<\/\1>/gi;

  let trMatch: RegExpExecArray | null;
  while ((trMatch = trRe.exec(html)) !== null) {
    const row: string[] = [];
    const trBody = trMatch[1];
    let cellMatch: RegExpExecArray | null;
    cellRe.lastIndex = 0;
    while ((cellMatch = cellRe.exec(trBody)) !== null) {
      const attrs = cellMatch[2];
      const inner = cellMatch[3]
        .replace(/<br\s*\/?>/gi, '\n')
        .replace(/<[^>]+>/g, '');
      const text = decodeHtmlEntities(inner);
      const colspanMatch = /colspan\s*=\s*["']?(\d+)/i.exec(attrs);
      const colspan = colspanMatch ? Math.max(1, Number(colspanMatch[1])) : 1;
      row.push(text);
      for (let k = 1; k < colspan; k += 1) {
        row.push('');
      }
    }
    if (row.length > 0) {
      rows.push(row);
    }
  }

  return rows.length > 0 ? rows : null;
}

export interface InternalPasteResult {
  patches: CellPatch[];
  addedStyles: Record<string, SCellStyle>;
  pastedRange: SRangeRef;
}

/**
 * Builds paste patches from an internal rich clipboard payload, shifting formulas
 * (on copy), tiling when destination is a larger multiple/range, and deduplicating styles.
 */
export function buildPastePatchesFromInternal(
  payload: SheetClipboardPayload,
  destSelection: SRangeRef,
  _targetWs: SWorksheet,
  targetWb: SWorkbook,
): InternalPasteResult {
  const src = normalizeRange(payload.sourceRange);
  const dst = normalizeRange(destSelection);
  const srcH = src.endRow - src.startRow + 1;
  const srcW = src.endCol - src.startCol + 1;
  const dstH = dst.endRow - dst.startRow + 1;
  const dstW = dst.endCol - dst.startCol + 1;

  const tileRows = dstH >= srcH && dstH % srcH === 0 ? dstH / srcH : 1;
  const tileCols = dstW >= srcW && dstW % srcW === 0 ? dstW / srcW : 1;

  const cellMap = new Map<string, SheetClipboardCell>();
  for (const entry of payload.cells) {
    cellMap.set(cellKey(entry.rOffset, entry.cOffset), entry);
  }

  // Work on a shallow copy of styles map to deduplicate without mutating targetWb directly
  const workingStyles: Record<string, SCellStyle> = { ...targetWb.styles };
  const addedStyles: Record<string, SCellStyle> = {};
  const styleProxyWb: SWorkbook = { ...targetWb, styles: workingStyles };
  const patches: CellPatch[] = [];

  const totalRows = srcH * tileRows;
  const totalCols = srcW * tileCols;

  for (let tr = 0; tr < tileRows; tr += 1) {
    for (let tc = 0; tc < tileCols; tc += 1) {
      const baseRow = dst.startRow + tr * srcH;
      const baseCol = dst.startCol + tc * srcW;
      const rowDelta = baseRow - src.startRow;
      const colDelta = baseCol - src.startCol;

      for (let ro = 0; ro < srcH; ro += 1) {
        for (let co = 0; co < srcW; co += 1) {
          const entry = cellMap.get(cellKey(ro, co));
          const targetRow = baseRow + ro;
          const targetCol = baseCol + co;
          if (!entry) {
            patches.push({ row: targetRow, col: targetCol, cell: undefined });
            continue;
          }

          let nextStyleId = entry.cell.styleId;
          if (entry.style) {
            const { id: _ignored, ...styleWithoutId } = entry.style;
            const resolvedId = getOrCreateStyleId(styleProxyWb, styleWithoutId);
            if (!(resolvedId in targetWb.styles)) {
              addedStyles[resolvedId] = cloneCellStyle(workingStyles[resolvedId]);
            }
            nextStyleId = resolvedId;
          }

          const nextCell: SCell = { ...entry.cell };
          delete nextCell.spilledFrom;
          if (nextStyleId) {
            nextCell.styleId = nextStyleId;
          } else {
            delete nextCell.styleId;
          }
          if (nextCell.formula !== undefined && payload.mode === 'copy') {
            nextCell.formula = shiftFormulaRefs(nextCell.formula, rowDelta, colDelta);
          }
          patches.push({ row: targetRow, col: targetCol, cell: nextCell });
        }
      }
    }
  }

  return {
    patches,
    addedStyles,
    pastedRange: {
      startRow: dst.startRow,
      startCol: dst.startCol,
      endRow: dst.startRow + totalRows - 1,
      endCol: dst.startCol + totalCols - 1,
    },
  };
}

/**
 * Builds paste patches from a plain 2D string matrix (from external TSV or HTML paste).
 */
export function buildPastePatchesFromMatrix(
  matrix: string[][],
  destStart: SCellRef,
  targetWs: SWorksheet,
): { patches: CellPatch[]; pastedRange: SRangeRef } {
  const patches: CellPatch[] = [];
  let maxCols = 1;
  for (let r = 0; r < matrix.length; r += 1) {
    const rowVals = matrix[r];
    if (rowVals.length > maxCols) maxCols = rowVals.length;
    for (let c = 0; c < rowVals.length; c += 1) {
      const targetRow = destStart.row + r;
      const targetCol = destStart.col + c;
      const existing = targetWs.cells[cellKey(targetRow, targetCol)];
      const parsed = parseUserCellInput(rowVals[c], existing?.styleId);
      patches.push({ row: targetRow, col: targetCol, cell: parsed });
    }
  }
  return {
    patches,
    pastedRange: {
      startRow: destStart.row,
      startCol: destStart.col,
      endRow: destStart.row + Math.max(0, matrix.length - 1),
      endCol: destStart.col + maxCols - 1,
    },
  };
}
