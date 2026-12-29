/**
 * Pure TypeScript Worksheet Print Tiling, SVG Renderer & Vector PDF Exporter.
 * Compatible with both Browser and Node/Vitest environments.
 */

import { jsPDF } from 'jspdf';
import type {
  SCellStyle,
  SPrintSetup,
  SRangeRef,
  SWorkbook,
  SWorksheet,
} from '../../../../types/sheets';
import { colToLetter } from '../../cellAddress';
import { evaluateWorksheetConditionalFormatting } from '../../conditionalFormatting';
import { computeQuadrantDrawingLayout } from '../../drawingLayout';
import {
  buildAxisLayout,
  buildMergeLookup,
  colWidthUnitsToPx,
  DEFAULT_COL_WIDTH_CHARS,
  DEFAULT_ROW_HEIGHT_PT,
  getMergeContainingCell,
  resolveCellToMergeOrigin,
  rowHeightPtToPx,
} from '../../gridGeometry';
import { formatCellValueWithStyle } from '../../numberFormat';
import { formatBorderSideCss } from '../../styleUtils';
import { getWorksheetUsedBounds } from '../../workbookFactory';

const PRINT_DPI = 96;
const HEADING_COL_WIDTH_PX = 38;
const HEADING_ROW_HEIGHT_PX = 20;

export interface SheetPrintOptions {
  selectionRange?: SRangeRef;
  printScope?: 'allSheets' | 'activeSheet' | 'selection';
}

export interface SheetPaperDimensionsIn {
  width: number;
  height: number;
}

export interface SheetPrintTile {
  pageIndex: number;
  tileRow: number;
  tileCol: number;
  startRow: number;
  endRow: number;
  startCol: number;
  endCol: number;
  contentWidthPx: number;
  contentHeightPx: number;
}

export interface SheetPrintPlan {
  paperWidthIn: number;
  paperHeightIn: number;
  orientation: 'portrait' | 'landscape';
  marginLeftIn: number;
  marginRightIn: number;
  marginTopIn: number;
  marginBottomIn: number;
  printableWidthIn: number;
  printableHeightIn: number;
  scale: number;
  showGridlines: boolean;
  showHeadings: boolean;
  horizontalCentered: boolean;
  verticalCentered: boolean;
  usedRange: SRangeRef;
  rowOffsets: Float64Array;
  colOffsets: Float64Array;
  tiles: SheetPrintTile[];
}

export function getPaperSizeInches(
  paperSize: SPrintSetup['paperSize'] = 1,
  orientation: 'portrait' | 'landscape' = 'portrait',
): SheetPaperDimensionsIn {
  let w = 8.5;
  let h = 11;
  switch (paperSize) {
    case 5: // Legal
      w = 8.5;
      h = 14;
      break;
    case 3: // Tabloid / Ledger
      w = 11;
      h = 17;
      break;
    case 9: // A4
      w = 8.27;
      h = 11.69;
      break;
    case 8: // A3
      w = 11.69;
      h = 16.54;
      break;
    case 1: // Letter
    default:
      w = 8.5;
      h = 11;
      break;
  }
  return orientation === 'landscape' ? { width: h, height: w } : { width: w, height: h };
}

function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function resolvePrintBounds(ws: SWorksheet, options?: SheetPrintOptions): SRangeRef {
  if (options?.printScope === 'selection' && options.selectionRange) {
    const r = options.selectionRange;
    return {
      startRow: Math.max(0, Math.min(r.startRow, r.endRow)),
      startCol: Math.max(0, Math.min(r.startCol, r.endCol)),
      endRow: Math.max(0, Math.max(r.startRow, r.endRow)),
      endCol: Math.max(0, Math.max(r.startCol, r.endCol)),
    };
  }
  const used = getWorksheetUsedBounds(ws);
  let maxRow = used.maxRow;
  let maxCol = used.maxCol;
  for (const shape of ws.drawings ?? []) {
    if (shape.anchor.type === 'twoCell') {
      maxRow = Math.max(maxRow, shape.anchor.to.row);
      maxCol = Math.max(maxCol, shape.anchor.to.col);
    } else if (shape.anchor.type === 'oneCell') {
      maxRow = Math.max(maxRow, shape.anchor.from.row + 1);
      maxCol = Math.max(maxCol, shape.anchor.from.col + 1);
    }
  }
  return {
    startRow: 0,
    startCol: 0,
    endRow: Math.max(0, maxRow),
    endCol: Math.max(0, maxCol),
  };
}

function partitionAxisForPrint(
  startIdx: number,
  endIdx: number,
  offsets: Float64Array,
  maxChunkPx: number,
): Array<{ start: number; end: number }> {
  const chunks: Array<{ start: number; end: number }> = [];
  let cursor = startIdx;
  while (cursor <= endIdx) {
    const originPx = offsets[cursor];
    let last = cursor;
    while (last + 1 <= endIdx) {
      const nextWidth = offsets[last + 2] - originPx;
      if (nextWidth > maxChunkPx && last >= cursor) {
        break;
      }
      last += 1;
    }
    chunks.push({ start: cursor, end: last });
    cursor = last + 1;
  }
  return chunks;
}

/**
 * Computes pagination tiles for a worksheet honoring `printSetup` (paper size,
 * orientation, margins, scale, fitToWidth/Height, gridlines, headings, printArea).
 */
export function buildWorksheetPrintPlan(
  ws: SWorksheet,
  options?: SheetPrintOptions,
): SheetPrintPlan {
  const ps = ws.printSetup;
  const orientation = ps?.orientation ?? 'portrait';
  const paper = getPaperSizeInches(ps?.paperSize ?? 1, orientation);

  const marginLeftIn = Math.max(0, ps?.marginLeft ?? 0.25);
  const marginRightIn = Math.max(0, ps?.marginRight ?? 0.25);
  const marginTopIn = Math.max(0, ps?.marginTop ?? 0.25);
  const marginBottomIn = Math.max(0, ps?.marginBottom ?? 0.25);

  const printableWidthIn = Math.max(1, paper.width - marginLeftIn - marginRightIn);
  const printableHeightIn = Math.max(1, paper.height - marginTopIn - marginBottomIn);

  const showGridlines = ps?.gridLines ?? false;
  const showHeadings = ps?.headings ?? false;
  const horizontalCentered = ps?.horizontalCentered ?? true;
  const verticalCentered = ps?.verticalCentered ?? true;

  const usedRange = resolvePrintBounds(ws, options);
  const rowCount = Math.max(usedRange.endRow + 1, 1);
  const colCount = Math.max(usedRange.endCol + 1, 1);

  const rowLayout = buildAxisLayout(rowCount, (r) => {
    const meta = ws.rowMeta[r];
    if (meta?.hidden) return 0;
    return rowHeightPtToPx(meta?.height ?? ws.defaultRowHeight ?? DEFAULT_ROW_HEIGHT_PT, 1);
  });
  const colLayout = buildAxisLayout(colCount, (c) => {
    const meta = ws.colMeta[c];
    if (meta?.hidden) return 0;
    return colWidthUnitsToPx(meta?.width ?? ws.defaultColWidth ?? DEFAULT_COL_WIDTH_CHARS, 1);
  });
  const rowOffsets = rowLayout.offsets;
  const colOffsets = colLayout.offsets;

  const totalContentW =
    Math.max(1, colOffsets[usedRange.endCol + 1] - colOffsets[usedRange.startCol]) +
    (showHeadings ? HEADING_COL_WIDTH_PX : 0);
  const totalContentH =
    Math.max(1, rowOffsets[usedRange.endRow + 1] - rowOffsets[usedRange.startRow]) +
    (showHeadings ? HEADING_ROW_HEIGHT_PX : 0);

  const printableWidthPx = printableWidthIn * PRINT_DPI;
  const printableHeightPx = printableHeightIn * PRINT_DPI;

  const useDefaultFit =
    ps?.fitToWidth === undefined && ps?.fitToHeight === undefined && ps?.scale === undefined;
  const effFitW = useDefaultFit ? 1 : ps?.fitToWidth;
  const effFitH = useDefaultFit ? 1 : ps?.fitToHeight;

  let scale = Math.max(0.1, Math.min(4, (ps?.scale ?? 100) / 100));
  const hasFitW = Boolean(effFitW && effFitW > 0);
  const hasFitH = Boolean(effFitH && effFitH > 0);
  if (hasFitW || hasFitH) {
    const fitScaleW = hasFitW
      ? (printableWidthPx * effFitW!) / totalContentW
      : Number.POSITIVE_INFINITY;
    const fitScaleH = hasFitH
      ? (printableHeightPx * effFitH!) / totalContentH
      : Number.POSITIVE_INFINITY;
    scale = Math.max(0.1, Math.min(1, fitScaleW, fitScaleH));
  }

  const headingOffsetW = showHeadings ? HEADING_COL_WIDTH_PX : 0;
  const headingOffsetH = showHeadings ? HEADING_ROW_HEIGHT_PX : 0;

  const maxSliceW = Math.max(24, printableWidthPx / scale - headingOffsetW);
  const maxSliceH = Math.max(24, printableHeightPx / scale - headingOffsetH);

  const colChunks =
    effFitW === 1
      ? [{ start: usedRange.startCol, end: usedRange.endCol }]
      : partitionAxisForPrint(usedRange.startCol, usedRange.endCol, colOffsets, maxSliceW);

  const rowChunks =
    effFitH === 1
      ? [{ start: usedRange.startRow, end: usedRange.endRow }]
      : partitionAxisForPrint(usedRange.startRow, usedRange.endRow, rowOffsets, maxSliceH);

  const tiles: SheetPrintTile[] = [];
  let pageIndex = 0;
  for (let rIdx = 0; rIdx < rowChunks.length; rIdx += 1) {
    for (let cIdx = 0; cIdx < colChunks.length; cIdx += 1) {
      const rc = rowChunks[rIdx];
      const cc = colChunks[cIdx];
      const contentWidthPx =
        Math.max(1, colOffsets[cc.end + 1] - colOffsets[cc.start]) + headingOffsetW;
      const contentHeightPx =
        Math.max(1, rowOffsets[rc.end + 1] - rowOffsets[rc.start]) + headingOffsetH;
      tiles.push({
        pageIndex,
        tileRow: rIdx,
        tileCol: cIdx,
        startRow: rc.start,
        endRow: rc.end,
        startCol: cc.start,
        endCol: cc.end,
        contentWidthPx,
        contentHeightPx,
      });
      pageIndex += 1;
    }
  }

  return {
    paperWidthIn: paper.width,
    paperHeightIn: paper.height,
    orientation,
    marginLeftIn,
    marginRightIn,
    marginTopIn,
    marginBottomIn,
    printableWidthIn,
    printableHeightIn,
    scale,
    showGridlines,
    showHeadings,
    horizontalCentered,
    verticalCentered,
    usedRange,
    rowOffsets,
    colOffsets,
    tiles,
  };
}

/**
 * Renders a single print tile of a worksheet into a crisp standalone SVG string.
 */
export function renderWorksheetTileToSvgString(
  workbook: SWorkbook,
  ws: SWorksheet,
  plan: SheetPrintPlan,
  tile: SheetPrintTile,
): string {
  const printableWpx = plan.printableWidthIn * PRINT_DPI;
  const printableHpx = plan.printableHeightIn * PRINT_DPI;

  const headX = plan.showHeadings ? HEADING_COL_WIDTH_PX : 0;
  const headY = plan.showHeadings ? HEADING_ROW_HEIGHT_PX : 0;
  const baseX = plan.colOffsets[tile.startCol];
  const baseY = plan.rowOffsets[tile.startRow];

  const mergeLookup = buildMergeLookup(ws.merges);
  const cfEval = evaluateWorksheetConditionalFormatting(ws, workbook);
  const parts: string[] = [];

  const vbW = printableWpx / plan.scale;
  const vbH = printableHpx / plan.scale;
  const centerOffsetX = plan.horizontalCentered
    ? Math.max(0, (vbW - tile.contentWidthPx) / 2)
    : 0;
  const centerOffsetY = plan.verticalCentered
    ? Math.max(0, (vbH - tile.contentHeightPx) / 2)
    : 0;

  parts.push(
    `<svg xmlns="http://www.w3.org/2000/svg" width="${printableWpx.toFixed(2)}" height="${printableHpx.toFixed(2)}" viewBox="0 0 ${vbW.toFixed(2)} ${vbH.toFixed(2)}">`,
  );
  parts.push('<rect x="0" y="0" width="100%" height="100%" fill="#FFFFFF"/>');
  if (centerOffsetX > 0 || centerOffsetY > 0) {
    parts.push(
      `<g transform="translate(${centerOffsetX.toFixed(2)}, ${centerOffsetY.toFixed(2)})">`,
    );
  }

  // Optional Row/Col Headings
  if (plan.showHeadings) {
    parts.push(
      `<rect x="0" y="0" width="${headX}" height="${tile.contentHeightPx.toFixed(2)}" fill="#F3F2F1"/>`,
    );
    parts.push(
      `<rect x="0" y="0" width="${tile.contentWidthPx.toFixed(2)}" height="${headY}" fill="#F3F2F1"/>`,
    );
    for (let c = tile.startCol; c <= tile.endCol; c += 1) {
      const cx0 = headX + (plan.colOffsets[c] - baseX);
      const cw = plan.colOffsets[c + 1] - plan.colOffsets[c];
      if (cw <= 0) continue;
      parts.push(
        `<rect x="${cx0.toFixed(2)}" y="0" width="${cw.toFixed(2)}" height="${headY}" fill="#F3F2F1" stroke="#D2D0CE" stroke-width="0.75"/>`,
      );
      parts.push(
        `<text x="${(cx0 + cw / 2).toFixed(2)}" y="${(headY * 0.72).toFixed(2)}" font-family="Calibri, Arial, sans-serif" font-size="10" font-weight="600" fill="#323130" text-anchor="middle">${escapeXml(colToLetter(c))}</text>`,
      );
    }
    for (let r = tile.startRow; r <= tile.endRow; r += 1) {
      const ry0 = headY + (plan.rowOffsets[r] - baseY);
      const rh = plan.rowOffsets[r + 1] - plan.rowOffsets[r];
      if (rh <= 0) continue;
      parts.push(
        `<rect x="0" y="${ry0.toFixed(2)}" width="${headX}" height="${rh.toFixed(2)}" fill="#F3F2F1" stroke="#D2D0CE" stroke-width="0.75"/>`,
      );
      parts.push(
        `<text x="${(headX / 2).toFixed(2)}" y="${(ry0 + rh / 2 + 3.5).toFixed(2)}" font-family="Calibri, Arial, sans-serif" font-size="10" font-weight="600" fill="#323130" text-anchor="middle">${r + 1}</text>`,
      );
    }
  }

  // Gridlines
  if (plan.showGridlines) {
    const gridW = plan.colOffsets[tile.endCol + 1] - baseX;
    const gridH = plan.rowOffsets[tile.endRow + 1] - baseY;
    for (let c = tile.startCol; c <= tile.endCol + 1; c += 1) {
      const x = headX + (plan.colOffsets[c] - baseX);
      parts.push(
        `<line x1="${x.toFixed(2)}" y1="${headY}" x2="${x.toFixed(2)}" y2="${(headY + gridH).toFixed(2)}" stroke="#E1DFDD" stroke-width="0.6"/>`,
      );
    }
    for (let r = tile.startRow; r <= tile.endRow + 1; r += 1) {
      const y = headY + (plan.rowOffsets[r] - baseY);
      parts.push(
        `<line x1="${headX}" y1="${y.toFixed(2)}" x2="${(headX + gridW).toFixed(2)}" y2="${y.toFixed(2)}" stroke="#E1DFDD" stroke-width="0.6"/>`,
      );
    }
  }

  // Cells (fills, borders, text)
  const renderedMerges = new Set<string>();
  const clipDefs: string[] = [];
  const cellShapes: string[] = [];
  let clipIdSeq = 0;

  for (let r = tile.startRow; r <= tile.endRow; r += 1) {
    const rowH = plan.rowOffsets[r + 1] - plan.rowOffsets[r];
    if (rowH <= 0) continue;

    for (let c = tile.startCol; c <= tile.endCol; c += 1) {
      const colW = plan.colOffsets[c + 1] - plan.colOffsets[c];
      if (colW <= 0) continue;

      const resolved = resolveCellToMergeOrigin(r, c, mergeLookup);
      const merge = getMergeContainingCell(r, c, mergeLookup);
      const mergeKey = `${resolved.row}:${resolved.col}`;
      if (merge) {
        if (renderedMerges.has(mergeKey)) continue;
        renderedMerges.add(mergeKey);
      }

      const spanEndRow = Math.min(
        tile.endRow,
        merge ? merge.endRow : r,
      );
      const spanEndCol = Math.min(
        tile.endCol,
        merge ? merge.endCol : c,
      );

      const x = headX + (plan.colOffsets[resolved.col] - baseX);
      const y = headY + (plan.rowOffsets[resolved.row] - baseY);
      const w = Math.max(1, plan.colOffsets[spanEndCol + 1] - plan.colOffsets[resolved.col]);
      const h = Math.max(1, plan.rowOffsets[spanEndRow + 1] - plan.rowOffsets[resolved.row]);

      const key = `${resolved.row}:${resolved.col}`;
      const cell = ws.cells[key];
      const baseStyle: SCellStyle | undefined = cell?.styleId
        ? workbook.styles[cell.styleId]
        : undefined;
      const cfStyle = cfEval.get(key);

      const bgColor = cfStyle?.fillColor ?? baseStyle?.fill?.color;
      if (bgColor && baseStyle?.fill?.pattern !== 'none') {
        cellShapes.push(
          `<rect x="${x.toFixed(2)}" y="${y.toFixed(2)}" width="${w.toFixed(2)}" height="${h.toFixed(2)}" fill="${escapeXml(bgColor)}"/>`,
        );
      }

      // Borders
      const borders = baseStyle?.borders;
      if (borders) {
        const drawBorder = (
          side: Parameters<typeof formatBorderSideCss>[0],
          x1: number,
          y1: number,
          x2: number,
          y2: number,
        ) => {
          const css = formatBorderSideCss(side);
          if (!css) return;
          const sw = css.startsWith('3px') ? 2.5 : css.startsWith('2px') ? 1.6 : 0.9;
          const dash = css.includes('dashed')
            ? ' stroke-dasharray="4 2"'
            : css.includes('dotted')
              ? ' stroke-dasharray="1.5 2"'
              : '';
          const colorMatch = /#[0-9A-Fa-f]{6}/.exec(css);
          const stroke = colorMatch?.[0] ?? '#201F1E';
          cellShapes.push(
            `<line x1="${x1.toFixed(2)}" y1="${y1.toFixed(2)}" x2="${x2.toFixed(2)}" y2="${y2.toFixed(2)}" stroke="${stroke}" stroke-width="${sw}"${dash}/>`,
          );
        };
        if (borders.top) drawBorder(borders.top, x, y, x + w, y);
        if (borders.bottom) drawBorder(borders.bottom, x, y + h, x + w, y + h);
        if (borders.left) drawBorder(borders.left, x, y, x, y + h);
        if (borders.right) drawBorder(borders.right, x + w, y, x + w, y + h);
      }

      if (cell && cell.value !== null && cell.value !== '') {
        const formatted = formatCellValueWithStyle(cell, workbook.styles, {
          date1904: workbook.date1904,
        });
        const display = formatted.text;
        if (display) {
          const fontSize = baseStyle?.font?.size ?? 11;
          const fontFamily = baseStyle?.font?.family ?? 'Calibri, Arial, sans-serif';
          const fontWeight =
            (cfStyle?.bold ?? baseStyle?.font?.bold) ? 'bold' : 'normal';
          const fontStyle =
            (cfStyle?.italic ?? baseStyle?.font?.italic) ? 'italic' : 'normal';
          const color =
            cell.type === 'error'
              ? '#A4262C'
              : cfStyle?.textColor ?? formatted.color ?? baseStyle?.font?.color ?? '#201F1E';

          const hAlign =
            baseStyle?.alignment?.horizontal
              ? baseStyle.alignment.horizontal
              : typeof cell.value === 'number' || cell.type === 'number'
                ? 'right'
                : typeof cell.value === 'boolean' || cell.type === 'error'
                  ? 'center'
                  : 'left';

          const textAnchor =
            hAlign === 'right' ? 'end' : hAlign === 'center' ? 'middle' : 'start';
          const tx =
            hAlign === 'right' ? x + w - 4 : hAlign === 'center' ? x + w / 2 : x + 4;
          const ty = y + h / 2 + fontSize * 0.36;

          const clipId = `sc-${clipIdSeq++}`;
          clipDefs.push(
            `<clipPath id="${clipId}"><rect x="${x.toFixed(2)}" y="${y.toFixed(2)}" width="${w.toFixed(2)}" height="${h.toFixed(2)}"/></clipPath>`,
          );
          cellShapes.push(
            `<text x="${tx.toFixed(2)}" y="${ty.toFixed(2)}" clip-path="url(#${clipId})" font-family="${escapeXml(fontFamily)}" font-size="${fontSize}" font-weight="${fontWeight}" font-style="${fontStyle}" fill="${escapeXml(color)}" text-anchor="${textAnchor}">${escapeXml(display)}</text>`,
          );
        }
      }
    }
  }

  if (clipDefs.length > 0) {
    parts.push(`<defs>${clipDefs.join('')}</defs>`);
  }
  parts.push(...cellShapes);

  // DrawingML shapes / lines within this print tile
  if (ws.drawings && ws.drawings.length > 0) {
    const defaultRowHeightPx = rowHeightPtToPx(ws.defaultRowHeight ?? DEFAULT_ROW_HEIGHT_PT, 1);
    const defaultColWidthPx = colWidthUnitsToPx(ws.defaultColWidth ?? DEFAULT_COL_WIDTH_CHARS, 1);
    const drawLayout = computeQuadrantDrawingLayout({
      worksheet: ws,
      rowOffsets: plan.rowOffsets,
      colOffsets: plan.colOffsets,
      rowCount: plan.rowOffsets.length - 1,
      colCount: plan.colOffsets.length - 1,
      defaultRowHeightPx,
      defaultColWidthPx,
      startRow: tile.startRow,
      endRow: tile.endRow,
      startCol: tile.startCol,
      endCol: tile.endCol,
      zoom: 1,
      quadrantId: `print-${tile.pageIndex}`,
    });
    if (drawLayout && drawLayout.shapes.length > 0) {
      const tx = headX - baseX;
      const ty = headY - baseY;
      parts.push(`<g transform="translate(${tx.toFixed(2)}, ${ty.toFixed(2)})">`);
      if (drawLayout.markers.length > 0) {
        parts.push('<defs>');
        for (const m of drawLayout.markers) {
          parts.push(
            `<marker id="${escapeXml(m.id)}" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="${m.widthPx.toFixed(2)}" markerHeight="${m.lengthPx.toFixed(2)}" orient="${m.orient}" markerUnits="userSpaceOnUse"><path d="M 0 1.5 L 10 5 L 0 8.5 z" fill="${escapeXml(m.color)}"/></marker>`,
          );
        }
        parts.push('</defs>');
      }
      for (const s of drawLayout.shapes) {
        const strokeAttr = `stroke="${escapeXml(s.stroke)}" stroke-width="${s.strokeWidth.toFixed(2)}"${s.strokeDasharray ? ` stroke-dasharray="${s.strokeDasharray}"` : ''}`;
        const markerAttr = `${s.markerStart ? ` marker-start="${escapeXml(s.markerStart)}"` : ''}${s.markerEnd ? ` marker-end="${escapeXml(s.markerEnd)}"` : ''}`;
        const transformAttr = s.transform ? ` transform="${escapeXml(s.transform)}"` : '';
        if (s.element === 'line') {
          parts.push(
            `<line x1="${(s.x1 ?? 0).toFixed(2)}" y1="${(s.y1 ?? 0).toFixed(2)}" x2="${(s.x2 ?? 0).toFixed(2)}" y2="${(s.y2 ?? 0).toFixed(2)}" ${strokeAttr} fill="none"${markerAttr}${transformAttr}/>`,
          );
        } else if (s.element === 'rect') {
          parts.push(
            `<rect x="${(s.x ?? 0).toFixed(2)}" y="${(s.y ?? 0).toFixed(2)}" width="${(s.width ?? 0).toFixed(2)}" height="${(s.height ?? 0).toFixed(2)}" ${strokeAttr} fill="${escapeXml(s.fill)}"${transformAttr}/>`,
          );
        } else if (s.element === 'ellipse') {
          parts.push(
            `<ellipse cx="${(s.cx ?? 0).toFixed(2)}" cy="${(s.cy ?? 0).toFixed(2)}" rx="${(s.rx ?? 0).toFixed(2)}" ry="${(s.ry ?? 0).toFixed(2)}" ${strokeAttr} fill="${escapeXml(s.fill)}"${transformAttr}/>`,
          );
        } else if (s.d) {
          parts.push(
            `<path d="${escapeXml(s.d)}" ${strokeAttr} fill="${escapeXml(s.fill)}"${markerAttr}${transformAttr}/>`,
          );
        }
      }
      parts.push('</g>');
    }
  }

  if (centerOffsetX > 0 || centerOffsetY > 0) {
    parts.push('</g>');
  }
  parts.push('</svg>');
  return parts.join('');
}

/**
 * Exports one or all worksheets of a workbook to a multi-page vector PDF (`Uint8Array`).
 */
export async function exportWorkbookToPdf(
  workbook: SWorkbook,
  options?: { sheetIds?: string[] } & SheetPrintOptions,
): Promise<Uint8Array> {
  const targetSheets = options?.sheetIds?.length
    ? workbook.sheets.filter((s) => options.sheetIds!.includes(s.id))
    : workbook.sheets.filter((s) => s.id === workbook.activeSheetId);

  const sheetsToExport = targetSheets.length > 0 ? targetSheets : workbook.sheets.slice(0, 1);

  let svg2pdfFn:
    | ((
        el: Element,
        pdf: jsPDF,
        opts: { x?: number; y?: number; width?: number; height?: number },
      ) => Promise<jsPDF>)
    | null = null;
  if (typeof DOMParser !== 'undefined') {
    try {
      const mod = await import('svg2pdf.js');
      svg2pdfFn = mod.svg2pdf;
    } catch {
      svg2pdfFn = null;
    }
  }

  let pdf: jsPDF | null = null;

  for (const ws of sheetsToExport) {
    const plan = buildWorksheetPrintPlan(ws, options);
    for (const tile of plan.tiles) {
      if (pdf === null) {
        pdf = new jsPDF({
          unit: 'in',
          format: [plan.paperWidthIn, plan.paperHeightIn],
          orientation: plan.orientation,
        });
      } else {
        pdf.addPage([plan.paperWidthIn, plan.paperHeightIn], plan.orientation);
      }

      let renderedWithSvg = false;
      if (svg2pdfFn && typeof DOMParser !== 'undefined') {
        try {
          const svgStr = renderWorksheetTileToSvgString(workbook, ws, plan, tile);
          const parsed = new DOMParser().parseFromString(svgStr, 'image/svg+xml');
          const svgEl = parsed.documentElement;
          if (svgEl && svgEl.nodeName.toLowerCase() === 'svg') {
            await svg2pdfFn(svgEl, pdf, {
              x: plan.marginLeftIn,
              y: plan.marginTopIn,
              width: plan.printableWidthIn,
              height: plan.printableHeightIn,
            });
            renderedWithSvg = true;
          }
        } catch {
          renderedWithSvg = false;
        }
      }

      if (!renderedWithSvg) {
        // Pure-JS Node/fallback vector table rendering
        const pxToIn = plan.scale / PRINT_DPI;
        const headX = plan.showHeadings ? HEADING_COL_WIDTH_PX : 0;
        const headY = plan.showHeadings ? HEADING_ROW_HEIGHT_PX : 0;
        const baseX = plan.colOffsets[tile.startCol];
        const baseY = plan.rowOffsets[tile.startRow];

        pdf.setFont('helvetica', 'normal');
        for (let r = tile.startRow; r <= tile.endRow; r += 1) {
          for (let c = tile.startCol; c <= tile.endCol; c += 1) {
            const xIn = plan.marginLeftIn + (headX + plan.colOffsets[c] - baseX) * pxToIn;
            const yIn = plan.marginTopIn + (headY + plan.rowOffsets[r] - baseY) * pxToIn;
            const wIn = (plan.colOffsets[c + 1] - plan.colOffsets[c]) * pxToIn;
            const hIn = (plan.rowOffsets[r + 1] - plan.rowOffsets[r]) * pxToIn;
            if (wIn <= 0 || hIn <= 0) continue;

            if (plan.showGridlines) {
              pdf.setDrawColor(225, 223, 221);
              pdf.setLineWidth(0.005);
              pdf.rect(xIn, yIn, wIn, hIn, 'S');
            }

            const cell = ws.cells[`${r}:${c}`];
            if (cell && cell.value !== null && cell.value !== '') {
              const style = cell.styleId ? workbook.styles[cell.styleId] : undefined;
              const formatted = formatCellValueWithStyle(cell, workbook.styles, {
                date1904: workbook.date1904,
              });
              if (formatted.text) {
                const fontSizePt = Math.max(5, (style?.font?.size ?? 11) * plan.scale);
                pdf.setFontSize(fontSizePt);
                pdf.setTextColor(32, 31, 30);
                pdf.text(formatted.text, xIn + 0.04, yIn + hIn * 0.68, {
                  maxWidth: Math.max(0.1, wIn - 0.08),
                });
              }
            }
          }
        }
      }
    }
  }

  if (!pdf) {
    pdf = new jsPDF({ unit: 'in', format: [8.5, 11], orientation: 'portrait' });
  }

  return new Uint8Array(pdf.output('arraybuffer'));
}
