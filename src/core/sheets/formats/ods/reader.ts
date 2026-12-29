/**
 * OpenDocument Spreadsheet (`.ods`) reader via `jszip` + `@xmldom/xmldom`.
 * Pure TypeScript — zero React / DOM imports.
 */

import type { Element, Node } from '@xmldom/xmldom';
import JSZip from 'jszip';
import { parseXml } from '../../../formats/vsdx/opcPackage';
import type {
  SBorderStyle,
  SBorderWeight,
  SCell,
  SCellAlignment,
  SCellBorders,
  SCellBorderSide,
  SCellFont,
  SCellStyle,
  SParseWarning,
  SWorkbook,
  SWorksheet,
} from '../../../../types/sheets';
import { cellKey } from '../../cellAddress';
import {
  DEFAULT_CELL_STYLE,
  DEFAULT_STYLE_ID,
  getBaseWorkbookTitle,
  getOrCreateStyleId,
} from '../../workbookFactory';
import { normalizeArgbToHex } from '../xlsx/builtinFormats';

const MAX_REPEAT_EXPAND = 512;

function isElement(node: Node): node is Element {
  return node.nodeType === 1;
}

function childElements(parent: Element, localName?: string): Element[] {
  const out: Element[] = [];
  for (let i = 0; i < parent.childNodes.length; i += 1) {
    const node = parent.childNodes.item(i);
    if (!node || !isElement(node)) continue;
    if (!localName || node.localName === localName) {
      out.push(node);
    }
  }
  return out;
}

function firstChildElement(parent: Element, localName: string): Element | undefined {
  for (let i = 0; i < parent.childNodes.length; i += 1) {
    const node = parent.childNodes.item(i);
    if (node && isElement(node) && node.localName === localName) return node;
  }
  return undefined;
}

function getAttr(el: Element, localName: string): string | null {
  for (let i = 0; i < el.attributes.length; i += 1) {
    const attr = el.attributes.item(i);
    if (attr && (attr.localName === localName || attr.name === localName)) {
      return attr.value;
    }
  }
  return null;
}

function collectText(el: Element): string {
  const paragraphs = childElements(el, 'p');
  if (paragraphs.length > 0) {
    return paragraphs.map((p) => p.textContent ?? '').join('\n');
  }
  return el.textContent ?? '';
}

function parseLengthToPoints(raw: string | null): number | undefined {
  if (!raw) return undefined;
  const m = /^([0-9.]+)\s*(pt|cm|mm|in|px)?$/i.exec(raw.trim());
  if (!m) return undefined;
  const n = Number(m[1]);
  if (!Number.isFinite(n)) return undefined;
  switch ((m[2] ?? 'pt').toLowerCase()) {
    case 'pt':
      return n;
    case 'in':
      return n * 72;
    case 'cm':
      return (n / 2.54) * 72;
    case 'mm':
      return (n / 25.4) * 72;
    case 'px':
      return n * 0.75;
    default:
      return n;
  }
}

function parseColWidthChars(raw: string | null): number | undefined {
  const pt = parseLengthToPoints(raw);
  if (pt === undefined) return undefined;
  return Math.round((pt / 5.25) * 100) / 100;
}

/** Converts OpenFormula `[.A1]` / `[.A1:.B5]` references to standard Excel `A1` / `A1:B5`. */
function convertOdsFormulaToExcel(rawFormula: string): string {
  let body = rawFormula.trim();
  body = body.replace(/^(?:of|oooc):=/i, '').replace(/^=/, '');
  // Replace bracketed range/cell references like [.A1:.B5] or [Sheet1.A1]
  body = body.replace(/\[([^\]]+)\]/g, (_match, inner: string) => {
    return inner
      .split(':')
      .map((part) => {
        const cleaned = part.trim();
        if (cleaned.startsWith('.')) return cleaned.slice(1);
        const dotIdx = cleaned.indexOf('.');
        if (dotIdx > 0) {
          const sheet = cleaned.slice(0, dotIdx);
          const ref = cleaned.slice(dotIdx + 1);
          return `${sheet}!${ref}`;
        }
        return cleaned;
      })
      .join(':');
  });
  return body;
}

function parseBorderSpec(spec: string | null): SCellBorderSide | undefined {
  if (!spec || spec === 'none') return undefined;
  const parts = spec.trim().split(/\s+/);
  const widthPt = parseLengthToPoints(parts[0] ?? '0.75pt') ?? 0.75;
  const styleToken = (parts[1] ?? 'solid').toLowerCase();
  const color = normalizeArgbToHex(parts[2]);
  const weight: SBorderWeight = widthPt >= 2.2 ? 'thick' : widthPt >= 1.25 ? 'medium' : 'thin';

  let style: SBorderStyle = 'thin';
  if (styleToken === 'double') style = 'double';
  else if (styleToken === 'dashed') style = 'dashed';
  else if (styleToken === 'dotted') style = 'dotted';
  else if (widthPt <= 0.4) style = 'hair';
  else if (widthPt >= 2.2) style = 'thick';
  else if (widthPt >= 1.25) style = 'medium';

  const out: SCellBorderSide = { style, weight };
  if (color) out.color = color;
  return out;
}

/**
 * Reads an OpenDocument Spreadsheet (`.ods`) archive into a canonical `SWorkbook`.
 */
export async function readOdsBytes(bytes: Uint8Array, fileName: string): Promise<SWorkbook> {
  const zip = await JSZip.loadAsync(bytes);
  const contentFile = zip.file('content.xml');
  if (!contentFile) {
    throw new Error('Invalid .ods file: missing content.xml.');
  }
  const contentDoc = parseXml(await contentFile.async('string'));
  const root = contentDoc.documentElement;
  if (!root) {
    throw new Error('Invalid .ods file: empty content.xml.');
  }

  // Optional metadata
  let title = getBaseWorkbookTitle(fileName);
  let creator: string | undefined;
  const metaFile = zip.file('meta.xml');
  if (metaFile) {
    try {
      const metaDoc = parseXml(await metaFile.async('string'));
      const metaRoot = metaDoc.documentElement;
      if (metaRoot) {
        const officeMeta = firstChildElement(metaRoot, 'meta');
        if (officeMeta) {
          const t = firstChildElement(officeMeta, 'title')?.textContent?.trim();
          const c = firstChildElement(officeMeta, 'creator')?.textContent?.trim();
          if (t) title = t;
          if (c) creator = c;
        }
      }
    } catch {
      // ignore optional meta.xml parse failures
    }
  }

  const now = new Date().toISOString();
  const warnings: SParseWarning[] = [];
  const workbook: SWorkbook = {
    id: `wb-${Date.now()}`,
    metadata: {
      fileName,
      title,
      creator,
      createdAt: now,
      modifiedAt: now,
      sourceFormat: 'ods',
      byteSize: bytes.byteLength,
      hasMacros: false,
    },
    sheets: [],
    activeSheetId: '',
    styles: {
      [DEFAULT_STYLE_ID]: {
        ...DEFAULT_CELL_STYLE,
        font: DEFAULT_CELL_STYLE.font ? { ...DEFAULT_CELL_STYLE.font } : undefined,
      },
    },
    namedRanges: [],
    warnings: [],
    parseWarnings: warnings,
  };

  // Automatic styles
  const cellStyleMap = new Map<string, string>();
  const colWidthMap = new Map<string, number>();
  const rowHeightMap = new Map<string, number>();

  const autoStyles = firstChildElement(root, 'automatic-styles');
  if (autoStyles) {
    for (const styleEl of childElements(autoStyles, 'style')) {
      const name = getAttr(styleEl, 'name');
      const family = getAttr(styleEl, 'family');
      if (!name || !family) continue;

      if (family === 'table-column') {
        const cp = firstChildElement(styleEl, 'table-column-properties');
        const w = parseColWidthChars(cp ? getAttr(cp, 'column-width') : null);
        if (w !== undefined && w > 0) colWidthMap.set(name, w);
        continue;
      }
      if (family === 'table-row') {
        const rp = firstChildElement(styleEl, 'table-row-properties');
        const h = parseLengthToPoints(rp ? getAttr(rp, 'row-height') : null);
        if (h !== undefined && h > 0) rowHeightMap.set(name, Math.round(h * 100) / 100);
        continue;
      }
      if (family !== 'table-cell') continue;

      const styleInput: Omit<SCellStyle, 'id'> = {};
      const tp = firstChildElement(styleEl, 'text-properties');
      if (tp) {
        const font: SCellFont = {};
        const fFamily = getAttr(tp, 'font-name') ?? getAttr(tp, 'font-family');
        if (fFamily) font.family = fFamily.replace(/^['"]|['"]$/g, '');
        const fSize = parseLengthToPoints(getAttr(tp, 'font-size'));
        if (fSize !== undefined) font.size = fSize;
        if (getAttr(tp, 'font-weight') === 'bold') font.bold = true;
        if (getAttr(tp, 'font-style') === 'italic') font.italic = true;
        const uStyle = getAttr(tp, 'text-underline-style');
        if (uStyle && uStyle !== 'none') font.underline = true;
        const lThrough = getAttr(tp, 'text-line-through-style');
        if (lThrough && lThrough !== 'none') font.strike = true;
        const color = normalizeArgbToHex(getAttr(tp, 'color'));
        if (color) font.color = color;
        if (Object.keys(font).length > 0) styleInput.font = font;
      }

      const cellProps = firstChildElement(styleEl, 'table-cell-properties');
      if (cellProps) {
        const bg = normalizeArgbToHex(getAttr(cellProps, 'background-color'));
        if (bg) styleInput.fill = { pattern: 'solid', color: bg };

        const borders: SCellBorders = {};
        const allB = parseBorderSpec(getAttr(cellProps, 'border'));
        if (allB) {
          borders.top = allB;
          borders.right = allB;
          borders.bottom = allB;
          borders.left = allB;
        }
        const topB = parseBorderSpec(getAttr(cellProps, 'border-top'));
        const rightB = parseBorderSpec(getAttr(cellProps, 'border-right'));
        const bottomB = parseBorderSpec(getAttr(cellProps, 'border-bottom'));
        const leftB = parseBorderSpec(getAttr(cellProps, 'border-left'));
        if (topB) borders.top = topB;
        if (rightB) borders.right = rightB;
        if (bottomB) borders.bottom = bottomB;
        if (leftB) borders.left = leftB;
        if (Object.keys(borders).length > 0) styleInput.borders = borders;

        const vAlign = getAttr(cellProps, 'vertical-align');
        const wrap = getAttr(cellProps, 'wrap-option') === 'wrap';
        const alignment: SCellAlignment = {};
        if (vAlign === 'top' || vAlign === 'middle' || vAlign === 'bottom') {
          alignment.vertical = vAlign;
        }
        if (wrap) alignment.wrapText = true;
        if (Object.keys(alignment).length > 0) styleInput.alignment = alignment;
      }

      const paraProps = firstChildElement(styleEl, 'paragraph-properties');
      if (paraProps) {
        const ta = getAttr(paraProps, 'text-align');
        if (ta === 'start' || ta === 'left') {
          styleInput.alignment = { ...(styleInput.alignment ?? {}), horizontal: 'left' };
        } else if (ta === 'center') {
          styleInput.alignment = { ...(styleInput.alignment ?? {}), horizontal: 'center' };
        } else if (ta === 'end' || ta === 'right') {
          styleInput.alignment = { ...(styleInput.alignment ?? {}), horizontal: 'right' };
        } else if (ta === 'justify') {
          styleInput.alignment = { ...(styleInput.alignment ?? {}), horizontal: 'justify' };
        }
      }

      if (Object.keys(styleInput).length > 0) {
        const sid = getOrCreateStyleId(workbook, styleInput);
        if (sid !== DEFAULT_STYLE_ID) cellStyleMap.set(name, sid);
      }
    }
  }

  // Spreadsheet tables
  const bodyEl = firstChildElement(root, 'body');
  const spreadsheetEl = bodyEl ? firstChildElement(bodyEl, 'spreadsheet') : undefined;
  if (!spreadsheetEl) {
    throw new Error('Invalid .ods file: missing office:spreadsheet element.');
  }

  let sheetSeq = 1;
  for (const tableEl of childElements(spreadsheetEl, 'table')) {
    const name = getAttr(tableEl, 'name') || `Sheet${sheetSeq}`;
    const ws: SWorksheet = {
      id: `ws-ods-${sheetSeq}`,
      name,
      sheetId: sheetSeq,
      rowCount: 100,
      colCount: 26,
      showGridlines: true,
      showHeadings: true,
      frozenRows: 0,
      frozenCols: 0,
      cells: {},
      merges: [],
      colMeta: {},
      rowMeta: {},
    };
    sheetSeq += 1;

    // Columns
    let colCursor = 0;
    for (const colEl of childElements(tableEl, 'table-column')) {
      const repeatRaw = Number(getAttr(colEl, 'number-columns-repeated') ?? '1');
      const repeat = Number.isInteger(repeatRaw) && repeatRaw > 0 ? repeatRaw : 1;
      const styleName = getAttr(colEl, 'style-name');
      const defaultCellStyleName = getAttr(colEl, 'default-cell-style-name');
      const defaultCellStyleId = defaultCellStyleName
        ? cellStyleMap.get(defaultCellStyleName)
        : undefined;
      const width = styleName ? colWidthMap.get(styleName) : undefined;
      const hidden = getAttr(colEl, 'visibility') === 'collapse';

      if (width !== undefined || hidden || defaultCellStyleId) {
        const defaultStyleObj = defaultCellStyleId
          ? workbook.styles[defaultCellStyleId]
          : undefined;
        const hasVisibleDecor = Boolean(defaultStyleObj?.borders || defaultStyleObj?.fill);
        const clamped = Math.min(
          repeat,
          defaultCellStyleId && !hasVisibleDecor && width === undefined && !hidden
            ? Math.min(MAX_REPEAT_EXPAND, 256)
            : MAX_REPEAT_EXPAND,
        );
        for (let r = 0; r < clamped; r += 1) {
          ws.colMeta[colCursor + r] = {
            ...(width !== undefined ? { width } : {}),
            ...(hidden ? { hidden: true } : {}),
            ...(defaultCellStyleId ? { styleId: defaultCellStyleId } : {}),
          };
        }
      }
      colCursor += repeat;
    }

    // Rows
    let rowIdx = 0;
    for (const rowEl of childElements(tableEl, 'table-row')) {
      const rowRepeatRaw = Number(getAttr(rowEl, 'number-rows-repeated') ?? '1');
      const rowRepeat = Number.isInteger(rowRepeatRaw) && rowRepeatRaw > 0 ? rowRepeatRaw : 1;
      const rowStyleName = getAttr(rowEl, 'style-name');
      const rowHeight = rowStyleName ? rowHeightMap.get(rowStyleName) : undefined;
      const rowHidden = getAttr(rowEl, 'visibility') === 'collapse';

      const cellNodes = childElements(rowEl).filter(
        (el) => el.localName === 'table-cell' || el.localName === 'covered-table-cell',
      );

      // Skip huge trailing empty rows (e.g. LibreOffice's 1048576 repeat)
      const isRowEmpty = cellNodes.every((c) => {
        if (c.localName === 'covered-table-cell') return true;
        const vt = getAttr(c, 'value-type');
        const formula = getAttr(c, 'formula');
        const styleName = getAttr(c, 'style-name');
        return !vt && !formula && !styleName && collectText(c) === '';
      });
      if (isRowEmpty && rowRepeat > 16) {
        rowIdx += rowRepeat;
        continue;
      }

      const expandRows = Math.min(rowRepeat, MAX_REPEAT_EXPAND);
      for (let rr = 0; rr < expandRows; rr += 1) {
        const currRow = rowIdx + rr;
        if (rowHeight !== undefined || rowHidden) {
          ws.rowMeta[currRow] = {
            ...(rowHeight !== undefined ? { height: rowHeight } : {}),
            ...(rowHidden ? { hidden: true } : {}),
          };
        }

        let colIdx = 0;
        for (const cEl of cellNodes) {
          const colRepeatRaw = Number(getAttr(cEl, 'number-columns-repeated') ?? '1');
          const colRepeat = Number.isInteger(colRepeatRaw) && colRepeatRaw > 0 ? colRepeatRaw : 1;

          if (cEl.localName === 'covered-table-cell') {
            colIdx += colRepeat;
            continue;
          }

          const valueType = getAttr(cEl, 'value-type');
          const rawFormula = getAttr(cEl, 'formula');
          const formula = rawFormula ? convertOdsFormulaToExcel(rawFormula) : undefined;
          const styleName = getAttr(cEl, 'style-name');
          const styleId = styleName ? cellStyleMap.get(styleName) : undefined;
          const colSpan = Number(getAttr(cEl, 'number-columns-spanned') ?? '1');
          const rowSpan = Number(getAttr(cEl, 'number-rows-spanned') ?? '1');

          let value: SCell['value'] = null;
          let type: SCell['type'] = 'empty';

          if (valueType === 'float' || valueType === 'currency' || valueType === 'percentage') {
            const num = Number(getAttr(cEl, 'value'));
            if (Number.isFinite(num)) {
              value = num;
              type = 'number';
            }
          } else if (valueType === 'boolean') {
            const bv = getAttr(cEl, 'boolean-value');
            if (bv !== null) {
              value = bv.toLowerCase() === 'true';
              type = 'boolean';
            }
          } else if (valueType === 'date') {
            const dv = getAttr(cEl, 'date-value');
            if (dv) {
              value = dv;
              type = 'string';
            }
          } else {
            const text = collectText(cEl);
            if (text !== '') {
              value = text;
              type = 'string';
            }
          }

          if (type === 'empty' && formula === undefined && !styleId) {
            colIdx += colRepeat;
            continue;
          }

          // Preserve full-row styled blank repeats (e.g. LibreOffice Calc row borders)
          // without materializing thousands of blank cell objects.
          let expandCols = Math.min(colRepeat, MAX_REPEAT_EXPAND);
          if (type === 'empty' && formula === undefined && colRepeat > 32) {
            if (colIdx === 0 && colRepeat >= 256 && styleId) {
              ws.rowMeta[currRow] = {
                ...(ws.rowMeta[currRow] ?? {}),
                styleId,
              };
              expandCols = 0;
            } else if (styleId) {
              expandCols = Math.min(colRepeat, 128);
            } else {
              expandCols = 0;
            }
          }

          for (let cr = 0; cr < expandCols; cr += 1) {
            const currCol = colIdx + cr;
            const cell: SCell = { value, type };
            if (formula !== undefined) cell.formula = formula;
            if (styleId) cell.styleId = styleId;
            ws.cells[cellKey(currRow, currCol)] = cell;

            if (currRow + 1 > ws.rowCount) ws.rowCount = currRow + 1;
            if (currCol + 1 > ws.colCount) ws.colCount = currCol + 1;

            if ((colSpan > 1 || rowSpan > 1) && cr === 0 && rr === 0) {
              ws.merges.push({
                startRow: currRow,
                startCol: currCol,
                endRow: currRow + Math.max(1, rowSpan) - 1,
                endCol: currCol + Math.max(1, colSpan) - 1,
              });
            }
          }
          colIdx += colRepeat;
        }
      }
      rowIdx += rowRepeat;
    }

    workbook.sheets.push(ws);
  }

  if (workbook.sheets.length === 0) {
    warnings.push({
      code: 'ODS_NO_SHEETS',
      message: 'ODS archive contained no tables; created blank Sheet1.',
    });
    workbook.sheets.push({
      id: 'ws-ods-1',
      name: 'Sheet1',
      sheetId: 1,
      rowCount: 100,
      colCount: 26,
      showGridlines: true,
      showHeadings: true,
      frozenRows: 0,
      frozenCols: 0,
      cells: {},
      merges: [],
      colMeta: {},
      rowMeta: {},
    });
  }

  workbook.activeSheetId = workbook.sheets[0].id;
  workbook.warnings = warnings.map((w) => (w.context ? `${w.message} (${w.context})` : w.message));
  return workbook;
}
