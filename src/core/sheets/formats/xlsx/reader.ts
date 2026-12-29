/**
 * Lossless OPC XML reader for Excel `.xlsx` / `.xlsm` workbooks.
 * Reuses `OpcPackage` from Visio's OPC utility read-only (zero Visio modifications).
 * Pure TypeScript — zero React / DOM imports.
 */

import type { Document, Element, Node } from '@xmldom/xmldom';
import {
  OpcPackage,
  normalizePartPath,
} from '../../../formats/vsdx/opcPackage';
import type {
  SBorderStyle,
  SCell,
  SCellAlignment,
  SCellBorderSide,
  SCellBorders,
  SCellFill,
  SCellFont,
  SCellStyle,
  SCellValueType,
  SColMeta,
  SMergedRange,
  SNamedRange,
  SParseWarning,
  SPrintSetup,
  SRowMeta,
  SWorkbook,
  SWorksheet,
  WorkbookSourceFormat,
} from '../../../../types/sheets';
import {
  cellKey,
  parseA1,
  parseRangeA1,
  shiftFormulaRefs,
} from '../../cellAddress';
import {
  DEFAULT_CELL_STYLE,
  DEFAULT_STYLE_ID,
  getBaseWorkbookTitle,
} from '../../workbookFactory';
import {
  DEFAULT_THEME_COLORS,
  INDEXED_COLORS,
  applyColorTint,
  getBuiltinNumFmt,
  normalizeArgbToHex,
} from './builtinFormats';
import { parseWorksheetDrawing } from './drawingReader';

const REL_OFFICE_DOC_SUFFIX = '/officeDocument';
const REL_HYPERLINK_SUFFIX = '/hyperlink';
const REL_DRAWING_SUFFIX = '/drawing';
const REL_RID_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const MACRO_CONTENT_TYPE_RE = /macroEnabled/i;

function isElement(node: Node): node is Element {
  return node.nodeType === 1;
}

function childElements(parent: Element, localName?: string): Element[] {
  const out: Element[] = [];
  const list = parent.childNodes;
  for (let i = 0; i < list.length; i += 1) {
    const node = list.item(i);
    if (!node || !isElement(node)) continue;
    if (!localName || node.localName === localName || node.tagName === localName) {
      out.push(node);
    }
  }
  return out;
}

function firstChildElement(parent: Element, localName: string): Element | undefined {
  const list = parent.childNodes;
  for (let i = 0; i < list.length; i += 1) {
    const node = list.item(i);
    if (!node || !isElement(node)) continue;
    if (node.localName === localName || node.tagName === localName) {
      return node;
    }
  }
  return undefined;
}

function getRelId(el: Element): string | null {
  return (
    el.getAttributeNS(REL_RID_NS, 'id') ||
    el.getAttribute('r:id') ||
    el.getAttribute('id') ||
    null
  );
}

function parseBoolAttr(raw: string | null | undefined, defaultVal = false): boolean {
  if (raw === null || raw === undefined || raw === '') return defaultVal;
  return raw === '1' || raw.toLowerCase() === 'true';
}

function parseNumAttr(raw: string | null | undefined): number | undefined {
  if (raw === null || raw === undefined || raw.trim() === '') return undefined;
  const n = Number(raw);
  return Number.isFinite(n) ? n : undefined;
}

function collectTextRecursive(el: Element): string {
  let out = '';
  const children = el.childNodes;
  for (let i = 0; i < children.length; i += 1) {
    const node = children.item(i);
    if (!node) continue;
    if (node.nodeType === 3 || node.nodeType === 4) {
      out += node.nodeValue ?? '';
    } else if (isElement(node)) {
      if (node.localName === 'rPh') continue; // skip phonetic guide ruby text
      out += collectTextRecursive(node);
    }
  }
  return out;
}

function parseThemeColors(pkg: OpcPackage, themePartPath: string): string[] {
  const palette = DEFAULT_THEME_COLORS.slice();
  let doc: Document | undefined;
  try {
    doc = pkg.getXml(themePartPath);
  } catch {
    return palette;
  }
  const root = doc?.documentElement;
  if (!root) return palette;

  // Locate <a:clrScheme>
  const queue: Element[] = [root];
  let clrScheme: Element | undefined;
  while (queue.length > 0 && !clrScheme) {
    const curr = queue.shift()!;
    if (curr.localName === 'clrScheme') {
      clrScheme = curr;
      break;
    }
    for (const child of childElements(curr)) {
      queue.push(child);
    }
  }
  if (!clrScheme) return palette;

  // OOXML theme slot mapping: 0=lt1, 1=dk1, 2=lt2, 3=dk2, 4..9=accent1..6, 10=hlink, 11=folHlink
  const slotNames = [
    'lt1', 'dk1', 'lt2', 'dk2',
    'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6',
    'hlink', 'folHlink',
  ];
  slotNames.forEach((slotName, idx) => {
    const slotEl = firstChildElement(clrScheme!, slotName);
    if (!slotEl) return;
    const srgb = firstChildElement(slotEl, 'srgbClr');
    const sys = firstChildElement(slotEl, 'sysClr');
    const hex =
      normalizeArgbToHex(srgb?.getAttribute('val')) ??
      normalizeArgbToHex(sys?.getAttribute('lastClr')) ??
      normalizeArgbToHex(sys?.getAttribute('val'));
    if (hex) palette[idx] = hex;
  });

  return palette;
}

function resolveColorElement(el: Element | undefined, themeColors: readonly string[]): string | undefined {
  if (!el) return undefined;
  const rgb = el.getAttribute('rgb');
  const indexed = el.getAttribute('indexed');
  const theme = el.getAttribute('theme');
  const tint = parseNumAttr(el.getAttribute('tint'));

  let base: string | undefined;
  if (rgb) {
    base = normalizeArgbToHex(rgb);
  } else if (theme !== null && theme !== '') {
    const idx = Number(theme);
    if (Number.isInteger(idx) && idx >= 0 && idx < themeColors.length) {
      base = themeColors[idx];
    }
  } else if (indexed !== null && indexed !== '') {
    const idx = Number(indexed);
    if (idx === 65) {
      base = '#FFFFFF';
    } else if (Number.isInteger(idx) && idx >= 0 && idx < INDEXED_COLORS.length) {
      base = INDEXED_COLORS[idx];
    }
  }

  if (base && tint !== undefined && tint !== 0) {
    return applyColorTint(base, tint);
  }
  return base;
}

function mapBorderStyle(
  raw: string | null | undefined,
): { style: SBorderStyle; weight?: 'thin' | 'medium' | 'thick' } | undefined {
  if (!raw || raw === 'none') return undefined;
  switch (raw) {
    case 'hair':
      return { style: 'hair', weight: 'thin' };
    case 'thin':
      return { style: 'thin', weight: 'thin' };
    case 'medium':
      return { style: 'medium', weight: 'medium' };
    case 'thick':
      return { style: 'thick', weight: 'thick' };
    case 'dashed':
      return { style: 'dashed', weight: 'thin' };
    case 'mediumDashed':
      return { style: 'dashed', weight: 'medium' };
    case 'dotted':
      return { style: 'dotted', weight: 'thin' };
    case 'double':
      return { style: 'double', weight: 'thin' };
    case 'dashDot':
      return { style: 'dashDot', weight: 'thin' };
    case 'mediumDashDot':
      return { style: 'dashDot', weight: 'medium' };
    case 'dashDotDot':
      return { style: 'dashDotDot', weight: 'thin' };
    case 'mediumDashDotDot':
      return { style: 'dashDotDot', weight: 'medium' };
    case 'slantDashDot':
      return { style: 'slantDashDot', weight: 'medium' };
    default:
      return { style: 'thin', weight: 'thin' };
  }
}

function parseSharedStrings(pkg: OpcPackage, partPath: string): string[] {
  const doc = pkg.getXml(partPath);
  const root = doc?.documentElement;
  if (!root) return [];

  const result: string[] = [];
  for (const si of childElements(root, 'si')) {
    const directT = firstChildElement(si, 't');
    if (directT) {
      result.push(collectTextRecursive(directT));
      continue;
    }
    let richText = '';
    for (const r of childElements(si, 'r')) {
      const t = firstChildElement(r, 't');
      if (t) {
        richText += collectTextRecursive(t);
      }
    }
    result.push(richText);
  }
  return result;
}

function parseStyles(
  pkg: OpcPackage,
  partPath: string,
  themeColors: readonly string[],
): SCellStyle[] {
  const doc = pkg.getXml(partPath);
  const root = doc?.documentElement;
  if (!root) {
    return [{ ...DEFAULT_CELL_STYLE, font: DEFAULT_CELL_STYLE.font ? { ...DEFAULT_CELL_STYLE.font } : undefined }];
  }

  // 1. Custom number formats
  const numFmts = new Map<number, string>();
  const numFmtsEl = firstChildElement(root, 'numFmts');
  if (numFmtsEl) {
    for (const nf of childElements(numFmtsEl, 'numFmt')) {
      const id = parseNumAttr(nf.getAttribute('numFmtId'));
      const code = nf.getAttribute('formatCode');
      if (id !== undefined && code !== null) {
        numFmts.set(id, code);
      }
    }
  }

  // 2. Fonts
  const fonts: SCellFont[] = [];
  const fontsEl = firstChildElement(root, 'fonts');
  if (fontsEl) {
    for (const fontEl of childElements(fontsEl, 'font')) {
      const font: SCellFont = {};
      const nameEl = firstChildElement(fontEl, 'name');
      if (nameEl?.getAttribute('val')) font.family = nameEl.getAttribute('val')!;
      const szEl = firstChildElement(fontEl, 'sz');
      const sz = parseNumAttr(szEl?.getAttribute('val'));
      if (sz !== undefined) font.size = sz;

      const bEl = firstChildElement(fontEl, 'b');
      if (bEl && parseBoolAttr(bEl.getAttribute('val'), true)) font.bold = true;
      const iEl = firstChildElement(fontEl, 'i');
      if (iEl && parseBoolAttr(iEl.getAttribute('val'), true)) font.italic = true;
      const uEl = firstChildElement(fontEl, 'u');
      if (uEl && uEl.getAttribute('val') !== 'none') font.underline = true;
      const sEl = firstChildElement(fontEl, 'strike');
      if (sEl && parseBoolAttr(sEl.getAttribute('val'), true)) font.strike = true;

      const color = resolveColorElement(firstChildElement(fontEl, 'color'), themeColors);
      if (color) font.color = color;
      fonts.push(font);
    }
  }

  // 3. Fills
  const fills: Array<SCellFill | undefined> = [];
  const fillsEl = firstChildElement(root, 'fills');
  if (fillsEl) {
    for (const fillEl of childElements(fillsEl, 'fill')) {
      const pat = firstChildElement(fillEl, 'patternFill');
      if (!pat) {
        fills.push(undefined);
        continue;
      }
      const patType = pat.getAttribute('patternType');
      if (!patType || patType === 'none') {
        fills.push(undefined);
        continue;
      }
      if (patType === 'solid') {
        const fg = resolveColorElement(firstChildElement(pat, 'fgColor'), themeColors);
        if (fg) {
          fills.push({ pattern: 'solid', color: fg });
          continue;
        }
      }
      fills.push(undefined);
    }
  }

  // 4. Borders
  const borders: Array<SCellBorders | undefined> = [];
  const bordersEl = firstChildElement(root, 'borders');
  if (bordersEl) {
    for (const borderEl of childElements(bordersEl, 'border')) {
      const b: SCellBorders = {};
      let hasAny = false;
      for (const side of ['top', 'right', 'bottom', 'left'] as const) {
        const sideEl =
          firstChildElement(borderEl, side) ??
          (side === 'left'
            ? firstChildElement(borderEl, 'start')
            : side === 'right'
              ? firstChildElement(borderEl, 'end')
              : undefined);
        if (!sideEl) continue;
        const parsed = mapBorderStyle(sideEl.getAttribute('style'));
        if (!parsed) continue;
        const color = resolveColorElement(firstChildElement(sideEl, 'color'), themeColors);
        const def: SCellBorderSide = {
          style: parsed.style,
          ...(parsed.weight ? { weight: parsed.weight } : {}),
          ...(color ? { color } : {}),
        };
        b[side] = def;
        hasAny = true;
      }
      borders.push(hasAny ? b : undefined);
    }
  }

  // 4b. CellStyleXfs (parent style definitions for border inheritance)
  const styleXfBorderIds: number[] = [];
  const styleXfsEl = firstChildElement(root, 'cellStyleXfs');
  if (styleXfsEl) {
    for (const sxf of childElements(styleXfsEl, 'xf')) {
      const applyBorderRaw = sxf.getAttribute('applyBorder');
      if (applyBorderRaw !== null && !parseBoolAttr(applyBorderRaw, true)) {
        styleXfBorderIds.push(-1);
      } else {
        styleXfBorderIds.push(parseNumAttr(sxf.getAttribute('borderId')) ?? 0);
      }
    }
  }

  // 5. CellXfs
  const styles: SCellStyle[] = [];
  const xfsEl = firstChildElement(root, 'cellXfs');
  if (xfsEl) {
    let idx = 0;
    for (const xf of childElements(xfsEl, 'xf')) {
      const id = idx === 0 ? DEFAULT_STYLE_ID : `s${idx}`;
      const numFmtId = parseNumAttr(xf.getAttribute('numFmtId')) ?? 0;
      const numFmt = numFmts.get(numFmtId) ?? getBuiltinNumFmt(numFmtId) ?? 'General';
      const fontId = parseNumAttr(xf.getAttribute('fontId')) ?? 0;
      const fillId = parseNumAttr(xf.getAttribute('fillId')) ?? 0;
      const borderId = parseNumAttr(xf.getAttribute('borderId')) ?? 0;
      const xfId = parseNumAttr(xf.getAttribute('xfId'));
      const applyBorderRaw = xf.getAttribute('applyBorder');

      let effectiveBorderId = 0;
      if (borderId > 0) {
        effectiveBorderId = borderId;
      } else if (applyBorderRaw !== null && parseBoolAttr(applyBorderRaw, true)) {
        effectiveBorderId = 0;
      } else if (
        xfId !== undefined &&
        xfId >= 0 &&
        xfId < styleXfBorderIds.length &&
        styleXfBorderIds[xfId] > 0
      ) {
        effectiveBorderId = styleXfBorderIds[xfId];
      }

      const style: SCellStyle = {
        id,
        numFmtId,
        numFmt,
      };
      if (fonts[fontId] && Object.keys(fonts[fontId]).length > 0) {
        style.font = { ...fonts[fontId] };
      }
      if (fills[fillId]) {
        style.fill = { ...fills[fillId]! };
      }
      if (effectiveBorderId >= 0 && borders[effectiveBorderId]) {
        style.borders = { ...borders[effectiveBorderId]! };
      }

      const alignEl = firstChildElement(xf, 'alignment');
      if (alignEl) {
        const alignment: SCellAlignment = {};
        const h = alignEl.getAttribute('horizontal');
        if (h === 'left' || h === 'center' || h === 'right' || h === 'justify') {
          alignment.horizontal = h;
        }
        const v = alignEl.getAttribute('vertical');
        if (v === 'top' || v === 'bottom') {
          alignment.vertical = v;
        } else if (v === 'center') {
          alignment.vertical = 'middle';
        }
        if (parseBoolAttr(alignEl.getAttribute('wrapText'))) {
          alignment.wrapText = true;
        }
        const indent = parseNumAttr(alignEl.getAttribute('indent'));
        if (indent !== undefined && indent > 0) alignment.indent = indent;
        const rot = parseNumAttr(alignEl.getAttribute('textRotation'));
        if (rot !== undefined && rot !== 0) alignment.textRotation = rot;
        if (Object.keys(alignment).length > 0) {
          style.alignment = alignment;
        }
      }

      styles.push(style);
      idx += 1;
    }
  }

  if (styles.length === 0) {
    styles.push({
      ...DEFAULT_CELL_STYLE,
      font: DEFAULT_CELL_STYLE.font ? { ...DEFAULT_CELL_STYLE.font } : undefined,
    });
  }

  return styles;
}

function parseCoreMetadata(
  pkg: OpcPackage,
): { title?: string; subject?: string; creator?: string; createdAt?: string; modifiedAt?: string } {
  const doc = pkg.getXml('docProps/core.xml');
  const root = doc?.documentElement;
  if (!root) return {};
  const get = (name: string): string | undefined => {
    const el = firstChildElement(root, name);
    const text = el ? collectTextRecursive(el).trim() : '';
    return text || undefined;
  };
  return {
    title: get('title'),
    subject: get('subject'),
    creator: get('creator'),
    createdAt: get('created'),
    modifiedAt: get('modified'),
  };
}

interface SharedFormulaMaster {
  baseRow: number;
  baseCol: number;
  formula: string;
}

function parseWorksheet(
  pkg: OpcPackage,
  sheetPartPath: string,
  meta: {
    id: string;
    name: string;
    sheetId: number;
    rId?: string;
    hidden?: boolean;
  },
  sharedStrings: readonly string[],
  stylesList: readonly SCellStyle[],
  themeColors: readonly string[],
  warnings: SParseWarning[],
): SWorksheet {
  const ws: SWorksheet = {
    id: meta.id,
    name: meta.name,
    sheetId: meta.sheetId,
    rId: meta.rId,
    hidden: meta.hidden,
    xmlPath: sheetPartPath,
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

  let doc: Document | undefined;
  try {
    doc = pkg.getXml(sheetPartPath);
  } catch (err) {
    warnings.push({
      code: 'XLSX_SHEET_XML',
      message: `Failed to parse worksheet XML: ${err instanceof Error ? err.message : String(err)}`,
      context: sheetPartPath,
    });
    return ws;
  }
  const root = doc?.documentElement;
  if (!root) return ws;

  // Sheet properties (tabColor)
  const sheetPr = firstChildElement(root, 'sheetPr');
  if (sheetPr) {
    const tabColor = resolveColorElement(firstChildElement(sheetPr, 'tabColor'), themeColors);
    if (tabColor) ws.tabColor = tabColor;
  }

  // Sheet views (gridlines, headings, frozen panes)
  const sheetViewsEl = firstChildElement(root, 'sheetViews');
  const sheetViewEl = sheetViewsEl ? firstChildElement(sheetViewsEl, 'sheetView') : undefined;
  if (sheetViewEl) {
    const gridAttr = sheetViewEl.getAttribute('showGridLines');
    if (gridAttr !== null && gridAttr !== '') {
      ws.showGridlines = parseBoolAttr(gridAttr, true);
    }
    const headAttr = sheetViewEl.getAttribute('showRowColHeaders');
    if (headAttr !== null && headAttr !== '') {
      ws.showHeadings = parseBoolAttr(headAttr, true);
    }
    const paneEl = firstChildElement(sheetViewEl, 'pane');
    if (paneEl) {
      const state = paneEl.getAttribute('state');
      if (state === 'frozen' || state === 'frozenSplit') {
        const ySplit = parseNumAttr(paneEl.getAttribute('ySplit'));
        const xSplit = parseNumAttr(paneEl.getAttribute('xSplit'));
        if (ySplit !== undefined && ySplit > 0) ws.frozenRows = Math.round(ySplit);
        if (xSplit !== undefined && xSplit > 0) ws.frozenCols = Math.round(xSplit);
      }
    }
  }

  // Default widths/heights
  const formatPr = firstChildElement(root, 'sheetFormatPr');
  if (formatPr) {
    const defColW = parseNumAttr(formatPr.getAttribute('defaultColWidth'));
    if (defColW !== undefined && defColW > 0) ws.defaultColWidth = defColW;
    const defRowH = parseNumAttr(formatPr.getAttribute('defaultRowHeight'));
    if (defRowH !== undefined && defRowH > 0) ws.defaultRowHeight = defRowH;
  }

  // Column metadata
  const colsEl = firstChildElement(root, 'cols');
  if (colsEl) {
    for (const colEl of childElements(colsEl, 'col')) {
      const min = parseNumAttr(colEl.getAttribute('min'));
      const max = parseNumAttr(colEl.getAttribute('max'));
      if (min === undefined || max === undefined) continue;
      const width = parseNumAttr(colEl.getAttribute('width'));
      const hidden = parseBoolAttr(colEl.getAttribute('hidden'));
      const colStyleIdx = parseNumAttr(colEl.getAttribute('style'));
      const colStyleId =
        colStyleIdx !== undefined && colStyleIdx > 0 && colStyleIdx < stylesList.length
          ? stylesList[colStyleIdx].id
          : undefined;
      const clampedMax = Math.min(max, min + 512); // avoid runaway ranges like 1..16384
      for (let c = Math.max(1, min); c <= clampedMax; c += 1) {
        const colIdx = c - 1;
        const entry: SColMeta = {};
        if (width !== undefined && width > 0) entry.width = width;
        if (hidden) entry.hidden = true;
        if (colStyleId) entry.styleId = colStyleId;
        if (Object.keys(entry).length > 0) {
          ws.colMeta[colIdx] = entry;
        }
      }
    }
  }

  // Sheet data rows & cells
  const sharedFormulas = new Map<string, SharedFormulaMaster>();
  const sheetDataEl = firstChildElement(root, 'sheetData');
  let maxRow = 0;
  let maxCol = 0;

  if (sheetDataEl) {
    let implicitRowIdx = 0;
    for (const rowEl of childElements(sheetDataEl, 'row')) {
      const rAttr = parseNumAttr(rowEl.getAttribute('r'));
      const rowIdx = rAttr !== undefined && rAttr >= 1 ? Math.round(rAttr) - 1 : implicitRowIdx;
      implicitRowIdx = rowIdx + 1;

      const rowHeight = parseNumAttr(rowEl.getAttribute('ht'));
      const rowHidden = parseBoolAttr(rowEl.getAttribute('hidden'));
      const customFormatAttr = rowEl.getAttribute('customFormat');
      const rowCustomFormat =
        customFormatAttr === null ? true : parseBoolAttr(customFormatAttr, true);
      const rowStyleIdx = rowCustomFormat ? parseNumAttr(rowEl.getAttribute('s')) : undefined;
      const rowStyleId =
        rowStyleIdx !== undefined && rowStyleIdx > 0 && rowStyleIdx < stylesList.length
          ? stylesList[rowStyleIdx].id
          : undefined;
      if ((rowHeight !== undefined && rowHeight > 0) || rowHidden || rowStyleId) {
        const metaEntry: SRowMeta = {};
        if (rowHeight !== undefined && rowHeight > 0) metaEntry.height = rowHeight;
        if (rowHidden) metaEntry.hidden = true;
        if (rowStyleId) metaEntry.styleId = rowStyleId;
        ws.rowMeta[rowIdx] = metaEntry;
      }

      let implicitColIdx = 0;
      for (const cEl of childElements(rowEl, 'c')) {
        const refAttr = cEl.getAttribute('r');
        let cellRow = rowIdx;
        let cellCol = implicitColIdx;
        if (refAttr) {
          const parsedRef = parseA1(refAttr);
          if (parsedRef) {
            cellRow = parsedRef.row;
            cellCol = parsedRef.col;
          } else {
            warnings.push({
              code: 'XLSX_CELL_REF',
              message: `Skipped cell with invalid reference "${refAttr}"`,
              context: sheetPartPath,
            });
            continue;
          }
        }
        implicitColIdx = cellCol + 1;

        const styleIdxRaw = parseNumAttr(cEl.getAttribute('s'));
        const styleId =
          styleIdxRaw !== undefined && styleIdxRaw > 0 && styleIdxRaw < stylesList.length
            ? stylesList[styleIdxRaw].id
            : undefined;

        const cellTypeAttr = cEl.getAttribute('t') ?? 'n';
        const fEl = firstChildElement(cEl, 'f');
        const vEl = firstChildElement(cEl, 'v');
        const isEl = firstChildElement(cEl, 'is');

        let formula: string | undefined;
        if (fEl) {
          const fType = fEl.getAttribute('t');
          const si = fEl.getAttribute('si');
          const rawF = collectTextRecursive(fEl);
          if (fType === 'shared' && si !== null) {
            if (rawF.trim() !== '') {
              sharedFormulas.set(si, { baseRow: cellRow, baseCol: cellCol, formula: rawF });
              formula = rawF;
            } else {
              const master = sharedFormulas.get(si);
              if (master) {
                formula = shiftFormulaRefs(
                  master.formula,
                  cellRow - master.baseRow,
                  cellCol - master.baseCol,
                );
              }
            }
          } else if (rawF.trim() !== '') {
            formula = rawF;
          }
        }

        const rawV = vEl ? collectTextRecursive(vEl) : null;
        let value: SCell['value'] = null;
        let type: SCellValueType = 'empty';

        if (cellTypeAttr === 's') {
          const ssIdx = rawV !== null ? Number(rawV) : NaN;
          if (Number.isInteger(ssIdx) && ssIdx >= 0 && ssIdx < sharedStrings.length) {
            value = sharedStrings[ssIdx];
            type = 'string';
          }
        } else if (cellTypeAttr === 'inlineStr') {
          if (isEl) {
            const directT = firstChildElement(isEl, 't');
            if (directT) {
              value = collectTextRecursive(directT);
            } else {
              let rich = '';
              for (const r of childElements(isEl, 'r')) {
                const t = firstChildElement(r, 't');
                if (t) rich += collectTextRecursive(t);
              }
              value = rich;
            }
            type = 'string';
          }
        } else if (cellTypeAttr === 'str') {
          if (rawV !== null) {
            value = rawV;
            type = 'string';
          }
        } else if (cellTypeAttr === 'b') {
          if (rawV !== null) {
            value = rawV === '1' || rawV.toLowerCase() === 'true';
            type = 'boolean';
          }
        } else if (cellTypeAttr === 'e') {
          if (rawV !== null) {
            value = rawV;
            type = 'error';
          }
        } else if (rawV !== null && rawV.trim() !== '') {
          const num = Number(rawV);
          if (Number.isFinite(num)) {
            value = num;
            type = 'number';
          } else {
            value = rawV;
            type = 'string';
          }
        }

        if (type === 'empty' && formula === undefined && !styleId) {
          continue;
        }

        const cell: SCell = { value, type };
        if (formula !== undefined) cell.formula = formula;
        if (styleId) cell.styleId = styleId;

        ws.cells[cellKey(cellRow, cellCol)] = cell;
        if (cellRow + 1 > maxRow) maxRow = cellRow + 1;
        if (cellCol + 1 > maxCol) maxCol = cellCol + 1;
      }
    }
  }

  // Merged cells
  const mergeCellsEl = firstChildElement(root, 'mergeCells');
  if (mergeCellsEl) {
    for (const mcEl of childElements(mergeCellsEl, 'mergeCell')) {
      const ref = mcEl.getAttribute('ref');
      if (!ref) continue;
      const range = parseRangeA1(ref);
      if (range) {
        ws.merges.push(range as SMergedRange);
        if (range.endRow + 1 > maxRow) maxRow = range.endRow + 1;
        if (range.endCol + 1 > maxCol) maxCol = range.endCol + 1;
      }
    }
  }

  // Hyperlinks
  const hyperlinksEl = firstChildElement(root, 'hyperlinks');
  if (hyperlinksEl) {
    for (const hl of childElements(hyperlinksEl, 'hyperlink')) {
      const ref = hl.getAttribute('ref');
      if (!ref) continue;
      const range = parseRangeA1(ref);
      if (!range) continue;
      const rId = getRelId(hl);
      const location = hl.getAttribute('location');
      const target = rId ? pkg.resolveRelationshipTarget(sheetPartPath, rId) : location ?? undefined;
      if (!target) continue;
      const k = cellKey(range.startRow, range.startCol);
      const existing = ws.cells[k];
      if (existing) {
        existing.hyperlink = target;
      } else {
        ws.cells[k] = { value: null, type: 'empty', hyperlink: target };
      }
    }
  }

  // Print setup & margins
  const pageSetupEl = firstChildElement(root, 'pageSetup');
  const pageMarginsEl = firstChildElement(root, 'pageMargins');
  const printOptionsEl = firstChildElement(root, 'printOptions');
  if (pageSetupEl || pageMarginsEl || printOptionsEl) {
    const setup: SPrintSetup = {};
    if (pageSetupEl) {
      const orient = pageSetupEl.getAttribute('orientation');
      if (orient === 'portrait' || orient === 'landscape') setup.orientation = orient;
      setup.paperSize = parseNumAttr(pageSetupEl.getAttribute('paperSize'));
      setup.scale = parseNumAttr(pageSetupEl.getAttribute('scale'));
      setup.fitToWidth = parseNumAttr(pageSetupEl.getAttribute('fitToWidth'));
      setup.fitToHeight = parseNumAttr(pageSetupEl.getAttribute('fitToHeight'));
    }
    if (pageMarginsEl) {
      setup.marginTop = parseNumAttr(pageMarginsEl.getAttribute('top'));
      setup.marginBottom = parseNumAttr(pageMarginsEl.getAttribute('bottom'));
      setup.marginLeft = parseNumAttr(pageMarginsEl.getAttribute('left'));
      setup.marginRight = parseNumAttr(pageMarginsEl.getAttribute('right'));
    }
    if (printOptionsEl) {
      if (printOptionsEl.getAttribute('gridLines') !== null) {
        setup.gridLines = parseBoolAttr(printOptionsEl.getAttribute('gridLines'));
      }
      if (printOptionsEl.getAttribute('headings') !== null) {
        setup.headings = parseBoolAttr(printOptionsEl.getAttribute('headings'));
      }
      if (printOptionsEl.getAttribute('horizontalCentered') !== null) {
        setup.horizontalCentered = parseBoolAttr(printOptionsEl.getAttribute('horizontalCentered'));
      }
      if (printOptionsEl.getAttribute('verticalCentered') !== null) {
        setup.verticalCentered = parseBoolAttr(printOptionsEl.getAttribute('verticalCentered'));
      }
    }
    ws.printSetup = setup;
  }

  // Keep external hyperlink relationship lookup warning-free
  const sheetRels = pkg.getRelationships(sheetPartPath);
  void sheetRels.filter((r) => r.type.endsWith(REL_HYPERLINK_SUFFIX));

  // Discover worksheet drawings from BOTH explicit <drawing r:id="..."/> elements
  // AND worksheet .rels relationships ending in "/drawing" (excludes "/vmlDrawing").
  // Some archives (e.g., previously re-saved templates.xlsx) omit <drawing> in sheet XML
  // while keeping the /drawing relationship and xl/drawings/drawing*.xml part intact.
  const drawingCandidates: Array<{ path: string; relId?: string }> = [];
  const seenDrawingPaths = new Set<string>();
  const addDrawingCandidate = (rawTarget: string | undefined, relId?: string) => {
    if (!rawTarget) return;
    const normalized = normalizePartPath(rawTarget);
    if (seenDrawingPaths.has(normalized)) return;
    seenDrawingPaths.add(normalized);
    drawingCandidates.push({ path: normalized, relId });
  };

  for (const drawEl of childElements(root, 'drawing')) {
    const drawRelId = getRelId(drawEl) ?? undefined;
    const drawTarget = drawRelId
      ? pkg.resolveRelationshipTarget(sheetPartPath, drawRelId)
      : undefined;
    addDrawingCandidate(drawTarget, drawRelId);
  }
  for (const rel of sheetRels) {
    if (rel.type.endsWith(REL_DRAWING_SUFFIX)) {
      const drawTarget = pkg.resolveRelationshipTarget(sheetPartPath, rel.id);
      addDrawingCandidate(drawTarget, rel.id);
    }
  }

  const parsedDrawings = [];
  for (const cand of drawingCandidates) {
    if (!pkg.hasPart(cand.path)) continue;
    if (!ws.drawingPath) {
      ws.drawingPath = cand.path;
      ws.drawingRelId = cand.relId;
    }
    const shapes = parseWorksheetDrawing(pkg, cand.path, themeColors, warnings);
    for (const shape of shapes) {
      parsedDrawings.push(shape);
      if (shape.anchor.type === 'twoCell') {
        maxRow = Math.max(maxRow, shape.anchor.from.row + 1, shape.anchor.to.row + 1);
        maxCol = Math.max(maxCol, shape.anchor.from.col + 1, shape.anchor.to.col + 1);
      } else if (shape.anchor.type === 'oneCell') {
        maxRow = Math.max(maxRow, shape.anchor.from.row + 1);
        maxCol = Math.max(maxCol, shape.anchor.from.col + 1);
      }
    }
  }
  if (parsedDrawings.length > 0) {
    ws.drawings = parsedDrawings;
  }

  ws.rowCount = Math.max(100, maxRow);
  ws.colCount = Math.max(26, maxCol);
  return ws;
}

/**
 * Reads an Excel `.xlsx` or `.xlsm` OPC archive into a canonical `SWorkbook`.
 * Preserves the raw archive bytes so untouched parts (including opaque
 * `xl/vbaProject.bin`, themes, charts, drawings, media, customXml) survive
 * round-trip save byte-for-byte.
 */
export async function readXlsxBytes(bytes: Uint8Array, fileName: string): Promise<SWorkbook> {
  const pkg = await OpcPackage.fromBytes(bytes);
  const warnings: SParseWarning[] = [];

  // Detect workbook main part from root rels
  const rootRels = pkg.getRelationships('');
  const officeRel = rootRels.find((r) => r.type.endsWith(REL_OFFICE_DOC_SUFFIX));
  const workbookPartPath = officeRel
    ? pkg.resolveRelationshipTarget('', officeRel.id) ?? 'xl/workbook.xml'
    : 'xl/workbook.xml';

  const workbookDoc = pkg.getXml(workbookPartPath);
  const workbookRoot = workbookDoc?.documentElement;
  if (!workbookRoot) {
    throw new Error(`Invalid workbook package: missing "${workbookPartPath}".`);
  }

  const contentTypes = pkg.getContentTypes();
  const hasVbaBinary = pkg.listParts().some((p) => /vbaProject\.bin$/i.test(p));
  const mainContentType = contentTypes.overrides[normalizePartPath(workbookPartPath)] ?? '';
  const hasMacros =
    hasVbaBinary ||
    MACRO_CONTENT_TYPE_RE.test(mainContentType) ||
    /\.xlsm$/i.test(fileName);

  const sourceFormat: WorkbookSourceFormat =
    hasMacros || /\.xlsm$/i.test(fileName) ? 'xlsm' : 'xlsx';

  const wbRels = pkg.getRelationships(workbookPartPath);
  const themeRel = wbRels.find((r) => r.type.endsWith('/theme'));
  const themePath = themeRel
    ? pkg.resolveRelationshipTarget(workbookPartPath, themeRel.id) ?? 'xl/theme/theme1.xml'
    : 'xl/theme/theme1.xml';
  const themeColors = pkg.hasPart(themePath)
    ? parseThemeColors(pkg, themePath)
    : DEFAULT_THEME_COLORS.slice();

  const ssRel = wbRels.find((r) => r.type.endsWith('/sharedStrings'));
  const ssPath = ssRel
    ? pkg.resolveRelationshipTarget(workbookPartPath, ssRel.id) ?? 'xl/sharedStrings.xml'
    : 'xl/sharedStrings.xml';
  const sharedStrings = pkg.hasPart(ssPath) ? parseSharedStrings(pkg, ssPath) : [];

  const stylesRel = wbRels.find((r) => r.type.endsWith('/styles'));
  const stylesPath = stylesRel
    ? pkg.resolveRelationshipTarget(workbookPartPath, stylesRel.id) ?? 'xl/styles.xml'
    : 'xl/styles.xml';
  const stylesList = pkg.hasPart(stylesPath)
    ? parseStyles(pkg, stylesPath, themeColors)
    : [{ ...DEFAULT_CELL_STYLE, font: DEFAULT_CELL_STYLE.font ? { ...DEFAULT_CELL_STYLE.font } : undefined }];

  const stylesMap: Record<string, SCellStyle> = {};
  for (const st of stylesList) {
    stylesMap[st.id] = st;
  }

  // Workbook properties (date1904)
  const wbPr = firstChildElement(workbookRoot, 'workbookPr');
  const date1904 = wbPr ? parseBoolAttr(wbPr.getAttribute('date1904')) : false;

  // Sheets
  const sheetsEl = firstChildElement(workbookRoot, 'sheets');
  const sheets: SWorksheet[] = [];
  const regeneratedParts = new Set<string>([
    normalizePartPath(workbookPartPath),
    normalizePartPath(ssPath),
    normalizePartPath(stylesPath),
    'docProps/core.xml',
  ]);

  if (sheetsEl) {
    let idx = 1;
    for (const sEl of childElements(sheetsEl, 'sheet')) {
      const name = sEl.getAttribute('name') || `Sheet${idx}`;
      const sheetId = parseNumAttr(sEl.getAttribute('sheetId')) ?? idx;
      const rId = getRelId(sEl) ?? undefined;
      const stateAttr = sEl.getAttribute('state');
      const hidden = stateAttr === 'hidden' || stateAttr === 'veryHidden';
      const target = rId ? pkg.resolveRelationshipTarget(workbookPartPath, rId) : undefined;
      const wsId = `ws-xlsx-${sheetId}-${idx}`;

      if (!target || !pkg.hasPart(target)) {
        warnings.push({
          code: 'XLSX_MISSING_SHEET',
          message: `Worksheet "${name}" target "${target ?? rId ?? ''}" not found.`,
          context: name,
        });
        idx += 1;
        continue;
      }

      regeneratedParts.add(normalizePartPath(target));
      sheets.push(
        parseWorksheet(
          pkg,
          target,
          { id: wsId, name, sheetId, rId, hidden },
          sharedStrings,
          stylesList,
          themeColors,
          warnings,
        ),
      );
      idx += 1;
    }
  }

  if (sheets.length === 0) {
    warnings.push({
      code: 'XLSX_EMPTY',
      message: 'Workbook contained no readable worksheets; created blank Sheet1.',
    });
    sheets.push({
      id: 'ws-xlsx-1',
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

  // Named ranges
  const namedRanges: SNamedRange[] = [];
  const definedNamesEl = firstChildElement(workbookRoot, 'definedNames');
  if (definedNamesEl) {
    for (const dn of childElements(definedNamesEl, 'definedName')) {
      const name = dn.getAttribute('name');
      const formula = collectTextRecursive(dn).trim();
      if (!name || !formula) continue;
      const localSheetId = parseNumAttr(dn.getAttribute('localSheetId'));
      const scopedSheet =
        localSheetId !== undefined && localSheetId >= 0 && localSheetId < sheets.length
          ? sheets[localSheetId].id
          : undefined;
      namedRanges.push({
        name,
        formula,
        sheetId: scopedSheet,
        comment: dn.getAttribute('comment') || undefined,
      });
    }
  }

  const coreMeta = parseCoreMetadata(pkg);
  const now = new Date().toISOString();

  const preservedParts = pkg
    .listParts()
    .filter((p) => !regeneratedParts.has(p) && p !== '[Content_Types].xml' && !p.endsWith('.rels'));

  const textWarnings = warnings.map((w) =>
    w.context ? `${w.message} (${w.context})` : w.message,
  );
  if (hasVbaBinary) {
    textWarnings.unshift(
      'Macro-enabled workbook (.xlsm): VBA execution is disabled, but xl/vbaProject.bin will be preserved on save.',
    );
  }

  return {
    id: `wb-${Date.now()}`,
    metadata: {
      fileName,
      title: coreMeta.title ?? getBaseWorkbookTitle(fileName),
      subject: coreMeta.subject,
      creator: coreMeta.creator,
      createdAt: coreMeta.createdAt ?? now,
      modifiedAt: coreMeta.modifiedAt ?? now,
      sourceFormat,
      byteSize: bytes.byteLength,
      hasMacros,
      legacyUpgradeRequired: false,
    },
    sheets,
    activeSheetId: sheets[0].id,
    styles: stylesMap,
    namedRanges,
    date1904,
    rawArchiveBytes: bytes.slice(),
    preservedParts,
    warnings: textWarnings,
    parseWarnings: warnings,
  };
}
