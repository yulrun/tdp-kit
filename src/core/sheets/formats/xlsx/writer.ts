/**
 * Lossless OPC XML writer for Excel `.xlsx` / `.xlsm` workbooks.
 * Preserves untouched OPC parts (including opaque `xl/vbaProject.bin`, themes,
 * drawings, charts, media, and customXml) when `workbook.rawArchiveBytes` is present.
 * Pure TypeScript — zero React / DOM imports.
 */

import {
  OpcPackage,
  getRelsPath,
  normalizePartPath,
  parseXml,
  type OpcRelationship,
} from '../../../formats/vsdx/opcPackage';
import type {
  SCellBorderSide,
  SCellStyle,
  SWorkbook,
  SWorksheet,
} from '../../../../types/sheets';
import {
  formatA1,
  formatRangeA1,
  parseCellKey,
} from '../../cellAddress';
import { getBorderSideWeight } from '../../styleUtils';
import {
  BUILTIN_NUM_FMTS,
  hexToArgb,
} from './builtinFormats';
import { buildWorksheetDrawingXml } from './drawingReader';

const SPREADSHEETML_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL_ATTR_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const REL_OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
const REL_WORKSHEET = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';
const REL_STYLES = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles';
const REL_SHARED_STRINGS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings';
const REL_DRAWING = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing';
const REL_CORE_PROPS = 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties';
const REL_VBA_PROJECT_RE = /vbaProject/i;

const CT_XLSX_MAIN = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
const CT_XLSM_MAIN = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml';
const CT_WORKSHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
const CT_STYLES = 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml';
const CT_SHARED_STRINGS = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml';
const CT_DRAWING = 'application/vnd.openxmlformats-officedocument.drawing+xml';
const CT_CORE_PROPS = 'application/vnd.openxmlformats-package.core-properties+xml';
const CT_VBA_PROJECT = 'application/vnd.ms-office.vbaProject';

const XML_HEADER = '<?xml version="1.0" encoding="utf-8" standalone="yes"?>';

function escapeXml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function escapeXmlText(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function findBuiltinNumFmtId(code: string): number | undefined {
  for (const [idStr, fmt] of Object.entries(BUILTIN_NUM_FMTS)) {
    if (fmt === code) return Number(idStr);
  }
  return undefined;
}

function mapBorderToOoxml(side: SCellBorderSide): string {
  const weight = getBorderSideWeight(side);
  switch (side.style) {
    case 'hair':
      return 'hair';
    case 'dashed':
      return weight === 'medium' || weight === 'thick' ? 'mediumDashed' : 'dashed';
    case 'dashDot':
      return weight === 'medium' || weight === 'thick' ? 'mediumDashDot' : 'dashDot';
    case 'dashDotDot':
      return weight === 'medium' || weight === 'thick' ? 'mediumDashDotDot' : 'dashDotDot';
    case 'slantDashDot':
      return 'slantDashDot';
    case 'thin':
    case 'medium':
    case 'thick':
    case 'dotted':
    case 'double':
      return side.style;
    default:
      return 'thin';
  }
}

interface BuiltStyles {
  xml: string;
  styleIdToXfIndex: Map<string, number>;
}

function buildStylesXml(stylesMap: Record<string, SCellStyle>): BuiltStyles {
  // Always ensure index 0 exists (Excel default Normal style)
  const orderedIds: string[] = [];
  if (stylesMap.s0) orderedIds.push('s0');
  for (const id of Object.keys(stylesMap)) {
    if (id !== 's0') orderedIds.push(id);
  }
  if (orderedIds.length === 0) orderedIds.push('s0');

  const styleIdToXfIndex = new Map<string, number>();

  const customNumFmts: Array<{ id: number; code: string }> = [];
  const customNumFmtLookup = new Map<string, number>();
  let nextCustomNumFmtId = 164;

  const fontXmlList: string[] = ['<font><sz val="11"/><name val="Calibri"/></font>'];
  const fontLookup = new Map<string, number>([['{"family":"Calibri","size":11}', 0]]);

  // ECMA-376 strictly requires fills[0] = none and fills[1] = gray125!
  const fillXmlList: string[] = [
    '<fill><patternFill patternType="none"/></fill>',
    '<fill><patternFill patternType="gray125"/></fill>',
  ];
  const fillLookup = new Map<string, number>();

  const borderXmlList: string[] = ['<border><left/><right/><top/><bottom/><diagonal/></border>'];
  const borderLookup = new Map<string, number>();

  const xfXmlList: string[] = [];

  for (let i = 0; i < orderedIds.length; i += 1) {
    const id = orderedIds[i];
    const st: SCellStyle = stylesMap[id] ?? { id, numFmt: 'General', numFmtId: 0 };
    styleIdToXfIndex.set(id, i);

    // NumFmt
    let numFmtId = 0;
    if (st.numFmt && st.numFmt !== 'General') {
      const builtin = findBuiltinNumFmtId(st.numFmt);
      if (builtin !== undefined) {
        numFmtId = builtin;
      } else if (customNumFmtLookup.has(st.numFmt)) {
        numFmtId = customNumFmtLookup.get(st.numFmt)!;
      } else {
        numFmtId = nextCustomNumFmtId++;
        customNumFmtLookup.set(st.numFmt, numFmtId);
        customNumFmts.push({ id: numFmtId, code: st.numFmt });
      }
    } else if (st.numFmtId !== undefined && st.numFmtId >= 0) {
      numFmtId = st.numFmtId;
    }

    // Font
    let fontId = 0;
    if (st.font) {
      const fontKey = JSON.stringify({
        family: st.font.family,
        size: st.font.size,
        bold: st.font.bold || undefined,
        italic: st.font.italic || undefined,
        underline: st.font.underline || undefined,
        strike: st.font.strike || undefined,
        color: st.font.color?.toUpperCase(),
      });
      if (fontLookup.has(fontKey)) {
        fontId = fontLookup.get(fontKey)!;
      } else {
        const parts: string[] = ['<font>'];
        if (st.font.bold) parts.push('<b/>');
        if (st.font.italic) parts.push('<i/>');
        if (st.font.underline) parts.push('<u/>');
        if (st.font.strike) parts.push('<strike/>');
        parts.push(`<sz val="${st.font.size ?? 11}"/>`);
        const argb = hexToArgb(st.font.color);
        if (argb) parts.push(`<color rgb="${argb}"/>`);
        parts.push(`<name val="${escapeXml(st.font.family ?? 'Calibri')}"/>`);
        parts.push('</font>');
        fontId = fontXmlList.length;
        fontXmlList.push(parts.join(''));
        fontLookup.set(fontKey, fontId);
      }
    }

    // Fill
    let fillId = 0;
    if (st.fill?.pattern === 'solid' && st.fill.color) {
      const argb = hexToArgb(st.fill.color);
      if (argb) {
        if (fillLookup.has(argb)) {
          fillId = fillLookup.get(argb)!;
        } else {
          fillId = fillXmlList.length;
          fillXmlList.push(
            `<fill><patternFill patternType="solid"><fgColor rgb="${argb}"/><bgColor indexed="64"/></patternFill></fill>`,
          );
          fillLookup.set(argb, fillId);
        }
      }
    }

    // Border
    let borderId = 0;
    if (st.borders) {
      const key = JSON.stringify(st.borders);
      if (borderLookup.has(key)) {
        borderId = borderLookup.get(key)!;
      } else {
        const sideXml = (tag: 'left' | 'right' | 'top' | 'bottom'): string => {
          const side = st.borders?.[tag];
          if (!side) return `<${tag}/>`;
          const s = mapBorderToOoxml(side);
          const argb = hexToArgb(side.color);
          if (argb) {
            return `<${tag} style="${s}"><color rgb="${argb}"/></${tag}>`;
          }
          return `<${tag} style="${s}"/>`;
        };
        borderId = borderXmlList.length;
        borderXmlList.push(
          `<border>${sideXml('left')}${sideXml('right')}${sideXml('top')}${sideXml('bottom')}<diagonal/></border>`,
        );
        borderLookup.set(key, borderId);
      }
    }

    const attrs: string[] = [
      `numFmtId="${numFmtId}"`,
      `fontId="${fontId}"`,
      `fillId="${fillId}"`,
      `borderId="${borderId}"`,
      `xfId="0"`,
    ];
    if (numFmtId > 0) attrs.push('applyNumberFormat="1"');
    if (fontId > 0) attrs.push('applyFont="1"');
    if (fillId > 0) attrs.push('applyFill="1"');
    if (borderId > 0) attrs.push('applyBorder="1"');

    if (st.alignment) {
      attrs.push('applyAlignment="1"');
      const alignAttrs: string[] = [];
      if (st.alignment.horizontal) alignAttrs.push(`horizontal="${st.alignment.horizontal}"`);
      if (st.alignment.vertical) {
        alignAttrs.push(
          `vertical="${st.alignment.vertical === 'middle' ? 'center' : st.alignment.vertical}"`,
        );
      }
      if (st.alignment.wrapText) alignAttrs.push('wrapText="1"');
      if (st.alignment.indent) alignAttrs.push(`indent="${st.alignment.indent}"`);
      if (st.alignment.textRotation) alignAttrs.push(`textRotation="${st.alignment.textRotation}"`);
      xfXmlList.push(`<xf ${attrs.join(' ')}><alignment ${alignAttrs.join(' ')}/></xf>`);
    } else {
      xfXmlList.push(`<xf ${attrs.join(' ')}/>`);
    }
  }

  const numFmtsBlock =
    customNumFmts.length > 0
      ? `<numFmts count="${customNumFmts.length}">${customNumFmts
          .map((nf) => `<numFmt numFmtId="${nf.id}" formatCode="${escapeXml(nf.code)}"/>`)
          .join('')}</numFmts>`
      : '';

  const xml =
    `${XML_HEADER}\n` +
    `<styleSheet xmlns="${SPREADSHEETML_NS}">` +
    numFmtsBlock +
    `<fonts count="${fontXmlList.length}">${fontXmlList.join('')}</fonts>` +
    `<fills count="${fillXmlList.length}">${fillXmlList.join('')}</fills>` +
    `<borders count="${borderXmlList.length}">${borderXmlList.join('')}</borders>` +
    `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
    `<cellXfs count="${xfXmlList.length}">${xfXmlList.join('')}</cellXfs>` +
    `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>` +
    `</styleSheet>`;

  return { xml, styleIdToXfIndex };
}

class SharedStringBuilder {
  private readonly strings: string[] = [];
  private readonly indexMap = new Map<string, number>();

  intern(text: string): number {
    const existing = this.indexMap.get(text);
    if (existing !== undefined) return existing;
    const idx = this.strings.length;
    this.strings.push(text);
    this.indexMap.set(text, idx);
    return idx;
  }

  toXml(): string {
    const items = this.strings.map((s) => {
      const needsPreserve = /^\s|\s$|\n|\r|\t/.test(s);
      const tAttr = needsPreserve ? ' xml:space="preserve"' : '';
      return `<si><t${tAttr}>${escapeXmlText(s)}</t></si>`;
    });
    return (
      `${XML_HEADER}\n` +
      `<sst xmlns="${SPREADSHEETML_NS}" count="${this.strings.length}" uniqueCount="${this.strings.length}">` +
      items.join('') +
      `</sst>`
    );
  }
}

function buildWorksheetXml(
  ws: SWorksheet,
  ssBuilder: SharedStringBuilder,
  styleIdToXfIndex: Map<string, number>,
  drawingRelId?: string,
): string {
  const parts: string[] = [
    `${XML_HEADER}\n<worksheet xmlns="${SPREADSHEETML_NS}" xmlns:r="${REL_ATTR_NS}">`,
  ];

  // Sheet properties
  if (ws.tabColor) {
    const argb = hexToArgb(ws.tabColor);
    if (argb) {
      parts.push(`<sheetPr><tabColor rgb="${argb}"/></sheetPr>`);
    }
  }

  // Sheet views (gridlines, headings, frozen panes)
  const viewAttrs = [
    `workbookViewId="0"`,
    `showGridLines="${ws.showGridlines ? '1' : '0'}"`,
    `showRowColHeaders="${ws.showHeadings ? '1' : '0'}"`,
  ];
  if (ws.frozenRows > 0 || ws.frozenCols > 0) {
    const topLeft = formatA1(ws.frozenRows, ws.frozenCols);
    const paneAttrs: string[] = ['state="frozen"', `topLeftCell="${topLeft}"`];
    if (ws.frozenCols > 0) paneAttrs.push(`xSplit="${ws.frozenCols}"`);
    if (ws.frozenRows > 0) paneAttrs.push(`ySplit="${ws.frozenRows}"`);
    const activePane =
      ws.frozenRows > 0 && ws.frozenCols > 0
        ? 'bottomRight'
        : ws.frozenRows > 0
          ? 'bottomLeft'
          : 'topRight';
    paneAttrs.push(`activePane="${activePane}"`);
    parts.push(`<sheetViews><sheetView ${viewAttrs.join(' ')}><pane ${paneAttrs.join(' ')}/></sheetView></sheetViews>`);
  } else {
    parts.push(`<sheetViews><sheetView ${viewAttrs.join(' ')}/></sheetViews>`);
  }

  // SheetFormatPr
  const fmtAttrs: string[] = [`defaultRowHeight="${ws.defaultRowHeight ?? 15}"`];
  if (ws.defaultColWidth !== undefined && ws.defaultColWidth > 0) {
    fmtAttrs.push(`defaultColWidth="${ws.defaultColWidth}"`);
  }
  parts.push(`<sheetFormatPr ${fmtAttrs.join(' ')}/>`);

  // Column metadata
  const colIndices = Object.keys(ws.colMeta)
    .map(Number)
    .filter((n) => Number.isInteger(n) && n >= 0)
    .sort((a, b) => a - b);
  if (colIndices.length > 0) {
    parts.push('<cols>');
    for (const cIdx of colIndices) {
      const m = ws.colMeta[cIdx];
      const attrs = [`min="${cIdx + 1}"`, `max="${cIdx + 1}"`];
      if (m.width !== undefined && m.width > 0) {
        attrs.push(`width="${m.width}"`, 'customWidth="1"');
      }
      if (m.hidden) attrs.push('hidden="1"');
      const colXfIdx = m.styleId ? styleIdToXfIndex.get(m.styleId) ?? 0 : 0;
      if (colXfIdx > 0) attrs.push(`style="${colXfIdx}"`);
      parts.push(`<col ${attrs.join(' ')}/>`);
    }
    parts.push('</cols>');
  }

  // Group cells by row index
  const rowsMap = new Map<number, Array<{ col: number; key: string }>>();
  for (const key of Object.keys(ws.cells)) {
    const ref = parseCellKey(key);
    if (!ref) continue;
    let rowArr = rowsMap.get(ref.row);
    if (!rowArr) {
      rowArr = [];
      rowsMap.set(ref.row, rowArr);
    }
    rowArr.push({ col: ref.col, key });
  }
  for (const rowKey of Object.keys(ws.rowMeta)) {
    const r = Number(rowKey);
    if (Number.isInteger(r) && r >= 0 && !rowsMap.has(r)) {
      rowsMap.set(r, []);
    }
  }

  const sortedRows = Array.from(rowsMap.keys()).sort((a, b) => a - b);
  parts.push('<sheetData>');
  for (const rIdx of sortedRows) {
    const rMeta = ws.rowMeta[rIdx];
    const rowAttrs = [`r="${rIdx + 1}"`];
    if (rMeta?.height !== undefined && rMeta.height > 0) {
      rowAttrs.push(`ht="${rMeta.height}"`, 'customHeight="1"');
    }
    if (rMeta?.hidden) {
      rowAttrs.push('hidden="1"');
    }
    const rowXfIdx = rMeta?.styleId ? styleIdToXfIndex.get(rMeta.styleId) ?? 0 : 0;
    if (rowXfIdx > 0) {
      rowAttrs.push(`s="${rowXfIdx}"`, 'customFormat="1"');
    }
    const entries = rowsMap.get(rIdx) ?? [];
    entries.sort((a, b) => a.col - b.col);

    if (entries.length === 0) {
      parts.push(`<row ${rowAttrs.join(' ')}/>`);
      continue;
    }

    parts.push(`<row ${rowAttrs.join(' ')}>`);
    for (const entry of entries) {
      const cell = ws.cells[entry.key];
      if (!cell) continue;
      const refStr = formatA1(rIdx, entry.col);
      const xfIdx = cell.styleId ? styleIdToXfIndex.get(cell.styleId) ?? 0 : 0;
      const cAttrs = [`r="${refStr}"`];
      if (xfIdx > 0) cAttrs.push(`s="${xfIdx}"`);

      const inner: string[] = [];
      if (cell.formula !== undefined) {
        inner.push(`<f>${escapeXmlText(cell.formula)}</f>`);
      }

      if (cell.type === 'string' && typeof cell.value === 'string') {
        if (cell.formula !== undefined) {
          cAttrs.push('t="str"');
          inner.push(`<v>${escapeXmlText(cell.value)}</v>`);
        } else {
          const ssIdx = ssBuilder.intern(cell.value);
          cAttrs.push('t="s"');
          inner.push(`<v>${ssIdx}</v>`);
        }
      } else if (cell.type === 'number' && typeof cell.value === 'number' && Number.isFinite(cell.value)) {
        inner.push(`<v>${cell.value}</v>`);
      } else if (cell.type === 'boolean') {
        cAttrs.push('t="b"');
        inner.push(`<v>${cell.value ? '1' : '0'}</v>`);
      } else if (cell.type === 'error' && cell.value !== null) {
        cAttrs.push('t="e"');
        inner.push(`<v>${escapeXmlText(String(cell.value))}</v>`);
      }

      if (inner.length === 0) {
        parts.push(`<c ${cAttrs.join(' ')}/>`);
      } else {
        parts.push(`<c ${cAttrs.join(' ')}>${inner.join('')}</c>`);
      }
    }
    parts.push('</row>');
  }
  parts.push('</sheetData>');

  // Merged cells
  if (ws.merges.length > 0) {
    parts.push(`<mergeCells count="${ws.merges.length}">`);
    for (const m of ws.merges) {
      parts.push(`<mergeCell ref="${formatRangeA1(m)}"/>`);
    }
    parts.push('</mergeCells>');
  }

  // Print options & margins & page setup
  if (ws.printSetup) {
    const ps = ws.printSetup;
    if (
      ps.gridLines !== undefined ||
      ps.headings !== undefined ||
      ps.horizontalCentered !== undefined ||
      ps.verticalCentered !== undefined
    ) {
      const pAttrs: string[] = [];
      if (ps.gridLines !== undefined) pAttrs.push(`gridLines="${ps.gridLines ? '1' : '0'}"`);
      if (ps.headings !== undefined) pAttrs.push(`headings="${ps.headings ? '1' : '0'}"`);
      if (ps.horizontalCentered !== undefined) {
        pAttrs.push(`horizontalCentered="${ps.horizontalCentered ? '1' : '0'}"`);
      }
      if (ps.verticalCentered !== undefined) {
        pAttrs.push(`verticalCentered="${ps.verticalCentered ? '1' : '0'}"`);
      }
      parts.push(`<printOptions ${pAttrs.join(' ')}/>`);
    }
    if (
      ps.marginLeft !== undefined ||
      ps.marginRight !== undefined ||
      ps.marginTop !== undefined ||
      ps.marginBottom !== undefined
    ) {
      parts.push(
        `<pageMargins left="${ps.marginLeft ?? 0.7}" right="${ps.marginRight ?? 0.7}" ` +
          `top="${ps.marginTop ?? 0.75}" bottom="${ps.marginBottom ?? 0.75}" header="0.3" footer="0.3"/>`,
      );
    }
    if (
      ps.orientation ||
      ps.paperSize !== undefined ||
      ps.scale !== undefined ||
      ps.fitToWidth !== undefined ||
      ps.fitToHeight !== undefined
    ) {
      const sAttrs: string[] = [];
      if (ps.paperSize !== undefined) sAttrs.push(`paperSize="${ps.paperSize}"`);
      if (ps.orientation) sAttrs.push(`orientation="${ps.orientation}"`);
      if (ps.scale !== undefined) sAttrs.push(`scale="${ps.scale}"`);
      if (ps.fitToWidth !== undefined) sAttrs.push(`fitToWidth="${ps.fitToWidth}"`);
      if (ps.fitToHeight !== undefined) sAttrs.push(`fitToHeight="${ps.fitToHeight}"`);
      parts.push(`<pageSetup ${sAttrs.join(' ')}/>`);
    }
  }

  if (drawingRelId) {
    parts.push(`<drawing r:id="${escapeXml(drawingRelId)}"/>`);
  }

  parts.push('</worksheet>');
  return parts.join('');
}

function buildCorePropsXml(wb: SWorkbook): string {
  const now = new Date().toISOString();
  const title = wb.metadata.title ?? wb.metadata.fileName.replace(/\.[^.]+$/, '');
  return (
    `${XML_HEADER}\n` +
    `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ` +
    `xmlns:dc="http://purl.org/dc/elements/1.1/" ` +
    `xmlns:dcterms="http://purl.org/dc/terms/" ` +
    `xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
    `<dc:title>${escapeXmlText(title)}</dc:title>` +
    (wb.metadata.subject ? `<dc:subject>${escapeXmlText(wb.metadata.subject)}</dc:subject>` : '') +
    (wb.metadata.creator ? `<dc:creator>${escapeXmlText(wb.metadata.creator)}</dc:creator>` : '') +
    `<dcterms:created xsi:type="dcterms:W3CDTF">${escapeXmlText(wb.metadata.createdAt ?? now)}</dcterms:created>` +
    `<dcterms:modified xsi:type="dcterms:W3CDTF">${escapeXmlText(now)}</dcterms:modified>` +
    `</cp:coreProperties>`
  );
}

/**
 * Serializes an `SWorkbook` into a standard `.xlsx` or macro-preserving `.xlsm` OPC package.
 * - When `workbook.rawArchiveBytes` exists, untouched parts (themes, charts, drawings,
 *   media, customXml, and `xl/vbaProject.bin` for `.xlsm`) are preserved byte-for-byte.
 * - When saving an `.xlsm` workbook explicitly as `'xlsx'`, `xl/vbaProject.bin` and its
 *   relationship are stripped so Excel opens the downgraded file cleanly.
 */
export async function writeXlsxBytes(
  workbook: SWorkbook,
  format: 'xlsx' | 'xlsm' = 'xlsx',
): Promise<Uint8Array> {
  const pkg = workbook.rawArchiveBytes
    ? await OpcPackage.fromBytes(workbook.rawArchiveBytes)
    : OpcPackage.createEmpty();

  const workbookPartPath = 'xl/workbook.xml';
  const stylesPartPath = 'xl/styles.xml';
  const ssPartPath = 'xl/sharedStrings.xml';
  const corePropsPath = 'docProps/core.xml';

  // Ensure root relationships contain officeDocument and core-properties
  const rootRels = pkg.getRelationships('');
  const nextRootRels = rootRels.filter(
    (r) => !r.type.endsWith('/officeDocument') && !r.type.endsWith('/core-properties'),
  );
  const usedRootIds = new Set(nextRootRels.map((r) => r.id));
  const allocRootId = (): string => {
    let n = 1;
    while (usedRootIds.has(`rId${n}`)) n += 1;
    const id = `rId${n}`;
    usedRootIds.add(id);
    return id;
  };
  nextRootRels.push({
    id: allocRootId(),
    type: REL_OFFICE_DOC,
    target: workbookPartPath,
  });
  nextRootRels.push({
    id: allocRootId(),
    type: REL_CORE_PROPS,
    target: corePropsPath,
  });
  pkg.setRelationships('', nextRootRels);

  // Preserve non-worksheet relationships in xl/_rels/workbook.xml.rels
  const existingWbRels = pkg.getRelationships(workbookPartPath);
  const previousSheetPaths = new Set<string>();
  for (const r of existingWbRels) {
    if (r.type.endsWith('/worksheet')) {
      const resolved = pkg.resolveRelationshipTarget(workbookPartPath, r.id);
      if (resolved) previousSheetPaths.add(normalizePartPath(resolved));
    }
  }

  let keptWbRels = existingWbRels.filter(
    (r) =>
      !r.type.endsWith('/worksheet') &&
      !r.type.endsWith('/styles') &&
      !r.type.endsWith('/sharedStrings'),
  );

  // Handle VBA binary on .xlsm vs downgraded .xlsx
  if (format === 'xlsx') {
    keptWbRels = keptWbRels.filter((r) => !REL_VBA_PROJECT_RE.test(r.type) && !REL_VBA_PROJECT_RE.test(r.target));
    for (const part of pkg.listParts()) {
      if (/vbaProject\.bin$/i.test(part)) {
        pkg.deletePart(part);
      }
    }
  } else {
    // Ensure .bin default content type exists when preserving vbaProject.bin
    if (pkg.hasPart('xl/vbaProject.bin')) {
      const ct = pkg.getContentTypes();
      if (!ct.defaults.bin && !ct.overrides['xl/vbaProject.bin']) {
        pkg.setDefaultContentType('bin', CT_VBA_PROJECT);
      }
    }
  }

  const usedWbRelIds = new Set(keptWbRels.map((r) => r.id));
  const allocWbRelId = (): string => {
    let n = 1;
    while (usedWbRelIds.has(`rId${n}`)) n += 1;
    const id = `rId${n}`;
    usedWbRelIds.add(id);
    return id;
  };

  // Build styles & shared strings
  const { xml: stylesXml, styleIdToXfIndex } = buildStylesXml(workbook.styles);
  const ssBuilder = new SharedStringBuilder();

  // Snapshot existing worksheet relationships before renumbering/overwriting sheetN.xml
  const prevSheetRelsByPath = new Map<string, OpcRelationship[]>();
  for (const oldPath of previousSheetPaths) {
    prevSheetRelsByPath.set(oldPath, pkg.getRelationships(oldPath));
  }

  const isDrawingRel = (r: OpcRelationship): boolean =>
    r.type.endsWith('/drawing') && !r.type.endsWith('/vmlDrawing');

  const reservedDrawingPaths = new Set<string>();
  for (const ws of workbook.sheets) {
    if (ws.drawingPath) {
      const norm = normalizePartPath(ws.drawingPath);
      if (pkg.hasPart(norm)) {
        reservedDrawingPaths.add(norm);
      }
    }
  }
  const usedDrawingParts = new Set<string>();
  const allocDrawingPartPath = (): string => {
    let n = 1;
    while (true) {
      const candidate = `xl/drawings/drawing${n}.xml`;
      if (
        !usedDrawingParts.has(candidate) &&
        !reservedDrawingPaths.has(candidate) &&
        !pkg.hasPart(candidate)
      ) {
        return candidate;
      }
      n += 1;
    }
  };

  // Write worksheets
  const writtenSheetPaths = new Set<string>();
  const sheetEntriesXml: string[] = [];
  const usedSheetIds = new Set<number>();

  workbook.sheets.forEach((ws, idx) => {
    const fileNum = idx + 1;
    const relTarget = `worksheets/sheet${fileNum}.xml`;
    const partPath = `xl/${relTarget}`;
    writtenSheetPaths.add(normalizePartPath(partPath));

    let sheetIdNum = ws.sheetId ?? fileNum;
    while (usedSheetIds.has(sheetIdNum) || sheetIdNum <= 0) {
      sheetIdNum += 1;
    }
    usedSheetIds.add(sheetIdNum);

    const rId = allocWbRelId();
    keptWbRels.push({ id: rId, type: REL_WORKSHEET, target: relTarget });

    // Preserve / clone / serialize worksheet DrawingML relationship & part
    const sourceRels = ws.xmlPath ? prevSheetRelsByPath.get(normalizePartPath(ws.xmlPath)) : undefined;
    let nextSheetRels: OpcRelationship[] = sourceRels ? sourceRels.map((r) => ({ ...r })) : [];

    const allocSheetRelId = (): string => {
      const used = new Set(nextSheetRels.map((r) => r.id));
      let n = 1;
      while (used.has(`rId${n}`)) n += 1;
      return `rId${n}`;
    };

    const normExistingDrawPath = ws.drawingPath ? normalizePartPath(ws.drawingPath) : undefined;
    let drawingRelId: string | undefined;

    if (
      normExistingDrawPath &&
      pkg.hasPart(normExistingDrawPath) &&
      !usedDrawingParts.has(normExistingDrawPath) &&
      !ws.drawingsDirty &&
      !(ws.drawings && ws.drawings.length === 0)
    ) {
      // Case A: preserve untouched drawing part directly
      usedDrawingParts.add(normExistingDrawPath);
      const expectedTarget = `../${normExistingDrawPath.replace(/^xl\//, '')}`;
      const existingDrawRel = nextSheetRels.find(isDrawingRel);
      if (existingDrawRel) {
        drawingRelId = existingDrawRel.id;
        existingDrawRel.target = expectedTarget;
        // Keep only the single matched drawing relationship
        nextSheetRels = nextSheetRels.filter((r) => !isDrawingRel(r) || r === existingDrawRel);
      } else {
        nextSheetRels = nextSheetRels.filter((r) => !isDrawingRel(r));
        drawingRelId = allocSheetRelId();
        nextSheetRels.push({ id: drawingRelId, type: REL_DRAWING, target: expectedTarget });
      }
    } else if (ws.drawings && ws.drawings.length > 0) {
      // Case B: duplicated sheet whose drawing part was already claimed, or modified/newly created drawings
      nextSheetRels = nextSheetRels.filter((r) => !isDrawingRel(r));
      const newDrawingPath = allocDrawingPartPath();
      usedDrawingParts.add(newDrawingPath);

      const rawExisting =
        !ws.drawingsDirty && normExistingDrawPath && pkg.hasPart(normExistingDrawPath)
          ? pkg.getBinary(normExistingDrawPath)
          : null;
      if (rawExisting) {
        pkg.setBinary(newDrawingPath, rawExisting, CT_DRAWING);
      } else {
        const drawingXml = buildWorksheetDrawingXml(ws.drawings);
        pkg.setXml(newDrawingPath, parseXml(drawingXml), CT_DRAWING);
      }

      drawingRelId = allocSheetRelId();
      nextSheetRels.push({
        id: drawingRelId,
        type: REL_DRAWING,
        target: `../${newDrawingPath.replace(/^xl\//, '')}`,
      });
    } else {
      // Case C: no drawings and no preserved drawing part
      nextSheetRels = nextSheetRels.filter((r) => !isDrawingRel(r));
    }

    const wsXml = buildWorksheetXml(ws, ssBuilder, styleIdToXfIndex, drawingRelId);
    pkg.setXml(partPath, parseXml(wsXml), CT_WORKSHEET);

    if (nextSheetRels.length > 0) {
      pkg.setRelationships(partPath, nextSheetRels);
    } else {
      const relsPath = getRelsPath(partPath);
      if (pkg.hasPart(relsPath)) {
        pkg.deletePart(relsPath);
      }
    }

    const stateAttr = ws.hidden ? ' state="hidden"' : '';
    sheetEntriesXml.push(
      `<sheet name="${escapeXml(ws.name)}" sheetId="${sheetIdNum}"${stateAttr} r:id="${rId}"/>`,
    );
  });

  // Delete orphaned worksheet XML parts (and their .rels) if workbook lost sheets
  for (const oldPath of previousSheetPaths) {
    if (!writtenSheetPaths.has(oldPath)) {
      pkg.deletePart(oldPath);
      const oldRelsPath = getRelsPath(oldPath);
      if (pkg.hasPart(oldRelsPath)) {
        pkg.deletePart(oldRelsPath);
      }
    }
  }

  // Register styles & sharedStrings relationships
  keptWbRels.push({ id: allocWbRelId(), type: REL_STYLES, target: 'styles.xml' });
  keptWbRels.push({ id: allocWbRelId(), type: REL_SHARED_STRINGS, target: 'sharedStrings.xml' });
  pkg.setRelationships(workbookPartPath, keptWbRels);

  // Named ranges
  let definedNamesXml = '';
  if (workbook.namedRanges.length > 0) {
    const sheetIndexById = new Map(workbook.sheets.map((s, i) => [s.id, i]));
    const items = workbook.namedRanges.map((nr) => {
      const attrs = [`name="${escapeXml(nr.name)}"`];
      if (nr.sheetId && sheetIndexById.has(nr.sheetId)) {
        attrs.push(`localSheetId="${sheetIndexById.get(nr.sheetId)!}"`);
      }
      if (nr.comment) attrs.push(`comment="${escapeXml(nr.comment)}"`);
      return `<definedName ${attrs.join(' ')}>${escapeXmlText(nr.formula)}</definedName>`;
    });
    definedNamesXml = `<definedNames>${items.join('')}</definedNames>`;
  }

  // Write workbook.xml
  const wbPrAttr = workbook.date1904 ? ' date1904="1"' : '';
  const activeTabIndex = Math.max(
    0,
    workbook.sheets.findIndex((s) => s.id === workbook.activeSheetId),
  );
  const workbookXml =
    `${XML_HEADER}\n` +
    `<workbook xmlns="${SPREADSHEETML_NS}" xmlns:r="${REL_ATTR_NS}">` +
    `<workbookPr${wbPrAttr}/>` +
    `<bookViews><workbookView activeTab="${activeTabIndex}"/></bookViews>` +
    `<sheets>${sheetEntriesXml.join('')}</sheets>` +
    definedNamesXml +
    `</workbook>`;

  pkg.setXml(workbookPartPath, parseXml(workbookXml), format === 'xlsm' ? CT_XLSM_MAIN : CT_XLSX_MAIN);
  pkg.setXml(stylesPartPath, parseXml(stylesXml), CT_STYLES);
  pkg.setXml(ssPartPath, parseXml(ssBuilder.toXml()), CT_SHARED_STRINGS);
  pkg.setXml(corePropsPath, parseXml(buildCorePropsXml(workbook)), CT_CORE_PROPS);

  return pkg.toBytes();
}
