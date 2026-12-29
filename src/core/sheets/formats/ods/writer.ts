/**
 * OpenDocument Spreadsheet (`.ods`) writer via `jszip`.
 * Emits ODF 1.2 compliant ZIP with uncompressed `mimetype` entry (`STORE`).
 * Pure TypeScript — zero React / DOM imports.
 */

import JSZip from 'jszip';
import type { SCellBorderSide, SCellStyle, SWorkbook } from '../../../../types/sheets';
import { cellKey } from '../../cellAddress';
import { getBorderSideWeight } from '../../styleUtils';
import { getWorksheetUsedBounds } from '../../workbookFactory';

const ODS_MIME = 'application/vnd.oasis.opendocument.spreadsheet';
const XML_HEADER = '<?xml version="1.0" encoding="UTF-8"?>';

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

function convertExcelFormulaToOds(formula: string): string {
  const clean = formula.replace(/^=/, '');
  // Convert A1 / $A$1 / Sheet1!A1 references inside formulas into OpenFormula [.A1] syntax
  const converted = clean.replace(
    /(?<![A-Za-z0-9_])((?:[A-Za-z0-9_]+!)?\$?[A-Za-z]{1,3}\$?\d+)(?::(\$?[A-Za-z]{1,3}\$?\d+))?(?![A-Za-z0-9_(])/g,
    (_m, start: string, end?: string) => {
      const fmtPart = (p: string): string => {
        const bang = p.indexOf('!');
        if (bang >= 0) return `${p.slice(0, bang)}.${p.slice(bang + 1)}`;
        return `.${p}`;
      };
      return end ? `[${fmtPart(start)}:${fmtPart(end)}]` : `[${fmtPart(start)}]`;
    },
  );
  return `of:=${converted}`;
}

function buildOdsStyleElements(
  styleName: string,
  st: SCellStyle,
): string {
  const cellProps: string[] = [];
  const textProps: string[] = [];
  const paraProps: string[] = [];

  if (st.fill?.pattern === 'solid' && st.fill.color) {
    cellProps.push(`fo:background-color="${escapeXml(st.fill.color)}"`);
  }
  if (st.borders) {
    const fmtSide = (side?: SCellBorderSide): string | null => {
      if (!side) return null;
      const weight = getBorderSideWeight(side);
      let w: string;
      let lineStyle: string;
      if (side.style === 'hair') {
        w = '0.35pt';
        lineStyle = 'solid';
      } else {
        w = weight === 'thick' ? '2.5pt' : weight === 'medium' ? '1.5pt' : '0.75pt';
        lineStyle =
          side.style === 'dashed' ||
          side.style === 'dashDot' ||
          side.style === 'dashDotDot' ||
          side.style === 'slantDashDot'
            ? 'dashed'
            : side.style === 'dotted' || side.style === 'double'
              ? side.style
              : 'solid';
      }
      return `${w} ${lineStyle} ${side.color ?? '#000000'}`;
    };
    const t = fmtSide(st.borders.top);
    const r = fmtSide(st.borders.right);
    const b = fmtSide(st.borders.bottom);
    const l = fmtSide(st.borders.left);
    if (t) cellProps.push(`fo:border-top="${t}"`);
    if (r) cellProps.push(`fo:border-right="${r}"`);
    if (b) cellProps.push(`fo:border-bottom="${b}"`);
    if (l) cellProps.push(`fo:border-left="${l}"`);
  }
  if (st.alignment?.vertical) {
    cellProps.push(`style:vertical-align="${st.alignment.vertical}"`);
  }
  if (st.alignment?.wrapText) {
    cellProps.push('fo:wrap-option="wrap"');
  }

  if (st.font) {
    if (st.font.family) textProps.push(`style:font-name="${escapeXml(st.font.family)}"`);
    if (st.font.size) textProps.push(`fo:font-size="${st.font.size}pt"`);
    if (st.font.bold) textProps.push('fo:font-weight="bold"');
    if (st.font.italic) textProps.push('fo:font-style="italic"');
    if (st.font.underline) textProps.push('style:text-underline-style="solid"');
    if (st.font.strike) textProps.push('style:text-line-through-style="solid"');
    if (st.font.color) textProps.push(`fo:color="${escapeXml(st.font.color)}"`);
  }

  if (st.alignment?.horizontal) {
    const map = { left: 'start', center: 'center', right: 'end', justify: 'justify' } as const;
    paraProps.push(`fo:text-align="${map[st.alignment.horizontal]}"`);
  }

  const children: string[] = [];
  if (cellProps.length > 0) children.push(`<style:table-cell-properties ${cellProps.join(' ')}/>`);
  if (paraProps.length > 0) children.push(`<style:paragraph-properties ${paraProps.join(' ')}/>`);
  if (textProps.length > 0) children.push(`<style:text-properties ${textProps.join(' ')}/>`);
  return `<style:style style:name="${escapeXml(styleName)}" style:family="table-cell">${children.join('')}</style:style>`;
}

/**
 * Serializes an `SWorkbook` into an ODF 1.2 `.ods` archive (`Uint8Array`).
 */
export async function writeOdsBytes(workbook: SWorkbook): Promise<Uint8Array> {
  const zip = new JSZip();

  // ODF 1.2 requires `mimetype` as an uncompressed (STORE) entry
  zip.file('mimetype', ODS_MIME, { compression: 'STORE' });

  const autoStyleXml: string[] = [];
  const styleIdToOds = new Map<string, string>();
  let styleSeq = 1;
  for (const [id, st] of Object.entries(workbook.styles)) {
    if (id === 's0') continue;
    const odsName = `ce${styleSeq++}`;
    styleIdToOds.set(id, odsName);
    autoStyleXml.push(buildOdsStyleElements(odsName, st));
  }

  const colStyleNames = new Map<number, string>();
  const rowStyleNames = new Map<number, string>();
  let colStyleSeq = 1;
  let rowStyleSeq = 1;

  const tableXmlList: string[] = [];

  for (const ws of workbook.sheets) {
    const bounds = getWorksheetUsedBounds(ws);
    const maxColFromMeta = Object.keys(ws.colMeta).reduce((m, k) => Math.max(m, Number(k)), -1);
    const maxRowFromMeta = Object.keys(ws.rowMeta).reduce((m, k) => Math.max(m, Number(k)), -1);
    const maxCol = Math.max(bounds.maxCol, maxColFromMeta);
    const maxRow = Math.max(bounds.maxRow, maxRowFromMeta);

    // Build merge lookup: top-left -> span; covered -> true
    const mergeSpans = new Map<string, { rowSpan: number; colSpan: number }>();
    const coveredCells = new Set<string>();
    for (const m of ws.merges) {
      mergeSpans.set(cellKey(m.startRow, m.startCol), {
        rowSpan: m.endRow - m.startRow + 1,
        colSpan: m.endCol - m.startCol + 1,
      });
      for (let r = m.startRow; r <= m.endRow; r += 1) {
        for (let c = m.startCol; c <= m.endCol; c += 1) {
          if (r !== m.startRow || c !== m.startCol) {
            coveredCells.add(cellKey(r, c));
          }
        }
      }
    }

    const colXml: string[] = [];
    for (let c = 0; c <= Math.max(0, maxCol); c += 1) {
      const meta = ws.colMeta[c];
      if (!meta || (meta.width === undefined && !meta.hidden)) {
        colXml.push('<table:table-column/>');
        continue;
      }
      const attrs: string[] = [];
      if (meta.width !== undefined && meta.width > 0) {
        const keyPt = Math.round(meta.width * 5.25 * 100);
        let name = colStyleNames.get(keyPt);
        if (!name) {
          name = `co${colStyleSeq++}`;
          colStyleNames.set(keyPt, name);
          autoStyleXml.push(
            `<style:style style:name="${name}" style:family="table-column">` +
              `<style:table-column-properties style:column-width="${(keyPt / 100).toFixed(2)}pt"/>` +
              `</style:style>`,
          );
        }
        attrs.push(`table:style-name="${name}"`);
      }
      if (meta.hidden) attrs.push('table:visibility="collapse"');
      colXml.push(`<table:table-column ${attrs.join(' ')}/>`);
    }

    const rowXml: string[] = [];
    for (let r = 0; r <= Math.max(0, maxRow); r += 1) {
      const rMeta = ws.rowMeta[r];
      const rAttrs: string[] = [];
      if (rMeta?.height !== undefined && rMeta.height > 0) {
        const keyPt = Math.round(rMeta.height * 100);
        let name = rowStyleNames.get(keyPt);
        if (!name) {
          name = `ro${rowStyleSeq++}`;
          rowStyleNames.set(keyPt, name);
          autoStyleXml.push(
            `<style:style style:name="${name}" style:family="table-row">` +
              `<style:table-row-properties style:row-height="${(keyPt / 100).toFixed(2)}pt"/>` +
              `</style:style>`,
          );
        }
        rAttrs.push(`table:style-name="${name}"`);
      }
      if (rMeta?.hidden) rAttrs.push('table:visibility="collapse"');

      const cellsXml: string[] = [];
      for (let c = 0; c <= Math.max(0, maxCol); c += 1) {
        const k = cellKey(r, c);
        if (coveredCells.has(k)) {
          cellsXml.push('<table:covered-table-cell/>');
          continue;
        }
        const cell = ws.cells[k];
        const span = mergeSpans.get(k);
        if (!cell && !span) {
          cellsXml.push('<table:table-cell/>');
          continue;
        }

        const cAttrs: string[] = [];
        if (cell?.styleId && styleIdToOds.has(cell.styleId)) {
          cAttrs.push(`table:style-name="${styleIdToOds.get(cell.styleId)!}"`);
        }
        if (span) {
          if (span.colSpan > 1) cAttrs.push(`table:number-columns-spanned="${span.colSpan}"`);
          if (span.rowSpan > 1) cAttrs.push(`table:number-rows-spanned="${span.rowSpan}"`);
        }
        if (cell?.formula !== undefined) {
          cAttrs.push(`table:formula="${escapeXml(convertExcelFormulaToOds(cell.formula))}"`);
        }

        let displayText = '';
        if (cell) {
          if (cell.type === 'number' && typeof cell.value === 'number' && Number.isFinite(cell.value)) {
            cAttrs.push('office:value-type="float"', `office:value="${cell.value}"`);
            displayText = String(cell.value);
          } else if (cell.type === 'boolean') {
            cAttrs.push(
              'office:value-type="boolean"',
              `office:boolean-value="${cell.value ? 'true' : 'false'}"`,
            );
            displayText = cell.value ? 'TRUE' : 'FALSE';
          } else if (cell.type === 'string' && typeof cell.value === 'string') {
            cAttrs.push('office:value-type="string"');
            displayText = cell.value;
          } else if (cell.type === 'error' && cell.value !== null) {
            cAttrs.push('office:value-type="string"');
            displayText = String(cell.value);
          }
        }

        if (displayText !== '') {
          cellsXml.push(
            `<table:table-cell ${cAttrs.join(' ')}><text:p>${escapeXmlText(displayText)}</text:p></table:table-cell>`,
          );
        } else if (cAttrs.length > 0) {
          cellsXml.push(`<table:table-cell ${cAttrs.join(' ')}/>`);
        } else {
          cellsXml.push('<table:table-cell/>');
        }
      }

      rowXml.push(
        `<table:table-row${rAttrs.length > 0 ? ` ${rAttrs.join(' ')}` : ''}>${cellsXml.join('')}</table:table-row>`,
      );
    }

    tableXmlList.push(
      `<table:table table:name="${escapeXml(ws.name)}">${colXml.join('')}${rowXml.join('')}</table:table>`,
    );
  }

  const contentXml =
    `${XML_HEADER}\n` +
    `<office:document-content ` +
    `xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" ` +
    `xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" ` +
    `xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" ` +
    `xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" ` +
    `xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" ` +
    `office:version="1.2">` +
    `<office:automatic-styles>${autoStyleXml.join('')}</office:automatic-styles>` +
    `<office:body><office:spreadsheet>${tableXmlList.join('')}</office:spreadsheet></office:body>` +
    `</office:document-content>`;

  const stylesXml =
    `${XML_HEADER}\n` +
    `<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" office:version="1.2"/>`;

  const metaXml =
    `${XML_HEADER}\n` +
    `<office:document-meta ` +
    `xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" ` +
    `xmlns:dc="http://purl.org/dc/elements/1.1/" ` +
    `office:version="1.2">` +
    `<office:meta>` +
    `<dc:title>${escapeXmlText(workbook.metadata.title)}</dc:title>` +
    (workbook.metadata.creator
      ? `<dc:creator>${escapeXmlText(workbook.metadata.creator)}</dc:creator>`
      : '') +
    `</office:meta>` +
    `</office:document-meta>`;

  const manifestXml =
    `${XML_HEADER}\n` +
    `<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">` +
    `<manifest:file-entry manifest:full-path="/" manifest:version="1.2" manifest:media-type="${ODS_MIME}"/>` +
    `<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>` +
    `<manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>` +
    `<manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/>` +
    `</manifest:manifest>`;

  zip.file('content.xml', contentXml);
  zip.file('styles.xml', stylesXml);
  zip.file('meta.xml', metaXml);
  zip.file('META-INF/manifest.xml', manifestXml);

  return zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
}
