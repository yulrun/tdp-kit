/**
 * Legacy binary Excel `.xls` (BIFF8 / OLE2 Compound File Binary) reader via `cfb`.
 * Pure TypeScript — zero React / DOM imports.
 *
 * Extracts worksheets, cells (NUMBER, RK, MULRK, LABELSST, LABEL, RSTRING, BOOLERR,
 * BLANK, MULBLANK, FORMULA cached values + STRING), shared strings (with CONTINUE
 * record boundary handling), merged cells, column widths, row heights, frozen panes,
 * fonts, fills, number formats, alignments, and macro presence flags.
 */

import * as CFB from 'cfb';
import type {
  SBorderStyle,
  SBorderWeight,
  SCell,
  SCellAlignment,
  SCellBorders,
  SCellBorderSide,
  SCellErrorCode,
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
import { INDEXED_COLORS, getBuiltinNumFmt } from '../xlsx/builtinFormats';

// BIFF8 record opcodes
const REC_BOF = 0x0809;
const REC_EOF = 0x000a;
const REC_DATE1904 = 0x0022;
const REC_FONT = 0x0031;
const REC_CONTINUE = 0x003c;
const REC_PANE = 0x0041;
const REC_CODEPAGE = 0x0042;
const REC_DEFCOLWIDTH = 0x0055;
const REC_COLINFO = 0x007d;
const REC_BOUNDSHEET = 0x0085;
const REC_PALETTE = 0x0092;
const REC_MULRK = 0x00bd;
const REC_MULBLANK = 0x00be;
const REC_RSTRING = 0x00d6;
const REC_XF = 0x00e0;
const REC_MERGEDCELLS = 0x00e5;
const REC_SST = 0x00fc;
const REC_LABELSST = 0x00fd;
const REC_BLANK = 0x0201;
const REC_NUMBER = 0x0203;
const REC_LABEL = 0x0204;
const REC_BOOLERR = 0x0205;
const REC_FORMULA = 0x0006;
const REC_STRING = 0x0207;
const REC_ROW = 0x0208;
const REC_WINDOW2 = 0x023e;
const REC_RK = 0x027e;
const REC_FORMAT = 0x041e;

const BIFF_ERROR_MAP: Readonly<Record<number, SCellErrorCode>> = {
  0x00: '#NULL!',
  0x07: '#DIV/0!',
  0x0f: '#VALUE!',
  0x17: '#REF!',
  0x1d: '#NAME?',
  0x24: '#NUM!',
  0x2a: '#N/A',
};

interface BiffRecord {
  opcode: number;
  offset: number;
  data: Uint8Array;
}

interface RawBoundSheet {
  pos: number;
  hidden: boolean;
  type: number; // 0 = worksheet
  name: string;
}

interface RawBiffXf {
  fontIdx: number;
  numFmtId: number;
  alignment?: SCellAlignment;
  fillColor?: string;
  borders?: SCellBorders;
}

function readU16(bytes: Uint8Array, pos: number): number {
  return bytes[pos] | (bytes[pos + 1] << 8);
}

function readI16(bytes: Uint8Array, pos: number): number {
  const v = readU16(bytes, pos);
  return v >= 0x8000 ? v - 0x10000 : v;
}

function readU32(bytes: Uint8Array, pos: number): number {
  return (
    (bytes[pos] |
      (bytes[pos + 1] << 8) |
      (bytes[pos + 2] << 16) |
      (bytes[pos + 3] << 24)) >>>
    0
  );
}

function readF64(bytes: Uint8Array, pos: number): number {
  const view = new DataView(bytes.buffer, bytes.byteOffset + pos, 8);
  return view.getFloat64(0, true);
}

/** Decodes an Excel BIFF RK compressed number value (32-bit unsigned integer). */
export function decodeRK(rk: number): number {
  const isDiv100 = (rk & 0x01) !== 0;
  const isInt = (rk & 0x02) !== 0;
  let value: number;
  if (isInt) {
    // Signed 30-bit integer (arithmetic right shift preserves sign)
    value = rk >> 2;
  } else {
    // High 30 bits of an IEEE-754 little-endian double (lower 34 bits zero)
    const buf = new ArrayBuffer(8);
    const dv = new DataView(buf);
    dv.setUint32(0, 0, true);
    dv.setUint32(4, rk & 0xfffffffc, true);
    value = dv.getFloat64(0, true);
  }
  return isDiv100 ? value / 100 : value;
}

function decodeAscii(bytes: Uint8Array, start: number, len: number): string {
  let out = '';
  const end = Math.min(bytes.length, start + len);
  for (let i = start; i < end; i += 1) {
    out += String.fromCharCode(bytes[i]);
  }
  return out;
}

function decodeUtf16Le(bytes: Uint8Array, start: number, charCount: number): string {
  let out = '';
  for (let i = 0; i < charCount; i += 1) {
    const pos = start + i * 2;
    if (pos + 1 >= bytes.length) break;
    out += String.fromCharCode(readU16(bytes, pos));
  }
  return out;
}

/** Reads a BIFF8 short Unicode string (1-byte length + flags + chars). */
function readShortUnicodeString(bytes: Uint8Array, pos: number): { text: string; nextPos: number } {
  if (pos + 2 > bytes.length) return { text: '', nextPos: bytes.length };
  const cch = bytes[pos];
  const flags = bytes[pos + 1];
  const isHighByte = (flags & 0x01) !== 0;
  const byteLen = isHighByte ? cch * 2 : cch;
  const text = isHighByte
    ? decodeUtf16Le(bytes, pos + 2, cch)
    : decodeAscii(bytes, pos + 2, cch);
  return { text, nextPos: pos + 2 + byteLen };
}

/** Reads a BIFF8 Unicode string (2-byte length + flags + optional rich/phonetic + chars). */
function readLongUnicodeString(bytes: Uint8Array, pos: number): { text: string; nextPos: number } {
  if (pos + 3 > bytes.length) return { text: '', nextPos: bytes.length };
  const cch = readU16(bytes, pos);
  const flags = bytes[pos + 2];
  let cursor = pos + 3;
  const isHighByte = (flags & 0x01) !== 0;
  const hasExt = (flags & 0x04) !== 0;
  const hasRich = (flags & 0x08) !== 0;

  let rtCount = 0;
  let extSize = 0;
  if (hasRich) {
    if (cursor + 2 <= bytes.length) rtCount = readU16(bytes, cursor);
    cursor += 2;
  }
  if (hasExt) {
    if (cursor + 4 <= bytes.length) extSize = readU32(bytes, cursor);
    cursor += 4;
  }

  const text = isHighByte
    ? decodeUtf16Le(bytes, cursor, cch)
    : decodeAscii(bytes, cursor, cch);
  cursor += isHighByte ? cch * 2 : cch;
  cursor += rtCount * 4 + extSize;
  return { text, nextPos: Math.min(bytes.length, cursor) };
}

/**
 * Chunk-aware cursor across a BIFF8 record and its following `CONTINUE` records.
 * Properly handles the 1-byte compression flag at the start of each `CONTINUE`
 * record when reading a continued SST string.
 */
class ContinuedReader {
  private chunkIdx = 0;
  private pos = 0;
  private readonly chunks: Uint8Array[];

  constructor(chunks: Uint8Array[]) {
    this.chunks = chunks;
  }

  private ensureChunk(): boolean {
    while (this.chunkIdx < this.chunks.length && this.pos >= this.chunks[this.chunkIdx].length) {
      this.chunkIdx += 1;
      this.pos = 0;
    }
    return this.chunkIdx < this.chunks.length;
  }

  get remaining(): boolean {
    return this.ensureChunk();
  }

  readU8(): number {
    if (!this.ensureChunk()) return 0;
    return this.chunks[this.chunkIdx][this.pos++];
  }

  readU16(): number {
    const lo = this.readU8();
    const hi = this.readU8();
    return lo | (hi << 8);
  }

  readU32(): number {
    const b0 = this.readU8();
    const b1 = this.readU8();
    const b2 = this.readU8();
    const b3 = this.readU8();
    return (b0 | (b1 << 8) | (b2 << 16) | (b3 << 24)) >>> 0;
  }

  skipBytes(count: number): void {
    let left = count;
    while (left > 0 && this.ensureChunk()) {
      const avail = this.chunks[this.chunkIdx].length - this.pos;
      const take = Math.min(left, avail);
      this.pos += take;
      left -= take;
    }
  }

  /** Reads an SST XLUnicodeRichExtendedString across `CONTINUE` chunk boundaries. */
  readSstString(): string {
    if (!this.ensureChunk()) return '';
    const cch = this.readU16();
    const flags = this.readU8();
    let isHighByte = (flags & 0x01) !== 0;
    const hasExt = (flags & 0x04) !== 0;
    const hasRich = (flags & 0x08) !== 0;

    const rtCount = hasRich ? this.readU16() : 0;
    const extSize = hasExt ? this.readU32() : 0;

    let out = '';
    let charsLeft = cch;
    while (charsLeft > 0) {
      if (this.chunkIdx >= this.chunks.length) break;
      if (this.pos >= this.chunks[this.chunkIdx].length) {
        this.chunkIdx += 1;
        this.pos = 0;
        if (this.chunkIdx >= this.chunks.length) break;
        // BIFF8 rule: first byte of CONTINUE payload mid-string is a compression grbit
        const contFlags = this.chunks[this.chunkIdx][this.pos++];
        isHighByte = (contFlags & 0x01) !== 0;
      }

      const chunk = this.chunks[this.chunkIdx];
      const availBytes = chunk.length - this.pos;
      const bytesPerChar = isHighByte ? 2 : 1;
      const availChars = Math.floor(availBytes / bytesPerChar);
      if (availChars <= 0) {
        this.pos = chunk.length;
        continue;
      }
      const takeChars = Math.min(charsLeft, availChars);
      out += isHighByte
        ? decodeUtf16Le(chunk, this.pos, takeChars)
        : decodeAscii(chunk, this.pos, takeChars);
      this.pos += takeChars * bytesPerChar;
      charsLeft -= takeChars;
    }

    if (rtCount > 0) this.skipBytes(rtCount * 4);
    if (extSize > 0) this.skipBytes(extSize);
    return out;
  }
}

function readRecords(stream: Uint8Array, startOffset = 0): BiffRecord[] {
  const records: BiffRecord[] = [];
  let pos = startOffset;
  while (pos + 4 <= stream.length) {
    const opcode = readU16(stream, pos);
    const len = readU16(stream, pos + 2);
    const dataStart = pos + 4;
    if (dataStart + len > stream.length) {
      break;
    }
    records.push({
      opcode,
      offset: pos,
      data: stream.subarray(dataStart, dataStart + len),
    });
    pos = dataStart + len;
    if (opcode === REC_EOF) break;
  }
  return records;
}

function resolvePaletteColor(palette: readonly string[], idx: number): string | undefined {
  if (idx === 0x40 || idx === 0x41 || idx === 0x7fff) return undefined;
  if (idx >= 0 && idx < palette.length) return palette[idx];
  return undefined;
}

function resolveBorderPaletteColor(palette: readonly string[], idx: number): string | undefined {
  if (idx === 0x41) return '#FFFFFF';
  return resolvePaletteColor(palette, idx);
}

function mapBiff8BorderStyle(
  code: number,
): { style: SBorderStyle; weight: SBorderWeight } | undefined {
  switch (code) {
    case 0x1:
      return { style: 'thin', weight: 'thin' };
    case 0x2:
      return { style: 'medium', weight: 'medium' };
    case 0x3:
      return { style: 'dashed', weight: 'thin' };
    case 0x4:
      return { style: 'dotted', weight: 'thin' };
    case 0x5:
      return { style: 'thick', weight: 'thick' };
    case 0x6:
      return { style: 'double', weight: 'thin' };
    case 0x7:
      return { style: 'hair', weight: 'thin' };
    case 0x8:
      return { style: 'dashed', weight: 'medium' };
    case 0x9:
      return { style: 'dashDot', weight: 'thin' };
    case 0xa:
      return { style: 'dashDot', weight: 'medium' };
    case 0xb:
      return { style: 'dashDotDot', weight: 'thin' };
    case 0xc:
      return { style: 'dashDotDot', weight: 'medium' };
    case 0xd:
      return { style: 'slantDashDot', weight: 'medium' };
    default:
      return undefined;
  }
}

/**
 * Reads a legacy binary `.xls` (BIFF8) OLE2 workbook into a canonical `SWorkbook`.
 */
export function readXlsBytes(bytes: Uint8Array, fileName: string): SWorkbook {
  const warnings: SParseWarning[] = [];
  const cfb = CFB.read(bytes, { type: 'array' });

  const hasMacros = cfb.FullPaths.some((p) =>
    /(_VBA_PROJECT_CUR|\/Macros\/|vbaProject)/i.test(p),
  );
  if (hasMacros) {
    warnings.push({
      code: 'XLS_MACROS',
      message:
        'Macro-enabled legacy .xls workbook detected: VBA execution is disabled and macros are not migrated.',
    });
  }

  const entry = CFB.find(cfb, 'Workbook') ?? CFB.find(cfb, 'Book');
  if (!entry || !entry.content || entry.content.length === 0) {
    throw new Error('Legacy .xls file is missing the BIFF "Workbook" stream.');
  }

  const stream =
    entry.content instanceof Uint8Array
      ? entry.content
      : new Uint8Array(entry.content as ArrayLike<number>);

  // Parse Globals substream
  const globalRecords = readRecords(stream, 0);
  const palette = INDEXED_COLORS.slice();
  const customNumFmts = new Map<number, string>();
  const fonts: SCellFont[] = [];
  const rawXfs: RawBiffXf[] = [];
  const boundSheets: RawBoundSheet[] = [];
  let sharedStrings: string[] = [];
  let date1904 = false;

  for (let i = 0; i < globalRecords.length; i += 1) {
    const rec = globalRecords[i];
    const d = rec.data;
    switch (rec.opcode) {
      case REC_BOF:
        break;
      case REC_DATE1904:
        if (d.length >= 2) date1904 = readU16(d, 0) !== 0;
        break;
      case REC_CODEPAGE:
        break;
      case REC_PALETTE: {
        if (d.length >= 2) {
          const count = readU16(d, 0);
          for (let c = 0; c < count; c += 1) {
            const p = 2 + c * 4;
            if (p + 3 > d.length) break;
            const r = d[p].toString(16).padStart(2, '0').toUpperCase();
            const g = d[p + 1].toString(16).padStart(2, '0').toUpperCase();
            const b = d[p + 2].toString(16).padStart(2, '0').toUpperCase();
            const targetIdx = 8 + c;
            if (targetIdx < palette.length) {
              palette[targetIdx] = `#${r}${g}${b}`;
            }
          }
        }
        break;
      }
      case REC_FORMAT: {
        if (d.length >= 5) {
          const fmtId = readU16(d, 0);
          const { text } = readLongUnicodeString(d, 2);
          if (text) customNumFmts.set(fmtId, text);
        }
        break;
      }
      case REC_FONT: {
        if (d.length >= 14) {
          const dyHeight = readU16(d, 0);
          const grbit = readU16(d, 2);
          const icv = readU16(d, 4);
          const bls = readU16(d, 6);
          const uls = d[10];
          const { text: family } = readShortUnicodeString(d, 14);
          const font: SCellFont = {};
          if (dyHeight > 0) font.size = dyHeight / 20;
          if (bls >= 600) font.bold = true;
          if ((grbit & 0x02) !== 0) font.italic = true;
          if ((grbit & 0x08) !== 0) font.strike = true;
          if (uls !== 0) font.underline = true;
          if (family) font.family = family;
          const color = resolvePaletteColor(palette, icv);
          if (color) font.color = color;
          fonts.push(font);
        }
        break;
      }
      case REC_XF: {
        if (d.length >= 16) {
          const fontIdx = readU16(d, 0);
          const numFmtId = readU16(d, 2);
          const alignByte = d[6];
          const hCode = alignByte & 0x07;
          const wrapText = (alignByte & 0x08) !== 0;
          const vCode = (alignByte >> 4) & 0x07;

          const alignment: SCellAlignment = {};
          if (hCode === 1) alignment.horizontal = 'left';
          else if (hCode === 2) alignment.horizontal = 'center';
          else if (hCode === 3) alignment.horizontal = 'right';
          else if (hCode === 5) alignment.horizontal = 'justify';
          if (vCode === 0) alignment.vertical = 'top';
          else if (vCode === 1) alignment.vertical = 'middle';
          else if (vCode === 2) alignment.vertical = 'bottom';
          if (wrapText) alignment.wrapText = true;

          let fillColor: string | undefined;
          let borders: SCellBorders | undefined;
          if (d.length >= 14) {
            const w10 = readU16(d, 10);
            const w12 = readU16(d, 12);
            const dgLeft = w10 & 0x0f;
            const dgRight = (w10 >> 4) & 0x0f;
            const dgTop = (w10 >> 8) & 0x0f;
            const dgBottom = (w10 >> 12) & 0x0f;
            const icvLeft = w12 & 0x7f;
            const icvRight = (w12 >> 7) & 0x7f;
            let icvTop = 0x40;
            let icvBottom = 0x40;

            if (d.length >= 20) {
              const dw14 = readU32(d, 14);
              icvTop = dw14 & 0x7f;
              icvBottom = (dw14 >> 7) & 0x7f;
              const fls = (dw14 >>> 26) & 0x3f;
              const fgIcv = readU16(d, 18) & 0x7f;
              if (fls === 1) {
                fillColor = resolvePaletteColor(palette, fgIcv);
              }
            }

            const buildSide = (code: number, icv: number): SCellBorderSide | undefined => {
              const mapped = mapBiff8BorderStyle(code);
              if (!mapped) return undefined;
              const color = resolveBorderPaletteColor(palette, icv);
              return color ? { ...mapped, color } : mapped;
            };

            const b: SCellBorders = {};
            const left = buildSide(dgLeft, icvLeft);
            const right = buildSide(dgRight, icvRight);
            const top = buildSide(dgTop, icvTop);
            const bottom = buildSide(dgBottom, icvBottom);
            if (left) b.left = left;
            if (right) b.right = right;
            if (top) b.top = top;
            if (bottom) b.bottom = bottom;
            if (Object.keys(b).length > 0) borders = b;
          }

          rawXfs.push({
            fontIdx,
            numFmtId,
            alignment: Object.keys(alignment).length > 0 ? alignment : undefined,
            fillColor,
            borders,
          });
        }
        break;
      }
      case REC_BOUNDSHEET: {
        if (d.length >= 8) {
          const pos = readU32(d, 0);
          const dtFlags = d[4];
          const sheetType = d[5];
          const { text: name } = readShortUnicodeString(d, 6);
          boundSheets.push({
            pos,
            hidden: (dtFlags & 0x03) !== 0,
            type: sheetType,
            name: name || `Sheet${boundSheets.length + 1}`,
          });
        }
        break;
      }
      case REC_SST: {
        const chunks: Uint8Array[] = [d];
        while (i + 1 < globalRecords.length && globalRecords[i + 1].opcode === REC_CONTINUE) {
          i += 1;
          chunks.push(globalRecords[i].data);
        }
        const reader = new ContinuedReader(chunks);
        reader.readU32(); // cstTotal
        const cstUnique = reader.readU32();
        sharedStrings = [];
        for (let s = 0; s < cstUnique && reader.remaining; s += 1) {
          sharedStrings.push(reader.readSstString());
        }
        break;
      }
      default:
        break;
    }
  }

  // Convert raw XFs to canonical workbook style table
  const now = new Date().toISOString();
  const workbook: SWorkbook = {
    id: `wb-${Date.now()}`,
    metadata: {
      fileName,
      title: getBaseWorkbookTitle(fileName),
      createdAt: now,
      modifiedAt: now,
      sourceFormat: 'xls',
      byteSize: bytes.byteLength,
      hasMacros,
      legacyUpgradeRequired: true,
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
    date1904,
    warnings: [],
    parseWarnings: warnings,
  };

  const xfToStyleId: Array<string | undefined> = rawXfs.map((xf) => {
    // BIFF8 quirk: font index 4 does not exist, so indices >= 5 map to fonts[idx - 1]
    const adjFontIdx = xf.fontIdx >= 5 ? xf.fontIdx - 1 : xf.fontIdx;
    const font = fonts[adjFontIdx];
    const numFmt = customNumFmts.get(xf.numFmtId) ?? getBuiltinNumFmt(xf.numFmtId) ?? 'General';
    if (!font && !xf.fillColor && !xf.borders && !xf.alignment && xf.numFmtId === 0) {
      return undefined;
    }
    const styleInput: Omit<SCellStyle, 'id'> = {
      numFmtId: xf.numFmtId,
      numFmt,
      font: font ? { ...font } : undefined,
      fill: xf.fillColor ? { pattern: 'solid', color: xf.fillColor } : undefined,
      borders: xf.borders ? { ...xf.borders } : undefined,
      alignment: xf.alignment ? { ...xf.alignment } : undefined,
    };
    const sid = getOrCreateStyleId(workbook, styleInput);
    return sid === DEFAULT_STYLE_ID ? undefined : sid;
  });

  const setCell = (
    ws: SWorksheet,
    row: number,
    col: number,
    cell: SCell,
    xfIdx: number,
  ): void => {
    const styleId = xfIdx >= 0 && xfIdx < xfToStyleId.length ? xfToStyleId[xfIdx] : undefined;
    if (styleId) cell.styleId = styleId;
    if (cell.type === 'empty' && !cell.styleId && !cell.formula) return;
    ws.cells[cellKey(row, col)] = cell;
    if (row + 1 > ws.rowCount) ws.rowCount = row + 1;
    if (col + 1 > ws.colCount) ws.colCount = col + 1;
  };

  // Decode each worksheet substream
  let sheetSeq = 1;
  for (const bs of boundSheets) {
    if (bs.type !== 0) continue; // skip chart/macro/dialog sheets
    if (bs.pos >= stream.length) {
      warnings.push({
        code: 'XLS_SHEET_OFFSET',
        message: `Worksheet "${bs.name}" offset (${bs.pos}) exceeds stream length.`,
        context: bs.name,
      });
      continue;
    }

    const ws: SWorksheet = {
      id: `ws-xls-${sheetSeq}`,
      name: bs.name,
      sheetId: sheetSeq,
      hidden: bs.hidden,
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

    const recs = readRecords(stream, bs.pos);
    let pendingFormulaCell: { row: number; col: number; xfIdx: number } | null = null;
    let isFrozenPane = false;

    for (const rec of recs) {
      const d = rec.data;
      try {
        switch (rec.opcode) {
          case REC_DEFCOLWIDTH: {
            if (d.length >= 2) {
              const defW = readU16(d, 0);
              if (defW > 0) ws.defaultColWidth = defW;
            }
            break;
          }
          case REC_COLINFO: {
            if (d.length >= 10) {
              const colFirst = readU16(d, 0);
              const colLast = Math.min(readU16(d, 2), colFirst + 256);
              const colDx = readU16(d, 4);
              const ixfe = readU16(d, 6);
              const grbit = readU16(d, 8);
              const width = Math.round((colDx / 256) * 100) / 100;
              const hidden = (grbit & 0x01) !== 0;
              const styleId =
                ixfe > 0 && ixfe < xfToStyleId.length ? xfToStyleId[ixfe] : undefined;
              for (let c = colFirst; c <= colLast; c += 1) {
                ws.colMeta[c] = {
                  width: width > 0 ? width : undefined,
                  hidden: hidden || undefined,
                  ...(styleId ? { styleId } : {}),
                };
              }
            }
            break;
          }
          case REC_ROW: {
            if (d.length >= 14) {
              const rIdx = readU16(d, 0);
              const miyRw = readU16(d, 6);
              const grbit = readU16(d, 12);
              const hidden = (grbit & 0x0020) !== 0;
              const heightPt = Math.round(((miyRw & 0x7fff) / 20) * 100) / 100;
              const ixfe = d.length >= 16 && (grbit & 0x0080) !== 0 ? readU16(d, 14) & 0x0fff : 0;
              const styleId =
                ixfe > 0 && ixfe < xfToStyleId.length ? xfToStyleId[ixfe] : undefined;
              if ((heightPt > 0 && (miyRw & 0x8000) === 0) || hidden || styleId) {
                ws.rowMeta[rIdx] = {
                  ...(heightPt > 0 && (miyRw & 0x8000) === 0 ? { height: heightPt } : {}),
                  ...(hidden ? { hidden: true } : {}),
                  ...(styleId ? { styleId } : {}),
                };
              }
            }
            break;
          }
          case REC_WINDOW2: {
            if (d.length >= 2) {
              const opts = readU16(d, 0);
              ws.showGridlines = (opts & 0x0002) !== 0;
              ws.showHeadings = (opts & 0x0004) !== 0;
              isFrozenPane = (opts & 0x0008) !== 0;
            }
            break;
          }
          case REC_PANE: {
            if (isFrozenPane && d.length >= 4) {
              const xSplit = readU16(d, 0);
              const ySplit = readU16(d, 2);
              if (xSplit > 0) ws.frozenCols = xSplit;
              if (ySplit > 0) ws.frozenRows = ySplit;
            }
            break;
          }
          case REC_MERGEDCELLS: {
            if (d.length >= 2) {
              const cmcs = readU16(d, 0);
              for (let m = 0; m < cmcs; m += 1) {
                const p = 2 + m * 8;
                if (p + 8 > d.length) break;
                const r1 = readU16(d, p);
                const r2 = readU16(d, p + 2);
                const c1 = readU16(d, p + 4);
                const c2 = readU16(d, p + 6);
                ws.merges.push({
                  startRow: Math.min(r1, r2),
                  startCol: Math.min(c1, c2),
                  endRow: Math.max(r1, r2),
                  endCol: Math.max(c1, c2),
                });
              }
            }
            break;
          }
          case REC_BLANK: {
            if (d.length >= 6) {
              setCell(ws, readU16(d, 0), readU16(d, 2), { value: null, type: 'empty' }, readU16(d, 4));
            }
            break;
          }
          case REC_MULBLANK: {
            if (d.length >= 6) {
              const row = readU16(d, 0);
              const colFirst = readU16(d, 2);
              const colLast = readU16(d, d.length - 2);
              for (let c = colFirst; c <= colLast; c += 1) {
                const p = 4 + (c - colFirst) * 2;
                if (p + 2 > d.length - 2) break;
                setCell(ws, row, c, { value: null, type: 'empty' }, readU16(d, p));
              }
            }
            break;
          }
          case REC_NUMBER: {
            if (d.length >= 14) {
              const row = readU16(d, 0);
              const col = readU16(d, 2);
              const xf = readU16(d, 4);
              const val = readF64(d, 6);
              setCell(ws, row, col, { value: val, type: 'number' }, xf);
            }
            break;
          }
          case REC_RK: {
            if (d.length >= 10) {
              const row = readU16(d, 0);
              const col = readU16(d, 2);
              const xf = readU16(d, 4);
              const val = decodeRK(readU32(d, 6));
              setCell(ws, row, col, { value: val, type: 'number' }, xf);
            }
            break;
          }
          case REC_MULRK: {
            if (d.length >= 12) {
              const row = readU16(d, 0);
              const colFirst = readU16(d, 2);
              const colLast = readU16(d, d.length - 2);
              for (let c = colFirst; c <= colLast; c += 1) {
                const p = 4 + (c - colFirst) * 6;
                if (p + 6 > d.length - 2) break;
                const xf = readU16(d, p);
                const val = decodeRK(readU32(d, p + 2));
                setCell(ws, row, c, { value: val, type: 'number' }, xf);
              }
            }
            break;
          }
          case REC_LABELSST: {
            if (d.length >= 10) {
              const row = readU16(d, 0);
              const col = readU16(d, 2);
              const xf = readU16(d, 4);
              const isst = readU32(d, 6);
              const text = sharedStrings[isst] ?? '';
              setCell(ws, row, col, { value: text, type: 'string' }, xf);
            }
            break;
          }
          case REC_LABEL: {
            if (d.length >= 9) {
              const row = readU16(d, 0);
              const col = readU16(d, 2);
              const xf = readU16(d, 4);
              const { text } = readLongUnicodeString(d, 6);
              setCell(ws, row, col, { value: text, type: 'string' }, xf);
            }
            break;
          }
          case REC_RSTRING: {
            if (d.length >= 9) {
              const row = readU16(d, 0);
              const col = readU16(d, 2);
              const xf = readU16(d, 4);
              const cch = readU16(d, 6);
              const text = decodeAscii(d, 8, cch);
              setCell(ws, row, col, { value: text, type: 'string' }, xf);
            }
            break;
          }
          case REC_BOOLERR: {
            if (d.length >= 8) {
              const row = readU16(d, 0);
              const col = readU16(d, 2);
              const xf = readU16(d, 4);
              const valByte = d[6];
              const isError = d[7] !== 0;
              if (isError) {
                setCell(
                  ws,
                  row,
                  col,
                  { value: BIFF_ERROR_MAP[valByte] ?? '#VALUE!', type: 'error' },
                  xf,
                );
              } else {
                setCell(ws, row, col, { value: valByte !== 0, type: 'boolean' }, xf);
              }
            }
            break;
          }
          case REC_FORMULA: {
            if (d.length >= 20) {
              const row = readU16(d, 0);
              const col = readU16(d, 2);
              const xf = readU16(d, 4);
              const tag = d[12] === 0xff && d[13] === 0xff ? d[6] : -1;
              pendingFormulaCell = null;
              if (tag === 0x00) {
                // String result follows in REC_STRING (0x0207)
                pendingFormulaCell = { row, col, xfIdx: xf };
                setCell(ws, row, col, { value: '', type: 'string' }, xf);
              } else if (tag === 0x01) {
                setCell(ws, row, col, { value: d[8] !== 0, type: 'boolean' }, xf);
              } else if (tag === 0x02) {
                setCell(
                  ws,
                  row,
                  col,
                  { value: BIFF_ERROR_MAP[d[8]] ?? '#VALUE!', type: 'error' },
                  xf,
                );
              } else if (tag === 0x03) {
                setCell(ws, row, col, { value: null, type: 'empty' }, xf);
              } else {
                const num = readF64(d, 6);
                setCell(
                  ws,
                  row,
                  col,
                  Number.isFinite(num)
                    ? { value: num, type: 'number' }
                    : { value: null, type: 'empty' },
                  xf,
                );
              }
            }
            break;
          }
          case REC_STRING: {
            if (pendingFormulaCell && d.length >= 3) {
              const { text } = readLongUnicodeString(d, 0);
              setCell(
                ws,
                pendingFormulaCell.row,
                pendingFormulaCell.col,
                { value: text, type: 'string' },
                pendingFormulaCell.xfIdx,
              );
              pendingFormulaCell = null;
            }
            break;
          }
          default:
            if (rec.opcode !== REC_CONTINUE) {
              pendingFormulaCell = null;
            }
            break;
        }
      } catch (err) {
        warnings.push({
          code: 'XLS_RECORD_ERR',
          message: `Skipped malformed BIFF record 0x${rec.opcode.toString(16)}: ${
            err instanceof Error ? err.message : String(err)
          }`,
          context: ws.name,
        });
      }
    }

    // BIFF8 formulas store compiled RPN bytecode; keep cached values cleanly
    void readI16;
    workbook.sheets.push(ws);
  }

  if (workbook.sheets.length === 0) {
    warnings.push({
      code: 'XLS_NO_SHEETS',
      message: 'Legacy .xls stream contained no readable worksheets; created blank Sheet1.',
    });
    workbook.sheets.push({
      id: 'ws-xls-1',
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
  workbook.warnings = [
    'Legacy binary .xls file loaded (cached values preserved). Saving upgrades non-destructively to .xlsx.',
    ...warnings.map((w) => (w.context ? `${w.message} (${w.context})` : w.message)),
  ];

  return workbook;
}
