import * as CFB from 'cfb';
import JSZip from 'jszip';
import { beforeEach, describe, expect, it } from 'vitest';
import { OpcPackage } from '../formats/vsdx/opcPackage';
import {
  cellKey,
  colToLetter,
  expandRange,
  formatA1,
  formatRangeA1,
  letterToCol,
  parseA1,
  parseCellKey,
  parseRangeA1,
  shiftFormulaRefs,
} from './cellAddress';
import {
  createAddSheetCommand,
  createDeleteSheetCommand,
  createRenameSheetCommand,
  createReorderSheetCommand,
  createSetCellCommand,
  SheetCommandStack,
} from './commandStack';
import { readDelimitedBytes, writeDelimitedBytes } from './formats/csv/codec';
import { readWorkbookBytes, writeWorkbookBytes } from './formats/io';
import { readOdsBytes } from './formats/ods/reader';
import { writeOdsBytes } from './formats/ods/writer';
import { readXlsBytes, decodeRK } from './formats/xls/reader';
import { readXlsxBytes } from './formats/xlsx/reader';
import { writeXlsxBytes } from './formats/xlsx/writer';
import {
  createEmptyWorkbook,
  createEmptyWorksheet,
  getOrCreateStyleId,
  parseLiteralValue,
} from './workbookFactory';
import { useSheetStore } from '@/store/useSheetStore';

// Avoid unused import warnings while verifying direct ods/io exports exist
void readOdsBytes;
void writeWorkbookBytes;

// ---------------------------------------------------------------------------
// Helpers to build binary BIFF8 records for synthetic `.xls` testing
// ---------------------------------------------------------------------------

function makeRec(opcode: number, payload: Uint8Array): Uint8Array {
  const out = new Uint8Array(4 + payload.length);
  const dv = new DataView(out.buffer);
  dv.setUint16(0, opcode, true);
  dv.setUint16(2, payload.length, true);
  out.set(payload, 4);
  return out;
}

function concatBytes(parts: readonly Uint8Array[]): Uint8Array {
  let total = 0;
  for (const p of parts) total += p.length;
  const out = new Uint8Array(total);
  let pos = 0;
  for (const p of parts) {
    out.set(p, pos);
    pos += p.length;
  }
  return out;
}

function encodeBiff8AsciiString(str: string, lengthBytes: 1 | 2 = 2): Uint8Array {
  const out = new Uint8Array(lengthBytes + 1 + str.length);
  const dv = new DataView(out.buffer);
  if (lengthBytes === 1) dv.setUint8(0, str.length);
  else dv.setUint16(0, str.length, true);
  dv.setUint8(lengthBytes, 0x00); // compressed Latin-1
  for (let i = 0; i < str.length; i += 1) {
    out[lengthBytes + 1 + i] = str.charCodeAt(i) & 0xff;
  }
  return out;
}

function makeBofRec(dt: number): Uint8Array {
  const p = new Uint8Array(16);
  const dv = new DataView(p.buffer);
  dv.setUint16(0, 0x0600, true); // BIFF8
  dv.setUint16(2, dt, true); // 0x0005 workbook, 0x0010 worksheet
  return makeRec(0x0809, p);
}

function makeUint16Rec(opcode: number, value: number): Uint8Array {
  const p = new Uint8Array(2);
  new DataView(p.buffer).setUint16(0, value, true);
  return makeRec(opcode, p);
}

function makeSyntheticXls(): Uint8Array {
  // Workbook globals
  const bofWb = makeBofRec(0x0005);
  const date1904 = makeUint16Rec(0x0022, 1);

  // FONT #0 (default) & FONT #1 (bold red)
  const font0 = (() => {
    const p = new Uint8Array(14 + 2 + 5);
    const dv = new DataView(p.buffer);
    dv.setUint16(0, 220, true); // 11pt
    dv.setUint16(2, 0, true);
    dv.setUint16(4, 0x7fff, true);
    dv.setUint16(6, 400, true);
    p.set(encodeBiff8AsciiString('Arial', 1), 14);
    return makeRec(0x0031, p.slice(0, 14 + 1 + 1 + 5));
  })();
  const font1 = (() => {
    const p = new Uint8Array(14 + 1 + 1 + 7);
    const dv = new DataView(p.buffer);
    dv.setUint16(0, 280, true); // 14pt
    dv.setUint16(2, 0x0002, true); // italic
    dv.setUint16(4, 10, true); // indexed color 10 = red
    dv.setUint16(6, 700, true); // bold
    p.set(encodeBiff8AsciiString('Calibri', 1), 14);
    return makeRec(0x0031, p);
  })();

  // Custom FORMAT 164 = "$#,##0.00"
  const fmtStr = '$#,##0.00';
  const fmtRec = (() => {
    const enc = encodeBiff8AsciiString(fmtStr, 2);
    const p = new Uint8Array(2 + enc.length);
    new DataView(p.buffer).setUint16(0, 164, true);
    p.set(enc, 2);
    return makeRec(0x041e, p);
  })();

  // XF #0 (default) and XF #1 (font1, fmt 164, solid yellow fill indexed 13, center align)
  const makeXf = (fontIdx: number, fmtIdx: number, hAlign: number, fillBgIdx: number) => {
    const p = new Uint8Array(20);
    const dv = new DataView(p.buffer);
    dv.setUint16(0, fontIdx, true);
    dv.setUint16(2, fmtIdx, true);
    dv.setUint16(4, 0, true); // cell XF
    dv.setUint8(6, hAlign & 0x07);
    if (fillBgIdx > 0) {
      dv.setUint32(14, 1 << 26, true); // solid pattern in dw14 (BIFF8 XF offset 14)
      dv.setUint16(18, fillBgIdx & 0x7f, true); // icvFore
    }
    return makeRec(0x00e0, p);
  };
  const xf0 = makeXf(0, 0, 0, 0);
  const xf1 = makeXf(1, 164, 2, 13);

  // SST split across a CONTINUE record right in the middle of string #0!
  // String 0 = "HelloWorld", String 1 = "Second"
  const s0PartA = new Uint8Array([10, 0, 0x00, 0x48, 0x65, 0x6c, 0x6c, 0x6f]); // len=10, flags=0, "Hello"
  const s0PartB = new Uint8Array([0x00, 0x57, 0x6f, 0x72, 0x6c, 0x64]); // continue flags=0, "World"
  const s1 = encodeBiff8AsciiString('Second', 2);
  const sstHeader = new Uint8Array(8);
  const sstDv = new DataView(sstHeader.buffer);
  sstDv.setUint32(0, 2, true); // cstTotal
  sstDv.setUint32(4, 2, true); // cstUnique
  const sstRec = makeRec(0x00fc, concatBytes([sstHeader, s0PartA]));
  const contRec = makeRec(0x003c, concatBytes([s0PartB, s1]));

  // Worksheet bytes
  const wsBof = makeBofRec(0x0010);
  const colInfo = (() => {
    const p = new Uint8Array(12);
    const dv = new DataView(p.buffer);
    dv.setUint16(0, 0, true); // colFirst
    dv.setUint16(2, 0, true); // colLast
    dv.setUint16(4, 20 * 256, true); // width = 20 chars
    return makeRec(0x007d, p);
  })();
  const rowRec = (() => {
    const p = new Uint8Array(16);
    const dv = new DataView(p.buffer);
    dv.setUint16(0, 0, true); // row 0
    dv.setUint16(6, 28 * 20, true); // 28 pt
    dv.setUint16(12, 0x0040, true); // custom height flag
    return makeRec(0x0208, p);
  })();
  // LABELSST (0,0) -> SST #0 ("HelloWorld") with XF #1
  const labelSst = (() => {
    const p = new Uint8Array(10);
    const dv = new DataView(p.buffer);
    dv.setUint16(0, 0, true);
    dv.setUint16(2, 0, true);
    dv.setUint16(4, 1, true); // xf1
    dv.setUint32(6, 0, true); // sst idx 0
    return makeRec(0x00fd, p);
  })();
  // NUMBER (0,1) -> 42.5
  const numberRec = (() => {
    const p = new Uint8Array(14);
    const dv = new DataView(p.buffer);
    dv.setUint16(0, 0, true);
    dv.setUint16(2, 1, true);
    dv.setUint16(4, 0, true);
    dv.setFloat64(6, 42.5, true);
    return makeRec(0x0203, p);
  })();
  // RK (0,2) -> integer 1234 (0x02 = int)
  const rkRec = (() => {
    const p = new Uint8Array(10);
    const dv = new DataView(p.buffer);
    dv.setUint16(0, 0, true);
    dv.setUint16(2, 2, true);
    dv.setUint16(4, 0, true);
    dv.setInt32(6, (1234 << 2) | 0x02, true);
    return makeRec(0x027e, p);
  })();
  // MULRK (1,0..1) -> 10.25 (1025 div 100) and -7 (int)
  const mulRk = (() => {
    const p = new Uint8Array(4 + 2 * 6 + 2);
    const dv = new DataView(p.buffer);
    dv.setUint16(0, 1, true); // row 1
    dv.setUint16(2, 0, true); // colFirst = 0
    dv.setUint16(4, 0, true); // xf
    dv.setInt32(6, (1025 << 2) | 0x03, true); // div100 + int
    dv.setUint16(10, 0, true); // xf
    dv.setInt32(12, (-7 << 2) | 0x02, true); // int
    dv.setUint16(16, 1, true); // colLast = 1
    return makeRec(0x00bd, p);
  })();
  // LABEL (1,2) -> "Inline"
  const labelRec = (() => {
    const enc = encodeBiff8AsciiString('Inline', 2);
    const p = new Uint8Array(6 + enc.length);
    const dv = new DataView(p.buffer);
    dv.setUint16(0, 1, true);
    dv.setUint16(2, 2, true);
    dv.setUint16(4, 0, true);
    p.set(enc, 6);
    return makeRec(0x0204, p);
  })();
  // BOOLERR (2,0) -> true, (2,1) -> #DIV/0!
  const boolRec = (() => {
    const p = new Uint8Array(8);
    const dv = new DataView(p.buffer);
    dv.setUint16(0, 2, true);
    dv.setUint16(2, 0, true);
    dv.setUint16(4, 0, true);
    dv.setUint8(6, 1);
    dv.setUint8(7, 0); // bool
    return makeRec(0x0205, p);
  })();
  const errRec = (() => {
    const p = new Uint8Array(8);
    const dv = new DataView(p.buffer);
    dv.setUint16(0, 2, true);
    dv.setUint16(2, 1, true);
    dv.setUint16(4, 0, true);
    dv.setUint8(6, 0x07); // #DIV/0!
    dv.setUint8(7, 1); // error
    return makeRec(0x0205, p);
  })();
  // FORMULA (2,2) -> string cached result via following STRING record
  const formulaRec = (() => {
    const p = new Uint8Array(22);
    const dv = new DataView(p.buffer);
    dv.setUint16(0, 2, true);
    dv.setUint16(2, 2, true);
    dv.setUint16(4, 0, true);
    dv.setUint8(6, 0x00); // string result tag
    dv.setUint16(12, 0xffff, true);
    dv.setUint16(20, 0, true); // cce = 0
    return makeRec(0x0006, p);
  })();
  const stringRec = makeRec(0x0207, encodeBiff8AsciiString('FormulaText', 2));

  // MERGEDCELLS: row 3, cols 0..2
  const mergedRec = (() => {
    const p = new Uint8Array(10);
    const dv = new DataView(p.buffer);
    dv.setUint16(0, 1, true); // count
    dv.setUint16(2, 3, true); // rwFirst
    dv.setUint16(4, 3, true); // rwLast
    dv.setUint16(6, 0, true); // colFirst
    dv.setUint16(8, 2, true); // colLast
    return makeRec(0x00e5, p);
  })();
  // WINDOW2: gridlines off (0x0002=0), frozen panes on (0x0008)
  const window2Rec = (() => {
    const p = new Uint8Array(18);
    new DataView(p.buffer).setUint16(0, 0x0008, true); // showGridlines=false, frozen=true
    return makeRec(0x023e, p);
  })();
  // PANE: freeze 1 col, 2 rows
  const paneRec = (() => {
    const p = new Uint8Array(10);
    const dv = new DataView(p.buffer);
    dv.setUint16(0, 1, true); // x (frozenCols)
    dv.setUint16(2, 2, true); // y (frozenRows)
    return makeRec(0x0041, p);
  })();
  const wsEof = makeRec(0x000a, new Uint8Array(0));

  const wsBytes = concatBytes([
    wsBof,
    colInfo,
    rowRec,
    labelSst,
    numberRec,
    rkRec,
    mulRk,
    labelRec,
    boolRec,
    errRec,
    formulaRec,
    stringRec,
    mergedRec,
    window2Rec,
    paneRec,
    wsEof,
  ]);

  // Build BOUNDSHEET with placeholder offset, then patch exact byte offset
  const sheetNameEnc = encodeBiff8AsciiString('Summary', 1);
  const boundSheetPayload = new Uint8Array(6 + sheetNameEnc.length);
  boundSheetPayload.set(sheetNameEnc, 6);
  const boundSheetRec = makeRec(0x0085, boundSheetPayload);
  const wbEof = makeRec(0x000a, new Uint8Array(0));

  const globals = concatBytes([
    bofWb,
    date1904,
    font0,
    font1,
    fmtRec,
    xf0,
    xf1,
    sstRec,
    contRec,
    boundSheetRec,
    wbEof,
  ]);

  // Patch BOUNDSHEET pos = globals.length
  const bsOffsetInGlobals =
    globals.length - wbEof.length - boundSheetRec.length + 4; // +4 skips rec header
  new DataView(globals.buffer).setUint32(bsOffsetInGlobals, globals.length, true);

  const workbookStream = concatBytes([globals, wsBytes]);
  const cfb = CFB.utils.cfb_new();
  CFB.utils.cfb_add(cfb, 'Workbook', workbookStream);
  const out = CFB.write(cfb, { type: 'array' }) as Uint8Array | number[];
  return out instanceof Uint8Array ? out : new Uint8Array(out);
}

// ---------------------------------------------------------------------------
// Tests
// ---------------------------------------------------------------------------

describe('MT2: Core Spreadsheet Model & Native File I/O', () => {
  beforeEach(() => {
    useSheetStore.getState().resetStore();
  });

  describe('cellAddress helpers', () => {
    it('converts column indices and A1 addresses bidirectionally', () => {
      expect(colToLetter(0)).toBe('A');
      expect(colToLetter(25)).toBe('Z');
      expect(colToLetter(26)).toBe('AA');
      expect(colToLetter(701)).toBe('ZZ');
      expect(colToLetter(702)).toBe('AAA');
      expect(letterToCol('A')).toBe(0);
      expect(letterToCol('aa')).toBe(26);
      expect(letterToCol('AAA')).toBe(702);

      expect(cellKey(4, 7)).toBe('4:7');
      expect(parseCellKey('4:7')).toEqual({ row: 4, col: 7 });
      expect(parseCellKey('bad')).toBeNull();

      expect(formatA1(0, 0)).toBe('A1');
      expect(formatA1(9, 2, true, false)).toBe('$C10');
      expect(parseA1('$B$12')).toEqual({ row: 11, col: 1 });
      expect(parseA1('invalid')).toBeNull();

      const range = parseRangeA1('C4:A2');
      expect(range).toEqual({ startRow: 1, startCol: 0, endRow: 3, endCol: 2 });
      expect(formatRangeA1(range!)).toBe('A2:C4');
      expect(expandRange({ startRow: 0, startCol: 0, endRow: 1, endCol: 1 })).toEqual([
        { row: 0, col: 0 },
        { row: 0, col: 1 },
        { row: 1, col: 0 },
        { row: 1, col: 1 },
      ]);
    });

    it('shifts relative formula refs while preserving anchors, sheet prefixes, and literals', () => {
      expect(shiftFormulaRefs('A1+$B1+C$1+$D$1', 2, 3)).toBe('D3+$B3+F$1+$D$1');
      expect(shiftFormulaRefs('Sheet2!A1+"A1 B2"+LOG10(A2)', 1, 1)).toBe(
        'Sheet2!B2+"A1 B2"+LOG10(B3)',
      );
      expect(shiftFormulaRefs("'My Sheet'!B2:C3", 1, 0)).toBe("'My Sheet'!B3:C4");
    });
  });

  describe('workbookFactory & SheetCommandStack', () => {
    it('preserves leading zeros as strings and deduplicates identical styles', () => {
      expect(parseLiteralValue('00123')).toEqual({ value: '00123', type: 'string' });
      expect(parseLiteralValue('42.5')).toEqual({ value: 42.5, type: 'number' });
      expect(parseLiteralValue('TRUE')).toEqual({ value: true, type: 'boolean' });
      expect(parseLiteralValue('#DIV/0!')).toEqual({ value: '#DIV/0!', type: 'error' });
      expect(parseLiteralValue('')).toEqual({ value: null, type: 'empty' });

      const wb = createEmptyWorkbook('Styles.xlsx');
      const s1 = getOrCreateStyleId(wb, { font: { bold: true, color: '#ff0000' } });
      const s2 = getOrCreateStyleId(wb, { font: { bold: true, color: '#FF0000' } });
      const s3 = getOrCreateStyleId(wb, { font: { italic: true } });
      expect(s1).toBe(s2);
      expect(s3).not.toBe(s1);
    });

    it('supports execute, undo, redo, redo truncation, nested transactions, rollback, and maxDepth', () => {
      let wb = createEmptyWorkbook('Cmd.xlsx');
      const sheetId = wb.sheets[0].id;
      const stack = new SheetCommandStack({ maxDepth: 2 });

      wb = stack.execute(
        createSetCellCommand(sheetId, 0, 0, { value: 'one', type: 'string' }),
        wb,
      );
      wb = stack.execute(
        createSetCellCommand(sheetId, 0, 1, { value: 2, type: 'number' }),
        wb,
      );
      wb = stack.execute(
        createSetCellCommand(sheetId, 0, 2, { value: 3, type: 'number' }),
        wb,
      );

      // maxDepth = 2 -> only last 2 commands undoable
      wb = stack.undo(wb).state;
      wb = stack.undo(wb).state;
      expect(stack.canUndo).toBe(false);
      expect(wb.sheets[0].cells['0:0']?.value).toBe('one');
      expect(wb.sheets[0].cells['0:1']).toBeUndefined();

      // Redo truncation on new edit
      wb = stack.execute(
        createSetCellCommand(sheetId, 1, 0, { value: 'branch', type: 'string' }),
        wb,
      );
      expect(stack.canRedo).toBe(false);

      // Nested transaction rollback
      stack.beginTransaction('outer');
      wb = stack.execute(
        createSetCellCommand(sheetId, 2, 0, { value: 'a', type: 'string' }),
        wb,
      );
      stack.beginTransaction('inner');
      wb = stack.execute(
        createSetCellCommand(sheetId, 2, 1, { value: 'b', type: 'string' }),
        wb,
      );
      wb = stack.rollback(wb);
      expect(wb.sheets[0].cells['2:1']).toBeUndefined();
      expect(wb.sheets[0].cells['2:0']?.value).toBe('a');
      stack.commit();
      wb = stack.undo(wb).state;
      expect(wb.sheets[0].cells['2:0']).toBeUndefined();

      // Sheet lifecycle commands
      const ws2 = createEmptyWorksheet('ws-extra', 'Details', 2);
      wb = stack.execute(createAddSheetCommand(ws2), wb);
      expect(wb.sheets.map((s) => s.name)).toEqual(['Sheet1', 'Details']);
      wb = stack.execute(createRenameSheetCommand('ws-extra', 'Specs'), wb);
      wb = stack.execute(createReorderSheetCommand(1, 0), wb);
      expect(wb.sheets.map((s) => s.name)).toEqual(['Specs', 'Sheet1']);
      wb = stack.execute(createDeleteSheetCommand('ws-extra'), wb);
      expect(wb.sheets.map((s) => s.name)).toEqual(['Sheet1']);
      wb = stack.undo(wb).state;
      expect(wb.sheets.map((s) => s.name)).toEqual(['Specs', 'Sheet1']);
    });
  });

  describe('.xlsx & .xlsm OPC XML round-trip', () => {
    it('round-trips multi-sheet content, formulas, styles, merges, sizes, panes, and named ranges', async () => {
      const wb = createEmptyWorkbook('Report.xlsx', 'xlsx');
      wb.metadata.title = 'Quarterly Report';
      wb.metadata.creator = 'TDP Kit Test';
      wb.date1904 = true;

      const boldStyle = getOrCreateStyleId(wb, {
        numFmt: '$#,##0.00',
        font: { family: 'Calibri', size: 12, bold: true, italic: true, color: '#1F4E79' },
        fill: { color: '#D9E1F2', pattern: 'solid' },
        borders: {
          bottom: { style: 'medium', color: '#1F4E79' },
        },
        alignment: { horizontal: 'center', vertical: 'middle', wrapText: true },
      });

      const s1 = wb.sheets[0];
      s1.name = 'Sales';
      s1.showGridlines = false;
      s1.frozenRows = 1;
      s1.frozenCols = 1;
      s1.colMeta[0] = { width: 18 };
      s1.rowMeta[0] = { height: 24 };
      s1.merges = [{ startRow: 0, startCol: 0, endRow: 0, endCol: 1 }];
      s1.cells[cellKey(0, 0)] = { value: 'Q1 Revenue', type: 'string', styleId: boldStyle };
      s1.cells[cellKey(1, 0)] = { value: 1250.5, type: 'number', styleId: boldStyle };
      s1.cells[cellKey(1, 1)] = { value: true, type: 'boolean' };
      s1.cells[cellKey(1, 2)] = { value: '#N/A', type: 'error' };
      s1.cells[cellKey(2, 0)] = {
        value: 1250.5,
        type: 'number',
        formula: 'SUM(A2:A2)',
      };

      const s2 = createEmptyWorksheet('ws-2', 'Notes', 2);
      s2.cells[cellKey(0, 0)] = { value: 'Line 1\nLine 2', type: 'string' };
      wb.sheets.push(s2);
      wb.namedRanges.push({ name: 'RevenueCell', formula: 'Sales!$A$2' });

      const bytes = await writeXlsxBytes(wb, 'xlsx');
      const parsed = await readXlsxBytes(bytes, 'Report.xlsx');

      expect(parsed.metadata.title).toBe('Quarterly Report');
      expect(parsed.metadata.creator).toBe('TDP Kit Test');
      expect(parsed.date1904).toBe(true);
      expect(parsed.sheets).toHaveLength(2);
      expect(parsed.namedRanges[0]).toEqual({ name: 'RevenueCell', formula: 'Sales!$A$2' });

      const ps1 = parsed.sheets[0];
      expect(ps1.name).toBe('Sales');
      expect(ps1.showGridlines).toBe(false);
      expect(ps1.frozenRows).toBe(1);
      expect(ps1.frozenCols).toBe(1);
      expect(ps1.colMeta[0]?.width).toBeCloseTo(18, 1);
      expect(ps1.rowMeta[0]?.height).toBeCloseTo(24, 1);
      expect(ps1.merges).toEqual([{ startRow: 0, startCol: 0, endRow: 0, endCol: 1 }]);
      expect(ps1.cells['0:0']?.value).toBe('Q1 Revenue');
      expect(ps1.cells['1:0']?.value).toBe(1250.5);
      expect(ps1.cells['1:1']?.value).toBe(true);
      expect(ps1.cells['1:2']).toMatchObject({ value: '#N/A', type: 'error' });
      expect(ps1.cells['2:0']).toMatchObject({ value: 1250.5, formula: 'SUM(A2:A2)' });

      const pStyle = parsed.styles[ps1.cells['0:0']!.styleId!];
      expect(pStyle.numFmt).toBe('$#,##0.00');
      expect(pStyle.font?.bold).toBe(true);
      expect(pStyle.font?.italic).toBe(true);
      expect(pStyle.font?.color).toBe('#1F4E79');
      expect(pStyle.fill?.color).toBe('#D9E1F2');
      expect(pStyle.borders?.bottom?.style).toBe('medium');
      expect(pStyle.alignment?.horizontal).toBe('center');
      expect(pStyle.alignment?.wrapText).toBe(true);

      expect(parsed.sheets[1].cells['0:0']?.value).toBe('Line 1\nLine 2');
    });

    it('expands OOXML shared formulas accurately', async () => {
      const wb = createEmptyWorkbook('Shared.xlsx');
      const baseBytes = await writeXlsxBytes(wb, 'xlsx');
      const pkg = await OpcPackage.fromBytes(baseBytes);
      pkg.setText(
        'xl/worksheets/sheet1.xml',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><v>10</v></c><c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f><v>20</v></c></row>
    <row r="2"><c r="A2"><v>15</v></c><c r="B2"><f t="shared" si="0"/><v>30</v></c></row>
    <row r="3"><c r="A3"><v>20</v></c><c r="B3"><f t="shared" si="0"/><v>40</v></c></row>
  </sheetData>
</worksheet>`,
      );
      const parsed = await readXlsxBytes(await pkg.toBytes(), 'Shared.xlsx');
      expect(parsed.sheets[0].cells['0:1']?.formula).toBe('A1*2');
      expect(parsed.sheets[0].cells['1:1']?.formula).toBe('A2*2');
      expect(parsed.sheets[0].cells['2:1']?.formula).toBe('A3*2');
    });

    it('preserves opaque vbaProject.bin, theme, and customXml byte-for-byte on .xlsm save and strips on .xlsx downgrade', async () => {
      const base = createEmptyWorkbook('Macro.xlsm', 'xlsm');
      const baseBytes = await writeXlsxBytes(base, 'xlsm');
      const pkg = await OpcPackage.fromBytes(baseBytes);

      const vbaBytes = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xde, 0xad, 0xbe, 0xef, 0x42]);
      const themeBytes = new TextEncoder().encode(
        '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Custom"/>',
      );
      const customXmlBytes = new TextEncoder().encode('<custom><k>v</k></custom>');

      pkg.setBinary('xl/vbaProject.bin', vbaBytes);
      pkg.setBinary('xl/theme/theme1.xml', themeBytes);
      pkg.setBinary('customXml/item1.xml', customXmlBytes);
      pkg.setOverrideContentType(
        '/xl/vbaProject.bin',
        'application/vnd.ms-office.vbaProject',
      );
      pkg.addRelationship(
        'xl/workbook.xml',
        'http://schemas.microsoft.com/office/2006/relationships/vbaProject',
        'vbaProject.bin',
      );

      const xlsmBytes = await pkg.toBytes();
      const parsed = await readXlsxBytes(xlsmBytes, 'Macro.xlsm');
      expect(parsed.metadata.hasMacros).toBe(true);
      expect(parsed.preservedParts).toEqual(
        expect.arrayContaining(['xl/vbaProject.bin', 'xl/theme/theme1.xml', 'customXml/item1.xml']),
      );

      // Mutate and save back as .xlsm
      parsed.sheets[0].cells['0:0'] = { value: 'Edited', type: 'string' };
      const resavedXlsm = await writeXlsxBytes(parsed, 'xlsm');
      const outPkg = await OpcPackage.fromBytes(resavedXlsm);
      expect(outPkg.getBinary('xl/vbaProject.bin')).toEqual(vbaBytes);
      expect(outPkg.getBinary('xl/theme/theme1.xml')).toEqual(themeBytes);
      expect(outPkg.getBinary('customXml/item1.xml')).toEqual(customXmlBytes);

      // Downgrade to .xlsx -> strips xl/vbaProject.bin and its relationship
      const downgradedXlsx = await writeXlsxBytes(parsed, 'xlsx');
      const xlsxPkg = await OpcPackage.fromBytes(downgradedXlsx);
      expect(xlsxPkg.hasPart('xl/vbaProject.bin')).toBe(false);
      expect(
        xlsxPkg
          .getRelationships('xl/workbook.xml')
          .some((r) => r.target.includes('vbaProject')),
      ).toBe(false);
      expect(xlsxPkg.getBinary('xl/theme/theme1.xml')).toEqual(themeBytes);
    });
  });

  describe('.xls BIFF8 binary reader', () => {
    it('decodes RK numbers accurately', () => {
      expect(decodeRK((42 << 2) | 0x02)).toBe(42);
      expect(decodeRK((12345 << 2) | 0x03)).toBe(123.45);
      expect(decodeRK((-15 << 2) | 0x02)).toBe(-15);
    });

    it('reads a real synthetic OLE2 CFB .xls with SST CONTINUE split, styles, merges, and panes', async () => {
      const xlsBytes = makeSyntheticXls();
      const wb = await readXlsBytes(xlsBytes, 'Legacy.xls');

      expect(wb.metadata.sourceFormat).toBe('xls');
      expect(wb.metadata.legacyUpgradeRequired).toBe(true);
      expect(wb.date1904).toBe(true);
      expect(wb.sheets).toHaveLength(1);

      const ws = wb.sheets[0];
      expect(ws.name).toBe('Summary');
      expect(ws.showGridlines).toBe(false);
      expect(ws.frozenCols).toBe(1);
      expect(ws.frozenRows).toBe(2);
      expect(ws.colMeta[0]?.width).toBeCloseTo(20, 1);
      expect(ws.rowMeta[0]?.height).toBeCloseTo(28, 1);
      expect(ws.merges).toEqual([{ startRow: 3, startCol: 0, endRow: 3, endCol: 2 }]);

      expect(ws.cells['0:0']?.value).toBe('HelloWorld');
      expect(ws.cells['0:1']?.value).toBe(42.5);
      expect(ws.cells['0:2']?.value).toBe(1234);
      expect(ws.cells['1:0']?.value).toBe(10.25);
      expect(ws.cells['1:1']?.value).toBe(-7);
      expect(ws.cells['1:2']?.value).toBe('Inline');
      expect(ws.cells['2:0']).toMatchObject({ value: true, type: 'boolean' });
      expect(ws.cells['2:1']).toMatchObject({ value: '#DIV/0!', type: 'error' });
      expect(ws.cells['2:2']?.value).toBe('FormulaText');

      const st = wb.styles[ws.cells['0:0']!.styleId!];
      expect(st.font?.bold).toBe(true);
      expect(st.font?.italic).toBe(true);
      expect(st.numFmt).toBe('$#,##0.00');
      expect(st.alignment?.horizontal).toBe('center');
    });

    it('throws gracefully or records warning on malformed bytes', async () => {
      await expect(readWorkbookBytes(new Uint8Array([1, 2, 3, 4]), 'broken.xls')).rejects.toThrow();
    });
  });

  describe('.ods round-trip', () => {
    it('round-trips sheets, values, formulas, merges, styles, and stores uncompressed mimetype', async () => {
      const wb = createEmptyWorkbook('Budget.ods', 'ods');
      const styleId = getOrCreateStyleId(wb, {
        font: { bold: true, color: '#006600' },
        fill: { color: '#EEFFEE', pattern: 'solid' },
        alignment: { horizontal: 'right' },
      });
      const ws = wb.sheets[0];
      ws.name = 'Plan';
      ws.merges = [{ startRow: 0, startCol: 0, endRow: 0, endCol: 1 }];
      ws.cells['0:0'] = { value: 'Header', type: 'string', styleId };
      ws.cells['1:0'] = { value: 250, type: 'number', styleId };
      ws.cells['1:1'] = { value: 500, type: 'number', formula: 'A2*2' };
      ws.cells['2:0'] = { value: true, type: 'boolean' };

      const ws2 = createEmptyWorksheet('ws-ods-2', 'Extra', 2);
      ws2.cells['0:0'] = { value: 'Notes', type: 'string' };
      wb.sheets.push(ws2);

      const odsBytes = await writeOdsBytes(wb);
      const zip = await JSZip.loadAsync(odsBytes);
      const mimeEntry = zip.file('mimetype');
      expect(mimeEntry).not.toBeNull();
      expect(await mimeEntry!.async('string')).toBe('application/vnd.oasis.opendocument.spreadsheet');

      const parsed = await readWorkbookBytes(odsBytes, 'Budget.ods');
      expect(parsed.sheets.map((s) => s.name)).toEqual(['Plan', 'Extra']);
      expect(parsed.sheets[0].merges).toEqual([{ startRow: 0, startCol: 0, endRow: 0, endCol: 1 }]);
      expect(parsed.sheets[0].cells['0:0']?.value).toBe('Header');
      expect(parsed.sheets[0].cells['1:0']?.value).toBe(250);
      expect(parsed.sheets[0].cells['1:1']?.formula).toBe('A2*2');
      expect(parsed.sheets[0].cells['2:0']?.value).toBe(true);
      expect(parsed.styles[parsed.sheets[0].cells['0:0']!.styleId!].font?.bold).toBe(true);
      expect(parsed.sheets[1].cells['0:0']?.value).toBe('Notes');
    });
  });

  describe('.csv and .tsv codecs', () => {
    it('round-trips quoting, embedded newlines/commas, BOM stripping, leading zeros, numbers, and booleans', () => {
      const csvInput = new TextEncoder().encode(
        '\uFEFFCode,Name,Qty,Active,Note\n00123,"Widget, Pro",10,TRUE,"Line1\nLine2"\n',
      );
      const wb = readDelimitedBytes(csvInput, 'items.csv', 'csv');
      const ws = wb.sheets[0];
      expect(ws.cells['1:0']).toEqual({ value: '00123', type: 'string' });
      expect(ws.cells['1:1']).toEqual({ value: 'Widget, Pro', type: 'string' });
      expect(ws.cells['1:2']).toEqual({ value: 10, type: 'number' });
      expect(ws.cells['1:3']).toEqual({ value: true, type: 'boolean' });
      expect(ws.cells['1:4']).toEqual({ value: 'Line1\nLine2', type: 'string' });

      const csvOut = writeDelimitedBytes(wb, 'csv');
      const reParsedCsv = readDelimitedBytes(csvOut, 'items.csv', 'csv');
      expect(reParsedCsv.sheets[0].cells['1:0']).toEqual({ value: '00123', type: 'string' });
      expect(reParsedCsv.sheets[0].cells['1:4']).toEqual({ value: 'Line1\nLine2', type: 'string' });

      const tsvOut = writeDelimitedBytes(wb, 'tsv');
      const reParsedTsv = readDelimitedBytes(tsvOut, 'items.tsv', 'tsv');
      expect(reParsedTsv.sheets[0].cells['1:1']).toEqual({ value: 'Widget, Pro', type: 'string' });
      expect(reParsedTsv.sheets[0].cells['1:2']).toEqual({ value: 10, type: 'number' });
    });
  });

  describe('useSheetStore integration', () => {
    it('opens real .xlsx and .xls bytes, edits with undo/redo, and saves back to .xlsx', async () => {
      const source = createEmptyWorkbook('StoreTest.xlsx', 'xlsx');
      source.sheets[0].cells['0:0'] = { value: 'Initial', type: 'string' };
      const xlsxBytes = await writeXlsxBytes(source, 'xlsx');

      const store = useSheetStore.getState();
      const id = await store.openWorkbookBytes(xlsxBytes, 'StoreTest.xlsx');
      expect(useSheetStore.getState().openWorkbooks[0].workbook.sheets[0].cells['0:0']?.value).toBe(
        'Initial',
      );

      useSheetStore.getState().setCellInput(0, 0, 'Updated');
      let session = useSheetStore.getState().openWorkbooks.find((s) => s.id === id)!;
      expect(session.workbook.sheets[0].cells['0:0']?.value).toBe('Updated');
      expect(session.canUndo).toBe(true);
      expect(session.hasUnsavedChanges).toBe(true);

      useSheetStore.getState().undo();
      session = useSheetStore.getState().openWorkbooks.find((s) => s.id === id)!;
      expect(session.workbook.sheets[0].cells['0:0']?.value).toBe('Initial');
      expect(session.canRedo).toBe(true);

      useSheetStore.getState().redo();
      const savedBytes = await useSheetStore.getState().saveWorkbookBytes('xlsx', id);
      const reparsed = await readWorkbookBytes(savedBytes, 'StoreTest.xlsx');
      expect(reparsed.sheets[0].cells['0:0']?.value).toBe('Updated');

      // Open legacy .xls
      const xlsId = await useSheetStore.getState().openWorkbookBytes(makeSyntheticXls(), 'Old.xls');
      const xlsSession = useSheetStore.getState().openWorkbooks.find((s) => s.id === xlsId)!;
      expect(xlsSession.workbook.metadata.legacyUpgradeRequired).toBe(true);
      expect(xlsSession.workbook.sheets[0].cells['0:0']?.value).toBe('HelloWorld');
    });
  });

  describe('Border format fidelity across XLSX, XLS, and ODS', () => {
    it('round-trips all 13 OOXML border styles plus row/col default styleIds in .xlsx', async () => {
      const wb = createEmptyWorkbook('AllBorders.xlsx', 'xlsx');
      const ws = wb.sheets[0];
      const allSides = [
        { style: 'hair' as const, weight: 'thin' as const, color: '#111111' },
        { style: 'thin' as const, weight: 'thin' as const, color: '#222222' },
        { style: 'medium' as const, weight: 'medium' as const, color: '#333333' },
        { style: 'thick' as const, weight: 'thick' as const, color: '#444444' },
        { style: 'dashed' as const, weight: 'thin' as const, color: '#555555' },
        { style: 'dashed' as const, weight: 'medium' as const, color: '#666666' },
        { style: 'dotted' as const, weight: 'thin' as const, color: '#777777' },
        { style: 'double' as const, weight: 'thin' as const, color: '#888888' },
        { style: 'dashDot' as const, weight: 'thin' as const, color: '#999999' },
        { style: 'dashDot' as const, weight: 'medium' as const, color: '#AAAAAA' },
        { style: 'dashDotDot' as const, weight: 'thin' as const, color: '#BBBBBB' },
        { style: 'dashDotDot' as const, weight: 'medium' as const, color: '#CCCCCC' },
        { style: 'slantDashDot' as const, weight: 'medium' as const, color: '#DDDDDD' },
      ];

      allSides.forEach((side, i) => {
        const sid = getOrCreateStyleId(wb, { borders: { top: side, bottom: side } });
        ws.cells[`${i}:0`] = { value: side.style, type: 'string', styleId: sid };
      });

      const colSid = getOrCreateStyleId(wb, {
        borders: { right: { style: 'medium', weight: 'medium', color: '#00AA00' } },
      });
      const rowSid = getOrCreateStyleId(wb, {
        borders: { left: { style: 'hair', weight: 'thin', color: '#AA0000' } },
      });
      ws.colMeta[2] = { width: 14, styleId: colSid };
      ws.rowMeta[5] = { height: 22, styleId: rowSid };

      const bytes = await writeXlsxBytes(wb, 'xlsx');
      const parsed = await readWorkbookBytes(bytes, 'AllBorders.xlsx');
      const pws = parsed.sheets[0];

      allSides.forEach((side, i) => {
        const st = parsed.styles[pws.cells[`${i}:0`].styleId!];
        expect(st.borders?.top).toEqual(side);
        expect(st.borders?.bottom).toEqual(side);
      });

      const parsedColStyle = parsed.styles[pws.colMeta[2].styleId!];
      expect(parsedColStyle.borders?.right).toEqual({
        style: 'medium',
        weight: 'medium',
        color: '#00AA00',
      });
      const parsedRowStyle = parsed.styles[pws.rowMeta[5].styleId!];
      expect(parsedRowStyle.borders?.left).toEqual({
        style: 'hair',
        weight: 'thin',
        color: '#AA0000',
      });
    });

    it('honors real OOXML applyBorder, cellStyleXfs inheritance, row styles without customFormat, and indexed="65" white borders in .xlsx', async () => {
      const base = createEmptyWorkbook('Inherit.xlsx', 'xlsx');
      base.sheets[0].cells['0:0'] = { value: 'A', type: 'string' };
      base.sheets[0].cells['0:1'] = { value: 'B', type: 'string' };
      base.sheets[0].cells['0:2'] = { value: 'C', type: 'string' };
      base.sheets[0].cells['0:3'] = { value: 'D', type: 'string' };
      base.sheets[0].cells['0:4'] = { value: 'E', type: 'string' };
      base.sheets[0].cells['1:0'] = { value: 'RowStyled', type: 'string' };
      const rawBytes = await writeXlsxBytes(base, 'xlsx');

      const zip = await JSZip.loadAsync(rawBytes);
      const customStyles =
        `<?xml version="1.0" encoding="utf-8" standalone="yes"?>` +
        `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
        `<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>` +
        `<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>` +
        `<borders count="4">` +
        `<border><left/><right/><top/><bottom/><diagonal/></border>` +
        `<border><left/><right/><top style="medium"><color rgb="FF123456"/></top><bottom/><diagonal/></border>` +
        `<border><left style="thin"><color indexed="65"/></left><right/><top/><bottom/><diagonal/></border>` +
        `<border><left/><right/><top/><bottom style="thick"><color rgb="FF000000"/></bottom><diagonal/></border>` +
        `</borders>` +
        `<cellStyleXfs count="3">` +
        `<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>` +
        `<xf numFmtId="0" fontId="0" fillId="0" borderId="1"/>` +
        `<xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyBorder="0"/>` +
        `</cellStyleXfs>` +
        `<cellXfs count="6">` +
        `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>` +
        `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="1"/>` +
        `<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="0"/>` +
        `<xf numFmtId="0" fontId="0" fillId="0" borderId="2" xfId="0" applyBorder="1"/>` +
        `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="1" applyBorder="1"/>` +
        `<xf numFmtId="0" fontId="0" fillId="0" borderId="3" xfId="0"/>` +
        `</cellXfs>` +
        `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>` +
        `</styleSheet>`;
      zip.file('xl/styles.xml', customStyles);
      const sheetXml = (await zip.file('xl/worksheets/sheet1.xml')!.async('string'))
        .replace('r="A1"', 'r="A1" s="1"')
        .replace('r="B1"', 'r="B1" s="2"')
        .replace('r="C1"', 'r="C1" s="3"')
        .replace('r="D1"', 'r="D1" s="4"')
        .replace('r="E1"', 'r="E1" s="0"')
        .replace('<row r="2">', '<row r="2" s="5">');
      // Patch E1 to reference a cellXfs entry inheriting from cellStyleXfs[2]
      const stylesWithE1 = customStyles
        .replace('<cellXfs count="6">', '<cellXfs count="7">')
        .replace(
          '</cellXfs>',
          '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="2"/></cellXfs>',
        );
      zip.file('xl/styles.xml', stylesWithE1);
      zip.file('xl/worksheets/sheet1.xml', sheetXml.replace('r="E1" s="0"', 'r="E1" s="6"'));

      const patchedBytes = await zip.generateAsync({ type: 'uint8array' });
      const parsed = await readWorkbookBytes(patchedBytes, 'Inherit.xlsx');
      const ws = parsed.sheets[0];

      // A1 inherits borderId=1 from cellStyleXfs[1]
      expect(parsed.styles[ws.cells['0:0'].styleId!].borders?.top).toEqual({
        style: 'medium',
        weight: 'medium',
        color: '#123456',
      });
      // B1 has borderId=1 with applyBorder="0" -> Excel still renders non-zero borderId
      expect(parsed.styles[ws.cells['0:1'].styleId!].borders?.top).toEqual({
        style: 'medium',
        weight: 'medium',
        color: '#123456',
      });
      // C1 uses indexed="65" -> #FFFFFF
      expect(parsed.styles[ws.cells['0:2'].styleId!].borders?.left).toEqual({
        style: 'thin',
        weight: 'thin',
        color: '#FFFFFF',
      });
      // D1 explicitly overrides inherited border to none via borderId="0" applyBorder="1"
      expect(parsed.styles[ws.cells['0:3'].styleId!]?.borders).toBeUndefined();
      // E1 inherits from cellStyleXfs[2] which has applyBorder="0" -> no border propagated
      expect(parsed.styles[ws.cells['0:4'].styleId!]?.borders).toBeUndefined();
      // Row 2 has s="5" without customFormat="1" -> rowMeta[1].styleId preserves thick bottom border
      expect(ws.rowMeta[1]?.styleId).toBeDefined();
      expect(parsed.styles[ws.rowMeta[1].styleId!].borders?.bottom).toEqual({
        style: 'thick',
        weight: 'thick',
        color: '#000000',
      });
    });

    it('decodes BIFF8 XF border styles, weights, and colors in .xls', () => {
      const wsBof = makeBofRec(0x0010);
      const xf0 = new Uint8Array(20);
      const xf1 = new Uint8Array(20);
      const dv = new DataView(xf1.buffer);
      // dgLeft=0x5 (thick), dgRight=0x8 (mediumDashed), dgTop=0x6 (double), dgBottom=0xD (slantDashDot)
      dv.setUint16(10, 0x5 | (0x8 << 4) | (0x6 << 8) | (0xd << 12), true);
      // icvLeft=10 (#FF0000), icvRight=65 (#FFFFFF)
      dv.setUint16(12, 10 | (65 << 7), true);
      // icvTop=12 (#0000FF), icvBottom=64 (auto/undefined), fls=0
      dv.setUint32(14, 12 | (64 << 7), true);

      const wbBof = makeBofRec(0x0005);
      const wbEof = makeRec(0x000a, new Uint8Array(0));
      const labelRec = (() => {
        const enc = encodeBiff8AsciiString('Bordered', 2);
        const p = new Uint8Array(6 + enc.length);
        const ldv = new DataView(p.buffer);
        ldv.setUint16(0, 0, true);
        ldv.setUint16(2, 0, true);
        ldv.setUint16(4, 1, true); // XF #1
        p.set(enc, 6);
        return makeRec(0x0204, p);
      })();
      const wsBytes = concatBytes([wsBof, labelRec, wbEof]);
      const bsName = encodeBiff8AsciiString('Sheet1', 1);
      const makeBs = (pos: number) => {
        const p = new Uint8Array(6 + bsName.length);
        const bdv = new DataView(p.buffer);
        bdv.setUint32(0, pos, true);
        p.set(bsName, 6);
        return makeRec(0x0085, p);
      };
      const preLen =
        wbBof.length +
        makeRec(0x00e0, xf0).length +
        makeRec(0x00e0, xf1).length +
        makeBs(0).length +
        wbEof.length;
      const stream = concatBytes([
        wbBof,
        makeRec(0x00e0, xf0),
        makeRec(0x00e0, xf1),
        makeBs(preLen),
        wbEof,
        wsBytes,
      ]);
      const cfb = CFB.utils.cfb_new();
      CFB.utils.cfb_add(cfb, 'Workbook', stream);
      const xlsBytes = CFB.write(cfb, { type: 'array' }) as Uint8Array;

      const parsed = readXlsBytes(xlsBytes, 'Borders.xls');
      const st = parsed.styles[parsed.sheets[0].cells['0:0'].styleId!];
      expect(st.borders?.left).toEqual({ style: 'thick', weight: 'thick', color: '#FF0000' });
      expect(st.borders?.right).toEqual({ style: 'dashed', weight: 'medium', color: '#FFFFFF' });
      expect(st.borders?.top).toEqual({ style: 'double', weight: 'thin', color: '#0000FF' });
      expect(st.borders?.bottom).toEqual({ style: 'slantDashDot', weight: 'medium' });
    });

    it('decodes REC_ROW and REC_COLINFO ixfe default styles in .xls', () => {
      const wsBof = makeBofRec(0x0010);
      const xf0 = new Uint8Array(20);
      const xf1 = new Uint8Array(20);
      const dv = new DataView(xf1.buffer);
      // dgBottom=0x5 (thick), icvBottom=10 (#FF0000)
      dv.setUint16(10, 0x5 << 12, true);
      dv.setUint32(14, 10 << 7, true);

      // REC_COLINFO (0x007D): col 2..3, width 2560 (10 chars), ixfe=1, grbit=0
      const colInfoData = new Uint8Array(12);
      const cdv = new DataView(colInfoData.buffer);
      cdv.setUint16(0, 2, true);
      cdv.setUint16(2, 3, true);
      cdv.setUint16(4, 2560, true);
      cdv.setUint16(6, 1, true);
      const colInfoRec = makeRec(0x007d, colInfoData);

      // REC_ROW (0x0208): row 4, miyRw=360 (18pt), grbit=0x0080 (fGhostDirty), ixfe=1
      const rowData = new Uint8Array(16);
      const rdv = new DataView(rowData.buffer);
      rdv.setUint16(0, 4, true);
      rdv.setUint16(6, 360, true);
      rdv.setUint16(12, 0x0080, true);
      rdv.setUint16(14, 1, true);
      const rowRec = makeRec(0x0208, rowData);

      const wbBof = makeBofRec(0x0005);
      const wbEof = makeRec(0x000a, new Uint8Array(0));
      const wsBytes = concatBytes([wsBof, colInfoRec, rowRec, wbEof]);
      const bsName = encodeBiff8AsciiString('Sheet1', 1);
      const makeBs = (pos: number) => {
        const p = new Uint8Array(6 + bsName.length);
        new DataView(p.buffer).setUint32(0, pos, true);
        p.set(bsName, 6);
        return makeRec(0x0085, p);
      };
      const preLen =
        wbBof.length +
        makeRec(0x00e0, xf0).length +
        makeRec(0x00e0, xf1).length +
        makeBs(0).length +
        wbEof.length;
      const stream = concatBytes([
        wbBof,
        makeRec(0x00e0, xf0),
        makeRec(0x00e0, xf1),
        makeBs(preLen),
        wbEof,
        wsBytes,
      ]);
      const cfb = CFB.utils.cfb_new();
      CFB.utils.cfb_add(cfb, 'Workbook', stream);
      const xlsBytes = CFB.write(cfb, { type: 'array' }) as Uint8Array;

      const parsed = readXlsBytes(xlsBytes, 'RowColBorders.xls');
      const ws = parsed.sheets[0];
      expect(ws.colMeta[2]?.styleId).toBeDefined();
      expect(ws.colMeta[3]?.styleId).toBeDefined();
      expect(parsed.styles[ws.colMeta[2].styleId!].borders?.bottom).toEqual({
        style: 'thick',
        weight: 'thick',
        color: '#FF0000',
      });
      expect(ws.rowMeta[4]?.styleId).toBeDefined();
      expect(parsed.styles[ws.rowMeta[4].styleId!].borders?.bottom).toEqual({
        style: 'thick',
        weight: 'thick',
        color: '#FF0000',
      });
    });

    it('preserves full-row repeated styled-blank borders in .ods via rowMeta', async () => {
      const zip = new JSZip();
      zip.file('mimetype', 'application/vnd.oasis.opendocument.spreadsheet');
      const contentXml =
        `<?xml version="1.0" encoding="UTF-8"?>` +
        `<office:document-content ` +
        `xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" ` +
        `xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" ` +
        `xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" ` +
        `xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" ` +
        `office:version="1.2">` +
        `<office:automatic-styles>` +
        `<style:style style:name="ceRowBorder" style:family="table-cell">` +
        `<style:table-cell-properties fo:border-bottom="2.25pt solid #000000"/>` +
        `</style:style>` +
        `</office:automatic-styles>` +
        `<office:body><office:spreadsheet>` +
        `<table:table table:name="Sheet1">` +
        `<table:table-row>` +
        `<table:table-cell table:style-name="ceRowBorder" table:number-columns-repeated="1024"/>` +
        `</table:table-row>` +
        `</table:table>` +
        `</office:spreadsheet></office:body>` +
        `</office:document-content>`;
      zip.file('content.xml', contentXml);
      const odsBytes = await zip.generateAsync({ type: 'uint8array' });

      const parsed = await readWorkbookBytes(odsBytes, 'RowRepeat.ods');
      const ws = parsed.sheets[0];
      expect(ws.rowMeta[0]?.styleId).toBeDefined();
      expect(parsed.styles[ws.rowMeta[0].styleId!].borders?.bottom).toEqual({
        style: 'thick',
        weight: 'thick',
        color: '#000000',
      });
    });

    it('round-trips weighted dashed, dotted, double, and hair borders in .ods', async () => {
      const wb = createEmptyWorkbook('OdsBorders.ods', 'ods');
      const ws = wb.sheets[0];
      const sid = getOrCreateStyleId(wb, {
        borders: {
          top: { style: 'dashed', weight: 'medium', color: '#112233' },
          right: { style: 'dotted', weight: 'thick', color: '#445566' },
          bottom: { style: 'double', weight: 'medium', color: '#778899' },
          left: { style: 'hair', weight: 'thin', color: '#222222' },
        },
      });
      ws.cells['0:0'] = { value: 'Styled', type: 'string', styleId: sid };

      const odsBytes = await writeOdsBytes(wb);
      const parsed = await readWorkbookBytes(odsBytes, 'OdsBorders.ods');
      const st = parsed.styles[parsed.sheets[0].cells['0:0'].styleId!];
      expect(st.borders?.top).toEqual({ style: 'dashed', weight: 'medium', color: '#112233' });
      expect(st.borders?.right).toEqual({ style: 'dotted', weight: 'thick', color: '#445566' });
      expect(st.borders?.bottom).toEqual({ style: 'double', weight: 'medium', color: '#778899' });
      expect(st.borders?.left).toEqual({ style: 'hair', weight: 'thin', color: '#222222' });
    });
  });
});
