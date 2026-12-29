import { afterEach, describe, expect, it } from 'vitest';
import type { SCell, SWorkbook } from '../../../types/sheets';
import { useSheetStore } from '../../../store/useSheetStore';
import { cellKey } from '../cellAddress';
import { dateToSerial } from '../dateSerial';
import { writeXlsxBytes } from '../formats/xlsx/writer';
import { createEmptyWorkbook, createEmptyWorksheet } from '../workbookFactory';
import { evaluateFormulaExpression, evaluateWorkbook } from './evaluator';
import { SHEET_FUNCTION_CATALOG } from './functions';
import { tokenizeFormula } from './lexer';
import { extractAstReferences, parseFormula } from './parser';
import { isArrayValue, isError, isRefValue, type FormulaValue } from './types';

function makeWorkbook(
  cells: Record<string, SCell>,
  options?: {
    date1904?: boolean;
    extraSheets?: Array<{ name: string; cells: Record<string, SCell> }>;
    namedRanges?: SWorkbook['namedRanges'];
  },
): SWorkbook {
  const wb = createEmptyWorkbook('Test.xlsx', 'new', 'wb-test');
  wb.date1904 = options?.date1904;
  wb.sheets[0].name = 'Sheet1';
  wb.sheets[0].cells = { ...cells };
  if (options?.extraSheets) {
    for (let i = 0; i < options.extraSheets.length; i += 1) {
      const es = options.extraSheets[i];
      wb.sheets.push(
        createEmptyWorksheet(`ws-extra-${i + 1}`, es.name, i + 2, { cells: { ...es.cells } }),
      );
    }
  }
  if (options?.namedRanges) {
    wb.namedRanges = options.namedRanges.map((n) => ({ ...n }));
  }
  return wb;
}

function n(value: number): SCell {
  return { value, type: 'number' };
}

function s(value: string): SCell {
  return { value, type: 'string' };
}

function f(formula: string, cached?: SCell['value'], type: SCell['type'] = 'empty'): SCell {
  return { value: cached ?? null, type, formula };
}

function evalScalar(
  formula: string,
  cells: Record<string, SCell> = {},
  options?: {
    date1904?: boolean;
    extraSheets?: Array<{ name: string; cells: Record<string, SCell> }>;
    namedRanges?: SWorkbook['namedRanges'];
    now?: Date;
  },
): FormulaValue {
  const wb = makeWorkbook(cells, options);
  const res = evaluateFormulaExpression(formula, wb, wb.sheets[0].id, { row: 0, col: 0 }, options?.now);
  if (isRefValue(res) && res.startRow === res.endRow && res.startCol === res.endCol) {
    const ws = wb.sheets.find((sheet) => sheet.id === res.sheetId);
    const cell = ws?.cells[cellKey(res.startRow, res.startCol)];
    return cell?.value ?? null;
  }
  return res;
}

function matrixValues(val: FormulaValue): unknown[][] {
  if (!isArrayValue(val)) {
    throw new Error(`Expected array value, got ${JSON.stringify(val)}`);
  }
  return val.values;
}

afterEach(() => {
  useSheetStore.getState().resetStore();
});

describe('formula lexer & parser', () => {
  it('tokenizes literals, quoted sheet names, 3D refs, full-col/row refs, errors, and arrays', () => {
    const tokens = tokenizeFormula("SUM('Q1 Sales'!$A$1:B2, Sheet1:Sheet3!C1, A:A, 1:2, \"a\"\"b\", #SPILL!)");
    const types = tokens.map((t) => t.type);
    expect(types).toContain('ident');
    expect(types).toContain('sheetRef');
    expect(types).toContain('cellRef');
    expect(types).toContain('colon');
    expect(types).toContain('string');
    expect(types).toContain('error');

    const fullRefs = extractAstReferences(parseFormula('SUM(A:C, 1:2)'));
    expect(fullRefs.rangeRefs.some((r) => r.isFullCol)).toBe(true);
    expect(fullRefs.rangeRefs.some((r) => r.isFullRow)).toBe(true);

    const strTok = tokens.find((t) => t.type === 'string');
    expect(strTok?.strValue).toBe('a"b');
    const errTok = tokens.find((t) => t.type === 'error');
    expect(errTok?.errCode).toBe('#SPILL!');
  });

  it('respects Excel operator precedence (unary -, ^, postfix %, left-assoc ^)', () => {
    expect(evalScalar('-2^2')).toBe(4);
    expect(evalScalar('2^-3')).toBeCloseTo(0.125, 10);
    expect(evalScalar('2^3^2')).toBe(64);
    expect(evalScalar('50%')).toBe(0.5);
    expect(evalScalar('100*20%')).toBe(20);
    expect(evalScalar('2+3*4')).toBe(14);
    expect(evalScalar('"a"&"b"&3')).toBe('ab3');
    expect(evalScalar('10="10"')).toBe(false);
    expect(evalScalar('"ABC"="abc"')).toBe(true);
  });

  it('parses omitted arguments, array literals, _xlfn. prefixes, and LET local scoping', () => {
    expect(evalScalar('SUM(1,,3)')).toBe(4);
    expect(evalScalar('SUM({1,2;3,4})')).toBe(10);
    expect(evalScalar('_xlfn.XLOOKUP(2,{1,2,3},{"a","b","c"})')).toBe('b');

    const ast = parseFormula('LET(x, A1+1, x*B1)');
    const refs = extractAstReferences(ast);
    expect(refs.cellRefs).toHaveLength(2);
    expect(refs.names).toEqual([]);
  });
});

describe('formula DAG evaluator, cross-sheet refs, named ranges & cycles', () => {
  it('evaluates dependencies in topological order across sheets and 3D references', () => {
    const wb = makeWorkbook(
      {
        [cellKey(0, 0)]: f('B1*2'),
        [cellKey(0, 1)]: f('Sheet2!A1+Sheet3!A1'),
        [cellKey(0, 2)]: f('SUM(Sheet2:Sheet3!A1)'),
        [cellKey(0, 3)]: f('TaxRate*A1'),
      },
      {
        extraSheets: [
          { name: 'Sheet2', cells: { [cellKey(0, 0)]: n(10) } },
          { name: 'Sheet3', cells: { [cellKey(0, 0)]: n(25) } },
        ],
        namedRanges: [{ name: 'TaxRate', formula: 'Sheet1!$E$1' }],
      },
    );
    wb.sheets[0].cells[cellKey(0, 4)] = n(0.1);

    const { workbook: evaluated, report } = evaluateWorkbook(wb);
    const s1 = evaluated.sheets[0].cells;
    expect(s1[cellKey(0, 0)].value).toBe(70);
    expect(s1[cellKey(0, 1)].value).toBe(35);
    expect(s1[cellKey(0, 2)].value).toBe(35);
    expect(s1[cellKey(0, 3)].value).toBeCloseTo(7, 10);
    expect(report.circularCells).toEqual([]);
    expect(report.errorCount).toBe(0);
  });

  it('detects direct and indirect circular references and marks them #REF!', () => {
    const wb = makeWorkbook({
      [cellKey(0, 0)]: f('B1+1'),
      [cellKey(0, 1)]: f('A1+1'),
      [cellKey(0, 2)]: n(10),
    });
    const { workbook: evaluated, report } = evaluateWorkbook(wb);
    expect(report.circularCells.sort()).toEqual(['Sheet1!A1', 'Sheet1!B1']);
    expect(evaluated.sheets[0].cells[cellKey(0, 0)].type).toBe('error');
    expect(evaluated.sheets[0].cells[cellKey(0, 0)].value).toBe('#REF!');
    expect(evaluated.sheets[0].cells[cellKey(0, 1)].value).toBe('#REF!');
    expect(evaluated.sheets[0].cells[cellKey(0, 2)].value).toBe(10);
  });

  it('preserves cached values on unknown functions when preserveCachedOnUnknownName is set', () => {
    const wb = makeWorkbook({
      [cellKey(0, 0)]: f('NONEXISTENT_FN(1,2)', 42, 'number'),
    });
    const preserved = evaluateWorkbook(wb, { preserveCachedOnUnknownName: true });
    expect(preserved.workbook.sheets[0].cells[cellKey(0, 0)].value).toBe(42);
    expect(preserved.workbook.sheets[0].cells[cellKey(0, 0)].type).toBe('number');

    const strict = evaluateWorkbook(wb, { preserveCachedOnUnknownName: false });
    expect(strict.workbook.sheets[0].cells[cellKey(0, 0)].value).toBe('#NAME?');
    expect(strict.workbook.sheets[0].cells[cellKey(0, 0)].type).toBe('error');
  });

  it('spills dynamic arrays, clears old spill children on resize, and detects #SPILL!', () => {
    const wb = makeWorkbook({
      [cellKey(0, 0)]: f('SEQUENCE(3, 1, 10, 5)'),
      [cellKey(0, 2)]: f('SEQUENCE(2, 1)'),
      [cellKey(1, 2)]: s('BLOCKER'),
    });

    const first = evaluateWorkbook(wb);
    const cells1 = first.workbook.sheets[0].cells;
    expect(cells1[cellKey(0, 0)].value).toBe(10);
    expect(cells1[cellKey(1, 0)].value).toBe(15);
    expect(cells1[cellKey(1, 0)].spilledFrom).toBe(cellKey(0, 0));
    expect(cells1[cellKey(2, 0)].value).toBe(20);
    expect(cells1[cellKey(2, 0)].spilledFrom).toBe(cellKey(0, 0));
    expect(cells1[cellKey(0, 2)].value).toBe('#SPILL!');
    expect(cells1[cellKey(1, 2)].value).toBe('BLOCKER');

    // Shrink A1 formula and verify old spilled child A3 is cleared
    first.workbook.sheets[0].cells[cellKey(0, 0)] = f('SEQUENCE(2, 1, 1, 1)');
    const second = evaluateWorkbook(first.workbook);
    const cells2 = second.workbook.sheets[0].cells;
    expect(cells2[cellKey(0, 0)].value).toBe(1);
    expect(cells2[cellKey(1, 0)].value).toBe(2);
    expect(cells2[cellKey(2, 0)]).toBeUndefined();
  });
});

describe('formula function library', () => {
  it('exports a non-empty function catalog', () => {
    expect(SHEET_FUNCTION_CATALOG.length).toBeGreaterThanOrEqual(60);
  });

  it('evaluates Math & Statistical functions including criteria functions', () => {
    const cells: Record<string, SCell> = {
      [cellKey(0, 0)]: s('Apple'), [cellKey(0, 1)]: n(10),
      [cellKey(1, 0)]: s('Banana'), [cellKey(1, 1)]: n(20),
      [cellKey(2, 0)]: s('Apple'), [cellKey(2, 1)]: n(30),
      [cellKey(3, 0)]: s('Cherry'), [cellKey(3, 1)]: n(40),
    };
    expect(evalScalar('SUM(B1:B4)', cells)).toBe(100);
    expect(evalScalar('AVERAGE(B1:B4)', cells)).toBe(25);
    expect(evalScalar('MIN(B1:B4)', cells)).toBe(10);
    expect(evalScalar('MAX(B1:B4)', cells)).toBe(40);
    expect(evalScalar('MEDIAN(B1:B4)', cells)).toBe(25);
    expect(evalScalar('COUNT(A1:B4)', cells)).toBe(4);
    expect(evalScalar('COUNTA(A1:B4)', cells)).toBe(8);
    expect(evalScalar('SUMIF(A1:A4,"App*",B1:B4)', cells)).toBe(40);
    expect(evalScalar('SUMIFS(B1:B4,A1:A4,"Apple",B1:B4,">15")', cells)).toBe(30);
    expect(evalScalar('COUNTIF(B1:B4,">=20")', cells)).toBe(3);
    expect(evalScalar('AVERAGEIF(A1:A4,"Apple",B1:B4)', cells)).toBe(20);
    expect(evalScalar('ROUND(3.14159,2)', cells)).toBe(3.14);
    expect(evalScalar('ROUNDUP(3.11,1)', cells)).toBe(3.2);
    expect(evalScalar('ROUNDDOWN(3.19,1)', cells)).toBe(3.1);
    expect(evalScalar('MOD(10,3)', cells)).toBe(1);
    expect(evalScalar('SUMPRODUCT({1,2,3},{4,5,6})', cells)).toBe(32);
  });

  it('evaluates Logical functions including short-circuit IF and LET', () => {
    expect(evalScalar('IF(TRUE, 10, 1/0)')).toBe(10);
    expect(evalScalar('IF(FALSE, 1/0, "ok")')).toBe('ok');
    expect(evalScalar('IFS(FALSE,1,TRUE,2,TRUE,3)')).toBe(2);
    expect(evalScalar('IFERROR(1/0, "safe")')).toBe('safe');
    expect(evalScalar('IFNA(#N/A, "missing")')).toBe('missing');
    expect(evalScalar('SWITCH("b","a",1,"b",2,"other")')).toBe(2);
    expect(evalScalar('AND(TRUE, 1, "x")')).toBe(true);
    expect(evalScalar('OR(FALSE, 0, TRUE)')).toBe(true);
    expect(evalScalar('NOT(FALSE)')).toBe(true);
    expect(evalScalar('XOR(TRUE, FALSE, FALSE)')).toBe(true);
    expect(evalScalar('LET(a, 5, b, a*2, a+b)')).toBe(15);
  });

  it('evaluates Lookup & Reference functions including INDEX range slicing', () => {
    const cells: Record<string, SCell> = {
      [cellKey(0, 0)]: n(10), [cellKey(0, 1)]: s('Ten'),
      [cellKey(1, 0)]: n(20), [cellKey(1, 1)]: s('Twenty'),
      [cellKey(2, 0)]: n(30), [cellKey(2, 1)]: s('Thirty'),
      [cellKey(3, 0)]: n(40), [cellKey(3, 1)]: s('Forty'),
      [cellKey(4, 0)]: n(50), [cellKey(4, 1)]: s('Fifty'),
    };
    expect(evalScalar('VLOOKUP(30,A1:B5,2,FALSE)', cells)).toBe('Thirty');
    expect(evalScalar('VLOOKUP(35,A1:B5,2,TRUE)', cells)).toBe('Thirty');
    expect(evalScalar('HLOOKUP(2,{1,2,3;"a","b","c"},2,FALSE)', cells)).toBe('b');
    expect(evalScalar('INDEX(B1:B5,4)', cells)).toBe('Forty');
    const rawIdx = evaluateFormulaExpression('INDEX(B1:B5,4)', makeWorkbook(cells));
    expect(isRefValue(rawIdx)).toBe(true);
    expect(evalScalar('MATCH(40,A1:A5,0)', cells)).toBe(4);
    expect(evalScalar('XLOOKUP(20,A1:A5,B1:B5,"none")', cells)).toBe('Twenty');
    expect(evalScalar('XLOOKUP(99,A1:A5,B1:B5,"none")', cells)).toBe('none');
    expect(evalScalar('XMATCH(30,A1:A5)', cells)).toBe(3);
    expect(evalScalar('SUM(INDEX(A1:A5,2):A4)', cells)).toBe(90);
    expect(evalScalar('INDIRECT("B3")', cells)).toBe('Thirty');
    expect(evalScalar('OFFSET(A1,2,1)', cells)).toBe('Thirty');
    expect(evalScalar('ROWS(A1:B5)', cells)).toBe(5);
    expect(evalScalar('COLUMNS(A1:B5)', cells)).toBe(2);
    expect(evalScalar('ADDRESS(2,3)', cells)).toBe('$C$2');
    expect(evalScalar('CHOOSE(2,"x","y","z")', cells)).toBe('y');
  });

  it('evaluates Dynamic Array and Google Sheets functions', () => {
    expect(matrixValues(evalScalar('UNIQUE({1;2;2;3;1})'))).toEqual([[1], [2], [3]]);
    expect(matrixValues(evalScalar('FILTER({10;20;30;40},{TRUE;FALSE;TRUE;FALSE})'))).toEqual([
      [10],
      [30],
    ]);
    expect(matrixValues(evalScalar('SORT({3;1;2})'))).toEqual([[1], [2], [3]]);
    expect(matrixValues(evalScalar('SORTBY({"a";"b";"c"},{3;1;2})'))).toEqual([['b'], ['c'], ['a']]);
    expect(matrixValues(evalScalar('SEQUENCE(2,3,1,1)'))).toEqual([
      [1, 2, 3],
      [4, 5, 6],
    ]);
    expect(matrixValues(evalScalar('TAKE({1;2;3;4},2)'))).toEqual([[1], [2]]);
    expect(matrixValues(evalScalar('DROP({1;2;3;4},2)'))).toEqual([[3], [4]]);
    expect(matrixValues(evalScalar('CHOOSEROWS({1;2;3;4},1,4)'))).toEqual([[1], [4]]);
    expect(matrixValues(evalScalar('CHOOSECOLS({1,2,3;4,5,6},1,3)'))).toEqual([
      [1, 3],
      [4, 6],
    ]);
    expect(matrixValues(evalScalar('VSTACK({1,2},{3,4})'))).toEqual([
      [1, 2],
      [3, 4],
    ]);
    expect(matrixValues(evalScalar('HSTACK({1;2},{3;4})'))).toEqual([
      [1, 3],
      [2, 4],
    ]);
    expect(matrixValues(evalScalar('TOCOL({1,2;3,4})'))).toEqual([[1], [2], [3], [4]]);
    expect(matrixValues(evalScalar('TOROW({1,2;3,4})'))).toEqual([[1, 2, 3, 4]]);
    expect(matrixValues(evalScalar('WRAPROWS({1,2,3,4},2)'))).toEqual([
      [1, 2],
      [3, 4],
    ]);
    expect(matrixValues(evalScalar('WRAPCOLS({1,2,3,4},2)'))).toEqual([
      [1, 3],
      [2, 4],
    ]);
    expect(matrixValues(evalScalar('FLATTEN({1,2;3,4})'))).toEqual([[1], [2], [3], [4]]);
    expect(matrixValues(evalScalar('ARRAYFORMULA({1,2,3}*2)'))).toEqual([[2, 4, 6]]);
    expect(matrixValues(evalScalar('ARRAY_CONSTRAIN({1,2,3;4,5,6},1,2)'))).toEqual([[1, 2]]);
    expect(evalScalar('JOIN("-",{"a","b","c"})')).toBe('a-b-c');
    expect(matrixValues(evalScalar('SPLIT("a,b,c",",")'))).toEqual([['a', 'b', 'c']]);
    expect(matrixValues(evalScalar('TEXTSPLIT("a,b;c,d",",",";")'))).toEqual([
      ['a', 'b'],
      ['c', 'd'],
    ]);
  });

  it('evaluates Text and Google Sheets Regex functions', () => {
    expect(evalScalar('CONCAT("Open","Visio")')).toBe('OpenVisio');
    expect(evalScalar('CONCATENATE("a","-","b")')).toBe('a-b');
    expect(evalScalar('TEXTJOIN(",",TRUE,"a","","b")')).toBe('a,b');
    expect(evalScalar('LEFT("hello",2)')).toBe('he');
    expect(evalScalar('RIGHT("hello",2)')).toBe('lo');
    expect(evalScalar('MID("hello",2,3)')).toBe('ell');
    expect(evalScalar('LEN("hello")')).toBe(5);
    expect(evalScalar('TRIM("  a   b  ")')).toBe('a b');
    expect(evalScalar('FIND("B","aBc")')).toBe(2);
    expect(evalScalar('SEARCH("b","aBc")')).toBe(2);
    expect(evalScalar('SUBSTITUTE("a-b-c","-","_")')).toBe('a_b_c');
    expect(evalScalar('REPLACE("abcdef",2,3,"XY")')).toBe('aXYef');
    expect(evalScalar('TEXT(1234.5,"$#,##0.00")')).toBe('$1,234.50');
    expect(evalScalar('TEXTBEFORE("a-b-c","-")')).toBe('a');
    expect(evalScalar('TEXTAFTER("a-b-c","-")')).toBe('b-c');
    expect(evalScalar('REGEXMATCH("abc123","\\d+")')).toBe(true);
    expect(evalScalar('REGEXEXTRACT("order-456","\\d+")')).toBe('456');
    expect(evalScalar('REGEXREPLACE("a1b2","\\d","#")')).toBe('a#b#');
  });

  it('evaluates Date & Time functions with 1900 and 1904 systems', () => {
    const fixedNow = new Date(Date.UTC(2024, 6, 4, 15, 30, 0));
    expect(evalScalar('DATE(2024,3,15)')).toBe(dateToSerial(2024, 3, 15));
    expect(evalScalar('TIME(12,0,0)')).toBeCloseTo(0.5, 10);
    expect(evalScalar('DATEVALUE("2024-03-15")')).toBe(dateToSerial(2024, 3, 15));
    expect(evalScalar('TIMEVALUE("06:00:00")')).toBeCloseTo(0.25, 10);
    expect(evalScalar('TODAY()', {}, { now: fixedNow })).toBe(dateToSerial(2024, 7, 4));
    expect(evalScalar('NOW()', {}, { now: fixedNow })).toBeCloseTo(
      dateToSerial(2024, 7, 4) + 15.5 / 24,
      8,
    );
    expect(evalScalar('YEAR(DATE(2024,3,15))')).toBe(2024);
    expect(evalScalar('MONTH(DATE(2024,3,15))')).toBe(3);
    expect(evalScalar('DAY(DATE(2024,3,15))')).toBe(15);
    expect(evalScalar('HOUR(TIME(14,25,36))')).toBe(14);
    expect(evalScalar('MINUTE(TIME(14,25,36))')).toBe(25);
    expect(evalScalar('SECOND(TIME(14,25,36))')).toBe(36);
    expect(evalScalar('WEEKDAY(DATE(2024,7,4))')).toBe(5); // Thursday
    expect(evalScalar('ISOWEEKNUM(DATE(2024,1,1))')).toBe(1);
    expect(evalScalar('EDATE(DATE(2024,1,15),2)')).toBe(dateToSerial(2024, 3, 15));
    expect(evalScalar('EOMONTH(DATE(2024,2,10),0)')).toBe(dateToSerial(2024, 2, 29));
    expect(evalScalar('DAYS(DATE(2024,3,10),DATE(2024,3,1))')).toBe(9);
    expect(evalScalar('DATEDIF(DATE(2020,1,1),DATE(2024,1,1),"Y")')).toBe(4);
    expect(evalScalar('NETWORKDAYS(DATE(2024,7,1),DATE(2024,7,7))')).toBe(5);
    expect(evalScalar('WORKDAY(DATE(2024,7,5),1)')).toBe(dateToSerial(2024, 7, 8));

    // 1904 date system check
    expect(evalScalar('DATE(1904,1,1)', {}, { date1904: true })).toBe(0);
    expect(evalScalar('YEAR(DATE(2024,3,15))', {}, { date1904: true })).toBe(2024);
  });

  it('evaluates Info and Financial functions', () => {
    const cells: Record<string, SCell> = {
      [cellKey(0, 0)]: n(10),
      [cellKey(0, 1)]: f('A1*2'),
    };
    expect(evalScalar('ISBLANK(Z99)', cells)).toBe(true);
    expect(evalScalar('ISNUMBER(A1)', cells)).toBe(true);
    expect(evalScalar('ISERROR(1/0)', cells)).toBe(true);
    expect(evalScalar('ISERR(#N/A)', cells)).toBe(false);
    expect(evalScalar('ISNA(#N/A)', cells)).toBe(true);
    expect(evalScalar('ISFORMULA(B1)', cells)).toBe(true);
    expect(evalScalar('ISREF(A1:B1)', cells)).toBe(true);
    expect(evalScalar('ERROR.TYPE(#DIV/0!)', cells)).toBe(2);
    expect(evalScalar('TYPE(123)', cells)).toBe(1);
    expect(isError(evalScalar('NA()', cells))).toBe(true);

    expect(evalScalar('PMT(0.06/12, 12, 1000)')).toBeCloseTo(-86.0664, 3);
    expect(evalScalar('FV(0.05, 10, -100)')).toBeCloseTo(1257.789, 2);
    expect(evalScalar('PV(0.05, 10, -100)')).toBeCloseTo(772.173, 2);
    expect(evalScalar('NPV(0.1, 100, 100, 100)')).toBeCloseTo(248.685, 2);
    expect(evalScalar('IRR({-1000,400,400,400})')).toBeCloseTo(0.09701, 4);
    expect(evalScalar('NPER(0.06/12, -86.0664, 1000)')).toBeCloseTo(12, 2);
    expect(evalScalar('RATE(12, -86.0664, 1000)')).toBeCloseTo(0.005, 4);
    expect(evalScalar('SLN(10000, 1000, 9)')).toBe(1000);
  });
});

describe('useSheetStore formula integration', () => {
  it('recalculates on setCellInput, clearCellRange, deleteWorksheet, undo/redo, and recalculateWorkbook', () => {
    const store = useSheetStore.getState();
    store.newWorkbook('Calc.xlsx');
    const s1Id = useSheetStore.getState().openWorkbooks[0].activeSheetId;

    store.setCellInput(0, 0, '10', s1Id);
    store.setCellInput(0, 1, '20', s1Id);
    store.setCellInput(0, 2, '=A1+B1', s1Id);

    let session = useSheetStore.getState().openWorkbooks[0];
    expect(session.workbook.sheets[0].cells[cellKey(0, 2)].value).toBe(30);
    expect(session.formulaCount).toBe(1);
    expect(session.circularRefs).toEqual([]);

    // Update precedent
    useSheetStore.getState().setCellInput(0, 0, '50', s1Id);
    session = useSheetStore.getState().openWorkbooks[0];
    expect(session.workbook.sheets[0].cells[cellKey(0, 2)].value).toBe(70);

    // Undo restores 30
    useSheetStore.getState().undo();
    session = useSheetStore.getState().openWorkbooks[0];
    expect(session.workbook.sheets[0].cells[cellKey(0, 2)].value).toBe(30);

    // Redo restores 70
    useSheetStore.getState().redo();
    session = useSheetStore.getState().openWorkbooks[0];
    expect(session.workbook.sheets[0].cells[cellKey(0, 2)].value).toBe(70);

    // Clear precedent A1 -> C1 becomes 20
    useSheetStore.getState().clearCellRange({ startRow: 0, startCol: 0, endRow: 0, endCol: 0 }, s1Id);
    session = useSheetStore.getState().openWorkbooks[0];
    expect(session.workbook.sheets[0].cells[cellKey(0, 2)].value).toBe(20);

    // Cross-sheet ref breaks to #REF! when sheet deleted
    const s2Id = useSheetStore.getState().addWorksheet('Extra');
    useSheetStore.getState().setCellInput(0, 0, '100', s2Id);
    useSheetStore.getState().setCellInput(1, 0, '=Extra!A1*2', s1Id);
    expect(useSheetStore.getState().openWorkbooks[0].workbook.sheets[0].cells[cellKey(1, 0)].value).toBe(200);
    useSheetStore.getState().deleteWorksheet(s2Id);
    expect(useSheetStore.getState().openWorkbooks[0].workbook.sheets[0].cells[cellKey(1, 0)].value).toBe('#REF!');

    // Explicit recalculate on unknown formula sets #NAME?
    useSheetStore.getState().setCellInput(2, 0, '=MY_CUSTOM_FN(1)', s1Id);
    useSheetStore.getState().recalculateWorkbook();
    expect(useSheetStore.getState().openWorkbooks[0].workbook.sheets[0].cells[cellKey(2, 0)].value).toBe('#NAME?');
  });

  it('preserves cached values on unknown functions when opening .xlsx via useSheetStore', async () => {
    const wb = createEmptyWorkbook('Cached.xlsx', 'xlsx');
    wb.sheets[0].cells[cellKey(0, 0)] = {
      value: 123.45,
      type: 'number',
      formula: 'VENDOR_UNKNOWN_FN(1)',
    };
    const bytes = await writeXlsxBytes(wb, 'xlsx');

    await useSheetStore.getState().openWorkbookBytes(bytes, 'Cached.xlsx');
    const session = useSheetStore.getState().openWorkbooks[0];
    expect(session.workbook.sheets[0].cells[cellKey(0, 0)].value).toBe(123.45);
    expect(session.formulaCount).toBe(1);

    // Force recalculate drops the cached unknown value to #NAME?
    useSheetStore.getState().recalculateWorkbook();
    expect(
      useSheetStore.getState().openWorkbooks[0].workbook.sheets[0].cells[cellKey(0, 0)].value,
    ).toBe('#NAME?');
  });
});
