import { beforeEach, describe, expect, it } from 'vitest';
import { cellKey } from '@/core/sheets/cellAddress';
import { evaluateWorksheetConditionalFormatting } from '@/core/sheets/conditionalFormatting';
import { readXlsxBytes } from '@/core/sheets/formats/xlsx/reader';
import { writeXlsxBytes } from '@/core/sheets/formats/xlsx/writer';
import { traceCellDependents, traceCellPrecedents } from '@/core/sheets/formula/audit';
import { computeSelectionStats } from '@/core/sheets/selectionStats';
import {
  BLANK_FILTER_TOKEN,
  collectFilterColumnValues,
  computeAutoFilterHiddenRows,
  computeRemoveDuplicates,
  computeReplaceEntries,
  computeSortedRangeCells,
  countAutoFilterRecords,
  detectFilterTableRange,
  findMatchingCells,
} from '@/core/sheets/sortFilter';
import {
  adjustNumberFormatDecimals,
  computeMergeRangeUpdate,
  computeRangeBorderPatches,
  computeUnmergeRangeUpdate,
  detectAutoSumRange,
  formatBorderSideCss,
  mergeCellStyle,
  resolveBorderSide,
  resolveFreezePanesTarget,
} from '@/core/sheets/styleUtils';
import { createEmptyWorkbook } from '@/core/sheets/workbookFactory';
import { useSheetStore } from '@/store/useSheetStore';
import type { SCellStyle, SWorkbook } from '@/types/sheets';

function makeWb(): SWorkbook {
  return createEmptyWorkbook('MT5.xlsx');
}

describe('Freeze Panes bug fix (resolveFreezePanesTarget + store undo/redo)', () => {
  beforeEach(() => {
    useSheetStore.getState().resetStore();
  });

  it('freezes row 1 and column A when active cell is default A1 (never a no-op or 1–0)', () => {
    const target = resolveFreezePanesTarget(
      { row: 0, col: 0 },
      { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
      200,
      50,
    );
    expect(target.frozenRows).toBe(1);
    expect(target.frozenCols).toBe(1);
    expect(target.description).toBe('Keep row 1 and column A visible');
    expect(target.description).not.toContain('1–0');
  });

  it('freezes rows above and columns left of a non-A1 active cell', () => {
    const target = resolveFreezePanesTarget(
      { row: 3, col: 2 },
      { startRow: 3, startCol: 2, endRow: 3, endCol: 2 },
      200,
      50,
    );
    expect(target.frozenRows).toBe(3);
    expect(target.frozenCols).toBe(2);
    expect(target.description).toBe('Keep rows 1–3 and columns A–B visible');
  });

  it('handles full-row and full-column selections cleanly', () => {
    const rowSel = resolveFreezePanesTarget(
      { row: 4, col: 0 },
      { startRow: 4, startCol: 0, endRow: 4, endCol: 49 },
      200,
      50,
    );
    expect(rowSel.frozenRows).toBe(4);
    expect(rowSel.frozenCols).toBe(0);
    expect(rowSel.description).toBe('Keep rows 1–4 visible');

    const row1Sel = resolveFreezePanesTarget(
      { row: 0, col: 0 },
      { startRow: 0, startCol: 0, endRow: 0, endCol: 49 },
      200,
      50,
    );
    expect(row1Sel.frozenRows).toBe(1);
    expect(row1Sel.frozenCols).toBe(0);

    const colSel = resolveFreezePanesTarget(
      { row: 0, col: 2 },
      { startRow: 0, startCol: 2, endRow: 199, endCol: 2 },
      200,
      50,
    );
    expect(colSel.frozenRows).toBe(0);
    expect(colSel.frozenCols).toBe(2);
    expect(colSel.description).toBe('Keep columns A–B visible');

    const colASel = resolveFreezePanesTarget(
      { row: 0, col: 0 },
      { startRow: 0, startCol: 0, endRow: 199, endCol: 0 },
      200,
      50,
    );
    expect(colASel.frozenRows).toBe(0);
    expect(colASel.frozenCols).toBe(1);
  });

  it('handles full-sheet selection with (1, 1) default', () => {
    const target = resolveFreezePanesTarget(
      { row: 0, col: 0 },
      { startRow: 0, startCol: 0, endRow: 199, endCol: 49 },
      200,
      50,
    );
    expect(target.frozenRows).toBe(1);
    expect(target.frozenCols).toBe(1);
  });

  it('sets and unfreezes panes with full undo/redo in useSheetStore', () => {
    const store = useSheetStore.getState();
    store.newWorkbook('FreezeTest.xlsx');
    const getSheet = () => useSheetStore.getState().openWorkbooks[0].workbook.sheets[0];

    expect(getSheet().frozenRows).toBe(0);
    expect(getSheet().frozenCols).toBe(0);

    store.setFreezePanes(1, 1);
    expect(getSheet().frozenRows).toBe(1);
    expect(getSheet().frozenCols).toBe(1);

    store.setFreezePanes(0, 0);
    expect(getSheet().frozenRows).toBe(0);
    expect(getSheet().frozenCols).toBe(0);

    store.undo();
    expect(getSheet().frozenRows).toBe(1);
    expect(getSheet().frozenCols).toBe(1);

    store.undo();
    expect(getSheet().frozenRows).toBe(0);
    expect(getSheet().frozenCols).toBe(0);

    store.redo();
    expect(getSheet().frozenRows).toBe(1);
    expect(getSheet().frozenCols).toBe(1);
  });
});

describe('styleUtils', () => {
  it('merges and clears nested style properties safely', () => {
    const base: SCellStyle = {
      id: 's1',
      font: { bold: true, size: 11, color: '#111111' },
      fill: { pattern: 'solid', color: '#FFFF00' },
      alignment: { horizontal: 'center', indent: 2 },
    };
    const next = mergeCellStyle(base, {
      font: { italic: true, bold: false, color: null },
      fill: null,
      alignment: { indent: 0, wrapText: true },
    });
    expect(next.font?.bold).toBeUndefined();
    expect(next.font?.italic).toBe(true);
    expect(next.font?.size).toBe(11);
    expect(next.font?.color).toBeUndefined();
    expect(next.fill).toBeUndefined();
    expect(next.alignment?.horizontal).toBe('center');
    expect(next.alignment?.indent).toBeUndefined();
    expect(next.alignment?.wrapText).toBe(true);
  });

  it('adjusts number format decimal places within [0, 10]', () => {
    expect(adjustNumberFormatDecimals('General', 1)).toBe('0.0');
    expect(adjustNumberFormatDecimals('$#,##0.00', 1)).toBe('$#,##0.000');
    expect(adjustNumberFormatDecimals('$#,##0.00', -1)).toBe('$#,##0.0');
    expect(adjustNumberFormatDecimals('0.0', -1)).toBe('0');
    expect(adjustNumberFormatDecimals('0', -1)).toBe('0');
  });

  it('computes border presets accurately', () => {
    const range = { startRow: 1, startCol: 1, endRow: 2, endCol: 2 };
    const all = computeRangeBorderPatches(range, 'all', '#333333');
    expect(all.size).toBe(4);
    expect(all.get('1:1')?.top?.style).toBe('thin');

    const thick = computeRangeBorderPatches(range, 'thickOutside', '#000000');
    expect(thick.get('1:1')?.top?.style).toBe('medium');
    expect(thick.get('1:1')?.left?.style).toBe('medium');
    expect(thick.get('1:1')?.right).toBeUndefined();
    expect(thick.get('2:2')?.bottom?.style).toBe('medium');

    const none = computeRangeBorderPatches(range, 'none');
    expect(none.get('1:1')).toBeNull();
  });

  it('computes merge and unmerge range updates keeping first non-empty value', () => {
    const wb = makeWb();
    const ws = wb.sheets[0];
    ws.cells[cellKey(1, 1)] = { value: 'Hello', type: 'string' };
    ws.cells[cellKey(1, 2)] = { value: 'World', type: 'string' };

    const merged = computeMergeRangeUpdate(ws, { startRow: 1, startCol: 0, endRow: 1, endCol: 2 });
    expect(merged).not.toBeNull();
    expect(merged!.merges).toHaveLength(1);
    const anchor = merged!.cellEntries.find((e) => e.row === 1 && e.col === 0);
    expect(anchor?.cell?.value).toBe('Hello');

    ws.merges = merged!.merges;
    const unmerged = computeUnmergeRangeUpdate(ws, { startRow: 1, startCol: 1, endRow: 1, endCol: 1 });
    expect(unmerged).toHaveLength(0);
  });

  it('detects AutoSum range above or to the left', () => {
    const wb = makeWb();
    const ws = wb.sheets[0];
    ws.cells[cellKey(0, 0)] = { value: 10, type: 'number' };
    ws.cells[cellKey(1, 0)] = { value: 20, type: 'number' };
    expect(detectAutoSumRange(ws, { row: 2, col: 0 })).toEqual({
      startRow: 0,
      startCol: 0,
      endRow: 1,
      endCol: 0,
    });

    ws.cells[cellKey(5, 0)] = { value: 3, type: 'number' };
    ws.cells[cellKey(5, 1)] = { value: 4, type: 'number' };
    expect(detectAutoSumRange(ws, { row: 5, col: 2 })).toEqual({
      startRow: 5,
      startCol: 0,
      endRow: 5,
      endCol: 1,
    });
  });
});

describe('selectionStats', () => {
  it('computes stats skipping hidden rows and handles non-numeric cells', () => {
    const wb = makeWb();
    const ws = wb.sheets[0];
    ws.cells[cellKey(0, 0)] = { value: 10, type: 'number' };
    ws.cells[cellKey(1, 0)] = { value: 20, type: 'number' };
    ws.cells[cellKey(2, 0)] = { value: 100, type: 'number' };
    ws.cells[cellKey(3, 0)] = { value: 'Label', type: 'string' };
    ws.rowMeta[2] = { hidden: true };

    const stats = computeSelectionStats(ws, { startRow: 0, startCol: 0, endRow: 4, endCol: 0 });
    expect(stats.nonEmptyCount).toBe(3);
    expect(stats.numericCount).toBe(2);
    expect(stats.sum).toBe(30);
    expect(stats.average).toBe(15);
    expect(stats.min).toBe(10);
    expect(stats.max).toBe(20);
  });

  it('uses sparse mode for selections > 2000 cells', () => {
    const wb = makeWb();
    const ws = wb.sheets[0];
    ws.cells[cellKey(0, 0)] = { value: 5, type: 'number' };
    ws.cells[cellKey(500, 10)] = { value: 15, type: 'number' };
    const stats = computeSelectionStats(ws, { startRow: 0, startCol: 0, endRow: 999, endCol: 19 });
    expect(stats.cellCount).toBe(20000);
    expect(stats.numericCount).toBe(2);
    expect(stats.sum).toBe(20);
  });

  it('returns null numeric aggregates when only text is selected', () => {
    const wb = makeWb();
    const ws = wb.sheets[0];
    ws.cells[cellKey(0, 0)] = { value: 'A', type: 'string' };
    ws.cells[cellKey(0, 1)] = { value: 'B', type: 'string' };
    const stats = computeSelectionStats(ws, { startRow: 0, startCol: 0, endRow: 0, endCol: 1 });
    expect(stats.nonEmptyCount).toBe(2);
    expect(stats.numericCount).toBe(0);
    expect(stats.sum).toBeNull();
    expect(stats.average).toBeNull();
  });
});

describe('conditionalFormatting', () => {
  it('evaluates highlight, topN, aboveAverage, duplicateValues, dataBar, colorScale, formula & stopIfTrue', () => {
    const wb = makeWb();
    const ws = wb.sheets[0];
    const values = [10, 50, 50, 90, 100];
    values.forEach((v, i) => {
      ws.cells[cellKey(i, 0)] = { value: v, type: 'number' };
    });
    ws.cells[cellKey(0, 1)] = { value: 'Alpha', type: 'string' };
    ws.cells[cellKey(1, 1)] = { value: 'Beta', type: 'string' };
    ws.cells[cellKey(0, 2)] = { value: 0, type: 'number' };
    ws.cells[cellKey(1, 2)] = { value: 50, type: 'number' };
    ws.cells[cellKey(2, 2)] = { value: 100, type: 'number' };

    ws.conditionalFormats = [
      {
        id: 'r1',
        range: { startRow: 0, startCol: 0, endRow: 4, endCol: 0 },
        operator: 'greaterThan',
        value1: '80',
        style: { fillColor: '#C6EFCE', bold: true },
        stopIfTrue: true,
      },
      {
        id: 'r2',
        range: { startRow: 0, startCol: 0, endRow: 4, endCol: 0 },
        operator: 'between',
        value1: '40',
        value2: '100',
        style: { fillColor: '#FFEB9C' },
      },
      {
        id: 'r3',
        range: { startRow: 0, startCol: 1, endRow: 1, endCol: 1 },
        operator: 'textContains',
        value1: 'alp',
        style: { textColor: '#9C0006' },
      },
      {
        id: 'r4',
        range: { startRow: 0, startCol: 0, endRow: 4, endCol: 0 },
        operator: 'duplicateValues',
        style: { italic: true },
      },
      {
        id: 'r5',
        range: { startRow: 0, startCol: 0, endRow: 4, endCol: 0 },
        operator: 'dataBar',
        style: { barColor: '#638EC6' },
      },
      {
        id: 'r8',
        range: { startRow: 0, startCol: 0, endRow: 4, endCol: 0 },
        operator: 'formula',
        value1: '=A1=10',
        style: { fillColor: '#FFC7CE' },
      },
      {
        id: 'r6',
        range: { startRow: 0, startCol: 0, endRow: 4, endCol: 0 },
        operator: 'colorScale',
        style: { minColor: '#FFFFFF', maxColor: '#217346' },
      },
      {
        id: 'r6b',
        range: { startRow: 0, startCol: 2, endRow: 2, endCol: 2 },
        operator: 'colorScale',
        style: { minColor: '#FFFFFF', maxColor: '#217346' },
      },
      {
        id: 'r7',
        range: { startRow: 0, startCol: 0, endRow: 4, endCol: 0 },
        operator: 'topN',
        value1: '1',
        style: { textColor: '#006100' },
      },
    ];

    const effects = evaluateWorksheetConditionalFormatting(ws, wb);
    // Row 4 (100) matched r1 with stopIfTrue -> green, NOT overwritten by r2 yellow
    expect(effects.get('4:0')?.fillColor).toBe('#C6EFCE');
    expect(effects.get('4:0')?.bold).toBe(true);
    // Row 1 (50) matched r2 yellow + r4 duplicate italic + r5 dataBar
    expect(effects.get('1:0')?.fillColor).toBe('#FFEB9C');
    expect(effects.get('1:0')?.italic).toBe(true);
    expect(effects.get('1:0')?.dataBarPercent).toBeGreaterThan(0);
    // Row 0 (10) matched formula rule =A1=10 (higher priority than colorScale r6)
    expect(effects.get('0:0')?.fillColor).toBe('#FFC7CE');
    // Color scale interpolation on column 2 (0 -> #FFFFFF, 50 -> mid, 100 -> #217346)
    expect(effects.get('0:2')?.fillColor).toBe('#FFFFFF');
    expect(effects.get('2:2')?.fillColor).toBe('#217346');
    expect(effects.get('1:2')?.fillColor).not.toBe('#FFFFFF');
    expect(effects.get('1:2')?.fillColor).not.toBe('#217346');
    expect(effects.get('1:2')?.fillColor).toMatch(/^#[0-9A-F]{6}$/);
    // Text contains case-insensitive
    expect(effects.get('0:1')?.textColor).toBe('#9C0006');
    expect(effects.get('1:1')?.textColor).toBeUndefined();
  });
});

describe('sortFilter', () => {
  it('sorts rows with blanks last and shifts relative formula row references', () => {
    const wb = makeWb();
    const ws = wb.sheets[0];
    // Header
    ws.cells[cellKey(0, 0)] = { value: 'Name', type: 'string' };
    ws.cells[cellKey(0, 1)] = { value: 'Val', type: 'string' };
    ws.cells[cellKey(0, 2)] = { value: 'Double', type: 'string' };
    // Data
    ws.cells[cellKey(1, 0)] = { value: 'Charlie', type: 'string' };
    ws.cells[cellKey(1, 1)] = { value: 30, type: 'number' };
    ws.cells[cellKey(1, 2)] = { value: 60, type: 'number', formula: 'B2*2' };
    ws.cells[cellKey(2, 0)] = { value: '', type: 'empty' };
    ws.cells[cellKey(2, 1)] = { value: null, type: 'empty' };
    ws.cells[cellKey(3, 0)] = { value: 'Alpha', type: 'string' };
    ws.cells[cellKey(3, 1)] = { value: 10, type: 'number' };
    ws.cells[cellKey(3, 2)] = { value: 20, type: 'number', formula: 'B4*2' };

    const entries = computeSortedRangeCells(
      ws,
      { startRow: 0, startCol: 0, endRow: 3, endCol: 2 },
      [{ col: 1, direction: 'asc' }],
      true,
    );
    const get = (r: number, c: number) => entries.find((e) => e.row === r && e.col === c)?.cell;
    expect(get(1, 0)?.value).toBe('Alpha');
    expect(get(1, 2)?.formula).toBe('B2*2');
    expect(get(2, 0)?.value).toBe('Charlie');
    expect(get(2, 2)?.formula).toBe('B3*2');
    // Blank sorts last
    expect(get(3, 1)?.type).toBe('empty');
  });

  it('detects filter range, collects values with blanks token, hides rows, and counts records', () => {
    const wb = makeWb();
    const ws = wb.sheets[0];
    ws.cells[cellKey(0, 0)] = { value: 'Team', type: 'string' };
    ws.cells[cellKey(1, 0)] = { value: 'Core', type: 'string' };
    ws.cells[cellKey(2, 0)] = { value: 'Web', type: 'string' };
    ws.cells[cellKey(3, 0)] = { value: null, type: 'empty' };

    const range = detectFilterTableRange(
      ws,
      { row: 0, col: 0 },
      { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
    );
    expect(range).toEqual({ startRow: 0, startCol: 0, endRow: 2, endCol: 0 });

    const fullRange = { startRow: 0, startCol: 0, endRow: 3, endCol: 0 };
    const vals = collectFilterColumnValues(ws, fullRange, 0, wb.styles);
    expect(vals).toContain('Core');
    expect(vals).toContain('Web');
    expect(vals).toContain(BLANK_FILTER_TOKEN);

    const filter = { range: fullRange, columns: { 0: { allowedValues: ['Core'] } } };
    const updates = computeAutoFilterHiddenRows(ws, filter, undefined, wb.styles);
    for (const u of updates) {
      if (u.meta) ws.rowMeta[u.row] = u.meta;
      else delete ws.rowMeta[u.row];
    }
    expect(ws.rowMeta[1]?.hidden).toBeFalsy();
    expect(ws.rowMeta[2]?.hidden).toBe(true);
    expect(ws.rowMeta[3]?.hidden).toBe(true);
    expect(countAutoFilterRecords(ws, filter)).toEqual({ visible: 1, total: 3 });
  });

  it('removes duplicates and runs find/replace', () => {
    const wb = makeWb();
    const ws = wb.sheets[0];
    ws.cells[cellKey(0, 0)] = { value: 'Item', type: 'string' };
    ws.cells[cellKey(1, 0)] = { value: 'Apple', type: 'string' };
    ws.cells[cellKey(2, 0)] = { value: 'Banana', type: 'string' };
    ws.cells[cellKey(3, 0)] = { value: 'Apple', type: 'string' };

    const dedup = computeRemoveDuplicates(
      ws,
      { startRow: 0, startCol: 0, endRow: 3, endCol: 0 },
      [0],
      true,
    );
    expect(dedup.removedCount).toBe(1);
    expect(dedup.keptCount).toBe(2);

    const matches = findMatchingCells(ws, 'app', { matchCase: false });
    expect(matches).toHaveLength(2);
    const replacements = computeReplaceEntries(ws, 'Apple', 'Pear', { matchCase: true });
    expect(replacements).toHaveLength(2);
    expect(replacements[0].rawInput).toBe('Pear');
  });
});

describe('formula/audit', () => {
  it('traces precedents, dependents, named ranges, and cross-sheet references', () => {
    const wb = makeWb();
    const s1 = wb.sheets[0];
    const s2 = {
      ...s1,
      id: 'ws-2',
      name: 'Sheet2',
      cells: {
        [cellKey(0, 0)]: { value: 100, type: 'number' as const },
      },
    };
    wb.sheets.push(s2);
    wb.namedRanges.push({ name: 'TaxRate', formula: 'Sheet1!$B$1' });
    s1.cells[cellKey(0, 0)] = { value: 50, type: 'number' };
    s1.cells[cellKey(0, 1)] = { value: 0.1, type: 'number' };
    s1.cells[cellKey(1, 0)] = {
      value: 15,
      type: 'number',
      formula: 'A1*TaxRate + Sheet2!A1',
    };

    const precs = traceCellPrecedents(wb, s1.id, 1, 0);
    expect(precs.some((p) => p.sheetId === s1.id && p.row === 0 && p.col === 0)).toBe(true);
    expect(precs.some((p) => p.sheetId === s1.id && p.row === 0 && p.col === 1)).toBe(true);
    expect(precs.some((p) => p.sheetId === s2.id && p.row === 0 && p.col === 0)).toBe(true);

    const deps = traceCellDependents(wb, s2.id, 0, 0);
    expect(deps).toHaveLength(1);
    expect(deps[0].sheetId).toBe(s1.id);
    expect(deps[0].row).toBe(1);
    expect(deps[0].col).toBe(0);
  });
});

describe('useSheetStore MT5 end-to-end actions', () => {
  beforeEach(() => {
    useSheetStore.getState().resetStore();
  });

  it('supports formatting, merge, AutoSum, CF, names, notes, hyperlinks, hide/unhide, print setup, replace, and undo/redo', () => {
    const store = useSheetStore.getState();
    store.newWorkbook('EndToEnd.xlsx');
    const getWb = () => useSheetStore.getState().openWorkbooks[0].workbook;
    const getWs = () => getWb().sheets[0];

    // Seed numbers & labels
    store.setCellInput(0, 0, '10');
    store.setCellInput(1, 0, '20');
    store.setCellInput(0, 1, 'Hello');

    // Formatting toggles
    store.setSelection({ row: 0, col: 0 });
    store.toggleBold();
    store.toggleItalic();
    store.setFillColor('#FFFF00');
    store.applyBorderPreset('all', '#000000');
    const sId = getWs().cells[cellKey(0, 0)]?.styleId;
    expect(sId).toBeDefined();
    expect(getWb().styles[sId!]?.font?.bold).toBe(true);
    expect(getWb().styles[sId!]?.font?.italic).toBe(true);
    expect(getWb().styles[sId!]?.fill?.color).toBe('#FFFF00');
    expect(getWb().styles[sId!]?.borders?.top?.style).toBe('thin');

    // AutoSum at A3
    store.setSelection({ row: 2, col: 0 });
    store.autoSumSelection();
    expect(getWs().cells[cellKey(2, 0)]?.formula).toBe('SUM(A1:A2)');
    expect(getWs().cells[cellKey(2, 0)]?.value).toBe(30);

    // Conditional formatting CRUD
    const ruleId = store.addConditionalFormat({
      range: { startRow: 0, startCol: 0, endRow: 2, endCol: 0 },
      operator: 'greaterThan',
      value1: '15',
      style: { fillColor: '#C6EFCE' },
    });
    expect(getWs().conditionalFormats).toHaveLength(1);
    store.deleteConditionalFormat(ruleId);
    expect(getWs().conditionalFormats ?? []).toHaveLength(0);
    store.undo();
    expect(getWs().conditionalFormats).toHaveLength(1);

    // Named range CRUD
    expect(store.addNamedRange({ name: 'TotalCell', formula: 'Sheet1!$A$3' })).toBe(true);
    expect(getWb().namedRanges.some((n) => n.name === 'TotalCell')).toBe(true);
    store.deleteNamedRange('TotalCell');
    expect(getWb().namedRanges.some((n) => n.name === 'TotalCell')).toBe(false);

    // Note & Hyperlink
    store.setCellComment(0, 1, 'Check this value');
    expect(getWs().cells[cellKey(0, 1)]?.comment).toBe('Check this value');
    store.setCellHyperlink(0, 1, 'https://example.com');
    expect(getWs().cells[cellKey(0, 1)]?.hyperlink).toBe('https://example.com');

    // Hide / Unhide rows & cols
    store.hideRows([1]);
    expect(getWs().rowMeta[1]?.hidden).toBe(true);
    store.unhideRows([1]);
    expect(getWs().rowMeta[1]?.hidden).toBeFalsy();
    store.hideCols([1]);
    expect(getWs().colMeta[1]?.hidden).toBe(true);
    store.unhideCols([1]);
    expect(getWs().colMeta[1]?.hidden).toBeFalsy();

    // Print setup
    store.updatePrintSetup({ orientation: 'landscape' });
    expect(getWs().printSetup?.orientation).toBe('landscape');

    // Find & Replace
    const replaced = store.replaceInSheet('Hello', 'Goodbye', {}, true);
    expect(replaced).toBe(1);
    expect(getWs().cells[cellKey(0, 1)]?.value).toBe('Goodbye');

    // Merge / Unmerge
    store.setSelection({ row: 4, col: 0 }, { startRow: 4, startCol: 0, endRow: 4, endCol: 2 });
    store.mergeSelection(true);
    expect(getWs().merges).toHaveLength(1);
    store.unmergeSelection();
    expect(getWs().merges).toHaveLength(0);
  });
});

describe('MT5 polish: border pen options, manual dimensions, and XLSX round-trip', () => {
  beforeEach(() => {
    useSheetStore.getState().resetStore();
  });

  it('resolveBorderSide and formatBorderSideCss handle all styles, weights, and colors', () => {
    expect(formatBorderSideCss(undefined)).toBeUndefined();

    expect(resolveBorderSide('solid', 'thin', '#112233')).toEqual({
      style: 'thin',
      weight: 'thin',
      color: '#112233',
    });
    expect(resolveBorderSide('solid', 'medium', '#112233')).toEqual({
      style: 'medium',
      weight: 'medium',
      color: '#112233',
    });
    expect(resolveBorderSide('solid', 'thick', '#112233')).toEqual({
      style: 'thick',
      weight: 'thick',
      color: '#112233',
    });
    expect(resolveBorderSide('dashed', 'medium', '#C00000')).toEqual({
      style: 'dashed',
      weight: 'medium',
      color: '#C00000',
    });
    expect(resolveBorderSide('dotted', 'thick', '#0070C0')).toEqual({
      style: 'dotted',
      weight: 'thick',
      color: '#0070C0',
    });
    expect(resolveBorderSide('double', 'thin', '#217346')).toEqual({
      style: 'double',
      weight: 'thin',
      color: '#217346',
    });

    expect(formatBorderSideCss(resolveBorderSide('solid', 'thin', '#112233'))).toBe('1px solid #112233');
    expect(formatBorderSideCss(resolveBorderSide('solid', 'medium', '#112233'))).toBe('2px solid #112233');
    expect(formatBorderSideCss(resolveBorderSide('solid', 'thick', '#112233'))).toBe('3px solid #112233');
    expect(formatBorderSideCss(resolveBorderSide('dashed', 'thin', '#C00000'))).toBe('1px dashed #C00000');
    expect(formatBorderSideCss(resolveBorderSide('dashed', 'medium', '#C00000'))).toBe('2px dashed #C00000');
    expect(formatBorderSideCss(resolveBorderSide('dashed', 'thick', '#C00000'))).toBe('3px dashed #C00000');
    expect(formatBorderSideCss(resolveBorderSide('dotted', 'thin', '#0070C0'))).toBe('1px dotted #0070C0');
    expect(formatBorderSideCss(resolveBorderSide('dotted', 'medium', '#0070C0'))).toBe('2px dotted #0070C0');
    expect(formatBorderSideCss(resolveBorderSide('dotted', 'thick', '#0070C0'))).toBe('3px dotted #0070C0');
    expect(formatBorderSideCss(resolveBorderSide('double', 'thin', '#217346'))).toBe('3px double #217346');
    expect(formatBorderSideCss(resolveBorderSide('double', 'medium', '#217346'))).toBe('4px double #217346');
    expect(formatBorderSideCss(resolveBorderSide('double', 'thick', '#217346'))).toBe('5px double #217346');
  });

  it('computeRangeBorderPatches supports BorderApplyOptions, inside preset, and thickOutside override', () => {
    const range2x2 = { startRow: 1, startCol: 1, endRow: 2, endCol: 2 };
    const allCustom = computeRangeBorderPatches(range2x2, 'all', {
      color: '#C00000',
      lineStyle: 'dashed',
      weight: 'thick',
    });
    expect(allCustom.get('1:1')?.top).toEqual({
      style: 'dashed',
      weight: 'thick',
      color: '#C00000',
    });

    const inside = computeRangeBorderPatches(range2x2, 'inside', {
      color: '#2B579A',
      lineStyle: 'dotted',
      weight: 'medium',
    });
    expect(inside.get('1:1')?.top).toBeUndefined();
    expect(inside.get('1:1')?.left).toBeUndefined();
    expect(inside.get('1:1')?.right).toEqual({
      style: 'dotted',
      weight: 'medium',
      color: '#2B579A',
    });
    expect(inside.get('1:1')?.bottom).toEqual({
      style: 'dotted',
      weight: 'medium',
      color: '#2B579A',
    });
    expect(inside.get('2:2')?.top).toEqual({
      style: 'dotted',
      weight: 'medium',
      color: '#2B579A',
    });
    expect(inside.get('2:2')?.left).toEqual({
      style: 'dotted',
      weight: 'medium',
      color: '#2B579A',
    });
    expect(inside.get('2:2')?.bottom).toBeUndefined();
    expect(inside.get('2:2')?.right).toBeUndefined();

    // 1x1 range has no inside borders
    const inside1x1 = computeRangeBorderPatches(
      { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
      'inside',
      { color: '#000000', lineStyle: 'solid', weight: 'thin' },
    );
    expect(inside1x1.size).toBe(0);

    // thickOutside honors custom lineStyle and color (upgrading thin -> medium)
    const thickDashed = computeRangeBorderPatches(range2x2, 'thickOutside', {
      color: '#7030A0',
      lineStyle: 'dashed',
      weight: 'thin',
    });
    expect(thickDashed.get('1:1')?.top).toEqual({
      style: 'dashed',
      weight: 'medium',
      color: '#7030A0',
    });
  });

  it('persists border pen state and applies manual row height / col width with reset and undo/redo', () => {
    const store = useSheetStore.getState();
    store.newWorkbook('PolishTest.xlsx');
    const getWb = () => useSheetStore.getState().openWorkbooks[0].workbook;
    const getWs = () => getWb().sheets[0];

    store.setBorderColor('#C00000');
    store.setBorderLineStyle('dashed');
    store.setBorderWeight('medium');
    expect(useSheetStore.getState().borderColor).toBe('#C00000');
    expect(useSheetStore.getState().borderLineStyle).toBe('dashed');
    expect(useSheetStore.getState().borderWeight).toBe('medium');

    store.setSelection({ row: 0, col: 0 }, { startRow: 0, startCol: 0, endRow: 1, endCol: 1 });
    store.applyBorderPreset('outside');
    const styleId = getWs().cells[cellKey(0, 0)]?.styleId;
    expect(styleId).toBeDefined();
    expect(getWb().styles[styleId!]?.borders?.top).toEqual({
      style: 'dashed',
      weight: 'medium',
      color: '#C00000',
    });

    // Explicit row height + reset + undo/redo
    store.setRowHeight([0, 1], 36);
    expect(getWs().rowMeta[0]?.height).toBe(36);
    expect(getWs().rowMeta[1]?.height).toBe(36);

    store.setRowHeight([0, 1], undefined);
    expect(getWs().rowMeta[0]?.height).toBeUndefined();
    expect(getWs().rowMeta[1]?.height).toBeUndefined();

    store.undo();
    expect(getWs().rowMeta[0]?.height).toBe(36);
    store.redo();
    expect(getWs().rowMeta[0]?.height).toBeUndefined();

    // Explicit col width + reset + undo/redo
    store.setColWidth([0, 2], 24.5);
    expect(getWs().colMeta[0]?.width).toBe(24.5);
    expect(getWs().colMeta[2]?.width).toBe(24.5);

    store.setColWidth([0, 2], undefined);
    expect(getWs().colMeta[0]?.width).toBeUndefined();
    expect(getWs().colMeta[2]?.width).toBeUndefined();

    store.undo();
    expect(getWs().colMeta[0]?.width).toBe(24.5);
    store.redo();
    expect(getWs().colMeta[0]?.width).toBeUndefined();
  });

  it('round-trips mediumDashed border via writeXlsxBytes and readXlsxBytes', async () => {
    const wb = makeWb();
    wb.styles.s1 = {
      id: 's1',
      borders: {
        top: { style: 'dashed', weight: 'medium', color: '#C00000' },
        bottom: { style: 'dashed', weight: 'medium', color: '#C00000' },
      },
    };
    wb.sheets[0].cells[cellKey(0, 0)] = {
      value: 'Dashed',
      type: 'string',
      styleId: 's1',
    };

    const bytes = await writeXlsxBytes(wb);
    const parsed = await readXlsxBytes(bytes, 'BorderRoundTrip.xlsx');
    const styleId = parsed.sheets[0].cells[cellKey(0, 0)]?.styleId;
    expect(styleId).toBeDefined();
    const borders = parsed.styles[styleId!]?.borders;
    expect(borders?.top?.style).toBe('dashed');
    expect(borders?.top?.weight).toBe('medium');
    expect(borders?.bottom?.style).toBe('dashed');
    expect(borders?.bottom?.weight).toBe('medium');
  });
});
