import { beforeEach, describe, expect, it } from 'vitest';
import type { SCell, SWorkbook, SWorksheet } from '../../types/sheets';
import { useSheetStore } from '../../store/useSheetStore';
import { cellKey } from './cellAddress';
import {
  buildPastePatchesFromInternal,
  buildPastePatchesFromMatrix,
  parseClipboardHtmlToMatrix,
  parseClipboardTextToMatrix,
  serializeSelectionToClipboard,
} from './clipboard';
import {
  createBatchColMetaCommand,
  createBatchRowMetaCommand,
  createDeleteColsCommand,
  createDeleteRowsCommand,
  createDuplicateSheetCommand,
  createInsertColsCommand,
  createInsertRowsCommand,
  createSetFreezePanesCommand,
  createSetSheetTabColorCommand,
  SheetCommandStack,
} from './commandStack';
import {
  computeAutoFillDownTarget,
  computeDragFillPatches,
  computeJumpTarget,
} from './fillSeries';
import {
  canInsertCellRefAtCursor,
  extractFormulaHighlights,
  filterFunctionCatalog,
  findActiveFunctionCallContext,
  findActiveFunctionToken,
  insertOrReplaceRefInFormula,
} from './formula/formulaEditing';
import { SHEET_FUNCTION_CATALOG } from './formula/functions';
import {
  buildAxisLayout,
  buildMergeLookup,
  colWidthUnitsToPx,
  computeAutoFitColWidthUnits,
  computeAutoFitRowHeightPt,
  computeFitUsedSheetLayout,
  computeVirtualDimensions,
  expandRangeForMerges,
  findIndexAtOffset,
  findVisibleRange,
  getColWidthPx,
  getMergeContainingCell,
  getRowHeightPx,
  getWorksheetUsedRange,
  normalizeSelectionForMerges,
  pxToColWidthUnits,
  pxToRowHeightPt,
  resolveCellToMergeOrigin,
  rowHeightPtToPx,
  stepSelectionCell,
} from './gridGeometry';
import {
  cloneWorksheet,
  createEmptyWorkbook,
  getOrCreateStyleId,
} from './workbookFactory';

function makeWorkbook(): SWorkbook {
  return createEmptyWorkbook('MT4Test.xlsx', 'xlsx', 'wb-mt4');
}

function getSheet(wb: SWorkbook): SWorksheet {
  return wb.sheets[0];
}

function setCell(ws: SWorksheet, row: number, col: number, cell: SCell): void {
  ws.cells[cellKey(row, col)] = cell;
}

describe('MT4 gridGeometry', () => {
  it('converts column widths and row heights accurately with zoom clamping', () => {
    const colPx = colWidthUnitsToPx(12, 1);
    expect(colPx).toBe(90);
    expect(pxToColWidthUnits(colPx, 1)).toBeCloseTo(12, 1);
    expect(colWidthUnitsToPx(0, 1)).toBe(0);
    expect(colWidthUnitsToPx(1000, 1)).toBe(800);
    expect(colWidthUnitsToPx(0.1, 1)).toBe(24);

    const rowPx = rowHeightPtToPx(18, 1);
    expect(rowPx).toBe(24);
    expect(pxToRowHeightPt(rowPx, 1)).toBeCloseTo(18, 1);
    expect(rowHeightPtToPx(0, 1)).toBe(0);
    expect(rowHeightPtToPx(1000, 1)).toBe(600);
    expect(rowHeightPtToPx(2, 1)).toBe(16);

    const wb = makeWorkbook();
    const ws = getSheet(wb);
    ws.colMeta[2] = { hidden: true, width: 20 };
    ws.rowMeta[3] = { hidden: true, height: 30 };
    expect(getColWidthPx(ws, 2, 1)).toBe(0);
    expect(getRowHeightPx(ws, 3, 1)).toBe(0);
  });

  it('computes virtual dimensions, cumulative offsets, binary search, and visible range', () => {
    const wb = makeWorkbook();
    const ws = getSheet(wb);
    setCell(ws, 450, 60, { value: 'far', type: 'string' });
    const dims = computeVirtualDimensions(ws);
    expect(dims.rowCount).toBeGreaterThanOrEqual(550);
    expect(dims.colCount).toBeGreaterThanOrEqual(86);

    const sizes = [20, 30, 0, 50, 40];
    const layout = buildAxisLayout(sizes.length, (i) => sizes[i]);
    expect(Array.from(layout.offsets)).toEqual([0, 20, 50, 50, 100, 140]);
    expect(layout.totalSize).toBe(140);

    expect(findIndexAtOffset(layout, 0)).toBe(0);
    expect(findIndexAtOffset(layout, 19)).toBe(0);
    expect(findIndexAtOffset(layout, 20)).toBe(1);
    // Offset 50 skips zero-size index 2 and lands on index 3
    expect(findIndexAtOffset(layout, 50)).toBe(3);
    expect(findIndexAtOffset(layout, 99)).toBe(3);
    expect(findIndexAtOffset(layout, 100)).toBe(4);
    expect(findIndexAtOffset(layout, 999)).toBe(4);

    const vis = findVisibleRange(layout, 25, 30, 0, 1);
    expect(vis.start).toBe(0);
    expect(vis.end).toBe(4);
  });

  it('resolves merged cell lookup and estimates auto-fit column widths / row heights', () => {
    const wb = makeWorkbook();
    const ws = getSheet(wb);
    ws.merges.push({ startRow: 1, startCol: 1, endRow: 2, endCol: 3 });

    const lookup = buildMergeLookup(ws.merges);
    expect(resolveCellToMergeOrigin(2, 3, lookup)).toEqual({ row: 1, col: 1 });
    expect(resolveCellToMergeOrigin(0, 0, lookup)).toEqual({ row: 0, col: 0 });

    const boldId = getOrCreateStyleId(wb, { font: { bold: true, size: 14 } });
    const wrapId = getOrCreateStyleId(wb, { alignment: { wrapText: true } });

    setCell(ws, 0, 0, { value: 'Wide Header Text Value', type: 'string', styleId: boldId });
    // Horizontally merged cell should be ignored when auto-fitting col 1
    setCell(ws, 1, 1, {
      value: 'Very very very long merged span title that should not widen col B',
      type: 'string',
    });
    setCell(ws, 3, 1, { value: 'OK', type: 'string' });

    const fitA = computeAutoFitColWidthUnits(ws, 0, wb.styles);
    const fitB = computeAutoFitColWidthUnits(ws, 1, wb.styles);
    expect(fitA).toBeGreaterThan(20);
    expect(fitB).toBeLessThan(10);

    setCell(ws, 4, 0, { value: 'Line 1\nLine 2\nLine 3', type: 'string' });
    setCell(ws, 5, 0, {
      value: 'This is a long wrapped sentence that spans multiple lines inside a narrow column',
      type: 'string',
      styleId: wrapId,
    });
    ws.colMeta[0] = { width: 10 };

    expect(computeAutoFitRowHeightPt(ws, 4, wb.styles)).toBeGreaterThan(40);
    expect(computeAutoFitRowHeightPt(ws, 5, wb.styles)).toBeGreaterThan(40);
  });
});

describe('MT4 fillSeries', () => {
  it('fills formulas with relative shifting and preserved $A$1 absolute references', () => {
    const wb = makeWorkbook();
    const ws = getSheet(wb);
    setCell(ws, 0, 0, { value: null, type: 'string', formula: '=B1*$D$1' });

    const down = computeDragFillPatches(
      ws,
      { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
      { startRow: 0, startCol: 0, endRow: 3, endCol: 0 },
    );
    expect(down.map((p) => p.cell?.formula)).toEqual([
      '=B2*$D$1',
      '=B3*$D$1',
      '=B4*$D$1',
    ]);

    const right = computeDragFillPatches(
      ws,
      { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
      { startRow: 0, startCol: 0, endRow: 0, endCol: 2 },
    );
    expect(right.map((p) => p.cell?.formula)).toEqual(['=C1*$D$1', '=D1*$D$1']);
  });

  it('fills linear numeric series, text+number suffix with padding, weekdays, months, and cyclic repeats', () => {
    const wb = makeWorkbook();
    const ws = getSheet(wb);

    // Linear numeric series down & up
    setCell(ws, 0, 0, { value: 10, type: 'number' });
    setCell(ws, 1, 0, { value: 15, type: 'number' });
    const numDown = computeDragFillPatches(
      ws,
      { startRow: 0, startCol: 0, endRow: 1, endCol: 0 },
      { startRow: 0, startCol: 0, endRow: 4, endCol: 0 },
    );
    expect(numDown.map((p) => p.cell?.value)).toEqual([20, 25, 30]);

    setCell(ws, 3, 1, { value: 10, type: 'number' });
    setCell(ws, 4, 1, { value: 12, type: 'number' });
    const numUp = computeDragFillPatches(
      ws,
      { startRow: 3, startCol: 1, endRow: 4, endCol: 1 },
      { startRow: 1, startCol: 1, endRow: 4, endCol: 1 },
    );
    expect(numUp.map((p) => ({ r: p.row, v: p.cell?.value }))).toEqual([
      { r: 2, v: 8 },
      { r: 1, v: 6 },
    ]);

    // Zero-padded trailing numbers
    setCell(ws, 0, 2, { value: 'Item 01', type: 'string' });
    const padded = computeDragFillPatches(
      ws,
      { startRow: 0, startCol: 2, endRow: 0, endCol: 2 },
      { startRow: 0, startCol: 2, endRow: 3, endCol: 2 },
    );
    expect(padded.map((p) => p.cell?.value)).toEqual(['Item 02', 'Item 03', 'Item 04']);

    // Weekdays & months preserving case
    setCell(ws, 0, 3, { value: 'MON', type: 'string' });
    const days = computeDragFillPatches(
      ws,
      { startRow: 0, startCol: 3, endRow: 0, endCol: 3 },
      { startRow: 0, startCol: 3, endRow: 2, endCol: 3 },
    );
    expect(days.map((p) => p.cell?.value)).toEqual(['TUE', 'WED']);

    setCell(ws, 0, 4, { value: 'january', type: 'string' });
    const months = computeDragFillPatches(
      ws,
      { startRow: 0, startCol: 4, endRow: 0, endCol: 4 },
      { startRow: 0, startCol: 4, endRow: 0, endCol: 2 + 4 },
    );
    expect(months.map((p) => p.cell?.value)).toEqual(['february', 'march']);

    // Cyclic repeat for non-series strings
    setCell(ws, 0, 5, { value: 'Alpha', type: 'string' });
    setCell(ws, 1, 5, { value: 'Beta', type: 'string' });
    const repeat = computeDragFillPatches(
      ws,
      { startRow: 0, startCol: 5, endRow: 1, endCol: 5 },
      { startRow: 0, startCol: 5, endRow: 4, endCol: 5 },
    );
    expect(repeat.map((p) => p.cell?.value)).toEqual(['Alpha', 'Beta', 'Alpha']);
  });

  it('supports left fill, double-click auto-fill-down, and Ctrl+Arrow jumps', () => {
    const wb = makeWorkbook();
    const ws = getSheet(wb);
    setCell(ws, 0, 3, { value: 4, type: 'number' });
    setCell(ws, 0, 4, { value: 6, type: 'number' });
    const left = computeDragFillPatches(
      ws,
      { startRow: 0, startCol: 3, endRow: 0, endCol: 4 },
      { startRow: 0, startCol: 1, endRow: 0, endCol: 4 },
    );
    expect(left.map((p) => ({ c: p.col, v: p.cell?.value }))).toEqual([
      { c: 2, v: 2 },
      { c: 1, v: 0 },
    ]);

    // Adjacent col A populated rows 0..3 -> auto-fill down from B1 reaches B4
    for (let r = 0; r <= 3; r += 1) {
      setCell(ws, r, 0, { value: r + 1, type: 'number' });
    }
    setCell(ws, 0, 1, { value: null, type: 'string', formula: '=A1*2' });
    expect(
      computeAutoFillDownTarget(ws, { startRow: 0, startCol: 1, endRow: 0, endCol: 1 }),
    ).toEqual({ startRow: 0, startCol: 1, endRow: 3, endCol: 1 });

    // Ctrl+Down jump from A1 -> A4, then A4 -> bottom boundary
    expect(computeJumpTarget(ws, { row: 0, col: 0 }, 1, 0, 50, 20)).toEqual({ row: 3, col: 0 });
    expect(computeJumpTarget(ws, { row: 3, col: 0 }, 1, 0, 50, 20)).toEqual({ row: 50, col: 0 });
    // Hidden row is skipped
    ws.rowMeta[1] = { hidden: true };
    expect(computeJumpTarget(ws, { row: 0, col: 0 }, 1, 0, 50, 20)).toEqual({ row: 3, col: 0 });
  });
});

describe('MT4 clipboard', () => {
  it('serializes selection to TSV + HTML (with colspan/rowspan) and parses back', () => {
    const wb = makeWorkbook();
    const ws = getSheet(wb);
    const styleId = getOrCreateStyleId(wb, {
      font: { bold: true, color: '#FF0000' },
      fill: { pattern: 'solid', color: '#FFFF00' },
    });
    setCell(ws, 0, 0, { value: 'Title', type: 'string', styleId });
    setCell(ws, 1, 0, { value: 10, type: 'number' });
    setCell(ws, 1, 1, { value: 'Line1\nLine2', type: 'string' });
    ws.merges.push({ startRow: 0, startCol: 0, endRow: 0, endCol: 1 });

    const { tsv, html, payload } = serializeSelectionToClipboard(
      wb,
      ws,
      { startRow: 0, startCol: 0, endRow: 1, endCol: 1 },
      'copy',
    );
    expect(html).toContain('colspan="2"');
    expect(html).toContain('font-weight:bold');
    expect(payload.cells).toHaveLength(3);

    const parsedTsv = parseClipboardTextToMatrix(tsv);
    expect(parsedTsv).toEqual([
      ['Title', ''],
      ['10', 'Line1\nLine2'],
    ]);

    const parsedHtml = parseClipboardHtmlToMatrix(html);
    expect(parsedHtml).toEqual([
      ['Title', ''],
      ['10', 'Line1\nLine2'],
    ]);
  });

  it('pastes internal payload with formula shifting, tiling, and style deduplication', () => {
    const wb = makeWorkbook();
    const ws = getSheet(wb);
    const boldId = getOrCreateStyleId(wb, { font: { bold: true } });
    setCell(ws, 0, 0, { value: null, type: 'string', formula: '=B1+1', styleId: boldId });

    const { payload } = serializeSelectionToClipboard(
      wb,
      ws,
      { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
      'copy',
    );
    const targetWb = makeWorkbook();
    const targetWs = getSheet(targetWb);

    const result = buildPastePatchesFromInternal(
      payload,
      { startRow: 2, startCol: 1, endRow: 3, endCol: 1 },
      targetWs,
      targetWb,
    );
    expect(result.patches).toHaveLength(2);
    expect(result.patches[0].cell?.formula).toBe('=C3+1');
    expect(result.patches[1].cell?.formula).toBe('=C4+1');
    expect(Object.keys(result.addedStyles)).toHaveLength(1);
    const styleId0 = result.patches[0].cell?.styleId;
    expect(styleId0).toBeTruthy();
    expect(result.patches[1].cell?.styleId).toBe(styleId0);

    // Cut mode preserves exact formula references without shifting
    const { payload: cutPayload } = serializeSelectionToClipboard(
      wb,
      ws,
      { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
      'cut',
    );
    const cutRes = buildPastePatchesFromInternal(
      cutPayload,
      { startRow: 5, startCol: 5, endRow: 5, endCol: 5 },
      targetWs,
      targetWb,
    );
    expect(cutRes.patches[0].cell?.formula).toBe('=B1+1');

    // External matrix paste parses numbers and formulas
    const ext = buildPastePatchesFromMatrix(
      [['42', '=A1*2'], ['hello', 'TRUE']],
      { row: 0, col: 0 },
      targetWs,
    );
    expect(ext.patches[0].cell?.type).toBe('number');
    expect(ext.patches[0].cell?.value).toBe(42);
    expect(ext.patches[1].cell?.formula).toBe('A1*2');
    expect(ext.patches[3].cell?.type).toBe('boolean');
  });
});

describe('MT4 formulaEditing & catalog', () => {
  it('highlights references outside strings and assigns distinct colors', () => {
    const spans = extractFormulaHighlights('=SUM(A1:B2, "C3", Sheet2!D4, a1:b2)', 'Sheet1');
    expect(spans).toHaveLength(3);
    expect(spans[0].text).toBe('A1:B2');
    expect(spans[0].isCurrentSheet).toBe(true);
    expect(spans[1].text).toBe('Sheet2!D4');
    expect(spans[1].isCurrentSheet).toBe(false);
    expect(spans[2].color).toBe(spans[0].color);
    expect(spans[1].color).not.toBe(spans[0].color);
  });

  it('detects active function token, call context, ref insertion points, and filters catalog', () => {
    expect(findActiveFunctionToken('=VLO', 4)).toEqual({ prefix: 'VLO', start: 1, end: 4 });
    expect(findActiveFunctionToken('=A1', 3)).toBeNull();
    expect(findActiveFunctionToken('=Sheet1!VAL', 11)).toBeNull();
    expect(findActiveFunctionToken('="SUM', 5)).toBeNull();

    const ctx = findActiveFunctionCallContext('=IF(A1>0, SUM(B1:B5), ', 22);
    expect(ctx?.fnName).toBe('IF');
    expect(ctx?.argIndex).toBe(2);
    expect(ctx?.entry?.signature).toContain('IF(');

    const matches = filterFunctionCatalog('XLO');
    expect(matches.some((m) => m.name === 'XLOOKUP')).toBe(true);

    expect(canInsertCellRefAtCursor('=', 1)).toBe(true);
    expect(canInsertCellRefAtCursor('=SUM(', 5)).toBe(true);
    expect(canInsertCellRefAtCursor('=A1', 3)).toBe(false);
    expect(canInsertCellRefAtCursor('="hello + ', 10)).toBe(false);

    const inserted = insertOrReplaceRefInFormula('=SUM()', 5, 'A1:B5');
    expect(inserted.text).toBe('=SUM(A1:B5)');
    expect(inserted.caretPos).toBe(10);

    const replaced = insertOrReplaceRefInFormula('=A1+B1', 6, 'C1:C5', { start: 4, end: 6 });
    expect(replaced.text).toBe('=A1+C1:C5');
  });

  it('contains 200+ unique entries in SHEET_FUNCTION_CATALOG', () => {
    const names = SHEET_FUNCTION_CATALOG.map((e) => e.name.toUpperCase());
    expect(names.length).toBeGreaterThanOrEqual(200);
    expect(new Set(names).size).toBe(names.length);
  });
});

describe('MT4 commandStack structural & sheet operations', () => {
  it('supports batch col/row resize, freeze panes, tab color, and duplicate sheet with undo/redo', () => {
    let wb = makeWorkbook();
    const sheetId = wb.sheets[0].id;
    const stack = new SheetCommandStack();

    wb = stack.execute(
      createBatchColMetaCommand(sheetId, [{ col: 0, meta: { width: 22 } }]),
      wb,
    );
    expect(wb.sheets[0].colMeta[0]?.width).toBe(22);

    wb = stack.execute(
      createBatchRowMetaCommand(sheetId, [{ row: 1, meta: { height: 32 } }]),
      wb,
    );
    expect(wb.sheets[0].rowMeta[1]?.height).toBe(32);

    wb = stack.execute(createSetFreezePanesCommand(sheetId, 2, 1), wb);
    expect(wb.sheets[0].frozenRows).toBe(2);
    expect(wb.sheets[0].frozenCols).toBe(1);

    wb = stack.execute(createSetSheetTabColorCommand(sheetId, '#217346'), wb);
    expect(wb.sheets[0].tabColor).toBe('#217346');

    const dup = { ...cloneWorksheet(wb.sheets[0]), id: 'ws-dup', name: 'Sheet1 (2)' };
    wb = stack.execute(createDuplicateSheetCommand(sheetId, dup), wb);
    expect(wb.sheets).toHaveLength(2);
    expect(wb.activeSheetId).toBe('ws-dup');

    wb = stack.undo(wb).state;
    expect(wb.sheets).toHaveLength(1);
    wb = stack.undo(wb).state;
    expect(wb.sheets[0].tabColor).toBeUndefined();
    wb = stack.undo(wb).state;
    expect(wb.sheets[0].frozenRows).toBe(0);
    wb = stack.undo(wb).state;
    expect(wb.sheets[0].rowMeta[1]).toBeUndefined();
    wb = stack.undo(wb).state;
    expect(wb.sheets[0].colMeta[0]).toBeUndefined();

    // Redo back
    for (let i = 0; i < 5; i += 1) wb = stack.redo(wb).state;
    expect(wb.sheets).toHaveLength(2);
    expect(wb.sheets[0].colMeta[0]?.width).toBe(22);
  });

  it('inserts and deletes rows/cols with formula shifting, #REF!, merge & freeze adjustments, and undo', () => {
    let wb = makeWorkbook();
    const ws = wb.sheets[0];
    const sheetId = ws.id;
    ws.frozenRows = 2;
    ws.frozenCols = 2;
    ws.merges.push({ startRow: 2, startCol: 2, endRow: 3, endCol: 3 });
    setCell(ws, 1, 0, { value: 10, type: 'number' });
    setCell(ws, 2, 0, { value: 20, type: 'number' });
    setCell(ws, 3, 0, { value: null, type: 'string', formula: '=A2+A3' });
    setCell(ws, 0, 2, { value: 5, type: 'number' });
    setCell(ws, 0, 3, { value: null, type: 'string', formula: '=C1*2' });

    const stack = new SheetCommandStack();

    // Insert 1 row at row 2 (A3 moves to A4, formula shifts to =A2+A4)
    wb = stack.execute(createInsertRowsCommand(sheetId, 2, 1), wb);
    expect(wb.sheets[0].cells[cellKey(4, 0)]?.formula).toBe('=A2+A4');
    expect(wb.sheets[0].frozenRows).toBe(3);
    expect(wb.sheets[0].merges[0]).toEqual({ startRow: 3, startCol: 2, endRow: 4, endCol: 3 });

    // Delete row 3 (below frozen pane 0..2; holds A4 = 20) -> formula becomes =A2+#REF!
    wb = stack.execute(createDeleteRowsCommand(sheetId, 3, 1), wb);
    expect(wb.sheets[0].cells[cellKey(3, 0)]?.formula).toBe('=A2+#REF!');
    expect(wb.sheets[0].frozenRows).toBe(3);

    // Insert 1 col at col 2 (C1 moves to D1, formula at E1 shifts to =D1*2)
    wb = stack.execute(createInsertColsCommand(sheetId, 2, 1), wb);
    expect(wb.sheets[0].cells[cellKey(0, 4)]?.formula).toBe('=D1*2');
    expect(wb.sheets[0].frozenCols).toBe(3);

    // Delete col 3 (right of frozen pane 0..2) -> formula becomes =#REF!*2
    wb = stack.execute(createDeleteColsCommand(sheetId, 3, 1), wb);
    expect(wb.sheets[0].cells[cellKey(0, 3)]?.formula).toBe('=#REF!*2');
    expect(wb.sheets[0].frozenCols).toBe(3);

    // Deleting a row/col inside the frozen pane shrinks frozenRows/frozenCols
    wb = stack.execute(createDeleteRowsCommand(sheetId, 0, 1), wb);
    expect(wb.sheets[0].frozenRows).toBe(2);
    wb = stack.execute(createDeleteColsCommand(sheetId, 0, 1), wb);
    expect(wb.sheets[0].frozenCols).toBe(2);
    wb = stack.undo(wb).state;
    wb = stack.undo(wb).state;

    // Undo all 4 structural ops cleanly restores original state
    wb = stack.undo(wb).state;
    wb = stack.undo(wb).state;
    wb = stack.undo(wb).state;
    wb = stack.undo(wb).state;
    expect(wb.sheets[0].cells[cellKey(3, 0)]?.formula).toBe('=A2+A3');
    expect(wb.sheets[0].cells[cellKey(0, 3)]?.formula).toBe('=C1*2');
    expect(wb.sheets[0].merges[0]).toEqual({ startRow: 2, startCol: 2, endRow: 3, endCol: 3 });
  });
});

describe('MT4 useSheetStore integration', () => {
  beforeEach(() => {
    useSheetStore.getState().resetStore();
  });

  it('wires drag-fill, copy/cut/paste with transactional undo, auto-fit, freeze, tab color, and duplicate', () => {
    const store = useSheetStore.getState();
    store.newWorkbook('StoreMT4.xlsx');
    const getActiveWs = () => {
      const s = useSheetStore.getState();
      const sess = s.openWorkbooks.find((w) => w.id === s.activeWorkbookId)!;
      return sess.workbook.sheets.find((ws) => ws.id === sess.activeSheetId)!;
    };

    store.setCellInput(0, 0, '1');
    store.setCellInput(1, 0, '2');
    store.fillRangeFromSource(
      { startRow: 0, startCol: 0, endRow: 1, endCol: 0 },
      { startRow: 0, startCol: 0, endRow: 3, endCol: 0 },
    );
    expect(getActiveWs().cells[cellKey(3, 0)]?.value).toBe(4);

    // Copy/paste formula
    store.setCellInput(0, 1, '=A1*10');
    store.setSelection({ row: 0, col: 1 });
    store.copySelection(false);
    store.setSelection({ row: 1, col: 1 }, { startRow: 1, startCol: 1, endRow: 2, endCol: 1 });
    store.pasteClipboard();
    expect(getActiveWs().cells[cellKey(1, 1)]?.value).toBe(20);
    expect(getActiveWs().cells[cellKey(2, 1)]?.value).toBe(30);

    // Cut & paste clears source and undoes in a single transaction
    store.setSelection({ row: 0, col: 1 });
    store.copySelection(true);
    store.setSelection({ row: 0, col: 2 });
    store.pasteClipboard();
    expect(getActiveWs().cells[cellKey(0, 1)]).toBeUndefined();
    expect(getActiveWs().cells[cellKey(0, 2)]?.formula).toBe('A1*10');
    store.undo();
    expect(getActiveWs().cells[cellKey(0, 1)]?.formula).toBe('A1*10');
    expect(getActiveWs().cells[cellKey(0, 2)]).toBeUndefined();

    // Auto-fit & freeze panes
    store.setCellInput(0, 0, 'A very wide cell label for autofit check');
    store.autoFitColumns([0]);
    expect(getActiveWs().colMeta[0]?.width).toBeGreaterThan(20);
    store.autoFitRows([0]);
    expect(getActiveWs().rowMeta[0]?.height).toBeGreaterThanOrEqual(16);

    store.setFreezePanes(1, 2);
    expect(getActiveWs().frozenRows).toBe(1);
    expect(getActiveWs().frozenCols).toBe(2);

    // Tab color & duplicate worksheet resets selection to A1
    const origSheetId = getActiveWs().id;
    store.setWorksheetTabColor(origSheetId, '#0070C0');
    expect(getActiveWs().tabColor).toBe('#0070C0');

    store.setSelection({ row: 4, col: 3 });
    const dupId = store.duplicateWorksheet(origSheetId);
    expect(dupId).not.toBe(origSheetId);
    expect(useSheetStore.getState().activeCell).toEqual({ row: 0, col: 0 });
    expect(getActiveWs().name).toContain('(2)');
  });
});

describe('merge-aware selection and navigation', () => {
  beforeEach(() => {
    useSheetStore.getState().resetStore();
  });

  it('expands ranges transitively across intersecting merges and resolves containing merges', () => {
    const merges = [
      { startRow: 1, startCol: 1, endRow: 1, endCol: 3 },
      { startRow: 1, startCol: 3, endRow: 3, endCol: 4 },
      { startRow: 5, startCol: 0, endRow: 6, endCol: 1 },
    ];
    const lookup = buildMergeLookup(merges);
    expect(getMergeContainingCell(1, 2, lookup)).toEqual(merges[0]);
    expect(getMergeContainingCell(0, 0, lookup)).toBeUndefined();

    // Partial overlap with first merge expands transitively into second merge
    expect(expandRangeForMerges({ startRow: 0, startCol: 2, endRow: 1, endCol: 2 }, merges)).toEqual({
      startRow: 0,
      startCol: 1,
      endRow: 3,
      endCol: 4,
    });

    // Normalizing a covered cell snaps activeCell to origin and expands selection
    expect(normalizeSelectionForMerges({ row: 1, col: 2 }, undefined, merges, lookup)).toEqual({
      activeCell: { row: 1, col: 1 },
      selection: { startRow: 1, startCol: 1, endRow: 3, endCol: 4 },
    });
  });

  it('steps cleanly past merged cell bounds in all directions', () => {
    const merges = [
      { startRow: 1, startCol: 1, endRow: 2, endCol: 3 },
      { startRow: 1, startCol: 4, endRow: 1, endCol: 5 },
    ];
    const lookup = buildMergeLookup(merges);

    expect(stepSelectionCell({ row: 1, col: 1 }, 0, 1, 20, 20, lookup)).toEqual({ row: 1, col: 4 });
    expect(stepSelectionCell({ row: 1, col: 1 }, 1, 0, 20, 20, lookup)).toEqual({ row: 3, col: 1 });
    expect(stepSelectionCell({ row: 1, col: 1 }, 0, -1, 20, 20, lookup)).toEqual({ row: 1, col: 0 });
    expect(stepSelectionCell({ row: 1, col: 1 }, -1, 0, 20, 20, lookup)).toEqual({ row: 0, col: 1 });
    // Stepping left from adjacent merge lands on the first merge's origin
    expect(stepSelectionCell({ row: 1, col: 5 }, 0, -1, 20, 20, lookup)).toEqual({ row: 1, col: 1 });
  });

  it('prevents useSheetStore.setSelection from ever selecting a single sub-cell inside a merge', () => {
    const store = useSheetStore.getState();
    store.newWorkbook('MergeSelTest');
    store.setSelection({ row: 0, col: 0 }, { startRow: 0, startCol: 0, endRow: 0, endCol: 3 });
    store.mergeSelection(false);

    // Passing a 1x1 sub-cell expands to the entire merge
    store.setSelection({ row: 0, col: 2 });
    expect(useSheetStore.getState().activeCell).toEqual({ row: 0, col: 0 });
    expect(useSheetStore.getState().selection).toEqual({
      startRow: 0,
      startCol: 0,
      endRow: 0,
      endCol: 3,
    });

    // Passing a partial range overlapping the merge expands to enclose the entire merge
    store.setSelection({ row: 2, col: 1 }, { startRow: 2, startCol: 1, endRow: 0, endCol: 1 });
    expect(useSheetStore.getState().selection).toEqual({
      startRow: 0,
      startCol: 0,
      endRow: 2,
      endCol: 3,
    });

    // Switching back to a sheet whose A1 is merged automatically selects the whole merge
    const origId = useSheetStore.getState().openWorkbooks[0].activeSheetId;
    const secondId = store.addWorksheet('Sheet2');
    store.setActiveSheet(secondId);
    expect(useSheetStore.getState().selection).toEqual({
      startRow: 0,
      startCol: 0,
      endRow: 0,
      endCol: 0,
    });
    store.setActiveSheet(origId);
    expect(useSheetStore.getState().selection).toEqual({
      startRow: 0,
      startCol: 0,
      endRow: 0,
      endCol: 3,
    });
  });

  it('keeps full-column and full-row selections confined to the selected axis even with merged cells', () => {
    const store = useSheetStore.getState();
    store.newWorkbook('FullAxisMergeSelTest');
    const state = useSheetStore.getState();
    const session = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId)!;
    const ws = session.workbook.sheets.find((s) => s.id === session.activeSheetId)!;
    const dims = computeVirtualDimensions(ws);

    // Create a horizontal title merge A1:F1 and a vertical merge D3:D6
    store.setSelection({ row: 0, col: 0 }, { startRow: 0, startCol: 0, endRow: 0, endCol: 5 });
    store.mergeSelection(false);
    store.setSelection({ row: 2, col: 3 }, { startRow: 2, startCol: 3, endRow: 5, endCol: 3 });
    store.mergeSelection(false);

    // Selecting full column C (col 2) must NOT expand to A:F
    store.setSelection(
      { row: 0, col: 2 },
      { startRow: 0, startCol: 2, endRow: dims.rowCount - 1, endCol: 2 },
    );
    expect(useSheetStore.getState().activeCell).toEqual({ row: 0, col: 2 });
    expect(useSheetStore.getState().selection).toEqual({
      startRow: 0,
      startCol: 2,
      endRow: dims.rowCount - 1,
      endCol: 2,
    });

    // Selecting full row 4 (row 3) must NOT expand to rows 3..6
    store.setSelection(
      { row: 3, col: 0 },
      { startRow: 3, startCol: 0, endRow: 3, endCol: dims.colCount - 1 },
    );
    expect(useSheetStore.getState().activeCell).toEqual({ row: 3, col: 0 });
    expect(useSheetStore.getState().selection).toEqual({
      startRow: 3,
      startCol: 0,
      endRow: 3,
      endCol: dims.colCount - 1,
    });
  });
});

describe('used range & fit/center viewport layout', () => {
  it('returns null for an empty worksheet and ignores default-styled empty cells', () => {
    const wb = makeWorkbook();
    const ws = getSheet(wb);
    expect(getWorksheetUsedRange(ws)).toBeNull();

    setCell(ws, 4, 4, { value: null, type: 'empty', styleId: 'default' });
    setCell(ws, 8, 2, { value: null, type: 'empty' });
    expect(getWorksheetUsedRange(ws)).toBeNull();

    const emptyFit = computeFitUsedSheetLayout({
      worksheet: ws,
      viewportWidth: 1000,
      viewportHeight: 600,
      showHeadings: true,
    });
    expect(emptyFit).toEqual({ zoom: 1, scrollLeft: 0, scrollTop: 0, usedRange: null });
  });

  it('computes tight bounds across offset cells, merged ranges, and drawings', () => {
    const wb = makeWorkbook();
    const ws = getSheet(wb);
    setCell(ws, 5, 3, { value: 'Start', type: 'string' });
    setCell(ws, 12, 8, { value: 42, type: 'number' });
    ws.merges.push({ startRow: 10, startCol: 1, endRow: 15, endCol: 4 });
    ws.drawings = [
      {
        id: 'd-two',
        kind: 'shape',
        preset: 'rect',
        anchor: {
          type: 'twoCell',
          from: { row: 2, col: 6, rowOffEmu: 0, colOffEmu: 0 },
          to: { row: 4, col: 11, rowOffEmu: 0, colOffEmu: 0 },
        },
      },
      {
        id: 'd-one',
        kind: 'shape',
        preset: 'rect',
        anchor: {
          type: 'oneCell',
          from: { row: 18, col: 2, rowOffEmu: 0, colOffEmu: 0 },
          widthEmu: 9525 * 200,
          heightEmu: 9525 * 50,
        },
      },
    ];

    const range = getWorksheetUsedRange(ws);
    expect(range).not.toBeNull();
    expect(range!.minRow).toBe(2);
    expect(range!.minCol).toBe(1);
    expect(range!.maxCol).toBe(11);
    expect(range!.maxRow).toBeGreaterThanOrEqual(20);
  });

  it('keeps an offset small range at 100% zoom and centers it in the viewport', () => {
    const wb = makeWorkbook();
    const ws = getSheet(wb);
    setCell(ws, 30, 10, { value: 'TopLeft', type: 'string' });
    setCell(ws, 35, 13, { value: 'BottomRight', type: 'string' });

    const fit = computeFitUsedSheetLayout({
      worksheet: ws,
      viewportWidth: 1000,
      viewportHeight: 600,
      showHeadings: true,
    });
    expect(fit.zoom).toBe(1);
    expect(fit.scrollLeft).toBeGreaterThan(0);
    expect(fit.scrollTop).toBeGreaterThan(0);

    const colLayout = buildAxisLayout(14, (c) => getColWidthPx(ws, c, 1));
    const rowLayout = buildAxisLayout(36, (r) => getRowHeightPx(ws, r, 1));
    const availW = 1000 - 46;
    const availH = 600 - 24;
    const expectedCenterX = (colLayout.offsets[10] + colLayout.offsets[14]) / 2;
    const expectedCenterY = (rowLayout.offsets[30] + rowLayout.offsets[36]) / 2;
    expect(fit.scrollLeft).toBe(Math.round(expectedCenterX - availW / 2));
    expect(fit.scrollTop).toBe(Math.round(expectedCenterY - availH / 2));
  });

  it('scales down a wide/tall used range into [0.25, 1] so it fits the viewport', () => {
    const wb = makeWorkbook();
    const ws = getSheet(wb);
    setCell(ws, 0, 0, { value: 'A1', type: 'string' });
    setCell(ws, 19, 15, { value: 'P20', type: 'string' });

    const fit = computeFitUsedSheetLayout({
      worksheet: ws,
      viewportWidth: 800,
      viewportHeight: 500,
      showHeadings: true,
    });
    expect(fit.zoom).toBeLessThan(1);
    expect(fit.zoom).toBeGreaterThanOrEqual(0.25);

    const rowLayout = buildAxisLayout(20, (r) => getRowHeightPx(ws, r, fit.zoom));
    const colLayout = buildAxisLayout(16, (c) => getColWidthPx(ws, c, fit.zoom));
    expect(colLayout.totalSize).toBeLessThanOrEqual(800 - 46);
    expect(rowLayout.totalSize).toBeLessThanOrEqual(500 - 24);
  });

  it('clamps zoom to 0.25 for very large used ranges and aligns near the top-left of used space', () => {
    const wb = makeWorkbook();
    const ws = getSheet(wb);
    setCell(ws, 10, 5, { value: 'Start', type: 'string' });
    setCell(ws, 250, 80, { value: 'FarEnd', type: 'string' });

    const fit = computeFitUsedSheetLayout({
      worksheet: ws,
      viewportWidth: 700,
      viewportHeight: 450,
      showHeadings: true,
    });
    expect(fit.zoom).toBe(0.25);
    const colLayout = buildAxisLayout(81, (c) => getColWidthPx(ws, c, 0.25));
    const rowLayout = buildAxisLayout(251, (r) => getRowHeightPx(ws, r, 0.25));
    expect(fit.scrollLeft).toBeGreaterThan(0);
    expect(fit.scrollLeft).toBeLessThanOrEqual(colLayout.offsets[5]);
    expect(fit.scrollTop).toBeGreaterThan(0);
    expect(fit.scrollTop).toBeLessThanOrEqual(rowLayout.offsets[10]);
  });

  it('accounts for frozen rows and columns when centering used cells', () => {
    const wb = makeWorkbook();
    const ws = getSheet(wb);
    ws.frozenRows = 2;
    ws.frozenCols = 1;
    setCell(ws, 20, 8, { value: 'Data', type: 'string' });
    setCell(ws, 25, 11, { value: 'End', type: 'string' });

    const fit = computeFitUsedSheetLayout({
      worksheet: ws,
      viewportWidth: 900,
      viewportHeight: 550,
      showHeadings: true,
    });
    expect(fit.zoom).toBe(1);
    expect(fit.scrollLeft).toBeGreaterThan(0);
    expect(fit.scrollTop).toBeGreaterThan(0);

    const colLayout = buildAxisLayout(12, (c) => getColWidthPx(ws, c, 1));
    const frozenW = colLayout.offsets[1];
    const usedLeftInScroll = colLayout.offsets[8] - frozenW;
    const usedRightInScroll = colLayout.offsets[12] - frozenW;
    const availScrollW = 900 - (46 + frozenW);
    expect(fit.scrollLeft).toBeLessThanOrEqual(usedLeftInScroll);
    expect(fit.scrollLeft + availScrollW).toBeGreaterThanOrEqual(usedRightInScroll);
  });
});
