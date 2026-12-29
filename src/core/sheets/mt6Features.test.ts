import { afterEach, describe, expect, it, vi } from 'vitest';
import { createSetDrawingsCommand } from './commandStack';
import {
  buildLineDrawingShapeFromPoints,
  pxToDrawingCellPoint,
  resolveDrawingShapeCoords,
} from './drawingLayout';
import {
  fetchGoogleSheetAsXlsx,
  parseGoogleSheetsUrl,
} from './formats/googleSheets';
import {
  buildWorksheetPrintPlan,
  exportWorkbookToPdf,
  renderWorksheetTileToSvgString,
} from './formats/print/sheetPrint';
import { readXlsxBytes } from './formats/xlsx/reader';
import { writeXlsxBytes } from './formats/xlsx/writer';
import { createEmptyWorkbook } from './workbookFactory';
import { useSheetStore } from '@/store/useSheetStore';

describe('MT6 Google Sheets, Print/PDF, AutoSave & Interactive Lines', () => {
  afterEach(() => {
    vi.restoreAllMocks();
    useSheetStore.setState({
      openWorkbooks: [],
      activeWorkbookId: undefined,
      hasOpenWorkbook: false,
      pendingCloseWorkbookId: null,
      drawingToolMode: 'select',
      selectedDrawingId: null,
    });
  });

  it('parses Google Sheets URLs with optional gid and rejects invalid URLs', () => {
    const parsed1 = parseGoogleSheetsUrl(
      'https://docs.google.com/spreadsheets/d/1BxiMVs0XRA5nFMdKvBdBZjgmUUqptlbs74OgvE2upms/edit#gid=12345',
    );
    expect(parsed1).toMatchObject({
      spreadsheetId: '1BxiMVs0XRA5nFMdKvBdBZjgmUUqptlbs74OgvE2upms',
      gid: '12345',
      exportUrl:
        'https://docs.google.com/spreadsheets/d/1BxiMVs0XRA5nFMdKvBdBZjgmUUqptlbs74OgvE2upms/export?format=xlsx&gid=12345',
    });

    const parsed2 = parseGoogleSheetsUrl(
      'https://docs.google.com/spreadsheets/d/abcDEF_123-456/view?gid=99',
    );
    expect(parsed2).toMatchObject({
      spreadsheetId: 'abcDEF_123-456',
      gid: '99',
    });

    expect(parseGoogleSheetsUrl('https://example.com/sheet.xlsx')).toBeNull();
    expect(parseGoogleSheetsUrl('not a url')).toBeNull();
  });

  it('fetches public Google Sheet as xlsx bytes and rejects private/HTML responses', async () => {
    const wb = createEmptyWorkbook('GoogleTest.xlsx');
    wb.sheets[0].cells['0:0'] = { type: 'string', value: 'Hello Google' };
    const validXlsx = await writeXlsxBytes(wb);

    vi.stubGlobal(
      'fetch',
      vi.fn(async () =>
        new Response(new Uint8Array(validXlsx), {
          status: 200,
          headers: {
            'Content-Disposition': 'attachment; filename="Q4_Budget.xlsx"',
          },
        }),
      ),
    );

    const ok = await fetchGoogleSheetAsXlsx(
      'https://docs.google.com/spreadsheets/d/1BxiMVs0XRA5nFMdKvBdBZjgmUUqptlbs74OgvE2upms/edit',
    );
    expect(ok.fileName).toBe('Q4_Budget.xlsx');
    expect(ok.bytes[0]).toBe(0x50);
    expect(ok.bytes[1]).toBe(0x4b);

    vi.stubGlobal(
      'fetch',
      vi.fn(async () => new Response('Forbidden', { status: 403 })),
    );
    await expect(
      fetchGoogleSheetAsXlsx(
        'https://docs.google.com/spreadsheets/d/1BxiMVs0XRA5nFMdKvBdBZjgmUUqptlbs74OgvE2upms/edit',
      ),
    ).rejects.toThrow(/public|403/i);

    vi.stubGlobal(
      'fetch',
      vi.fn(async () => new Response('<html>Sign in</html>', { status: 200 })),
    );
    await expect(
      fetchGoogleSheetAsXlsx(
        'https://docs.google.com/spreadsheets/d/1BxiMVs0XRA5nFMdKvBdBZjgmUUqptlbs74OgvE2upms/edit',
      ),
    ).rejects.toThrow(/XLSX/i);
  });

  it('builds worksheet print plans, renders SVG tiles with lines, and exports PDF bytes', async () => {
    const wb = createEmptyWorkbook('PrintTest.xlsx');
    const ws = wb.sheets[0];
    ws.cells['0:0'] = { type: 'string', value: 'Item' };
    ws.cells['0:1'] = { type: 'string', value: 'Amount' };
    ws.cells['1:0'] = { type: 'string', value: 'Widget' };
    ws.cells['1:1'] = { type: 'number', value: 42 };
    ws.printSetup = {
      ...ws.printSetup,
      orientation: 'landscape',
      gridLines: true,
      headings: true,
      fitToWidth: 1,
      fitToHeight: 1,
    };

    const rowOffsets = [0, 20, 40, 60];
    const colOffsets = [0, 80, 160, 240];
    const line = buildLineDrawingShapeFromPoints({
      id: 'line-1',
      sxPx: 10,
      syPx: 10,
      exPx: 140,
      eyPx: 35,
      rowOffsets,
      colOffsets,
      rowCount: 100,
      colCount: 26,
      defaultRowHeightPx: 20,
      defaultColWidthPx: 80,
      zoom: 1,
      color: '#DC2626',
      widthPt: 2,
      name: 'Diagonal Line',
    });
    ws.drawings = [line];

    const plan = buildWorksheetPrintPlan(ws);
    expect(plan.orientation).toBe('landscape');
    expect(plan.paperWidthIn).toBeGreaterThan(plan.paperHeightIn);
    expect(plan.tiles.length).toBeGreaterThanOrEqual(1);

    const svg = renderWorksheetTileToSvgString(wb, ws, plan, plan.tiles[0]);
    expect(svg).toContain('<svg');
    expect(svg).toContain('Widget');
    expect(svg).toContain('#DC2626');

    const pdfBytes = await exportWorkbookToPdf(wb);
    const header = new TextDecoder().decode(pdfBytes.slice(0, 5));
    expect(header).toBe('%PDF-');
  });

  it('supports zero margins, horizontal/vertical centering, print selection, and OOXML round-trip', async () => {
    const wb = createEmptyWorkbook('PrintOptions.xlsx');
    const ws = wb.sheets[0];
    ws.cells['0:0'] = { type: 'string', value: 'OutsideA1' };
    ws.cells['1:1'] = { type: 'string', value: 'InsideB2' };
    ws.cells['2:2'] = { type: 'string', value: 'InsideC3' };
    ws.printSetup = {
      orientation: 'portrait',
      paperSize: 1,
      marginTop: 0,
      marginBottom: 0,
      marginLeft: 0,
      marginRight: 0,
      horizontalCentered: true,
      verticalCentered: true,
      fitToWidth: 1,
      fitToHeight: 1,
    };

    const plan = buildWorksheetPrintPlan(ws, {
      printScope: 'selection',
      selectionRange: { startRow: 1, startCol: 1, endRow: 2, endCol: 2 },
    });
    expect(plan.printableWidthIn).toBe(plan.paperWidthIn);
    expect(plan.printableHeightIn).toBe(plan.paperHeightIn);
    expect(plan.horizontalCentered).toBe(true);
    expect(plan.verticalCentered).toBe(true);
    expect(plan.usedRange).toEqual({
      startRow: 1,
      startCol: 1,
      endRow: 2,
      endCol: 2,
    });

    const svg = renderWorksheetTileToSvgString(wb, ws, plan, plan.tiles[0]);
    expect(svg).toContain('InsideB2');
    expect(svg).not.toContain('OutsideA1');
    expect(svg).toContain('<g transform="translate(');

    const bytes = await writeXlsxBytes(wb);
    const reloaded = await readXlsxBytes(bytes, 'PrintOptions.xlsx');
    expect(reloaded.sheets[0].printSetup?.horizontalCentered).toBe(true);
    expect(reloaded.sheets[0].printSetup?.verticalCentered).toBe(true);
    expect(reloaded.sheets[0].printSetup?.marginLeft).toBe(0);
  });

  it('creates, reverses, undoes, and round-trips interactive line shapes in .xlsx', async () => {
    const rowOffsets = [0, 20, 40, 60, 80];
    const colOffsets = [0, 80, 160, 240, 320];

    const pt = pxToDrawingCellPoint(100, 10, rowOffsets, colOffsets, 100, 26, 20, 80, 1);
    expect(pt.col).toBe(1);
    expect(pt.colOffEmu).toBeGreaterThan(0);

    // Draw bottom-right to top-left so flipH and flipV are both true
    const reversedLine = buildLineDrawingShapeFromPoints({
      id: 'rev-line',
      sxPx: 200,
      syPx: 60,
      exPx: 40,
      eyPx: 10,
      rowOffsets,
      colOffsets,
      rowCount: 100,
      colCount: 26,
      defaultRowHeightPx: 20,
      defaultColWidthPx: 80,
      zoom: 1,
      color: '#2563EB',
      widthPt: 1.5,
      tailEnd: { type: 'triangle' },
    });
    expect(reversedLine.flipH).toBe(true);
    expect(reversedLine.flipV).toBe(true);

    const coords = resolveDrawingShapeCoords(
      reversedLine,
      rowOffsets,
      colOffsets,
      100,
      26,
      20,
      80,
      1,
    );
    expect(coords.isLine).toBe(true);
    expect(Math.round(coords.sx)).toBe(200);
    expect(Math.round(coords.sy)).toBe(60);
    expect(Math.round(coords.ex)).toBe(40);
    expect(Math.round(coords.ey)).toBe(10);

    const wb = createEmptyWorkbook('LineRoundTrip.xlsx');
    const sheetId = wb.sheets[0].id;
    const cmd = createSetDrawingsCommand(sheetId, [reversedLine], 'Draw line');
    const afterDo = cmd.execute(wb);
    expect(afterDo.sheets[0].drawings).toHaveLength(1);
    expect(afterDo.sheets[0].drawingsDirty).toBe(true);

    const afterUndo = cmd.undo(afterDo);
    expect(afterUndo.sheets[0].drawings ?? []).toHaveLength(0);

    const xlsxBytes = await writeXlsxBytes(afterDo);
    const reloaded = await readXlsxBytes(xlsxBytes, 'LineRoundTrip.xlsx');
    expect(reloaded.sheets[0].drawings?.length).toBe(1);
    expect(reloaded.sheets[0].drawings?.[0].stroke?.color).toBe('#2563EB');
    expect(reloaded.sheets[0].drawings?.[0].flipH).toBe(true);
    expect(reloaded.sheets[0].drawings?.[0].flipV).toBe(true);
  });

  it('manages store line editing and save-before-close workbook prompts', () => {
    const store = useSheetStore.getState();
    const wbId = store.newWorkbook('StoreTest.xlsx');

    // Clean workbook closes immediately without prompt
    const cleanId = useSheetStore.getState().newWorkbook('Clean.xlsx');
    useSheetStore.getState().requestCloseWorkbook(cleanId);
    expect(useSheetStore.getState().openWorkbooks.some((w) => w.id === cleanId)).toBe(false);

    // Dirty workbook via addDrawingShape prompts on close
    useSheetStore.getState().switchWorkbook(wbId);
    const line = buildLineDrawingShapeFromPoints({
      id: 'store-line-1',
      sxPx: 10,
      syPx: 10,
      exPx: 120,
      eyPx: 50,
      rowOffsets: [0, 20, 40, 60],
      colOffsets: [0, 80, 160, 240],
      rowCount: 100,
      colCount: 26,
      defaultRowHeightPx: 20,
      defaultColWidthPx: 80,
      zoom: 1,
    });
    useSheetStore.getState().addDrawingShape(line);
    expect(useSheetStore.getState().selectedDrawingId).toBe('store-line-1');
    expect(useSheetStore.getState().drawingToolMode).toBe('select');

    useSheetStore.getState().updateDrawingShape('store-line-1', (prev) => ({
      ...prev,
      stroke: { ...(prev.stroke ?? {}), color: '#16A34A', widthEmu: 3 * 12700 },
    }));
    const sessionAfterEdit = useSheetStore
      .getState()
      .openWorkbooks.find((w) => w.id === wbId);
    expect(sessionAfterEdit?.hasUnsavedChanges).toBe(true);
    expect(sessionAfterEdit?.workbook.sheets[0].drawings?.[0].stroke?.color).toBe('#16A34A');

    useSheetStore.getState().requestCloseWorkbook(wbId);
    expect(useSheetStore.getState().pendingCloseWorkbookId).toBe(wbId);
    useSheetStore.getState().cancelCloseWorkbook();
    expect(useSheetStore.getState().pendingCloseWorkbookId).toBeNull();

    useSheetStore.getState().deleteDrawingShape('store-line-1');
    expect(useSheetStore.getState().selectedDrawingId).toBeNull();
  });
});
