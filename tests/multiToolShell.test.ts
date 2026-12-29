import { afterEach, describe, expect, it } from 'vitest';
import { createDocument } from '@/core/document/factory';
import { writeVsdx } from '@/core/formats/vsdx/writer';
import { useEditorStore } from '@/store/useEditorStore';
import { useSheetStore } from '@/store/useSheetStore';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';
import {
  classifyFileKind,
  detectWorkbookSourceFormat,
  isSpreadsheetFileName,
  isVisioFileName,
} from '@/utils/fileClassification';
import {
  clearAllDocumentFileHandles,
  clearDocumentFileHandle,
  getDocumentFileHandle,
  setDocumentFileHandle,
  type FileSystemFileHandleLike,
} from '@/utils/fileSystemAccess';
import { resolveShellTheme } from '@/utils/shellTheme';

function createMockHandle(name: string): FileSystemFileHandleLike {
  return {
    kind: 'file',
    name,
    getFile: async () => new File([], name),
    createWritable: async () => ({
      write: async () => undefined,
      close: async () => undefined,
    }),
  };
}

function resetAllStores(): void {
  const editorDocs = [...useEditorStore.getState().openDocuments];
  for (const session of editorDocs) {
    useEditorStore.getState().closeDocument(session.id);
  }
  useSheetStore.getState().resetStore();
  clearAllDocumentFileHandles();
  useWorkspaceStore.setState({
    activeMode: 'visio',
    layoutMode: 'standard',
    activePane: 'visio',
    tabOrder: [],
    showSheetInspectorPane: false,
  });
}

afterEach(() => {
  resetAllStores();
});

describe('fileClassification', () => {
  it('classifies Visio, Spreadsheet, and unknown extensions case-insensitively', () => {
    expect(isVisioFileName('architecture.vsdx')).toBe(true);
    expect(isVisioFileName('LEGACY.VSD')).toBe(true);
    expect(isVisioFileName('Stencil.vssx')).toBe(true);
    expect(isVisioFileName('Macro.VSDM')).toBe(true);
    expect(isVisioFileName('budget.xlsx')).toBe(false);

    expect(isSpreadsheetFileName('budget.xlsx')).toBe(true);
    expect(isSpreadsheetFileName('MACRO.XLSM')).toBe(true);
    expect(isSpreadsheetFileName('legacy.xls')).toBe(true);
    expect(isSpreadsheetFileName('calc.ods')).toBe(true);
    expect(isSpreadsheetFileName('data.csv')).toBe(true);
    expect(isSpreadsheetFileName('table.TSV')).toBe(true);
    expect(isSpreadsheetFileName('diagram.vsdx')).toBe(false);

    expect(classifyFileKind('Network.VSDX')).toBe('visio');
    expect(classifyFileKind('Report.XLSX')).toBe('sheet');
    expect(classifyFileKind('LegacySheet.XLS')).toBe('sheet');
    expect(classifyFileKind('README.md')).toBe('unknown');
    expect(classifyFileKind('noext')).toBe('unknown');
  });

  it('detects workbook source formats accurately', () => {
    expect(detectWorkbookSourceFormat('a.xlsx')).toBe('xlsx');
    expect(detectWorkbookSourceFormat('a.XLSM')).toBe('xlsm');
    expect(detectWorkbookSourceFormat('a.xls')).toBe('xls');
    expect(detectWorkbookSourceFormat('a.ods')).toBe('ods');
    expect(detectWorkbookSourceFormat('a.csv')).toBe('csv');
    expect(detectWorkbookSourceFormat('a.tsv')).toBe('tsv');
    expect(detectWorkbookSourceFormat('Untitled')).toBe('new');
  });
});

describe('useSheetStore lifecycle', () => {
  it('creates, opens, switches, edits worksheets, clamps zoom, and closes workbooks', async () => {
    const sheets = useSheetStore.getState();
    expect(sheets.hasOpenWorkbook).toBe(false);

    const id1 = sheets.newWorkbook('Budget.xlsx');
    expect(useSheetStore.getState().hasOpenWorkbook).toBe(true);
    expect(useSheetStore.getState().activeWorkbookId).toBe(id1);

    const wb1 = useSheetStore.getState().openWorkbooks.find((w) => w.id === id1);
    expect(wb1?.workbook.metadata.fileName).toBe('Budget.xlsx');
    expect(wb1?.workbook.sheets).toHaveLength(1);
    const firstSheetId = wb1!.workbook.sheets[0].id;

    // Worksheet management
    const addedSheetId = useSheetStore.getState().addWorksheet();
    expect(useSheetStore.getState().openWorkbooks[0].workbook.sheets).toHaveLength(2);
    useSheetStore.getState().renameWorksheet(addedSheetId, 'Summary');
    expect(
      useSheetStore
        .getState()
        .openWorkbooks[0].workbook.sheets.find((s) => s.id === addedSheetId)?.name,
    ).toBe('Summary');
    useSheetStore.getState().setActiveSheet(firstSheetId);
    expect(useSheetStore.getState().openWorkbooks[0].activeSheetId).toBe(firstSheetId);
    useSheetStore.getState().deleteWorksheet(addedSheetId);
    expect(useSheetStore.getState().openWorkbooks[0].workbook.sheets).toHaveLength(1);
    // Deleting the sole remaining sheet is a no-op
    useSheetStore.getState().deleteWorksheet(firstSheetId);
    expect(useSheetStore.getState().openWorkbooks[0].workbook.sheets).toHaveLength(1);

    // Zoom clamping & per-workbook preservation
    useSheetStore.getState().setZoom(10);
    expect(useSheetStore.getState().zoom).toBe(4);
    useSheetStore.getState().setZoom(0.01);
    expect(useSheetStore.getState().zoom).toBe(0.25);
    useSheetStore.getState().setZoom(1.5);
    expect(useSheetStore.getState().zoom).toBe(1.5);

    const id2 = await useSheetStore
      .getState()
      .openWorkbookBytes(new Uint8Array([1, 2, 3, 4]), 'Macros.xlsm');
    expect(useSheetStore.getState().activeWorkbookId).toBe(id2);
    expect(useSheetStore.getState().zoom).toBe(1);
    const wb2 = useSheetStore.getState().openWorkbooks.find((w) => w.id === id2);
    expect(wb2?.workbook.metadata.sourceFormat).toBe('xlsm');
    expect(wb2?.workbook.metadata.hasMacros).toBe(true);

    // Switching back restores wb1 zoom
    useSheetStore.getState().switchWorkbook(id1);
    expect(useSheetStore.getState().activeWorkbookId).toBe(id1);
    expect(useSheetStore.getState().zoom).toBe(1.5);

    // Close active & remaining workbook
    useSheetStore.getState().closeWorkbook(id1);
    expect(useSheetStore.getState().activeWorkbookId).toBe(id2);
    useSheetStore.getState().closeWorkbook(id2);
    expect(useSheetStore.getState().hasOpenWorkbook).toBe(false);
    expect(useSheetStore.getState().openWorkbooks).toHaveLength(0);
  });
});

describe('useWorkspaceStore multi-tool coordination', () => {
  it('syncs tabOrder across Visio and Sheets, switches modes, and handles close fallbacks', () => {
    const visioId = useWorkspaceStore.getState().createNewVisioDocument('blank');
    expect(useWorkspaceStore.getState().activeMode).toBe('visio');
    expect(useWorkspaceStore.getState().tabOrder).toEqual([{ kind: 'visio', id: visioId }]);

    const sheetId = useWorkspaceStore.getState().createNewSpreadsheet('Metrics.xlsx');
    expect(useWorkspaceStore.getState().activeMode).toBe('sheet');
    expect(useWorkspaceStore.getState().tabOrder).toEqual([
      { kind: 'visio', id: visioId },
      { kind: 'sheet', id: sheetId },
    ]);

    useWorkspaceStore.getState().activateVisioDocument(visioId);
    expect(useWorkspaceStore.getState().activeMode).toBe('visio');
    expect(useEditorStore.getState().activeDocumentId).toBe(visioId);

    // Closing the active Visio tab directly in useEditorStore auto-switches to Sheet
    useEditorStore.getState().closeDocument(visioId);
    expect(useWorkspaceStore.getState().tabOrder).toEqual([{ kind: 'sheet', id: sheetId }]);
    expect(useWorkspaceStore.getState().activeMode).toBe('sheet');

    // Closing the last Sheet returns to an empty workspace
    useSheetStore.getState().closeWorkbook(sheetId);
    expect(useWorkspaceStore.getState().tabOrder).toEqual([]);
    expect(useEditorStore.getState().hasOpenDocument).toBe(false);
    expect(useSheetStore.getState().hasOpenWorkbook).toBe(false);
  });

  it('routes openAnyFileBytes to the correct store for .xlsx, .xls, .csv, and .vsdx', async () => {
    const xlsxRes = await useWorkspaceStore
      .getState()
      .openAnyFileBytes(new Uint8Array([1, 2, 3]), 'Q1.xlsx');
    expect(xlsxRes.kind).toBe('sheet');
    expect(useWorkspaceStore.getState().activeMode).toBe('sheet');

    const xlsRes = await useWorkspaceStore
      .getState()
      .openAnyFileBytes(new Uint8Array([4, 5, 6]), 'Legacy97.xls');
    expect(xlsRes.kind).toBe('sheet');

    const csvRes = await useWorkspaceStore
      .getState()
      .openAnyFileBytes(new TextEncoder().encode('a,b\n1,2'), 'Export.csv');
    expect(csvRes.kind).toBe('sheet');
    expect(useSheetStore.getState().openWorkbooks).toHaveLength(3);

    const blankDoc = createDocument();
    blankDoc.metadata.fileName = 'Floor.vsdx';
    const vsdxBytes = await writeVsdx(blankDoc);
    const vsdxRes = await useWorkspaceStore.getState().openAnyFileBytes(vsdxBytes, 'Floor.vsdx');
    expect(vsdxRes.kind).toBe('visio');
    expect(useWorkspaceStore.getState().activeMode).toBe('visio');
    expect(useEditorStore.getState().hasOpenDocument).toBe(true);
    expect(useWorkspaceStore.getState().tabOrder).toHaveLength(4);

    const unknownRes = await useWorkspaceStore
      .getState()
      .openAnyFileBytes(new Uint8Array([0]), 'notes.txt');
    expect(unknownRes.kind).toBe('unknown');
  });
});

describe('fileSystemAccess per-document handle registry', () => {
  it('stores, retrieves, clears individual handles, and auto-clears on document/workbook close', async () => {
    const h1 = createMockHandle('one.xlsx');
    const h2 = createMockHandle('two.vsdx');

    setDocumentFileHandle('manual-id', h1);
    expect(getDocumentFileHandle('manual-id')).toBe(h1);
    clearDocumentFileHandle('manual-id');
    expect(getDocumentFileHandle('manual-id')).toBeNull();

    const sheetRes = await useWorkspaceStore
      .getState()
      .openAnyFileBytes(new Uint8Array([1, 2]), 'one.xlsx', h1);
    expect(sheetRes.id).toBeTruthy();
    expect(getDocumentFileHandle(sheetRes.id!)).toBe(h1);
    useSheetStore.getState().closeWorkbook(sheetRes.id!);
    expect(getDocumentFileHandle(sheetRes.id!)).toBeNull();

    const blankDoc = createDocument();
    const vsdxBytes = await writeVsdx(blankDoc);
    const visioRes = await useWorkspaceStore
      .getState()
      .openAnyFileBytes(vsdxBytes, 'two.vsdx', h2);
    expect(visioRes.id).toBeTruthy();
    expect(getDocumentFileHandle(visioRes.id!)).toBe(h2);
    useEditorStore.getState().closeDocument(visioRes.id!);
    expect(getDocumentFileHandle(visioRes.id!)).toBeNull();
  });
});

describe('resolveShellTheme', () => {
  it('returns neutral dark grey when nothing is open or in split-screen mode', () => {
    expect(
      resolveShellTheme({
        hasOpenVisio: false,
        hasOpenWorkbook: false,
        activeMode: 'visio',
        layoutMode: 'standard',
      }),
    ).toBe('neutral');

    expect(
      resolveShellTheme({
        hasOpenVisio: true,
        hasOpenWorkbook: false,
        activeMode: 'visio',
        layoutMode: 'standard',
      }),
    ).toBe('visio');

    expect(
      resolveShellTheme({
        hasOpenVisio: true,
        hasOpenWorkbook: true,
        activeMode: 'sheet',
        layoutMode: 'standard',
      }),
    ).toBe('sheet');

    expect(
      resolveShellTheme({
        hasOpenVisio: true,
        hasOpenWorkbook: true,
        activeMode: 'visio',
        layoutMode: 'split',
      }),
    ).toBe('neutral');

    expect(
      resolveShellTheme({
        hasOpenVisio: true,
        hasOpenWorkbook: true,
        activeMode: 'sheet',
        layoutMode: 'split',
      }),
    ).toBe('neutral');
  });
});
