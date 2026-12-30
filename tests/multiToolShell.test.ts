import * as CFB from 'cfb';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { createDocument } from '@/core/document/factory';
import { OpcPackage } from '@/core/formats/vsdx/opcPackage';
import { writeVsdx } from '@/core/formats/vsdx/writer';
import { writeXlsxBytes } from '@/core/sheets/formats/xlsx/writer';
import { createEmptyWorkbook } from '@/core/sheets/workbookFactory';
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

async function makeMinimalXlsxBytes(fileName = 'Book1.xlsx'): Promise<Uint8Array> {
  return writeXlsxBytes(createEmptyWorkbook(fileName, 'xlsx'), 'xlsx');
}

async function makeMinimalXlsmBytes(fileName = 'Macros.xlsm'): Promise<Uint8Array> {
  const baseBytes = await writeXlsxBytes(createEmptyWorkbook(fileName, 'xlsm'), 'xlsm');
  const pkg = await OpcPackage.fromBytes(baseBytes);
  pkg.setBinary('xl/vbaProject.bin', new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0x01, 0x02]));
  pkg.setOverrideContentType('/xl/vbaProject.bin', 'application/vnd.ms-office.vbaProject');
  pkg.addRelationship(
    'xl/workbook.xml',
    'http://schemas.microsoft.com/office/2006/relationships/vbaProject',
    'vbaProject.bin',
  );
  return pkg.toBytes();
}

function makeMinimalXlsBytes(): Uint8Array {
  const makeRec = (opcode: number, payload: Uint8Array): Uint8Array => {
    const out = new Uint8Array(4 + payload.length);
    const dv = new DataView(out.buffer);
    dv.setUint16(0, opcode, true);
    dv.setUint16(2, payload.length, true);
    out.set(payload, 4);
    return out;
  };
  const bof = (dt: number): Uint8Array => {
    const p = new Uint8Array(16);
    const dv = new DataView(p.buffer);
    dv.setUint16(0, 0x0600, true);
    dv.setUint16(2, dt, true);
    return makeRec(0x0809, p);
  };
  const eof = makeRec(0x000a, new Uint8Array(0));
  const sheetName = 'Sheet1';
  const bsPayload = new Uint8Array(6 + 2 + sheetName.length);
  bsPayload[6] = sheetName.length;
  bsPayload[7] = 0x00;
  for (let i = 0; i < sheetName.length; i += 1) bsPayload[8 + i] = sheetName.charCodeAt(i);
  const boundSheet = makeRec(0x0085, bsPayload);
  const globalsLen = 20 + boundSheet.length + eof.length;
  new DataView(boundSheet.buffer).setUint32(4, globalsLen, true);
  const wsBof = bof(0x0010);
  const wbBof = bof(0x0005);
  const stream = new Uint8Array(globalsLen + wsBof.length + eof.length);
  let pos = 0;
  for (const part of [wbBof, boundSheet, eof, wsBof, eof]) {
    stream.set(part, pos);
    pos += part.length;
  }
  const cfb = CFB.utils.cfb_new();
  CFB.utils.cfb_add(cfb, 'Workbook', stream);
  const out = CFB.write(cfb, { type: 'array' }) as Uint8Array | number[];
  return out instanceof Uint8Array ? out : new Uint8Array(out);
}

function resetAllStores(): void {
  const editorDocs = [...useEditorStore.getState().openDocuments];
  for (const session of editorDocs) {
    useEditorStore.getState().closeDocument(session.id);
  }
  useSheetStore.getState().resetStore();
  clearAllDocumentFileHandles();
  useEditorStore.setState({ showStencilPane: true, showInspectorPane: true });
  useWorkspaceStore.setState({
    activeMode: 'visio',
    layoutMode: 'standard',
    activePane: 'visio',
    tabOrder: [],
    showSheetInspectorPane: false,
    savedStandardPanels: null,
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

    const xlsmBytes = await makeMinimalXlsmBytes('Macros.xlsm');
    const id2 = await useSheetStore
      .getState()
      .openWorkbookBytes(xlsmBytes, 'Macros.xlsm');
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
    const xlsxBytes = await makeMinimalXlsxBytes('Q1.xlsx');
    const xlsxRes = await useWorkspaceStore
      .getState()
      .openAnyFileBytes(xlsxBytes, 'Q1.xlsx');
    expect(xlsxRes.kind).toBe('sheet');
    expect(useWorkspaceStore.getState().activeMode).toBe('sheet');

    const xlsBytes = makeMinimalXlsBytes();
    const xlsRes = await useWorkspaceStore
      .getState()
      .openAnyFileBytes(xlsBytes, 'Legacy97.xls');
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

    const oneXlsxBytes = await makeMinimalXlsxBytes('one.xlsx');
    const sheetRes = await useWorkspaceStore
      .getState()
      .openAnyFileBytes(oneXlsxBytes, 'one.xlsx', h1);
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

describe('useWorkspaceStore split-screen mode (MT7)', () => {
  beforeEach(() => {
    useWorkspaceStore.setState({
      layoutMode: 'standard',
      splitRatio: 0.7,
      activePane: 'visio',
      activeMode: 'visio',
    });
  });

  it('defaults to standard layout and 70:30 splitRatio, toggling cleanly to split and back', () => {
    const ws = useWorkspaceStore.getState();
    expect(ws.layoutMode).toBe('standard');
    expect(ws.splitRatio).toBe(0.7);

    ws.toggleSplitMode();
    expect(useWorkspaceStore.getState().layoutMode).toBe('split');

    ws.toggleSplitMode();
    expect(useWorkspaceStore.getState().layoutMode).toBe('standard');
  });

  it('clamps splitRatio between 0.2 and 0.85 and switches activePane/activeMode on focusPane', () => {
    const ws = useWorkspaceStore.getState();
    ws.setLayoutMode('split');
    ws.setSplitRatio(0.05);
    expect(useWorkspaceStore.getState().splitRatio).toBe(0.2);

    ws.setSplitRatio(0.95);
    expect(useWorkspaceStore.getState().splitRatio).toBe(0.85);

    ws.setSplitRatio(0.65);
    expect(useWorkspaceStore.getState().splitRatio).toBe(0.65);

    ws.focusPane('sheet');
    expect(useWorkspaceStore.getState().activePane).toBe('sheet');
    expect(useWorkspaceStore.getState().activeMode).toBe('sheet');

    ws.focusPane('visio');
    expect(useWorkspaceStore.getState().activePane).toBe('visio');
    expect(useWorkspaceStore.getState().activeMode).toBe('visio');
  });

  it('closes side panels on entering split mode, allows independent toggling, and restores standard state on exit', () => {
    useEditorStore.setState({ showStencilPane: true, showInspectorPane: true });
    useWorkspaceStore.setState({
      layoutMode: 'standard',
      showSheetInspectorPane: true,
      savedStandardPanels: null,
    });

    // Enter split mode: all panels collapse by default, previous state saved
    useWorkspaceStore.getState().toggleSplitMode();
    expect(useWorkspaceStore.getState().layoutMode).toBe('split');
    expect(useEditorStore.getState().showStencilPane).toBe(false);
    expect(useEditorStore.getState().showInspectorPane).toBe(false);
    expect(useWorkspaceStore.getState().showSheetInspectorPane).toBe(false);
    expect(useWorkspaceStore.getState().savedStandardPanels).toEqual({
      showStencilPane: true,
      showInspectorPane: true,
      showSheetInspectorPane: true,
    });

    // Re-calling setLayoutMode('split') is a no-op and preserves saved state
    useEditorStore.getState().toggleViewOption('showStencilPane');
    useWorkspaceStore.getState().setLayoutMode('split');
    expect(useEditorStore.getState().showStencilPane).toBe(true);
    expect(useWorkspaceStore.getState().savedStandardPanels).toEqual({
      showStencilPane: true,
      showInspectorPane: true,
      showSheetInspectorPane: true,
    });

    // Toggle all three panels independently while in split mode
    useEditorStore.getState().toggleViewOption('showInspectorPane');
    useWorkspaceStore.getState().toggleSheetInspectorPane();
    expect(useEditorStore.getState().showStencilPane).toBe(true);
    expect(useEditorStore.getState().showInspectorPane).toBe(true);
    expect(useWorkspaceStore.getState().showSheetInspectorPane).toBe(true);

    useEditorStore.getState().toggleViewOption('showStencilPane');
    expect(useEditorStore.getState().showStencilPane).toBe(false);
    expect(useEditorStore.getState().showInspectorPane).toBe(true);
    expect(useWorkspaceStore.getState().showSheetInspectorPane).toBe(true);

    // Exit split mode: restores saved standard state and clears snapshot
    useWorkspaceStore.getState().toggleSplitMode();
    expect(useWorkspaceStore.getState().layoutMode).toBe('standard');
    expect(useEditorStore.getState().showStencilPane).toBe(true);
    expect(useEditorStore.getState().showInspectorPane).toBe(true);
    expect(useWorkspaceStore.getState().showSheetInspectorPane).toBe(true);
    expect(useWorkspaceStore.getState().savedStandardPanels).toBeNull();

    // Mixed closed/open standard state is also restored accurately
    useEditorStore.setState({ showStencilPane: false, showInspectorPane: true });
    useWorkspaceStore.setState({ showSheetInspectorPane: false });
    useWorkspaceStore.getState().setLayoutMode('split');
    expect(useEditorStore.getState().showStencilPane).toBe(false);
    expect(useEditorStore.getState().showInspectorPane).toBe(false);
    expect(useWorkspaceStore.getState().showSheetInspectorPane).toBe(false);

    useEditorStore.getState().toggleViewOption('showStencilPane');
    useWorkspaceStore.getState().toggleSheetInspectorPane();
    useWorkspaceStore.getState().setLayoutMode('standard');
    expect(useEditorStore.getState().showStencilPane).toBe(false);
    expect(useEditorStore.getState().showInspectorPane).toBe(true);
    expect(useWorkspaceStore.getState().showSheetInspectorPane).toBe(false);
    expect(useWorkspaceStore.getState().savedStandardPanels).toBeNull();
  });
});
