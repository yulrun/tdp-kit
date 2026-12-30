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
import {
  clearSavedSplitAssignments,
  DEFAULT_USER_SETTINGS,
  loadSavedSplitAssignments,
  loadUserSettings,
  resetUserSettings,
  saveSavedSplitAssignments,
  saveUserSettings,
} from '@/utils/userSettingsStorage';

function createMemoryStorage(): Storage {
  const map = new Map<string, string>();
  return {
    get length() {
      return map.size;
    },
    clear: () => map.clear(),
    getItem: (key) => map.get(key) ?? null,
    key: (index) => Array.from(map.keys())[index] ?? null,
    removeItem: (key) => {
      map.delete(key);
    },
    setItem: (key, value) => {
      map.set(key, value);
    },
  };
}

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

describe('userSettingsStorage (per-user split preferences)', () => {
  it('defaults rememberSplitTabLayout to false and supports save, load, and reset', () => {
    const storage = createMemoryStorage();
    expect(loadUserSettings(storage)).toEqual(DEFAULT_USER_SETTINGS);
    expect(loadUserSettings(storage).rememberSplitTabLayout).toBe(false);

    saveUserSettings({ rememberSplitTabLayout: true }, storage);
    expect(loadUserSettings(storage).rememberSplitTabLayout).toBe(true);

    saveSavedSplitAssignments({ 'visio:1': 'right', 'sheet:2': 'left' }, storage);
    expect(loadSavedSplitAssignments(storage)).toEqual({
      'visio:1': 'right',
      'sheet:2': 'left',
    });

    clearSavedSplitAssignments(storage);
    expect(loadSavedSplitAssignments(storage)).toEqual({});

    saveSavedSplitAssignments({ 'visio:1': 'right' }, storage);
    resetUserSettings(storage);
    expect(loadUserSettings(storage)).toEqual(DEFAULT_USER_SETTINGS);
    expect(loadSavedSplitAssignments(storage)).toEqual({});
  });
});

describe('flexible standard split & document split screen', () => {
  const closeAllDocsAndWorkbooks = () => {
    for (const d of [...useEditorStore.getState().openDocuments]) {
      useEditorStore.getState().closeDocument(d.id);
    }
    for (const w of [...useSheetStore.getState().openWorkbooks]) {
      useSheetStore.getState().closeWorkbook(w.id);
    }
    useWorkspaceStore.getState().resetWorkspaceSettings();
    useWorkspaceStore.getState().exitSplitMode();
  };

  beforeEach(() => {
    closeAllDocsAndWorkbooks();
  });

  afterEach(() => {
    closeAllDocsAndWorkbooks();
  });

  it('defaults to Visio left and Sheets right, allows cross-pane dragging and reordering, and auto-exits when a pane empties', () => {
    const ws = useWorkspaceStore.getState();
    const v1 = ws.createNewVisioDocument('blank');
    const v2 = ws.createNewVisioDocument('blank');
    const s1 = ws.createNewSpreadsheet('BookA.xlsx');
    const s2 = ws.createNewSpreadsheet('BookB.xlsx');

    ws.enterStandardSplit();
    const entered = useWorkspaceStore.getState();
    expect(entered.layoutMode).toBe('split');
    expect(entered.splitKind).toBe('workspace');
    expect(entered.paneTabs.left).toEqual([
      { kind: 'visio', id: v1 },
      { kind: 'visio', id: v2 },
    ]);
    expect(entered.paneTabs.right).toEqual([
      { kind: 'sheet', id: s1 },
      { kind: 'sheet', id: s2 },
    ]);

    // Mix & match: move v2 to right, s1 to left
    useWorkspaceStore.getState().moveTabToPane({ kind: 'visio', id: v2 }, 'right', 0);
    useWorkspaceStore.getState().moveTabToPane({ kind: 'sheet', id: s1 }, 'left');
    expect(useWorkspaceStore.getState().paneTabs.left).toEqual([
      { kind: 'visio', id: v1 },
      { kind: 'sheet', id: s1 },
    ]);
    expect(useWorkspaceStore.getState().paneTabs.right).toEqual([
      { kind: 'visio', id: v2 },
      { kind: 'sheet', id: s2 },
    ]);

    // Intra-pane reorder on left
    useWorkspaceStore.getState().moveTabToPane({ kind: 'sheet', id: s1 }, 'left', 0);
    expect(useWorkspaceStore.getState().paneTabs.left).toEqual([
      { kind: 'sheet', id: s1 },
      { kind: 'visio', id: v1 },
    ]);

    // Closing the last tab of a previously populated pane auto-exits Split View
    useSheetStore.getState().closeWorkbook(s2);
    expect(useWorkspaceStore.getState().layoutMode).toBe('split');
    useEditorStore.getState().closeDocument(v2);
    expect(useWorkspaceStore.getState().layoutMode).toBe('standard');
  });

  it('auto-exits Standard Split View when dragging the last tab out of a pane leaves it empty', () => {
    const ws = useWorkspaceStore.getState();
    const v1 = ws.createNewVisioDocument('blank');
    const s1 = ws.createNewSpreadsheet('Solo.xlsx');

    ws.enterStandardSplit();
    expect(useWorkspaceStore.getState().paneTabs.left).toEqual([{ kind: 'visio', id: v1 }]);
    expect(useWorkspaceStore.getState().paneTabs.right).toEqual([{ kind: 'sheet', id: s1 }]);

    useWorkspaceStore.getState().moveTabToPane({ kind: 'sheet', id: s1 }, 'left');
    expect(useWorkspaceStore.getState().layoutMode).toBe('standard');
    expect(useWorkspaceStore.getState().activeMode).toBe('sheet');
  });

  it('resets custom tab layout when rememberSplitTabLayout is false and preserves it when true', () => {
    const ws = useWorkspaceStore.getState();
    const v1 = ws.createNewVisioDocument('blank');
    const s1 = ws.createNewSpreadsheet('Persist.xlsx');

    // Default: false -> does not remember
    expect(useWorkspaceStore.getState().rememberSplitTabLayout).toBe(false);
    ws.enterStandardSplit();
    // Move s1 to left and v1 to right (swap sides)
    ws.moveTabToPane({ kind: 'sheet', id: s1 }, 'left');
    // Since moving last tab auto-exits, add another sheet to test non-empty swap
    const s2 = ws.createNewSpreadsheet('Persist2.xlsx');
    ws.enterStandardSplit();
    ws.moveTabToPane({ kind: 'sheet', id: s1 }, 'left');
    ws.moveTabToPane({ kind: 'visio', id: v1 }, 'right');
    expect(useWorkspaceStore.getState().paneTabs.left).toEqual([{ kind: 'sheet', id: s1 }]);
    expect(useWorkspaceStore.getState().paneTabs.right).toHaveLength(2);
    expect(useWorkspaceStore.getState().paneTabs.right).toContainEqual({ kind: 'sheet', id: s2 });
    expect(useWorkspaceStore.getState().paneTabs.right).toContainEqual({ kind: 'visio', id: v1 });

    ws.exitSplitMode();
    ws.enterStandardSplit();
    // Because rememberSplitTabLayout is false, Visio returns to left and Sheets to right
    expect(useWorkspaceStore.getState().paneTabs.left).toEqual([{ kind: 'visio', id: v1 }]);
    expect(useWorkspaceStore.getState().paneTabs.right.map((t) => t.kind)).toEqual([
      'sheet',
      'sheet',
    ]);

    // Now enable rememberSplitTabLayout
    ws.setRememberSplitTabLayout(true);
    ws.moveTabToPane({ kind: 'sheet', id: s1 }, 'left');
    ws.moveTabToPane({ kind: 'visio', id: v1 }, 'right');
    ws.exitSplitMode();
    ws.enterStandardSplit();
    expect(useWorkspaceStore.getState().paneTabs.left).toEqual([{ kind: 'sheet', id: s1 }]);
    expect(useWorkspaceStore.getState().paneTabs.right).toHaveLength(2);
    expect(useWorkspaceStore.getState().paneTabs.right).toContainEqual({ kind: 'sheet', id: s2 });
    expect(useWorkspaceStore.getState().paneTabs.right).toContainEqual({ kind: 'visio', id: v1 });

    // Resetting workspace settings clears remembered state
    ws.resetWorkspaceSettings();
    expect(useWorkspaceStore.getState().rememberSplitTabLayout).toBe(false);
    ws.exitSplitMode();
    ws.enterStandardSplit();
    expect(useWorkspaceStore.getState().paneTabs.left).toEqual([{ kind: 'visio', id: v1 }]);
  });

  it('supports Visio Document Split Screen with opposite-pane lock and auto-exit invariants', () => {
    const ws = useWorkspaceStore.getState();
    const docId = ws.createNewVisioDocument('blank');

    // Rejects when drawing has only 1 page
    expect(useEditorStore.getState().doc.pages.length).toBe(1);
    expect(ws.enterDocumentSplit()).toBe(false);
    expect(useWorkspaceStore.getState().layoutMode).toBe('standard');

    // Add 2nd and 3rd pages
    useEditorStore.getState().addPage({ name: 'Page-2' });
    useEditorStore.getState().addPage({ name: 'Page-3' });
    const [p1, p2, p3] = useEditorStore.getState().doc.pages.map((p) => p.id);
    useEditorStore.getState().setActivePage(p1);

    expect(ws.enterDocumentSplit()).toBe(true);
    const st = useWorkspaceStore.getState();
    expect(st.layoutMode).toBe('split');
    expect(st.splitKind).toBe('document');
    expect(st.documentSplitRatio).toBe(0.5);
    expect(st.documentSplitTarget).toEqual({ kind: 'visio', id: docId });
    expect(st.documentSplitPages).toEqual({ left: p1, right: p2 });

    // Rejects opening opposite pane's page
    expect(ws.setDocumentSplitPage('left', p2)).toBe(false);
    expect(ws.setDocumentSplitPage('right', p1)).toBe(false);
    expect(useWorkspaceStore.getState().documentSplitPages).toEqual({ left: p1, right: p2 });

    // Switching right pane to 3rd page succeeds & focuses right pane
    expect(ws.setDocumentSplitPage('right', p3)).toBe(true);
    expect(useWorkspaceStore.getState().documentSplitPages).toEqual({ left: p1, right: p3 });
    expect(useWorkspaceStore.getState().focusedPane).toBe('right');

    // Deleting pages until < 2 auto-exits Document Split
    useEditorStore.getState().deletePage(p3);
    expect(useWorkspaceStore.getState().layoutMode).toBe('split');
    expect(useWorkspaceStore.getState().documentSplitPages.right).toBe(p2);

    useEditorStore.getState().deletePage(p2);
    expect(useWorkspaceStore.getState().layoutMode).toBe('standard');

    // Closing target doc also auto-exits
    useEditorStore.getState().addPage({ name: 'Page-B' });
    expect(useWorkspaceStore.getState().enterDocumentSplit()).toBe(true);
    useEditorStore.getState().closeDocument(docId);
    expect(useWorkspaceStore.getState().layoutMode).toBe('standard');
  });

  it('supports Sheets Document Split Screen with opposite-pane lock and auto-exit invariants', () => {
    const ws = useWorkspaceStore.getState();
    const wbId = ws.createNewSpreadsheet('MultiSheet.xlsx');

    // Rejects when workbook has only 1 sheet
    expect(ws.enterDocumentSplit()).toBe(false);
    expect(useWorkspaceStore.getState().layoutMode).toBe('standard');

    const s1 = useSheetStore.getState().openWorkbooks.find((w) => w.id === wbId)!.workbook
      .sheets[0].id;
    const s2 = useSheetStore.getState().addWorksheet('Sheet2');
    const s3 = useSheetStore.getState().addWorksheet('Sheet3');
    useSheetStore.getState().setActiveSheet(s1);

    expect(ws.enterDocumentSplit()).toBe(true);
    const st = useWorkspaceStore.getState();
    expect(st.layoutMode).toBe('split');
    expect(st.splitKind).toBe('document');
    expect(st.documentSplitRatio).toBe(0.5);
    expect(st.documentSplitTarget).toEqual({ kind: 'sheet', id: wbId });
    expect(st.documentSplitSheets).toEqual({ left: s1, right: s2 });

    // Rejects duplicate sheet in opposite pane
    expect(ws.setDocumentSplitSheet('left', s2)).toBe(false);
    expect(ws.setDocumentSplitSheet('right', s1)).toBe(false);

    // Allows selecting 3rd sheet
    expect(ws.setDocumentSplitSheet('right', s3)).toBe(true);
    expect(useWorkspaceStore.getState().documentSplitSheets).toEqual({ left: s1, right: s3 });
    expect(useWorkspaceStore.getState().focusedPane).toBe('right');

    // Auto-exits when sheet count drops below 2
    useSheetStore.getState().deleteWorksheet(s3);
    expect(useWorkspaceStore.getState().layoutMode).toBe('split');
    expect(useWorkspaceStore.getState().documentSplitSheets.right).toBe(s2);

    useSheetStore.getState().deleteWorksheet(s2);
    expect(useWorkspaceStore.getState().layoutMode).toBe('standard');
  });

  it('maintains independent zoom per pane in Visio Document Split Screen', () => {
    const ws = useWorkspaceStore.getState();
    ws.createNewVisioDocument('blank');
    useEditorStore.getState().addPage({ name: 'Page-2' });
    useEditorStore.getState().addPage({ name: 'Page-3' });
    const [p1, p2, p3] = useEditorStore.getState().doc.pages.map((p) => p.id);
    useEditorStore.getState().setActivePage(p1);
    useEditorStore.getState().setZoom(0.8);

    expect(ws.enterDocumentSplit()).toBe(true);
    expect(useWorkspaceStore.getState().documentSplitZooms).toEqual({ left: 0.8, right: 0.8 });

    // Left pane is focused; zooming via editor store updates only left pane
    useEditorStore.getState().setZoom(1.5);
    expect(useWorkspaceStore.getState().documentSplitZooms).toEqual({ left: 1.5, right: 0.8 });

    // Focusing right pane restores right pane zoom without touching left pane
    ws.focusPane('right');
    expect(useEditorStore.getState().zoom).toBe(0.8);
    expect(useWorkspaceStore.getState().documentSplitZooms).toEqual({ left: 1.5, right: 0.8 });

    // Zooming while right pane is focused updates only right pane
    useEditorStore.getState().setZoom(0.5);
    expect(useWorkspaceStore.getState().documentSplitZooms).toEqual({ left: 1.5, right: 0.5 });

    // Focusing left pane restores left pane zoom
    ws.focusPane('left');
    expect(useEditorStore.getState().zoom).toBe(1.5);

    // Switching page in right pane focuses right pane and restores its zoom
    expect(ws.setDocumentSplitPage('right', p3)).toBe(true);
    expect(useWorkspaceStore.getState().focusedPane).toBe('right');
    expect(useEditorStore.getState().zoom).toBe(0.5);
    expect(useWorkspaceStore.getState().documentSplitPages).toEqual({ left: p1, right: p3 });

    // setDocumentSplitZoom clamps and only syncs the store when that pane is focused
    ws.setDocumentSplitZoom('left', 99);
    expect(useWorkspaceStore.getState().documentSplitZooms.left).toBe(4);
    expect(useEditorStore.getState().zoom).toBe(0.5);

    ws.setDocumentSplitZoom('right', 0.01);
    expect(useWorkspaceStore.getState().documentSplitZooms.right).toBe(0.1);
    expect(useEditorStore.getState().zoom).toBe(0.1);

    // Exiting preserves focused pane's zoom in editor store and resets doc split zooms
    ws.exitSplitMode();
    expect(useEditorStore.getState().zoom).toBe(0.1);
    expect(useWorkspaceStore.getState().documentSplitZooms).toEqual({ left: 1, right: 1 });
    expect(p2).toBeDefined();
  });

  it('maintains independent zoom per pane in Sheets Document Split Screen', () => {
    const ws = useWorkspaceStore.getState();
    const wbId = ws.createNewSpreadsheet('ZoomSplit.xlsx');
    const s1 = useSheetStore.getState().openWorkbooks.find((w) => w.id === wbId)!.workbook
      .sheets[0].id;
    useSheetStore.getState().addWorksheet('Sheet2');
    const s3 = useSheetStore.getState().addWorksheet('Sheet3');
    useSheetStore.getState().setActiveSheet(s1);
    useSheetStore.getState().setZoom(1.25);

    expect(ws.enterDocumentSplit()).toBe(true);
    expect(useWorkspaceStore.getState().documentSplitZooms).toEqual({ left: 1.25, right: 1.25 });

    // Left pane focused: sheet store zoom updates left only
    useSheetStore.getState().setZoom(1.75);
    expect(useWorkspaceStore.getState().documentSplitZooms).toEqual({ left: 1.75, right: 1.25 });

    // Focus right pane: restores right zoom
    ws.focusPane('right');
    expect(useSheetStore.getState().zoom).toBe(1.25);

    useSheetStore.getState().setZoom(0.75);
    expect(useWorkspaceStore.getState().documentSplitZooms).toEqual({ left: 1.75, right: 0.75 });

    // Focus left pane: restores left zoom
    ws.focusPane('left');
    expect(useSheetStore.getState().zoom).toBe(1.75);

    // setDocumentSplitSheet focuses target pane and restores its zoom
    expect(ws.setDocumentSplitSheet('right', s3)).toBe(true);
    expect(useWorkspaceStore.getState().focusedPane).toBe('right');
    expect(useSheetStore.getState().zoom).toBe(0.75);

    // setDocumentSplitZoom clamps sheet zoom to 0.25..4 and syncs only when focused
    ws.setDocumentSplitZoom('left', 0.05);
    expect(useWorkspaceStore.getState().documentSplitZooms.left).toBe(0.25);
    expect(useSheetStore.getState().zoom).toBe(0.75);

    ws.setDocumentSplitZoom('right', 10);
    expect(useWorkspaceStore.getState().documentSplitZooms.right).toBe(4);
    expect(useSheetStore.getState().zoom).toBe(4);
  });

  it('closes side panels by default on Document Split entry (including from Standard Split) and restores Standard View panels on exit', () => {
    const ws = useWorkspaceStore.getState();
    ws.createNewVisioDocument('blank');
    useEditorStore.getState().addPage({ name: 'Page-2' });
    useEditorStore.setState({ showStencilPane: true, showInspectorPane: true });
    useWorkspaceStore.setState({ showSheetInspectorPane: true });

    // From Standard View -> Document Split: all side panels default closed
    expect(ws.enterDocumentSplit()).toBe(true);
    expect(useEditorStore.getState().showStencilPane).toBe(false);
    expect(useEditorStore.getState().showInspectorPane).toBe(false);
    expect(useWorkspaceStore.getState().showSheetInspectorPane).toBe(false);

    // Exiting restores original Standard View panel visibility
    ws.exitSplitMode();
    expect(useEditorStore.getState().showStencilPane).toBe(true);
    expect(useEditorStore.getState().showInspectorPane).toBe(true);
    expect(useWorkspaceStore.getState().showSheetInspectorPane).toBe(true);

    // From Standard Split (with drawer opened inside split) -> Document Split: resets closed again
    ws.enterStandardSplit();
    expect(useEditorStore.getState().showStencilPane).toBe(false);
    useEditorStore.setState({ showStencilPane: true, showInspectorPane: true });
    useWorkspaceStore.setState({ showSheetInspectorPane: true });

    expect(ws.enterDocumentSplit()).toBe(true);
    expect(useEditorStore.getState().showStencilPane).toBe(false);
    expect(useEditorStore.getState().showInspectorPane).toBe(false);
    expect(useWorkspaceStore.getState().showSheetInspectorPane).toBe(false);

    // Exiting still restores the original Standard View state saved on initial split entry
    ws.exitSplitMode();
    expect(useEditorStore.getState().showStencilPane).toBe(true);
    expect(useEditorStore.getState().showInspectorPane).toBe(true);
    expect(useWorkspaceStore.getState().showSheetInspectorPane).toBe(true);

    // Same invariant when entering Sheets Document Split directly from Standard Split
    ws.createNewSpreadsheet('Panels.xlsx');
    useSheetStore.getState().addWorksheet('Sheet2');
    useEditorStore.setState({ showStencilPane: true, showInspectorPane: true });
    useWorkspaceStore.setState({ showSheetInspectorPane: true });
    ws.setActiveMode('sheet');
    ws.enterStandardSplit();
    useEditorStore.setState({ showStencilPane: true, showInspectorPane: true });
    useWorkspaceStore.setState({ showSheetInspectorPane: true });

    expect(ws.enterDocumentSplit()).toBe(true);
    expect(useEditorStore.getState().showStencilPane).toBe(false);
    expect(useEditorStore.getState().showInspectorPane).toBe(false);
    expect(useWorkspaceStore.getState().showSheetInspectorPane).toBe(false);

    ws.exitSplitMode();
    expect(useEditorStore.getState().showStencilPane).toBe(true);
    expect(useEditorStore.getState().showInspectorPane).toBe(true);
    expect(useWorkspaceStore.getState().showSheetInspectorPane).toBe(true);
  });

  it('triggers distinct fitUsedRequest nonces for centering the active sheet and resets on resetStore', () => {
    const store = useSheetStore.getState();
    store.newWorkbook('FitUsedTest.xlsx');
    expect(useSheetStore.getState().fitUsedRequest).toBeNull();

    store.fitUsedSheetToViewport();
    const first = useSheetStore.getState().fitUsedRequest;
    expect(first).not.toBeNull();
    expect(typeof first!.nonce).toBe('number');

    store.fitUsedSheetToViewport();
    const second = useSheetStore.getState().fitUsedRequest;
    expect(second).not.toBeNull();
    expect(second!.nonce).not.toBe(first!.nonce);

    store.resetStore();
    expect(useSheetStore.getState().fitUsedRequest).toBeNull();
  });

  it('updates only the focused pane zoom in Document Split Screen when focusing synchronously before setZoom', () => {
    const ws = useWorkspaceStore.getState();
    ws.createNewSpreadsheet('WheelZoom.xlsx');
    const sheetStore = useSheetStore.getState();
    sheetStore.addWorksheet('Sheet2');
    ws.setActiveMode('sheet');
    expect(ws.enterDocumentSplit()).toBe(true);

    // Focus left and zoom
    ws.focusPane('left');
    useSheetStore.getState().setZoom(1.12);
    expect(useWorkspaceStore.getState().documentSplitZooms).toEqual({ left: 1.12, right: 1 });

    // Simulate wheeling over unfocused right pane: focusPane('right') then setZoom(1.34)
    ws.focusPane('right');
    useSheetStore.getState().setZoom(1.34);
    expect(useWorkspaceStore.getState().focusedPane).toBe('right');
    expect(useWorkspaceStore.getState().documentSplitZooms).toEqual({ left: 1.12, right: 1.34 });
  });
});
