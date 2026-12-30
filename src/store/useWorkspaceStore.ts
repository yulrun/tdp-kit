/**
 * Thin workspace shell coordinator unifying Visio (`useEditorStore`) and
 * Spreadsheets (`useSheetStore`) without modifying Visio's core engine or store.
 */

import { create } from 'zustand';
import { useEditorStore, type TemplateId } from '@/store/useEditorStore';
import { useSheetStore } from '@/store/useSheetStore';
import { classifyFileKind, type DocumentToolMode, type FileKind } from '@/utils/fileClassification';
import {
  clearActiveFileHandle,
  clearDocumentFileHandle,
  setActiveFileHandle,
  setDocumentFileHandle,
  type FileSystemFileHandleLike,
} from '@/utils/fileSystemAccess';

export type WorkspaceLayoutMode = 'standard' | 'split';

export interface SavedStandardPanelState {
  showStencilPane: boolean;
  showInspectorPane: boolean;
  showSheetInspectorPane: boolean;
}

export interface WorkspaceTabRef {
  kind: DocumentToolMode;
  id: string;
}

export interface WorkspaceStoreState {
  activeMode: DocumentToolMode;
  layoutMode: WorkspaceLayoutMode;
  activePane: DocumentToolMode;
  splitRatio: number;
  tabOrder: WorkspaceTabRef[];
  showSheetInspectorPane: boolean;
  savedStandardPanels: SavedStandardPanelState | null;

  setActiveMode: (mode: DocumentToolMode) => void;
  setLayoutMode: (mode: WorkspaceLayoutMode) => void;
  toggleSplitMode: () => void;
  setSplitRatio: (ratio: number) => void;
  focusPane: (pane: DocumentToolMode) => void;
  toggleSheetInspectorPane: () => void;
  setShowSheetInspectorPane: (open: boolean) => void;
  activateVisioDocument: (docId: string) => void;
  activateSheetWorkbook: (workbookId: string) => void;
  createNewVisioDocument: (template?: TemplateId) => string;
  createNewSpreadsheet: (fileName?: string) => string;
  openAnyFileBytes: (
    bytes: Uint8Array,
    fileName: string,
    handle?: FileSystemFileHandleLike | null,
  ) => Promise<{ kind: FileKind; id?: string }>;
}

function sameTabOrder(a: readonly WorkspaceTabRef[], b: readonly WorkspaceTabRef[]): boolean {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i += 1) {
    if (a[i].kind !== b[i].kind || a[i].id !== b[i].id) return false;
  }
  return true;
}

function buildInitialTabOrder(): WorkspaceTabRef[] {
  const visioIds = useEditorStore.getState().openDocuments.map((d) => ({
    kind: 'visio' as const,
    id: d.id,
  }));
  const sheetIds = useSheetStore.getState().openWorkbooks.map((w) => ({
    kind: 'sheet' as const,
    id: w.id,
  }));
  return [...visioIds, ...sheetIds];
}

const DEFAULT_SPLIT_RATIO = 0.7;
const MIN_SPLIT_RATIO = 0.2;
const MAX_SPLIT_RATIO = 0.85;

function clampSplitRatio(ratio: number): number {
  if (!Number.isFinite(ratio)) return DEFAULT_SPLIT_RATIO;
  return Math.min(MAX_SPLIT_RATIO, Math.max(MIN_SPLIT_RATIO, ratio));
}

export const useWorkspaceStore = create<WorkspaceStoreState>((set, get) => {
  const transitionLayoutMode = (nextMode: WorkspaceLayoutMode) => {
    if (get().layoutMode === nextMode) return;

    if (nextMode === 'split') {
      const editor = useEditorStore.getState();
      const ws = get();
      const savedStandardPanels: SavedStandardPanelState = {
        showStencilPane: editor.showStencilPane,
        showInspectorPane: editor.showInspectorPane,
        showSheetInspectorPane: ws.showSheetInspectorPane,
      };
      if (editor.showStencilPane || editor.showInspectorPane) {
        useEditorStore.setState({ showStencilPane: false, showInspectorPane: false });
      }
      set({ layoutMode: 'split', showSheetInspectorPane: false, savedStandardPanels });
      return;
    }

    const saved = get().savedStandardPanels;
    if (saved) {
      useEditorStore.setState({
        showStencilPane: saved.showStencilPane,
        showInspectorPane: saved.showInspectorPane,
      });
      set({
        layoutMode: 'standard',
        showSheetInspectorPane: saved.showSheetInspectorPane,
        savedStandardPanels: null,
      });
      return;
    }
    set({ layoutMode: 'standard', savedStandardPanels: null });
  };

  return {
    activeMode:
      !useEditorStore.getState().hasOpenDocument && useSheetStore.getState().hasOpenWorkbook
        ? 'sheet'
        : 'visio',
    layoutMode: 'standard',
    activePane: 'visio',
    splitRatio: DEFAULT_SPLIT_RATIO,
    tabOrder: buildInitialTabOrder(),
    showSheetInspectorPane: false,
    savedStandardPanels: null,

    setActiveMode: (mode) => set({ activeMode: mode, activePane: mode }),

    setLayoutMode: (mode) => transitionLayoutMode(mode),

    toggleSplitMode: () =>
      transitionLayoutMode(get().layoutMode === 'split' ? 'standard' : 'split'),

  setSplitRatio: (ratio) => set({ splitRatio: clampSplitRatio(ratio) }),

  focusPane: (pane) =>
    set((state) => {
      if (state.activePane === pane && state.activeMode === pane) {
        return state;
      }
      return { activePane: pane, activeMode: pane };
    }),

  toggleSheetInspectorPane: () =>
    set((state) => ({ showSheetInspectorPane: !state.showSheetInspectorPane })),

  setShowSheetInspectorPane: (open) => set({ showSheetInspectorPane: open }),

  activateVisioDocument: (docId) => {
    const editor = useEditorStore.getState();
    if (editor.activeDocumentId !== docId) {
      editor.switchDocument(docId);
    }
    set({ activeMode: 'visio', activePane: 'visio' });
  },

  activateSheetWorkbook: (workbookId) => {
    const sheets = useSheetStore.getState();
    if (sheets.activeWorkbookId !== workbookId) {
      sheets.switchWorkbook(workbookId);
    }
    set({ activeMode: 'sheet', activePane: 'sheet' });
  },

  createNewVisioDocument: (template = 'blank') => {
    clearActiveFileHandle();
    useEditorStore.getState().newDocument(template);
    const id = useEditorStore.getState().activeDocumentId;
    set({ activeMode: 'visio', activePane: 'visio' });
    return id;
  },

  createNewSpreadsheet: (fileName) => {
    const id = useSheetStore.getState().newWorkbook(fileName);
    set({ activeMode: 'sheet', activePane: 'sheet' });
    return id;
  },

  openAnyFileBytes: async (bytes, fileName, handle) => {
    const kind = classifyFileKind(fileName);
    if (kind === 'visio') {
      if (handle) {
        setActiveFileHandle(handle);
      } else if (handle === null) {
        clearActiveFileHandle();
      }
      await useEditorStore.getState().openFileBytes(bytes, fileName);
      const activeId = useEditorStore.getState().activeDocumentId;
      if (activeId && handle) {
        setDocumentFileHandle(activeId, handle);
      }
      if (useEditorStore.getState().hasOpenDocument) {
        set({ activeMode: 'visio', activePane: 'visio' });
      }
      return { kind: 'visio', id: activeId || undefined };
    }

    if (kind === 'sheet') {
      const id = await useSheetStore.getState().openWorkbookBytes(bytes, fileName);
      if (handle) {
        setDocumentFileHandle(id, handle);
      }
      set({ activeMode: 'sheet', activePane: 'sheet' });
      return { kind: 'sheet', id };
    }

    const msg = `Unsupported file format for "${fileName}". Open a Visio (.vsdx/.vssx/.vstx/.vsd) or Spreadsheet (.xlsx/.xlsm/.xls/.ods/.csv/.tsv) file.`;
    if (useWorkspaceStore.getState().activeMode === 'sheet') {
      useSheetStore.getState().setStatusMessage(msg);
    } else {
      useEditorStore.getState().setStatusMessage(msg);
    }
      return { kind: 'unknown' };
    },
  };
});

// Sync Visio document tabs into the unified workspace without modifying `useEditorStore`.
useEditorStore.subscribe((state, prev) => {
  const prevIds = new Set(prev.openDocuments.map((d) => d.id));
  const currIds = new Set(state.openDocuments.map((d) => d.id));

  let added = false;
  for (const id of currIds) {
    if (!prevIds.has(id)) {
      added = true;
      break;
    }
  }
  const removedIds: string[] = [];
  for (const id of prevIds) {
    if (!currIds.has(id)) {
      removedIds.push(id);
    }
  }

  for (const id of removedIds) {
    clearDocumentFileHandle(id);
  }

  const ws = useWorkspaceStore.getState();
  let nextTabOrder = ws.tabOrder.filter(
    (tab) => tab.kind !== 'visio' || currIds.has(tab.id),
  );
  for (const doc of state.openDocuments) {
    if (!nextTabOrder.some((tab) => tab.kind === 'visio' && tab.id === doc.id)) {
      nextTabOrder = [...nextTabOrder, { kind: 'visio', id: doc.id }];
    }
  }

  let nextActiveMode = ws.activeMode;
  let nextActivePane = ws.activePane;

  if ((added || state.activeDocumentId !== prev.activeDocumentId) && state.activeDocumentId !== '') {
    nextActiveMode = 'visio';
    nextActivePane = 'visio';
  } else if (
    state.openDocuments.length === 0 &&
    ws.activeMode === 'visio' &&
    useSheetStore.getState().hasOpenWorkbook
  ) {
    nextActiveMode = 'sheet';
    nextActivePane = 'sheet';
  }

  const orderChanged = !sameTabOrder(ws.tabOrder, nextTabOrder);
  const modeChanged = nextActiveMode !== ws.activeMode || nextActivePane !== ws.activePane;
  if (orderChanged || modeChanged) {
    useWorkspaceStore.setState({
      ...(orderChanged ? { tabOrder: nextTabOrder } : {}),
      ...(modeChanged ? { activeMode: nextActiveMode, activePane: nextActivePane } : {}),
    });
  }
});

// Sync Spreadsheet workbook tabs into the unified workspace.
useSheetStore.subscribe((state, prev) => {
  const prevIds = new Set(prev.openWorkbooks.map((w) => w.id));
  const currIds = new Set(state.openWorkbooks.map((w) => w.id));

  let added = false;
  for (const id of currIds) {
    if (!prevIds.has(id)) {
      added = true;
      break;
    }
  }

  const ws = useWorkspaceStore.getState();
  let nextTabOrder = ws.tabOrder.filter(
    (tab) => tab.kind !== 'sheet' || currIds.has(tab.id),
  );
  for (const wb of state.openWorkbooks) {
    if (!nextTabOrder.some((tab) => tab.kind === 'sheet' && tab.id === wb.id)) {
      nextTabOrder = [...nextTabOrder, { kind: 'sheet', id: wb.id }];
    }
  }

  let nextActiveMode = ws.activeMode;
  let nextActivePane = ws.activePane;

  if ((added || state.activeWorkbookId !== prev.activeWorkbookId) && state.activeWorkbookId !== '') {
    nextActiveMode = 'sheet';
    nextActivePane = 'sheet';
  } else if (
    state.openWorkbooks.length === 0 &&
    ws.activeMode === 'sheet' &&
    useEditorStore.getState().hasOpenDocument
  ) {
    nextActiveMode = 'visio';
    nextActivePane = 'visio';
  }

  const orderChanged = !sameTabOrder(ws.tabOrder, nextTabOrder);
  const modeChanged = nextActiveMode !== ws.activeMode || nextActivePane !== ws.activePane;
  if (orderChanged || modeChanged) {
    useWorkspaceStore.setState({
      ...(orderChanged ? { tabOrder: nextTabOrder } : {}),
      ...(modeChanged ? { activeMode: nextActiveMode, activePane: nextActivePane } : {}),
    });
  }
});
