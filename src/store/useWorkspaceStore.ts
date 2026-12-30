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
import {
  clearSavedSplitAssignments,
  loadSavedSplitAssignments,
  loadUserSettings,
  resetUserSettings,
  saveSavedSplitAssignments,
  saveUserSettings,
  type SavedSplitPaneSide,
} from '@/utils/userSettingsStorage';

export type WorkspaceLayoutMode = 'standard' | 'split';
export type SplitPaneSide = 'left' | 'right';
export type SplitKind = 'workspace' | 'document';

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
  splitKind: SplitKind;
  activePane: DocumentToolMode;
  focusedPane: SplitPaneSide;
  splitRatio: number;
  documentSplitRatio: number;
  tabOrder: WorkspaceTabRef[];
  paneTabs: Record<SplitPaneSide, WorkspaceTabRef[]>;
  paneActiveTab: Record<SplitPaneSide, WorkspaceTabRef | null>;
  rememberSplitTabLayout: boolean;
  savedSplitAssignments: Record<string, SavedSplitPaneSide>;
  documentSplitTarget: WorkspaceTabRef | null;
  documentSplitPages: Record<SplitPaneSide, number | null>;
  documentSplitSheets: Record<SplitPaneSide, string | null>;
  documentSplitZooms: Record<SplitPaneSide, number>;
  showSheetInspectorPane: boolean;
  savedStandardPanels: SavedStandardPanelState | null;

  setActiveMode: (mode: DocumentToolMode) => void;
  setLayoutMode: (mode: WorkspaceLayoutMode) => void;
  toggleSplitMode: () => void;
  enterStandardSplit: () => void;
  enterDocumentSplit: () => boolean;
  exitSplitMode: () => void;
  setSplitRatio: (ratio: number) => void;
  setDocumentSplitRatio: (ratio: number) => void;
  focusPane: (target: SplitPaneSide | DocumentToolMode) => void;
  activateTabInPane: (pane: SplitPaneSide, tab: WorkspaceTabRef) => void;
  moveTabToPane: (tab: WorkspaceTabRef, toPane: SplitPaneSide, targetIndex?: number) => void;
  setDocumentSplitPage: (side: SplitPaneSide, pageId: number) => boolean;
  setDocumentSplitSheet: (side: SplitPaneSide, sheetId: string) => boolean;
  setDocumentSplitZoom: (side: SplitPaneSide, zoom: number) => void;
  setRememberSplitTabLayout: (enabled: boolean) => void;
  resetWorkspaceSettings: () => void;
  toggleSheetInspectorPane: () => void;
  setShowSheetInspectorPane: (open: boolean) => void;
  activateVisioDocument: (docId: string) => void;
  activateSheetWorkbook: (workbookId: string) => void;
  createNewVisioDocument: (template?: TemplateId) => string;
  createNewSpreadsheet: (fileName?: string) => string;
  createNewVisioDocumentInPane: (pane: SplitPaneSide, template?: TemplateId) => string;
  createNewSpreadsheetInPane: (pane: SplitPaneSide, fileName?: string) => string;
  openAnyFileBytes: (
    bytes: Uint8Array,
    fileName: string,
    handle?: FileSystemFileHandleLike | null,
  ) => Promise<{ kind: FileKind; id?: string }>;
}

const DEFAULT_SPLIT_RATIO = 0.7;
const MIN_SPLIT_RATIO = 0.2;
const MAX_SPLIT_RATIO = 0.85;

const DEFAULT_DOCUMENT_SPLIT_RATIO = 0.5;
const MIN_DOCUMENT_SPLIT_RATIO = 0.2;
const MAX_DOCUMENT_SPLIT_RATIO = 0.8;

let pendingNewTabPane: SplitPaneSide | null = null;
let isSyncingWorkspace = false;

function runWithSyncGuard(fn: () => void): void {
  const prev = isSyncingWorkspace;
  isSyncingWorkspace = true;
  try {
    fn();
  } finally {
    isSyncingWorkspace = prev;
  }
}

export function tabKey(tab: WorkspaceTabRef): string {
  return `${tab.kind}:${tab.id}`;
}

function sameTab(a: WorkspaceTabRef | null | undefined, b: WorkspaceTabRef | null | undefined): boolean {
  if (!a && !b) return true;
  if (!a || !b) return false;
  return a.kind === b.kind && a.id === b.id;
}

function sameTabOrder(a: readonly WorkspaceTabRef[], b: readonly WorkspaceTabRef[]): boolean {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i += 1) {
    if (a[i].kind !== b[i].kind || a[i].id !== b[i].id) return false;
  }
  return true;
}

function clampSplitRatio(ratio: number): number {
  if (!Number.isFinite(ratio)) return DEFAULT_SPLIT_RATIO;
  return Math.min(MAX_SPLIT_RATIO, Math.max(MIN_SPLIT_RATIO, ratio));
}

function clampDocumentSplitRatio(ratio: number): number {
  if (!Number.isFinite(ratio)) return DEFAULT_DOCUMENT_SPLIT_RATIO;
  return Math.min(MAX_DOCUMENT_SPLIT_RATIO, Math.max(MIN_DOCUMENT_SPLIT_RATIO, ratio));
}

function clampVisioZoom(zoom: number): number {
  if (!Number.isFinite(zoom)) return 1;
  return Math.min(4, Math.max(0.1, zoom));
}

function clampSheetZoom(zoom: number): number {
  if (!Number.isFinite(zoom)) return 1;
  return Math.min(4, Math.max(0.25, zoom));
}

function getOtherSide(side: SplitPaneSide): SplitPaneSide {
  return side === 'left' ? 'right' : 'left';
}

function getTabIdentityKey(tab: WorkspaceTabRef): string | null {
  if (tab.kind === 'visio') {
    const editor = useEditorStore.getState();
    const session = editor.openDocuments.find((d) => d.id === tab.id);
    if (!session) return null;
    const fileName =
      session.id === editor.activeDocumentId
        ? editor.doc.metadata.fileName
        : session.doc.metadata.fileName;
    return fileName ? `visio:file:${fileName}` : null;
  }
  const sheets = useSheetStore.getState();
  const session = sheets.openWorkbooks.find((w) => w.id === tab.id);
  const fileName = session?.workbook.metadata.fileName;
  return fileName ? `sheet:file:${fileName}` : null;
}

function getDefaultSideForTab(tab: WorkspaceTabRef): SplitPaneSide {
  return tab.kind === 'visio' ? 'left' : 'right';
}

function resolvePreferredSideForTab(
  tab: WorkspaceTabRef,
  remember: boolean,
  savedAssignments: Record<string, SavedSplitPaneSide>,
): SplitPaneSide {
  if (!remember) return getDefaultSideForTab(tab);
  const byId = savedAssignments[tabKey(tab)];
  if (byId === 'left' || byId === 'right') return byId;
  const identityKey = getTabIdentityKey(tab);
  if (identityKey) {
    const byIdentity = savedAssignments[identityKey];
    if (byIdentity === 'left' || byIdentity === 'right') return byIdentity;
  }
  return getDefaultSideForTab(tab);
}

function pickActiveTabForPane(
  tabs: WorkspaceTabRef[],
  preferred: WorkspaceTabRef | null,
): WorkspaceTabRef | null {
  if (tabs.length === 0) return null;
  if (preferred && tabs.some((t) => sameTab(t, preferred))) {
    return preferred;
  }
  const activeVisioId = useEditorStore.getState().activeDocumentId;
  const activeSheetId = useSheetStore.getState().activeWorkbookId;
  const matchingActive = tabs.find(
    (t) =>
      (t.kind === 'visio' && t.id === activeVisioId) ||
      (t.kind === 'sheet' && t.id === activeSheetId),
  );
  return matchingActive ?? tabs[0];
}

function buildStandardPaneLayout(
  tabOrder: readonly WorkspaceTabRef[],
  remember: boolean,
  savedAssignments: Record<string, SavedSplitPaneSide>,
  prevActive?: Record<SplitPaneSide, WorkspaceTabRef | null>,
): {
  paneTabs: Record<SplitPaneSide, WorkspaceTabRef[]>;
  paneActiveTab: Record<SplitPaneSide, WorkspaceTabRef | null>;
} {
  const left: WorkspaceTabRef[] = [];
  const right: WorkspaceTabRef[] = [];
  for (const tab of tabOrder) {
    const side = resolvePreferredSideForTab(tab, remember, savedAssignments);
    if (side === 'left') {
      left.push(tab);
    } else {
      right.push(tab);
    }
  }
  return {
    paneTabs: { left, right },
    paneActiveTab: {
      left: pickActiveTabForPane(left, prevActive?.left ?? null),
      right: pickActiveTabForPane(right, prevActive?.right ?? null),
    },
  };
}

function snapshotAssignments(
  paneTabs: Record<SplitPaneSide, WorkspaceTabRef[]>,
  existing: Record<string, SavedSplitPaneSide>,
): Record<string, SavedSplitPaneSide> {
  const next: Record<string, SavedSplitPaneSide> = { ...existing };
  for (const side of ['left', 'right'] as const) {
    for (const tab of paneTabs[side]) {
      next[tabKey(tab)] = side;
      const identityKey = getTabIdentityKey(tab);
      if (identityKey) {
        next[identityKey] = side;
      }
    }
  }
  return next;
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

function findPaneForTab(
  paneTabs: Record<SplitPaneSide, WorkspaceTabRef[]>,
  tab: WorkspaceTabRef,
): SplitPaneSide | null {
  if (paneTabs.left.some((t) => sameTab(t, tab))) return 'left';
  if (paneTabs.right.some((t) => sameTab(t, tab))) return 'right';
  return null;
}

function activateTabInUnderlyingStore(tab: WorkspaceTabRef): void {
  runWithSyncGuard(() => {
    if (tab.kind === 'visio') {
      const editor = useEditorStore.getState();
      if (editor.activeDocumentId !== tab.id) {
        editor.switchDocument(tab.id);
      }
    } else {
      const sheets = useSheetStore.getState();
      if (sheets.activeWorkbookId !== tab.id) {
        sheets.switchWorkbook(tab.id);
      }
    }
  });
}

const initialSettings = loadUserSettings();
const initialSavedAssignments = initialSettings.rememberSplitTabLayout
  ? loadSavedSplitAssignments()
  : {};
const initialTabOrder = buildInitialTabOrder();
const initialPaneLayout = buildStandardPaneLayout(
  initialTabOrder,
  initialSettings.rememberSplitTabLayout,
  initialSavedAssignments,
);

export const useWorkspaceStore = create<WorkspaceStoreState>((set, get) => {
  const savePanelsIfEnteringSplit = (): SavedStandardPanelState | null => {
    const ws = get();
    if (ws.layoutMode === 'split') {
      return ws.savedStandardPanels;
    }
    const editor = useEditorStore.getState();
    const saved: SavedStandardPanelState = {
      showStencilPane: editor.showStencilPane,
      showInspectorPane: editor.showInspectorPane,
      showSheetInspectorPane: ws.showSheetInspectorPane,
    };
    if (editor.showStencilPane || editor.showInspectorPane) {
      useEditorStore.setState({ showStencilPane: false, showInspectorPane: false });
    }
    return saved;
  };

  const closeEditorPanelsForSplit = () => {
    const editor = useEditorStore.getState();
    if (editor.showStencilPane || editor.showInspectorPane) {
      runWithSyncGuard(() => {
        useEditorStore.setState({ showStencilPane: false, showInspectorPane: false });
      });
    }
  };

  const exitSplitModeImpl = (overrideActive?: {
    activeMode?: DocumentToolMode;
    activePane?: DocumentToolMode;
  }) => {
    const ws = get();
    if (ws.layoutMode === 'standard') {
      if (overrideActive) {
        set(overrideActive);
      }
      return;
    }
    const saved = ws.savedStandardPanels;
    set({
      layoutMode: 'standard',
      splitKind: 'workspace',
      documentSplitTarget: null,
      documentSplitPages: { left: null, right: null },
      documentSplitSheets: { left: null, right: null },
      documentSplitZooms: { left: 1, right: 1 },
      ...(saved ? { showSheetInspectorPane: saved.showSheetInspectorPane } : {}),
      savedStandardPanels: null,
      ...(overrideActive ?? {}),
    });
    if (saved) {
      runWithSyncGuard(() => {
        useEditorStore.setState({
          showStencilPane: saved.showStencilPane,
          showInspectorPane: saved.showInspectorPane,
        });
      });
    }
  };

  const enterStandardSplitImpl = () => {
    const ws = get();
    if (ws.layoutMode === 'split' && ws.splitKind === 'workspace') {
      return;
    }
    const savedStandardPanels = savePanelsIfEnteringSplit();
    closeEditorPanelsForSplit();
    const layout = buildStandardPaneLayout(
      ws.tabOrder,
      ws.rememberSplitTabLayout,
      ws.savedSplitAssignments,
      ws.rememberSplitTabLayout ? ws.paneActiveTab : undefined,
    );

    const activeTab: WorkspaceTabRef | null =
      ws.activeMode === 'sheet'
        ? useSheetStore.getState().activeWorkbookId
          ? { kind: 'sheet', id: useSheetStore.getState().activeWorkbookId }
          : null
        : useEditorStore.getState().activeDocumentId
          ? { kind: 'visio', id: useEditorStore.getState().activeDocumentId }
          : null;

    let nextFocused: SplitPaneSide = ws.activeMode === 'sheet' ? 'right' : 'left';
    if (activeTab) {
      const side = findPaneForTab(layout.paneTabs, activeTab);
      if (side) {
        nextFocused = side;
        layout.paneActiveTab[side] = activeTab;
      }
    }

    set({
      layoutMode: 'split',
      splitKind: 'workspace',
      paneTabs: layout.paneTabs,
      paneActiveTab: layout.paneActiveTab,
      focusedPane: nextFocused,
      documentSplitTarget: null,
      documentSplitPages: { left: null, right: null },
      documentSplitSheets: { left: null, right: null },
      showSheetInspectorPane: false,
      savedStandardPanels,
    });
  };

  const enterDocumentSplitImpl = (): boolean => {
    const ws = get();
    if (ws.activeMode === 'sheet') {
      const sheets = useSheetStore.getState();
      const activeWb = sheets.openWorkbooks.find((w) => w.id === sheets.activeWorkbookId);
      if (!sheets.hasOpenWorkbook || !activeWb || activeWb.workbook.sheets.length < 2) {
        sheets.setStatusMessage(
          'Document Split Screen requires at least 2 worksheets in the active workbook.',
        );
        return false;
      }
      const leftSheetId = activeWb.activeSheetId || activeWb.workbook.sheets[0].id;
      const rightSheet = activeWb.workbook.sheets.find((s) => s.id !== leftSheetId);
      if (!rightSheet) return false;

      const savedStandardPanels = savePanelsIfEnteringSplit();
      closeEditorPanelsForSplit();
      set({
        layoutMode: 'split',
        splitKind: 'document',
        focusedPane: 'left',
        activeMode: 'sheet',
        activePane: 'sheet',
        documentSplitTarget: { kind: 'sheet', id: activeWb.id },
        documentSplitSheets: { left: leftSheetId, right: rightSheet.id },
        documentSplitPages: { left: null, right: null },
        documentSplitZooms: { left: sheets.zoom, right: sheets.zoom },
        showSheetInspectorPane: false,
        savedStandardPanels,
      });
      return true;
    }

    const editor = useEditorStore.getState();
    if (!editor.hasOpenDocument || editor.doc.pages.length < 2) {
      editor.setStatusMessage(
        'Document Split Screen requires at least 2 pages in the active drawing.',
      );
      return false;
    }
    const leftPageId = editor.activePageId;
    const resolvedLeft = editor.doc.pages.some((p) => p.id === leftPageId)
      ? leftPageId
      : editor.doc.pages[0].id;
    const rightPage = editor.doc.pages.find((p) => p.id !== resolvedLeft);
    if (!rightPage) return false;

    const savedStandardPanels = savePanelsIfEnteringSplit();
    closeEditorPanelsForSplit();
    set({
      layoutMode: 'split',
      splitKind: 'document',
      focusedPane: 'left',
      activeMode: 'visio',
      activePane: 'visio',
      documentSplitTarget: { kind: 'visio', id: editor.activeDocumentId },
      documentSplitPages: { left: resolvedLeft, right: rightPage.id },
      documentSplitSheets: { left: null, right: null },
      documentSplitZooms: { left: editor.zoom, right: editor.zoom },
      showSheetInspectorPane: false,
      savedStandardPanels,
    });
    return true;
  };

  return {
    activeMode:
      !useEditorStore.getState().hasOpenDocument && useSheetStore.getState().hasOpenWorkbook
        ? 'sheet'
        : 'visio',
    layoutMode: 'standard',
    splitKind: 'workspace',
    activePane: 'visio',
    focusedPane: 'left',
    splitRatio: DEFAULT_SPLIT_RATIO,
    documentSplitRatio: DEFAULT_DOCUMENT_SPLIT_RATIO,
    tabOrder: initialTabOrder,
    paneTabs: initialPaneLayout.paneTabs,
    paneActiveTab: initialPaneLayout.paneActiveTab,
    rememberSplitTabLayout: initialSettings.rememberSplitTabLayout,
    savedSplitAssignments: initialSavedAssignments,
    documentSplitTarget: null,
    documentSplitPages: { left: null, right: null },
    documentSplitSheets: { left: null, right: null },
    documentSplitZooms: { left: 1, right: 1 },
    showSheetInspectorPane: false,
    savedStandardPanels: null,

    setActiveMode: (mode) => set({ activeMode: mode, activePane: mode }),

    setLayoutMode: (mode) => {
      if (mode === 'split') {
        enterStandardSplitImpl();
      } else {
        exitSplitModeImpl();
      }
    },

    toggleSplitMode: () => {
      if (get().layoutMode === 'split') {
        exitSplitModeImpl();
      } else {
        enterStandardSplitImpl();
      }
    },

    enterStandardSplit: enterStandardSplitImpl,

    enterDocumentSplit: enterDocumentSplitImpl,

    exitSplitMode: () => exitSplitModeImpl(),

    setSplitRatio: (ratio) => set({ splitRatio: clampSplitRatio(ratio) }),

    setDocumentSplitRatio: (ratio) =>
      set({ documentSplitRatio: clampDocumentSplitRatio(ratio) }),

    focusPane: (target) => {
      const ws = get();

      if (target === 'visio' || target === 'sheet') {
        if (ws.layoutMode === 'split' && ws.splitKind === 'workspace') {
          let side: SplitPaneSide | null = null;
          if (ws.paneActiveTab.left?.kind === target) side = 'left';
          else if (ws.paneActiveTab.right?.kind === target) side = 'right';
          else if (ws.paneTabs.left.some((t) => t.kind === target)) side = 'left';
          else if (ws.paneTabs.right.some((t) => t.kind === target)) side = 'right';

          const nextSide: SplitPaneSide = side ?? (target === 'visio' ? 'left' : 'right');
          const tab = ws.paneActiveTab[nextSide];
          if (tab && tab.kind === target) {
            activateTabInUnderlyingStore(tab);
          }
          set({
            focusedPane: nextSide,
            activePane: target,
            activeMode: target,
          });
          return;
        }
        set((state) => {
          if (state.activePane === target && state.activeMode === target) return state;
          return { activePane: target, activeMode: target };
        });
        return;
      }

      // Side-based focus ('left' | 'right')
      if (ws.layoutMode === 'split' && ws.splitKind === 'document' && ws.documentSplitTarget) {
        if (ws.documentSplitTarget.kind === 'visio') {
          const pageId = ws.documentSplitPages[target];
          const targetZoom = ws.documentSplitZooms[target];
          runWithSyncGuard(() => {
            const editor = useEditorStore.getState();
            if (pageId !== null && editor.activePageId !== pageId) {
              editor.setActivePage(pageId);
            }
            if (editor.zoom !== targetZoom) {
              editor.setZoom(targetZoom);
            }
          });
          set({ focusedPane: target, activePane: 'visio', activeMode: 'visio' });
        } else {
          const sheetId = ws.documentSplitSheets[target];
          const targetZoom = ws.documentSplitZooms[target];
          runWithSyncGuard(() => {
            const sheets = useSheetStore.getState();
            const activeWb = sheets.openWorkbooks.find(
              (w) => w.id === sheets.activeWorkbookId,
            );
            if (sheetId !== null && activeWb && activeWb.activeSheetId !== sheetId) {
              sheets.setActiveSheet(sheetId);
            }
            if (sheets.zoom !== targetZoom) {
              sheets.setZoom(targetZoom);
            }
          });
          set({ focusedPane: target, activePane: 'sheet', activeMode: 'sheet' });
        }
        return;
      }

      // Standard Split side focus
      const activeTab = ws.paneActiveTab[target];
      if (activeTab) {
        activateTabInUnderlyingStore(activeTab);
        set({
          focusedPane: target,
          activePane: activeTab.kind,
          activeMode: activeTab.kind,
        });
      } else {
        set({ focusedPane: target });
      }
    },

    activateTabInPane: (pane, tab) => {
      const ws = get();
      activateTabInUnderlyingStore(tab);
      set({
        paneActiveTab: { ...ws.paneActiveTab, [pane]: tab },
        focusedPane: pane,
        activeMode: tab.kind,
        activePane: tab.kind,
      });
    },

    moveTabToPane: (tab, toPane, targetIndex) => {
      const ws = get();
      const fromPane = findPaneForTab(ws.paneTabs, tab);
      if (!fromPane) return;

      const nextLeft = ws.paneTabs.left.filter((t) => !sameTab(t, tab));
      const nextRight = ws.paneTabs.right.filter((t) => !sameTab(t, tab));
      const destList = toPane === 'left' ? [...nextLeft] : [...nextRight];

      let insertAt = targetIndex !== undefined ? targetIndex : destList.length;
      if (fromPane === toPane && targetIndex !== undefined) {
        const origIndex = ws.paneTabs[fromPane].findIndex((t) => sameTab(t, tab));
        if (origIndex >= 0 && origIndex < targetIndex) {
          insertAt = Math.max(0, targetIndex - 1);
        }
      }
      insertAt = Math.max(0, Math.min(destList.length, insertAt));
      destList.splice(insertAt, 0, tab);

      const nextPaneTabs: Record<SplitPaneSide, WorkspaceTabRef[]> =
        toPane === 'left'
          ? { left: destList, right: nextRight }
          : { left: nextLeft, right: destList };

      const nextPaneActiveTab: Record<SplitPaneSide, WorkspaceTabRef | null> = {
        ...ws.paneActiveTab,
        [toPane]: tab,
      };

      if (fromPane !== toPane && sameTab(ws.paneActiveTab[fromPane], tab)) {
        const remaining = nextPaneTabs[fromPane];
        const origIdx = ws.paneTabs[fromPane].findIndex((t) => sameTab(t, tab));
        nextPaneActiveTab[fromPane] =
          remaining.length > 0 ? remaining[Math.min(origIdx, remaining.length - 1)] : null;
      }

      let nextSavedAssignments = ws.savedSplitAssignments;
      if (ws.rememberSplitTabLayout) {
        nextSavedAssignments = snapshotAssignments(nextPaneTabs, ws.savedSplitAssignments);
        saveSavedSplitAssignments(nextSavedAssignments);
      }

      // Auto-exit Standard Split View when dragging the last tab out of a pane leaves it empty.
      if (
        ws.layoutMode === 'split' &&
        ws.splitKind === 'workspace' &&
        fromPane !== toPane &&
        nextPaneTabs[fromPane].length === 0 &&
        nextPaneTabs[toPane].length > 0
      ) {
        activateTabInUnderlyingStore(tab);
        set({
          paneTabs: nextPaneTabs,
          paneActiveTab: nextPaneActiveTab,
          savedSplitAssignments: nextSavedAssignments,
          focusedPane: toPane,
        });
        exitSplitModeImpl({ activeMode: tab.kind, activePane: tab.kind });
        return;
      }

      activateTabInUnderlyingStore(tab);
      set({
        paneTabs: nextPaneTabs,
        paneActiveTab: nextPaneActiveTab,
        savedSplitAssignments: nextSavedAssignments,
        focusedPane: toPane,
        activeMode: tab.kind,
        activePane: tab.kind,
      });
    },

    setDocumentSplitPage: (side, pageId) => {
      const ws = get();
      if (
        ws.layoutMode !== 'split' ||
        ws.splitKind !== 'document' ||
        ws.documentSplitTarget?.kind !== 'visio'
      ) {
        return false;
      }
      const otherSide = getOtherSide(side);
      if (ws.documentSplitPages[otherSide] === pageId) {
        return false;
      }
      const editor = useEditorStore.getState();
      if (!editor.doc.pages.some((p) => p.id === pageId)) {
        return false;
      }
      const targetZoom = ws.documentSplitZooms[side];
      runWithSyncGuard(() => {
        if (editor.activePageId !== pageId) {
          editor.setActivePage(pageId);
        }
        if (editor.zoom !== targetZoom) {
          editor.setZoom(targetZoom);
        }
      });
      set({
        documentSplitPages: { ...ws.documentSplitPages, [side]: pageId },
        focusedPane: side,
        activeMode: 'visio',
        activePane: 'visio',
      });
      return true;
    },

    setDocumentSplitSheet: (side, sheetId) => {
      const ws = get();
      if (
        ws.layoutMode !== 'split' ||
        ws.splitKind !== 'document' ||
        ws.documentSplitTarget?.kind !== 'sheet'
      ) {
        return false;
      }
      const otherSide = getOtherSide(side);
      if (ws.documentSplitSheets[otherSide] === sheetId) {
        return false;
      }
      const sheets = useSheetStore.getState();
      const activeWb = sheets.openWorkbooks.find((w) => w.id === sheets.activeWorkbookId);
      if (!activeWb || !activeWb.workbook.sheets.some((s) => s.id === sheetId)) {
        return false;
      }
      const targetZoom = ws.documentSplitZooms[side];
      runWithSyncGuard(() => {
        if (activeWb.activeSheetId !== sheetId) {
          sheets.setActiveSheet(sheetId);
        }
        if (sheets.zoom !== targetZoom) {
          sheets.setZoom(targetZoom);
        }
      });
      set({
        documentSplitSheets: { ...ws.documentSplitSheets, [side]: sheetId },
        focusedPane: side,
        activeMode: 'sheet',
        activePane: 'sheet',
      });
      return true;
    },

    setDocumentSplitZoom: (side, zoom) => {
      const ws = get();
      if (ws.layoutMode !== 'split' || ws.splitKind !== 'document' || !ws.documentSplitTarget) {
        return;
      }
      const isVisioTarget = ws.documentSplitTarget.kind === 'visio';
      const clamped = isVisioTarget ? clampVisioZoom(zoom) : clampSheetZoom(zoom);
      set({
        documentSplitZooms: { ...ws.documentSplitZooms, [side]: clamped },
      });
      if (ws.focusedPane === side) {
        runWithSyncGuard(() => {
          if (isVisioTarget) {
            if (useEditorStore.getState().zoom !== clamped) {
              useEditorStore.getState().setZoom(clamped);
            }
          } else if (useSheetStore.getState().zoom !== clamped) {
            useSheetStore.getState().setZoom(clamped);
          }
        });
      }
    },

    setRememberSplitTabLayout: (enabled) => {
      saveUserSettings({ rememberSplitTabLayout: enabled });
      if (!enabled) {
        clearSavedSplitAssignments();
        set({ rememberSplitTabLayout: false, savedSplitAssignments: {} });
        return;
      }
      const ws = get();
      const snap = snapshotAssignments(ws.paneTabs, ws.savedSplitAssignments);
      saveSavedSplitAssignments(snap);
      set({ rememberSplitTabLayout: true, savedSplitAssignments: snap });
    },

    resetWorkspaceSettings: () => {
      resetUserSettings();
      set({ rememberSplitTabLayout: false, savedSplitAssignments: {} });
    },

    toggleSheetInspectorPane: () =>
      set((state) => ({ showSheetInspectorPane: !state.showSheetInspectorPane })),

    setShowSheetInspectorPane: (open) => set({ showSheetInspectorPane: open }),

    activateVisioDocument: (docId) => {
      const ws = get();
      const tab: WorkspaceTabRef = { kind: 'visio', id: docId };
      if (ws.layoutMode === 'split' && ws.splitKind === 'workspace') {
        const side = findPaneForTab(ws.paneTabs, tab) ?? 'left';
        ws.activateTabInPane(side, tab);
        return;
      }
      const editor = useEditorStore.getState();
      if (editor.activeDocumentId !== docId) {
        editor.switchDocument(docId);
      }
      set({ activeMode: 'visio', activePane: 'visio' });
    },

    activateSheetWorkbook: (workbookId) => {
      const ws = get();
      const tab: WorkspaceTabRef = { kind: 'sheet', id: workbookId };
      if (ws.layoutMode === 'split' && ws.splitKind === 'workspace') {
        const side = findPaneForTab(ws.paneTabs, tab) ?? 'right';
        ws.activateTabInPane(side, tab);
        return;
      }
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

    createNewVisioDocumentInPane: (pane, template = 'blank') => {
      clearActiveFileHandle();
      pendingNewTabPane = pane;
      try {
        useEditorStore.getState().newDocument(template);
      } finally {
        pendingNewTabPane = null;
      }
      const id = useEditorStore.getState().activeDocumentId;
      const ws = get();
      const tab: WorkspaceTabRef = { kind: 'visio', id };
      set({
        activeMode: 'visio',
        activePane: 'visio',
        focusedPane: pane,
        paneActiveTab: { ...ws.paneActiveTab, [pane]: tab },
      });
      return id;
    },

    createNewSpreadsheetInPane: (pane, fileName) => {
      pendingNewTabPane = pane;
      let id = '';
      try {
        id = useSheetStore.getState().newWorkbook(fileName);
      } finally {
        pendingNewTabPane = null;
      }
      const ws = get();
      const tab: WorkspaceTabRef = { kind: 'sheet', id };
      set({
        activeMode: 'sheet',
        activePane: 'sheet',
        focusedPane: pane,
        paneActiveTab: { ...ws.paneActiveTab, [pane]: tab },
      });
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
  const addedIds: string[] = [];
  for (const id of currIds) {
    if (!prevIds.has(id)) {
      added = true;
      addedIds.push(id);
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

  // Keep global tabOrder synced
  let nextTabOrder = ws.tabOrder.filter(
    (tab) => tab.kind !== 'visio' || currIds.has(tab.id),
  );
  for (const doc of state.openDocuments) {
    if (!nextTabOrder.some((tab) => tab.kind === 'visio' && tab.id === doc.id)) {
      nextTabOrder = [...nextTabOrder, { kind: 'visio', id: doc.id }];
    }
  }

  // Keep paneTabs & paneActiveTab synced
  const prevLeftLen = ws.paneTabs.left.length;
  const prevRightLen = ws.paneTabs.right.length;
  let nextLeft = ws.paneTabs.left.filter((tab) => tab.kind !== 'visio' || currIds.has(tab.id));
  let nextRight = ws.paneTabs.right.filter((tab) => tab.kind !== 'visio' || currIds.has(tab.id));
  let nextActiveLeft = ws.paneActiveTab.left;
  let nextActiveRight = ws.paneActiveTab.right;
  let nextFocusedPane = ws.focusedPane;

  for (const id of addedIds) {
    const tab: WorkspaceTabRef = { kind: 'visio', id };
    const targetSide =
      pendingNewTabPane ??
      resolvePreferredSideForTab(tab, ws.rememberSplitTabLayout, ws.savedSplitAssignments);
    if (pendingNewTabPane) pendingNewTabPane = null;

    if (targetSide === 'left') {
      if (!nextLeft.some((t) => sameTab(t, tab))) nextLeft = [...nextLeft, tab];
      nextActiveLeft = tab;
    } else {
      if (!nextRight.some((t) => sameTab(t, tab))) nextRight = [...nextRight, tab];
      nextActiveRight = tab;
    }
    if (!isSyncingWorkspace) {
      nextFocusedPane = targetSide;
    }
  }

  // Ensure any doc already in openDocuments but missing from both panes is placed
  for (const doc of state.openDocuments) {
    const tab: WorkspaceTabRef = { kind: 'visio', id: doc.id };
    if (
      !nextLeft.some((t) => sameTab(t, tab)) &&
      !nextRight.some((t) => sameTab(t, tab))
    ) {
      const targetSide = resolvePreferredSideForTab(
        tab,
        ws.rememberSplitTabLayout,
        ws.savedSplitAssignments,
      );
      if (targetSide === 'left') nextLeft = [...nextLeft, tab];
      else nextRight = [...nextRight, tab];
    }
  }

  nextActiveLeft = pickActiveTabForPane(nextLeft, nextActiveLeft);
  nextActiveRight = pickActiveTabForPane(nextRight, nextActiveRight);

  let nextActiveMode = ws.activeMode;
  let nextActivePane = ws.activePane;

  if (!isSyncingWorkspace) {
    if ((added || state.activeDocumentId !== prev.activeDocumentId) && state.activeDocumentId !== '') {
      nextActiveMode = 'visio';
      nextActivePane = 'visio';
      const activeTab: WorkspaceTabRef = { kind: 'visio', id: state.activeDocumentId };
      if (nextLeft.some((t) => sameTab(t, activeTab))) {
        nextActiveLeft = activeTab;
        nextFocusedPane = 'left';
      } else if (nextRight.some((t) => sameTab(t, activeTab))) {
        nextActiveRight = activeTab;
        nextFocusedPane = 'right';
      }
    } else if (
      state.openDocuments.length === 0 &&
      ws.activeMode === 'visio' &&
      useSheetStore.getState().hasOpenWorkbook
    ) {
      nextActiveMode = 'sheet';
      nextActivePane = 'sheet';
    }
  }

  // Check Document Split View invariants for Visio
  let exitSplitDueToSync = false;
  let nextDocSplitPages = ws.documentSplitPages;
  let nextDocSplitZooms = ws.documentSplitZooms;
  if (
    !isSyncingWorkspace &&
    ws.layoutMode === 'split' &&
    ws.splitKind === 'document' &&
    ws.documentSplitTarget?.kind === 'visio'
  ) {
    const targetId = ws.documentSplitTarget.id;
    const stillOpen = currIds.has(targetId);
    const switchedAway = state.activeDocumentId !== targetId;
    if (!stillOpen || switchedAway || state.doc.pages.length < 2) {
      exitSplitDueToSync = true;
    } else {
      const pageIds = state.doc.pages.map((p) => p.id);
      let leftP = ws.documentSplitPages.left;
      let rightP = ws.documentSplitPages.right;
      if (leftP === null || !pageIds.includes(leftP)) {
        leftP = pageIds.find((id) => id !== rightP) ?? pageIds[0];
      }
      if (rightP === null || !pageIds.includes(rightP) || rightP === leftP) {
        rightP = pageIds.find((id) => id !== leftP) ?? pageIds[1] ?? pageIds[0];
      }
      if (state.activePageId !== prev.activePageId && pageIds.includes(state.activePageId)) {
        const otherSide = getOtherSide(nextFocusedPane);
        const otherPage = otherSide === 'left' ? leftP : rightP;
        if (state.activePageId === otherPage) {
          nextFocusedPane = otherSide;
        } else if (nextFocusedPane === 'left') {
          leftP = state.activePageId;
        } else {
          rightP = state.activePageId;
        }
      }
      if (leftP !== ws.documentSplitPages.left || rightP !== ws.documentSplitPages.right) {
        nextDocSplitPages = { left: leftP, right: rightP };
      }
      if (nextFocusedPane !== ws.focusedPane) {
        const targetZoom = ws.documentSplitZooms[nextFocusedPane];
        if (useEditorStore.getState().zoom !== targetZoom) {
          runWithSyncGuard(() => {
            useEditorStore.getState().setZoom(targetZoom);
          });
        }
      } else if (state.zoom !== prev.zoom) {
        nextDocSplitZooms = { ...ws.documentSplitZooms, [nextFocusedPane]: state.zoom };
      }
    }
  }

  // Auto-exit Standard Split if closing a tab emptied a previously populated pane while the other still has tabs
  if (
    !isSyncingWorkspace &&
    !exitSplitDueToSync &&
    removedIds.length > 0 &&
    ws.layoutMode === 'split' &&
    ws.splitKind === 'workspace'
  ) {
    const leftEmptied = prevLeftLen > 0 && nextLeft.length === 0 && nextRight.length > 0;
    const rightEmptied = prevRightLen > 0 && nextRight.length === 0 && nextLeft.length > 0;
    if (leftEmptied || rightEmptied) {
      exitSplitDueToSync = true;
      const survivor = leftEmptied ? nextActiveRight : nextActiveLeft;
      if (survivor) {
        nextActiveMode = survivor.kind;
        nextActivePane = survivor.kind;
        nextFocusedPane = leftEmptied ? 'right' : 'left';
      }
    }
  }

  const orderChanged = !sameTabOrder(ws.tabOrder, nextTabOrder);
  const panesChanged =
    !sameTabOrder(ws.paneTabs.left, nextLeft) ||
    !sameTabOrder(ws.paneTabs.right, nextRight) ||
    !sameTab(ws.paneActiveTab.left, nextActiveLeft) ||
    !sameTab(ws.paneActiveTab.right, nextActiveRight);
  const modeChanged =
    nextActiveMode !== ws.activeMode ||
    nextActivePane !== ws.activePane ||
    nextFocusedPane !== ws.focusedPane;
  const docSplitChanged =
    nextDocSplitPages !== ws.documentSplitPages ||
    nextDocSplitZooms !== ws.documentSplitZooms;

  if (orderChanged || panesChanged || modeChanged || docSplitChanged) {
    useWorkspaceStore.setState({
      ...(orderChanged ? { tabOrder: nextTabOrder } : {}),
      ...(panesChanged
        ? {
            paneTabs: { left: nextLeft, right: nextRight },
            paneActiveTab: { left: nextActiveLeft, right: nextActiveRight },
          }
        : {}),
      ...(modeChanged
        ? { activeMode: nextActiveMode, activePane: nextActivePane, focusedPane: nextFocusedPane }
        : {}),
      ...(nextDocSplitPages !== ws.documentSplitPages
        ? { documentSplitPages: nextDocSplitPages }
        : {}),
      ...(nextDocSplitZooms !== ws.documentSplitZooms
        ? { documentSplitZooms: nextDocSplitZooms }
        : {}),
    });
  }

  if (exitSplitDueToSync) {
    useWorkspaceStore.getState().exitSplitMode();
  }
});

// Sync Spreadsheet workbook tabs into the unified workspace.
useSheetStore.subscribe((state, prev) => {
  const prevIds = new Set(prev.openWorkbooks.map((w) => w.id));
  const currIds = new Set(state.openWorkbooks.map((w) => w.id));

  let added = false;
  const addedIds: string[] = [];
  for (const id of currIds) {
    if (!prevIds.has(id)) {
      added = true;
      addedIds.push(id);
    }
  }
  const removedIds: string[] = [];
  for (const id of prevIds) {
    if (!currIds.has(id)) {
      removedIds.push(id);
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

  const prevLeftLen = ws.paneTabs.left.length;
  const prevRightLen = ws.paneTabs.right.length;
  let nextLeft = ws.paneTabs.left.filter((tab) => tab.kind !== 'sheet' || currIds.has(tab.id));
  let nextRight = ws.paneTabs.right.filter((tab) => tab.kind !== 'sheet' || currIds.has(tab.id));
  let nextActiveLeft = ws.paneActiveTab.left;
  let nextActiveRight = ws.paneActiveTab.right;
  let nextFocusedPane = ws.focusedPane;

  for (const id of addedIds) {
    const tab: WorkspaceTabRef = { kind: 'sheet', id };
    const targetSide =
      pendingNewTabPane ??
      resolvePreferredSideForTab(tab, ws.rememberSplitTabLayout, ws.savedSplitAssignments);
    if (pendingNewTabPane) pendingNewTabPane = null;

    if (targetSide === 'left') {
      if (!nextLeft.some((t) => sameTab(t, tab))) nextLeft = [...nextLeft, tab];
      nextActiveLeft = tab;
    } else {
      if (!nextRight.some((t) => sameTab(t, tab))) nextRight = [...nextRight, tab];
      nextActiveRight = tab;
    }
    if (!isSyncingWorkspace) {
      nextFocusedPane = targetSide;
    }
  }

  for (const wb of state.openWorkbooks) {
    const tab: WorkspaceTabRef = { kind: 'sheet', id: wb.id };
    if (
      !nextLeft.some((t) => sameTab(t, tab)) &&
      !nextRight.some((t) => sameTab(t, tab))
    ) {
      const targetSide = resolvePreferredSideForTab(
        tab,
        ws.rememberSplitTabLayout,
        ws.savedSplitAssignments,
      );
      if (targetSide === 'left') nextLeft = [...nextLeft, tab];
      else nextRight = [...nextRight, tab];
    }
  }

  nextActiveLeft = pickActiveTabForPane(nextLeft, nextActiveLeft);
  nextActiveRight = pickActiveTabForPane(nextRight, nextActiveRight);

  let nextActiveMode = ws.activeMode;
  let nextActivePane = ws.activePane;

  if (!isSyncingWorkspace) {
    if ((added || state.activeWorkbookId !== prev.activeWorkbookId) && state.activeWorkbookId !== '') {
      nextActiveMode = 'sheet';
      nextActivePane = 'sheet';
      const activeTab: WorkspaceTabRef = { kind: 'sheet', id: state.activeWorkbookId };
      if (nextLeft.some((t) => sameTab(t, activeTab))) {
        nextActiveLeft = activeTab;
        nextFocusedPane = 'left';
      } else if (nextRight.some((t) => sameTab(t, activeTab))) {
        nextActiveRight = activeTab;
        nextFocusedPane = 'right';
      }
    } else if (
      state.openWorkbooks.length === 0 &&
      ws.activeMode === 'sheet' &&
      useEditorStore.getState().hasOpenDocument
    ) {
      nextActiveMode = 'visio';
      nextActivePane = 'visio';
    }
  }

  // Check Document Split View invariants for Spreadsheets
  let exitSplitDueToSync = false;
  let nextDocSplitSheets = ws.documentSplitSheets;
  let nextDocSplitZooms = ws.documentSplitZooms;
  if (
    !isSyncingWorkspace &&
    ws.layoutMode === 'split' &&
    ws.splitKind === 'document' &&
    ws.documentSplitTarget?.kind === 'sheet'
  ) {
    const targetId = ws.documentSplitTarget.id;
    const activeWb = state.openWorkbooks.find((w) => w.id === targetId);
    const switchedAway = state.activeWorkbookId !== targetId;
    if (!activeWb || switchedAway || activeWb.workbook.sheets.length < 2) {
      exitSplitDueToSync = true;
    } else {
      const sheetIds = activeWb.workbook.sheets.map((s) => s.id);
      const prevActiveWb = prev.openWorkbooks.find((w) => w.id === targetId);
      let leftS = ws.documentSplitSheets.left;
      let rightS = ws.documentSplitSheets.right;
      if (leftS === null || !sheetIds.includes(leftS)) {
        leftS = sheetIds.find((id) => id !== rightS) ?? sheetIds[0];
      }
      if (rightS === null || !sheetIds.includes(rightS) || rightS === leftS) {
        rightS = sheetIds.find((id) => id !== leftS) ?? sheetIds[1] ?? sheetIds[0];
      }
      if (
        prevActiveWb &&
        activeWb.activeSheetId !== prevActiveWb.activeSheetId &&
        sheetIds.includes(activeWb.activeSheetId)
      ) {
        const otherSide = getOtherSide(nextFocusedPane);
        const otherSheet = otherSide === 'left' ? leftS : rightS;
        if (activeWb.activeSheetId === otherSheet) {
          nextFocusedPane = otherSide;
        } else if (nextFocusedPane === 'left') {
          leftS = activeWb.activeSheetId;
        } else {
          rightS = activeWb.activeSheetId;
        }
      }
      if (leftS !== ws.documentSplitSheets.left || rightS !== ws.documentSplitSheets.right) {
        nextDocSplitSheets = { left: leftS, right: rightS };
      }
      if (nextFocusedPane !== ws.focusedPane) {
        const targetZoom = ws.documentSplitZooms[nextFocusedPane];
        if (useSheetStore.getState().zoom !== targetZoom) {
          runWithSyncGuard(() => {
            useSheetStore.getState().setZoom(targetZoom);
          });
        }
      } else if (state.zoom !== prev.zoom) {
        nextDocSplitZooms = { ...ws.documentSplitZooms, [nextFocusedPane]: state.zoom };
      }
    }
  }

  // Auto-exit Standard Split if closing a tab emptied a previously populated pane while the other still has tabs
  if (
    !isSyncingWorkspace &&
    !exitSplitDueToSync &&
    removedIds.length > 0 &&
    ws.layoutMode === 'split' &&
    ws.splitKind === 'workspace'
  ) {
    const leftEmptied = prevLeftLen > 0 && nextLeft.length === 0 && nextRight.length > 0;
    const rightEmptied = prevRightLen > 0 && nextRight.length === 0 && nextLeft.length > 0;
    if (leftEmptied || rightEmptied) {
      exitSplitDueToSync = true;
      const survivor = leftEmptied ? nextActiveRight : nextActiveLeft;
      if (survivor) {
        nextActiveMode = survivor.kind;
        nextActivePane = survivor.kind;
        nextFocusedPane = leftEmptied ? 'right' : 'left';
      }
    }
  }

  const orderChanged = !sameTabOrder(ws.tabOrder, nextTabOrder);
  const panesChanged =
    !sameTabOrder(ws.paneTabs.left, nextLeft) ||
    !sameTabOrder(ws.paneTabs.right, nextRight) ||
    !sameTab(ws.paneActiveTab.left, nextActiveLeft) ||
    !sameTab(ws.paneActiveTab.right, nextActiveRight);
  const modeChanged =
    nextActiveMode !== ws.activeMode ||
    nextActivePane !== ws.activePane ||
    nextFocusedPane !== ws.focusedPane;
  const docSplitChanged =
    nextDocSplitSheets !== ws.documentSplitSheets ||
    nextDocSplitZooms !== ws.documentSplitZooms;

  if (orderChanged || panesChanged || modeChanged || docSplitChanged) {
    useWorkspaceStore.setState({
      ...(orderChanged ? { tabOrder: nextTabOrder } : {}),
      ...(panesChanged
        ? {
            paneTabs: { left: nextLeft, right: nextRight },
            paneActiveTab: { left: nextActiveLeft, right: nextActiveRight },
          }
        : {}),
      ...(modeChanged
        ? { activeMode: nextActiveMode, activePane: nextActivePane, focusedPane: nextFocusedPane }
        : {}),
      ...(nextDocSplitSheets !== ws.documentSplitSheets
        ? { documentSplitSheets: nextDocSplitSheets }
        : {}),
      ...(nextDocSplitZooms !== ws.documentSplitZooms
        ? { documentSplitZooms: nextDocSplitZooms }
        : {}),
    });
  }

  if (exitSplitDueToSync) {
    useWorkspaceStore.getState().exitSplitMode();
  }
});
