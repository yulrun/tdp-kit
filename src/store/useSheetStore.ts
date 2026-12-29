/**
 * Isolated Zustand store for Excel / Google Sheets workbooks.
 * Kept completely separate from Visio's `useEditorStore` to guarantee zero regressions.
 */

import { create } from 'zustand';
import type {
  OpenWorkbookSession,
  SheetRibbonTabId,
  SWorkbook,
  SWorksheet,
} from '@/types/sheets';
import { detectWorkbookSourceFormat } from '@/utils/fileClassification';
import { clearDocumentFileHandle } from '@/utils/fileSystemAccess';

let workbookSeq = 1;
let worksheetSeq = 1;
let newBookCounter = 1;

function nextWorkbookId(): string {
  return `wb-${workbookSeq++}`;
}

function nextWorksheetId(): string {
  return `ws-${worksheetSeq++}`;
}

function clampZoom(zoom: number): number {
  if (!Number.isFinite(zoom)) return 1;
  return Math.max(0.25, Math.min(4, Math.round(zoom * 100) / 100));
}

function createWorksheet(name: string, options?: Partial<SWorksheet>): SWorksheet {
  return {
    id: nextWorksheetId(),
    name,
    rowCount: options?.rowCount ?? 100,
    colCount: options?.colCount ?? 26,
    showGridlines: options?.showGridlines ?? true,
    showHeadings: options?.showHeadings ?? true,
    frozenRows: options?.frozenRows ?? 0,
    frozenCols: options?.frozenCols ?? 0,
    tabColor: options?.tabColor,
  };
}

function getNextSheetName(sheets: readonly SWorksheet[]): string {
  const existing = new Set(sheets.map((s) => s.name.toLowerCase()));
  let idx = sheets.length + 1;
  while (existing.has(`sheet${idx}`)) {
    idx += 1;
  }
  return `Sheet${idx}`;
}

function getBaseTitle(fileName: string): string {
  return fileName.replace(/\.[^.]+$/, '').trim() || fileName;
}

export interface SheetStoreState {
  hasOpenWorkbook: boolean;
  openWorkbooks: OpenWorkbookSession[];
  activeWorkbookId: string;
  activeRibbonTab: SheetRibbonTabId;
  showFormulaBar: boolean;
  showGridlines: boolean;
  showHeadings: boolean;
  zoom: number;
  statusMessage: string | null;

  newWorkbook: (fileName?: string) => string;
  openWorkbookBytes: (bytes: Uint8Array, fileName: string) => Promise<string>;
  switchWorkbook: (id: string) => void;
  closeWorkbook: (id: string) => void;
  requestCloseWorkbook: (id: string) => void;
  setActiveSheet: (sheetId: string) => void;
  addWorksheet: (name?: string) => string;
  renameWorksheet: (sheetId: string, name: string) => void;
  deleteWorksheet: (sheetId: string) => void;
  setActiveRibbonTab: (tab: SheetRibbonTabId) => void;
  toggleSheetViewOption: (key: 'showFormulaBar' | 'showGridlines' | 'showHeadings') => void;
  setZoom: (zoom: number) => void;
  setStatusMessage: (msg: string | null) => void;
  resetStore: () => void;
}

export const useSheetStore = create<SheetStoreState>((set, get) => ({
  hasOpenWorkbook: false,
  openWorkbooks: [],
  activeWorkbookId: '',
  activeRibbonTab: 'home',
  showFormulaBar: true,
  showGridlines: true,
  showHeadings: true,
  zoom: 1,
  statusMessage: null,

  newWorkbook: (fileName) => {
    const resolvedName = fileName?.trim() || `Book${newBookCounter++}.xlsx`;
    const id = nextWorkbookId();
    const firstSheet = createWorksheet('Sheet1');
    const now = new Date().toISOString();
    const workbook: SWorkbook = {
      id,
      metadata: {
        fileName: resolvedName,
        title: getBaseTitle(resolvedName),
        createdAt: now,
        modifiedAt: now,
        sourceFormat: 'new',
        hasMacros: false,
      },
      sheets: [firstSheet],
      activeSheetId: firstSheet.id,
      warnings: [],
    };
    const session: OpenWorkbookSession = {
      id,
      workbook,
      activeSheetId: firstSheet.id,
      zoom: 1,
      hasUnsavedChanges: false,
      lastAutoSavedAt: null,
    };

    set((state) => {
      const synced = state.openWorkbooks.map((s) =>
        s.id === state.activeWorkbookId ? { ...s, zoom: state.zoom } : s,
      );
      return {
        openWorkbooks: [...synced, session],
        activeWorkbookId: id,
        hasOpenWorkbook: true,
        zoom: 1,
        statusMessage: `Created "${resolvedName}".`,
      };
    });

    return id;
  },

  openWorkbookBytes: async (bytes, fileName) => {
    const sourceFormat = detectWorkbookSourceFormat(fileName);
    const id = nextWorkbookId();
    const firstSheet = createWorksheet('Sheet1');
    const now = new Date().toISOString();
    const stageNotice =
      `Loaded "${fileName}" (${sourceFormat.toUpperCase()}, ${Math.max(1, Math.round(bytes.byteLength / 1024))} KB). ` +
      'Full cell, formula, and formatting decoding arrives in Stage 2 (MT2).';

    const workbook: SWorkbook = {
      id,
      metadata: {
        fileName,
        title: getBaseTitle(fileName),
        createdAt: now,
        modifiedAt: now,
        sourceFormat,
        byteSize: bytes.byteLength,
        hasMacros: sourceFormat === 'xlsm',
      },
      sheets: [firstSheet],
      activeSheetId: firstSheet.id,
      warnings: [stageNotice],
    };

    const session: OpenWorkbookSession = {
      id,
      workbook,
      activeSheetId: firstSheet.id,
      zoom: 1,
      hasUnsavedChanges: false,
      lastAutoSavedAt: null,
    };

    set((state) => {
      const synced = state.openWorkbooks.map((s) =>
        s.id === state.activeWorkbookId ? { ...s, zoom: state.zoom } : s,
      );
      return {
        openWorkbooks: [...synced, session],
        activeWorkbookId: id,
        hasOpenWorkbook: true,
        zoom: 1,
        statusMessage: stageNotice,
      };
    });

    return id;
  },

  switchWorkbook: (id) => {
    const state = get();
    if (id === state.activeWorkbookId) return;
    const target = state.openWorkbooks.find((s) => s.id === id);
    if (!target) return;

    const synced = state.openWorkbooks.map((s) =>
      s.id === state.activeWorkbookId ? { ...s, zoom: state.zoom } : s,
    );
    set({
      openWorkbooks: synced,
      activeWorkbookId: target.id,
      hasOpenWorkbook: true,
      zoom: target.zoom,
    });
  },

  closeWorkbook: (id) => {
    clearDocumentFileHandle(id);
    set((state) => {
      const idx = state.openWorkbooks.findIndex((s) => s.id === id);
      if (idx < 0) return state;

      const remaining = state.openWorkbooks.filter((s) => s.id !== id);
      if (remaining.length === 0) {
        return {
          openWorkbooks: [],
          activeWorkbookId: '',
          hasOpenWorkbook: false,
          zoom: 1,
          statusMessage: null,
        };
      }

      if (state.activeWorkbookId !== id) {
        return {
          openWorkbooks: remaining,
        };
      }

      const nextIdx = Math.min(idx, remaining.length - 1);
      const next = remaining[nextIdx];
      return {
        openWorkbooks: remaining,
        activeWorkbookId: next.id,
        hasOpenWorkbook: true,
        zoom: next.zoom,
      };
    });
  },

  requestCloseWorkbook: (id) => {
    // Stage 6 adds Save-Before-Close prompts for dirty workbooks.
    get().closeWorkbook(id);
  },

  setActiveSheet: (sheetId) => {
    set((state) => ({
      openWorkbooks: state.openWorkbooks.map((s) => {
        if (s.id !== state.activeWorkbookId) return s;
        if (!s.workbook.sheets.some((ws) => ws.id === sheetId)) return s;
        return {
          ...s,
          activeSheetId: sheetId,
          workbook: { ...s.workbook, activeSheetId: sheetId },
        };
      }),
    }));
  },

  addWorksheet: (name) => {
    const state = get();
    const active = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    if (!active) return '';

    const resolvedName = name?.trim() || getNextSheetName(active.workbook.sheets);
    const sheet = createWorksheet(resolvedName);

    set((curr) => ({
      openWorkbooks: curr.openWorkbooks.map((s) => {
        if (s.id !== curr.activeWorkbookId) return s;
        return {
          ...s,
          activeSheetId: sheet.id,
          workbook: {
            ...s.workbook,
            sheets: [...s.workbook.sheets, sheet],
            activeSheetId: sheet.id,
            metadata: {
              ...s.workbook.metadata,
              modifiedAt: new Date().toISOString(),
            },
          },
        };
      }),
    }));

    return sheet.id;
  },

  renameWorksheet: (sheetId, name) => {
    const trimmed = name.trim();
    if (!trimmed) return;
    set((state) => ({
      openWorkbooks: state.openWorkbooks.map((s) => {
        if (s.id !== state.activeWorkbookId) return s;
        return {
          ...s,
          workbook: {
            ...s.workbook,
            sheets: s.workbook.sheets.map((ws) =>
              ws.id === sheetId ? { ...ws, name: trimmed } : ws,
            ),
            metadata: {
              ...s.workbook.metadata,
              modifiedAt: new Date().toISOString(),
            },
          },
        };
      }),
    }));
  },

  deleteWorksheet: (sheetId) => {
    set((state) => ({
      openWorkbooks: state.openWorkbooks.map((s) => {
        if (s.id !== state.activeWorkbookId) return s;
        if (s.workbook.sheets.length <= 1) return s;
        const idx = s.workbook.sheets.findIndex((ws) => ws.id === sheetId);
        if (idx < 0) return s;

        const remaining = s.workbook.sheets.filter((ws) => ws.id !== sheetId);
        const nextActiveId =
          s.activeSheetId === sheetId
            ? remaining[Math.min(idx, remaining.length - 1)].id
            : s.activeSheetId;

        return {
          ...s,
          activeSheetId: nextActiveId,
          workbook: {
            ...s.workbook,
            sheets: remaining,
            activeSheetId: nextActiveId,
            metadata: {
              ...s.workbook.metadata,
              modifiedAt: new Date().toISOString(),
            },
          },
        };
      }),
    }));
  },

  setActiveRibbonTab: (tab) => set({ activeRibbonTab: tab }),

  toggleSheetViewOption: (key) =>
    set((state) => ({
      [key]: !state[key],
    })),

  setZoom: (zoom) => {
    const clamped = clampZoom(zoom);
    set((state) => ({
      zoom: clamped,
      openWorkbooks: state.openWorkbooks.map((s) =>
        s.id === state.activeWorkbookId ? { ...s, zoom: clamped } : s,
      ),
    }));
  },

  setStatusMessage: (msg) => set({ statusMessage: msg }),

  resetStore: () => {
    workbookSeq = 1;
    worksheetSeq = 1;
    newBookCounter = 1;
    set({
      hasOpenWorkbook: false,
      openWorkbooks: [],
      activeWorkbookId: '',
      activeRibbonTab: 'home',
      showFormulaBar: true,
      showGridlines: true,
      showHeadings: true,
      zoom: 1,
      statusMessage: null,
    });
  },
}));
