/**
 * Isolated Zustand store for Excel / Google Sheets workbooks.
 * Kept completely separate from Visio's `useEditorStore` to guarantee zero regressions.
 */

import { create } from 'zustand';
import { cellKey, expandRange } from '@/core/sheets/cellAddress';
import {
  createAddSheetCommand,
  createDeleteSheetCommand,
  createRenameSheetCommand,
  createReorderSheetCommand,
  createSetCellCommand,
  createSetCellsBatchCommand,
  SheetCommandStack,
  type CellPatch,
} from '@/core/sheets/commandStack';
import { readWorkbookBytes, writeWorkbookBytes } from '@/core/sheets/formats/io';
import { evaluateWorkbook } from '@/core/sheets/formula/evaluator';
import {
  createEmptyWorkbook,
  createEmptyWorksheet,
  getNextWorksheetName,
  parseUserCellInput,
} from '@/core/sheets/workbookFactory';
import type {
  OpenWorkbookSession,
  SheetRibbonTabId,
  SpreadsheetFormat,
  SRangeRef,
  SWorkbook,
} from '@/types/sheets';
import { clearDocumentFileHandle } from '@/utils/fileSystemAccess';

let workbookSeq = 1;
let worksheetSeq = 1;
let newBookCounter = 1;

const commandStacks = new Map<string, SheetCommandStack>();

function nextWorkbookId(): string {
  return `wb-${workbookSeq++}`;
}

function nextWorksheetId(): string {
  return `ws-${worksheetSeq++}`;
}

function getOrCreateStack(workbookId: string): SheetCommandStack {
  let stack = commandStacks.get(workbookId);
  if (!stack) {
    stack = new SheetCommandStack({ maxDepth: 100 });
    commandStacks.set(workbookId, stack);
  }
  return stack;
}

function syncStackMeta(session: OpenWorkbookSession, stack: SheetCommandStack): OpenWorkbookSession {
  return {
    ...session,
    canUndo: stack.canUndo,
    canRedo: stack.canRedo,
    undoLabel: stack.undoLabel,
    redoLabel: stack.redoLabel,
  };
}

function clampZoom(zoom: number): number {
  if (!Number.isFinite(zoom)) return 1;
  return Math.max(0.25, Math.min(4, Math.round(zoom * 100) / 100));
}

function countWorkbookFormulas(workbook: SWorkbook): number {
  let count = 0;
  for (const ws of workbook.sheets) {
    for (const cell of Object.values(ws.cells)) {
      if (cell.formula !== undefined) {
        count += 1;
      }
    }
  }
  return count;
}

function applyStackMutation(
  sessions: OpenWorkbookSession[],
  workbookId: string,
  mutator: (workbook: SWorkbook, stack: SheetCommandStack) => SWorkbook,
  statusMessage?: string | null,
): { openWorkbooks: OpenWorkbookSession[]; statusMessage?: string | null } {
  const stack = getOrCreateStack(workbookId);
  const next = sessions.map((session) => {
    if (session.id !== workbookId) return session;
    const nextWorkbook = mutator(session.workbook, stack);
    if (nextWorkbook === session.workbook) return session;
    const { workbook: evaluated, report } = evaluateWorkbook(nextWorkbook);
    const activeSheetId = evaluated.sheets.some((ws) => ws.id === evaluated.activeSheetId)
      ? evaluated.activeSheetId
      : evaluated.sheets[0]?.id ?? '';
    return syncStackMeta(
      {
        ...session,
        workbook: evaluated,
        activeSheetId,
        hasUnsavedChanges: true,
        circularRefs: report.circularCells,
        formulaCount: countWorkbookFormulas(evaluated),
      },
      stack,
    );
  });
  return statusMessage === undefined
    ? { openWorkbooks: next }
    : { openWorkbooks: next, statusMessage };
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
  saveWorkbookBytes: (format?: SpreadsheetFormat, workbookId?: string) => Promise<Uint8Array>;
  markWorkbookSaved: (fileName?: string, format?: SpreadsheetFormat) => void;
  switchWorkbook: (id: string) => void;
  closeWorkbook: (id: string) => void;
  requestCloseWorkbook: (id: string) => void;
  setActiveSheet: (sheetId: string) => void;
  addWorksheet: (name?: string) => string;
  renameWorksheet: (sheetId: string, name: string) => void;
  deleteWorksheet: (sheetId: string) => void;
  reorderWorksheet: (sheetId: string, toIndex: number) => void;
  setCellInput: (row: number, col: number, rawInput: string, sheetId?: string) => void;
  clearCellRange: (range: SRangeRef, sheetId?: string) => void;
  recalculateWorkbook: () => void;
  undo: () => void;
  redo: () => void;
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
    const workbook = createEmptyWorkbook(resolvedName, 'new', id);
    const firstSheet = workbook.sheets[0];
    if (firstSheet) {
      firstSheet.id = nextWorksheetId();
      workbook.activeSheetId = firstSheet.id;
    }

    const stack = new SheetCommandStack({ maxDepth: 100 });
    commandStacks.set(id, stack);

    const session = syncStackMeta(
      {
        id,
        workbook,
        activeSheetId: workbook.activeSheetId,
        zoom: 1,
        hasUnsavedChanges: false,
        lastAutoSavedAt: null,
        canUndo: false,
        canRedo: false,
        undoLabel: null,
        redoLabel: null,
        circularRefs: [],
        formulaCount: 0,
      },
      stack,
    );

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
    const parsed = await readWorkbookBytes(bytes, fileName);
    const id = nextWorkbookId();
    const rawWorkbook: SWorkbook = {
      ...parsed,
      id,
      activeSheetId: parsed.sheets.some((ws) => ws.id === parsed.activeSheetId)
        ? parsed.activeSheetId
        : parsed.sheets[0]?.id ?? '',
    };
    const { workbook, report } = evaluateWorkbook(rawWorkbook, {
      preserveCachedOnUnknownName: true,
    });
    const formulaCount = countWorkbookFormulas(workbook);

    const stack = new SheetCommandStack({ maxDepth: 100 });
    commandStacks.set(id, stack);

    const activeSheet =
      workbook.sheets.find((ws) => ws.id === workbook.activeSheetId) ?? workbook.sheets[0];
    const fmtLabel = workbook.metadata.sourceFormat.toUpperCase();
    const sizeKb = Math.max(1, Math.round(bytes.byteLength / 1024));
    const macroSuffix = workbook.metadata.hasMacros ? ' (macros preserved, no VBA exec)' : '';
    const legacySuffix = workbook.metadata.legacyUpgradeRequired
      ? ' — Save upgrades non-destructively to .xlsx'
      : '';
    const circularSuffix =
      report.circularCells.length > 0
        ? ` — Circular ref: ${report.circularCells.slice(0, 3).join(', ')}`
        : '';
    const statusMessage =
      `Opened "${fileName}" (${fmtLabel}, ${sizeKb} KB, ${workbook.sheets.length} sheet` +
      `${workbook.sheets.length === 1 ? '' : 's'})${macroSuffix}${legacySuffix}${circularSuffix}.`;

    const session = syncStackMeta(
      {
        id,
        workbook,
        activeSheetId: workbook.activeSheetId,
        zoom: 1,
        hasUnsavedChanges: false,
        lastAutoSavedAt: null,
        canUndo: false,
        canRedo: false,
        undoLabel: null,
        redoLabel: null,
        circularRefs: report.circularCells,
        formulaCount,
      },
      stack,
    );

    set((state) => {
      const synced = state.openWorkbooks.map((s) =>
        s.id === state.activeWorkbookId ? { ...s, zoom: state.zoom } : s,
      );
      return {
        openWorkbooks: [...synced, session],
        activeWorkbookId: id,
        hasOpenWorkbook: true,
        zoom: 1,
        showGridlines: activeSheet ? activeSheet.showGridlines : state.showGridlines,
        showHeadings: activeSheet ? activeSheet.showHeadings : state.showHeadings,
        statusMessage,
      };
    });

    return id;
  },

  saveWorkbookBytes: async (format, workbookId) => {
    const state = get();
    const targetId = workbookId ?? state.activeWorkbookId;
    const session = state.openWorkbooks.find((s) => s.id === targetId);
    if (!session) {
      throw new Error('No open workbook to save.');
    }
    return writeWorkbookBytes(session.workbook, format);
  },

  markWorkbookSaved: (fileName, format) => {
    set((state) => ({
      openWorkbooks: state.openWorkbooks.map((session) => {
        if (session.id !== state.activeWorkbookId) return session;
        const nextFileName = fileName?.trim() || session.workbook.metadata.fileName;
        const nextFormat = format ?? session.workbook.metadata.sourceFormat;
        return {
          ...session,
          hasUnsavedChanges: false,
          workbook: {
            ...session.workbook,
            metadata: {
              ...session.workbook.metadata,
              fileName: nextFileName,
              modifiedAt: new Date().toISOString(),
              sourceFormat: nextFormat,
              legacyUpgradeRequired:
                nextFormat === 'xls' ? session.workbook.metadata.legacyUpgradeRequired : false,
              hasMacros:
                nextFormat === 'xlsx' ||
                nextFormat === 'ods' ||
                nextFormat === 'csv' ||
                nextFormat === 'tsv'
                  ? false
                  : session.workbook.metadata.hasMacros,
            },
          },
        };
      }),
    }));
  },

  switchWorkbook: (id) => {
    const state = get();
    if (id === state.activeWorkbookId) return;
    const target = state.openWorkbooks.find((s) => s.id === id);
    if (!target) return;

    const synced = state.openWorkbooks.map((s) =>
      s.id === state.activeWorkbookId ? { ...s, zoom: state.zoom } : s,
    );
    const activeSheet =
      target.workbook.sheets.find((ws) => ws.id === target.activeSheetId) ??
      target.workbook.sheets[0];

    set({
      openWorkbooks: synced,
      activeWorkbookId: target.id,
      hasOpenWorkbook: true,
      zoom: target.zoom,
      showGridlines: activeSheet ? activeSheet.showGridlines : state.showGridlines,
      showHeadings: activeSheet ? activeSheet.showHeadings : state.showHeadings,
    });
  },

  closeWorkbook: (id) => {
    clearDocumentFileHandle(id);
    commandStacks.delete(id);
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

    const resolvedName = name?.trim() || getNextWorksheetName(active.workbook.sheets);
    const maxSheetId = active.workbook.sheets.reduce((m, s) => Math.max(m, s.sheetId ?? 0), 0);
    const sheet = createEmptyWorksheet(nextWorksheetId(), resolvedName, maxSheetId + 1);

    set((curr) =>
      applyStackMutation(curr.openWorkbooks, curr.activeWorkbookId, (wb, stack) =>
        stack.execute(createAddSheetCommand(sheet), wb),
      ),
    );

    return sheet.id;
  },

  renameWorksheet: (sheetId, name) => {
    const trimmed = name.trim();
    if (!trimmed) return;
    set((curr) =>
      applyStackMutation(curr.openWorkbooks, curr.activeWorkbookId, (wb, stack) => {
        const target = wb.sheets.find((ws) => ws.id === sheetId);
        if (!target || target.name === trimmed) return wb;
        return stack.execute(createRenameSheetCommand(sheetId, trimmed), wb);
      }),
    );
  },

  deleteWorksheet: (sheetId) => {
    set((curr) =>
      applyStackMutation(curr.openWorkbooks, curr.activeWorkbookId, (wb, stack) => {
        if (wb.sheets.length <= 1) return wb;
        if (!wb.sheets.some((ws) => ws.id === sheetId)) return wb;
        return stack.execute(createDeleteSheetCommand(sheetId), wb);
      }),
    );
  },

  reorderWorksheet: (sheetId, toIndex) => {
    set((curr) =>
      applyStackMutation(curr.openWorkbooks, curr.activeWorkbookId, (wb, stack) => {
        const fromIndex = wb.sheets.findIndex((ws) => ws.id === sheetId);
        if (fromIndex < 0) return wb;
        const bounded = Math.max(0, Math.min(wb.sheets.length - 1, toIndex));
        if (fromIndex === bounded) return wb;
        return stack.execute(createReorderSheetCommand(fromIndex, bounded), wb);
      }),
    );
  },

  setCellInput: (row, col, rawInput, sheetId) => {
    set((curr) =>
      applyStackMutation(curr.openWorkbooks, curr.activeWorkbookId, (wb, stack) => {
        const targetSheetId = sheetId ?? wb.activeSheetId;
        const sheet = wb.sheets.find((ws) => ws.id === targetSheetId);
        if (!sheet) return wb;
        const existing = sheet.cells[cellKey(row, col)];
        const parsed = parseUserCellInput(rawInput, existing?.styleId);
        if (
          !existing &&
          parsed.type === 'empty' &&
          parsed.formula === undefined &&
          !parsed.styleId
        ) {
          return wb;
        }
        return stack.execute(createSetCellCommand(targetSheetId, row, col, parsed), wb);
      }),
    );
  },

  clearCellRange: (range, sheetId) => {
    set((curr) =>
      applyStackMutation(curr.openWorkbooks, curr.activeWorkbookId, (wb, stack) => {
        const targetSheetId = sheetId ?? wb.activeSheetId;
        const sheet = wb.sheets.find((ws) => ws.id === targetSheetId);
        if (!sheet) return wb;
        const refs = expandRange(range);
        const patches: CellPatch[] = [];
        for (const ref of refs) {
          const prev = sheet.cells[cellKey(ref.row, ref.col)];
          if (prev) {
            patches.push({ row: ref.row, col: ref.col, cell: undefined });
          }
        }
        if (patches.length === 0) return wb;
        return stack.execute(
          createSetCellsBatchCommand(targetSheetId, patches, 'Clear cells'),
          wb,
        );
      }),
    );
  },

  recalculateWorkbook: () => {
    const state = get();
    const session = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    if (!session) return;
    const { workbook: evaluated, report } = evaluateWorkbook(session.workbook, {
      preserveCachedOnUnknownName: false,
    });
    const formulaCount = countWorkbookFormulas(evaluated);
    const circularSuffix =
      report.circularCells.length > 0
        ? ` — Circular ref: ${report.circularCells.slice(0, 3).join(', ')}`
        : '';
    set((curr) => ({
      openWorkbooks: curr.openWorkbooks.map((s) =>
        s.id === session.id
          ? {
              ...s,
              workbook: evaluated,
              circularRefs: report.circularCells,
              formulaCount,
            }
          : s,
      ),
      statusMessage: `Recalculated ${report.evaluatedCount} formula${
        report.evaluatedCount === 1 ? '' : 's'
      }${report.errorCount > 0 ? ` (${report.errorCount} error${report.errorCount === 1 ? '' : 's'})` : ''}${circularSuffix}.`,
    }));
  },

  undo: () => {
    const state = get();
    const stack = commandStacks.get(state.activeWorkbookId);
    if (!stack || !stack.canUndo) return;
    const label = stack.undoLabel;
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, s) => s.undo(wb).state,
        label ? `Undid: ${label}` : 'Undid last change.',
      ),
    );
  },

  redo: () => {
    const state = get();
    const stack = commandStacks.get(state.activeWorkbookId);
    if (!stack || !stack.canRedo) return;
    const label = stack.redoLabel;
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, s) => s.redo(wb).state,
        label ? `Redid: ${label}` : 'Redid change.',
      ),
    );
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
    commandStacks.clear();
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
