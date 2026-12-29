/**
 * Isolated Zustand store for Excel / Google Sheets workbooks.
 * Kept completely separate from Visio's `useEditorStore` to guarantee zero regressions.
 */

import { create } from 'zustand';
import { cellKey, expandRange, normalizeRange } from '@/core/sheets/cellAddress';
import {
  buildPastePatchesFromInternal,
  buildPastePatchesFromMatrix,
  parseClipboardHtmlToMatrix,
  parseClipboardTextToMatrix,
  serializeSelectionToClipboard,
  type SheetClipboardPayload,
} from '@/core/sheets/clipboard';
import {
  createAddSheetCommand,
  createBatchColMetaCommand,
  createBatchRowMetaCommand,
  createDeleteColsCommand,
  createDeleteRowsCommand,
  createDeleteSheetCommand,
  createDuplicateSheetCommand,
  createInsertColsCommand,
  createInsertRowsCommand,
  createRenameSheetCommand,
  createReorderSheetCommand,
  createSetCellCommand,
  createSetCellsBatchCommand,
  createSetFreezePanesCommand,
  createSetSheetTabColorCommand,
  createSetStyleCommand,
  SheetCommandStack,
  type CellPatch,
} from '@/core/sheets/commandStack';
import { computeDragFillPatches } from '@/core/sheets/fillSeries';
import { readWorkbookBytes, writeWorkbookBytes } from '@/core/sheets/formats/io';
import { evaluateWorkbook } from '@/core/sheets/formula/evaluator';
import {
  computeAutoFitColWidthUnits,
  computeAutoFitRowHeightPt,
} from '@/core/sheets/gridGeometry';
import {
  cloneWorksheet,
  createEmptyWorkbook,
  createEmptyWorksheet,
  getNextWorksheetName,
  parseUserCellInput,
} from '@/core/sheets/workbookFactory';
import type {
  OpenWorkbookSession,
  SCellRef,
  SColMeta,
  SheetRibbonTabId,
  SpreadsheetFormat,
  SRangeRef,
  SRowMeta,
  SWorkbook,
  SWorksheet,
} from '@/types/sheets';
import { clearDocumentFileHandle } from '@/utils/fileSystemAccess';

const DEFAULT_CELL_REF: SCellRef = { row: 0, col: 0 };
const DEFAULT_SELECTION: SRangeRef = { startRow: 0, startCol: 0, endRow: 0, endCol: 0 };

function makeDuplicateSheetName(baseName: string, sheets: readonly SWorksheet[]): string {
  const existing = new Set(sheets.map((s) => s.name.toLowerCase()));
  const cleanBase = baseName.replace(/\s*\(\d+\)$/, '').trim() || 'Sheet';
  let idx = 2;
  while (idx < 10_000) {
    const candidate = `${cleanBase} (${idx})`;
    if (!existing.has(candidate.toLowerCase())) {
      return candidate;
    }
    idx += 1;
  }
  return getNextWorksheetName(sheets);
}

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
  activeCell: SCellRef;
  selection: SRangeRef;
  clipboard: SheetClipboardPayload | null;

  newWorkbook: (fileName?: string) => string;
  openWorkbookBytes: (bytes: Uint8Array, fileName: string) => Promise<string>;
  saveWorkbookBytes: (format?: SpreadsheetFormat, workbookId?: string) => Promise<Uint8Array>;
  markWorkbookSaved: (fileName?: string, format?: SpreadsheetFormat) => void;
  switchWorkbook: (id: string) => void;
  closeWorkbook: (id: string) => void;
  requestCloseWorkbook: (id: string) => void;
  setActiveSheet: (sheetId: string) => void;
  addWorksheet: (name?: string) => string;
  duplicateWorksheet: (sheetId: string) => string;
  renameWorksheet: (sheetId: string, name: string) => void;
  deleteWorksheet: (sheetId: string) => void;
  reorderWorksheet: (sheetId: string, toIndex: number) => void;
  setWorksheetTabColor: (sheetId: string, tabColor: string | undefined) => void;
  setSelection: (active: SCellRef, range?: SRangeRef) => void;
  setCellInput: (row: number, col: number, rawInput: string, sheetId?: string) => void;
  applyCellPatches: (patches: CellPatch[], label?: string, sheetId?: string) => void;
  clearCellRange: (range: SRangeRef, sheetId?: string) => void;
  fillRangeFromSource: (sourceRange: SRangeRef, targetRange: SRangeRef, sheetId?: string) => void;
  copySelection: (cut?: boolean) => { tsv: string; html: string } | null;
  pasteClipboard: (external?: { text?: string; html?: string }) => void;
  clearClipboard: () => void;
  setColWidth: (cols: number | number[], widthUnits: number | undefined, sheetId?: string) => void;
  setRowHeight: (rows: number | number[], heightPt: number | undefined, sheetId?: string) => void;
  autoFitColumns: (cols: number[], sheetId?: string) => void;
  autoFitRows: (rows: number[], sheetId?: string) => void;
  setFreezePanes: (frozenRows: number, frozenCols: number, sheetId?: string) => void;
  insertRows: (atRow: number, count?: number, sheetId?: string) => void;
  deleteRows: (atRow: number, count?: number, sheetId?: string) => void;
  insertCols: (atCol: number, count?: number, sheetId?: string) => void;
  deleteCols: (atCol: number, count?: number, sheetId?: string) => void;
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
  activeCell: DEFAULT_CELL_REF,
  selection: DEFAULT_SELECTION,
  clipboard: null,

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
        activeCell: DEFAULT_CELL_REF,
        selection: DEFAULT_SELECTION,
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
        activeCell: DEFAULT_CELL_REF,
        selection: DEFAULT_SELECTION,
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
      activeCell: DEFAULT_CELL_REF,
      selection: DEFAULT_SELECTION,
    });
  },

  closeWorkbook: (id) => {
    clearDocumentFileHandle(id);
    commandStacks.delete(id);
    set((state) => {
      const idx = state.openWorkbooks.findIndex((s) => s.id === id);
      if (idx < 0) return state;

      const remaining = state.openWorkbooks.filter((s) => s.id !== id);
      const nextClipboard =
        state.clipboard?.sourceWorkbookId === id ? null : state.clipboard;

      if (remaining.length === 0) {
        return {
          openWorkbooks: [],
          activeWorkbookId: '',
          hasOpenWorkbook: false,
          zoom: 1,
          statusMessage: null,
          activeCell: DEFAULT_CELL_REF,
          selection: DEFAULT_SELECTION,
          clipboard: nextClipboard,
        };
      }

      if (state.activeWorkbookId !== id) {
        return {
          openWorkbooks: remaining,
          clipboard: nextClipboard,
        };
      }

      const nextIdx = Math.min(idx, remaining.length - 1);
      const next = remaining[nextIdx];
      return {
        openWorkbooks: remaining,
        activeWorkbookId: next.id,
        hasOpenWorkbook: true,
        zoom: next.zoom,
        activeCell: DEFAULT_CELL_REF,
        selection: DEFAULT_SELECTION,
        clipboard: nextClipboard,
      };
    });
  },

  requestCloseWorkbook: (id) => {
    // Stage 6 adds Save-Before-Close prompts for dirty workbooks.
    get().closeWorkbook(id);
  },

  setActiveSheet: (sheetId) => {
    set((state) => {
      const active = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
      if (!active || !active.workbook.sheets.some((ws) => ws.id === sheetId)) return state;
      return {
        activeCell: DEFAULT_CELL_REF,
        selection: DEFAULT_SELECTION,
        openWorkbooks: state.openWorkbooks.map((s) => {
          if (s.id !== state.activeWorkbookId) return s;
          return {
            ...s,
            activeSheetId: sheetId,
            workbook: { ...s.workbook, activeSheetId: sheetId },
          };
        }),
      };
    });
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

  duplicateWorksheet: (sheetId) => {
    const state = get();
    const active = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    if (!active) return '';
    const source = active.workbook.sheets.find((ws) => ws.id === sheetId);
    if (!source) return '';

    const cloned = cloneWorksheet(source);
    const maxSheetId = active.workbook.sheets.reduce((m, s) => Math.max(m, s.sheetId ?? 0), 0);
    cloned.id = nextWorksheetId();
    cloned.sheetId = maxSheetId + 1;
    cloned.name = makeDuplicateSheetName(source.name, active.workbook.sheets);

    set((curr) => ({
      activeCell: DEFAULT_CELL_REF,
      selection: DEFAULT_SELECTION,
      ...applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => stack.execute(createDuplicateSheetCommand(sheetId, cloned), wb),
        `Duplicated "${source.name}" as "${cloned.name}".`,
      ),
    }));

    return cloned.id;
  },

  setWorksheetTabColor: (sheetId, tabColor) => {
    set((curr) =>
      applyStackMutation(curr.openWorkbooks, curr.activeWorkbookId, (wb, stack) => {
        const target = wb.sheets.find((ws) => ws.id === sheetId);
        if (!target || target.tabColor === tabColor) return wb;
        return stack.execute(createSetSheetTabColorCommand(sheetId, tabColor), wb);
      }),
    );
  },

  setSelection: (active, range) => {
    const clampedActive: SCellRef = {
      row: Math.max(0, Math.floor(active.row)),
      col: Math.max(0, Math.floor(active.col)),
    };
    const nextRange: SRangeRef = range
      ? normalizeRange({
          startRow: Math.max(0, Math.floor(range.startRow)),
          startCol: Math.max(0, Math.floor(range.startCol)),
          endRow: Math.max(0, Math.floor(range.endRow)),
          endCol: Math.max(0, Math.floor(range.endCol)),
        })
      : {
          startRow: clampedActive.row,
          startCol: clampedActive.col,
          endRow: clampedActive.row,
          endCol: clampedActive.col,
        };
    set({ activeCell: clampedActive, selection: nextRange });
  },

  applyCellPatches: (patches, label = 'Edit Cells', sheetId) => {
    if (patches.length === 0) return;
    set((curr) =>
      applyStackMutation(curr.openWorkbooks, curr.activeWorkbookId, (wb, stack) => {
        const targetSheetId = sheetId ?? wb.activeSheetId;
        if (!wb.sheets.some((ws) => ws.id === targetSheetId)) return wb;
        return stack.execute(createSetCellsBatchCommand(targetSheetId, patches, label), wb);
      }),
    );
  },

  fillRangeFromSource: (sourceRange, targetRange, sheetId) => {
    const normTarget = normalizeRange(targetRange);
    set((curr) => {
      const active = curr.openWorkbooks.find((s) => s.id === curr.activeWorkbookId);
      if (!active) return curr;
      const targetSheetId = sheetId ?? active.workbook.activeSheetId;
      const ws = active.workbook.sheets.find((s) => s.id === targetSheetId);
      if (!ws) return curr;
      const patches = computeDragFillPatches(ws, sourceRange, normTarget);
      if (patches.length === 0) return curr;
      return {
        selection: normTarget,
        ...applyStackMutation(
          curr.openWorkbooks,
          curr.activeWorkbookId,
          (wb, stack) =>
            stack.execute(createSetCellsBatchCommand(targetSheetId, patches, 'Fill Series'), wb),
          `Filled ${patches.length} cell${patches.length === 1 ? '' : 's'}.`,
        ),
      };
    });
  },

  copySelection: (cut = false) => {
    const state = get();
    const session = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    if (!session) return null;
    const ws = session.workbook.sheets.find((s) => s.id === session.activeSheetId);
    if (!ws) return null;
    const { tsv, html, payload } = serializeSelectionToClipboard(
      session.workbook,
      ws,
      state.selection,
      cut ? 'cut' : 'copy',
    );
    set({
      clipboard: payload,
      statusMessage: cut ? 'Cut selection. Press Ctrl+V to move.' : 'Copied selection.',
    });
    return { tsv, html };
  },

  pasteClipboard: (external) => {
    const state = get();
    const session = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    if (!session) return;
    const ws = session.workbook.sheets.find((s) => s.id === session.activeSheetId);
    if (!ws) return;

    const cb = state.clipboard;
    const useInternal =
      cb !== null &&
      (!external ||
        external.text === undefined ||
        external.text.trim() === '' ||
        external.text.trim() === cb.tsv.trim());

    if (useInternal && cb) {
      const result = buildPastePatchesFromInternal(cb, state.selection, ws, session.workbook);
      const isCutMove = cb.mode === 'cut';
      const cutSourceSameWb = isCutMove && cb.sourceWorkbookId === session.id;
      const cutClearPatches: CellPatch[] = [];

      if (cutSourceSameWb) {
        const destRange = normalizeRange(result.pastedRange);
        const srcRange = normalizeRange(cb.sourceRange);
        const sameSheet = cb.sourceSheetId === ws.id;
        for (const entry of cb.cells) {
          const sr = srcRange.startRow + entry.rOffset;
          const sc = srcRange.startCol + entry.cOffset;
          const overwritten =
            sameSheet &&
            sr >= destRange.startRow &&
            sr <= destRange.endRow &&
            sc >= destRange.startCol &&
            sc <= destRange.endCol;
          if (!overwritten) {
            cutClearPatches.push({ row: sr, col: sc, cell: undefined });
          }
        }
      }

      const addedStyleList = Object.values(result.addedStyles);
      const needsTx = addedStyleList.length > 0 || cutClearPatches.length > 0;
      const label = isCutMove ? 'Move Cells' : 'Paste';

      set((curr) => ({
        selection: result.pastedRange,
        activeCell: { row: result.pastedRange.startRow, col: result.pastedRange.startCol },
        clipboard: isCutMove ? null : curr.clipboard,
        ...applyStackMutation(
          curr.openWorkbooks,
          curr.activeWorkbookId,
          (wb, stack) => {
            if (needsTx) {
              stack.beginTransaction(label);
              let nextWb = wb;
              for (const st of addedStyleList) {
                nextWb = stack.execute(createSetStyleCommand(st, 'Add Pasted Style'), nextWb);
              }
              if (cutClearPatches.length > 0) {
                nextWb = stack.execute(
                  createSetCellsBatchCommand(cb.sourceSheetId, cutClearPatches, 'Clear Cut Source'),
                  nextWb,
                );
              }
              nextWb = stack.execute(
                createSetCellsBatchCommand(ws.id, result.patches, label),
                nextWb,
              );
              stack.commit();
              return nextWb;
            }
            return stack.execute(createSetCellsBatchCommand(ws.id, result.patches, label), wb);
          },
          `Pasted ${result.patches.length} cell${result.patches.length === 1 ? '' : 's'}.`,
        ),
      }));
      return;
    }

    if (!external) return;
    const matrix =
      (external.html ? parseClipboardHtmlToMatrix(external.html) : null) ??
      (external.text ? parseClipboardTextToMatrix(external.text) : []);
    if (matrix.length === 0) return;

    const { patches, pastedRange } = buildPastePatchesFromMatrix(
      matrix,
      { row: state.selection.startRow, col: state.selection.startCol },
      ws,
    );
    if (patches.length === 0) return;

    set((curr) => ({
      selection: pastedRange,
      activeCell: { row: pastedRange.startRow, col: pastedRange.startCol },
      ...applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => stack.execute(createSetCellsBatchCommand(ws.id, patches, 'Paste'), wb),
        `Pasted ${patches.length} cell${patches.length === 1 ? '' : 's'}.`,
      ),
    }));
  },

  clearClipboard: () => set({ clipboard: null }),

  setColWidth: (cols, widthUnits, sheetId) => {
    const colList = Array.isArray(cols) ? cols : [cols];
    if (colList.length === 0) return;
    set((curr) =>
      applyStackMutation(curr.openWorkbooks, curr.activeWorkbookId, (wb, stack) => {
        const targetSheetId = sheetId ?? wb.activeSheetId;
        const ws = wb.sheets.find((s) => s.id === targetSheetId);
        if (!ws) return wb;
        const entries = colList.map((col) => {
          const prev = ws.colMeta[col];
          if (widthUnits === undefined) {
            if (!prev) return { col, meta: undefined };
            const { width: _w, ...rest } = prev;
            return { col, meta: Object.keys(rest).length > 0 ? rest : undefined };
          }
          const nextMeta: SColMeta = { ...(prev ?? {}), width: widthUnits };
          return { col, meta: nextMeta };
        });
        return stack.execute(
          createBatchColMetaCommand(
            targetSheetId,
            entries,
            colList.length === 1 ? 'Resize Column' : 'Resize Columns',
          ),
          wb,
        );
      }),
    );
  },

  setRowHeight: (rows, heightPt, sheetId) => {
    const rowList = Array.isArray(rows) ? rows : [rows];
    if (rowList.length === 0) return;
    set((curr) =>
      applyStackMutation(curr.openWorkbooks, curr.activeWorkbookId, (wb, stack) => {
        const targetSheetId = sheetId ?? wb.activeSheetId;
        const ws = wb.sheets.find((s) => s.id === targetSheetId);
        if (!ws) return wb;
        const entries = rowList.map((row) => {
          const prev = ws.rowMeta[row];
          if (heightPt === undefined) {
            if (!prev) return { row, meta: undefined };
            const { height: _h, ...rest } = prev;
            return { row, meta: Object.keys(rest).length > 0 ? rest : undefined };
          }
          const nextMeta: SRowMeta = { ...(prev ?? {}), height: heightPt };
          return { row, meta: nextMeta };
        });
        return stack.execute(
          createBatchRowMetaCommand(
            targetSheetId,
            entries,
            rowList.length === 1 ? 'Resize Row' : 'Resize Rows',
          ),
          wb,
        );
      }),
    );
  },

  autoFitColumns: (cols, sheetId) => {
    if (cols.length === 0) return;
    set((curr) =>
      applyStackMutation(curr.openWorkbooks, curr.activeWorkbookId, (wb, stack) => {
        const targetSheetId = sheetId ?? wb.activeSheetId;
        const ws = wb.sheets.find((s) => s.id === targetSheetId);
        if (!ws) return wb;
        const entries = cols.map((col) => {
          const widthUnits = computeAutoFitColWidthUnits(ws, col, wb.styles, {
            date1904: wb.date1904,
          });
          return { col, meta: { ...(ws.colMeta[col] ?? {}), width: widthUnits } };
        });
        return stack.execute(
          createBatchColMetaCommand(
            targetSheetId,
            entries,
            cols.length === 1 ? 'AutoFit Column' : 'AutoFit Columns',
          ),
          wb,
        );
      }),
    );
  },

  autoFitRows: (rows, sheetId) => {
    if (rows.length === 0) return;
    set((curr) =>
      applyStackMutation(curr.openWorkbooks, curr.activeWorkbookId, (wb, stack) => {
        const targetSheetId = sheetId ?? wb.activeSheetId;
        const ws = wb.sheets.find((s) => s.id === targetSheetId);
        if (!ws) return wb;
        const entries = rows.map((row) => {
          const heightPt = computeAutoFitRowHeightPt(ws, row, wb.styles, {
            date1904: wb.date1904,
          });
          return { row, meta: { ...(ws.rowMeta[row] ?? {}), height: heightPt } };
        });
        return stack.execute(
          createBatchRowMetaCommand(
            targetSheetId,
            entries,
            rows.length === 1 ? 'AutoFit Row' : 'AutoFit Rows',
          ),
          wb,
        );
      }),
    );
  },

  setFreezePanes: (frozenRows, frozenCols, sheetId) => {
    const r = Math.max(0, Math.floor(frozenRows));
    const c = Math.max(0, Math.floor(frozenCols));
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const targetSheetId = sheetId ?? wb.activeSheetId;
          const ws = wb.sheets.find((s) => s.id === targetSheetId);
          if (!ws || (ws.frozenRows === r && ws.frozenCols === c)) return wb;
          return stack.execute(createSetFreezePanesCommand(targetSheetId, r, c), wb);
        },
        r === 0 && c === 0 ? 'Unfroze panes.' : `Froze panes (${r} rows, ${c} cols).`,
      ),
    );
  },

  insertRows: (atRow, count = 1, sheetId) => {
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const targetSheetId = sheetId ?? wb.activeSheetId;
          if (!wb.sheets.some((ws) => ws.id === targetSheetId)) return wb;
          return stack.execute(createInsertRowsCommand(targetSheetId, atRow, count), wb);
        },
        `Inserted ${count} row${count === 1 ? '' : 's'}.`,
      ),
    );
  },

  deleteRows: (atRow, count = 1, sheetId) => {
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const targetSheetId = sheetId ?? wb.activeSheetId;
          if (!wb.sheets.some((ws) => ws.id === targetSheetId)) return wb;
          return stack.execute(createDeleteRowsCommand(targetSheetId, atRow, count), wb);
        },
        `Deleted ${count} row${count === 1 ? '' : 's'}.`,
      ),
    );
  },

  insertCols: (atCol, count = 1, sheetId) => {
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const targetSheetId = sheetId ?? wb.activeSheetId;
          if (!wb.sheets.some((ws) => ws.id === targetSheetId)) return wb;
          return stack.execute(createInsertColsCommand(targetSheetId, atCol, count), wb);
        },
        `Inserted ${count} column${count === 1 ? '' : 's'}.`,
      ),
    );
  },

  deleteCols: (atCol, count = 1, sheetId) => {
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const targetSheetId = sheetId ?? wb.activeSheetId;
          if (!wb.sheets.some((ws) => ws.id === targetSheetId)) return wb;
          return stack.execute(createDeleteColsCommand(targetSheetId, atCol, count), wb);
        },
        `Deleted ${count} column${count === 1 ? '' : 's'}.`,
      ),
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
      activeCell: DEFAULT_CELL_REF,
      selection: DEFAULT_SELECTION,
      clipboard: null,
    });
  },
}));
