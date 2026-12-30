/**
 * Isolated Zustand store for Excel / Google Sheets workbooks.
 * Kept completely separate from Visio's `useEditorStore` to guarantee zero regressions.
 */

import { create } from 'zustand';
import { cellKey, expandRange, formatRangeA1, normalizeRange } from '@/core/sheets/cellAddress';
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
  createApplyStyleRangeCommand,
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
  createSetAutoFilterCommand,
  createSetCellCommand,
  createSetCellsBatchCommand,
  createSetConditionalFormatsCommand,
  createSetDrawingsCommand,
  createSetFreezePanesCommand,
  createSetMergesCommand,
  createSetNamedRangesCommand,
  createSetPrintSetupCommand,
  createSetSheetTabColorCommand,
  createSetStyleCommand,
  SheetCommandStack,
  type CellPatch,
} from '@/core/sheets/commandStack';
import { computeDragFillPatches } from '@/core/sheets/fillSeries';
import { readWorkbookBytes, writeWorkbookBytes } from '@/core/sheets/formats/io';
import {
  traceCellDependents,
  traceCellPrecedents,
  type AuditCellLink,
} from '@/core/sheets/formula/audit';
import { evaluateWorkbook } from '@/core/sheets/formula/evaluator';
import {
  BLANK_SHEET_TEMPLATE_ID,
  instantiateSheetFromTemplate,
} from '@/core/sheets/sheetTemplates';
import {
  computeAutoFitColWidthUnits,
  computeAutoFitRowHeightPt,
  computeVirtualDimensions,
  expandRangeForMerges,
  normalizeSelectionForMerges,
} from '@/core/sheets/gridGeometry';
import {
  collectFilterColumnValues,
  computeAutoFilterHiddenRows,
  computeRemoveDuplicates,
  computeReplaceEntries,
  computeSortedRangeCells,
  detectFilterTableRange,
  type FindOptions,
} from '@/core/sheets/sortFilter';
import {
  adjustNumberFormatDecimals,
  computeMergeRangeUpdate,
  computeRangeBorderPatches,
  computeUnmergeRangeUpdate,
  detectAutoSumRange,
  FONT_SIZE_OPTIONS,
  mergeCellStyle,
  type BorderApplyOptions,
  type BorderPreset,
  type SStylePatch,
} from '@/core/sheets/styleUtils';
import {
  cloneCellStyle,
  cloneWorksheet,
  createEmptyWorkbook,
  createEmptyWorksheet,
  getNextWorksheetName,
  getOrCreateStyleId,
  parseUserCellInput,
} from '@/core/sheets/workbookFactory';
import type {
  OpenWorkbookSession,
  SAutoFilterColumn,
  SBorderLineStyle,
  SBorderWeight,
  SCell,
  SCellRef,
  SCellStyle,
  SColMeta,
  SConditionalFormatRule,
  SDrawingShape,
  SheetRibbonTabId,
  SNamedRange,
  SpreadsheetFormat,
  SPrintSetup,
  SRangeRef,
  SRowMeta,
  SWorkbook,
  SWorksheet,
} from '@/types/sheets';
import { clearDocumentFileHandle } from '@/utils/fileSystemAccess';

export type SheetInspectorTabId = 'format' | 'rules' | 'audit';

export interface FormulaAuditState {
  sourceSheetId: string;
  sourceCell: SCellRef;
  precedents: AuditCellLink[];
  dependents: AuditCellLink[];
}

export type PasteSpecialMode = 'values' | 'formulas' | 'formats';

const SPARSE_STYLE_THRESHOLD = 2000;
let cfRuleSeq = 1;

function collectTargetStyleCoords(ws: SWorksheet, range: SRangeRef): SCellRef[] {
  const norm = normalizeRange(range);
  const rows = Math.max(0, norm.endRow - norm.startRow + 1);
  const cols = Math.max(0, norm.endCol - norm.startCol + 1);
  if (rows * cols <= SPARSE_STYLE_THRESHOLD) {
    return expandRange(norm);
  }
  const coords: SCellRef[] = [];
  for (const k of Object.keys(ws.cells)) {
    const [rs, cs] = k.split(':');
    const row = Number(rs);
    const col = Number(cs);
    if (row >= norm.startRow && row <= norm.endRow && col >= norm.startCol && col <= norm.endCol) {
      coords.push({ row, col });
    }
  }
  return coords;
}

function getActiveCellStyle(
  wb: SWorkbook,
  ws: SWorksheet,
  activeCell: SCellRef,
): SCellStyle | undefined {
  const cell = ws.cells[cellKey(activeCell.row, activeCell.col)];
  return cell?.styleId ? wb.styles[cell.styleId] : undefined;
}

function nextConditionalRuleId(): string {
  return `cf-${Date.now()}-${cfRuleSeq++}`;
}

const DEFAULT_CELL_REF: SCellRef = { row: 0, col: 0 };
const DEFAULT_SELECTION: SRangeRef = { startRow: 0, startCol: 0, endRow: 0, endCol: 0 };

function resolveSheetSelection(
  ws: SWorksheet | undefined,
  active: SCellRef,
  range?: SRangeRef,
): { activeCell: SCellRef; selection: SRangeRef } {
  const dims = ws ? computeVirtualDimensions(ws) : undefined;
  return normalizeSelectionForMerges(active, range, ws?.merges ?? [], undefined, dims);
}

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
  showFormulas: boolean;
  sheetInspectorTab: SheetInspectorTabId;
  formatPainterStyle: Omit<SCellStyle, 'id'> | null;
  formulaAudit: FormulaAuditState | null;
  showFindReplace: boolean;
  findReplaceMode: 'find' | 'replace';
  showPrintPreview: boolean;
  zoom: number;
  fitUsedRequest: { nonce: number } | null;
  statusMessage: string | null;
  activeCell: SCellRef;
  selection: SRangeRef;
  clipboard: SheetClipboardPayload | null;
  borderColor: string;
  borderLineStyle: SBorderLineStyle;
  borderWeight: SBorderWeight;
  pendingCloseWorkbookId: string | null;
  drawingToolMode: 'select' | 'drawLine';
  selectedDrawingId: string | null;

  newWorkbook: (fileName?: string) => string;
  openWorkbookBytes: (bytes: Uint8Array, fileName: string) => Promise<string>;
  saveWorkbookBytes: (format?: SpreadsheetFormat, workbookId?: string) => Promise<Uint8Array>;
  markWorkbookSaved: (
    fileName?: string,
    format?: SpreadsheetFormat,
    options?: { isAutoSave?: boolean; workbookId?: string },
  ) => void;
  switchWorkbook: (id: string) => void;
  closeWorkbook: (id: string) => void;
  requestCloseWorkbook: (id: string) => void;
  cancelCloseWorkbook: () => void;
  setDrawingToolMode: (mode: 'select' | 'drawLine') => void;
  selectDrawing: (shapeId: string | null) => void;
  addDrawingShape: (shape: SDrawingShape, label?: string, sheetId?: string) => void;
  updateDrawingShape: (
    shapeId: string,
    updater: (shape: SDrawingShape) => SDrawingShape,
    label?: string,
    sheetId?: string,
  ) => void;
  deleteDrawingShape: (shapeId: string, sheetId?: string) => void;
  setActiveSheet: (sheetId: string) => void;
  addWorksheet: (name?: string, templateId?: string) => string;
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
  toggleSheetViewOption: (
    key: 'showFormulaBar' | 'showGridlines' | 'showHeadings' | 'showFormulas',
  ) => void;
  setSheetInspectorTab: (tab: SheetInspectorTabId) => void;
  startFormatPainter: () => void;
  applyFormatPainter: (targetRange?: SRangeRef) => void;
  cancelFormatPainter: () => void;
  tracePrecedents: (targetCell?: SCellRef, sheetId?: string) => void;
  traceDependents: (targetCell?: SCellRef, sheetId?: string) => void;
  clearFormulaAudit: () => void;
  setShowFindReplace: (open: boolean, mode?: 'find' | 'replace') => void;
  setShowPrintPreview: (open: boolean) => void;

  // MT5 Formatting & Editing Actions
  applyStylePatchToSelection: (patch: SStylePatch, label?: string, range?: SRangeRef) => void;
  toggleBold: () => void;
  toggleItalic: () => void;
  toggleUnderline: () => void;
  toggleStrike: () => void;
  setFontFamily: (family: string) => void;
  setFontSize: (size: number) => void;
  stepFontSize: (delta: 1 | -1) => void;
  setFontColor: (color: string | null) => void;
  setFillColor: (color: string | null) => void;
  setHorizontalAlignment: (horizontal: 'left' | 'center' | 'right' | 'justify' | null) => void;
  setVerticalAlignment: (vertical: 'top' | 'middle' | 'bottom' | null) => void;
  toggleWrapText: () => void;
  adjustIndent: (delta: 1 | -1) => void;
  setNumberFormat: (numFmt: string, numFmtId?: number) => void;
  adjustDecimals: (delta: 1 | -1) => void;
  setBorderColor: (color: string) => void;
  setBorderLineStyle: (style: SBorderLineStyle) => void;
  setBorderWeight: (weight: SBorderWeight) => void;
  applyBorderPreset: (preset: BorderPreset, colorOrOptions?: string | BorderApplyOptions) => void;
  clearSelection: (mode: 'contents' | 'formats' | 'all') => void;
  mergeSelection: (center?: boolean) => void;
  unmergeSelection: () => void;
  autoSumSelection: (fnName?: string) => void;
  pasteSpecial: (mode: PasteSpecialMode) => void;

  // MT5 Data, Rules, Names, Notes, Links, Layout
  sortSelection: (direction: 'asc' | 'desc', options?: { hasHeader?: boolean; col?: number }) => void;
  toggleAutoFilter: () => void;
  setAutoFilterColumn: (col: number, colFilter: SAutoFilterColumn | undefined) => void;
  clearAutoFilter: () => void;
  getAutoFilterColumnValues: (col: number) => string[];
  removeDuplicatesInSelection: (keyCols?: number[], hasHeader?: boolean) => number;
  addConditionalFormat: (rule: Omit<SConditionalFormatRule, 'id'>) => string;
  updateConditionalFormat: (ruleId: string, patch: Partial<Omit<SConditionalFormatRule, 'id'>>) => void;
  deleteConditionalFormat: (ruleId: string) => void;
  clearConditionalFormats: (rangeOnly?: boolean) => void;
  addNamedRange: (nr: SNamedRange) => boolean;
  updateNamedRange: (originalName: string, next: SNamedRange, originalSheetId?: string) => boolean;
  deleteNamedRange: (name: string, sheetId?: string) => void;
  setCellComment: (row: number, col: number, comment: string | undefined, sheetId?: string) => void;
  setCellHyperlink: (
    row: number,
    col: number,
    hyperlink: string | undefined,
    displayText?: string,
    sheetId?: string,
  ) => void;
  hideRows: (rows: number[], sheetId?: string) => void;
  unhideRows: (rows: number[], sheetId?: string) => void;
  hideCols: (cols: number[], sheetId?: string) => void;
  unhideCols: (cols: number[], sheetId?: string) => void;
  updatePrintSetup: (patch: Partial<SPrintSetup>, sheetId?: string) => void;
  updateAllPrintSetup: (patch: Partial<SPrintSetup>, sheetIds?: string[]) => void;
  replaceInSheet: (
    query: string,
    replacement: string,
    options?: FindOptions,
    replaceAll?: boolean,
    targetCell?: SCellRef,
  ) => number;

  setZoom: (zoom: number) => void;
  fitUsedSheetToViewport: () => void;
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
  showFormulas: false,
  sheetInspectorTab: 'format',
  formatPainterStyle: null,
  formulaAudit: null,
  showFindReplace: false,
  findReplaceMode: 'find',
  showPrintPreview: false,
  zoom: 1,
  fitUsedRequest: null,
  statusMessage: null,
  activeCell: DEFAULT_CELL_REF,
  selection: DEFAULT_SELECTION,
  clipboard: null,
  borderColor: '#000000',
  borderLineStyle: 'solid',
  borderWeight: 'thin',
  pendingCloseWorkbookId: null,
  drawingToolMode: 'select',
  selectedDrawingId: null,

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
        ...resolveSheetSelection(activeSheet, DEFAULT_CELL_REF),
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

  markWorkbookSaved: (fileName, format, options) => {
    const targetId = options?.workbookId ?? get().activeWorkbookId;
    const isAutoSave = options?.isAutoSave ?? false;
    set((state) => ({
      openWorkbooks: state.openWorkbooks.map((session) => {
        if (session.id !== targetId) return session;
        const nextFileName = fileName?.trim() || session.workbook.metadata.fileName;
        const nextFormat = format ?? session.workbook.metadata.sourceFormat;
        return {
          ...session,
          hasUnsavedChanges: false,
          lastAutoSavedAt: isAutoSave ? new Date().toISOString() : session.lastAutoSavedAt,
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

    const synced = state.openWorkbooks.map((s) => {
      if (s.id !== state.activeWorkbookId) return s;
      return {
        ...s,
        zoom: state.zoom,
        selectionBySheet: {
          ...(s.selectionBySheet ?? {}),
          [s.activeSheetId]: {
            activeCell: state.activeCell,
            selection: state.selection,
          },
        },
      };
    });
    const activeSheet =
      target.workbook.sheets.find((ws) => ws.id === target.activeSheetId) ??
      target.workbook.sheets[0];
    const savedSel = activeSheet ? target.selectionBySheet?.[activeSheet.id] : undefined;

    set({
      openWorkbooks: synced,
      activeWorkbookId: target.id,
      hasOpenWorkbook: true,
      zoom: target.zoom,
      drawingToolMode: 'select',
      selectedDrawingId: null,
      showGridlines: activeSheet ? activeSheet.showGridlines : state.showGridlines,
      showHeadings: activeSheet ? activeSheet.showHeadings : state.showHeadings,
      ...resolveSheetSelection(
        activeSheet,
        savedSel?.activeCell ?? DEFAULT_CELL_REF,
        savedSel?.selection,
      ),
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
      const nextPendingCloseId =
        state.pendingCloseWorkbookId === id ? null : state.pendingCloseWorkbookId;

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
          pendingCloseWorkbookId: nextPendingCloseId,
          drawingToolMode: 'select',
          selectedDrawingId: null,
        };
      }

      if (state.activeWorkbookId !== id) {
        return {
          openWorkbooks: remaining,
          clipboard: nextClipboard,
          pendingCloseWorkbookId: nextPendingCloseId,
        };
      }

      const nextIdx = Math.min(idx, remaining.length - 1);
      const next = remaining[nextIdx];
      const nextSheet =
        next.workbook.sheets.find((ws) => ws.id === next.activeSheetId) ?? next.workbook.sheets[0];
      const savedSel = nextSheet ? next.selectionBySheet?.[nextSheet.id] : undefined;
      return {
        openWorkbooks: remaining,
        activeWorkbookId: next.id,
        hasOpenWorkbook: true,
        zoom: next.zoom,
        ...resolveSheetSelection(
          nextSheet,
          savedSel?.activeCell ?? DEFAULT_CELL_REF,
          savedSel?.selection,
        ),
        clipboard: nextClipboard,
        pendingCloseWorkbookId: nextPendingCloseId,
        drawingToolMode: 'select',
        selectedDrawingId: null,
      };
    });
  },

  requestCloseWorkbook: (id) => {
    const session = get().openWorkbooks.find((s) => s.id === id);
    if (!session) return;
    if (!session.hasUnsavedChanges) {
      get().closeWorkbook(id);
      return;
    }
    set({ pendingCloseWorkbookId: id });
  },

  cancelCloseWorkbook: () => {
    set({ pendingCloseWorkbookId: null });
  },

  setDrawingToolMode: (mode) => {
    set({
      drawingToolMode: mode,
      ...(mode === 'drawLine' ? { selectedDrawingId: null } : {}),
    });
  },

  selectDrawing: (shapeId) => {
    set({ selectedDrawingId: shapeId });
  },

  addDrawingShape: (shape, label = 'Insert Line', sheetId) => {
    const state = get();
    const active = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    if (!active) return;
    const targetSheetId = sheetId ?? active.activeSheetId;
    const ws = active.workbook.sheets.find((s) => s.id === targetSheetId);
    if (!ws) return;
    const nextDrawings = [...(ws.drawings ?? []), shape];
    set((curr) => ({
      ...applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => stack.execute(createSetDrawingsCommand(targetSheetId, nextDrawings, label), wb),
        `${label} added.`,
      ),
      drawingToolMode: 'select',
      selectedDrawingId: shape.id,
    }));
  },

  updateDrawingShape: (shapeId, updater, label = 'Modify Line', sheetId) => {
    const state = get();
    const active = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    if (!active) return;
    const targetSheetId = sheetId ?? active.activeSheetId;
    const ws = active.workbook.sheets.find((s) => s.id === targetSheetId);
    if (!ws || !ws.drawings) return;
    const nextDrawings = ws.drawings.map((s) => (s.id === shapeId ? updater(s) : s));
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => stack.execute(createSetDrawingsCommand(targetSheetId, nextDrawings, label), wb),
      ),
    );
  },

  deleteDrawingShape: (shapeId, sheetId) => {
    const state = get();
    const active = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    if (!active) return;
    const targetSheetId = sheetId ?? active.activeSheetId;
    const ws = active.workbook.sheets.find((s) => s.id === targetSheetId);
    if (!ws || !ws.drawings) return;
    const nextDrawings = ws.drawings.filter((s) => s.id !== shapeId);
    set((curr) => ({
      ...applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) =>
          stack.execute(createSetDrawingsCommand(targetSheetId, nextDrawings, 'Delete Line'), wb),
        'Line deleted.',
      ),
      selectedDrawingId: curr.selectedDrawingId === shapeId ? null : curr.selectedDrawingId,
    }));
  },

  setActiveSheet: (sheetId) => {
    set((state) => {
      const active = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
      const targetSheet = active?.workbook.sheets.find((ws) => ws.id === sheetId);
      if (!active || !targetSheet) return state;
      const savedMap = {
        ...(active.selectionBySheet ?? {}),
        [active.activeSheetId]: {
          activeCell: state.activeCell,
          selection: state.selection,
        },
      };
      return {
        ...resolveSheetSelection(targetSheet, DEFAULT_CELL_REF),
        drawingToolMode: 'select',
        selectedDrawingId: null,
        openWorkbooks: state.openWorkbooks.map((s) => {
          if (s.id !== state.activeWorkbookId) return s;
          return {
            ...s,
            activeSheetId: sheetId,
            selectionBySheet: savedMap,
            workbook: { ...s.workbook, activeSheetId: sheetId },
          };
        }),
      };
    });
  },

  addWorksheet: (name, templateId) => {
    const state = get();
    const active = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    if (!active) return '';

    const maxSheetId = active.workbook.sheets.reduce((m, s) => Math.max(m, s.sheetId ?? 0), 0);
    const newId = nextWorksheetId();

    if (templateId && templateId !== BLANK_SHEET_TEMPLATE_ID) {
      const instantiated = instantiateSheetFromTemplate(
        active.workbook,
        templateId,
        newId,
        maxSheetId + 1,
        name,
      );
      if (instantiated) {
        set((curr) =>
          applyStackMutation(curr.openWorkbooks, curr.activeWorkbookId, (wb, stack) =>
            stack.execute(
              createAddSheetCommand(
                instantiated.sheet,
                undefined,
                `Add ${instantiated.sheet.name}`,
                instantiated.addedStyles,
              ),
              wb,
            ),
          ),
        );
        return instantiated.sheet.id;
      }
    }

    const resolvedName = name?.trim() || getNextWorksheetName(active.workbook.sheets);
    const sheet = createEmptyWorksheet(newId, resolvedName, maxSheetId + 1);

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
      ...resolveSheetSelection(cloned, DEFAULT_CELL_REF),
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
    const clampedRange: SRangeRef | undefined = range
      ? normalizeRange({
          startRow: Math.max(0, Math.floor(range.startRow)),
          startCol: Math.max(0, Math.floor(range.startCol)),
          endRow: Math.max(0, Math.floor(range.endRow)),
          endCol: Math.max(0, Math.floor(range.endCol)),
        })
      : undefined;
    set((curr) => {
      const session = curr.openWorkbooks.find((s) => s.id === curr.activeWorkbookId);
      const ws = session?.workbook.sheets.find((s) => s.id === session.activeSheetId);
      const resolved = resolveSheetSelection(ws, clampedActive, clampedRange);
      if (!session) return resolved;
      return {
        ...resolved,
        openWorkbooks: curr.openWorkbooks.map((s) => {
          if (s.id !== curr.activeWorkbookId) return s;
          return {
            ...s,
            selectionBySheet: {
              ...(s.selectionBySheet ?? {}),
              [s.activeSheetId]: {
                activeCell: resolved.activeCell,
                selection: resolved.selection,
              },
            },
          };
        }),
      };
    });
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

  setSheetInspectorTab: (tab) => set({ sheetInspectorTab: tab }),

  startFormatPainter: () => {
    const state = get();
    const session = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    if (!session) return;
    const ws = session.workbook.sheets.find((s) => s.id === session.activeSheetId);
    if (!ws) return;
    const st = getActiveCellStyle(session.workbook, ws, state.activeCell);
    const copied: Omit<SCellStyle, 'id'> = st
      ? (() => {
          const cloned = cloneCellStyle(st);
          const { id: _id, ...rest } = cloned;
          return rest;
        })()
      : { numFmt: 'General', numFmtId: 0 };
    set({
      formatPainterStyle: copied,
      statusMessage: 'Format Painter active: select target cells to apply formatting (Esc to cancel).',
    });
  },

  applyFormatPainter: (targetRange) => {
    const state = get();
    const styleCopy = state.formatPainterStyle;
    if (!styleCopy) return;
    const range = targetRange ?? state.selection;
    set((curr) => ({
      formatPainterStyle: null,
      ...applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const ws = wb.sheets.find((s) => s.id === wb.activeSheetId);
          if (!ws) return wb;
          const coords = collectTargetStyleCoords(ws, range);
          if (coords.length === 0) return wb;
          const draftWb: SWorkbook = { ...wb, styles: { ...wb.styles } };
          const styleId = getOrCreateStyleId(draftWb, styleCopy);
          const entries = coords.map((ref) => {
            const existing = ws.cells[cellKey(ref.row, ref.col)];
            const nextCell: SCell = existing
              ? { ...existing, styleId }
              : { value: null, type: 'empty', styleId };
            return { row: ref.row, col: ref.col, cell: nextCell };
          });
          return stack.execute(
            createApplyStyleRangeCommand(ws.id, entries, draftWb.styles, 'Format Painter'),
            wb,
          );
        },
        'Applied copied formatting.',
      ),
    }));
  },

  cancelFormatPainter: () => set({ formatPainterStyle: null }),

  tracePrecedents: (targetCell, sheetId) => {
    const state = get();
    const session = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    if (!session) return;
    const sid = sheetId ?? session.activeSheetId;
    const cellRef = targetCell ?? state.activeCell;
    const precedents = traceCellPrecedents(session.workbook, sid, cellRef.row, cellRef.col);
    const sameSource =
      state.formulaAudit &&
      state.formulaAudit.sourceSheetId === sid &&
      state.formulaAudit.sourceCell.row === cellRef.row &&
      state.formulaAudit.sourceCell.col === cellRef.col;
    set({
      formulaAudit: {
        sourceSheetId: sid,
        sourceCell: { ...cellRef },
        precedents,
        dependents: sameSource ? state.formulaAudit!.dependents : [],
      },
      statusMessage:
        precedents.length > 0
          ? `Found ${precedents.length} precedent reference${precedents.length === 1 ? '' : 's'}.`
          : 'No precedent references found for this cell.',
    });
  },

  traceDependents: (targetCell, sheetId) => {
    const state = get();
    const session = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    if (!session) return;
    const sid = sheetId ?? session.activeSheetId;
    const cellRef = targetCell ?? state.activeCell;
    const dependents = traceCellDependents(session.workbook, sid, cellRef.row, cellRef.col);
    const sameSource =
      state.formulaAudit &&
      state.formulaAudit.sourceSheetId === sid &&
      state.formulaAudit.sourceCell.row === cellRef.row &&
      state.formulaAudit.sourceCell.col === cellRef.col;
    set({
      formulaAudit: {
        sourceSheetId: sid,
        sourceCell: { ...cellRef },
        precedents: sameSource ? state.formulaAudit!.precedents : [],
        dependents,
      },
      statusMessage:
        dependents.length > 0
          ? `Found ${dependents.length} dependent formula${dependents.length === 1 ? '' : 's'}.`
          : 'No dependent formulas reference this cell.',
    });
  },

  clearFormulaAudit: () => set({ formulaAudit: null }),

  setShowFindReplace: (open, mode) =>
    set((state) => ({
      showFindReplace: open,
      findReplaceMode: mode ?? state.findReplaceMode,
    })),

  setShowPrintPreview: (open) => set({ showPrintPreview: open }),

  applyStylePatchToSelection: (patch, label = 'Format Cells', range) => {
    set((curr) =>
      applyStackMutation(curr.openWorkbooks, curr.activeWorkbookId, (wb, stack) => {
        const ws = wb.sheets.find((s) => s.id === wb.activeSheetId);
        if (!ws) return wb;
        const targetRange = range ?? curr.selection;
        const coords = collectTargetStyleCoords(ws, targetRange);
        if (coords.length === 0) return wb;

        const draftWb: SWorkbook = { ...wb, styles: { ...wb.styles } };
        const entries: Array<{ row: number; col: number; cell: SCell | undefined }> = [];

        for (const ref of coords) {
          const existing = ws.cells[cellKey(ref.row, ref.col)];
          const baseStyle = existing?.styleId ? wb.styles[existing.styleId] : undefined;
          const merged = mergeCellStyle(baseStyle, patch);
          const nextStyleId = getOrCreateStyleId(draftWb, merged);
          const nextCell: SCell = existing
            ? { ...existing, styleId: nextStyleId }
            : { value: null, type: 'empty', styleId: nextStyleId };
          entries.push({ row: ref.row, col: ref.col, cell: nextCell });
        }

        return stack.execute(
          createApplyStyleRangeCommand(ws.id, entries, draftWb.styles, label),
          wb,
        );
      }),
    );
  },

  toggleBold: () => {
    const state = get();
    const session = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    const ws = session?.workbook.sheets.find((s) => s.id === session.activeSheetId);
    if (!session || !ws) return;
    const activeStyle = getActiveCellStyle(session.workbook, ws, state.activeCell);
    const next = !activeStyle?.font?.bold;
    state.applyStylePatchToSelection({ font: { bold: next ? true : null } }, next ? 'Bold' : 'Unbold');
  },

  toggleItalic: () => {
    const state = get();
    const session = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    const ws = session?.workbook.sheets.find((s) => s.id === session.activeSheetId);
    if (!session || !ws) return;
    const activeStyle = getActiveCellStyle(session.workbook, ws, state.activeCell);
    const next = !activeStyle?.font?.italic;
    state.applyStylePatchToSelection(
      { font: { italic: next ? true : null } },
      next ? 'Italic' : 'Unitalic',
    );
  },

  toggleUnderline: () => {
    const state = get();
    const session = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    const ws = session?.workbook.sheets.find((s) => s.id === session.activeSheetId);
    if (!session || !ws) return;
    const activeStyle = getActiveCellStyle(session.workbook, ws, state.activeCell);
    const next = !activeStyle?.font?.underline;
    state.applyStylePatchToSelection(
      { font: { underline: next ? true : null } },
      next ? 'Underline' : 'Remove Underline',
    );
  },

  toggleStrike: () => {
    const state = get();
    const session = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    const ws = session?.workbook.sheets.find((s) => s.id === session.activeSheetId);
    if (!session || !ws) return;
    const activeStyle = getActiveCellStyle(session.workbook, ws, state.activeCell);
    const next = !activeStyle?.font?.strike;
    state.applyStylePatchToSelection(
      { font: { strike: next ? true : null } },
      next ? 'Strikethrough' : 'Remove Strikethrough',
    );
  },

  setFontFamily: (family) => {
    get().applyStylePatchToSelection({ font: { family } }, 'Font Family');
  },

  setFontSize: (size) => {
    const clamped = Math.max(6, Math.min(96, Math.round(size)));
    get().applyStylePatchToSelection({ font: { size: clamped } }, 'Font Size');
  },

  stepFontSize: (delta) => {
    const state = get();
    const session = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    const ws = session?.workbook.sheets.find((s) => s.id === session.activeSheetId);
    if (!session || !ws) return;
    const currSize = getActiveCellStyle(session.workbook, ws, state.activeCell)?.font?.size ?? 11;
    let nextSize = currSize;
    if (delta > 0) {
      nextSize = FONT_SIZE_OPTIONS.find((s) => s > currSize) ?? Math.min(96, currSize + 2);
    } else {
      const lower = [...FONT_SIZE_OPTIONS].reverse().find((s) => s < currSize);
      nextSize = lower ?? Math.max(6, currSize - 1);
    }
    state.setFontSize(nextSize);
  },

  setFontColor: (color) => {
    get().applyStylePatchToSelection({ font: { color } }, 'Font Color');
  },

  setFillColor: (color) => {
    get().applyStylePatchToSelection(
      { fill: color ? { pattern: 'solid', color } : null },
      'Fill Color',
    );
  },

  setHorizontalAlignment: (horizontal) => {
    get().applyStylePatchToSelection({ alignment: { horizontal } }, 'Horizontal Alignment');
  },

  setVerticalAlignment: (vertical) => {
    get().applyStylePatchToSelection({ alignment: { vertical } }, 'Vertical Alignment');
  },

  toggleWrapText: () => {
    const state = get();
    const session = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    const ws = session?.workbook.sheets.find((s) => s.id === session.activeSheetId);
    if (!session || !ws) return;
    const next = !getActiveCellStyle(session.workbook, ws, state.activeCell)?.alignment?.wrapText;
    state.applyStylePatchToSelection({ alignment: { wrapText: next ? true : null } }, 'Wrap Text');
  },

  adjustIndent: (delta) => {
    const state = get();
    const session = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    const ws = session?.workbook.sheets.find((s) => s.id === session.activeSheetId);
    if (!session || !ws) return;
    const currIndent =
      getActiveCellStyle(session.workbook, ws, state.activeCell)?.alignment?.indent ?? 0;
    const nextIndent = Math.max(0, Math.min(12, currIndent + delta));
    state.applyStylePatchToSelection(
      { alignment: { indent: nextIndent === 0 ? null : nextIndent } },
      delta > 0 ? 'Increase Indent' : 'Decrease Indent',
    );
  },

  setNumberFormat: (numFmt, numFmtId) => {
    get().applyStylePatchToSelection(
      { numFmt, numFmtId: numFmtId ?? null },
      'Number Format',
    );
  },

  adjustDecimals: (delta) => {
    const state = get();
    const session = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    const ws = session?.workbook.sheets.find((s) => s.id === session.activeSheetId);
    if (!session || !ws) return;
    const currFmt = getActiveCellStyle(session.workbook, ws, state.activeCell)?.numFmt;
    const nextFmt = adjustNumberFormatDecimals(currFmt, delta);
    state.applyStylePatchToSelection(
      { numFmt: nextFmt, numFmtId: null },
      delta > 0 ? 'Increase Decimal' : 'Decrease Decimal',
    );
  },

  setBorderColor: (color) => set({ borderColor: color }),
  setBorderLineStyle: (style) => set({ borderLineStyle: style }),
  setBorderWeight: (weight) => set({ borderWeight: weight }),

  applyBorderPreset: (preset, colorOrOptions) => {
    set((curr) =>
      applyStackMutation(curr.openWorkbooks, curr.activeWorkbookId, (wb, stack) => {
        const ws = wb.sheets.find((s) => s.id === wb.activeSheetId);
        if (!ws) return wb;
        const resolvedOptions: string | BorderApplyOptions =
          colorOrOptions !== undefined
            ? colorOrOptions
            : {
                color: curr.borderColor,
                lineStyle: curr.borderLineStyle,
                weight: curr.borderWeight,
              };
        const norm = expandRangeForMerges(curr.selection, ws.merges);
        const borderMap = computeRangeBorderPatches(norm, preset, resolvedOptions);
        if (borderMap.size === 0) return wb;
        const draftWb: SWorkbook = { ...wb, styles: { ...wb.styles } };
        const entries: Array<{ row: number; col: number; cell: SCell | undefined }> = [];

        for (const [key, borders] of borderMap.entries()) {
          const [rs, cs] = key.split(':');
          const row = Number(rs);
          const col = Number(cs);
          const existing = ws.cells[key];
          const baseStyle = existing?.styleId ? wb.styles[existing.styleId] : undefined;
          const patch: SStylePatch =
            borders === null
              ? { borders: null }
              : {
                  borders: {
                    ...(borders.top ? { top: borders.top } : {}),
                    ...(borders.right ? { right: borders.right } : {}),
                    ...(borders.bottom ? { bottom: borders.bottom } : {}),
                    ...(borders.left ? { left: borders.left } : {}),
                  },
                };
          const merged = mergeCellStyle(baseStyle, patch);
          const nextStyleId = getOrCreateStyleId(draftWb, merged);
          entries.push({
            row,
            col,
            cell: existing
              ? { ...existing, styleId: nextStyleId }
              : { value: null, type: 'empty', styleId: nextStyleId },
          });
        }

        // Clear facing sides on immediately adjacent neighbor cells outside the selection
        // so removing or replacing a shared outer border takes effect immediately.
        const neighborClears = new Map<
          string,
          { row: number; col: number; sides: Partial<Record<'top' | 'right' | 'bottom' | 'left', null>> }
        >();
        const queueNeighborClear = (
          nRow: number,
          nCol: number,
          facingSide: 'top' | 'right' | 'bottom' | 'left',
        ) => {
          if (nRow < 0 || nCol < 0) return;
          const nKey = cellKey(nRow, nCol);
          if (borderMap.has(nKey)) return;
          const nCell = ws.cells[nKey];
          if (!nCell?.styleId) return;
          if (!wb.styles[nCell.styleId]?.borders?.[facingSide]) return;
          let rec = neighborClears.get(nKey);
          if (!rec) {
            rec = { row: nRow, col: nCol, sides: {} };
            neighborClears.set(nKey, rec);
          }
          rec.sides[facingSide] = null;
        };

        for (let c = norm.startCol; c <= norm.endCol; c += 1) {
          if (preset === 'none' || borderMap.get(cellKey(norm.startRow, c))?.top) {
            queueNeighborClear(norm.startRow - 1, c, 'bottom');
          }
          if (preset === 'none' || borderMap.get(cellKey(norm.endRow, c))?.bottom) {
            queueNeighborClear(norm.endRow + 1, c, 'top');
          }
        }
        for (let r = norm.startRow; r <= norm.endRow; r += 1) {
          if (preset === 'none' || borderMap.get(cellKey(r, norm.startCol))?.left) {
            queueNeighborClear(r, norm.startCol - 1, 'right');
          }
          if (preset === 'none' || borderMap.get(cellKey(r, norm.endCol))?.right) {
            queueNeighborClear(r, norm.endCol + 1, 'left');
          }
        }

        for (const [nKey, rec] of neighborClears.entries()) {
          const existing = ws.cells[nKey];
          if (!existing) continue;
          const baseStyle = existing.styleId ? wb.styles[existing.styleId] : undefined;
          const merged = mergeCellStyle(baseStyle, { borders: rec.sides });
          const nextStyleId = getOrCreateStyleId(draftWb, merged);
          entries.push({
            row: rec.row,
            col: rec.col,
            cell: { ...existing, styleId: nextStyleId },
          });
        }

        return stack.execute(
          createApplyStyleRangeCommand(ws.id, entries, draftWb.styles, 'Apply Borders'),
          wb,
        );
      }),
    );
  },

  clearSelection: (mode) => {
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const ws = wb.sheets.find((s) => s.id === wb.activeSheetId);
          if (!ws) return wb;
          const coords = collectTargetStyleCoords(ws, curr.selection);
          const patches: CellPatch[] = [];
          for (const ref of coords) {
            const existing = ws.cells[cellKey(ref.row, ref.col)];
            if (!existing) continue;
            if (mode === 'all') {
              patches.push({ row: ref.row, col: ref.col, cell: undefined });
            } else if (mode === 'contents') {
              if (existing.styleId || existing.comment) {
                patches.push({
                  row: ref.row,
                  col: ref.col,
                  cell: {
                    value: null,
                    type: 'empty',
                    ...(existing.styleId ? { styleId: existing.styleId } : {}),
                    ...(existing.comment ? { comment: existing.comment } : {}),
                  },
                });
              } else {
                patches.push({ row: ref.row, col: ref.col, cell: undefined });
              }
            } else {
              // formats only
              if (!existing.styleId) continue;
              if (existing.type === 'empty' && existing.formula === undefined && !existing.comment && !existing.hyperlink) {
                patches.push({ row: ref.row, col: ref.col, cell: undefined });
              } else {
                const { styleId: _sid, ...rest } = existing;
                patches.push({ row: ref.row, col: ref.col, cell: rest });
              }
            }
          }
          if (patches.length === 0) return wb;
          const label =
            mode === 'all' ? 'Clear All' : mode === 'formats' ? 'Clear Formats' : 'Clear Contents';
          return stack.execute(createSetCellsBatchCommand(ws.id, patches, label), wb);
        },
        mode === 'all'
          ? 'Cleared contents and formats.'
          : mode === 'formats'
            ? 'Cleared cell formats.'
            : 'Cleared cell contents.',
      ),
    );
  },

  mergeSelection: (center = false) => {
    set((curr) => {
      const session = curr.openWorkbooks.find((s) => s.id === curr.activeWorkbookId);
      const activeWs = session?.workbook.sheets.find((s) => s.id === session.activeSheetId);
      const expandedSel = activeWs
        ? expandRangeForMerges(curr.selection, activeWs.merges)
        : normalizeRange(curr.selection);
      const mutated = applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const ws = wb.sheets.find((s) => s.id === wb.activeSheetId);
          if (!ws) return wb;
          const update = computeMergeRangeUpdate(ws, expandedSel);
          if (!update) return wb;
          const norm = normalizeRange(expandedSel);
          const label = center ? 'Merge & Center' : 'Merge Cells';
          stack.beginTransaction(label);
          let nextWb = stack.execute(createSetMergesCommand(ws.id, update.merges, label), wb);
          if (update.cellEntries.length > 0) {
            nextWb = stack.execute(
              createSetCellsBatchCommand(ws.id, update.cellEntries, label),
              nextWb,
            );
          }
          if (center) {
            const nextWs = nextWb.sheets.find((s) => s.id === ws.id);
            if (nextWs) {
              const draftWb: SWorkbook = { ...nextWb, styles: { ...nextWb.styles } };
              const anchor = nextWs.cells[cellKey(norm.startRow, norm.startCol)];
              const baseStyle = anchor?.styleId ? draftWb.styles[anchor.styleId] : undefined;
              const merged = mergeCellStyle(baseStyle, {
                alignment: { horizontal: 'center', vertical: 'middle' },
              });
              const styleId = getOrCreateStyleId(draftWb, merged);
              const anchorCell: SCell = anchor
                ? { ...anchor, styleId }
                : { value: null, type: 'empty', styleId };
              nextWb = stack.execute(
                createApplyStyleRangeCommand(
                  ws.id,
                  [{ row: norm.startRow, col: norm.startCol, cell: anchorCell }],
                  draftWb.styles,
                  label,
                ),
                nextWb,
              );
            }
          }
          stack.commit();
          return nextWb;
        },
        center ? 'Merged and centered cells.' : 'Merged cells.',
      );
      if (!activeWs || (expandedSel.startRow === expandedSel.endRow && expandedSel.startCol === expandedSel.endCol)) {
        return mutated;
      }
      return {
        ...mutated,
        activeCell: { row: expandedSel.startRow, col: expandedSel.startCol },
        selection: expandedSel,
      };
    });
  },

  unmergeSelection: () => {
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const ws = wb.sheets.find((s) => s.id === wb.activeSheetId);
          if (!ws) return wb;
          const nextMerges = computeUnmergeRangeUpdate(ws, curr.selection);
          if (nextMerges.length === ws.merges.length) return wb;
          return stack.execute(createSetMergesCommand(ws.id, nextMerges, 'Unmerge Cells'), wb);
        },
        'Unmerged cells.',
      ),
    );
  },

  autoSumSelection: (fnName = 'SUM') => {
    const state = get();
    const session = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    const ws = session?.workbook.sheets.find((s) => s.id === session.activeSheetId);
    if (!session || !ws) return;
    const upperFn = fnName.toUpperCase();
    const norm = normalizeRange(state.selection);
    const isSingle = norm.startRow === norm.endRow && norm.startCol === norm.endCol;

    if (isSingle) {
      const detected = detectAutoSumRange(ws, state.activeCell);
      if (!detected) {
        set({ statusMessage: `No adjacent numeric cells found for ${upperFn}.` });
        return;
      }
      state.setCellInput(
        state.activeCell.row,
        state.activeCell.col,
        `=${upperFn}(${formatRangeA1(detected)})`,
      );
      set({ statusMessage: `Inserted =${upperFn}(${formatRangeA1(detected)}).` });
      return;
    }

    const patches: CellPatch[] = [];
    if (norm.startRow === norm.endRow) {
      const targetCol = Math.min(ws.colCount - 1, norm.endCol + 1);
      const existing = ws.cells[cellKey(norm.startRow, targetCol)];
      const parsed = parseUserCellInput(`=${upperFn}(${formatRangeA1(norm)})`, existing?.styleId);
      patches.push({ row: norm.startRow, col: targetCol, cell: parsed });
      state.applyCellPatches(patches, `Auto${upperFn}`);
      state.setSelection({ row: norm.startRow, col: targetCol });
    } else {
      const targetRow = Math.min(ws.rowCount - 1, norm.endRow + 1);
      for (let c = norm.startCol; c <= norm.endCol; c += 1) {
        const colRange: SRangeRef = {
          startRow: norm.startRow,
          startCol: c,
          endRow: norm.endRow,
          endCol: c,
        };
        const existing = ws.cells[cellKey(targetRow, c)];
        const parsed = parseUserCellInput(`=${upperFn}(${formatRangeA1(colRange)})`, existing?.styleId);
        patches.push({ row: targetRow, col: c, cell: parsed });
      }
      state.applyCellPatches(patches, `Auto${upperFn}`);
      state.setSelection(
        { row: targetRow, col: norm.startCol },
        { startRow: targetRow, startCol: norm.startCol, endRow: targetRow, endCol: norm.endCol },
      );
    }
  },

  pasteSpecial: (mode) => {
    const state = get();
    const cb = state.clipboard;
    if (!cb) {
      set({ statusMessage: 'Clipboard is empty — copy cells first.' });
      return;
    }
    const session = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    const ws = session?.workbook.sheets.find((s) => s.id === session.activeSheetId);
    if (!session || !ws) return;

    const result = buildPastePatchesFromInternal(cb, state.selection, ws, session.workbook);
    const label =
      mode === 'values'
        ? 'Paste Values'
        : mode === 'formulas'
          ? 'Paste Formulas'
          : 'Paste Formats';
    const filteredPatches: CellPatch[] = result.patches.map((p) => {
      const dest = ws.cells[cellKey(p.row, p.col)];
      if (mode === 'values') {
        if (!p.cell) return p;
        return {
          row: p.row,
          col: p.col,
          cell: {
            value: p.cell.value,
            type: p.cell.type,
            ...(dest?.styleId ? { styleId: dest.styleId } : {}),
            ...(dest?.comment ? { comment: dest.comment } : {}),
          },
        };
      }
      if (mode === 'formulas') {
        if (!p.cell) return p;
        return {
          row: p.row,
          col: p.col,
          cell: {
            ...p.cell,
            ...(dest?.styleId ? { styleId: dest.styleId } : {}),
          },
        };
      }
      // formats
      const nextStyleId = p.cell?.styleId;
      if (!dest) {
        return {
          row: p.row,
          col: p.col,
          cell: nextStyleId ? { value: null, type: 'empty', styleId: nextStyleId } : undefined,
        };
      }
      const nextDest: SCell = { ...dest };
      if (nextStyleId) nextDest.styleId = nextStyleId;
      else delete nextDest.styleId;
      return { row: p.row, col: p.col, cell: nextDest };
    });

    const addedStyleList = mode === 'formats' ? Object.values(result.addedStyles) : [];
    set((curr) => ({
      selection: result.pastedRange,
      activeCell: { row: result.pastedRange.startRow, col: result.pastedRange.startCol },
      ...applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          if (addedStyleList.length > 0) {
            stack.beginTransaction(label);
            let nextWb = wb;
            for (const st of addedStyleList) {
              nextWb = stack.execute(createSetStyleCommand(st, 'Add Pasted Style'), nextWb);
            }
            nextWb = stack.execute(createSetCellsBatchCommand(ws.id, filteredPatches, label), nextWb);
            stack.commit();
            return nextWb;
          }
          return stack.execute(createSetCellsBatchCommand(ws.id, filteredPatches, label), wb);
        },
        `${label} (${filteredPatches.length} cell${filteredPatches.length === 1 ? '' : 's'}).`,
      ),
    }));
  },

  sortSelection: (direction, options) => {
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const ws = wb.sheets.find((s) => s.id === wb.activeSheetId);
          if (!ws) return wb;
          const tableRange = detectFilterTableRange(ws, curr.activeCell, curr.selection);
          if (!tableRange || tableRange.endRow <= tableRange.startRow) return wb;
          const hasHeader = options?.hasHeader ?? Boolean(ws.autoFilter);
          const sortCol = options?.col ?? curr.activeCell.col;
          const entries = computeSortedRangeCells(
            ws,
            tableRange,
            [{ col: sortCol, direction }],
            hasHeader,
          );
          if (entries.length === 0) return wb;
          return stack.execute(
            createSetCellsBatchCommand(
              ws.id,
              entries,
              direction === 'asc' ? 'Sort Ascending' : 'Sort Descending',
            ),
            wb,
          );
        },
        direction === 'asc' ? 'Sorted A → Z.' : 'Sorted Z → A.',
      ),
    );
  },

  toggleAutoFilter: () => {
    set((curr) => {
      const session = curr.openWorkbooks.find((s) => s.id === curr.activeWorkbookId);
      const ws = session?.workbook.sheets.find((s) => s.id === session.activeSheetId);
      if (!session || !ws) return curr;
      if (ws.autoFilter) {
        const rowMetaUpdates = computeAutoFilterHiddenRows(
          ws,
          undefined,
          ws.autoFilter.range,
          session.workbook.styles,
          session.workbook.date1904,
        );
        return applyStackMutation(
          curr.openWorkbooks,
          curr.activeWorkbookId,
          (wb, stack) =>
            stack.execute(
              createSetAutoFilterCommand(ws.id, undefined, rowMetaUpdates, 'Remove Filter'),
              wb,
            ),
          'Removed AutoFilter.',
        );
      }
      const range = detectFilterTableRange(ws, curr.activeCell, curr.selection);
      if (!range || range.endRow <= range.startRow) {
        return { ...curr, statusMessage: 'Select a data table with at least 2 rows to filter.' };
      }
      const nextFilter = { range, columns: {} };
      return applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) =>
          stack.execute(createSetAutoFilterCommand(ws.id, nextFilter, [], 'Enable Filter'), wb),
        `Enabled AutoFilter on ${formatRangeA1(range)}.`,
      );
    });
  },

  setAutoFilterColumn: (col, colFilter) => {
    set((curr) =>
      applyStackMutation(curr.openWorkbooks, curr.activeWorkbookId, (wb, stack) => {
        const ws = wb.sheets.find((s) => s.id === wb.activeSheetId);
        if (!ws?.autoFilter) return wb;
        const nextCols = { ...ws.autoFilter.columns };
        if (
          !colFilter ||
          (colFilter.allowedValues === undefined &&
            (!colFilter.search || colFilter.search.trim() === ''))
        ) {
          delete nextCols[col];
        } else {
          nextCols[col] = {
            ...(colFilter.allowedValues ? { allowedValues: [...colFilter.allowedValues] } : {}),
            ...(colFilter.search ? { search: colFilter.search } : {}),
          };
        }
        const nextFilter = { range: { ...ws.autoFilter.range }, columns: nextCols };
        const rowMetaUpdates = computeAutoFilterHiddenRows(
          ws,
          nextFilter,
          ws.autoFilter.range,
          wb.styles,
          wb.date1904,
        );
        return stack.execute(
          createSetAutoFilterCommand(ws.id, nextFilter, rowMetaUpdates, 'Filter Column'),
          wb,
        );
      }),
    );
  },

  clearAutoFilter: () => {
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const ws = wb.sheets.find((s) => s.id === wb.activeSheetId);
          if (!ws?.autoFilter) return wb;
          const nextFilter = { range: { ...ws.autoFilter.range }, columns: {} };
          const rowMetaUpdates = computeAutoFilterHiddenRows(
            ws,
            nextFilter,
            ws.autoFilter.range,
            wb.styles,
            wb.date1904,
          );
          return stack.execute(
            createSetAutoFilterCommand(ws.id, nextFilter, rowMetaUpdates, 'Clear Filters'),
            wb,
          );
        },
        'Cleared all column filters.',
      ),
    );
  },

  getAutoFilterColumnValues: (col) => {
    const state = get();
    const session = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    const ws = session?.workbook.sheets.find((s) => s.id === session.activeSheetId);
    if (!session || !ws?.autoFilter) return [];
    return collectFilterColumnValues(
      ws,
      ws.autoFilter.range,
      col,
      session.workbook.styles,
      session.workbook.date1904,
    );
  },

  removeDuplicatesInSelection: (keyCols, hasHeader = true) => {
    const state = get();
    const session = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    const ws = session?.workbook.sheets.find((s) => s.id === session.activeSheetId);
    if (!session || !ws) return 0;
    const range = detectFilterTableRange(ws, state.activeCell, state.selection);
    if (!range) return 0;
    const cols =
      keyCols && keyCols.length > 0
        ? keyCols
        : Array.from(
            { length: range.endCol - range.startCol + 1 },
            (_, idx) => range.startCol + idx,
          );
    const result = computeRemoveDuplicates(ws, range, cols, hasHeader);
    if (result.removedCount === 0) {
      set({ statusMessage: 'No duplicate values found.' });
      return 0;
    }
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) =>
          stack.execute(
            createSetCellsBatchCommand(ws.id, result.entries, 'Remove Duplicates'),
            wb,
          ),
        `Removed ${result.removedCount} duplicate row${result.removedCount === 1 ? '' : 's'}; ${result.keptCount} unique remain.`,
      ),
    );
    return result.removedCount;
  },

  addConditionalFormat: (rule) => {
    const id = nextConditionalRuleId();
    const newRule: SConditionalFormatRule = {
      ...rule,
      id,
      range: normalizeRange(rule.range),
      style: { ...rule.style },
    };
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const ws = wb.sheets.find((s) => s.id === wb.activeSheetId);
          if (!ws) return wb;
          const nextRules = [...(ws.conditionalFormats ?? []), newRule];
          return stack.execute(
            createSetConditionalFormatsCommand(ws.id, nextRules, 'Add Conditional Format'),
            wb,
          );
        },
        'Added conditional formatting rule.',
      ),
    );
    return id;
  },

  updateConditionalFormat: (ruleId, patch) => {
    set((curr) =>
      applyStackMutation(curr.openWorkbooks, curr.activeWorkbookId, (wb, stack) => {
        const ws = wb.sheets.find((s) => s.id === wb.activeSheetId);
        if (!ws?.conditionalFormats) return wb;
        const nextRules = ws.conditionalFormats.map((r) =>
          r.id === ruleId
            ? {
                ...r,
                ...patch,
                range: patch.range ? normalizeRange(patch.range) : r.range,
                style: patch.style ? { ...r.style, ...patch.style } : r.style,
              }
            : r,
        );
        return stack.execute(
          createSetConditionalFormatsCommand(ws.id, nextRules, 'Edit Conditional Format'),
          wb,
        );
      }),
    );
  },

  deleteConditionalFormat: (ruleId) => {
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const ws = wb.sheets.find((s) => s.id === wb.activeSheetId);
          if (!ws?.conditionalFormats) return wb;
          const nextRules = ws.conditionalFormats.filter((r) => r.id !== ruleId);
          return stack.execute(
            createSetConditionalFormatsCommand(
              ws.id,
              nextRules.length > 0 ? nextRules : undefined,
              'Delete Conditional Format',
            ),
            wb,
          );
        },
        'Deleted conditional formatting rule.',
      ),
    );
  },

  clearConditionalFormats: (rangeOnly = false) => {
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const ws = wb.sheets.find((s) => s.id === wb.activeSheetId);
          if (!ws?.conditionalFormats?.length) return wb;
          if (!rangeOnly) {
            return stack.execute(
              createSetConditionalFormatsCommand(ws.id, undefined, 'Clear Conditional Formats'),
              wb,
            );
          }
          const sel = normalizeRange(curr.selection);
          const nextRules = ws.conditionalFormats.filter((r) => {
            const rr = normalizeRange(r.range);
            return (
              rr.endRow < sel.startRow ||
              rr.startRow > sel.endRow ||
              rr.endCol < sel.startCol ||
              rr.startCol > sel.endCol
            );
          });
          return stack.execute(
            createSetConditionalFormatsCommand(
              ws.id,
              nextRules.length > 0 ? nextRules : undefined,
              'Clear Conditional Formats',
            ),
            wb,
          );
        },
        rangeOnly
          ? 'Cleared conditional formatting from selection.'
          : 'Cleared all conditional formatting rules on sheet.',
      ),
    );
  },

  addNamedRange: (nr) => {
    const cleanName = nr.name.trim();
    const cleanFormula = nr.formula.trim().replace(/^=/, '');
    if (!cleanName || !cleanFormula || !/^[A-Za-z_][A-Za-z0-9_.]*$/.test(cleanName)) {
      return false;
    }
    const state = get();
    const session = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    if (!session) return false;
    const duplicate = session.workbook.namedRanges.some(
      (existing) =>
        existing.name.toLowerCase() === cleanName.toLowerCase() &&
        existing.sheetId === nr.sheetId,
    );
    if (duplicate) return false;
    const nextList = [
      ...session.workbook.namedRanges,
      { ...nr, name: cleanName, formula: cleanFormula },
    ];
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => stack.execute(createSetNamedRangesCommand(nextList, 'Add Named Range'), wb),
        `Defined name "${cleanName}".`,
      ),
    );
    return true;
  },

  updateNamedRange: (originalName, next, originalSheetId) => {
    const cleanName = next.name.trim();
    const cleanFormula = next.formula.trim().replace(/^=/, '');
    if (!cleanName || !cleanFormula || !/^[A-Za-z_][A-Za-z0-9_.]*$/.test(cleanName)) {
      return false;
    }
    const state = get();
    const session = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    if (!session) return false;
    const idx = session.workbook.namedRanges.findIndex(
      (nr) =>
        nr.name.toLowerCase() === originalName.toLowerCase() && nr.sheetId === originalSheetId,
    );
    if (idx < 0) return false;
    const nextList = session.workbook.namedRanges.map((nr, i) =>
      i === idx ? { ...next, name: cleanName, formula: cleanFormula } : nr,
    );
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => stack.execute(createSetNamedRangesCommand(nextList, 'Edit Named Range'), wb),
        `Updated name "${cleanName}".`,
      ),
    );
    return true;
  },

  deleteNamedRange: (name, sheetId) => {
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const nextList = wb.namedRanges.filter(
            (nr) => !(nr.name.toLowerCase() === name.toLowerCase() && nr.sheetId === sheetId),
          );
          if (nextList.length === wb.namedRanges.length) return wb;
          return stack.execute(createSetNamedRangesCommand(nextList, 'Delete Named Range'), wb);
        },
        `Deleted name "${name}".`,
      ),
    );
  },

  setCellComment: (row, col, comment, sheetId) => {
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const targetSheetId = sheetId ?? wb.activeSheetId;
          const ws = wb.sheets.find((s) => s.id === targetSheetId);
          if (!ws) return wb;
          const existing = ws.cells[cellKey(row, col)];
          const trimmed = comment?.trim();
          if (!trimmed) {
            if (!existing?.comment) return wb;
            const { comment: _c, ...rest } = existing;
            const drop =
              rest.type === 'empty' && rest.formula === undefined && !rest.styleId && !rest.hyperlink;
            return stack.execute(
              createSetCellCommand(targetSheetId, row, col, drop ? undefined : rest, 'Delete Note'),
              wb,
            );
          }
          const nextCell: SCell = existing
            ? { ...existing, comment: trimmed }
            : { value: null, type: 'empty', comment: trimmed };
          return stack.execute(
            createSetCellCommand(targetSheetId, row, col, nextCell, 'Set Note'),
            wb,
          );
        },
        comment?.trim() ? 'Saved cell note.' : 'Removed cell note.',
      ),
    );
  },

  setCellHyperlink: (row, col, hyperlink, displayText, sheetId) => {
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const targetSheetId = sheetId ?? wb.activeSheetId;
          const ws = wb.sheets.find((s) => s.id === targetSheetId);
          if (!ws) return wb;
          const existing = ws.cells[cellKey(row, col)];
          const trimmed = hyperlink?.trim();
          if (!trimmed) {
            if (!existing?.hyperlink) return wb;
            const { hyperlink: _h, ...rest } = existing;
            const drop =
              rest.type === 'empty' && rest.formula === undefined && !rest.styleId && !rest.comment;
            return stack.execute(
              createSetCellCommand(
                targetSheetId,
                row,
                col,
                drop ? undefined : rest,
                'Remove Hyperlink',
              ),
              wb,
            );
          }
          const nextText = displayText?.trim();
          const nextCell: SCell = existing
            ? {
                ...existing,
                hyperlink: trimmed,
                ...(nextText
                  ? { value: nextText, type: 'string', formula: undefined }
                  : existing.type === 'empty'
                    ? { value: trimmed, type: 'string' }
                    : {}),
              }
            : {
                value: nextText || trimmed,
                type: 'string',
                hyperlink: trimmed,
              };
          return stack.execute(
            createSetCellCommand(targetSheetId, row, col, nextCell, 'Insert Hyperlink'),
            wb,
          );
        },
        hyperlink?.trim() ? 'Saved hyperlink.' : 'Removed hyperlink.',
      ),
    );
  },

  hideRows: (rows, sheetId) => {
    if (rows.length === 0) return;
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const targetSheetId = sheetId ?? wb.activeSheetId;
          const ws = wb.sheets.find((s) => s.id === targetSheetId);
          if (!ws) return wb;
          const entries = rows.map((row) => ({
            row,
            meta: { ...(ws.rowMeta[row] ?? {}), hidden: true },
          }));
          return stack.execute(createBatchRowMetaCommand(targetSheetId, entries, 'Hide Rows'), wb);
        },
        `Hid ${rows.length} row${rows.length === 1 ? '' : 's'}.`,
      ),
    );
  },

  unhideRows: (rows, sheetId) => {
    if (rows.length === 0) return;
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const targetSheetId = sheetId ?? wb.activeSheetId;
          const ws = wb.sheets.find((s) => s.id === targetSheetId);
          if (!ws) return wb;
          const entries = rows.map((row) => {
            const prev = ws.rowMeta[row];
            if (!prev?.hidden) return { row, meta: prev };
            const { hidden: _h, ...rest } = prev;
            return { row, meta: Object.keys(rest).length > 0 ? rest : undefined };
          });
          return stack.execute(
            createBatchRowMetaCommand(targetSheetId, entries, 'Unhide Rows'),
            wb,
          );
        },
        `Unhid ${rows.length} row${rows.length === 1 ? '' : 's'}.`,
      ),
    );
  },

  hideCols: (cols, sheetId) => {
    if (cols.length === 0) return;
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const targetSheetId = sheetId ?? wb.activeSheetId;
          const ws = wb.sheets.find((s) => s.id === targetSheetId);
          if (!ws) return wb;
          const entries = cols.map((col) => ({
            col,
            meta: { ...(ws.colMeta[col] ?? {}), hidden: true },
          }));
          return stack.execute(
            createBatchColMetaCommand(targetSheetId, entries, 'Hide Columns'),
            wb,
          );
        },
        `Hid ${cols.length} column${cols.length === 1 ? '' : 's'}.`,
      ),
    );
  },

  unhideCols: (cols, sheetId) => {
    if (cols.length === 0) return;
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const targetSheetId = sheetId ?? wb.activeSheetId;
          const ws = wb.sheets.find((s) => s.id === targetSheetId);
          if (!ws) return wb;
          const entries = cols.map((col) => {
            const prev = ws.colMeta[col];
            if (!prev?.hidden) return { col, meta: prev };
            const { hidden: _h, ...rest } = prev;
            return { col, meta: Object.keys(rest).length > 0 ? rest : undefined };
          });
          return stack.execute(
            createBatchColMetaCommand(targetSheetId, entries, 'Unhide Columns'),
            wb,
          );
        },
        `Unhid ${cols.length} column${cols.length === 1 ? '' : 's'}.`,
      ),
    );
  },

  updatePrintSetup: (patch, sheetId) => {
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const targetSheetId = sheetId ?? wb.activeSheetId;
          const ws = wb.sheets.find((s) => s.id === targetSheetId);
          if (!ws) return wb;
          const nextSetup: SPrintSetup = { ...(ws.printSetup ?? {}), ...patch };
          return stack.execute(createSetPrintSetupCommand(targetSheetId, nextSetup), wb);
        },
        'Updated page setup.',
      ),
    );
  },

  updateAllPrintSetup: (patch, sheetIds) => {
    set((curr) =>
      applyStackMutation(
        curr.openWorkbooks,
        curr.activeWorkbookId,
        (wb, stack) => {
          const targets = sheetIds
            ? wb.sheets.filter((s) => sheetIds.includes(s.id))
            : wb.sheets.filter((s) => !s.hidden);
          let nextWb = wb;
          for (const ws of targets) {
            const nextSetup: SPrintSetup = { ...(ws.printSetup ?? {}), ...patch };
            nextWb = stack.execute(createSetPrintSetupCommand(ws.id, nextSetup), nextWb);
          }
          return nextWb;
        },
        'Updated page setup for all sheets.',
      ),
    );
  },

  replaceInSheet: (query, replacement, options, replaceAll = false, targetCell) => {
    const state = get();
    const session = state.openWorkbooks.find((s) => s.id === state.activeWorkbookId);
    const ws = session?.workbook.sheets.find((s) => s.id === session.activeSheetId);
    if (!session || !ws) return 0;
    const entries = computeReplaceEntries(
      ws,
      query,
      replacement,
      options,
      replaceAll ? undefined : targetCell,
    );
    if (entries.length === 0) {
      set({ statusMessage: 'No matches replaced.' });
      return 0;
    }
    const patches: CellPatch[] = entries.map((e) => {
      const existing = ws.cells[cellKey(e.row, e.col)];
      return {
        row: e.row,
        col: e.col,
        cell: parseUserCellInput(e.rawInput, existing?.styleId),
      };
    });
    state.applyCellPatches(patches, replaceAll ? 'Replace All' : 'Replace');
    set({
      statusMessage: `Replaced ${patches.length} occurrence${patches.length === 1 ? '' : 's'}.`,
    });
    return patches.length;
  },

  setZoom: (zoom) => {
    const clamped = clampZoom(zoom);
    set((state) => ({
      zoom: clamped,
      openWorkbooks: state.openWorkbooks.map((s) =>
        s.id === state.activeWorkbookId ? { ...s, zoom: clamped } : s,
      ),
    }));
  },

  fitUsedSheetToViewport: () => {
    set({ fitUsedRequest: { nonce: Date.now() + Math.random() } });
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
      showFormulas: false,
      sheetInspectorTab: 'format',
      formatPainterStyle: null,
      formulaAudit: null,
      showFindReplace: false,
      findReplaceMode: 'find',
      showPrintPreview: false,
      zoom: 1,
      fitUsedRequest: null,
      statusMessage: null,
      activeCell: DEFAULT_CELL_REF,
      selection: DEFAULT_SELECTION,
      clipboard: null,
      pendingCloseWorkbookId: null,
      drawingToolMode: 'select',
      selectedDrawingId: null,
    });
  },
}));
