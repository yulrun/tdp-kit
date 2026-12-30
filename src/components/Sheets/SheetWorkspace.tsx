import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowDownZA,
  ArrowUpAZ,
  ClipboardPaste,
  Copy,
  Eraser,
  Eye,
  EyeOff,
  FileSpreadsheet,
  Filter,
  GitBranch,
  Link2,
  MessageSquare,
  Paintbrush,
  Rows3,
  Scissors,
  Snowflake,
  Trash2,
} from 'lucide-react';
import { cellKey, formatRangeA1, normalizeRange } from '@/core/sheets/cellAddress';
import { insertOrReplaceRefInFormula } from '@/core/sheets/formula/formulaEditing';
import {
  buildMergeLookup,
  computeVirtualDimensions,
  DEFAULT_COL_WIDTH_CHARS,
  DEFAULT_ROW_HEIGHT_PT,
  stepSelectionCell,
} from '@/core/sheets/gridGeometry';
import { resolveFreezePanesTarget } from '@/core/sheets/styleUtils';
import { formatCellInput } from '@/core/sheets/workbookFactory';
import { useSheetStore } from '@/store/useSheetStore';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';
import type { SCellRef, SRangeRef } from '@/types/sheets';
import { SheetContextMenu, type SheetContextMenuItem } from './SheetContextMenu';
import { SheetPrintPreviewDialog } from './SheetPrintPreviewDialog';
import {
  SheetDimensionDialog,
  SheetFindReplacePanel,
  SheetHyperlinkDialog,
  SheetNoteDialog,
} from './SheetDialogs';
import { SheetFormulaBar } from './SheetFormulaBar';
import { SheetGrid, type SheetGridScrollHandle } from './SheetGrid';
import { SheetTabs } from './SheetTabs';

interface ContextMenuState {
  kind: 'cell' | 'row' | 'col' | 'drawing';
  x: number;
  y: number;
  row: number;
  col: number;
  shapeId?: string;
}

export interface SheetWorkspaceProps {
  workbookId?: string;
  sheetIdOverride?: string;
  disabledSheetId?: string;
  zoomOverride?: number;
  isFocusedPane?: boolean;
  onSelectSheetOverride?: (sheetId: string) => void;
  onFocusPane?: () => void;
}

export function SheetWorkspace({
  workbookId,
  sheetIdOverride,
  disabledSheetId,
  zoomOverride,
  isFocusedPane = true,
  onSelectSheetOverride,
  onFocusPane,
}: SheetWorkspaceProps = {}) {
  const openWorkbooks = useSheetStore((s) => s.openWorkbooks);
  const activeWorkbookId = useSheetStore((s) => s.activeWorkbookId);
  const showFormulaBar = useSheetStore((s) => s.showFormulaBar);
  const showGridlines = useSheetStore((s) => s.showGridlines);
  const showHeadings = useSheetStore((s) => s.showHeadings);
  const showFormulas = useSheetStore((s) => s.showFormulas);
  const formatPainterStyle = useSheetStore((s) => s.formatPainterStyle);
  const formulaAudit = useSheetStore((s) => s.formulaAudit);
  const storeZoom = useSheetStore((s) => s.zoom);
  const setZoom = useSheetStore((s) => s.setZoom);
  const fitUsedRequest = useSheetStore((s) => s.fitUsedRequest);
  const storeActiveCell = useSheetStore((s) => s.activeCell);
  const storeSelection = useSheetStore((s) => s.selection);
  const clipboard = useSheetStore((s) => s.clipboard);

  const setActiveSheet = useSheetStore((s) => s.setActiveSheet);
  const addWorksheet = useSheetStore((s) => s.addWorksheet);
  const duplicateWorksheet = useSheetStore((s) => s.duplicateWorksheet);
  const renameWorksheet = useSheetStore((s) => s.renameWorksheet);
  const deleteWorksheet = useSheetStore((s) => s.deleteWorksheet);
  const reorderWorksheet = useSheetStore((s) => s.reorderWorksheet);
  const setWorksheetTabColor = useSheetStore((s) => s.setWorksheetTabColor);
  const setSelection = useSheetStore((s) => s.setSelection);
  const setCellInput = useSheetStore((s) => s.setCellInput);
  const clearCellRange = useSheetStore((s) => s.clearCellRange);
  const clearSelection = useSheetStore((s) => s.clearSelection);
  const fillRangeFromSource = useSheetStore((s) => s.fillRangeFromSource);
  const copySelection = useSheetStore((s) => s.copySelection);
  const pasteClipboard = useSheetStore((s) => s.pasteClipboard);
  const pasteSpecial = useSheetStore((s) => s.pasteSpecial);
  const clearClipboard = useSheetStore((s) => s.clearClipboard);
  const setColWidth = useSheetStore((s) => s.setColWidth);
  const setRowHeight = useSheetStore((s) => s.setRowHeight);
  const autoFitColumns = useSheetStore((s) => s.autoFitColumns);
  const autoFitRows = useSheetStore((s) => s.autoFitRows);
  const insertRows = useSheetStore((s) => s.insertRows);
  const deleteRows = useSheetStore((s) => s.deleteRows);
  const insertCols = useSheetStore((s) => s.insertCols);
  const deleteCols = useSheetStore((s) => s.deleteCols);
  const hideRows = useSheetStore((s) => s.hideRows);
  const unhideRows = useSheetStore((s) => s.unhideRows);
  const hideCols = useSheetStore((s) => s.hideCols);
  const unhideCols = useSheetStore((s) => s.unhideCols);
  const setFreezePanes = useSheetStore((s) => s.setFreezePanes);
  const sortSelection = useSheetStore((s) => s.sortSelection);
  const toggleAutoFilter = useSheetStore((s) => s.toggleAutoFilter);
  const setAutoFilterColumn = useSheetStore((s) => s.setAutoFilterColumn);
  const getAutoFilterColumnValues = useSheetStore((s) => s.getAutoFilterColumnValues);
  const toggleBold = useSheetStore((s) => s.toggleBold);
  const toggleItalic = useSheetStore((s) => s.toggleItalic);
  const toggleUnderline = useSheetStore((s) => s.toggleUnderline);
  const autoSumSelection = useSheetStore((s) => s.autoSumSelection);
  const toggleSheetViewOption = useSheetStore((s) => s.toggleSheetViewOption);
  const setShowFindReplace = useSheetStore((s) => s.setShowFindReplace);
  const setSheetInspectorTab = useSheetStore((s) => s.setSheetInspectorTab);
  const applyFormatPainter = useSheetStore((s) => s.applyFormatPainter);
  const cancelFormatPainter = useSheetStore((s) => s.cancelFormatPainter);
  const tracePrecedents = useSheetStore((s) => s.tracePrecedents);
  const traceDependents = useSheetStore((s) => s.traceDependents);
  const clearFormulaAudit = useSheetStore((s) => s.clearFormulaAudit);
  const setCellComment = useSheetStore((s) => s.setCellComment);
  const setCellHyperlink = useSheetStore((s) => s.setCellHyperlink);
  const undo = useSheetStore((s) => s.undo);
  const redo = useSheetStore((s) => s.redo);
  const drawingToolMode = useSheetStore((s) => s.drawingToolMode);
  const selectedDrawingId = useSheetStore((s) => s.selectedDrawingId);
  const setDrawingToolMode = useSheetStore((s) => s.setDrawingToolMode);
  const selectDrawing = useSheetStore((s) => s.selectDrawing);
  const addDrawingShape = useSheetStore((s) => s.addDrawingShape);
  const updateDrawingShape = useSheetStore((s) => s.updateDrawingShape);
  const deleteDrawingShape = useSheetStore((s) => s.deleteDrawingShape);

  const setShowSheetInspectorPane = useWorkspaceStore((s) => s.setShowSheetInspectorPane);

  const gridHandleRef = useRef<SheetGridScrollHandle | null>(null);
  const formulaBarInputRef = useRef<HTMLInputElement | null>(null);

  const [isEditing, setIsEditing] = useState(false);
  const [editSource, setEditSource] = useState<'cell' | 'bar'>('cell');
  const [draft, setDraft] = useState('');
  const [caretPos, setCaretPos] = useState(0);
  const activeRefSpanRef = useRef<{ start: number; end: number } | null>(null);
  const [contextMenu, setContextMenu] = useState<ContextMenuState | null>(null);
  const [noteDialogCell, setNoteDialogCell] = useState<SCellRef | null>(null);
  const [linkDialogCell, setLinkDialogCell] = useState<SCellRef | null>(null);
  const [dimensionDialog, setDimensionDialog] = useState<{
    axis: 'row' | 'col';
    indices: number[];
  } | null>(null);

  const effectiveWorkbookId = workbookId ?? activeWorkbookId;
  const session = openWorkbooks.find((s) => s.id === effectiveWorkbookId);
  const workbook = session?.workbook;
  const effectiveSheetId = sheetIdOverride ?? session?.activeSheetId;
  const activeSheet =
    workbook?.sheets.find((ws) => ws.id === effectiveSheetId) ?? workbook?.sheets[0];

  const isUsingStoreActive =
    isFocusedPane &&
    effectiveWorkbookId === activeWorkbookId &&
    (!sheetIdOverride || sheetIdOverride === session?.activeSheetId);

  const savedSheetSel = activeSheet
    ? session?.selectionBySheet?.[activeSheet.id]
    : undefined;

  const activeCell: SCellRef = isUsingStoreActive
    ? storeActiveCell
    : (savedSheetSel?.activeCell ?? { row: 0, col: 0 });
  const selection: SRangeRef = isUsingStoreActive
    ? storeSelection
    : (savedSheetSel?.selection ?? { startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
  const zoom = zoomOverride ?? (isUsingStoreActive ? storeZoom : (session?.zoom ?? 1));

  const currentCell = activeSheet?.cells[cellKey(activeCell.row, activeCell.col)];
  const rawCellValue = formatCellInput(currentCell);

  // Cancel editing when switching workbooks, sheets, or losing pane focus
  useEffect(() => {
    setIsEditing(false);
    setDraft('');
    setCaretPos(0);
    setContextMenu(null);
    activeRefSpanRef.current = null;
  }, [effectiveWorkbookId, activeSheet?.id, isFocusedPane]);

  // Keep draft synchronized with active cell when not editing
  useEffect(() => {
    if (!isEditing) {
      setDraft(rawCellValue);
      setCaretPos(rawCellValue.length);
      activeRefSpanRef.current = null;
    }
  }, [rawCellValue, isEditing, activeCell.row, activeCell.col]);

  const startBarEdit = useCallback(
    (initialDraft?: string, initialCaret?: number) => {
      const next = initialDraft !== undefined ? initialDraft : rawCellValue;
      setEditSource('bar');
      setDraft(next);
      setCaretPos(initialCaret ?? next.length);
      setIsEditing(true);
      activeRefSpanRef.current = null;
    },
    [rawCellValue],
  );

  const startCellEdit = useCallback(
    (initialDraft?: string, initialCaret?: number) => {
      const next = initialDraft !== undefined ? initialDraft : rawCellValue;
      setEditSource('cell');
      setDraft(next);
      setCaretPos(initialCaret ?? next.length);
      setIsEditing(true);
      activeRefSpanRef.current = null;
    },
    [rawCellValue],
  );

  const handleDraftChange = useCallback((nextDraft: string, nextCaret: number) => {
    setDraft(nextDraft);
    setCaretPos(nextCaret);
    activeRefSpanRef.current = null;
  }, []);

  const commitEdit = useCallback(
    (moveDir: 'down' | 'right' | 'up' | 'left' | 'none' = 'none') => {
      if (!activeSheet || !isEditing) return;
      setCellInput(activeCell.row, activeCell.col, draft, activeSheet.id);
      setIsEditing(false);
      activeRefSpanRef.current = null;

      if (moveDir !== 'none') {
        const dR = moveDir === 'down' ? 1 : moveDir === 'up' ? -1 : 0;
        const dC = moveDir === 'right' ? 1 : moveDir === 'left' ? -1 : 0;
        const dims = computeVirtualDimensions(activeSheet);
        const next = stepSelectionCell(
          activeCell,
          dR,
          dC,
          Math.max(0, dims.rowCount - 1),
          Math.max(0, dims.colCount - 1),
          buildMergeLookup(activeSheet.merges),
        );
        setSelection(next);
        gridHandleRef.current?.scrollToCell(next.row, next.col);
      }
      gridHandleRef.current?.focusGrid();
    },
    [activeSheet, isEditing, setCellInput, activeCell.row, activeCell.col, draft, setSelection],
  );

  const cancelEdit = useCallback(() => {
    setIsEditing(false);
    setDraft(rawCellValue);
    setCaretPos(rawCellValue.length);
    activeRefSpanRef.current = null;
    gridHandleRef.current?.focusGrid();
  }, [rawCellValue]);

  const handleInsertOrReplaceFormulaRef = useCallback(
    (range: SRangeRef, isExtendingDrag: boolean) => {
      const refText = formatRangeA1(range);
      const replaceSpan = isExtendingDrag ? activeRefSpanRef.current ?? undefined : undefined;
      const result = insertOrReplaceRefInFormula(draft, caretPos, refText, replaceSpan);
      setDraft(result.text);
      setCaretPos(result.caretPos);
      activeRefSpanRef.current = result.span;
    },
    [draft, caretPos],
  );

  const handleFinalizeFormulaRefDrag = useCallback(() => {
    activeRefSpanRef.current = null;
    if (editSource === 'bar') {
      requestAnimationFrame(() => {
        const el = formulaBarInputRef.current;
        if (el) {
          el.focus();
          el.setSelectionRange(caretPos, caretPos);
        }
      });
    }
  }, [editSource, caretPos]);

  const handleNavigateRange = useCallback(
    (range: SRangeRef) => {
      setSelection({ row: range.startRow, col: range.startCol }, range);
      gridHandleRef.current?.scrollToCell(range.startRow, range.startCol);
      gridHandleRef.current?.focusGrid();
    },
    [setSelection],
  );

  const openFormatInspector = useCallback(() => {
    setSheetInspectorTab('format');
    setShowSheetInspectorPane(true);
  }, [setSheetInspectorTab, setShowSheetInspectorPane]);

  const contextMenuItems = useMemo<SheetContextMenuItem[]>(() => {
    if (!contextMenu || !activeSheet) return [];
    if (contextMenu.kind === 'drawing' && contextMenu.shapeId) {
      const shapeId = contextMenu.shapeId;
      const lineColors: Array<{ label: string; color: string }> = [
        { label: 'Black', color: '#000000' },
        { label: 'Blue', color: '#2563EB' },
        { label: 'Red', color: '#DC2626' },
        { label: 'Green', color: '#16A34A' },
        { label: 'Orange', color: '#D97706' },
        { label: 'Purple', color: '#7C3AED' },
        { label: 'Gray', color: '#64748B' },
      ];
      const widths = [0.75, 1.5, 2.25, 3];
      const dashes: Array<{ label: string; value: 'solid' | 'dash' | 'dot' | 'dashDot' }> = [
        { label: 'Solid', value: 'solid' },
        { label: 'Dashed', value: 'dash' },
        { label: 'Dotted', value: 'dot' },
        { label: 'Dash-Dot', value: 'dashDot' },
      ];
      const arrows: Array<{
        label: string;
        value: 'none' | 'triangle' | 'arrow' | 'stealth' | 'diamond' | 'oval';
      }> = [
        { label: 'None', value: 'none' },
        { label: 'Triangle', value: 'triangle' },
        { label: 'Open', value: 'arrow' },
        { label: 'Stealth', value: 'stealth' },
        { label: 'Diamond', value: 'diamond' },
        { label: 'Oval', value: 'oval' },
      ];
      return [
        {
          id: 'drawing-color',
          label: 'Line Color',
          icon: <Paintbrush className="h-3.5 w-3.5" />,
          submenu: lineColors.map((c) => ({
            id: `drawing-color-${c.label}`,
            label: c.label,
            onSelect: () =>
              updateDrawingShape(
                shapeId,
                (prev) => ({
                  ...prev,
                  stroke: {
                    ...(prev.stroke ?? { widthPt: 1.5 }),
                    color: c.color,
                  },
                }),
                'Change line color',
                activeSheet.id,
              ),
          })),
        },
        {
          id: 'drawing-width',
          label: 'Line Width',
          submenu: widths.map((w) => ({
            id: `drawing-width-${w}`,
            label: `${w} pt`,
            onSelect: () =>
              updateDrawingShape(
                shapeId,
                (prev) => ({
                  ...prev,
                  stroke: {
                    ...(prev.stroke ?? {}),
                    widthEmu: Math.round(w * 12700),
                  },
                }),
                'Change line width',
                activeSheet.id,
              ),
          })),
        },
        {
          id: 'drawing-dash',
          label: 'Dash Style',
          submenu: dashes.map((d) => ({
            id: `drawing-dash-${d.value}`,
            label: d.label,
            onSelect: () =>
              updateDrawingShape(
                shapeId,
                (prev) => ({
                  ...prev,
                  stroke: {
                    ...(prev.stroke ?? { color: '#2563EB' }),
                    dash: d.value,
                  },
                }),
                'Change line dash',
                activeSheet.id,
              ),
          })),
        },
        {
          id: 'drawing-head-arrow',
          label: 'Start Arrow',
          submenu: arrows.map((a) => ({
            id: `drawing-head-${a.value}`,
            label: a.label,
            onSelect: () =>
              updateDrawingShape(
                shapeId,
                (prev) => ({
                  ...prev,
                  stroke: {
                    ...(prev.stroke ?? { color: '#2563EB', widthPt: 1.5 }),
                    headEnd: { type: a.value },
                  },
                }),
                'Change start arrow',
                activeSheet.id,
              ),
          })),
        },
        {
          id: 'drawing-tail-arrow',
          label: 'End Arrow',
          submenu: arrows.map((a) => ({
            id: `drawing-tail-${a.value}`,
            label: a.label,
            onSelect: () =>
              updateDrawingShape(
                shapeId,
                (prev) => ({
                  ...prev,
                  stroke: {
                    ...(prev.stroke ?? { color: '#2563EB', widthPt: 1.5 }),
                    tailEnd: { type: a.value },
                  },
                }),
                'Change end arrow',
                activeSheet.id,
              ),
          })),
        },
        { id: 'drawing-sep-1', separator: true },
        {
          id: 'drawing-props',
          label: 'Line Properties...',
          onSelect: () => openFormatInspector(),
        },
        {
          id: 'drawing-delete',
          label: 'Delete Line',
          icon: <Trash2 className="h-3.5 w-3.5" />,
          danger: true,
          onSelect: () => deleteDrawingShape(shapeId, activeSheet.id),
        },
      ];
    }
    const norm = normalizeRange(selection);
    const rowIndices: number[] = [];
    for (let r = norm.startRow; r <= norm.endRow; r += 1) rowIndices.push(r);
    const colIndices: number[] = [];
    for (let c = norm.startCol; c <= norm.endCol; c += 1) colIndices.push(c);

    if (contextMenu.kind === 'row') {
      const count = rowIndices.length;
      const labelSuffix = count > 1 ? ` (${count} rows)` : '';
      return [
        {
          id: 'ins-row',
          label: `Insert Row Above${labelSuffix}`,
          icon: <Rows3 className="h-3.5 w-3.5" />,
          onSelect: () => insertRows(norm.startRow, count, activeSheet.id),
        },
        {
          id: 'del-row',
          label: `Delete Row${labelSuffix}`,
          icon: <Trash2 className="h-3.5 w-3.5" />,
          danger: true,
          onSelect: () => deleteRows(norm.startRow, count, activeSheet.id),
        },
        { id: 'sep-r1', separator: true },
        {
          id: 'hide-row',
          label: `Hide Row${labelSuffix}`,
          icon: <EyeOff className="h-3.5 w-3.5" />,
          onSelect: () => hideRows(rowIndices, activeSheet.id),
        },
        {
          id: 'unhide-row',
          label: `Unhide Row${labelSuffix}`,
          icon: <Eye className="h-3.5 w-3.5" />,
          onSelect: () => unhideRows(rowIndices, activeSheet.id),
        },
        {
          id: 'row-height',
          label: 'Row Height...',
          onSelect: () => setDimensionDialog({ axis: 'row', indices: rowIndices }),
        },
        {
          id: 'autofit-row',
          label: 'AutoFit Row Height',
          onSelect: () => autoFitRows(rowIndices, activeSheet.id),
        },
        { id: 'sep-r2', separator: true },
        {
          id: 'clear-row',
          label: 'Clear Contents',
          icon: <Eraser className="h-3.5 w-3.5" />,
          onSelect: () => clearSelection('contents'),
        },
        {
          id: 'fmt-row',
          label: 'Format Cells...',
          icon: <Paintbrush className="h-3.5 w-3.5" />,
          onSelect: openFormatInspector,
        },
      ];
    }

    if (contextMenu.kind === 'col') {
      const count = colIndices.length;
      const labelSuffix = count > 1 ? ` (${count} cols)` : '';
      return [
        {
          id: 'ins-col',
          label: `Insert Column Left${labelSuffix}`,
          onSelect: () => insertCols(norm.startCol, count, activeSheet.id),
        },
        {
          id: 'del-col',
          label: `Delete Column${labelSuffix}`,
          icon: <Trash2 className="h-3.5 w-3.5" />,
          danger: true,
          onSelect: () => deleteCols(norm.startCol, count, activeSheet.id),
        },
        { id: 'sep-c1', separator: true },
        {
          id: 'hide-col',
          label: `Hide Column${labelSuffix}`,
          icon: <EyeOff className="h-3.5 w-3.5" />,
          onSelect: () => hideCols(colIndices, activeSheet.id),
        },
        {
          id: 'unhide-col',
          label: `Unhide Column${labelSuffix}`,
          icon: <Eye className="h-3.5 w-3.5" />,
          onSelect: () => unhideCols(colIndices, activeSheet.id),
        },
        {
          id: 'col-width',
          label: 'Column Width...',
          onSelect: () => setDimensionDialog({ axis: 'col', indices: colIndices }),
        },
        {
          id: 'autofit-col',
          label: 'AutoFit Column Width',
          onSelect: () => autoFitColumns(colIndices, activeSheet.id),
        },
        { id: 'sep-c2', separator: true },
        {
          id: 'sort-asc',
          label: 'Sort A to Z',
          icon: <ArrowUpAZ className="h-3.5 w-3.5" />,
          onSelect: () => sortSelection('asc', { col: contextMenu.col }),
        },
        {
          id: 'sort-desc',
          label: 'Sort Z to A',
          icon: <ArrowDownZA className="h-3.5 w-3.5" />,
          onSelect: () => sortSelection('desc', { col: contextMenu.col }),
        },
        {
          id: 'toggle-filter',
          label: activeSheet.autoFilter ? 'Turn Off AutoFilter' : 'Turn On AutoFilter',
          icon: <Filter className="h-3.5 w-3.5" />,
          onSelect: () => toggleAutoFilter(),
        },
        { id: 'sep-c3', separator: true },
        {
          id: 'clear-col',
          label: 'Clear Contents',
          icon: <Eraser className="h-3.5 w-3.5" />,
          onSelect: () => clearSelection('contents'),
        },
        {
          id: 'fmt-col',
          label: 'Format Cells...',
          icon: <Paintbrush className="h-3.5 w-3.5" />,
          onSelect: openFormatInspector,
        },
      ];
    }

    // Cell context menu
    const isFrozen = activeSheet.frozenRows > 0 || activeSheet.frozenCols > 0;
    const { rowCount, colCount } = computeVirtualDimensions(activeSheet);
    const freezeTarget = resolveFreezePanesTarget(
      { row: contextMenu.row, col: contextMenu.col },
      selection,
      rowCount,
      colCount,
    );
    const targetCell = activeSheet.cells[cellKey(contextMenu.row, contextMenu.col)];
    return [
      {
        id: 'cut',
        label: 'Cut',
        shortcut: 'Ctrl+X',
        icon: <Scissors className="h-3.5 w-3.5" />,
        onSelect: () => void copySelection(true),
      },
      {
        id: 'copy',
        label: 'Copy',
        shortcut: 'Ctrl+C',
        icon: <Copy className="h-3.5 w-3.5" />,
        onSelect: () => void copySelection(false),
      },
      {
        id: 'paste',
        label: 'Paste',
        shortcut: 'Ctrl+V',
        icon: <ClipboardPaste className="h-3.5 w-3.5" />,
        disabled: !clipboard,
        onSelect: () => pasteClipboard(),
      },
      {
        id: 'paste-special',
        label: 'Paste Special',
        disabled: !clipboard,
        submenu: [
          {
            id: 'ps-values',
            label: 'Values Only',
            onSelect: () => pasteSpecial('values'),
          },
          {
            id: 'ps-formulas',
            label: 'Formulas Only',
            onSelect: () => pasteSpecial('formulas'),
          },
          {
            id: 'ps-formats',
            label: 'Formats Only',
            onSelect: () => pasteSpecial('formats'),
          },
        ],
      },
      { id: 'sep-1', separator: true },
      {
        id: 'ins-row-cell',
        label: 'Insert Row Above',
        onSelect: () => insertRows(norm.startRow, 1, activeSheet.id),
      },
      {
        id: 'ins-col-cell',
        label: 'Insert Column Left',
        onSelect: () => insertCols(norm.startCol, 1, activeSheet.id),
      },
      {
        id: 'del-row-cell',
        label: 'Delete Row',
        danger: true,
        onSelect: () => deleteRows(norm.startRow, 1, activeSheet.id),
      },
      {
        id: 'del-col-cell',
        label: 'Delete Column',
        danger: true,
        onSelect: () => deleteCols(norm.startCol, 1, activeSheet.id),
      },
      { id: 'sep-2', separator: true },
      {
        id: 'fmt-cells',
        label: 'Format Cells...',
        icon: <Paintbrush className="h-3.5 w-3.5" />,
        onSelect: openFormatInspector,
      },
      {
        id: 'clear-sub',
        label: 'Clear',
        icon: <Eraser className="h-3.5 w-3.5" />,
        submenu: [
          {
            id: 'clear-contents',
            label: 'Clear Contents',
            onSelect: () => clearSelection('contents'),
          },
          {
            id: 'clear-formats',
            label: 'Clear Formats',
            onSelect: () => clearSelection('formats'),
          },
          {
            id: 'clear-all',
            label: 'Clear All',
            onSelect: () => clearSelection('all'),
          },
        ],
      },
      { id: 'sep-3', separator: true },
      {
        id: 'sort-sub',
        label: 'Sort',
        icon: <ArrowUpAZ className="h-3.5 w-3.5" />,
        submenu: [
          {
            id: 'sort-asc-cell',
            label: 'Sort A to Z',
            onSelect: () => sortSelection('asc', { col: contextMenu.col }),
          },
          {
            id: 'sort-desc-cell',
            label: 'Sort Z to A',
            onSelect: () => sortSelection('desc', { col: contextMenu.col }),
          },
        ],
      },
      {
        id: 'filter-cell',
        label: activeSheet.autoFilter ? 'Turn Off AutoFilter' : 'Filter',
        icon: <Filter className="h-3.5 w-3.5" />,
        onSelect: () => toggleAutoFilter(),
      },
      { id: 'sep-4', separator: true },
      {
        id: 'note-cell',
        label: targetCell?.comment ? 'Edit Note...' : 'Insert Note...',
        icon: <MessageSquare className="h-3.5 w-3.5" />,
        onSelect: () => setNoteDialogCell({ row: contextMenu.row, col: contextMenu.col }),
      },
      {
        id: 'link-cell',
        label: targetCell?.hyperlink ? 'Edit Hyperlink...' : 'Insert Hyperlink...',
        icon: <Link2 className="h-3.5 w-3.5" />,
        onSelect: () => setLinkDialogCell({ row: contextMenu.row, col: contextMenu.col }),
      },
      {
        id: 'freeze-cell',
        label: isFrozen ? 'Unfreeze Panes' : `Freeze Panes (${freezeTarget.description})`,
        icon: <Snowflake className="h-3.5 w-3.5" />,
        onSelect: () => {
          if (isFrozen) setFreezePanes(0, 0, activeSheet.id);
          else setFreezePanes(freezeTarget.frozenRows, freezeTarget.frozenCols, activeSheet.id);
        },
      },
      {
        id: 'audit-sub',
        label: 'Formula Audit',
        icon: <GitBranch className="h-3.5 w-3.5" />,
        submenu: [
          {
            id: 'trace-prec',
            label: 'Trace Precedents',
            onSelect: () => {
              tracePrecedents({ row: contextMenu.row, col: contextMenu.col }, activeSheet.id);
              setSheetInspectorTab('audit');
              setShowSheetInspectorPane(true);
            },
          },
          {
            id: 'trace-dep',
            label: 'Trace Dependents',
            onSelect: () => {
              traceDependents({ row: contextMenu.row, col: contextMenu.col }, activeSheet.id);
              setSheetInspectorTab('audit');
              setShowSheetInspectorPane(true);
            },
          },
          {
            id: 'clear-audit',
            label: 'Clear Audit Arrows',
            disabled: !formulaAudit,
            onSelect: () => clearFormulaAudit(),
          },
        ],
      },
    ];
  }, [
    contextMenu,
    activeSheet,
    selection,
    clipboard,
    formulaAudit,
    insertRows,
    deleteRows,
    insertCols,
    deleteCols,
    hideRows,
    unhideRows,
    hideCols,
    unhideCols,
    autoFitRows,
    autoFitColumns,
    clearSelection,
    openFormatInspector,
    sortSelection,
    toggleAutoFilter,
    copySelection,
    pasteClipboard,
    pasteSpecial,
    setFreezePanes,
    tracePrecedents,
    traceDependents,
    clearFormulaAudit,
    setSheetInspectorTab,
    setShowSheetInspectorPane,
    updateDrawingShape,
    deleteDrawingShape,
  ]);

  if (!session || !workbook || !activeSheet) return null;

  const noteCellData = noteDialogCell
    ? activeSheet.cells[cellKey(noteDialogCell.row, noteDialogCell.col)]
    : undefined;
  const linkCellData = linkDialogCell
    ? activeSheet.cells[cellKey(linkDialogCell.row, linkDialogCell.col)]
    : undefined;

  const dimensionDefaultValue = dimensionDialog
    ? dimensionDialog.axis === 'row'
      ? (activeSheet.defaultRowHeight ?? DEFAULT_ROW_HEIGHT_PT)
      : (activeSheet.defaultColWidth ?? DEFAULT_COL_WIDTH_CHARS)
    : DEFAULT_ROW_HEIGHT_PT;

  const dimensionInitialValue: number | null = dimensionDialog
    ? (() => {
        const vals = dimensionDialog.indices.map((idx) =>
          dimensionDialog.axis === 'row'
            ? (activeSheet.rowMeta[idx]?.height ?? dimensionDefaultValue)
            : (activeSheet.colMeta[idx]?.width ?? dimensionDefaultValue),
        );
        if (vals.length === 0) return dimensionDefaultValue;
        const first = vals[0];
        return vals.every((v) => Math.abs(v - first) < 0.01) ? first : null;
      })()
    : null;

  return (
    <div
      className="flex flex-1 flex-col overflow-hidden bg-white"
      onMouseDownCapture={() => {
        if (!isFocusedPane) onFocusPane?.();
      }}
    >
      {/* Formula Bar */}
      {showFormulaBar && (
        <SheetFormulaBar
          activeCell={activeCell}
          selection={selection}
          activeSheetName={activeSheet.name}
          namedRanges={workbook.namedRanges}
          rawCellValue={rawCellValue}
          isEditing={isEditing}
          editSource={editSource}
          draft={draft}
          caretPos={caretPos}
          onStartBarEdit={startBarEdit}
          onDraftChange={handleDraftChange}
          onCaretChange={setCaretPos}
          onCommitEdit={commitEdit}
          onCancelEdit={cancelEdit}
          onNavigateRange={handleNavigateRange}
          inputRefExternal={formulaBarInputRef}
        />
      )}

      {/* Workbook Info Strip */}
      <div className="flex shrink-0 items-center justify-between gap-2 border-b border-[#C6E1CF] bg-[#F2F9F4] px-3 py-1 text-[11px] text-[#185A36]">
        <div className="flex min-w-0 items-center gap-2">
          <FileSpreadsheet className="h-3.5 w-3.5 shrink-0 text-[#217346]" />
          <span className="truncate font-semibold">{workbook.metadata.fileName}</span>
          <span className="rounded bg-[#217346]/10 px-1.5 py-0.5 text-[10px] font-semibold uppercase">
            {workbook.metadata.sourceFormat}
          </span>
          {workbook.metadata.hasMacros && (
            <span className="rounded bg-[#FEF3C7] px-1.5 py-0.5 text-[10px] font-semibold text-[#92400E]">
              Macros preserved (no VBA exec)
            </span>
          )}
          {workbook.metadata.legacyUpgradeRequired && (
            <span className="inline-flex items-center gap-1 rounded bg-[#FEF3C7] px-1.5 py-0.5 text-[10px] font-semibold text-[#92400E]">
              <AlertTriangle className="h-3 w-3" />
              Legacy .xls — Save upgrades to .xlsx
            </span>
          )}
          {formatPainterStyle && (
            <button
              type="button"
              onClick={cancelFormatPainter}
              className="rounded bg-[#217346] px-1.5 py-0.5 text-[10px] font-semibold text-white hover:bg-[#185A36]"
            >
              Format Painter Active (Esc to cancel)
            </button>
          )}
        </div>
        <div className="flex shrink-0 items-center gap-2 text-[10.5px] text-[#217346]/90">
          <span>
            {session.formulaCount} formula{session.formulaCount === 1 ? '' : 's'}
          </span>
          {session.circularRefs.length > 0 && (
            <span className="inline-flex items-center gap-1 rounded bg-[#FDE7E9] px-1.5 py-0.5 text-[10px] font-semibold text-[#A4262C]">
              <AlertTriangle className="h-3 w-3" />
              Circular ref: {session.circularRefs.slice(0, 3).join(', ')}
              {session.circularRefs.length > 3
                ? ` (+${session.circularRefs.length - 3})`
                : ''}
            </span>
          )}
        </div>
      </div>

      {/* Virtualized Spreadsheet Grid */}
      <SheetGrid
        workbookId={session.id}
        workbook={workbook}
        worksheet={activeSheet}
        activeCell={activeCell}
        selection={selection}
        clipboard={clipboard}
        showGridlines={showGridlines}
        showHeadings={showHeadings}
        showFormulas={showFormulas}
        formatPainterActive={Boolean(formatPainterStyle)}
        formulaAudit={formulaAudit}
        zoom={zoom}
        isEditing={isEditing}
        editSource={editSource}
        draft={draft}
        caretPos={caretPos}
        onSelect={(active, range) => setSelection(active, range)}
        onStartCellEdit={startCellEdit}
        onDraftChange={handleDraftChange}
        onCaretChange={setCaretPos}
        onCommitEdit={commitEdit}
        onCancelEdit={cancelEdit}
        onInsertOrReplaceFormulaRef={handleInsertOrReplaceFormulaRef}
        onFinalizeFormulaRefDrag={handleFinalizeFormulaRefDrag}
        onClearRange={(range) => clearCellRange(range, activeSheet.id)}
        onFillRange={(src, target) => fillRangeFromSource(src, target, activeSheet.id)}
        onCopy={copySelection}
        onPaste={pasteClipboard}
        onClearClipboard={clearClipboard}
        onSetColWidth={(cols, widthUnits) => setColWidth(cols, widthUnits, activeSheet.id)}
        onSetRowHeight={(rows, heightPt) => setRowHeight(rows, heightPt, activeSheet.id)}
        onAutoFitColumns={(cols) => autoFitColumns(cols, activeSheet.id)}
        onAutoFitRows={(rows) => autoFitRows(rows, activeSheet.id)}
        onUndo={undo}
        onRedo={redo}
        onApplyFormatPainter={applyFormatPainter}
        onCancelFormatPainter={cancelFormatPainter}
        onCellContextMenu={(e, row, col) =>
          setContextMenu({ kind: 'cell', x: e.clientX, y: e.clientY, row, col })
        }
        onRowHeaderContextMenu={(e, row) =>
          setContextMenu({ kind: 'row', x: e.clientX, y: e.clientY, row, col: 0 })
        }
        onColHeaderContextMenu={(e, col) =>
          setContextMenu({ kind: 'col', x: e.clientX, y: e.clientY, row: 0, col })
        }
        onToggleBold={toggleBold}
        onToggleItalic={toggleItalic}
        onToggleUnderline={toggleUnderline}
        onOpenFindReplace={(mode) => setShowFindReplace(true, mode)}
        onAutoSum={() => autoSumSelection()}
        onToggleShowFormulas={() => toggleSheetViewOption('showFormulas')}
        onSortAutoFilter={(col, dir) => {
          if (activeSheet.autoFilter) {
            setSelection(activeCell, activeSheet.autoFilter.range);
          }
          sortSelection(dir, { hasHeader: true, col });
        }}
        onSetAutoFilterColumn={setAutoFilterColumn}
        onGetAutoFilterColumnValues={getAutoFilterColumnValues}
        scrollHandleRef={gridHandleRef}
        drawingToolMode={drawingToolMode}
        selectedDrawingId={selectedDrawingId}
        onSelectDrawing={selectDrawing}
        onAddDrawingShape={(shape) => addDrawingShape(shape, activeSheet.id)}
        onUpdateDrawingShape={(id, updater, label) =>
          updateDrawingShape(id, updater, label, activeSheet.id)
        }
        onDeleteDrawingShape={(id) => deleteDrawingShape(id, activeSheet.id)}
        onCancelDrawingMode={() => setDrawingToolMode('select')}
        onDrawingContextMenu={(e, shapeId) =>
          setContextMenu({ kind: 'drawing', x: e.clientX, y: e.clientY, row: 0, col: 0, shapeId })
        }
        isFocusedPane={isFocusedPane}
        onFocusPane={onFocusPane}
        fitUsedRequest={fitUsedRequest}
        onZoomChange={(nextZoom) => {
          if (!isFocusedPane) onFocusPane?.();
          setZoom(nextZoom);
        }}
      />

      {/* Bottom Worksheet Tabs */}
      <SheetTabs
        sheets={workbook.sheets}
        activeSheetId={activeSheet.id}
        disabledSheetId={disabledSheetId}
        onSelectSheet={(sheetId) => {
          if (sheetId === disabledSheetId) return;
          if (onSelectSheetOverride) {
            onSelectSheetOverride(sheetId);
            return;
          }
          if (!isFocusedPane) onFocusPane?.();
          setActiveSheet(sheetId);
        }}
        onAddSheet={(templateId) => {
          if (!isFocusedPane) onFocusPane?.();
          const newId = addWorksheet(undefined, templateId);
          if (onSelectSheetOverride && newId) {
            onSelectSheetOverride(newId);
          }
        }}
        onRenameSheet={renameWorksheet}
        onDuplicateSheet={duplicateWorksheet}
        onDeleteSheet={deleteWorksheet}
        onReorderSheet={reorderWorksheet}
        onSetTabColor={setWorksheetTabColor}
      />

      {/* Floating Find & Replace Panel */}
      {isFocusedPane && <SheetFindReplacePanel />}

      {/* Portaled Right-Click Context Menu */}
      {contextMenu && (
        <SheetContextMenu
          x={contextMenu.x}
          y={contextMenu.y}
          items={contextMenuItems}
          onClose={() => setContextMenu(null)}
          testId={`sheet-${contextMenu.kind}-context-menu`}
        />
      )}

      {/* Context Menu Dialogs */}
      {noteDialogCell && (
        <SheetNoteDialog
          open
          cellRef={noteDialogCell}
          initialComment={noteCellData?.comment}
          onSave={(comment) =>
            setCellComment(noteDialogCell.row, noteDialogCell.col, comment, activeSheet.id)
          }
          onRemove={() =>
            setCellComment(noteDialogCell.row, noteDialogCell.col, undefined, activeSheet.id)
          }
          onClose={() => setNoteDialogCell(null)}
        />
      )}
      {linkDialogCell && (
        <SheetHyperlinkDialog
          open
          cellRef={linkDialogCell}
          initialUrl={linkCellData?.hyperlink}
          initialText={
            linkCellData && linkCellData.value !== null && linkCellData.value !== undefined
              ? String(linkCellData.value)
              : ''
          }
          onSave={(url, displayText) =>
            setCellHyperlink(
              linkDialogCell.row,
              linkDialogCell.col,
              url,
              displayText || undefined,
              activeSheet.id,
            )
          }
          onRemove={() =>
            setCellHyperlink(linkDialogCell.row, linkDialogCell.col, undefined, undefined, activeSheet.id)
          }
          onClose={() => setLinkDialogCell(null)}
        />
      )}
      {dimensionDialog && (
        <SheetDimensionDialog
          open
          axis={dimensionDialog.axis}
          indices={dimensionDialog.indices}
          initialValue={dimensionInitialValue}
          defaultValue={dimensionDefaultValue}
          onApply={(value) => {
            if (dimensionDialog.axis === 'row') {
              setRowHeight(dimensionDialog.indices, value, activeSheet.id);
            } else {
              setColWidth(dimensionDialog.indices, value, activeSheet.id);
            }
          }}
          onResetDefault={() => {
            if (dimensionDialog.axis === 'row') {
              setRowHeight(dimensionDialog.indices, undefined, activeSheet.id);
            } else {
              setColWidth(dimensionDialog.indices, undefined, activeSheet.id);
            }
          }}
          onClose={() => setDimensionDialog(null)}
        />
      )}

      {isFocusedPane && <SheetPrintPreviewDialog />}
    </div>
  );
}
