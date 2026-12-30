import {
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type CSSProperties,
  type KeyboardEvent as ReactKeyboardEvent,
  type MouseEvent as ReactMouseEvent,
  type PointerEvent as ReactPointerEvent,
} from 'react';
import { createPortal } from 'react-dom';
import { ArrowDownZA, ArrowUpAZ, ChevronDown, Filter, X } from 'lucide-react';
import {
  computeQuadrantBorderLayout,
  getEffectiveCellStyleId,
  type QuadrantBorderLayout,
} from '@/core/sheets/borderLayout';
import {
  cellKey,
  colToLetter,
  formatA1,
  isCellInRange,
  normalizeRange,
} from '@/core/sheets/cellAddress';
import type { SheetClipboardPayload } from '@/core/sheets/clipboard';
import { evaluateWorksheetConditionalFormatting } from '@/core/sheets/conditionalFormatting';
import {
  buildLineDrawingShapeFromPoints,
  computeQuadrantDrawingLayout,
  pxToDrawingCellPoint,
  resolveDrawingShapeCoords,
  type DrawingMarkerDef,
  type QuadrantDrawingLayout,
} from '@/core/sheets/drawingLayout';
import {
  computeAutoFillDownTarget,
  computeJumpTarget,
} from '@/core/sheets/fillSeries';
import {
  canInsertCellRefAtCursor,
  extractFormulaHighlights,
  filterFunctionCatalog,
  findActiveFunctionToken,
} from '@/core/sheets/formula/formulaEditing';
import type { SheetFunctionCatalogEntry } from '@/core/sheets/formula/functions';
import {
  buildAxisLayout,
  buildMergeLookup,
  COL_HEADER_HEIGHT_PX,
  colWidthUnitsToPx,
  computeFitUsedSheetLayout,
  computeVirtualDimensions,
  DEFAULT_COL_WIDTH_CHARS,
  DEFAULT_ROW_HEIGHT_PT,
  expandRangeForMerges,
  findIndexAtOffset,
  findVisibleRange,
  getColWidthPx,
  getMergeContainingCell,
  getRowHeightPx,
  MAX_COL_WIDTH_PX,
  MAX_ROW_HEIGHT_PX,
  MIN_COL_WIDTH_PX,
  MIN_ROW_HEIGHT_PX,
  pxToColWidthUnits,
  pxToRowHeightPt,
  resolveCellToMergeOrigin,
  ROW_HEADER_WIDTH_PX,
  rowHeightPtToPx,
  stepSelectionCell,
} from '@/core/sheets/gridGeometry';
import { formatCellValueWithStyle } from '@/core/sheets/numberFormat';
import { BLANK_FILTER_TOKEN } from '@/core/sheets/sortFilter';
import { DEFAULT_CELL_STYLE, getWorksheetUsedBounds } from '@/core/sheets/workbookFactory';
import type { FormulaAuditState } from '@/store/useSheetStore';
import type {
  SAutoFilterColumn,
  SCellRef,
  SCellStyle,
  SDrawingShape,
  SMergedRange,
  SRangeRef,
  SWorkbook,
  SWorksheet,
} from '@/types/sheets';

export interface SheetGridScrollHandle {
  scrollToCell: (row: number, col: number) => void;
  focusGrid: () => void;
}

export interface SheetGridProps {
  workbookId: string;
  workbook: SWorkbook;
  worksheet: SWorksheet;
  activeCell: SCellRef;
  selection: SRangeRef;
  clipboard: SheetClipboardPayload | null;
  showGridlines: boolean;
  showHeadings: boolean;
  showFormulas?: boolean;
  formatPainterActive?: boolean;
  formulaAudit?: FormulaAuditState | null;
  zoom: number;
  isEditing: boolean;
  editSource: 'cell' | 'bar';
  draft: string;
  caretPos: number;
  onSelect: (active: SCellRef, range?: SRangeRef) => void;
  onStartCellEdit: (initialDraft?: string, initialCaret?: number) => void;
  onDraftChange: (nextDraft: string, nextCaret: number) => void;
  onCaretChange: (nextCaret: number) => void;
  onCommitEdit: (moveDir?: 'down' | 'right' | 'up' | 'left' | 'none') => void;
  onCancelEdit: () => void;
  onInsertOrReplaceFormulaRef: (range: SRangeRef, isExtendingDrag: boolean) => void;
  onFinalizeFormulaRefDrag: () => void;
  onClearRange: (range: SRangeRef) => void;
  onFillRange: (sourceRange: SRangeRef, targetRange: SRangeRef) => void;
  onCopy: (cut?: boolean) => { tsv: string; html: string } | null;
  onPaste: (external?: { text?: string; html?: string }) => void;
  onClearClipboard: () => void;
  onSetColWidth: (cols: number[], widthUnits: number) => void;
  onSetRowHeight: (rows: number[], heightPt: number) => void;
  onAutoFitColumns: (cols: number[]) => void;
  onAutoFitRows: (rows: number[]) => void;
  onUndo: () => void;
  onRedo: () => void;
  onApplyFormatPainter?: (targetRange?: SRangeRef) => void;
  onCancelFormatPainter?: () => void;
  onCellContextMenu?: (e: ReactMouseEvent, row: number, col: number) => void;
  onRowHeaderContextMenu?: (e: ReactMouseEvent, row: number) => void;
  onColHeaderContextMenu?: (e: ReactMouseEvent, col: number) => void;
  onToggleBold?: () => void;
  onToggleItalic?: () => void;
  onToggleUnderline?: () => void;
  onOpenFindReplace?: (mode: 'find' | 'replace') => void;
  onAutoSum?: () => void;
  onToggleShowFormulas?: () => void;
  onSortAutoFilter?: (col: number, direction: 'asc' | 'desc') => void;
  onSetAutoFilterColumn?: (col: number, colFilter: SAutoFilterColumn | undefined) => void;
  onGetAutoFilterColumnValues?: (col: number) => string[];
  scrollHandleRef?: React.MutableRefObject<SheetGridScrollHandle | null>;
  drawingToolMode?: 'select' | 'drawLine';
  selectedDrawingId?: string | null;
  onSelectDrawing?: (id: string | null) => void;
  onAddDrawingShape?: (shape: SDrawingShape) => void;
  onUpdateDrawingShape?: (
    id: string,
    updater: (s: SDrawingShape) => SDrawingShape,
    label?: string,
  ) => void;
  onDeleteDrawingShape?: (id: string) => void;
  onCancelDrawingMode?: () => void;
  onDrawingContextMenu?: (e: ReactMouseEvent, shapeId: string) => void;
  isFocusedPane?: boolean;
  onFocusPane?: () => void;
  onZoomChange?: (zoom: number) => void;
  fitUsedRequest?: { nonce: number } | null;
}

const ROW_OVERSCAN = 6;
const COL_OVERSCAN = 4;
const SHEET_PASTEBOARD_PAD = 40;

function isSafeHyperlinkUrl(raw: string): boolean {
  return /^(https?:\/\/|mailto:)/i.test(raw.trim());
}

function buildCellStyleCss(style: SCellStyle | undefined, zoom: number): CSSProperties {
  if (!style) return {};
  const css: CSSProperties = {};
  if (style.font?.bold) css.fontWeight = 700;
  if (style.font?.italic) css.fontStyle = 'italic';
  const decorations: string[] = [];
  if (style.font?.underline) decorations.push('underline');
  if (style.font?.strike) decorations.push('line-through');
  if (decorations.length > 0) css.textDecoration = decorations.join(' ');
  if (style.font?.color) css.color = style.font.color;
  if (style.font?.family) css.fontFamily = style.font.family;
  if (style.font?.size) css.fontSize = `${Math.round(style.font.size * 1.15 * zoom)}px`;

  if (style.fill?.pattern !== 'none' && style.fill?.color) {
    css.backgroundColor = style.fill.color;
  }
  if (style.alignment?.horizontal) {
    css.textAlign = style.alignment.horizontal;
  }
  if (style.alignment?.wrapText) {
    css.whiteSpace = 'pre-wrap';
    css.wordBreak = 'break-word';
  }
  if (style.alignment?.vertical === 'top') css.alignItems = 'flex-start';
  else if (style.alignment?.vertical === 'middle') css.alignItems = 'center';
  else if (style.alignment?.vertical === 'bottom') css.alignItems = 'flex-end';

  return css;
}

interface ResizeDragState {
  axis: 'col' | 'row';
  index: number;
  startClient: number;
  startSizePx: number;
  currentSizePx: number;
  guideOffsetPx: number;
  tooltipX: number;
  tooltipY: number;
  targetIndices: number[];
}

export function SheetGrid({
  workbookId,
  workbook,
  worksheet,
  activeCell,
  selection,
  clipboard,
  showGridlines,
  showHeadings,
  showFormulas = false,
  formatPainterActive = false,
  formulaAudit = null,
  zoom,
  isEditing,
  editSource,
  draft,
  caretPos,
  onSelect,
  onStartCellEdit,
  onDraftChange,
  onCaretChange,
  onCommitEdit,
  onCancelEdit,
  onInsertOrReplaceFormulaRef,
  onFinalizeFormulaRefDrag,
  onClearRange,
  onFillRange,
  onCopy,
  onPaste,
  onClearClipboard,
  onSetColWidth,
  onSetRowHeight,
  onAutoFitColumns,
  onAutoFitRows,
  onUndo,
  onRedo,
  onApplyFormatPainter,
  onCancelFormatPainter,
  onCellContextMenu,
  onRowHeaderContextMenu,
  onColHeaderContextMenu,
  onToggleBold,
  onToggleItalic,
  onToggleUnderline,
  onOpenFindReplace,
  onAutoSum,
  onToggleShowFormulas,
  onSortAutoFilter,
  onSetAutoFilterColumn,
  onGetAutoFilterColumnValues,
  scrollHandleRef,
  drawingToolMode = 'select',
  selectedDrawingId = null,
  onSelectDrawing,
  onAddDrawingShape,
  onUpdateDrawingShape,
  onDeleteDrawingShape,
  onCancelDrawingMode,
  onDrawingContextMenu,
  isFocusedPane = true,
  onFocusPane,
  onZoomChange,
  fitUsedRequest = null,
}: SheetGridProps) {
  const containerRef = useRef<HTMLDivElement | null>(null);
  const cellEditorRef = useRef<HTMLTextAreaElement | null>(null);
  const rafRef = useRef<number | null>(null);

  const [viewport, setViewport] = useState({
    scrollTop: 0,
    scrollLeft: 0,
    width: 1000,
    height: 600,
  });
  const [resizeDrag, setResizeDrag] = useState<ResizeDragState | null>(null);
  const [fillPreview, setFillPreview] = useState<SRangeRef | null>(null);
  const [isPanning, setIsPanning] = useState(false);
  const [cellAcIdx, setCellAcIdx] = useState(0);
  const [cellAcDismissedFor, setCellAcDismissedFor] = useState<string | null>(null);
  const [filterPopover, setFilterPopover] = useState<{
    col: number;
    left: number;
    top: number;
    search: string;
    selected: Set<string>;
    values: string[];
  } | null>(null);
  const filterPopoverRef = useRef<HTMLDivElement | null>(null);

  // Close AutoFilter popover on outside click or Escape
  useEffect(() => {
    if (!filterPopover) return;
    const onDocDown = (e: MouseEvent) => {
      if (filterPopoverRef.current && !filterPopoverRef.current.contains(e.target as Node)) {
        setFilterPopover(null);
      }
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setFilterPopover(null);
    };
    document.addEventListener('mousedown', onDocDown);
    document.addEventListener('keydown', onKey);
    return () => {
      document.removeEventListener('mousedown', onDocDown);
      document.removeEventListener('keydown', onKey);
    };
  }, [filterPopover]);

  useEffect(() => {
    setFilterPopover(null);
    shiftFocusRef.current = null;
  }, [workbookId, worksheet.id]);

  // Pointer drag state held in refs for smooth updates without stale closures
  const selectingRef = useRef<{
    mode: 'cells' | 'rows' | 'cols' | 'formulaRef';
    anchorRow: number;
    anchorCol: number;
  } | null>(null);
  const shiftFocusRef = useRef<SCellRef | null>(null);
  useEffect(() => {
    shiftFocusRef.current = null;
  }, [activeCell.row, activeCell.col]);
  const fillDragRef = useRef<{ source: SRangeRef } | null>(null);
  const panDragRef = useRef<{
    startClientX: number;
    startClientY: number;
    startScrollLeft: number;
    startScrollTop: number;
  } | null>(null);
  const zoomAnchorRef = useRef<{
    row: number;
    rowFrac: number;
    col: number;
    colFrac: number;
    relX: number;
    relY: number;
    inScrollX: boolean;
    inScrollY: boolean;
  } | null>(null);
  const pendingFitScrollRef = useRef<{ left: number; top: number } | null>(null);
  const lastAppliedFitNonceRef = useRef<number | null>(fitUsedRequest?.nonce ?? null);
  const latestZoomRef = useRef(zoom);
  latestZoomRef.current = zoom;
  const isFocusedPaneRef = useRef(isFocusedPane);
  isFocusedPaneRef.current = isFocusedPane;
  const onFocusPaneRef = useRef(onFocusPane);
  onFocusPaneRef.current = onFocusPane;
  const onZoomChangeRef = useRef(onZoomChange);
  onZoomChangeRef.current = onZoomChange;
  const [drawLineDraft, setDrawLineDraft] = useState<{
    sx: number;
    sy: number;
    ex: number;
    ey: number;
  } | null>(null);
  const [drawingEditDrag, setDrawingEditDrag] = useState<{
    shapeId: string;
    mode: 'start' | 'end' | 'body';
    initSx: number;
    initSy: number;
    initEx: number;
    initEy: number;
    startPointerX: number;
    startPointerY: number;
    currSx: number;
    currSy: number;
    currEx: number;
    currEy: number;
    isLine: boolean;
  } | null>(null);
  const formatPainterActiveRef = useRef(formatPainterActive);
  formatPainterActiveRef.current = formatPainterActive;
  const applyFormatPainterRef = useRef(onApplyFormatPainter);
  applyFormatPainterRef.current = onApplyFormatPainter;

  const conditionalEffects = useMemo(
    () => evaluateWorksheetConditionalFormatting(worksheet, workbook),
    [worksheet, workbook],
  );

  const auditHighlightMap = useMemo(() => {
    const map = new Map<string, 'precedent' | 'dependent'>();
    if (!formulaAudit) return map;
    for (const p of formulaAudit.precedents) {
      if (p.sheetId === worksheet.id) {
        const range = p.range ?? { startRow: p.row, startCol: p.col, endRow: p.row, endCol: p.col };
        for (let r = range.startRow; r <= range.endRow; r += 1) {
          for (let c = range.startCol; c <= range.endCol; c += 1) {
            map.set(cellKey(r, c), 'precedent');
          }
        }
      }
    }
    for (const d of formulaAudit.dependents) {
      if (d.sheetId === worksheet.id) {
        const range = d.range ?? { startRow: d.row, startCol: d.col, endRow: d.row, endCol: d.col };
        for (let r = range.startRow; r <= range.endRow; r += 1) {
          for (let c = range.startCol; c <= range.endCol; c += 1) {
            map.set(cellKey(r, c), 'dependent');
          }
        }
      }
    }
    return map;
  }, [formulaAudit, worksheet.id]);

  const { rowCount, colCount } = useMemo(
    () => computeVirtualDimensions(worksheet),
    [worksheet],
  );

  const rowLayout = useMemo(
    () => buildAxisLayout(rowCount, (r) => getRowHeightPx(worksheet, r, zoom)),
    [rowCount, worksheet, zoom],
  );
  const colLayout = useMemo(
    () => buildAxisLayout(colCount, (c) => getColWidthPx(worksheet, c, zoom)),
    [colCount, worksheet, zoom],
  );

  const mergeLookup = useMemo(() => buildMergeLookup(worksheet.merges), [worksheet.merges]);

  const colHeaderH = showHeadings ? Math.max(20, Math.round(COL_HEADER_HEIGHT_PX * zoom)) : 0;
  const rowHeaderW = showHeadings ? Math.max(32, Math.round(ROW_HEADER_WIDTH_PX * zoom)) : 0;

  const frozenRows = Math.min(Math.max(0, worksheet.frozenRows), Math.max(0, rowCount - 1));
  const frozenCols = Math.min(Math.max(0, worksheet.frozenCols), Math.max(0, colCount - 1));
  const frozenH = rowLayout.offsets[frozenRows] ?? 0;
  const frozenW = colLayout.offsets[frozenCols] ?? 0;

  const totalW = rowHeaderW + colLayout.totalSize;
  const totalH = colHeaderH + rowLayout.totalSize;
  const topBandH = colHeaderH + frozenH;
  const leftBandW = rowHeaderW + frozenW;

  const normSelection = useMemo(() => normalizeRange(selection), [selection]);

  const layoutMetricsRef = useRef({
    rowLayout,
    colLayout,
    rowHeaderW,
    colHeaderH,
    leftBandW,
    topBandH,
    frozenRows,
    frozenCols,
  });
  layoutMetricsRef.current = {
    rowLayout,
    colLayout,
    rowHeaderW,
    colHeaderH,
    leftBandW,
    topBandH,
    frozenRows,
    frozenCols,
  };

  // Reset scroll offset on sheet switch
  useEffect(() => {
    zoomAnchorRef.current = null;
    pendingFitScrollRef.current = null;
    const el = containerRef.current;
    if (el) {
      el.scrollTop = 0;
      el.scrollLeft = 0;
      setViewport((v) => ({ ...v, scrollTop: 0, scrollLeft: 0 }));
    }
  }, [workbookId, worksheet.id]);

  // Restore scroll position after zoom-to-cursor or fit/center layout commit
  useLayoutEffect(() => {
    const el = containerRef.current;
    if (!el) return;

    if (pendingFitScrollRef.current) {
      const target = pendingFitScrollRef.current;
      pendingFitScrollRef.current = null;
      el.scrollLeft = target.left;
      el.scrollTop = target.top;
      setViewport((prev) => ({
        ...prev,
        scrollLeft: el.scrollLeft,
        scrollTop: el.scrollTop,
        width: el.clientWidth || prev.width,
        height: el.clientHeight || prev.height,
      }));
      return;
    }

    if (zoomAnchorRef.current) {
      const anchor = zoomAnchorRef.current;
      zoomAnchorRef.current = null;
      const c = Math.min(Math.max(0, colLayout.count - 1), Math.max(0, anchor.col));
      const r = Math.min(Math.max(0, rowLayout.count - 1), Math.max(0, anchor.row));
      const newContentX =
        colLayout.offsets[c] + anchor.colFrac * (colLayout.offsets[c + 1] - colLayout.offsets[c]);
      const newContentY =
        rowLayout.offsets[r] + anchor.rowFrac * (rowLayout.offsets[r + 1] - rowLayout.offsets[r]);
      const targetRelX = anchor.inScrollX ? anchor.relX : leftBandW;
      const targetRelY = anchor.inScrollY ? anchor.relY : topBandH;
      el.scrollLeft = Math.max(0, Math.round(rowHeaderW + newContentX - targetRelX));
      el.scrollTop = Math.max(0, Math.round(colHeaderH + newContentY - targetRelY));
      setViewport((prev) => ({
        ...prev,
        scrollLeft: el.scrollLeft,
        scrollTop: el.scrollTop,
        width: el.clientWidth || prev.width,
        height: el.clientHeight || prev.height,
      }));
    }
  }, [zoom, rowLayout, colLayout, rowHeaderW, colHeaderH, leftBandW, topBandH]);

  // Ctrl/Cmd + Scroll Wheel zoom-to-cursor (non-passive to suppress browser zoom)
  useEffect(() => {
    const el = containerRef.current;
    if (!el) return;
    const onWheel = (e: WheelEvent) => {
      if (!(e.ctrlKey || e.metaKey)) return;
      e.preventDefault();
      if (e.deltaY === 0 || !onZoomChangeRef.current) return;

      const currentZoom = latestZoomRef.current;
      const factor = e.deltaY < 0 ? 1.12 : 1 / 1.12;
      const nextZoom = Math.max(0.25, Math.min(4, Math.round(currentZoom * factor * 100) / 100));

      if (!isFocusedPaneRef.current) {
        onFocusPaneRef.current?.();
      }
      if (nextZoom === currentZoom) return;

      pendingFitScrollRef.current = null;
      if (!zoomAnchorRef.current) {
        const metrics = layoutMetricsRef.current;
        const rect = el.getBoundingClientRect();
        const relX = e.clientX - rect.left;
        const relY = e.clientY - rect.top;
        const inScrollX = relX > metrics.leftBandW;
        const inScrollY = relY > metrics.topBandH;
        const effectiveRelX = inScrollX ? relX : metrics.leftBandW;
        const effectiveRelY = inScrollY ? relY : metrics.topBandH;
        const contentX = effectiveRelX - metrics.rowHeaderW + el.scrollLeft;
        const contentY = effectiveRelY - metrics.colHeaderH + el.scrollTop;
        const col = findIndexAtOffset(metrics.colLayout, contentX, metrics.frozenCols);
        const colSpan = Math.max(1, metrics.colLayout.offsets[col + 1] - metrics.colLayout.offsets[col]);
        const colFrac = Math.max(0, Math.min(1, (contentX - metrics.colLayout.offsets[col]) / colSpan));
        const row = findIndexAtOffset(metrics.rowLayout, contentY, metrics.frozenRows);
        const rowSpan = Math.max(1, metrics.rowLayout.offsets[row + 1] - metrics.rowLayout.offsets[row]);
        const rowFrac = Math.max(0, Math.min(1, (contentY - metrics.rowLayout.offsets[row]) / rowSpan));
        zoomAnchorRef.current = {
          row,
          rowFrac,
          col,
          colFrac,
          relX,
          relY,
          inScrollX,
          inScrollY,
        };
      }

      latestZoomRef.current = nextZoom;
      onZoomChangeRef.current(nextZoom);
    };
    el.addEventListener('wheel', onWheel, { passive: false });
    return () => el.removeEventListener('wheel', onWheel);
  }, []);

  // Fit & Center Used Sheet request (scoped to focused pane)
  useEffect(() => {
    if (!fitUsedRequest) return;
    if (lastAppliedFitNonceRef.current === fitUsedRequest.nonce) return;
    lastAppliedFitNonceRef.current = fitUsedRequest.nonce;
    if (!isFocusedPane) return;

    const el = containerRef.current;
    if (!el) return;

    const result = computeFitUsedSheetLayout({
      worksheet,
      viewportWidth: el.clientWidth || viewport.width || 1000,
      viewportHeight: el.clientHeight || viewport.height || 600,
      showHeadings,
    });
    zoomAnchorRef.current = null;

    if (result.zoom !== zoom && onZoomChangeRef.current) {
      pendingFitScrollRef.current = { left: result.scrollLeft, top: result.scrollTop };
      latestZoomRef.current = result.zoom;
      onZoomChangeRef.current(result.zoom);
    } else {
      pendingFitScrollRef.current = null;
      el.scrollLeft = result.scrollLeft;
      el.scrollTop = result.scrollTop;
      setViewport((prev) => ({
        ...prev,
        scrollLeft: el.scrollLeft,
        scrollTop: el.scrollTop,
        width: el.clientWidth || prev.width,
        height: el.clientHeight || prev.height,
      }));
    }
  }, [fitUsedRequest, isFocusedPane, worksheet, showHeadings, zoom, viewport.width, viewport.height]);

  // Observe container size
  useLayoutEffect(() => {
    const el = containerRef.current;
    if (!el) return;
    const updateSize = () => {
      setViewport((prev) => ({
        ...prev,
        width: el.clientWidth || 1000,
        height: el.clientHeight || 600,
        scrollTop: el.scrollTop,
        scrollLeft: el.scrollLeft,
      }));
    };
    updateSize();
    const ro = new ResizeObserver(updateSize);
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  const handleScroll = useCallback(() => {
    if (rafRef.current !== null) return;
    rafRef.current = window.requestAnimationFrame(() => {
      rafRef.current = null;
      const el = containerRef.current;
      if (!el) return;
      setViewport((prev) => {
        if (
          prev.scrollTop === el.scrollTop &&
          prev.scrollLeft === el.scrollLeft &&
          prev.width === el.clientWidth &&
          prev.height === el.clientHeight
        ) {
          return prev;
        }
        return {
          scrollTop: el.scrollTop,
          scrollLeft: el.scrollLeft,
          width: el.clientWidth,
          height: el.clientHeight,
        };
      });
    });
  }, []);

  useEffect(
    () => () => {
      if (rafRef.current !== null) window.cancelAnimationFrame(rafRef.current);
    },
    [],
  );

  const visRows = useMemo(
    () =>
      findVisibleRange(
        rowLayout,
        viewport.scrollTop,
        Math.max(0, viewport.height - topBandH),
        frozenRows,
        ROW_OVERSCAN,
      ),
    [rowLayout, viewport.scrollTop, viewport.height, topBandH, frozenRows],
  );

  const visCols = useMemo(
    () =>
      findVisibleRange(
        colLayout,
        viewport.scrollLeft,
        Math.max(0, viewport.width - leftBandW),
        frozenCols,
        COL_OVERSCAN,
      ),
    [colLayout, viewport.scrollLeft, viewport.width, leftBandW, frozenCols],
  );

  const mainBorderLayout = useMemo(
    () =>
      computeQuadrantBorderLayout({
        worksheet,
        styles: workbook.styles,
        rowOffsets: rowLayout.offsets,
        colOffsets: colLayout.offsets,
        rowCount,
        colCount,
        startRow: visRows.start,
        endRow: visRows.end,
        startCol: visCols.start,
        endCol: visCols.end,
        zoom,
        mergeLookup,
        minRow: frozenRows,
        minCol: frozenCols,
      }),
    [worksheet, workbook.styles, rowLayout.offsets, colLayout.offsets, rowCount, colCount, visRows.start, visRows.end, visCols.start, visCols.end, zoom, mergeLookup, frozenRows, frozenCols],
  );

  const topBorderLayout = useMemo(
    () =>
      frozenRows > 0
        ? computeQuadrantBorderLayout({
            worksheet,
            styles: workbook.styles,
            rowOffsets: rowLayout.offsets,
            colOffsets: colLayout.offsets,
            rowCount,
            colCount,
            startRow: 0,
            endRow: frozenRows - 1,
            startCol: visCols.start,
            endCol: visCols.end,
            zoom,
            mergeLookup,
            minCol: frozenCols,
            clampEndRow: true,
          })
        : null,
    [worksheet, workbook.styles, rowLayout.offsets, colLayout.offsets, rowCount, colCount, frozenRows, frozenCols, visCols.start, visCols.end, zoom, mergeLookup],
  );

  const topLeftBorderLayout = useMemo(
    () =>
      frozenRows > 0 && frozenCols > 0
        ? computeQuadrantBorderLayout({
            worksheet,
            styles: workbook.styles,
            rowOffsets: rowLayout.offsets,
            colOffsets: colLayout.offsets,
            rowCount,
            colCount,
            startRow: 0,
            endRow: frozenRows - 1,
            startCol: 0,
            endCol: frozenCols - 1,
            zoom,
            mergeLookup,
            clampEndRow: true,
            clampEndCol: true,
          })
        : null,
    [worksheet, workbook.styles, rowLayout.offsets, colLayout.offsets, rowCount, colCount, frozenRows, frozenCols, zoom, mergeLookup],
  );

  const leftBorderLayout = useMemo(
    () =>
      frozenCols > 0
        ? computeQuadrantBorderLayout({
            worksheet,
            styles: workbook.styles,
            rowOffsets: rowLayout.offsets,
            colOffsets: colLayout.offsets,
            rowCount,
            colCount,
            startRow: visRows.start,
            endRow: visRows.end,
            startCol: 0,
            endCol: frozenCols - 1,
            zoom,
            mergeLookup,
            minRow: frozenRows,
            clampEndCol: true,
          })
        : null,
    [worksheet, workbook.styles, rowLayout.offsets, colLayout.offsets, rowCount, colCount, visRows.start, visRows.end, frozenRows, frozenCols, zoom, mergeLookup],
  );

  const defaultRowHeightPx = useMemo(
    () => rowHeightPtToPx(worksheet.defaultRowHeight ?? DEFAULT_ROW_HEIGHT_PT, 1),
    [worksheet.defaultRowHeight],
  );
  const defaultColWidthPx = useMemo(
    () => colWidthUnitsToPx(worksheet.defaultColWidth ?? DEFAULT_COL_WIDTH_CHARS, 1),
    [worksheet.defaultColWidth],
  );

  const mainDrawingLayout = useMemo(
    () =>
      worksheet.drawings?.length
        ? computeQuadrantDrawingLayout({
            worksheet,
            rowOffsets: rowLayout.offsets,
            colOffsets: colLayout.offsets,
            rowCount,
            colCount,
            defaultRowHeightPx,
            defaultColWidthPx,
            startRow: visRows.start,
            endRow: visRows.end,
            startCol: visCols.start,
            endCol: visCols.end,
            zoom,
            quadrantId: 'main',
          })
        : null,
    [worksheet, rowLayout.offsets, colLayout.offsets, rowCount, colCount, defaultRowHeightPx, defaultColWidthPx, visRows.start, visRows.end, visCols.start, visCols.end, zoom],
  );

  const topDrawingLayout = useMemo(
    () =>
      frozenRows > 0 && worksheet.drawings?.length
        ? computeQuadrantDrawingLayout({
            worksheet,
            rowOffsets: rowLayout.offsets,
            colOffsets: colLayout.offsets,
            rowCount,
            colCount,
            defaultRowHeightPx,
            defaultColWidthPx,
            startRow: 0,
            endRow: frozenRows - 1,
            startCol: visCols.start,
            endCol: visCols.end,
            zoom,
            quadrantId: 'top',
          })
        : null,
    [worksheet, rowLayout.offsets, colLayout.offsets, rowCount, colCount, defaultRowHeightPx, defaultColWidthPx, frozenRows, visCols.start, visCols.end, zoom],
  );

  const topLeftDrawingLayout = useMemo(
    () =>
      frozenRows > 0 && frozenCols > 0 && worksheet.drawings?.length
        ? computeQuadrantDrawingLayout({
            worksheet,
            rowOffsets: rowLayout.offsets,
            colOffsets: colLayout.offsets,
            rowCount,
            colCount,
            defaultRowHeightPx,
            defaultColWidthPx,
            startRow: 0,
            endRow: frozenRows - 1,
            startCol: 0,
            endCol: frozenCols - 1,
            zoom,
            quadrantId: 'topLeft',
          })
        : null,
    [worksheet, rowLayout.offsets, colLayout.offsets, rowCount, colCount, defaultRowHeightPx, defaultColWidthPx, frozenRows, frozenCols, zoom],
  );

  const leftDrawingLayout = useMemo(
    () =>
      frozenCols > 0 && worksheet.drawings?.length
        ? computeQuadrantDrawingLayout({
            worksheet,
            rowOffsets: rowLayout.offsets,
            colOffsets: colLayout.offsets,
            rowCount,
            colCount,
            defaultRowHeightPx,
            defaultColWidthPx,
            startRow: visRows.start,
            endRow: visRows.end,
            startCol: 0,
            endCol: frozenCols - 1,
            zoom,
            quadrantId: 'left',
          })
        : null,
    [worksheet, rowLayout.offsets, colLayout.offsets, rowCount, colCount, defaultRowHeightPx, defaultColWidthPx, visRows.start, visRows.end, frozenCols, zoom],
  );

  const scrollToCell = useCallback(
    (row: number, col: number) => {
      const el = containerRef.current;
      if (!el) return;
      let nextTop = el.scrollTop;
      let nextLeft = el.scrollLeft;

      if (row >= frozenRows) {
        const cellTop = rowLayout.offsets[row] - frozenH;
        const cellBottom = rowLayout.offsets[row + 1] - frozenH;
        const visH = Math.max(0, el.clientHeight - topBandH);
        if (cellTop < nextTop) nextTop = cellTop;
        else if (cellBottom > nextTop + visH) nextTop = Math.max(0, cellBottom - visH);
      }

      if (col >= frozenCols) {
        const cellLeft = colLayout.offsets[col] - frozenW;
        const cellRight = colLayout.offsets[col + 1] - frozenW;
        const visW = Math.max(0, el.clientWidth - leftBandW);
        if (cellLeft < nextLeft) nextLeft = cellLeft;
        else if (cellRight > nextLeft + visW) nextLeft = Math.max(0, cellRight - visW);
      }

      if (nextTop !== el.scrollTop || nextLeft !== el.scrollLeft) {
        el.scrollTop = nextTop;
        el.scrollLeft = nextLeft;
        handleScroll();
      }
    },
    [frozenRows, frozenCols, frozenH, frozenW, topBandH, leftBandW, rowLayout, colLayout, handleScroll],
  );

  const focusGrid = useCallback(() => {
    containerRef.current?.focus({ preventScroll: true });
  }, []);

  useEffect(() => {
    if (scrollHandleRef) {
      scrollHandleRef.current = { scrollToCell, focusGrid };
    }
    return () => {
      if (scrollHandleRef) scrollHandleRef.current = null;
    };
  }, [scrollHandleRef, scrollToCell, focusGrid]);

  // Focus inline cell editor when editing starts in cell mode
  useEffect(() => {
    if (isEditing && editSource === 'cell') {
      requestAnimationFrame(() => {
        const el = cellEditorRef.current;
        if (el) {
          el.focus();
          const len = el.value.length;
          el.setSelectionRange(len, len);
        }
      });
    }
  }, [isEditing, editSource, activeCell.row, activeCell.col]);

  const formulaHighlights = useMemo(
    () =>
      isEditing && draft.startsWith('=')
        ? extractFormulaHighlights(draft, worksheet.name).filter((h) => h.isCurrentSheet)
        : [],
    [isEditing, draft, worksheet.name],
  );

  const showCellAutocomplete = isEditing && editSource === 'cell';
  const cellFnToken = useMemo(
    () => (showCellAutocomplete ? findActiveFunctionToken(draft, caretPos) : null),
    [showCellAutocomplete, draft, caretPos],
  );
  const cellAcMatches = useMemo(() => {
    if (!cellFnToken) return [];
    if (cellAcDismissedFor === `${cellFnToken.start}:${cellFnToken.prefix}`) return [];
    return filterFunctionCatalog(cellFnToken.prefix, 8);
  }, [cellFnToken, cellAcDismissedFor]);

  const [cellAcPos, setCellAcPos] = useState<{ top: number; left: number } | null>(null);

  useLayoutEffect(() => {
    if (!isEditing || editSource !== 'cell' || cellAcMatches.length === 0) {
      setCellAcPos(null);
      return;
    }
    const updatePos = () => {
      const rect = cellEditorRef.current?.getBoundingClientRect();
      if (!rect) return;
      const flipAbove = rect.bottom + 190 > window.innerHeight;
      setCellAcPos({
        top: flipAbove ? Math.max(8, rect.top - 188) : rect.bottom + 2,
        left: Math.max(8, Math.min(rect.left, window.innerWidth - 288)),
      });
    };
    updatePos();
    window.addEventListener('resize', updatePos);
    window.addEventListener('scroll', updatePos, true);
    return () => {
      window.removeEventListener('resize', updatePos);
      window.removeEventListener('scroll', updatePos, true);
    };
  }, [isEditing, editSource, cellAcMatches.length, viewport, draft]);

  useEffect(() => {
    setCellAcIdx(0);
  }, [cellFnToken?.prefix, cellFnToken?.start]);

  const acceptCellAutocomplete = (entry: SheetFunctionCatalogEntry) => {
    if (!cellFnToken) return;
    const before = draft.slice(0, cellFnToken.start);
    const after = draft.slice(cellFnToken.end);
    const inserted = `${entry.name}(`;
    const nextDraft = `${before}${inserted}${after}`;
    const nextCaret = before.length + inserted.length;
    setCellAcDismissedFor(null);
    onDraftChange(nextDraft, nextCaret);
    requestAnimationFrame(() => {
      const el = cellEditorRef.current;
      if (el) {
        el.focus();
        el.setSelectionRange(nextCaret, nextCaret);
      }
    });
  };

  const getCellRect = (r1: number, c1: number, r2: number, c2: number) => {
    const startR = Math.max(0, Math.min(rowCount - 1, r1));
    const endR = Math.max(startR, Math.min(rowCount - 1, r2));
    const startC = Math.max(0, Math.min(colCount - 1, c1));
    const endC = Math.max(startC, Math.min(colCount - 1, c2));
    const x = colLayout.offsets[startC];
    const y = rowLayout.offsets[startR];
    const w = colLayout.offsets[endC + 1] - x;
    const h = rowLayout.offsets[endR + 1] - y;
    return { x, y, w, h };
  };

  const getCellFromPointer = useCallback(
    (clientX: number, clientY: number): SCellRef | null => {
      const el = containerRef.current;
      if (!el) return null;
      const rect = el.getBoundingClientRect();
      const relX = clientX - rect.left;
      const relY = clientY - rect.top;

      let targetCol = 0;
      if (relX < rowHeaderW) {
        targetCol = 0;
      } else if (relX < leftBandW && frozenCols > 0) {
        const localX = relX - rowHeaderW;
        targetCol = 0;
        for (let c = 0; c < frozenCols; c += 1) {
          if (localX >= colLayout.offsets[c] && localX < colLayout.offsets[c + 1]) {
            targetCol = c;
            break;
          }
        }
      } else {
        const contentX = relX - rowHeaderW + el.scrollLeft;
        let lo = frozenCols;
        let hi = colCount - 1;
        while (lo < hi) {
          const mid = (lo + hi) >> 1;
          if (colLayout.offsets[mid + 1] <= contentX) lo = mid + 1;
          else hi = mid;
        }
        targetCol = lo;
      }

      let targetRow = 0;
      if (relY < colHeaderH) {
        targetRow = 0;
      } else if (relY < topBandH && frozenRows > 0) {
        const localY = relY - colHeaderH;
        targetRow = 0;
        for (let r = 0; r < frozenRows; r += 1) {
          if (localY >= rowLayout.offsets[r] && localY < rowLayout.offsets[r + 1]) {
            targetRow = r;
            break;
          }
        }
      } else {
        const contentY = relY - colHeaderH + el.scrollTop;
        let lo = frozenRows;
        let hi = rowCount - 1;
        while (lo < hi) {
          const mid = (lo + hi) >> 1;
          if (rowLayout.offsets[mid + 1] <= contentY) lo = mid + 1;
          else hi = mid;
        }
        targetRow = lo;
      }

      return {
        row: Math.max(0, Math.min(rowCount - 1, targetRow)),
        col: Math.max(0, Math.min(colCount - 1, targetCol)),
      };
    },
    [
      rowHeaderW,
      colHeaderH,
      leftBandW,
      topBandH,
      frozenCols,
      frozenRows,
      colLayout,
      rowLayout,
      colCount,
      rowCount,
    ],
  );

  // Global mousemove/mouseup for middle-mouse pan, selection drags & fill handle drags
  useEffect(() => {
    const onWindowMove = (e: MouseEvent) => {
      if (panDragRef.current) {
        const el = containerRef.current;
        if (el) {
          const dx = e.clientX - panDragRef.current.startClientX;
          const dy = e.clientY - panDragRef.current.startClientY;
          el.scrollLeft = Math.max(0, panDragRef.current.startScrollLeft - dx);
          el.scrollTop = Math.max(0, panDragRef.current.startScrollTop - dy);
          handleScroll();
        }
        return;
      }

      if (fillDragRef.current) {
        const hit = getCellFromPointer(e.clientX, e.clientY);
        if (!hit) return;
        const src = fillDragRef.current.source;
        const drDown = hit.row > src.endRow ? hit.row - src.endRow : 0;
        const drUp = hit.row < src.startRow ? src.startRow - hit.row : 0;
        const dcRight = hit.col > src.endCol ? hit.col - src.endCol : 0;
        const dcLeft = hit.col < src.startCol ? src.startCol - hit.col : 0;
        const max = Math.max(drDown, drUp, dcRight, dcLeft);
        if (max === 0) {
          setFillPreview(src);
        } else if (drDown === max) {
          setFillPreview({ ...src, endRow: hit.row });
        } else if (drUp === max) {
          setFillPreview({ ...src, startRow: hit.row });
        } else if (dcRight === max) {
          setFillPreview({ ...src, endCol: hit.col });
        } else {
          setFillPreview({ ...src, startCol: hit.col });
        }
        return;
      }

      const sel = selectingRef.current;
      if (!sel) return;
      const hit = getCellFromPointer(e.clientX, e.clientY);
      if (!hit) return;

      if (sel.mode === 'formulaRef') {
        const nextRange = normalizeRange({
          startRow: sel.anchorRow,
          startCol: sel.anchorCol,
          endRow: hit.row,
          endCol: hit.col,
        });
        onInsertOrReplaceFormulaRef(nextRange, true);
      } else if (sel.mode === 'cols') {
        const range = normalizeRange({
          startRow: 0,
          startCol: sel.anchorCol,
          endRow: rowCount - 1,
          endCol: hit.col,
        });
        onSelect({ row: 0, col: sel.anchorCol }, range);
      } else if (sel.mode === 'rows') {
        const range = normalizeRange({
          startRow: sel.anchorRow,
          startCol: 0,
          endRow: hit.row,
          endCol: colCount - 1,
        });
        onSelect({ row: sel.anchorRow, col: 0 }, range);
      } else {
        const rawRange = normalizeRange({
          startRow: sel.anchorRow,
          startCol: sel.anchorCol,
          endRow: hit.row,
          endCol: hit.col,
        });
        const expanded = expandRangeForMerges(rawRange, worksheet.merges);
        onSelect({ row: sel.anchorRow, col: sel.anchorCol }, expanded);
      }
    };

    const stopPanning = () => {
      if (panDragRef.current) {
        panDragRef.current = null;
        setIsPanning(false);
      }
    };

    const onWindowUp = () => {
      stopPanning();
      if (fillDragRef.current) {
        const src = fillDragRef.current.source;
        fillDragRef.current = null;
        setFillPreview((prev) => {
          if (
            prev &&
            (prev.startRow !== src.startRow ||
              prev.endRow !== src.endRow ||
              prev.startCol !== src.startCol ||
              prev.endCol !== src.endCol)
          ) {
            onFillRange(src, prev);
          }
          return null;
        });
      }
      if (selectingRef.current) {
        const wasFormula = selectingRef.current.mode === 'formulaRef';
        const wasCells = selectingRef.current.mode === 'cells';
        selectingRef.current = null;
        if (wasFormula) {
          onFinalizeFormulaRefDrag();
        } else if (wasCells && formatPainterActiveRef.current) {
          applyFormatPainterRef.current?.();
        }
      }
    };

    window.addEventListener('mousemove', onWindowMove);
    window.addEventListener('mouseup', onWindowUp);
    window.addEventListener('blur', stopPanning);
    return () => {
      window.removeEventListener('mousemove', onWindowMove);
      window.removeEventListener('mouseup', onWindowUp);
      window.removeEventListener('blur', stopPanning);
    };
  }, [getCellFromPointer, handleScroll, onSelect, onFillRange, onInsertOrReplaceFormulaRef, onFinalizeFormulaRefDrag, rowCount, colCount]);

  // Column / row header drag-resize handlers (pointer capture)
  const startColResize = (e: ReactPointerEvent<HTMLDivElement>, colIdx: number) => {
    e.stopPropagation();
    e.preventDefault();
    const startSizePx = colLayout.offsets[colIdx + 1] - colLayout.offsets[colIdx];
    const isFullColSel =
      normSelection.startRow === 0 &&
      normSelection.endRow >= rowCount - 1 &&
      colIdx >= normSelection.startCol &&
      colIdx <= normSelection.endCol;
    const targetIndices: number[] = [];
    if (isFullColSel) {
      for (let c = normSelection.startCol; c <= normSelection.endCol; c += 1) {
        targetIndices.push(c);
      }
    } else {
      targetIndices.push(colIdx);
    }

    const hostRect = containerRef.current?.getBoundingClientRect();
    const scrollLeft = colIdx < frozenCols ? 0 : viewport.scrollLeft;
    const guideBase = rowHeaderW + colLayout.offsets[colIdx + 1] - scrollLeft;

    e.currentTarget.setPointerCapture(e.pointerId);
    setResizeDrag({
      axis: 'col',
      index: colIdx,
      startClient: e.clientX,
      startSizePx,
      currentSizePx: startSizePx,
      guideOffsetPx: guideBase,
      tooltipX: e.clientX - (hostRect?.left ?? 0) + 10,
      tooltipY: e.clientY - (hostRect?.top ?? 0) + 14,
      targetIndices,
    });
  };

  const startRowResize = (e: ReactPointerEvent<HTMLDivElement>, rowIdx: number) => {
    e.stopPropagation();
    e.preventDefault();
    const startSizePx = rowLayout.offsets[rowIdx + 1] - rowLayout.offsets[rowIdx];
    const isFullRowSel =
      normSelection.startCol === 0 &&
      normSelection.endCol >= colCount - 1 &&
      rowIdx >= normSelection.startRow &&
      rowIdx <= normSelection.endRow;
    const targetIndices: number[] = [];
    if (isFullRowSel) {
      for (let r = normSelection.startRow; r <= normSelection.endRow; r += 1) {
        targetIndices.push(r);
      }
    } else {
      targetIndices.push(rowIdx);
    }

    const hostRect = containerRef.current?.getBoundingClientRect();
    const scrollTop = rowIdx < frozenRows ? 0 : viewport.scrollTop;
    const guideBase = colHeaderH + rowLayout.offsets[rowIdx + 1] - scrollTop;

    e.currentTarget.setPointerCapture(e.pointerId);
    setResizeDrag({
      axis: 'row',
      index: rowIdx,
      startClient: e.clientY,
      startSizePx,
      currentSizePx: startSizePx,
      guideOffsetPx: guideBase,
      tooltipX: e.clientX - (hostRect?.left ?? 0) + 14,
      tooltipY: e.clientY - (hostRect?.top ?? 0) + 10,
      targetIndices,
    });
  };

  const handleResizeMove = (e: ReactPointerEvent<HTMLDivElement>) => {
    if (!resizeDrag) return;
    e.stopPropagation();
    const hostRect = containerRef.current?.getBoundingClientRect();
    if (resizeDrag.axis === 'col') {
      const delta = e.clientX - resizeDrag.startClient;
      const nextPx = Math.max(MIN_COL_WIDTH_PX, Math.min(MAX_COL_WIDTH_PX, Math.round(resizeDrag.startSizePx + delta)));
      const scrollLeft = resizeDrag.index < frozenCols ? 0 : viewport.scrollLeft;
      const guideOffsetPx =
        rowHeaderW + colLayout.offsets[resizeDrag.index] + nextPx - scrollLeft;
      setResizeDrag((prev) =>
        prev
          ? {
              ...prev,
              currentSizePx: nextPx,
              guideOffsetPx,
              tooltipX: e.clientX - (hostRect?.left ?? 0) + 10,
              tooltipY: e.clientY - (hostRect?.top ?? 0) + 14,
            }
          : null,
      );
    } else {
      const delta = e.clientY - resizeDrag.startClient;
      const nextPx = Math.max(MIN_ROW_HEIGHT_PX, Math.min(MAX_ROW_HEIGHT_PX, Math.round(resizeDrag.startSizePx + delta)));
      const scrollTop = resizeDrag.index < frozenRows ? 0 : viewport.scrollTop;
      const guideOffsetPx =
        colHeaderH + rowLayout.offsets[resizeDrag.index] + nextPx - scrollTop;
      setResizeDrag((prev) =>
        prev
          ? {
              ...prev,
              currentSizePx: nextPx,
              guideOffsetPx,
              tooltipX: e.clientX - (hostRect?.left ?? 0) + 14,
              tooltipY: e.clientY - (hostRect?.top ?? 0) + 10,
            }
          : null,
      );
    }
  };

  const finishResize = (e: ReactPointerEvent<HTMLDivElement>) => {
    if (!resizeDrag) return;
    e.stopPropagation();
    try {
      e.currentTarget.releasePointerCapture(e.pointerId);
    } catch {
      // Ignore if capture was already released
    }
    const drag = resizeDrag;
    setResizeDrag(null);
    if (drag.currentSizePx === drag.startSizePx) return;
    if (drag.axis === 'col') {
      onSetColWidth(drag.targetIndices, pxToColWidthUnits(drag.currentSizePx, zoom));
    } else {
      onSetRowHeight(drag.targetIndices, pxToRowHeightPt(drag.currentSizePx, zoom));
    }
  };

  const handleColHeaderMouseDown = (e: ReactMouseEvent, colIdx: number) => {
    if (e.button !== 0) return;
    e.preventDefault();
    focusGrid();
    if (e.shiftKey) {
      onSelect(activeCell, {
        startRow: 0,
        startCol: activeCell.col,
        endRow: rowCount - 1,
        endCol: colIdx,
      });
    } else {
      onSelect(
        { row: 0, col: colIdx },
        { startRow: 0, startCol: colIdx, endRow: rowCount - 1, endCol: colIdx },
      );
    }
    selectingRef.current = {
      mode: 'cols',
      anchorRow: 0,
      anchorCol: e.shiftKey ? activeCell.col : colIdx,
    };
  };

  const handleRowHeaderMouseDown = (e: ReactMouseEvent, rowIdx: number) => {
    if (e.button !== 0) return;
    e.preventDefault();
    focusGrid();
    if (e.shiftKey) {
      onSelect(activeCell, {
        startRow: activeCell.row,
        startCol: 0,
        endRow: rowIdx,
        endCol: colCount - 1,
      });
    } else {
      onSelect(
        { row: rowIdx, col: 0 },
        { startRow: rowIdx, startCol: 0, endRow: rowIdx, endCol: colCount - 1 },
      );
    }
    selectingRef.current = {
      mode: 'rows',
      anchorRow: e.shiftKey ? activeCell.row : rowIdx,
      anchorCol: 0,
    };
  };

  const handleCellMouseDown = (e: ReactMouseEvent, rowIdx: number, colIdx: number) => {
    if (e.button !== 0) return;
    if (selectedDrawingId && onSelectDrawing) {
      onSelectDrawing(null);
    }
    const origin = resolveCellToMergeOrigin(rowIdx, colIdx, mergeLookup);

    // Ctrl/Cmd+Click opens hyperlink safely
    if ((e.ctrlKey || e.metaKey) && !isEditing) {
      const targetCell = worksheet.cells[cellKey(origin.row, origin.col)];
      if (targetCell?.hyperlink && isSafeHyperlinkUrl(targetCell.hyperlink)) {
        e.preventDefault();
        window.open(targetCell.hyperlink.trim(), '_blank', 'noopener,noreferrer');
        return;
      }
    }

    // Click-to-insert formula reference mode
    if (isEditing && draft.startsWith('=') && canInsertCellRefAtCursor(draft, caretPos)) {
      e.preventDefault();
      const range: SRangeRef = {
        startRow: origin.row,
        startCol: origin.col,
        endRow: origin.row,
        endCol: origin.col,
      };
      onInsertOrReplaceFormulaRef(range, false);
      selectingRef.current = {
        mode: 'formulaRef',
        anchorRow: origin.row,
        anchorCol: origin.col,
      };
      return;
    }

    if (isEditing) {
      onCommitEdit('none');
    }

    e.preventDefault();
    focusGrid();

    if (e.shiftKey) {
      shiftFocusRef.current = origin;
      const anchorOrigin = resolveCellToMergeOrigin(activeCell.row, activeCell.col, mergeLookup);
      const range = expandRangeForMerges(
        normalizeRange({
          startRow: anchorOrigin.row,
          startCol: anchorOrigin.col,
          endRow: origin.row,
          endCol: origin.col,
        }),
        worksheet.merges,
      );
      onSelect(anchorOrigin, range);
      selectingRef.current = {
        mode: 'cells',
        anchorRow: anchorOrigin.row,
        anchorCol: anchorOrigin.col,
      };
    } else {
      shiftFocusRef.current = null;
      const merge = getMergeContainingCell(origin.row, origin.col, mergeLookup);
      const range: SRangeRef = merge
        ? {
            startRow: merge.startRow,
            startCol: merge.startCol,
            endRow: merge.endRow,
            endCol: merge.endCol,
          }
        : {
            startRow: origin.row,
            startCol: origin.col,
            endRow: origin.row,
            endCol: origin.col,
          };
      onSelect(origin, range);
      selectingRef.current = {
        mode: 'cells',
        anchorRow: origin.row,
        anchorCol: origin.col,
      };
    }
  };

  const handleCellDoubleClick = (rowIdx: number, colIdx: number) => {
    shiftFocusRef.current = null;
    const origin = resolveCellToMergeOrigin(rowIdx, colIdx, mergeLookup);
    const merge = getMergeContainingCell(origin.row, origin.col, mergeLookup);
    onSelect(
      origin,
      merge
        ? {
            startRow: merge.startRow,
            startCol: merge.startCol,
            endRow: merge.endRow,
            endCol: merge.endCol,
          }
        : undefined,
    );
    onStartCellEdit();
  };

  const handleFillHandleMouseDown = (e: ReactMouseEvent) => {
    e.stopPropagation();
    e.preventDefault();
    fillDragRef.current = { source: normSelection };
    setFillPreview(normSelection);
  };

  const handleFillHandleDoubleClick = (e: ReactMouseEvent) => {
    e.stopPropagation();
    e.preventDefault();
    const target = computeAutoFillDownTarget(worksheet, normSelection);
    if (target) {
      onFillRange(normSelection, target);
    }
  };

  const writeSystemClipboard = useCallback(
    (payload: { tsv: string; html: string } | null) => {
      if (!payload || typeof navigator === 'undefined' || !navigator.clipboard) return;
      try {
        if (typeof ClipboardItem !== 'undefined' && navigator.clipboard.write) {
          const item = new ClipboardItem({
            'text/plain': new Blob([payload.tsv], { type: 'text/plain' }),
            'text/html': new Blob([payload.html], { type: 'text/html' }),
          });
          void navigator.clipboard.write([item]).catch(() => {
            void navigator.clipboard.writeText(payload.tsv).catch(() => {});
          });
        } else if (navigator.clipboard.writeText) {
          void navigator.clipboard.writeText(payload.tsv).catch(() => {});
        }
      } catch {
        // Ignore clipboard permission errors in restricted environments
      }
    },
    [],
  );

  const handleGridKeyDown = (e: ReactKeyboardEvent<HTMLDivElement>) => {
    // Ignore events originating from the inline textarea
    if (e.target === cellEditorRef.current) return;

    const mod = e.ctrlKey || e.metaKey;
    const key = e.key;
    const lower = key.toLowerCase();

    if (mod && !e.shiftKey && lower === 'z') {
      e.preventDefault();
      onUndo();
      return;
    }
    if ((mod && !e.shiftKey && lower === 'y') || (mod && e.shiftKey && lower === 'z')) {
      e.preventDefault();
      onRedo();
      return;
    }
    if (mod && !e.shiftKey && lower === 'b' && onToggleBold) {
      e.preventDefault();
      onToggleBold();
      return;
    }
    if (mod && !e.shiftKey && lower === 'i' && onToggleItalic) {
      e.preventDefault();
      onToggleItalic();
      return;
    }
    if (mod && !e.shiftKey && lower === 'u' && onToggleUnderline) {
      e.preventDefault();
      onToggleUnderline();
      return;
    }
    if (mod && !e.shiftKey && lower === 'f' && onOpenFindReplace) {
      e.preventDefault();
      onOpenFindReplace('find');
      return;
    }
    if (mod && !e.shiftKey && lower === 'h' && onOpenFindReplace) {
      e.preventDefault();
      onOpenFindReplace('replace');
      return;
    }
    if (e.altKey && !mod && key === '=' && onAutoSum) {
      e.preventDefault();
      onAutoSum();
      return;
    }
    if (mod && key === '`' && onToggleShowFormulas) {
      e.preventDefault();
      onToggleShowFormulas();
      return;
    }
    if (mod && !e.shiftKey && lower === 'c') {
      e.preventDefault();
      writeSystemClipboard(onCopy(false));
      return;
    }
    if (mod && !e.shiftKey && lower === 'x') {
      e.preventDefault();
      writeSystemClipboard(onCopy(true));
      return;
    }
    if (mod && !e.shiftKey && lower === 'v') {
      // Allow native `paste` event to fire so HTML/TSV from external apps is captured.
      // If clipboard API isn't firing paste (e.g., synthetic tests), fallback via onPaste.
      if (typeof navigator !== 'undefined' && typeof navigator.clipboard?.readText === 'function') {
        return;
      }
      e.preventDefault();
      onPaste();
      return;
    }
    if (mod && !e.shiftKey && lower === 'a') {
      e.preventDefault();
      const bounds = getWorksheetUsedBounds(worksheet);
      if (bounds.maxRow >= 0 && bounds.maxCol >= 0) {
        const isAlreadyUsed =
          normSelection.startRow === 0 &&
          normSelection.startCol === 0 &&
          normSelection.endRow === bounds.maxRow &&
          normSelection.endCol === bounds.maxCol;
        if (!isAlreadyUsed) {
          onSelect(activeCell, {
            startRow: 0,
            startCol: 0,
            endRow: bounds.maxRow,
            endCol: bounds.maxCol,
          });
          return;
        }
      }
      onSelect(activeCell, {
        startRow: 0,
        startCol: 0,
        endRow: rowCount - 1,
        endCol: colCount - 1,
      });
      return;
    }

    if (key === 'Escape') {
      if (isEditing) {
        e.preventDefault();
        onCancelEdit();
      } else if (drawingToolMode === 'drawLine' && onCancelDrawingMode) {
        e.preventDefault();
        setDrawLineDraft(null);
        onCancelDrawingMode();
      } else if (selectedDrawingId && onSelectDrawing) {
        e.preventDefault();
        onSelectDrawing(null);
      } else if (formatPainterActive && onCancelFormatPainter) {
        e.preventDefault();
        onCancelFormatPainter();
      } else if (clipboard) {
        e.preventDefault();
        onClearClipboard();
      }
      return;
    }

    if (key === 'F2' && !mod && !e.shiftKey) {
      e.preventDefault();
      onStartCellEdit();
      return;
    }

    if (key === 'Delete' || key === 'Backspace') {
      e.preventDefault();
      if (selectedDrawingId && onDeleteDrawingShape) {
        onDeleteDrawingShape(selectedDrawingId);
      } else {
        onClearRange(normSelection);
      }
      return;
    }

    const moveSelection = (nextRow: number, nextCol: number, extend: boolean) => {
      const clampedRow = Math.max(0, Math.min(rowCount - 1, nextRow));
      const clampedCol = Math.max(0, Math.min(colCount - 1, nextCol));
      const origin = resolveCellToMergeOrigin(clampedRow, clampedCol, mergeLookup);
      if (extend) {
        shiftFocusRef.current = origin;
        const anchorOrigin = resolveCellToMergeOrigin(activeCell.row, activeCell.col, mergeLookup);
        const range = expandRangeForMerges(
          normalizeRange({
            startRow: anchorOrigin.row,
            startCol: anchorOrigin.col,
            endRow: origin.row,
            endCol: origin.col,
          }),
          worksheet.merges,
        );
        onSelect(anchorOrigin, range);
      } else {
        shiftFocusRef.current = null;
        const merge = getMergeContainingCell(origin.row, origin.col, mergeLookup);
        onSelect(
          origin,
          merge
            ? {
                startRow: merge.startRow,
                startCol: merge.startCol,
                endRow: merge.endRow,
                endCol: merge.endCol,
              }
            : undefined,
        );
      }
      scrollToCell(origin.row, origin.col);
    };

    const getCurrentFocus = (): SCellRef => {
      if (e.shiftKey) {
        if (shiftFocusRef.current) return shiftFocusRef.current;
        return {
          row:
            activeCell.row === normSelection.startRow
              ? normSelection.endRow
              : normSelection.startRow,
          col:
            activeCell.col === normSelection.startCol
              ? normSelection.endCol
              : normSelection.startCol,
        };
      }
      return activeCell;
    };

    const currentFocus = getCurrentFocus();

    if (key === 'ArrowDown' || key === 'ArrowUp' || key === 'ArrowLeft' || key === 'ArrowRight') {
      e.preventDefault();
      const dR = key === 'ArrowDown' ? 1 : key === 'ArrowUp' ? -1 : 0;
      const dC = key === 'ArrowRight' ? 1 : key === 'ArrowLeft' ? -1 : 0;
      if (mod) {
        const target = computeJumpTarget(
          worksheet,
          currentFocus,
          dR,
          dC,
          rowCount - 1,
          colCount - 1,
        );
        moveSelection(target.row, target.col, e.shiftKey);
      } else if (e.shiftKey) {
        const nextFocus = stepSelectionCell(
          currentFocus,
          dR,
          dC,
          rowCount - 1,
          colCount - 1,
          mergeLookup,
        );
        moveSelection(nextFocus.row, nextFocus.col, true);
      } else {
        const next = stepSelectionCell(
          activeCell,
          dR,
          dC,
          rowCount - 1,
          colCount - 1,
          mergeLookup,
        );
        moveSelection(next.row, next.col, false);
      }
      return;
    }

    if (key === 'Tab') {
      e.preventDefault();
      const next = stepSelectionCell(
        activeCell,
        0,
        e.shiftKey ? -1 : 1,
        rowCount - 1,
        colCount - 1,
        mergeLookup,
      );
      moveSelection(next.row, next.col, false);
      return;
    }
    if (key === 'Enter') {
      e.preventDefault();
      const next = stepSelectionCell(
        activeCell,
        e.shiftKey ? -1 : 1,
        0,
        rowCount - 1,
        colCount - 1,
        mergeLookup,
      );
      moveSelection(next.row, next.col, false);
      return;
    }
    if (key === 'Home') {
      e.preventDefault();
      if (mod) moveSelection(0, 0, e.shiftKey);
      else moveSelection(activeCell.row, 0, e.shiftKey);
      return;
    }
    if (key === 'PageDown' || key === 'PageUp') {
      e.preventDefault();
      const pageStep = Math.max(5, Math.floor((viewport.height - topBandH) / 22));
      moveSelection(activeCell.row + (key === 'PageDown' ? pageStep : -pageStep), activeCell.col, e.shiftKey);
      return;
    }

    // Printable single character starts inline edit immediately
    if (!mod && !e.altKey && key.length === 1) {
      e.preventDefault();
      onStartCellEdit(key, 1);
    }
  };

  const renderCell = (
    rowIdx: number,
    colIdx: number,
    topPx: number,
    leftPx: number,
    borderLayout?: QuadrantBorderLayout | null,
  ) => {
    const key = cellKey(rowIdx, colIdx);
    if (mergeLookup.coveredToOrigin.has(key)) return null;

    const merge: SMergedRange | undefined = mergeLookup.origins.get(key);
    const widthPx = merge
      ? colLayout.offsets[merge.endCol + 1] - colLayout.offsets[merge.startCol]
      : colLayout.offsets[colIdx + 1] - colLayout.offsets[colIdx];
    const heightPx = merge
      ? rowLayout.offsets[merge.endRow + 1] - rowLayout.offsets[merge.startRow]
      : rowLayout.offsets[rowIdx + 1] - rowLayout.offsets[rowIdx];
    if (widthPx <= 0 || heightPx <= 0) return null;

    const cell = worksheet.cells[key];
    const effectiveStyleId = getEffectiveCellStyleId(worksheet, rowIdx, colIdx);
    const style = effectiveStyleId
      ? workbook.styles[effectiveStyleId] ?? DEFAULT_CELL_STYLE
      : undefined;
    const cf = conditionalEffects.get(key);
    const auditKind = auditHighlightMap.get(key);
    const isShowingFormula = showFormulas && cell?.formula !== undefined;
    const formatted = formatCellValueWithStyle(cell, workbook.styles, {
      date1904: workbook.date1904,
    });
    const inlineStyle = buildCellStyleCss(style, zoom);

    if (cf?.fillColor) inlineStyle.backgroundColor = cf.fillColor;
    if (cf?.textColor) inlineStyle.color = cf.textColor;
    if (cf?.bold) inlineStyle.fontWeight = 700;
    if (cf?.italic) inlineStyle.fontStyle = 'italic';

    if (isShowingFormula) {
      inlineStyle.textAlign = 'left';
      inlineStyle.fontFamily = 'ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace';
    } else if (!inlineStyle.textAlign) {
      if (cell?.type === 'number') inlineStyle.textAlign = 'right';
      else if (cell?.type === 'boolean' || cell?.type === 'error') inlineStyle.textAlign = 'center';
    }
    if (!isShowingFormula && formatted.color && !cf?.textColor) {
      inlineStyle.color = formatted.color;
    }
    if (cell?.type === 'error' && !isShowingFormula) {
      inlineStyle.color = '#A4262C';
    }
    if (cell?.hyperlink && !isShowingFormula) {
      inlineStyle.color = inlineStyle.color ?? '#0563C1';
      if (!cf?.textColor && !style?.font?.color) inlineStyle.color = '#0563C1';
      inlineStyle.textDecoration = inlineStyle.textDecoration
        ? `${inlineStyle.textDecoration} underline`
        : 'underline';
    }

    const justifyContent =
      inlineStyle.textAlign === 'right'
        ? 'flex-end'
        : inlineStyle.textAlign === 'center'
          ? 'center'
          : 'flex-start';

    const tooltipParts: string[] = [];
    if (cell?.comment) tooltipParts.push(cell.comment);
    if (cell?.hyperlink) tooltipParts.push(`${cell.hyperlink} (Ctrl/Cmd+Click to open)`);
    if (tooltipParts.length === 0) {
      if (cell?.formula) tooltipParts.push(`${formatA1(rowIdx, colIdx)}: =${cell.formula}`);
      else if (cell?.spilledFrom) {
        tooltipParts.push(`${formatA1(rowIdx, colIdx)} (spilled from ${cell.spilledFrom})`);
      }
    }
    const tooltip = tooltipParts.length > 0 ? tooltipParts.join('\n') : undefined;

    const isSelected = isCellInRange(rowIdx, colIdx, normSelection);
    const isActive = activeCell.row === rowIdx && activeCell.col === colIdx;

    const autoFilter = worksheet.autoFilter;
    const isFilterHeader =
      Boolean(autoFilter) &&
      rowIdx === autoFilter!.range.startRow &&
      colIdx >= autoFilter!.range.startCol &&
      colIdx <= autoFilter!.range.endCol;
    const activeColFilter = isFilterHeader ? autoFilter?.columns[colIdx] : undefined;
    const hasActiveColFilter = Boolean(activeColFilter?.allowedValues);

    const displayText = isShowingFormula ? `=${cell.formula}` : formatted.text;
    const auditBoxShadow =
      auditKind === 'precedent'
        ? 'inset 0 0 0 2px #2B579A'
        : auditKind === 'dependent'
          ? 'inset 0 0 0 2px #7030A0'
          : undefined;
    const bgColor =
      inlineStyle.backgroundColor ??
      (auditKind === 'precedent'
        ? '#EBF2FA'
        : auditKind === 'dependent'
          ? '#F3EBF8'
          : isSelected && !isActive
            ? '#EEF6F1'
            : cell?.spilledFrom
              ? '#F8FCFA'
              : '#FFFFFF');

    let hideRightGrid = false;
    let hideBottomGrid = false;
    if (showGridlines && borderLayout) {
      if (!merge) {
        hideRightGrid = borderLayout.coveredRightEdges.has(key);
        hideBottomGrid = borderLayout.coveredBottomEdges.has(key);
      } else {
        let lastVisCol = -1;
        for (let c = merge.endCol; c >= merge.startCol; c -= 1) {
          if (colLayout.offsets[c + 1] - colLayout.offsets[c] > 0) {
            lastVisCol = c;
            break;
          }
        }
        if (lastVisCol >= 0) {
          let sawRow = false;
          let allCovered = true;
          const rFrom = Math.max(merge.startRow, borderLayout.startRow);
          const rTo = Math.min(merge.endRow, borderLayout.endRow);
          for (let r = rFrom; r <= rTo; r += 1) {
            if (rowLayout.offsets[r + 1] - rowLayout.offsets[r] <= 0) continue;
            sawRow = true;
            if (!borderLayout.coveredRightEdges.has(cellKey(r, lastVisCol))) {
              allCovered = false;
              break;
            }
          }
          hideRightGrid = sawRow && allCovered;
        }
        let lastVisRow = -1;
        for (let r = merge.endRow; r >= merge.startRow; r -= 1) {
          if (rowLayout.offsets[r + 1] - rowLayout.offsets[r] > 0) {
            lastVisRow = r;
            break;
          }
        }
        if (lastVisRow >= 0) {
          let sawCol = false;
          let allCovered = true;
          const cFrom = Math.max(merge.startCol, borderLayout.startCol);
          const cTo = Math.min(merge.endCol, borderLayout.endCol);
          for (let c = cFrom; c <= cTo; c += 1) {
            if (colLayout.offsets[c + 1] - colLayout.offsets[c] <= 0) continue;
            sawCol = true;
            if (!borderLayout.coveredBottomEdges.has(cellKey(lastVisRow, c))) {
              allCovered = false;
              break;
            }
          }
          hideBottomGrid = sawCol && allCovered;
        }
      }
    }

    return (
      <div
        key={key}
        role="gridcell"
        data-cell={formatA1(rowIdx, colIdx)}
        title={tooltip}
        onMouseDown={(e) => handleCellMouseDown(e, rowIdx, colIdx)}
        onDoubleClick={() => handleCellDoubleClick(rowIdx, colIdx)}
        onContextMenu={(e) => {
          if (!onCellContextMenu) return;
          e.preventDefault();
          e.stopPropagation();
          const origin = resolveCellToMergeOrigin(rowIdx, colIdx, mergeLookup);
          if (!isCellInRange(origin.row, origin.col, normSelection)) {
            const merge = getMergeContainingCell(origin.row, origin.col, mergeLookup);
            onSelect(
              origin,
              merge
                ? {
                    startRow: merge.startRow,
                    startCol: merge.startCol,
                    endRow: merge.endRow,
                    endCol: merge.endCol,
                  }
                : undefined,
            );
          }
          onCellContextMenu(e, origin.row, origin.col);
        }}
        className={`absolute flex overflow-hidden px-1.5 text-[11px] leading-tight text-[#323130] ${
          showGridlines ? 'border-r border-b' : ''
        } ${cell?.hyperlink ? 'cursor-pointer' : ''}`}
        style={{
          top: topPx,
          left: leftPx,
          width: widthPx,
          height: heightPx,
          alignItems: inlineStyle.alignItems ?? 'center',
          justifyContent,
          fontSize: inlineStyle.fontSize ?? `${Math.round(11 * zoom)}px`,
          ...inlineStyle,
          ...(showGridlines
            ? {
                borderRightColor: hideRightGrid ? 'transparent' : '#E1DFDD',
                borderBottomColor: hideBottomGrid ? 'transparent' : '#E1DFDD',
              }
            : {}),
          backgroundColor: bgColor,
          boxShadow: auditBoxShadow,
        }}
      >
        {cf?.dataBarPercent !== undefined && cf.dataBarPercent > 0 && (
          <div
            data-testid="sheet-databar"
            className="pointer-events-none absolute top-[2px] bottom-[2px] left-[2px] rounded-[1px]"
            style={{
              width: `calc(${Math.max(2, Math.min(100, cf.dataBarPercent))}% - 4px)`,
              backgroundColor: cf.dataBarColor ?? '#638EC6',
              opacity: 0.35,
            }}
          />
        )}
        <span
          className={`relative z-[1] w-full ${isFilterHeader ? 'pr-4' : ''} ${
            style?.alignment?.wrapText && !isShowingFormula
              ? 'whitespace-pre-wrap break-words'
              : 'truncate whitespace-nowrap'
          }`}
        >
          {displayText}
        </span>
        {cell?.comment && (
          <span
            data-testid="sheet-comment-marker"
            aria-label="Cell has note"
            className="pointer-events-none absolute top-0 right-0 z-[2]"
            style={{
              width: 0,
              height: 0,
              borderTop: '6px solid #D13438',
              borderLeft: '6px solid transparent',
            }}
          />
        )}
        {isFilterHeader && (
          <button
            type="button"
            data-testid={`sheet-filter-btn-${colIdx}`}
            title={hasActiveColFilter ? 'Filter active — click to edit' : 'Filter column'}
            onMouseDown={(e) => {
              e.stopPropagation();
              e.preventDefault();
            }}
            onClick={(e) => {
              e.stopPropagation();
              const rect = e.currentTarget.getBoundingClientRect();
              const values = onGetAutoFilterColumnValues?.(colIdx) ?? [];
              const existing = autoFilter?.columns[colIdx]?.allowedValues;
              const selected = new Set<string>(existing ?? values);
              setFilterPopover({
                col: colIdx,
                left: Math.max(8, Math.min(rect.left - 180, window.innerWidth - 230)),
                top: Math.min(rect.bottom + 2, window.innerHeight - 310),
                search: '',
                selected,
                values,
              });
            }}
            className={`absolute top-1/2 right-0.5 z-[6] flex h-[15px] w-[15px] -translate-y-1/2 items-center justify-center rounded-[2px] border transition-colors ${
              hasActiveColFilter
                ? 'border-[#217346] bg-[#217346] text-white'
                : 'border-[#C8C6C4] bg-[#F3F2F1] text-[#323130] hover:border-[#217346] hover:bg-[#E7F2EB]'
            }`}
          >
            {hasActiveColFilter ? (
              <Filter className="h-2.5 w-2.5" />
            ) : (
              <ChevronDown className="h-3 w-3" />
            )}
          </button>
        )}
      </div>
    );
  };

  const renderBorderLayer = (
    layout: QuadrantBorderLayout | null,
    originTop: number,
    originLeft: number,
    quadrantId: string,
  ) => {
    if (!layout || layout.lines.length === 0 || layout.svgBox.width <= 0 || layout.svgBox.height <= 0) {
      return null;
    }
    const { svgBox, lines } = layout;
    return (
      <svg
        data-testid={`sheet-borders-${quadrantId}`}
        aria-hidden="true"
        className="pointer-events-none absolute"
        viewBox={`${svgBox.left} ${svgBox.top} ${svgBox.width} ${svgBox.height}`}
        style={{
          top: originTop + svgBox.top,
          left: originLeft + svgBox.left,
          width: svgBox.width,
          height: svgBox.height,
          zIndex: 5,
          overflow: 'visible',
        }}
      >
        {lines.map((line, i) => (
          <line
            key={i}
            x1={line.x1}
            y1={line.y1}
            x2={line.x2}
            y2={line.y2}
            stroke={line.stroke}
            strokeWidth={line.strokeWidth}
            strokeDasharray={line.strokeDasharray}
            strokeLinecap={line.strokeLinecap}
            strokeOpacity={line.opacity}
          />
        ))}
      </svg>
    );
  };

  const renderDrawingMarker = (m: DrawingMarkerDef) => {
    const w = m.widthPx;
    const l = m.lengthPx;
    return (
      <marker
        key={m.id}
        id={m.id}
        markerUnits="userSpaceOnUse"
        markerWidth={l}
        markerHeight={w}
        refX={m.type === 'diamond' || m.type === 'oval' ? l / 2 : l}
        refY={w / 2}
        orient={m.orient}
      >
        {m.type === 'oval' ? (
          <ellipse cx={l / 2} cy={w / 2} rx={l / 2} ry={w / 2} fill={m.color} fillOpacity={m.opacity} />
        ) : m.type === 'diamond' ? (
          <path d={`M 0 ${w / 2} L ${l / 2} 0 L ${l} ${w / 2} L ${l / 2} ${w} Z`} fill={m.color} fillOpacity={m.opacity} />
        ) : m.type === 'stealth' ? (
          <path d={`M 0 0 L ${l} ${w / 2} L 0 ${w} L ${l * 0.25} ${w / 2} Z`} fill={m.color} fillOpacity={m.opacity} />
        ) : m.type === 'arrow' ? (
          <path
            d={`M 0 0 L ${l} ${w / 2} L 0 ${w}`}
            fill="none"
            stroke={m.color}
            strokeOpacity={m.opacity}
            strokeWidth={Math.max(1, Math.min(w, l) * 0.2)}
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        ) : (
          <path d={`M 0 0 L ${l} ${w / 2} L 0 ${w} Z`} fill={m.color} fillOpacity={m.opacity} />
        )}
      </marker>
    );
  };

  const renderDrawingLayer = (
    layout: QuadrantDrawingLayout | null,
    originTop: number,
    originLeft: number,
    quadrantId: string,
    clipToBox: boolean,
  ) => {
    if (!layout || layout.shapes.length === 0 || layout.svgBox.width <= 0 || layout.svgBox.height <= 0) {
      return null;
    }
    const { svgBox, markers, shapes } = layout;
    return (
      <svg
        data-testid={`sheet-drawings-${quadrantId}`}
        aria-hidden="true"
        className="pointer-events-none absolute"
        viewBox={`${svgBox.left} ${svgBox.top} ${svgBox.width} ${svgBox.height}`}
        style={{
          top: originTop + svgBox.top,
          left: originLeft + svgBox.left,
          width: svgBox.width,
          height: svgBox.height,
          zIndex: 6,
          overflow: clipToBox ? 'hidden' : 'visible',
        }}
      >
        {markers.length > 0 && <defs>{markers.map(renderDrawingMarker)}</defs>}
        {shapes.map((s) => {
          const isInteractive =
            drawingToolMode === 'select' && Boolean(onSelectDrawing || onDrawingContextMenu);
          return (
            <g
              key={s.id}
              data-shape-id={s.id}
              data-shape-name={s.name}
              style={
                isInteractive
                  ? { pointerEvents: 'auto', cursor: 'move' }
                  : undefined
              }
              onMouseDown={(e) => {
                if (!isInteractive) return;
                if (e.button === 0) {
                  e.stopPropagation();
                  onSelectDrawing?.(s.id);
                }
              }}
              onContextMenu={(e) => {
                if (!isInteractive) return;
                e.preventDefault();
                e.stopPropagation();
                onSelectDrawing?.(s.id);
                onDrawingContextMenu?.(e, s.id);
              }}
            >
              {s.element === 'line' ? (
                <>
                  {isInteractive && (
                    <line
                      x1={s.x1}
                      y1={s.y1}
                      x2={s.x2}
                      y2={s.y2}
                      stroke="transparent"
                      strokeWidth={Math.max(14, s.strokeWidth + 10)}
                      fill="none"
                      transform={s.transform}
                    />
                  )}
                  <line
                    x1={s.x1}
                    y1={s.y1}
                    x2={s.x2}
                    y2={s.y2}
                    stroke={s.stroke}
                    strokeWidth={s.strokeWidth}
                    strokeOpacity={s.strokeOpacity}
                    strokeDasharray={s.strokeDasharray}
                    strokeLinecap={s.strokeLinecap}
                    strokeLinejoin={s.strokeLinejoin}
                    fill="none"
                    markerStart={s.markerStart}
                    markerEnd={s.markerEnd}
                    transform={s.transform}
                  />
                </>
              ) : s.element === 'rect' ? (
              <rect
                x={s.x}
                y={s.y}
                width={s.width}
                height={s.height}
                rx={s.rx}
                ry={s.ry}
                stroke={s.stroke}
                strokeWidth={s.strokeWidth}
                strokeOpacity={s.strokeOpacity}
                strokeDasharray={s.strokeDasharray}
                strokeLinecap={s.strokeLinecap}
                strokeLinejoin={s.strokeLinejoin}
                fill={s.fill}
                fillOpacity={s.fillOpacity}
                transform={s.transform}
              />
            ) : s.element === 'ellipse' ? (
              <ellipse
                cx={s.cx}
                cy={s.cy}
                rx={s.rx}
                ry={s.ry}
                stroke={s.stroke}
                strokeWidth={s.strokeWidth}
                strokeOpacity={s.strokeOpacity}
                strokeDasharray={s.strokeDasharray}
                fill={s.fill}
                fillOpacity={s.fillOpacity}
                transform={s.transform}
              />
            ) : (
              <path
                d={s.d}
                stroke={s.stroke}
                strokeWidth={s.strokeWidth}
                strokeOpacity={s.strokeOpacity}
                strokeDasharray={s.strokeDasharray}
                strokeLinecap={s.strokeLinecap}
                strokeLinejoin={s.strokeLinejoin}
                fill={s.fill}
                fillOpacity={s.fillOpacity}
                markerStart={s.markerStart}
                markerEnd={s.markerEnd}
                transform={s.transform}
              />
            )}
            {s.text && (
              <text
                x={s.text.x}
                y={s.text.y}
                fill={s.text.color}
                fontSize={s.text.fontSizePx}
                fontFamily={s.text.fontFamily}
                textAnchor={s.text.textAnchor}
                transform={s.text.transform}
              >
                {s.text.lines.map((line, li) => (
                  <tspan key={li} x={s.text!.x} dy={li === 0 ? 0 : s.text!.lineHeightPx}>
                    {line}
                  </tspan>
                ))}
              </text>
            )}
          </g>
          );
        })}
      </svg>
    );
  };

  const pointerToGridPx = (clientX: number, clientY: number) => {
    const el = containerRef.current;
    if (!el) return { x: 0, y: 0 };
    const rect = el.getBoundingClientRect();
    return {
      x: Math.max(0, clientX - rect.left + el.scrollLeft - rowHeaderW),
      y: Math.max(0, clientY - rect.top + el.scrollTop - colHeaderH),
    };
  };

  const renderInteractiveDrawingOverlay = () => {
    const contentW = Math.max(0, totalW - rowHeaderW);
    const contentH = Math.max(0, totalH - colHeaderH);
    const defaultRowPx = rowHeightPtToPx(worksheet.defaultRowHeight || DEFAULT_ROW_HEIGHT_PT) * zoom;
    const defaultColPx = colWidthUnitsToPx(worksheet.defaultColWidth || DEFAULT_COL_WIDTH_CHARS) * zoom;

    const selectedShape =
      drawingToolMode === 'select' && selectedDrawingId
        ? worksheet.drawings?.find((d) => d.id === selectedDrawingId)
        : undefined;

    const selectedCoords = selectedShape
      ? resolveDrawingShapeCoords(
          selectedShape,
          rowLayout.offsets,
          colLayout.offsets,
          rowCount,
          colCount,
          defaultRowPx,
          defaultColPx,
          zoom,
        )
      : null;

    const activeDrag =
      drawingEditDrag && selectedShape && drawingEditDrag.shapeId === selectedShape.id
        ? drawingEditDrag
        : null;

    const sx = activeDrag ? activeDrag.currSx : selectedCoords?.sx ?? 0;
    const sy = activeDrag ? activeDrag.currSy : selectedCoords?.sy ?? 0;
    const ex = activeDrag ? activeDrag.currEx : selectedCoords?.ex ?? 0;
    const ey = activeDrag ? activeDrag.currEy : selectedCoords?.ey ?? 0;

    const startDrawingDrag = (
      e: ReactPointerEvent<SVGElement>,
      mode: 'start' | 'end' | 'body',
    ) => {
      if (!selectedShape || !selectedCoords || e.button !== 0) return;
      e.stopPropagation();
      e.preventDefault();
      e.currentTarget.setPointerCapture(e.pointerId);
      const pt = pointerToGridPx(e.clientX, e.clientY);
      setDrawingEditDrag({
        shapeId: selectedShape.id,
        mode,
        initSx: selectedCoords.sx,
        initSy: selectedCoords.sy,
        initEx: selectedCoords.ex,
        initEy: selectedCoords.ey,
        startPointerX: pt.x,
        startPointerY: pt.y,
        currSx: selectedCoords.sx,
        currSy: selectedCoords.sy,
        currEx: selectedCoords.ex,
        currEy: selectedCoords.ey,
        isLine: selectedCoords.isLine,
      });
    };

    const handleDrawingDragMove = (e: ReactPointerEvent<SVGElement>) => {
      if (!drawingEditDrag) return;
      const pt = pointerToGridPx(e.clientX, e.clientY);
      const dx = pt.x - drawingEditDrag.startPointerX;
      const dy = pt.y - drawingEditDrag.startPointerY;
      setDrawingEditDrag((prev) => {
        if (!prev) return null;
        if (prev.mode === 'start') {
          return { ...prev, currSx: Math.max(0, pt.x), currSy: Math.max(0, pt.y) };
        }
        if (prev.mode === 'end') {
          return { ...prev, currEx: Math.max(0, pt.x), currEy: Math.max(0, pt.y) };
        }
        return {
          ...prev,
          currSx: Math.max(0, prev.initSx + dx),
          currSy: Math.max(0, prev.initSy + dy),
          currEx: Math.max(0, prev.initEx + dx),
          currEy: Math.max(0, prev.initEy + dy),
        };
      });
    };

    const handleDrawingDragUp = (e: ReactPointerEvent<SVGElement>) => {
      if (!drawingEditDrag || !selectedShape) return;
      try {
        e.currentTarget.releasePointerCapture(e.pointerId);
      } catch {
        // ignore if already released
      }
      const drag = drawingEditDrag;
      setDrawingEditDrag(null);
      if (
        drag.currSx === drag.initSx &&
        drag.currSy === drag.initSy &&
        drag.currEx === drag.initEx &&
        drag.currEy === drag.initEy
      ) {
        return;
      }
      if (!onUpdateDrawingShape) return;

      const minX = Math.min(drag.currSx, drag.currEx);
      const maxX = Math.max(drag.currSx, drag.currEx);
      const minY = Math.min(drag.currSy, drag.currEy);
      const maxY = Math.max(drag.currSy, drag.currEy);

      const fromPt = pxToDrawingCellPoint(
        minX,
        minY,
        rowLayout.offsets,
        colLayout.offsets,
        rowCount,
        colCount,
        defaultRowPx,
        defaultColPx,
        zoom,
      );
      const toPt = pxToDrawingCellPoint(
        maxX,
        maxY,
        rowLayout.offsets,
        colLayout.offsets,
        rowCount,
        colCount,
        defaultRowPx,
        defaultColPx,
        zoom,
      );

      onUpdateDrawingShape(
        selectedShape.id,
        (prev) => ({
          ...prev,
          anchor: {
            type: 'twoCell',
            editAs: 'twoCell',
            from: fromPt,
            to: toPt,
          },
          ...(drag.isLine
            ? {
                flipH: drag.currEx < drag.currSx,
                flipV: drag.currEy < drag.currSy,
              }
            : {}),
        }),
        drag.mode === 'body' ? 'Move shape' : 'Resize line',
      );
    };

    return (
      <>
        {drawingToolMode === 'drawLine' && (
          <div
            data-testid="sheet-draw-line-overlay"
            className="absolute cursor-crosshair"
            style={{
              top: colHeaderH,
              left: rowHeaderW,
              width: contentW,
              height: contentH,
              zIndex: 9,
            }}
            onPointerDown={(e) => {
              if (e.button !== 0) return;
              e.stopPropagation();
              e.preventDefault();
              e.currentTarget.setPointerCapture(e.pointerId);
              const pt = pointerToGridPx(e.clientX, e.clientY);
              setDrawLineDraft({ sx: pt.x, sy: pt.y, ex: pt.x, ey: pt.y });
            }}
            onPointerMove={(e) => {
              if (!drawLineDraft) return;
              const pt = pointerToGridPx(e.clientX, e.clientY);
              setDrawLineDraft((prev) => (prev ? { ...prev, ex: pt.x, ey: pt.y } : null));
            }}
            onPointerUp={(e) => {
              if (!drawLineDraft) return;
              try {
                e.currentTarget.releasePointerCapture(e.pointerId);
              } catch {
                // ignore
              }
              const draftLine = drawLineDraft;
              setDrawLineDraft(null);
              if (Math.hypot(draftLine.ex - draftLine.sx, draftLine.ey - draftLine.sy) < 4) {
                return;
              }
              if (onAddDrawingShape) {
                const newShape = buildLineDrawingShapeFromPoints({
                  id: `shape-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
                  sxPx: draftLine.sx,
                  syPx: draftLine.sy,
                  exPx: draftLine.ex,
                  eyPx: draftLine.ey,
                  rowOffsets: rowLayout.offsets,
                  colOffsets: colLayout.offsets,
                  rowCount,
                  colCount,
                  defaultRowHeightPx: defaultRowPx,
                  defaultColWidthPx: defaultColPx,
                  zoom,
                  color: '#2563EB',
                  widthPt: 1.5,
                  name: `Line ${(worksheet.drawings?.length ?? 0) + 1}`,
                });
                onAddDrawingShape(newShape);
              }
            }}
          >
            {drawLineDraft && (
              <svg
                className="pointer-events-none h-full w-full"
                style={{ overflow: 'visible' }}
              >
                <line
                  x1={drawLineDraft.sx}
                  y1={drawLineDraft.sy}
                  x2={drawLineDraft.ex}
                  y2={drawLineDraft.ey}
                  stroke="#2563EB"
                  strokeWidth={2}
                  strokeDasharray="4 2"
                />
                <circle cx={drawLineDraft.sx} cy={drawLineDraft.sy} r={4} fill="#FFFFFF" stroke="#2563EB" strokeWidth={2} />
                <circle cx={drawLineDraft.ex} cy={drawLineDraft.ey} r={4} fill="#FFFFFF" stroke="#2563EB" strokeWidth={2} />
              </svg>
            )}
          </div>
        )}

        {selectedShape && selectedCoords && (
          <svg
            data-testid="sheet-selected-drawing-overlay"
            className="pointer-events-none absolute"
            style={{
              top: colHeaderH,
              left: rowHeaderW,
              width: contentW,
              height: contentH,
              zIndex: 8,
              overflow: 'visible',
            }}
          >
            {activeDrag && selectedCoords.isLine && (
              <line
                x1={sx}
                y1={sy}
                x2={ex}
                y2={ey}
                stroke="#2563EB"
                strokeWidth={2}
                strokeDasharray="5 3"
              />
            )}
            {selectedCoords.isLine ? (
              <>
                <line
                  x1={sx}
                  y1={sy}
                  x2={ex}
                  y2={ey}
                  stroke="transparent"
                  strokeWidth={14}
                  style={{ pointerEvents: 'auto', cursor: 'move' }}
                  onPointerDown={(e) => startDrawingDrag(e, 'body')}
                  onPointerMove={handleDrawingDragMove}
                  onPointerUp={handleDrawingDragUp}
                  onContextMenu={(e) => {
                    e.preventDefault();
                    e.stopPropagation();
                    onDrawingContextMenu?.(e, selectedShape.id);
                  }}
                />
                <circle
                  data-testid="drawing-handle-start"
                  cx={sx}
                  cy={sy}
                  r={5}
                  fill="#FFFFFF"
                  stroke="#2563EB"
                  strokeWidth={2}
                  style={{ pointerEvents: 'auto', cursor: 'grab' }}
                  onPointerDown={(e) => startDrawingDrag(e, 'start')}
                  onPointerMove={handleDrawingDragMove}
                  onPointerUp={handleDrawingDragUp}
                />
                <circle
                  data-testid="drawing-handle-end"
                  cx={ex}
                  cy={ey}
                  r={5}
                  fill="#FFFFFF"
                  stroke="#2563EB"
                  strokeWidth={2}
                  style={{ pointerEvents: 'auto', cursor: 'grab' }}
                  onPointerDown={(e) => startDrawingDrag(e, 'end')}
                  onPointerMove={handleDrawingDragMove}
                  onPointerUp={handleDrawingDragUp}
                />
              </>
            ) : (
              <rect
                x={Math.min(sx, ex)}
                y={Math.min(sy, ey)}
                width={Math.max(4, Math.abs(ex - sx))}
                height={Math.max(4, Math.abs(ey - sy))}
                fill="transparent"
                stroke="#2563EB"
                strokeWidth={1.5}
                strokeDasharray="4 2"
                style={{ pointerEvents: 'auto', cursor: 'move' }}
                onPointerDown={(e) => startDrawingDrag(e, 'body')}
                onPointerMove={handleDrawingDragMove}
                onPointerUp={handleDrawingDragUp}
                onContextMenu={(e) => {
                  e.preventDefault();
                  e.stopPropagation();
                  onDrawingContextMenu?.(e, selectedShape.id);
                }}
              />
            )}
          </svg>
        )}
      </>
    );
  };

  const renderRangeHighlightBox = (
    range: SRangeRef,
    originTop: number,
    originLeft: number,
    borderStyle: CSSProperties,
    key: string,
  ) => {
    const r = getCellRect(range.startRow, range.startCol, range.endRow, range.endCol);
    if (r.w <= 0 || r.h <= 0) return null;
    return (
      <div
        key={key}
        className="pointer-events-none absolute box-border"
        style={{
          top: originTop + r.y,
          left: originLeft + r.x,
          width: r.w,
          height: r.h,
          ...borderStyle,
        }}
      />
    );
  };

  const renderOverlays = (originTop: number, originLeft: number, isActiveQuadrant: boolean) => {
    const selRect = getCellRect(
      normSelection.startRow,
      normSelection.startCol,
      normSelection.endRow,
      normSelection.endCol,
    );
    const activeMerge = getMergeContainingCell(activeCell.row, activeCell.col, mergeLookup);
    const actRect = activeMerge
      ? getCellRect(activeMerge.startRow, activeMerge.startCol, activeMerge.endRow, activeMerge.endCol)
      : getCellRect(activeCell.row, activeCell.col, activeCell.row, activeCell.col);

    const isSameSheetClipboard =
      clipboard !== null &&
      clipboard.sourceWorkbookId === workbookId &&
      clipboard.sourceSheetId === worksheet.id;

    return (
      <>
        {/* Formula reference highlights */}
        {formulaHighlights.map((span, idx) =>
          renderRangeHighlightBox(
            span.range,
            originTop,
            originLeft,
            {
              border: `2px dashed ${span.color}`,
              backgroundColor: `${span.color}18`,
              zIndex: 12,
            },
            `fref-${idx}-${span.start}`,
          ),
        )}

        {/* Marching ants clipboard border */}
        {isSameSheetClipboard &&
          clipboard &&
          (() => {
            const cr = getCellRect(
              clipboard.sourceRange.startRow,
              clipboard.sourceRange.startCol,
              clipboard.sourceRange.endRow,
              clipboard.sourceRange.endCol,
            );
            return (
              <svg
                className="pointer-events-none absolute"
                style={{
                  top: originTop + cr.y,
                  left: originLeft + cr.x,
                  width: cr.w,
                  height: cr.h,
                  zIndex: 14,
                  overflow: 'visible',
                }}
              >
                <rect
                  x={1}
                  y={1}
                  width={Math.max(0, cr.w - 2)}
                  height={Math.max(0, cr.h - 2)}
                  fill="none"
                  stroke="#217346"
                  strokeWidth={2}
                  strokeDasharray="5 4"
                  style={{ animation: 'tdp-marching-ants 0.6s linear infinite' }}
                />
              </svg>
            );
          })()}

        {/* Fill preview border */}
        {fillPreview &&
          renderRangeHighlightBox(
            fillPreview,
            originTop,
            originLeft,
            {
              border: '2px dashed #217346',
              backgroundColor: 'rgba(33,115,70,0.06)',
              zIndex: 15,
            },
            'fill-preview',
          )}

        {/* Selection range frame */}
        <div
          className="pointer-events-none absolute box-border"
          style={{
            top: originTop + selRect.y,
            left: originLeft + selRect.x,
            width: selRect.w,
            height: selRect.h,
            border: '2px solid #217346',
            backgroundColor:
              selRect.w > actRect.w || selRect.h > actRect.h
                ? 'rgba(33,115,70,0.07)'
                : 'transparent',
            zIndex: 16,
          }}
        />

        {/* Active cell outline inside multi-cell selection */}
        {(selRect.w > actRect.w || selRect.h > actRect.h) && (
          <div
            className="pointer-events-none absolute box-border"
            style={{
              top: originTop + actRect.y,
              left: originLeft + actRect.x,
              width: actRect.w,
              height: actRect.h,
              boxShadow: 'inset 0 0 0 1px #217346',
              zIndex: 16,
            }}
          />
        )}

        {/* Fill handle square at bottom-right of selection */}
        {isActiveQuadrant && !isEditing && (
          <div
            data-testid="sheet-fill-handle"
            title="Drag to fill series, double-click to fill down"
            onMouseDown={handleFillHandleMouseDown}
            onDoubleClick={handleFillHandleDoubleClick}
            className="absolute box-border cursor-crosshair border border-white bg-[#217346]"
            style={{
              top: originTop + selRect.y + selRect.h - 4,
              left: originLeft + selRect.x + selRect.w - 4,
              width: 8,
              height: 8,
              zIndex: 18,
            }}
          />
        )}

        {/* Inline cell editor */}
        {isActiveQuadrant && isEditing && editSource === 'cell' && (
          <div
            className="absolute"
            style={{
              top: originTop + actRect.y,
              left: originLeft + actRect.x,
              minWidth: actRect.w,
              minHeight: actRect.h,
              zIndex: 25,
            }}
          >
            <textarea
              ref={cellEditorRef}
              data-testid="sheet-cell-editor"
              aria-label={`Edit cell ${formatA1(activeCell.row, activeCell.col)}`}
              spellCheck={false}
              value={draft}
              onChange={(e) => {
                setCellAcDismissedFor(null);
                onDraftChange(e.target.value, e.target.selectionStart ?? e.target.value.length);
              }}
              onSelect={(e) => {
                onCaretChange(e.currentTarget.selectionStart ?? draft.length);
              }}
              onKeyDown={(e) => {
                if (cellAcMatches.length > 0) {
                  if (e.key === 'ArrowDown') {
                    e.preventDefault();
                    setCellAcIdx((prev) => (prev + 1) % cellAcMatches.length);
                    return;
                  }
                  if (e.key === 'ArrowUp') {
                    e.preventDefault();
                    setCellAcIdx((prev) => (prev - 1 + cellAcMatches.length) % cellAcMatches.length);
                    return;
                  }
                  if (e.key === 'Tab') {
                    e.preventDefault();
                    acceptCellAutocomplete(cellAcMatches[cellAcIdx] ?? cellAcMatches[0]);
                    return;
                  }
                  if (e.key === 'Escape') {
                    e.preventDefault();
                    e.stopPropagation();
                    if (cellFnToken) {
                      setCellAcDismissedFor(`${cellFnToken.start}:${cellFnToken.prefix}`);
                    }
                    return;
                  }
                }

                if (e.key === 'Enter' && !e.altKey) {
                  e.preventDefault();
                  onCommitEdit(e.shiftKey ? 'up' : 'down');
                  focusGrid();
                } else if (e.key === 'Tab') {
                  e.preventDefault();
                  onCommitEdit(e.shiftKey ? 'left' : 'right');
                  focusGrid();
                } else if (e.key === 'Escape') {
                  e.preventDefault();
                  onCancelEdit();
                  focusGrid();
                }
              }}
              onBlur={() => {
                // Only commit on blur if we aren't actively clicking to insert a formula reference
                if (selectingRef.current?.mode === 'formulaRef') return;
                if (isEditing && editSource === 'cell') {
                  onCommitEdit('none');
                }
              }}
              className="block resize-none border-2 border-[#217346] bg-white px-1 py-0.5 font-mono text-[11px] leading-tight text-[#201F1E] shadow-md outline-none"
              style={{
                width: Math.max(actRect.w, Math.min(360, draft.length * 7 + 28)),
                height: Math.max(actRect.h, 22),
              }}
            />

            {cellAcMatches.length > 0 &&
              cellAcPos &&
              typeof document !== 'undefined' &&
              createPortal(
                <div
                  data-testid="sheet-cell-autocomplete"
                  className="fixed z-[9999] w-[280px] overflow-hidden rounded border border-[#C8C6C4] bg-white shadow-lg"
                  style={{ top: cellAcPos.top, left: cellAcPos.left }}
                >
                  <div className="max-h-[180px] overflow-y-auto py-0.5">
                    {cellAcMatches.map((entry, idx) => (
                      <button
                        key={entry.name}
                        type="button"
                        onMouseDown={(e) => {
                          e.preventDefault();
                          acceptCellAutocomplete(entry);
                        }}
                        onMouseEnter={() => setCellAcIdx(idx)}
                        className={`flex w-full items-center justify-between gap-2 px-2 py-1 text-left font-mono text-[10.5px] ${
                          idx === cellAcIdx
                            ? 'bg-[#E7F2EB] font-semibold text-[#185A36]'
                            : 'text-[#201F1E] hover:bg-[#F3F2F1]'
                        }`}
                      >
                        <span className="truncate">{entry.signature}</span>
                        <span className="shrink-0 text-[9px] font-sans text-[#605E5C]">
                          {entry.category}
                        </span>
                      </button>
                    ))}
                  </div>
                </div>,
                document.body,
              )}
          </div>
        )}
      </>
    );
  };

  const renderColHeaderCell = (colIdx: number, leftPx: number) => {
    const w = colLayout.offsets[colIdx + 1] - colLayout.offsets[colIdx];
    if (w <= 0) return null;
    const isFullColSel = normSelection.startRow === 0 && normSelection.endRow >= rowCount - 1;
    const isFullRowSel = normSelection.startCol === 0 && normSelection.endCol >= colCount - 1;
    const isFullRowOnly = isFullRowSel && !isFullColSel;
    const isHighlighted = !isFullRowOnly && colIdx >= normSelection.startCol && colIdx <= normSelection.endCol;
    return (
      <div
        key={`ch-${colIdx}`}
        data-col-header={colIdx}
        onMouseDown={(e) => handleColHeaderMouseDown(e, colIdx)}
        onContextMenu={(e) => {
          if (!onColHeaderContextMenu) return;
          e.preventDefault();
          e.stopPropagation();
          const isColInFullSel =
            normSelection.startRow === 0 &&
            normSelection.endRow >= rowCount - 1 &&
            colIdx >= normSelection.startCol &&
            colIdx <= normSelection.endCol;
          if (!isColInFullSel) {
            onSelect(
              { row: 0, col: colIdx },
              { startRow: 0, startCol: colIdx, endRow: rowCount - 1, endCol: colIdx },
            );
          }
          onColHeaderContextMenu(e, colIdx);
        }}
        className={`pointer-events-auto absolute top-0 flex items-center justify-center border-r border-b border-[#C8C6C4] text-[11px] font-medium ${
          isHighlighted
            ? 'bg-[#D7ECE0] font-semibold text-[#185A36]'
            : 'bg-[#F3F2F1] text-[#323130] hover:bg-[#E8E6E4]'
        }`}
        style={{ left: leftPx, width: w, height: colHeaderH }}
      >
        <span>{colToLetter(colIdx)}</span>
        <div
          data-col-resize={colIdx}
          title="Drag to resize column, double-click to auto-fit"
          onPointerDown={(e) => startColResize(e, colIdx)}
          onPointerMove={handleResizeMove}
          onPointerUp={finishResize}
          onDoubleClick={(e) => {
            e.stopPropagation();
            const isFullColSel =
              normSelection.startRow === 0 &&
              normSelection.endRow >= rowCount - 1 &&
              colIdx >= normSelection.startCol &&
              colIdx <= normSelection.endCol;
            const cols: number[] = [];
            if (isFullColSel) {
              for (let c = normSelection.startCol; c <= normSelection.endCol; c += 1) cols.push(c);
            } else {
              cols.push(colIdx);
            }
            onAutoFitColumns(cols);
          }}
          className="absolute top-0 -right-[3px] bottom-0 z-10 w-[6px] cursor-col-resize hover:bg-[#217346]/40"
        />
      </div>
    );
  };

  const renderRowHeaderCell = (rowIdx: number, topPx: number) => {
    const h = rowLayout.offsets[rowIdx + 1] - rowLayout.offsets[rowIdx];
    if (h <= 0) return null;
    const isFullColSel = normSelection.startRow === 0 && normSelection.endRow >= rowCount - 1;
    const isFullRowSel = normSelection.startCol === 0 && normSelection.endCol >= colCount - 1;
    const isFullColOnly = isFullColSel && !isFullRowSel;
    const isHighlighted = !isFullColOnly && rowIdx >= normSelection.startRow && rowIdx <= normSelection.endRow;
    return (
      <div
        key={`rh-${rowIdx}`}
        data-row-header={rowIdx}
        onMouseDown={(e) => handleRowHeaderMouseDown(e, rowIdx)}
        onContextMenu={(e) => {
          if (!onRowHeaderContextMenu) return;
          e.preventDefault();
          e.stopPropagation();
          const isRowInFullSel =
            normSelection.startCol === 0 &&
            normSelection.endCol >= colCount - 1 &&
            rowIdx >= normSelection.startRow &&
            rowIdx <= normSelection.endRow;
          if (!isRowInFullSel) {
            onSelect(
              { row: rowIdx, col: 0 },
              { startRow: rowIdx, startCol: 0, endRow: rowIdx, endCol: colCount - 1 },
            );
          }
          onRowHeaderContextMenu(e, rowIdx);
        }}
        className={`pointer-events-auto absolute left-0 flex items-center justify-center border-r border-b border-[#C8C6C4] text-[11px] font-medium tabular-nums ${
          isHighlighted
            ? 'bg-[#D7ECE0] font-semibold text-[#185A36]'
            : 'bg-[#F3F2F1] text-[#323130] hover:bg-[#E8E6E4]'
        }`}
        style={{ top: topPx, width: rowHeaderW, height: h }}
      >
        <span>{rowIdx + 1}</span>
        <div
          data-row-resize={rowIdx}
          title="Drag to resize row, double-click to auto-fit"
          onPointerDown={(e) => startRowResize(e, rowIdx)}
          onPointerMove={handleResizeMove}
          onPointerUp={finishResize}
          onDoubleClick={(e) => {
            e.stopPropagation();
            const isFullRowSel =
              normSelection.startCol === 0 &&
              normSelection.endCol >= colCount - 1 &&
              rowIdx >= normSelection.startRow &&
              rowIdx <= normSelection.endRow;
            const rows: number[] = [];
            if (isFullRowSel) {
              for (let r = normSelection.startRow; r <= normSelection.endRow; r += 1) rows.push(r);
            } else {
              rows.push(rowIdx);
            }
            onAutoFitRows(rows);
          }}
          className="absolute right-0 -bottom-[3px] left-0 z-10 h-[6px] cursor-row-resize hover:bg-[#217346]/40"
        />
      </div>
    );
  };

  // Pre-collect visible scrollable indices
  const visibleRowIndices: number[] = [];
  for (let r = visRows.start; r <= visRows.end; r += 1) visibleRowIndices.push(r);
  const visibleColIndices: number[] = [];
  for (let c = visCols.start; c <= visCols.end; c += 1) visibleColIndices.push(c);

  // Include merged origins that start outside the visible window but span into it
  const extraVisibleMergeOrigins = useMemo(() => {
    const seen = new Set<string>();
    const list: SMergedRange[] = [];
    for (const m of worksheet.merges) {
      if (m.endRow < visRows.start && m.endRow >= frozenRows) continue;
      if (m.startRow > visRows.end) continue;
      if (m.endCol < visCols.start && m.endCol >= frozenCols) continue;
      if (m.startCol > visCols.end) continue;
      if (
        (m.startRow >= frozenRows && m.startRow < visRows.start) ||
        (m.startCol >= frozenCols && m.startCol < visCols.start)
      ) {
        const k = cellKey(m.startRow, m.startCol);
        if (!seen.has(k)) {
          seen.add(k);
          list.push(m);
        }
      }
    }
    return list;
  }, [worksheet.merges, visRows.start, visRows.end, visCols.start, visCols.end, frozenRows, frozenCols]);

  const handlePasteEvent = (e: React.ClipboardEvent<HTMLDivElement>) => {
    if (e.target === cellEditorRef.current) return;
    e.preventDefault();
    const text = e.clipboardData?.getData('text/plain') ?? '';
    const html = e.clipboardData?.getData('text/html') ?? '';
    onPaste({ text, html });
  };

  const handleContainerMouseDownCapture = (e: ReactMouseEvent<HTMLDivElement>) => {
    if (e.button !== 1) return;
    e.preventDefault();
    e.stopPropagation();
    if (!isFocusedPane) {
      onFocusPane?.();
    }
    const el = containerRef.current;
    if (!el) return;
    panDragRef.current = {
      startClientX: e.clientX,
      startClientY: e.clientY,
      startScrollLeft: el.scrollLeft,
      startScrollTop: el.scrollTop,
    };
    setIsPanning(true);
  };

  const handleContainerAuxClick = (e: ReactMouseEvent<HTMLDivElement>) => {
    if (e.button === 1) {
      e.preventDefault();
    }
  };

  const activeInMain = activeCell.row >= frozenRows && activeCell.col >= frozenCols;
  const activeInTop = activeCell.row < frozenRows && activeCell.col >= frozenCols;
  const activeInLeft = activeCell.row >= frozenRows && activeCell.col < frozenCols;
  const activeInTopLeft = activeCell.row < frozenRows && activeCell.col < frozenCols;

  return (
    <div className="relative isolate flex flex-1 overflow-hidden bg-[#E6E6E6]">
      <style>{`@keyframes tdp-marching-ants { to { stroke-dashoffset: -18; } }`}</style>

      {/* Scrollable Virtualized Host */}
      <div
        ref={containerRef}
        tabIndex={0}
        role="grid"
        data-testid="sheet-grid"
        aria-label={`Worksheet ${worksheet.name}`}
        onScroll={handleScroll}
        onMouseDownCapture={handleContainerMouseDownCapture}
        onAuxClick={handleContainerAuxClick}
        onKeyDown={handleGridKeyDown}
        onPaste={handlePasteEvent}
        className={`relative flex-1 overflow-auto bg-[#E6E6E6] outline-none select-none ${
          isPanning ? 'cursor-grabbing' : formatPainterActive ? 'cursor-crosshair' : ''
        }`}
      >
        <div
          style={{
            width: totalW + SHEET_PASTEBOARD_PAD,
            height: totalH + SHEET_PASTEBOARD_PAD,
          }}
        >
          <div
            data-testid="sheet-paper"
            className="relative bg-white shadow-[0_2px_10px_rgba(0,0,0,0.16)]"
            style={{ width: totalW, height: totalH }}
          >
          {/* MAIN SCROLLABLE QUADRANT */}
          <div
            data-testid="sheet-quadrant-main"
            className="absolute"
            style={{
              top: 0,
              left: 0,
              width: totalW,
              height: totalH,
              zIndex: 1,
            }}
          >
            {visibleRowIndices.map((r) => {
              const topPx = colHeaderH + rowLayout.offsets[r];
              return visibleColIndices.map((c) =>
                renderCell(r, c, topPx, rowHeaderW + colLayout.offsets[c], mainBorderLayout),
              );
            })}
            {extraVisibleMergeOrigins
              .filter((m) => m.startRow >= frozenRows && m.startCol >= frozenCols)
              .map((m) =>
                renderCell(
                  m.startRow,
                  m.startCol,
                  colHeaderH + rowLayout.offsets[m.startRow],
                  rowHeaderW + colLayout.offsets[m.startCol],
                  mainBorderLayout,
                ),
              )}
            {renderBorderLayer(mainBorderLayout, colHeaderH, rowHeaderW, 'main')}
            {renderDrawingLayer(mainDrawingLayout, colHeaderH, rowHeaderW, 'main', false)}
            {renderInteractiveDrawingOverlay()}
            {renderOverlays(colHeaderH, rowHeaderW, activeInMain || (!activeInTop && !activeInLeft && !activeInTopLeft))}
          </div>

          {/* TOP STICKY BAND (Column headers + frozen rows) */}
          <div
            className="pointer-events-none"
            style={{
              position: 'sticky',
              top: 0,
              width: totalW,
              height: topBandH,
              zIndex: 30,
              backgroundColor: 'transparent',
            }}
          >
            {/* Scrollable column headers + frozen row cells */}
            <div className="pointer-events-auto absolute inset-0 overflow-hidden" style={{ zIndex: 1 }}>
              {showHeadings &&
                visibleColIndices.map((c) =>
                  renderColHeaderCell(c, rowHeaderW + colLayout.offsets[c]),
                )}
              {frozenRows > 0 &&
                Array.from({ length: frozenRows }, (_, r) =>
                  visibleColIndices.map((c) =>
                    renderCell(
                      r,
                      c,
                      colHeaderH + rowLayout.offsets[r],
                      rowHeaderW + colLayout.offsets[c],
                      topBorderLayout,
                    ),
                  ),
                )}
              {frozenRows > 0 &&
                extraVisibleMergeOrigins
                  .filter((m) => m.startRow < frozenRows && m.startCol >= frozenCols)
                  .map((m) =>
                    renderCell(
                      m.startRow,
                      m.startCol,
                      colHeaderH + rowLayout.offsets[m.startRow],
                      rowHeaderW + colLayout.offsets[m.startCol],
                      topBorderLayout,
                    ),
                  )}
              {frozenRows > 0 && renderBorderLayer(topBorderLayout, colHeaderH, rowHeaderW, 'top')}
              {frozenRows > 0 && renderDrawingLayer(topDrawingLayout, colHeaderH, rowHeaderW, 'top', true)}
              {frozenRows > 0 && renderOverlays(colHeaderH, rowHeaderW, activeInTop)}
              {frozenRows > 0 && (
                <div
                  className="pointer-events-none absolute right-0 left-0 bg-[#8A8886]"
                  style={{ bottom: 0, height: 1, zIndex: 4 }}
                />
              )}
            </div>

            {/* TOP-LEFT STICKY CORNER (Select-All + frozen rows x frozen cols) */}
            <div
              className="pointer-events-auto overflow-hidden bg-[#F3F2F1]"
              style={{
                position: 'sticky',
                left: 0,
                top: 0,
                width: leftBandW,
                height: topBandH,
                zIndex: 40,
              }}
            >
              {showHeadings && (
                <div
                  title="Select all"
                  onMouseDown={(e) => {
                    e.preventDefault();
                    focusGrid();
                    onSelect(
                      { row: 0, col: 0 },
                      { startRow: 0, startCol: 0, endRow: rowCount - 1, endCol: colCount - 1 },
                    );
                  }}
                  className="absolute top-0 left-0 flex cursor-pointer items-end justify-end border-r border-b border-[#C8C6C4] bg-[#F3F2F1] p-1 hover:bg-[#E8E6E4]"
                  style={{ width: rowHeaderW, height: colHeaderH }}
                >
                  <svg width="8" height="8" viewBox="0 0 8 8" className="text-[#8A8886]">
                    <path d="M8 0 L8 8 L0 8 Z" fill="currentColor" />
                  </svg>
                </div>
              )}
              {showHeadings &&
                frozenCols > 0 &&
                Array.from({ length: frozenCols }, (_, c) =>
                  renderColHeaderCell(c, rowHeaderW + colLayout.offsets[c]),
                )}
              {showHeadings &&
                frozenRows > 0 &&
                Array.from({ length: frozenRows }, (_, r) =>
                  renderRowHeaderCell(r, colHeaderH + rowLayout.offsets[r]),
                )}
              {frozenRows > 0 &&
                frozenCols > 0 &&
                Array.from({ length: frozenRows }, (_, r) =>
                  Array.from({ length: frozenCols }, (_, c) =>
                    renderCell(
                      r,
                      c,
                      colHeaderH + rowLayout.offsets[r],
                      rowHeaderW + colLayout.offsets[c],
                      topLeftBorderLayout,
                    ),
                  ),
                )}
              {frozenRows > 0 &&
                frozenCols > 0 &&
                renderBorderLayer(topLeftBorderLayout, colHeaderH, rowHeaderW, 'topLeft')}
              {frozenRows > 0 &&
                frozenCols > 0 &&
                renderDrawingLayer(topLeftDrawingLayout, colHeaderH, rowHeaderW, 'topLeft', true)}
              {frozenRows > 0 &&
                frozenCols > 0 &&
                renderOverlays(colHeaderH, rowHeaderW, activeInTopLeft)}
              {frozenRows > 0 && (
                <div
                  className="pointer-events-none absolute right-0 left-0 bg-[#8A8886]"
                  style={{ bottom: 0, height: 1, zIndex: 4 }}
                />
              )}
              {frozenCols > 0 && (
                <div
                  className="pointer-events-none absolute top-0 right-0 bottom-0 bg-[#8A8886]"
                  style={{ width: 1, zIndex: 4 }}
                />
              )}
            </div>
          </div>

          {/* LEFT STICKY BAND (Row headers + frozen cols for scrollable rows) */}
          <div
            className="pointer-events-auto bg-[#F3F2F1]"
            style={{
              position: 'sticky',
              left: 0,
              width: leftBandW,
              height: Math.max(0, totalH - topBandH),
              zIndex: 20,
              overflow: 'hidden',
            }}
          >
            {showHeadings &&
              visibleRowIndices.map((r) =>
                renderRowHeaderCell(r, rowLayout.offsets[r] - frozenH),
              )}
            {frozenCols > 0 &&
              visibleRowIndices.map((r) =>
                Array.from({ length: frozenCols }, (_, c) =>
                  renderCell(
                    r,
                    c,
                    rowLayout.offsets[r] - frozenH,
                    rowHeaderW + colLayout.offsets[c],
                    leftBorderLayout,
                  ),
                ),
              )}
            {frozenCols > 0 &&
              extraVisibleMergeOrigins
                .filter((m) => m.startRow >= frozenRows && m.startCol < frozenCols)
                .map((m) =>
                  renderCell(
                    m.startRow,
                    m.startCol,
                    rowLayout.offsets[m.startRow] - frozenH,
                    rowHeaderW + colLayout.offsets[m.startCol],
                    leftBorderLayout,
                  ),
                )}
            {frozenCols > 0 && renderBorderLayer(leftBorderLayout, -frozenH, rowHeaderW, 'left')}
            {frozenCols > 0 && renderDrawingLayer(leftDrawingLayout, -frozenH, rowHeaderW, 'left', true)}
            {frozenCols > 0 && renderOverlays(-frozenH, rowHeaderW, activeInLeft)}
            {frozenCols > 0 && (
              <div
                className="pointer-events-none absolute top-0 right-0 bottom-0 bg-[#8A8886]"
                style={{ width: 1, zIndex: 4 }}
              />
            )}
          </div>
          </div>
        </div>
      </div>

      {/* Live Resize Guide & Dimension Readout Tooltip */}
      {resizeDrag && (
        <div className="pointer-events-none absolute inset-0 z-50 overflow-hidden">
          {resizeDrag.axis === 'col' ? (
            <div
              className="absolute top-0 bottom-0 w-[2px] bg-[#217346]"
              style={{ left: resizeDrag.guideOffsetPx }}
            />
          ) : (
            <div
              className="absolute right-0 left-0 h-[2px] bg-[#217346]"
              style={{ top: resizeDrag.guideOffsetPx }}
            />
          )}
          <div
            data-testid="sheet-resize-tooltip"
            className="absolute rounded border border-[#217346]/40 bg-[#185A36] px-2 py-0.5 text-[10.5px] font-medium whitespace-nowrap text-white shadow"
            style={{
              left: Math.min(viewport.width - 140, Math.max(8, resizeDrag.tooltipX)),
              top: Math.min(viewport.height - 28, Math.max(8, resizeDrag.tooltipY)),
            }}
          >
            {resizeDrag.axis === 'col'
              ? `Width: ${pxToColWidthUnits(resizeDrag.currentSizePx, zoom).toFixed(1)} (${resizeDrag.currentSizePx} px)`
              : `Height: ${pxToRowHeightPt(resizeDrag.currentSizePx, zoom).toFixed(1)} pt (${resizeDrag.currentSizePx} px)`}
          </div>
        </div>
      )}

      {/* Portaled AutoFilter Column Popover */}
      {filterPopover &&
        typeof document !== 'undefined' &&
        createPortal(
          (() => {
            const q = filterPopover.search.trim().toLowerCase();
            const filteredValues = q
              ? filterPopover.values.filter((v) =>
                  (v === BLANK_FILTER_TOKEN ? '(blanks)' : v).toLowerCase().includes(q),
                )
              : filterPopover.values;
            const allSelected =
              filterPopover.values.length > 0 &&
              filterPopover.values.every((v) => filterPopover.selected.has(v));
            return (
              <div
                ref={filterPopoverRef}
                data-testid="sheet-autofilter-popover"
                className="fixed z-[9999] w-[220px] rounded border border-[#C8C6C4] bg-white p-2 text-[11px] text-[#201F1E] shadow-[0_8px_24px_rgba(0,0,0,0.16)]"
                style={{ left: filterPopover.left, top: filterPopover.top }}
              >
                <div className="mb-1.5 flex items-center justify-between border-b border-[#EDEBE9] pb-1">
                  <span className="font-semibold text-[#185A36]">
                    Filter Column {colToLetter(filterPopover.col)}
                  </span>
                  <button
                    type="button"
                    onClick={() => setFilterPopover(null)}
                    className="rounded p-0.5 text-[#605E5C] hover:bg-[#E1DFDD]"
                  >
                    <X className="h-3 w-3" />
                  </button>
                </div>
                <div className="mb-1.5 space-y-0.5">
                  <button
                    type="button"
                    onClick={() => {
                      onSortAutoFilter?.(filterPopover.col, 'asc');
                      setFilterPopover(null);
                    }}
                    className="flex w-full items-center gap-2 rounded px-1.5 py-1 text-left hover:bg-[#E7F2EB]"
                  >
                    <ArrowUpAZ className="h-3.5 w-3.5 text-[#217346]" />
                    Sort A to Z
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      onSortAutoFilter?.(filterPopover.col, 'desc');
                      setFilterPopover(null);
                    }}
                    className="flex w-full items-center gap-2 rounded px-1.5 py-1 text-left hover:bg-[#E7F2EB]"
                  >
                    <ArrowDownZA className="h-3.5 w-3.5 text-[#217346]" />
                    Sort Z to A
                  </button>
                </div>
                <div className="my-1 border-t border-[#EDEBE9]" />
                <button
                  type="button"
                  onClick={() => {
                    onSetAutoFilterColumn?.(filterPopover.col, undefined);
                    setFilterPopover(null);
                  }}
                  className="mb-1.5 w-full rounded px-1.5 py-1 text-left text-[10.5px] text-[#217346] hover:bg-[#E7F2EB]"
                >
                  Clear Filter from {colToLetter(filterPopover.col)}
                </button>
                <input
                  type="text"
                  value={filterPopover.search}
                  onChange={(e) =>
                    setFilterPopover((prev) => (prev ? { ...prev, search: e.target.value } : null))
                  }
                  placeholder="Search values..."
                  className="mb-1.5 w-full rounded border border-[#C8C6C4] px-2 py-1 text-[11px] focus:border-[#217346] focus:outline-none"
                />
                <div className="max-h-[140px] overflow-y-auto rounded border border-[#EDEBE9] p-1">
                  <label className="flex cursor-pointer items-center gap-1.5 rounded px-1 py-0.5 font-medium hover:bg-[#F3F2F1]">
                    <input
                      type="checkbox"
                      checked={allSelected}
                      onChange={(e) => {
                        const checked = e.target.checked;
                        setFilterPopover((prev) => {
                          if (!prev) return null;
                          const next = checked ? new Set(prev.values) : new Set<string>();
                          return { ...prev, selected: next };
                        });
                      }}
                      className="accent-[#217346]"
                    />
                    <span>(Select All)</span>
                  </label>
                  {filteredValues.map((token) => (
                    <label
                      key={token || '__empty__'}
                      className="flex cursor-pointer items-center gap-1.5 rounded px-1 py-0.5 hover:bg-[#F3F2F1]"
                    >
                      <input
                        type="checkbox"
                        checked={filterPopover.selected.has(token)}
                        onChange={(e) => {
                          const checked = e.target.checked;
                          setFilterPopover((prev) => {
                            if (!prev) return null;
                            const next = new Set(prev.selected);
                            if (checked) next.add(token);
                            else next.delete(token);
                            return { ...prev, selected: next };
                          });
                        }}
                        className="accent-[#217346]"
                      />
                      <span className="truncate">
                        {token === BLANK_FILTER_TOKEN ? '(Blanks)' : token}
                      </span>
                    </label>
                  ))}
                  {filteredValues.length === 0 && (
                    <div className="px-1 py-1 text-[10px] text-[#8A8886]">No matching values</div>
                  )}
                </div>
                <div className="mt-2 flex justify-end gap-1.5">
                  <button
                    type="button"
                    onClick={() => setFilterPopover(null)}
                    className="rounded border border-[#C8C6C4] px-2 py-0.5 hover:bg-[#F3F2F1]"
                  >
                    Cancel
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      const all =
                        filterPopover.values.length > 0 &&
                        filterPopover.values.every((v) => filterPopover.selected.has(v));
                      if (all) {
                        onSetAutoFilterColumn?.(filterPopover.col, undefined);
                      } else {
                        onSetAutoFilterColumn?.(filterPopover.col, {
                          allowedValues: Array.from(filterPopover.selected),
                        });
                      }
                      setFilterPopover(null);
                    }}
                    className="rounded bg-[#217346] px-2.5 py-0.5 font-medium text-white hover:bg-[#185A36]"
                  >
                    Apply
                  </button>
                </div>
              </div>
            );
          })(),
          document.body,
        )}
    </div>
  );
}
