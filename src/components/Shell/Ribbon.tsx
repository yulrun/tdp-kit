import { useEffect, useRef, useState, type ReactNode } from 'react';
import {
  AlertTriangle,
  AlignCenter,
  AlignCenterHorizontal,
  AlignCenterVertical,
  AlignEndHorizontal,
  AlignEndVertical,
  AlignHorizontalSpaceAround,
  AlignJustify,
  AlignLeft,
  AlignRight,
  AlignStartHorizontal,
  AlignStartVertical,
  AlignVerticalJustifyCenter,
  AlignVerticalJustifyEnd,
  AlignVerticalJustifyStart,
  AlignVerticalSpaceAround,
  ArrowDownToLine,
  ArrowUpToLine,
  Bold,
  BoxSelect,
  CheckCircle2,
  ChevronDown,
  Circle,
  ClipboardList,
  ClipboardPaste,
  Combine,
  Copy,
  Crosshair,
  Download,
  FilePlus2,
  FileSpreadsheet,
  FlipHorizontal2,
  FlipVertical2,
  Frame,
  GitCommitHorizontal,
  Grid3x3,
  Group,
  Highlighter,
  Image as ImageIcon,
  Italic,
  Layers,
  LayoutGrid,
  Link2,
  Lock,
  Magnet,
  Maximize2,
  MessageSquarePlus,
  Minus,
  MousePointer2,
  PaintBucket,
  Paintbrush,
  Palette,
  PanelLeft,
  PanelRight,
  PenLine,
  PenTool,
  Printer,
  RotateCcw,
  RotateCw,
  Ruler,
  Scissors,
  SlidersHorizontal,
  Sparkles,
  Spline,
  Square,
  StickyNote,
  Table2,
  Trash2,
  Type,
  Underline,
  Ungroup,
  Unlink,
  Upload,
} from 'lucide-react';
import { isDimensionShape } from '@/core/document/dimensions';
import {
  createCell,
  createShape,
  getNextShapeId,
  SHAPE_STYLE_PRESETS,
  VISIO_STANDARD_COLORS,
} from '@/core/document/factory';
import { exportDocumentToPdf } from '@/core/formats/print/pdfExport';
import {
  PAPER_SIZES,
  resolvePaperKindForSize,
  type PaperSizeId,
} from '@/core/formats/print/tiling';
import type { RouteStyle } from '@/core/routing/connectorRouter';
import {
  resolveEffectiveSections,
  resolveShapeCell,
} from '@/core/shapesheet/inheritance';
import { getCharStyleSummaryAtRange } from '@/core/shapesheet/richText';
import { ColorPalettePicker } from './ColorPalettePicker';
import {
  RibbonBody,
  RibbonColorButton,
  RibbonDivider,
  RibbonGroup,
  RibbonLargeButton,
  RibbonMiniButton,
  RibbonPopover,
  RibbonShowToggle,
  RibbonSmallButton,
  RibbonTabStrip,
  type UnifiedRibbonTabId,
} from './RibbonPrimitives';
import {
  useEditorStore,
  type AlignMode,
  type BatchShapeCellPatch,
  type DistributeMode,
  type TextDirectionMode,
} from '@/store/useEditorStore';
import { useSheetStore } from '@/store/useSheetStore';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';
import { triggerFallbackDownload } from '@/utils/fileSystemAccess';
import { SHELL_THEME_CLASSES, resolveShellTheme } from '@/utils/shellTheme';
import type { ActiveTool, VDocument, VRow, VShape } from '@/types/visio';

const PT_TO_IN = 1 / 72;

type PopoverId =
  | 'shapes'
  | 'fontColor'
  | 'textBkgnd'
  | 'fill'
  | 'line'
  | 'effects'
  | 'align'
  | 'distribute'
  | 'hyperlink'
  | 'size'
  | 'backgrounds'
  | 'callout'
  | 'textDirection';

interface ActivePopoverState {
  id: PopoverId;
  rect: DOMRect;
}

const QUICK_STYLES = SHAPE_STYLE_PRESETS;

const FONT_SIZES_PT: readonly number[] = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48];

const LINE_WEIGHTS_PT: readonly number[] = [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6];

const DASH_PRESETS: ReadonlyArray<{ pattern: number; label: string; dasharray?: string }> = [
  { pattern: 1, label: 'Solid' },
  { pattern: 2, label: 'Dash', dasharray: '6 3' },
  { pattern: 9, label: 'Short Dash', dasharray: '4 2.5' },
  { pattern: 23, label: 'Fine Dash', dasharray: '2.5 2' },
  { pattern: 3, label: 'Dot', dasharray: '1.5 3' },
  { pattern: 4, label: 'Dash-Dot', dasharray: '6 2.5 1.5 2.5' },
];

const ARROW_PRESETS: ReadonlyArray<{
  label: string;
  begin: number;
  end: number;
}> = [
  { label: 'None', begin: 0, end: 0 },
  { label: 'End Triangle', begin: 0, end: 4 },
  { label: 'Both Triangles', begin: 4, end: 4 },
  { label: 'Stealth', begin: 0, end: 5 },
  { label: 'Circle', begin: 0, end: 10 },
  { label: 'Diamond', begin: 0, end: 12 },
];

const ROUNDING_PRESETS_IN: ReadonlyArray<{ value: number; label: string }> = [
  { value: 0, label: '0 in' },
  { value: 0.06, label: '0.06"' },
  { value: 0.125, label: '0.125"' },
  { value: 0.25, label: '0.25"' },
  { value: 0.375, label: '0.375"' },
  { value: 0.5, label: '0.5"' },
];

const LINE_JUMP_PRESETS: ReadonlyArray<{
  id: 'arc' | 'gap' | 'none';
  label: string;
}> = [
  { id: 'arc', label: "Arc ('u' bump)" },
  { id: 'gap', label: 'Gap' },
  { id: 'none', label: 'None' },
];

const TRANSPARENCY_PRESETS: readonly number[] = [0, 25, 50, 75];

const SHADOW_PRESETS: ReadonlyArray<{
  id: string;
  label: string;
  pattern: number;
  type: number;
  offsetX: number;
  offsetY: number;
  blur: number;
}> = [
  { id: 'none', label: 'No Shadow', pattern: 0, type: 0, offsetX: 0, offsetY: 0, blur: 0 },
  { id: 'drop', label: 'Drop Shadow', pattern: 1, type: 1, offsetX: 0.04, offsetY: -0.04, blur: 0.04 },
  {
    id: 'elevated',
    label: 'Soft Elevated',
    pattern: 1,
    type: 1,
    offsetX: 0.03,
    offsetY: -0.06,
    blur: 0.09,
  },
  {
    id: 'topLeft',
    label: 'Top-Left Shadow',
    pattern: 1,
    type: 1,
    offsetX: -0.04,
    offsetY: 0.04,
    blur: 0.05,
  },
];

const SHADOW_SWATCHES: readonly string[] = ['#000000', '#1E293B', '#2B579A', '#64748B', '#B45309'];

const DRAW_SHAPE_TOOLS: ReadonlyArray<{
  tool: ActiveTool;
  label: string;
  shortLabel: string;
  shortcut?: string;
  icon: ReactNode;
}> = [
  { tool: 'rectangle', label: 'Rectangle', shortLabel: 'Rect', shortcut: 'Ctrl+8', icon: <Square className="h-3.5 w-3.5" /> },
  { tool: 'ellipse', label: 'Ellipse', shortLabel: 'Ellipse', shortcut: 'Ctrl+9', icon: <Circle className="h-3.5 w-3.5" /> },
  { tool: 'line', label: 'Line', shortLabel: 'Line', shortcut: 'Ctrl+6', icon: <Minus className="h-3.5 w-3.5" /> },
  { tool: 'arc', label: 'Arc', shortLabel: 'Arc', icon: <Spline className="h-3.5 w-3.5" /> },
  { tool: 'freeform', label: 'Freeform', shortLabel: 'Free', icon: <PenTool className="h-3.5 w-3.5" /> },
];

const PAPER_PRESET_IDS: readonly PaperSizeId[] = ['letter', 'legal', 'tabloid', 'a4', 'a3', 'archD'];

const CONNECTOR_STYLES: ReadonlyArray<{ id: RouteStyle; label: string }> = [
  { id: 'orthogonal', label: 'Orthogonal' },
  { id: 'straight', label: 'Straight' },
  { id: 'curved', label: 'Curved' },
];

function findShapeRecursive(shapes: readonly VShape[], id: number): VShape | undefined {
  for (const s of shapes) {
    if (s.id === id) return s;
    if (s.shapes.length > 0) {
      const found = findShapeRecursive(s.shapes, id);
      if (found) return found;
    }
  }
  return undefined;
}

function hexToRgbFormula(hex: string): string {
  const cleaned = hex.trim();
  const m6 = /^#([0-9a-fA-F]{6})$/.exec(cleaned);
  if (m6) {
    const v = m6[1];
    return `RGB(${parseInt(v.slice(0, 2), 16)},${parseInt(v.slice(2, 4), 16)},${parseInt(v.slice(4, 6), 16)})`;
  }
  const m3 = /^#([0-9a-fA-F]{3})$/.exec(cleaned);
  if (m3) {
    const v = m3[1];
    return `RGB(${parseInt(v[0] + v[0], 16)},${parseInt(v[1] + v[1], 16)},${parseInt(v[2] + v[2], 16)})`;
  }
  return cleaned;
}

function rgbToHex(r: number, g: number, b: number): string {
  const clamp = (n: number) => Math.max(0, Math.min(255, Math.round(n)));
  return `#${clamp(r).toString(16).padStart(2, '0')}${clamp(g).toString(16).padStart(2, '0')}${clamp(b).toString(16).padStart(2, '0')}`.toUpperCase();
}

function resolveHexColor(
  raw: string | undefined,
  colors: Record<number, string>,
  fallback: string,
): string {
  if (!raw) return fallback;
  const trimmed = raw.trim();
  if (!trimmed || trimmed.toLowerCase() === 'none') return fallback;
  if (/^#[0-9a-f]{6}$/i.test(trimmed)) return trimmed.toUpperCase();
  if (/^#[0-9a-f]{3}$/i.test(trimmed)) {
    const [, r, g, b] = trimmed;
    return `#${r}${r}${g}${g}${b}${b}`.toUpperCase();
  }
  const rgbMatch = /^RGB\s*\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)$/i.exec(trimmed);
  if (rgbMatch) {
    return rgbToHex(Number(rgbMatch[1]), Number(rgbMatch[2]), Number(rgbMatch[3]));
  }
  const idx = Number(trimmed);
  if (Number.isInteger(idx) && idx >= 0 && colors[idx]) {
    return resolveHexColor(colors[idx], colors, fallback);
  }
  return fallback;
}

function parseNumericCell(value: string | undefined, numericValue: number | undefined, fallback: number): number {
  if (typeof numericValue === 'number' && Number.isFinite(numericValue)) return numericValue;
  if (value !== undefined && value.trim() !== '') {
    const parsed = Number(value);
    if (Number.isFinite(parsed)) return parsed;
  }
  return fallback;
}

function isDrawShapeTool(tool: ActiveTool): boolean {
  return (
    tool === 'rectangle' ||
    tool === 'ellipse' ||
    tool === 'line' ||
    tool === 'arc' ||
    tool === 'freeform'
  );
}

function shapeHasVisibleLine(doc: VDocument, shape: VShape): boolean {
  const resolvedLinePattern = resolveShapeCell(doc, shape, 'LinePattern');
  const linePattern = parseNumericCell(
    resolvedLinePattern?.cell.value,
    resolvedLinePattern?.cell.numericValue,
    1,
  );
  if (Math.round(linePattern) === 0) return false;

  const resolvedLineWeight = resolveShapeCell(doc, shape, 'LineWeight');
  const lineWeight = parseNumericCell(
    resolvedLineWeight?.cell.value,
    resolvedLineWeight?.cell.numericValue,
    0.75 * PT_TO_IN,
  );
  if (lineWeight <= 0) return false;

  const effectiveSections = resolveEffectiveSections(doc, shape);
  const geomSections = Object.entries(effectiveSections)
    .filter(
      ([key, entry]) =>
        key === 'Geometry' ||
        key.startsWith('Geometry:') ||
        entry.section.name === 'Geometry',
    )
    .map(([, entry]) => entry.section);
  if (geomSections.length > 0) {
    const allNoLine = geomSections.every((sec) => {
      const noLineCell = sec.cells.NoLine;
      if (!noLineCell) return false;
      const val = noLineCell.numericValue ?? Number(noLineCell.value);
      if (Number.isFinite(val)) return val !== 0;
      return noLineCell.value.trim().toLowerCase() === 'true';
    });
    if (allNoLine) return false;
  }

  return true;
}

export function Ribbon() {
  const hasOpenDocument = useEditorStore((s) => s.hasOpenDocument);
  const hasOpenWorkbook = useSheetStore((s) => s.hasOpenWorkbook);
  const activeMode = useWorkspaceStore((s) => s.activeMode);
  const layoutMode = useWorkspaceStore((s) => s.layoutMode);
  const shellTheme = resolveShellTheme({
    hasOpenVisio: hasOpenDocument,
    hasOpenWorkbook,
    activeMode,
    layoutMode,
  });
  const theme = SHELL_THEME_CLASSES[shellTheme];
  const activeTab = useEditorStore((s) => s.activeRibbonTab);
  const setActiveTab = useEditorStore((s) => s.setActiveRibbonTab);
  const setShowBackstage = useEditorStore((s) => s.setShowBackstage);
  const activeTool = useEditorStore((s) => s.activeTool);
  const setActiveTool = useEditorStore((s) => s.setActiveTool);

  const doc = useEditorStore((s) => s.doc);
  const activePageId = useEditorStore((s) => s.activePageId);
  const selectedShapeIds = useEditorStore((s) => s.selectedShapeIds);

  const beginTransaction = useEditorStore((s) => s.beginTransaction);
  const commitTransaction = useEditorStore((s) => s.commitTransaction);

  const clipboard = useEditorStore((s) => s.clipboard);
  const copySelectedShapes = useEditorStore((s) => s.copySelectedShapes);
  const cutSelectedShapes = useEditorStore((s) => s.cutSelectedShapes);
  const pasteShapes = useEditorStore((s) => s.pasteShapes);
  const formatPainterStyle = useEditorStore((s) => s.formatPainterStyle);
  const startFormatPainter = useEditorStore((s) => s.startFormatPainter);
  const cancelFormatPainter = useEditorStore((s) => s.cancelFormatPainter);

  const batchUpdateShapeCells = useEditorStore((s) => s.batchUpdateShapeCells);
  const editingTextShapeId = useEditorStore((s) => s.editingTextShapeId);
  const activeTextSelection = useEditorStore((s) => s.activeTextSelection);
  const formatShapeTextRange = useEditorStore((s) => s.formatShapeTextRange);
  const setSelectedTextDirection = useEditorStore((s) => s.setSelectedTextDirection);
  const setSelectedTextBackground = useEditorStore((s) => s.setSelectedTextBackground);
  const updatePageCell = useEditorStore((s) => s.updatePageCell);
  const setPageBackground = useEditorStore((s) => s.setPageBackground);
  const addSectionRow = useEditorStore((s) => s.addSectionRow);
  const insertImageShape = useEditorStore((s) => s.insertImageShape);
  const alignSelectedShapes = useEditorStore((s) => s.alignSelectedShapes);
  const distributeSelectedShapes = useEditorStore((s) => s.distributeSelectedShapes);
  const reorderSelectedShapes = useEditorStore((s) => s.reorderSelectedShapes);
  const groupSelectedShapes = useEditorStore((s) => s.groupSelectedShapes);
  const ungroupSelectedShapes = useEditorStore((s) => s.ungroupSelectedShapes);
  const rotateSelectedShapes90 = useEditorStore((s) => s.rotateSelectedShapes90);
  const flipSelectedShapes = useEditorStore((s) => s.flipSelectedShapes);

  const addPage = useEditorStore((s) => s.addPage);
  const sanitizeStencilColouring = useEditorStore((s) => s.sanitizeStencilColouring);
  const sanitizeOpenStencilsColouring = useEditorStore((s) => s.sanitizeOpenStencilsColouring);
  const clearMasterLinking = useEditorStore((s) => s.clearMasterLinking);
  const [confirmClearMastersOpen, setConfirmClearMastersOpen] = useState(false);
  const recolorShapesByStyle = useEditorStore((s) => s.recolorShapesByStyle);
  const removeShapesByStyle = useEditorStore((s) => s.removeShapesByStyle);
  const [recolorFrom, setRecolorFrom] = useState<string>(QUICK_STYLES[1].label);
  const [recolorTo, setRecolorTo] = useState<string>(QUICK_STYLES[0].label);
  const [removeStyleLabel, setRemoveStyleLabel] = useState<string>(QUICK_STYLES[3].label);
  const addShape = useEditorStore((s) => s.addShape);
  const addShapeDataRow = useEditorStore((s) => s.addShapeDataRow);
  const stencils = useEditorStore((s) => s.stencils);
  const dropMaster = useEditorStore((s) => s.dropMaster);

  const applyQuickStyle = useEditorStore((s) => s.applyQuickStyle);
  const connectorStyle = useEditorStore((s) => s.connectorStyle);
  const setConnectorStyle = useEditorStore((s) => s.setConnectorStyle);
  const reLayoutActivePage = useEditorStore((s) => s.reLayoutActivePage);

  const importShapeDataCsv = useEditorStore((s) => s.importShapeDataCsv);
  const validateDiagram = useEditorStore((s) => s.validateDiagram);
  const applyBooleanOp = useEditorStore((s) => s.applyBooleanOp);

  const showRulers = useEditorStore((s) => s.showRulers);
  const showGrid = useEditorStore((s) => s.showGrid);
  const showGuides = useEditorStore((s) => s.showGuides);
  const showPageBreaks = useEditorStore((s) => s.showPageBreaks);
  const showPageMargins = useEditorStore((s) => s.showPageMargins);
  const showConnectionPoints = useEditorStore((s) => s.showConnectionPoints);
  const showStencilPane = useEditorStore((s) => s.showStencilPane);
  const showInspectorPane = useEditorStore((s) => s.showInspectorPane);
  const showRibbon = useEditorStore((s) => s.showRibbon);
  const showShapeSheet = useEditorStore((s) => s.showShapeSheet);
  const toggleViewOption = useEditorStore((s) => s.toggleViewOption);
  const setActiveInspectorTab = useEditorStore((s) => s.setActiveInspectorTab);
  const setDialogOpen = useEditorStore((s) => s.setDialogOpen);
  const setStatusMessage = useEditorStore((s) => s.setStatusMessage);

  const [popover, setPopover] = useState<ActivePopoverState | null>(null);
  const [pdfExporting, setPdfExporting] = useState(false);
  const [hyperlinkAddress, setHyperlinkAddress] = useState('');
  const [hyperlinkDesc, setHyperlinkDesc] = useState('');
  const [customTextAngle, setCustomTextAngle] = useState('0');

  const navRef = useRef<HTMLElement>(null);
  const popoverRef = useRef<HTMLDivElement>(null);
  const csvInputRef = useRef<HTMLInputElement>(null);
  const imageInputRef = useRef<HTMLInputElement>(null);

  const closePopover = () => setPopover(null);

  const togglePopover = (id: PopoverId, el: HTMLElement) => {
    const rect = el.getBoundingClientRect();
    setPopover((prev) => (prev?.id === id ? null : { id, rect }));
  };

  useEffect(() => {
    if (!popover) return;
    const onMouseDown = (e: MouseEvent) => {
      const target = e.target as Node;
      if (popoverRef.current?.contains(target)) return;
      if (target instanceof Element && target.closest('[data-ribbon-trigger="true"]')) return;
      setPopover(null);
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setPopover(null);
      }
    };
    const onScroll = (e: Event) => {
      if (e.target instanceof Node && popoverRef.current?.contains(e.target)) return;
      setPopover(null);
    };
    const onResize = () => setPopover(null);

    window.addEventListener('mousedown', onMouseDown);
    window.addEventListener('keydown', onKeyDown);
    window.addEventListener('scroll', onScroll, true);
    window.addEventListener('resize', onResize);
    return () => {
      window.removeEventListener('mousedown', onMouseDown);
      window.removeEventListener('keydown', onKeyDown);
      window.removeEventListener('scroll', onScroll, true);
      window.removeEventListener('resize', onResize);
    };
  }, [popover]);

  useEffect(() => {
    setPopover(null);
  }, [activeTab]);

  const activePage = doc.pages.find((p) => p.id === activePageId) ?? doc.pages[0];
  const primaryShape =
    selectedShapeIds.length > 0 && activePage
      ? findShapeRecursive(activePage.shapes, selectedShapeIds[0])
      : undefined;
  const hasSelection = selectedShapeIds.length > 0;
  const hasMultiSelection = selectedShapeIds.length >= 2;
  const hasActiveRangeSelection =
    editingTextShapeId !== null &&
    activeTextSelection !== null &&
    activeTextSelection.shapeId === editingTextShapeId;

  const activeRangeSummary =
    hasActiveRangeSelection && primaryShape && primaryShape.id === activeTextSelection.shapeId
      ? getCharStyleSummaryAtRange(
          doc,
          primaryShape,
          activeTextSelection.start,
          activeTextSelection.end,
        )
      : null;

  // Read inherited / local display values via resolveShapeCell (or active selection range)
  const resolvedFontId = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'Font', 'Character', 0)
    : undefined;
  const currentFontId = activeRangeSummary
    ? activeRangeSummary.fontId
    : Math.round(
        parseNumericCell(resolvedFontId?.cell.value, resolvedFontId?.cell.numericValue, 0),
      );

  const resolvedFontSize = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'Size', 'Character', 0)
    : undefined;
  const currentFontSizeIn = parseNumericCell(
    resolvedFontSize?.cell.value,
    resolvedFontSize?.cell.numericValue,
    12 * PT_TO_IN,
  );
  const currentFontSizePt = activeRangeSummary
    ? Math.max(1, Math.round(activeRangeSummary.sizePt))
    : Math.max(1, Math.round(currentFontSizeIn * 72));

  const resolvedCharStyle = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'Style', 'Character', 0)
    : undefined;
  const currentCharStyleBits = activeRangeSummary
    ? activeRangeSummary.styleBits
    : Math.round(
        parseNumericCell(resolvedCharStyle?.cell.value, resolvedCharStyle?.cell.numericValue, 0),
      );

  const resolvedTextColor = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'Color', 'Character', 0)
    : undefined;
  const currentTextColor = activeRangeSummary
    ? activeRangeSummary.color
    : resolveHexColor(
        resolvedTextColor?.cell.value,
        doc.colors,
        '#1E293B',
      );

  const resolvedVertAlign = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'VerticalAlign')
    : undefined;
  const currentVertAlign = Math.round(
    parseNumericCell(resolvedVertAlign?.cell.value, resolvedVertAlign?.cell.numericValue, 1),
  );

  const resolvedHorzAlign = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'HorzAlign', 'Paragraph', 0)
    : undefined;
  const currentHorzAlign = Math.round(
    parseNumericCell(resolvedHorzAlign?.cell.value, resolvedHorzAlign?.cell.numericValue, 1),
  );

  const isPrimaryOneD = primaryShape
    ? Math.round(
        parseNumericCell(
          primaryShape.sheet.cells.ObjType?.value,
          primaryShape.sheet.cells.ObjType?.numericValue,
          1,
        ),
      ) === 2 || isDimensionShape(primaryShape)
    : false;

  const isPrimaryConnector = primaryShape
    ? isPrimaryOneD || primaryShape.sheet.cells.BeginX !== undefined
    : false;
  const resolvedTextBkgnd = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'TextBkgnd')
    : undefined;
  const currentTextBkgnd: string | null = (() => {
    if (!primaryShape) return null;
    if (!resolvedTextBkgnd || resolvedTextBkgnd.origin === 'default') {
      return isPrimaryConnector ? '#FFFFFF' : null;
    }
    const raw = resolvedTextBkgnd.cell.value?.trim() ?? '';
    const lower = raw.toLowerCase();
    if (!raw || raw === '0' || lower === 'none' || lower === 'transparent') {
      return null;
    }
    if (lower === 'themed' || lower === 'inh') {
      return isPrimaryConnector ? '#FFFFFF' : null;
    }
    if (/^\d+$/.test(raw)) {
      const idx = Number(raw);
      if (idx <= 0) return null;
      const entry = doc.colors[idx - 1] ?? VISIO_STANDARD_COLORS[idx - 1];
      if (!entry || entry.toLowerCase() === 'themed') {
        return isPrimaryConnector ? '#FFFFFF' : null;
      }
      return resolveHexColor(entry, doc.colors, '#FFFFFF');
    }
    return resolveHexColor(raw, doc.colors, '#FFFFFF');
  })();
  const resolvedTxtAngle = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'TxtAngle')
    : undefined;
  const currentTxtAngleDeg = Math.round(
    ((parseNumericCell(resolvedTxtAngle?.cell.value, resolvedTxtAngle?.cell.numericValue, 0) * 180) /
      Math.PI) *
      10,
  ) / 10;
  const normTxtAngleDeg = ((currentTxtAngleDeg % 360) + 360) % 360;
  const resolvedTextDirUser = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'Value', 'User', 'TextDirection')
    : undefined;
  const isStackedText =
    (resolvedTextDirUser?.cell.value ?? '').trim().toLowerCase() === 'stacked';
  const resolvedShapeAngleDeg = primaryShape
    ? ((parseNumericCell(
        resolveShapeCell(doc, primaryShape, 'Angle')?.cell.value,
        resolveShapeCell(doc, primaryShape, 'Angle')?.cell.numericValue,
        0,
      ) *
        180) /
        Math.PI)
    : 0;
  const normShapeNegAngleDeg = ((-resolvedShapeAngleDeg % 360) + 360) % 360;
  const angleClose = (a: number, b: number) => {
    const d = Math.abs(a - b) % 360;
    return Math.min(d, 360 - d) < 1;
  };
  const currentTextDirMode: TextDirectionMode | null = !primaryShape
    ? null
    : isStackedText
      ? 'stacked'
      : isPrimaryOneD && angleClose(normTxtAngleDeg, 0)
        ? 'followLine'
        : isPrimaryOneD && angleClose(normTxtAngleDeg, normShapeNegAngleDeg)
          ? 'horizontal'
          : angleClose(normTxtAngleDeg, 0)
            ? 'horizontal'
            : angleClose(normTxtAngleDeg, 90)
              ? 'rot90'
              : angleClose(normTxtAngleDeg, 270)
                ? 'rot270'
                : angleClose(normTxtAngleDeg, 180)
                  ? 'rot180'
                  : 'custom';

  const resolvedFillPattern = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'FillPattern')
    : undefined;
  const currentFillPattern = Math.round(
    parseNumericCell(resolvedFillPattern?.cell.value, resolvedFillPattern?.cell.numericValue, 1),
  );

  const resolvedFillColor = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'FillForegnd')
    : undefined;
  const currentFillColor = resolveHexColor(
    resolvedFillColor?.cell.value,
    doc.colors,
    '#FFFFFF',
  );

  const resolvedFillTrans = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'FillForegndTrans')
    : undefined;
  const rawFillTrans = parseNumericCell(
    resolvedFillTrans?.cell.value,
    resolvedFillTrans?.cell.numericValue,
    0,
  );
  const currentFillTransPct = Math.round(rawFillTrans > 1 ? rawFillTrans : rawFillTrans * 100);

  const resolvedLinePattern = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'LinePattern')
    : undefined;
  const currentLinePattern = Math.round(
    parseNumericCell(resolvedLinePattern?.cell.value, resolvedLinePattern?.cell.numericValue, 1),
  );

  const resolvedLineColor = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'LineColor')
    : undefined;
  const currentLineColor = resolveHexColor(
    resolvedLineColor?.cell.value,
    doc.colors,
    '#000000',
  );

  const resolvedLineWeight = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'LineWeight')
    : undefined;
  const currentLineWeightIn = parseNumericCell(
    resolvedLineWeight?.cell.value,
    resolvedLineWeight?.cell.numericValue,
    0.75 * PT_TO_IN,
  );
  const currentLineWeightPt = Number((currentLineWeightIn * 72).toFixed(2));

  const resolvedBeginArrow = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'BeginArrow')
    : undefined;
  const currentBeginArrow = Math.round(
    parseNumericCell(resolvedBeginArrow?.cell.value, resolvedBeginArrow?.cell.numericValue, 0),
  );

  const resolvedEndArrow = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'EndArrow')
    : undefined;
  const currentEndArrow = Math.round(
    parseNumericCell(resolvedEndArrow?.cell.value, resolvedEndArrow?.cell.numericValue, 0),
  );

  const resolvedRounding = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'Rounding')
    : undefined;
  const currentRoundingIn = Number(
    parseNumericCell(resolvedRounding?.cell.value, resolvedRounding?.cell.numericValue, 0).toFixed(3),
  );

  const resolvedJumpCode = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'ConLineJumpCode')
    : undefined;
  const currentJumpCode = Math.round(
    parseNumericCell(resolvedJumpCode?.cell.value, resolvedJumpCode?.cell.numericValue, 0),
  );
  const resolvedJumpStyle = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'ConLineJumpStyle')
    : undefined;
  const currentJumpStyle = Math.round(
    parseNumericCell(resolvedJumpStyle?.cell.value, resolvedJumpStyle?.cell.numericValue, 1),
  );
  const currentLineJumpMode: 'arc' | 'gap' | 'none' =
    currentJumpCode === 1 ? 'none' : currentJumpStyle === 2 ? 'gap' : 'arc';

  const resolvedShdwPattern = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'ShdwPattern')
    : undefined;
  const resolvedShdwType = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'ShapeShdwType')
    : undefined;
  const hasShadow =
    Math.round(
      parseNumericCell(resolvedShdwPattern?.cell.value, resolvedShdwPattern?.cell.numericValue, 0),
    ) > 0 ||
    Math.round(
      parseNumericCell(resolvedShdwType?.cell.value, resolvedShdwType?.cell.numericValue, 0),
    ) > 0;

  const resolvedShdwColor = primaryShape
    ? resolveShapeCell(doc, primaryShape, 'ShdwForegnd')
    : undefined;
  const currentShdwColor = resolveHexColor(
    resolvedShdwColor?.cell.value,
    doc.colors,
    '#000000',
  );

  // Batch edit helper across ALL selected shapes in ONE page clone + DAG eval + Undo step
  const collectBatchPatches = (
    label: string,
    build: (shapeId: number, push: (patch: Omit<BatchShapeCellPatch, 'shapeId'>) => void) => void,
  ): number => {
    if (selectedShapeIds.length === 0) return 0;
    const patches: BatchShapeCellPatch[] = [];
    for (const shapeId of selectedShapeIds) {
      build(shapeId, (patch) => {
        patches.push({ shapeId, ...patch });
      });
    }
    if (patches.length > 0) {
      batchUpdateShapeCells(label, patches);
    }
    return patches.length;
  };

  const setFontFamily = (fontId: number) => {
    if (hasActiveRangeSelection && activeTextSelection) {
      formatShapeTextRange(
        activeTextSelection.shapeId,
        activeTextSelection.start,
        activeTextSelection.end,
        { font: fontId },
      );
      return;
    }
    collectBatchPatches('Change Font Family', (_shapeId, push) => {
      push({
        cellName: 'Font',
        rawValue: String(fontId),
        sectionKey: 'Character',
        rowKey: 0,
        unit: 'NUM',
        formula: String(fontId),
      });
    });
  };

  const setFontSizePt = (pt: number) => {
    const clamped = Math.max(4, Math.min(144, pt));
    if (hasActiveRangeSelection && activeTextSelection) {
      formatShapeTextRange(
        activeTextSelection.shapeId,
        activeTextSelection.start,
        activeTextSelection.end,
        { sizePt: clamped },
      );
      return;
    }
    const inches = Number((clamped * PT_TO_IN).toFixed(6));
    collectBatchPatches('Change Font Size', (_shapeId, push) => {
      push({
        cellName: 'Size',
        rawValue: String(inches),
        sectionKey: 'Character',
        rowKey: 0,
        unit: 'PT',
        formula: `${clamped} pt`,
      });
    });
  };

  const stepFontSize = (direction: 1 | -1) => {
    if (!hasSelection) return;
    if (direction > 0) {
      const next = FONT_SIZES_PT.find((s) => s > currentFontSizePt);
      setFontSizePt(next ?? Math.min(144, currentFontSizePt + 2));
    } else {
      const prev = [...FONT_SIZES_PT].reverse().find((s) => s < currentFontSizePt);
      setFontSizePt(prev ?? Math.max(4, currentFontSizePt - 2));
    }
  };

  const toggleFontStyleBit = (bit: 1 | 2 | 4) => {
    if (!hasSelection) return;
    if (hasActiveRangeSelection && activeTextSelection) {
      formatShapeTextRange(
        activeTextSelection.shapeId,
        activeTextSelection.start,
        activeTextSelection.end,
        { toggleStyleBit: bit },
      );
      return;
    }
    const nextBits = currentCharStyleBits ^ bit;
    collectBatchPatches('Toggle Text Style', (_shapeId, push) => {
      push({
        cellName: 'Style',
        rawValue: String(nextBits),
        sectionKey: 'Character',
        rowKey: 0,
        unit: 'NUM',
        formula: String(nextBits),
      });
    });
  };

  const setTextColor = (hex: string) => {
    if (hasActiveRangeSelection && activeTextSelection) {
      formatShapeTextRange(
        activeTextSelection.shapeId,
        activeTextSelection.start,
        activeTextSelection.end,
        { color: hex },
      );
      return;
    }
    collectBatchPatches('Change Font Color', (_shapeId, push) => {
      push({
        cellName: 'Color',
        rawValue: hex,
        sectionKey: 'Character',
        rowKey: 0,
        unit: 'COLOR',
        formula: hex,
      });
    });
  };

  const setVerticalAlign = (code: 0 | 1 | 2) => {
    collectBatchPatches('Vertical Alignment', (_shapeId, push) => {
      push({
        cellName: 'VerticalAlign',
        rawValue: String(code),
        unit: 'NUM',
        formula: String(code),
      });
    });
  };

  const setHorizontalAlign = (code: 0 | 1 | 2 | 3) => {
    collectBatchPatches('Horizontal Alignment', (_shapeId, push) => {
      push({
        cellName: 'HorzAlign',
        rawValue: String(code),
        sectionKey: 'Paragraph',
        rowKey: 0,
        unit: 'NUM',
        formula: String(code),
      });
    });
  };

  const setFillColor = (hex: string) => {
    collectBatchPatches('Change Fill Color', (_shapeId, push) => {
      push({ cellName: 'FillForegnd', rawValue: hex, unit: 'COLOR', formula: hex });
      push({ cellName: 'FillPattern', rawValue: '1', unit: 'NUM', formula: '1' });
    });
  };

  const setNoFill = () => {
    collectBatchPatches('No Fill', (_shapeId, push) => {
      push({ cellName: 'FillPattern', rawValue: '0', unit: 'NUM', formula: '0' });
    });
  };

  const setFillTransparency = (percent: number) => {
    const frac = Number((percent / 100).toFixed(4));
    collectBatchPatches('Fill Transparency', (_shapeId, push) => {
      push({
        cellName: 'FillForegndTrans',
        rawValue: String(frac),
        unit: 'PER',
        formula: `${percent}%`,
      });
    });
  };

  const setLineColor = (hex: string) => {
    if (selectedShapeIds.length === 0) return;
    const isBulk = selectedShapeIds.length > 1;
    const rgbFormula = hexToRgbFormula(hex);
    const written = collectBatchPatches('Change Line Color', (shapeId, push) => {
      if (isBulk && activePage) {
        const shape = findShapeRecursive(activePage.shapes, shapeId);
        if (!shape || !shapeHasVisibleLine(doc, shape)) {
          return;
        }
      }
      push({ cellName: 'LineColor', rawValue: hex, unit: 'COLOR', formula: rgbFormula });
      if (!isBulk && currentLinePattern === 0) {
        push({ cellName: 'LinePattern', rawValue: '1', unit: 'NUM', formula: '1' });
      }
    });
    if (isBulk && written === 0) {
      setStatusMessage('Skipped shapes without visible lines.');
    }
  };

  const setNoLine = () => {
    collectBatchPatches('No Line', (_shapeId, push) => {
      push({ cellName: 'LinePattern', rawValue: '0', unit: 'NUM', formula: '0' });
    });
  };

  const setLineWeightPt = (pt: number) => {
    const inches = pt * PT_TO_IN;
    collectBatchPatches('Line Weight', (_shapeId, push) => {
      push({
        cellName: 'LineWeight',
        rawValue: String(inches),
        unit: 'PT',
        formula: `${pt}PT`,
      });
      if (currentLinePattern === 0) {
        push({ cellName: 'LinePattern', rawValue: '1', unit: 'NUM', formula: '1' });
      }
    });
  };

  const setLineDash = (pattern: number) => {
    collectBatchPatches('Line Pattern', (_shapeId, push) => {
      push({
        cellName: 'LinePattern',
        rawValue: String(pattern),
        unit: 'NUM',
        formula: String(pattern),
      });
    });
  };

  const setArrows = (beginArrow: number, endArrow: number) => {
    collectBatchPatches('Arrowheads', (_shapeId, push) => {
      push({
        cellName: 'BeginArrow',
        rawValue: String(beginArrow),
        unit: 'NUM',
        formula: String(beginArrow),
      });
      push({
        cellName: 'EndArrow',
        rawValue: String(endArrow),
        unit: 'NUM',
        formula: String(endArrow),
      });
    });
  };

  const setRounding = (roundingIn: number) => {
    collectBatchPatches('Corner Rounding', (_shapeId, push) => {
      push({
        cellName: 'Rounding',
        rawValue: String(roundingIn),
        unit: 'IN',
        formula: `${roundingIn} in`,
      });
    });
  };

  const setLineJumps = (mode: 'arc' | 'gap' | 'none') => {
    const label =
      mode === 'arc'
        ? "Line Jumps: Arc ('u' bump)"
        : mode === 'gap'
          ? 'Line Jumps: Gap'
          : 'Line Jumps: None';
    collectBatchPatches(label, (_shapeId, push) => {
      if (mode === 'none') {
        push({
          cellName: 'ConLineJumpCode',
          rawValue: '1',
          unit: 'NUM',
          formula: '1',
        });
      } else {
        const styleCode = mode === 'gap' ? 2 : 1;
        push({
          cellName: 'ConLineJumpCode',
          rawValue: '0',
          unit: 'NUM',
          formula: '0',
        });
        push({
          cellName: 'ConLineJumpStyle',
          rawValue: String(styleCode),
          unit: 'NUM',
          formula: String(styleCode),
        });
      }
    });
  };

  const applyShadowPreset = (preset: (typeof SHADOW_PRESETS)[number]) => {
    collectBatchPatches(`Shadow: ${preset.label}`, (_shapeId, push) => {
      push({
        cellName: 'ShdwPattern',
        rawValue: String(preset.pattern),
        unit: 'NUM',
        formula: String(preset.pattern),
      });
      push({
        cellName: 'ShapeShdwType',
        rawValue: String(preset.type),
        unit: 'NUM',
        formula: String(preset.type),
      });
      push({
        cellName: 'ShapeShdwOffsetX',
        rawValue: String(preset.offsetX),
        unit: 'IN',
        formula: `${preset.offsetX} in`,
      });
      push({
        cellName: 'ShapeShdwOffsetY',
        rawValue: String(preset.offsetY),
        unit: 'IN',
        formula: `${preset.offsetY} in`,
      });
      push({
        cellName: 'ShapeShdwBlur',
        rawValue: String(preset.blur),
        unit: 'IN',
        formula: `${preset.blur} in`,
      });
    });
  };

  const setShadowColor = (hex: string) => {
    collectBatchPatches('Shadow Color', (_shapeId, push) => {
      push({ cellName: 'ShdwForegnd', rawValue: hex, unit: 'COLOR', formula: hex });
      if (!hasShadow) {
        push({ cellName: 'ShdwPattern', rawValue: '1', unit: 'NUM', formula: '1' });
        push({ cellName: 'ShapeShdwType', rawValue: '1', unit: 'NUM', formula: '1' });
        push({ cellName: 'ShapeShdwOffsetX', rawValue: '0.04', unit: 'IN', formula: '0.04 in' });
        push({ cellName: 'ShapeShdwOffsetY', rawValue: '-0.04', unit: 'IN', formula: '-0.04 in' });
        push({ cellName: 'ShapeShdwBlur', rawValue: '0.04', unit: 'IN', formula: '0.04 in' });
      }
    });
  };

  const insertPresetShape = (kind: 'container' | 'callout' | 'textbox' | 'note') => {
    if (!activePage) return;
    const pageW = activePage.sheet.cells.PageWidth?.numericValue ?? 8.5;
    const pageH = activePage.sheet.cells.PageHeight?.numericValue ?? 11;
    const id = getNextShapeId(activePage);
    const offset = ((activePage.shapes.length % 5) - 2) * 0.2;

    if (kind === 'container') {
      const s = createShape({
        id,
        name: `Container.${id}`,
        pinX: pageW * 0.5 + offset,
        pinY: pageH * 0.5 + offset,
        width: 3.4,
        height: 2.2,
        fillForegnd: '#F8FAFC',
        lineColor: '#64748B',
        lineWeightPt: 1.25,
        text: 'Container',
      });
      s.sheet.cells.FillForegndTrans = createCell('FillForegndTrans', 0.2, {
        unit: 'PER',
        formula: '20%',
      });
      s.sheet.cells.VerticalAlign = createCell('VerticalAlign', 0, { unit: 'NUM' });
      addShape(s);
      return;
    }

    if (kind === 'callout') {
      const calloutStencil = stencils.find((st) => st.id === 'builtin-callouts');
      const preferredMaster =
        calloutStencil?.masters.find((m) => /speech bubble/i.test(m.name)) ??
        calloutStencil?.masters.find((m) => /right brace/i.test(m.name)) ??
        calloutStencil?.masters[0];
      if (preferredMaster) {
        dropMaster(preferredMaster, pageW * 0.5 + 1.0 + offset, pageH * 0.5 + 0.6 + offset);
        return;
      }
      const s = createShape({
        id,
        name: `Callout.${id}`,
        pinX: pageW * 0.5 + 1.0 + offset,
        pinY: pageH * 0.5 + 0.6 + offset,
        width: 1.9,
        height: 0.85,
        fillForegnd: '#FEF3C7',
        lineColor: '#B45309',
        lineWeightPt: 1.0,
        text: 'Callout note',
      });
      addShape(s);
      return;
    }

    if (kind === 'note') {
      const s = createShape({
        id,
        name: `Comment.${id}`,
        pinX: Math.min(pageW - 1.2, pageW * 0.72 + offset),
        pinY: Math.min(pageH - 1.0, pageH * 0.72 + offset),
        width: 1.8,
        height: 1.1,
        fillForegnd: '#FFF9C4',
        lineColor: '#D97706',
        lineWeightPt: 0.9,
        text: 'Review Note:\nAdd feedback here.',
      });
      addShape(s);
      return;
    }

    const tb = createShape({
      id,
      name: `Text Box.${id}`,
      pinX: pageW * 0.5 + offset,
      pinY: pageH * 0.5 + offset,
      width: 2.0,
      height: 0.5,
      fillForegnd: '#FFFFFF',
      lineColor: 'none',
      lineWeightPt: 0,
      text: 'Text label',
    });
    tb.sheet.cells.FillPattern = createCell('FillPattern', 0, { unit: 'NUM' });
    tb.sheet.cells.LinePattern = createCell('LinePattern', 0, { unit: 'NUM' });
    addShape(tb);
  };

  const handleInsertShapeDataField = () => {
    if (!primaryShape) {
      setStatusMessage('Select a shape first to add a Shape Data field.');
      return;
    }
    const existingCount = primaryShape.sheet.sections.Property?.rows.length ?? 0;
    const key = `Field${existingCount + 1}`;
    addShapeDataRow(primaryShape.id, key, `Property ${existingCount + 1}`, 0, '');
    if (!showInspectorPane) toggleViewOption('showInspectorPane');
    setActiveInspectorTab('shapeDetails');
    setStatusMessage(`Added Shape Data field "${key}".`);
  };

  const handleImageFile = (file: File) => {
    const reader = new FileReader();
    reader.onload = () => {
      const dataUrl = typeof reader.result === 'string' ? reader.result : '';
      if (!dataUrl) {
        setStatusMessage('Could not read selected image file.');
        return;
      }
      const img = new Image();
      img.onload = () => {
        const natW = Math.max(1, img.naturalWidth);
        const natH = Math.max(1, img.naturalHeight);
        const maxIn = 3.5;
        let widthIn: number;
        let heightIn: number;
        if (natW >= natH) {
          widthIn = maxIn;
          heightIn = Number(((natH / natW) * maxIn).toFixed(3));
        } else {
          heightIn = maxIn;
          widthIn = Number(((natW / natH) * maxIn).toFixed(3));
        }
        const baseName = file.name.replace(/\.[^.]+$/, '') || 'Picture';
        insertImageShape(dataUrl, widthIn, heightIn, baseName);
      };
      img.onerror = () => {
        setStatusMessage('Invalid or unsupported image file.');
      };
      img.src = dataUrl;
    };
    reader.onerror = () => {
      setStatusMessage('Failed to load image file.');
    };
    reader.readAsDataURL(file);
  };

  const handleAddHyperlink = () => {
    if (!primaryShape) {
      setStatusMessage('Select a shape first to add a hyperlink.');
      return;
    }
    const trimmedUrl = hyperlinkAddress.trim();
    if (!trimmedUrl) {
      setStatusMessage('Enter a hyperlink address.');
      return;
    }
    const existingRows = primaryShape.sheet.sections.Hyperlink?.rows ?? [];
    const nextIdx = existingRows.reduce((m, r) => Math.max(m, r.index ?? 0), 0) + 1;
    const row: VRow = {
      index: nextIdx,
      name: `Row_${nextIdx}`,
      type: 'Hyperlink',
      cells: {
        Description: createCell('Description', hyperlinkDesc.trim() || trimmedUrl, {
          unit: 'STR',
        }),
        Address: createCell('Address', trimmedUrl, { unit: 'STR' }),
        SubAddress: createCell('SubAddress', '', { unit: 'STR' }),
        NewWindow: createCell('NewWindow', 1, { unit: 'BOOL' }),
        Default: createCell('Default', existingRows.length === 0 ? 1 : 0, { unit: 'BOOL' }),
        Invisible: createCell('Invisible', 0, { unit: 'BOOL' }),
      },
    };
    addSectionRow(primaryShape.id, 'Hyperlink', row);
    setHyperlinkAddress('');
    setHyperlinkDesc('');
    closePopover();
    setStatusMessage(`Added hyperlink to "${primaryShape.name}".`);
  };

  const handleSetOrientation = (orientation: 'portrait' | 'landscape') => {
    if (!activePage) return;
    const code = orientation === 'landscape' ? 2 : 1;
    const pageW = activePage.sheet.cells.PageWidth?.numericValue ?? 8.5;
    const pageH = activePage.sheet.cells.PageHeight?.numericValue ?? 11;
    const isCurrentlyLandscape = pageW > pageH;
    const shouldSwap =
      (orientation === 'landscape' && !isCurrentlyLandscape) ||
      (orientation === 'portrait' && isCurrentlyLandscape);
    const nextW = shouldSwap ? pageH : pageW;
    const nextH = shouldSwap ? pageW : pageH;
    const matchedSizeId = PAPER_PRESET_IDS.find((id) => {
      const spec = PAPER_SIZES[id];
      return (
        Math.abs(Math.min(nextW, nextH) - Math.min(spec.widthIn, spec.heightIn)) < 0.05 &&
        Math.abs(Math.max(nextW, nextH) - Math.max(spec.widthIn, spec.heightIn)) < 0.05
      );
    });

    beginTransaction(`Set Page Orientation (${orientation})`);
    try {
      updatePageCell(activePage.id, 'PrintPageOrientation', String(code), String(code));
      if (matchedSizeId) {
        const kind = resolvePaperKindForSize(matchedSizeId, orientation);
        updatePageCell(activePage.id, 'PaperKind', String(kind), String(kind));
        updatePageCell(activePage.id, 'DrawingSizeType', '2', '2');
      }
      if (shouldSwap) {
        updatePageCell(activePage.id, 'PageWidth', String(pageH), `${pageH} in`);
        updatePageCell(activePage.id, 'PageHeight', String(pageW), `${pageW} in`);
      }
    } finally {
      commitTransaction();
    }
    setStatusMessage(`Page orientation set to ${orientation === 'landscape' ? 'Landscape' : 'Portrait'}.`);
  };

  const handleSetPaperSize = (sizeId: PaperSizeId) => {
    if (!activePage) return;
    const spec = PAPER_SIZES[sizeId];
    const orientNum = Math.round(
      parseNumericCell(
        activePage.sheet.cells.PrintPageOrientation?.value,
        activePage.sheet.cells.PrintPageOrientation?.numericValue,
        1,
      ),
    );
    const orientation: 'portrait' | 'landscape' = orientNum === 2 ? 'landscape' : 'portrait';
    const orientCode = orientation === 'landscape' ? 2 : 1;
    const isLandscape = orientation === 'landscape';
    const w = isLandscape ? Math.max(spec.widthIn, spec.heightIn) : Math.min(spec.widthIn, spec.heightIn);
    const h = isLandscape ? Math.min(spec.widthIn, spec.heightIn) : Math.max(spec.widthIn, spec.heightIn);
    const kind = resolvePaperKindForSize(sizeId, orientation);

    beginTransaction(`Set Paper Size (${spec.name})`);
    try {
      updatePageCell(activePage.id, 'PrintPageOrientation', String(orientCode), String(orientCode));
      updatePageCell(activePage.id, 'PaperKind', String(kind), String(kind));
      updatePageCell(activePage.id, 'DrawingSizeType', '2', '2');
      updatePageCell(activePage.id, 'PageWidth', String(w), `${w} in`);
      updatePageCell(activePage.id, 'PageHeight', String(h), `${h} in`);
    } finally {
      commitTransaction();
    }
    closePopover();
    setStatusMessage(`Page size set to ${spec.name} (${w}" × ${h}").`);
  };

  const handleToggleAutoSize = () => {
    if (!activePage) return;
    const nextVal = activeAutoSize ? 2 : 1;
    updatePageCell(activePage.id, 'DrawingResizeType', String(nextVal), String(nextVal));
    setStatusMessage(`Page Auto-Size turned ${nextVal === 1 ? 'ON' : 'OFF'}.`);
  };

  const handleCsvFile = async (file: File) => {
    const text = await file.text();
    const summary = importShapeDataCsv(text);
    setStatusMessage(
      `CSV import: ${summary.updated} field(s) updated across ${summary.matched} shape(s) (${summary.rowsParsed} rows).`,
    );
  };

  const handleValidate = () => {
    validateDiagram();
    if (!showInspectorPane) toggleViewOption('showInspectorPane');
    setActiveInspectorTab('panExplorer');
    window.dispatchEvent(new CustomEvent('openvisio:expand-explorer'));
  };

  const alignItems: ReadonlyArray<{ mode: AlignMode; label: string; icon: ReactNode }> = [
    { mode: 'left', label: 'Align Left', icon: <AlignStartHorizontal className="h-3.5 w-3.5" /> },
    { mode: 'center', label: 'Align Center', icon: <AlignCenterHorizontal className="h-3.5 w-3.5" /> },
    { mode: 'right', label: 'Align Right', icon: <AlignEndHorizontal className="h-3.5 w-3.5" /> },
    { mode: 'top', label: 'Align Top', icon: <AlignStartVertical className="h-3.5 w-3.5" /> },
    { mode: 'middle', label: 'Align Middle', icon: <AlignCenterVertical className="h-3.5 w-3.5" /> },
    { mode: 'bottom', label: 'Align Bottom', icon: <AlignEndVertical className="h-3.5 w-3.5" /> },
  ];

  const distributeItems: ReadonlyArray<{ mode: DistributeMode; label: string; icon: ReactNode }> = [
    {
      mode: 'horizontal',
      label: 'Distribute Horizontally',
      icon: <AlignHorizontalSpaceAround className="h-3.5 w-3.5" />,
    },
    {
      mode: 'vertical',
      label: 'Distribute Vertically',
      icon: <AlignVerticalSpaceAround className="h-3.5 w-3.5" />,
    },
  ];

  const faceEntries = Object.entries(doc.faceNames).sort((a, b) => Number(a[0]) - Number(b[0]));
  const fontSizeOptions = FONT_SIZES_PT.includes(currentFontSizePt)
    ? FONT_SIZES_PT
    : [...FONT_SIZES_PT, currentFontSizePt].sort((a, b) => a - b);

  const activeDrawShape = DRAW_SHAPE_TOOLS.find((t) => t.tool === activeTool);
  const backgroundPages = doc.pages.filter((p) => p.isBackground && p.id !== activePage?.id);
  const activePageW = activePage?.sheet.cells.PageWidth?.numericValue ?? 8.5;
  const activePageH = activePage?.sheet.cells.PageHeight?.numericValue ?? 11;
  const activeOrientationCode = Math.round(
    parseNumericCell(
      activePage?.sheet.cells.PrintPageOrientation?.value,
      activePage?.sheet.cells.PrintPageOrientation?.numericValue,
      activePageW > activePageH ? 2 : 1,
    ),
  );
  const isLandscapePage = activeOrientationCode === 2;
  const activeAutoSize =
    Math.round(
      parseNumericCell(
        activePage?.sheet.cells.DrawingResizeType?.value,
        activePage?.sheet.cells.DrawingResizeType?.numericValue,
        2,
      ),
    ) === 1;

  const handleExportPdf = async () => {
    if (pdfExporting) return;
    setPdfExporting(true);
    try {
      const pdfBytes = await exportDocumentToPdf(doc);
      const outName = `${(doc.metadata.fileName || 'Drawing1').replace(/\.[^.]+$/, '')}.pdf`;
      triggerFallbackDownload(new Uint8Array(pdfBytes), outName, 'application/pdf');
      setStatusMessage('Exported vector PDF.');
    } catch (err) {
      setStatusMessage(`PDF export failed: ${err instanceof Error ? err.message : String(err)}`);
    } finally {
      setPdfExporting(false);
    }
  };

  const formatPainterActive = formatPainterStyle !== null;

  return (
    <nav
      ref={navRef}
      className="no-print relative border-b border-[#D2D0CE] bg-[#F3F2F1] select-none"
    >
      {/* Hidden CSV file input */}
      <input
        ref={csvInputRef}
        type="file"
        accept=".csv,text/csv"
        className="hidden"
        onChange={(e) => {
          const file = e.target.files?.[0];
          if (file) void handleCsvFile(file);
          e.target.value = '';
        }}
      />

      {/* Hidden Image file input */}
      <input
        ref={imageInputRef}
        type="file"
        accept="image/*"
        className="hidden"
        onChange={(e) => {
          const file = e.target.files?.[0];
          if (file) handleImageFile(file);
          e.target.value = '';
        }}
      />

      {/* Unified Tab Strip (28px) */}
      <RibbonTabStrip
        theme={theme}
        activeTab={activeTab === 'file' ? 'home' : activeTab}
        showRibbon={showRibbon}
        disabled={!hasOpenDocument}
        testIdPrefix="visio"
        onFileClick={() => setShowBackstage(true)}
        onTabClick={(tab: UnifiedRibbonTabId) => {
          setActiveTab(tab);
          if (!showRibbon) {
            toggleViewOption('showRibbon');
          }
        }}
        onToggleCollapse={() => {
          if (showRibbon) setPopover(null);
          toggleViewOption('showRibbon');
        }}
      />

      {/* Unified Ribbon Body (92px) */}
      {showRibbon && (
        <RibbonBody disabled={!hasOpenDocument}>
          {activeTab === 'home' && (
            <>
              {/* Clipboard */}
              <RibbonGroup title="Clipboard">
                <RibbonLargeButton
                  theme={theme}
                  icon={<ClipboardPaste className="h-[18px] w-[18px]" />}
                  label="Paste"
                  title="Paste (Ctrl+V)"
                  disabled={clipboard.length === 0}
                  onClick={() => pasteShapes()}
                  compact
                />
                <div className="flex flex-col justify-center gap-0.5">
                  <RibbonMiniButton
                    theme={theme}
                    icon={<Scissors className="h-3 w-3" />}
                    label="Cut"
                    title="Cut (Ctrl+X)"
                    disabled={!hasSelection}
                    onClick={cutSelectedShapes}
                  />
                  <RibbonMiniButton
                    theme={theme}
                    icon={<Copy className="h-3 w-3" />}
                    label="Copy"
                    title="Copy (Ctrl+C)"
                    disabled={!hasSelection}
                    onClick={copySelectedShapes}
                  />
                  <RibbonMiniButton
                    theme={theme}
                    icon={<Paintbrush className="h-3 w-3" />}
                    label="Painter"
                    title="Format Painter — copy style to another shape"
                    active={formatPainterActive}
                    disabled={!hasSelection && !formatPainterActive}
                    onClick={() => {
                      if (formatPainterActive) {
                        cancelFormatPainter();
                      } else {
                        startFormatPainter();
                      }
                    }}
                  />
                </div>
              </RibbonGroup>

              {/* Tools */}
              <RibbonGroup title="Tools">
                <RibbonLargeButton
                  theme={theme}
                  icon={<MousePointer2 className="h-[18px] w-[18px]" />}
                  label="Pointer"
                  title="Pointer Tool (Ctrl+1)"
                  active={activeTool === 'pointer'}
                  onClick={() => setActiveTool('pointer')}
                  compact
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<GitCommitHorizontal className="h-[18px] w-[18px]" />}
                  label="Connector"
                  title="Connector Tool (Ctrl+3)"
                  active={activeTool === 'connector'}
                  onClick={() => setActiveTool('connector')}
                  compact
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<Type className="h-[18px] w-[18px]" />}
                  label="Text"
                  title="Text Tool (Ctrl+2)"
                  active={activeTool === 'text'}
                  onClick={() => setActiveTool('text')}
                  compact
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<Crosshair className="h-[18px] w-[18px]" />}
                  label="Conn. Pt"
                  title="Connection Point Tool (Ctrl+Shift+1)"
                  active={activeTool === 'connectionPoint'}
                  onClick={() => setActiveTool('connectionPoint')}
                  compact
                />
                <RibbonLargeButton
                  theme={theme}
                  dataTrigger
                  icon={activeDrawShape ? activeDrawShape.icon : <Square className="h-[18px] w-[18px]" />}
                  label={
                    <span className="inline-flex items-center gap-0.5">
                      {activeDrawShape ? activeDrawShape.shortLabel : 'Shapes'}
                      <ChevronDown className="h-2.5 w-2.5" />
                    </span>
                  }
                  title="Drawing Tools (Rectangle, Ellipse, Line, Arc, Freeform)"
                  active={isDrawShapeTool(activeTool) || popover?.id === 'shapes'}
                  onClick={(el) => togglePopover('shapes', el)}
                  compact
                />
              </RibbonGroup>

              {/* Insert */}
              <RibbonGroup title="Insert">
                <RibbonLargeButton
                  theme={theme}
                  icon={<ImageIcon className="h-[18px] w-[18px]" />}
                  label="Picture"
                  title="Insert image file from disk"
                  onClick={() => imageInputRef.current?.click()}
                  compact
                />
                <div className="flex flex-col justify-center gap-0.5">
                  <RibbonMiniButton
                    theme={theme}
                    icon={<Type className="h-3 w-3" />}
                    label="Text Box"
                    title="Insert Text Box"
                    onClick={() => insertPresetShape('textbox')}
                  />
                  <RibbonMiniButton
                    theme={theme}
                    icon={<BoxSelect className="h-3 w-3" />}
                    label="Container"
                    title="Insert Container"
                    onClick={() => insertPresetShape('container')}
                  />
                  <RibbonMiniButton
                    theme={theme}
                    dataTrigger
                    icon={<MessageSquarePlus className="h-3 w-3" />}
                    label={
                      stencils.some((st) => st.id === 'builtin-callouts' && st.masters.length > 0) ? (
                        <span className="inline-flex items-center gap-0.5">
                          Callout <ChevronDown className="h-2.5 w-2.5" />
                        </span>
                      ) : (
                        'Callout'
                      )
                    }
                    title="Insert Callout"
                    active={popover?.id === 'callout'}
                    onClick={(el) => {
                      const calloutStencil = stencils.find((st) => st.id === 'builtin-callouts');
                      if (calloutStencil && calloutStencil.masters.length > 0) {
                        togglePopover('callout', el);
                      } else {
                        insertPresetShape('callout');
                      }
                    }}
                  />
                </div>
                <div className="flex flex-col justify-center gap-0.5">
                  <RibbonMiniButton
                    theme={theme}
                    icon={<StickyNote className="h-3 w-3" />}
                    label="Comment"
                    title="Insert New Comment"
                    onClick={() => insertPresetShape('note')}
                  />
                  <RibbonMiniButton
                    theme={theme}
                    dataTrigger
                    icon={<Link2 className="h-3 w-3" />}
                    label={
                      <span className="inline-flex items-center gap-0.5">
                        Hyperlink <ChevronDown className="h-2.5 w-2.5" />
                      </span>
                    }
                    title="Insert hyperlink on selected shape"
                    disabled={!primaryShape}
                    active={popover?.id === 'hyperlink'}
                    onClick={(el) => togglePopover('hyperlink', el)}
                  />
                </div>
              </RibbonGroup>

              {/* Font */}
              <RibbonGroup title="Font">
                <div data-text-format-control="true" className="flex flex-col justify-center gap-1">
                  <div className="flex items-center gap-0.5">
                    <select
                      aria-label="Font family"
                      disabled={!hasSelection}
                      value={String(currentFontId)}
                      onChange={(e) => setFontFamily(Number(e.target.value))}
                      className="h-[22px] w-[96px] rounded border border-[#C8C6C4] bg-white px-1 text-[10.5px] text-[#201F1E] outline-none focus:border-[#2B579A] disabled:bg-[#F3F2F1] disabled:text-[#8A8886]"
                    >
                      {faceEntries.map(([id, family]) => (
                        <option key={id} value={id}>
                          {family}
                        </option>
                      ))}
                    </select>
                    <select
                      aria-label="Font size"
                      disabled={!hasSelection}
                      value={String(currentFontSizePt)}
                      onChange={(e) => setFontSizePt(Number(e.target.value))}
                      className="h-[22px] w-[44px] rounded border border-[#C8C6C4] bg-white px-0.5 text-[10.5px] text-[#201F1E] outline-none focus:border-[#2B579A] disabled:bg-[#F3F2F1] disabled:text-[#8A8886]"
                    >
                      {fontSizeOptions.map((pt) => (
                        <option key={pt} value={pt}>
                          {pt}
                        </option>
                      ))}
                    </select>
                    <RibbonSmallButton
                      theme={theme}
                      title="Increase Font Size"
                      disabled={!hasSelection}
                      onMouseDown={(e) => {
                        if (editingTextShapeId !== null) e.preventDefault();
                      }}
                      onClick={() => stepFontSize(1)}
                      className="font-semibold"
                    >
                      A<sup className="text-[8px] leading-none">+</sup>
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      title="Decrease Font Size"
                      disabled={!hasSelection}
                      onMouseDown={(e) => {
                        if (editingTextShapeId !== null) e.preventDefault();
                      }}
                      onClick={() => stepFontSize(-1)}
                      className="font-semibold"
                    >
                      A<sup className="text-[8px] leading-none">−</sup>
                    </RibbonSmallButton>
                  </div>

                  <div className="flex items-center gap-0.5">
                    <RibbonSmallButton
                      theme={theme}
                      title="Bold (Ctrl+B)"
                      active={(currentCharStyleBits & 1) !== 0}
                      disabled={!hasSelection}
                      onMouseDown={(e) => {
                        if (editingTextShapeId !== null) e.preventDefault();
                      }}
                      onClick={() => toggleFontStyleBit(1)}
                    >
                      <Bold className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      title="Italic (Ctrl+I)"
                      active={(currentCharStyleBits & 2) !== 0}
                      disabled={!hasSelection}
                      onMouseDown={(e) => {
                        if (editingTextShapeId !== null) e.preventDefault();
                      }}
                      onClick={() => toggleFontStyleBit(2)}
                    >
                      <Italic className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      title="Underline (Ctrl+U)"
                      active={(currentCharStyleBits & 4) !== 0}
                      disabled={!hasSelection}
                      onMouseDown={(e) => {
                        if (editingTextShapeId !== null) e.preventDefault();
                      }}
                      onClick={() => toggleFontStyleBit(4)}
                    >
                      <Underline className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                    <RibbonDivider />
                    <RibbonColorButton
                      theme={theme}
                      dataTextFormatControl
                      icon={<span className="text-[11px] font-bold leading-none text-[#201F1E]">A</span>}
                      color={currentTextColor}
                      title="Font Color"
                      active={popover?.id === 'fontColor'}
                      disabled={!hasSelection}
                      onMouseDown={(e) => {
                        if (editingTextShapeId !== null) e.preventDefault();
                      }}
                      onClick={(el) => togglePopover('fontColor', el)}
                    />
                    <RibbonColorButton
                      theme={theme}
                      icon={<Highlighter className="h-3.5 w-3.5 text-[#201F1E]" />}
                      color={currentTextBkgnd}
                      title="Text Background Color / No Fill"
                      active={popover?.id === 'textBkgnd'}
                      disabled={!hasSelection}
                      onClick={(el) => togglePopover('textBkgnd', el)}
                    />
                  </div>
                </div>
              </RibbonGroup>

              {/* Alignment */}
              <RibbonGroup title="Alignment">
                <div className="flex flex-col justify-center gap-1">
                  <div className="flex items-center gap-0.5">
                    <RibbonSmallButton
                      theme={theme}
                      title="Top Align"
                      active={hasSelection && currentVertAlign === 0}
                      disabled={!hasSelection}
                      onClick={() => setVerticalAlign(0)}
                    >
                      <AlignVerticalJustifyStart className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      title="Middle Align"
                      active={hasSelection && currentVertAlign === 1}
                      disabled={!hasSelection}
                      onClick={() => setVerticalAlign(1)}
                    >
                      <AlignVerticalJustifyCenter className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      title="Bottom Align"
                      active={hasSelection && currentVertAlign === 2}
                      disabled={!hasSelection}
                      onClick={() => setVerticalAlign(2)}
                    >
                      <AlignVerticalJustifyEnd className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                    <RibbonDivider />
                    <RibbonSmallButton
                      theme={theme}
                      dataTrigger
                      title="Text Direction & Rotation"
                      active={
                        popover?.id === 'textDirection' ||
                        (hasSelection &&
                          currentTextDirMode !== null &&
                          currentTextDirMode !== 'horizontal')
                      }
                      disabled={!hasSelection}
                      onClick={(el) => {
                        setCustomTextAngle(String(currentTxtAngleDeg));
                        togglePopover('textDirection', el);
                      }}
                    >
                      <span className="inline-flex items-center gap-0.5 text-[10px]">
                        Dir <ChevronDown className="h-2.5 w-2.5" />
                      </span>
                    </RibbonSmallButton>
                  </div>
                  <div className="flex items-center gap-0.5">
                    <RibbonSmallButton
                      theme={theme}
                      title="Align Left"
                      active={hasSelection && currentHorzAlign === 0}
                      disabled={!hasSelection}
                      onClick={() => setHorizontalAlign(0)}
                    >
                      <AlignLeft className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      title="Align Center"
                      active={hasSelection && currentHorzAlign === 1}
                      disabled={!hasSelection}
                      onClick={() => setHorizontalAlign(1)}
                    >
                      <AlignCenter className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      title="Align Right"
                      active={hasSelection && currentHorzAlign === 2}
                      disabled={!hasSelection}
                      onClick={() => setHorizontalAlign(2)}
                    >
                      <AlignRight className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      title="Justify"
                      active={hasSelection && currentHorzAlign === 3}
                      disabled={!hasSelection}
                      onClick={() => setHorizontalAlign(3)}
                    >
                      <AlignJustify className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                  </div>
                </div>
              </RibbonGroup>

              {/* Styles */}
              <RibbonGroup title="Styles">
                <div className="flex flex-col justify-center gap-1">
                  <div className="flex items-center gap-0.5">
                    <RibbonSmallButton
                      theme={theme}
                      dataTrigger
                      title="Shape Fill & Transparency"
                      active={popover?.id === 'fill'}
                      disabled={!hasSelection}
                      onClick={(el) => togglePopover('fill', el)}
                    >
                      <span className="flex flex-col items-center">
                        <PaintBucket className="h-3 w-3" />
                        <span
                          className="mt-[1px] h-[2px] w-3 rounded-[1px] border border-black/15"
                          style={{
                            backgroundColor: currentFillPattern === 0 ? 'transparent' : currentFillColor,
                          }}
                        />
                      </span>
                      <span className="text-[10.5px] whitespace-nowrap">Fill</span>
                      <ChevronDown className="h-2.5 w-2.5" />
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      dataTrigger
                      title="Line Color, Weight, Dashes, Arrows & Rounding"
                      active={popover?.id === 'line'}
                      disabled={!hasSelection}
                      onClick={(el) => togglePopover('line', el)}
                    >
                      <span className="flex flex-col items-center">
                        <PenLine className="h-3 w-3" />
                        <span
                          className="mt-[1px] h-[2px] w-3 rounded-[1px] border border-black/15"
                          style={{
                            backgroundColor: currentLinePattern === 0 ? 'transparent' : currentLineColor,
                          }}
                        />
                      </span>
                      <span className="text-[10.5px] whitespace-nowrap">Line</span>
                      <ChevronDown className="h-2.5 w-2.5" />
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      dataTrigger
                      title="Shadow & Shape Effects"
                      active={popover?.id === 'effects' || (hasSelection && hasShadow)}
                      disabled={!hasSelection}
                      onClick={(el) => togglePopover('effects', el)}
                    >
                      <Sparkles className="h-3.5 w-3.5" />
                      <span className="text-[10.5px] whitespace-nowrap">Effects</span>
                      <ChevronDown className="h-2.5 w-2.5" />
                    </RibbonSmallButton>
                  </div>
                  <div className="flex items-center gap-0.5">
                    {QUICK_STYLES.map((swatch) => (
                      <button
                        key={swatch.label}
                        type="button"
                        disabled={!hasSelection}
                        title={swatch.label}
                        aria-label={swatch.label}
                        onClick={() =>
                          applyQuickStyle(swatch.fill, swatch.line, swatch.text, swatch.label)
                        }
                        className="flex h-[22px] w-[24px] items-center justify-center rounded-[2px] border text-[9px] font-semibold transition-transform hover:scale-105 disabled:opacity-40 disabled:hover:scale-100"
                        style={{
                          backgroundColor: swatch.fill,
                          borderColor: swatch.line,
                          color: swatch.text,
                        }}
                      >
                        Aa
                      </button>
                    ))}
                  </div>
                </div>
              </RibbonGroup>

              {/* Arrange */}
              <RibbonGroup title="Arrange">
                <div className="flex items-center gap-0.5">
                  <RibbonLargeButton
                    theme={theme}
                    dataTrigger
                    icon={<AlignCenterHorizontal className="h-[18px] w-[18px]" />}
                    label={
                      <span className="inline-flex items-center gap-0.5">
                        Align <ChevronDown className="h-2.5 w-2.5" />
                      </span>
                    }
                    disabled={!hasMultiSelection}
                    active={popover?.id === 'align'}
                    title="Align selected shapes (select 2+)"
                    onClick={(el) => togglePopover('align', el)}
                    compact
                  />
                  <RibbonLargeButton
                    theme={theme}
                    dataTrigger
                    icon={<AlignHorizontalSpaceAround className="h-[18px] w-[18px]" />}
                    label={
                      <span className="inline-flex items-center gap-0.5">
                        Dist. <ChevronDown className="h-2.5 w-2.5" />
                      </span>
                    }
                    disabled={selectedShapeIds.length < 3}
                    active={popover?.id === 'distribute'}
                    title="Distribute selected shapes (select 3+)"
                    onClick={(el) => togglePopover('distribute', el)}
                    compact
                  />

                  <div className="grid grid-cols-2 gap-0.5">
                    <RibbonMiniButton
                      theme={theme}
                      icon={<ArrowUpToLine className="h-3 w-3" />}
                      label="Front"
                      disabled={!hasSelection}
                      onClick={() => reorderSelectedShapes('front')}
                    />
                    <RibbonMiniButton
                      theme={theme}
                      icon={<ArrowDownToLine className="h-3 w-3" />}
                      label="Back"
                      disabled={!hasSelection}
                      onClick={() => reorderSelectedShapes('back')}
                    />
                    <RibbonMiniButton
                      theme={theme}
                      icon={<Group className="h-3 w-3" />}
                      label="Group"
                      title="Group (Ctrl+G)"
                      disabled={!hasMultiSelection}
                      onClick={groupSelectedShapes}
                    />
                    <RibbonMiniButton
                      theme={theme}
                      icon={<Ungroup className="h-3 w-3" />}
                      label="Ungrp"
                      title="Ungroup (Ctrl+Shift+U)"
                      disabled={!hasSelection}
                      onClick={ungroupSelectedShapes}
                    />
                  </div>

                  <div className="grid grid-cols-2 gap-0.5">
                    <RibbonMiniButton
                      theme={theme}
                      icon={<RotateCw className="h-3 w-3" />}
                      label="CW"
                      title="Rotate 90° Clockwise"
                      disabled={!hasSelection}
                      onClick={() => rotateSelectedShapes90('cw')}
                    />
                    <RibbonMiniButton
                      theme={theme}
                      icon={<RotateCcw className="h-3 w-3" />}
                      label="CCW"
                      title="Rotate 90° Counter-Clockwise"
                      disabled={!hasSelection}
                      onClick={() => rotateSelectedShapes90('ccw')}
                    />
                    <RibbonMiniButton
                      theme={theme}
                      icon={<FlipHorizontal2 className="h-3 w-3" />}
                      label="Flip H"
                      title="Flip Horizontal"
                      disabled={!hasSelection}
                      onClick={() => flipSelectedShapes('x')}
                    />
                    <RibbonMiniButton
                      theme={theme}
                      icon={<FlipVertical2 className="h-3 w-3" />}
                      label="Flip V"
                      title="Flip Vertical"
                      disabled={!hasSelection}
                      onClick={() => flipSelectedShapes('y')}
                    />
                  </div>

                  <RibbonDivider className="h-10" />
                  <RibbonLargeButton
                    theme={theme}
                    icon={<Layers className="h-[18px] w-[18px]" />}
                    label="Layers"
                    title="Manage Layers"
                    onClick={() => setDialogOpen('layers', true)}
                    compact
                  />
                </div>
              </RibbonGroup>
            </>
          )}

          {activeTab === 'tools' && (
            <>
              {/* Cleanup & Recolor */}
              <RibbonGroup title="Cleanup & Recolor">
                <div className="flex items-center gap-1.5">
                  <div className="flex flex-col gap-0.5">
                    <RibbonMiniButton
                      theme={theme}
                      icon={
                        <span className="relative inline-flex h-3.5 w-3.5 shrink-0 items-center justify-center">
                          <svg width="10" height="13" viewBox="0 0 22 28" aria-hidden="true">
                            <path
                              d="M1 1 H15 L21 7 V27 H1 Z"
                              fill="#FFFFFF"
                              stroke="#2B579A"
                              strokeWidth="1.6"
                              strokeLinejoin="round"
                            />
                            <path
                              d="M15 1 V7 H21"
                              fill="#D6E4F7"
                              stroke="#2B579A"
                              strokeWidth="1.4"
                              strokeLinejoin="round"
                            />
                            <line x1="5" y1="11" x2="17" y2="11" stroke="#7EA3D1" strokeWidth="1.3" />
                            <line x1="5" y1="16" x2="17" y2="16" stroke="#7EA3D1" strokeWidth="1.3" />
                            <line x1="5" y1="21" x2="13" y2="21" stroke="#7EA3D1" strokeWidth="1.3" />
                          </svg>
                          <Sparkles
                            className="absolute -bottom-0.5 -right-0.5 h-2 w-2 text-[#D97706] drop-shadow-[0_0_1px_#ffffff]"
                            strokeWidth={2.3}
                          />
                        </span>
                      }
                      label="Sanitize Sheet"
                      title="Sanitize Stencil Colouring: freezes Installing/Removing/Verification colours across the entire active sheet to their current values, then removes those actions and the IsFor* flags."
                      onClick={() => sanitizeStencilColouring()}
                    />
                    <RibbonMiniButton
                      theme={theme}
                      icon={
                        <span className="relative inline-flex h-3.5 w-3.5 shrink-0 items-center justify-center">
                          <LayoutGrid className="h-3 w-3 text-[#2B579A]" strokeWidth={1.8} />
                          <Sparkles
                            className="absolute -bottom-0.5 -right-0.5 h-2 w-2 text-[#D97706] drop-shadow-[0_0_1px_#ffffff]"
                            strokeWidth={2.3}
                          />
                        </span>
                      }
                      label="Sanitize Stencils"
                      title="Sanitize Stencil Colouring on every opened (non built-in) stencil. Export the stencil afterwards to save the result."
                      onClick={() => sanitizeOpenStencilsColouring()}
                    />
                    <button
                      type="button"
                      title="Clear Master Linking: removes all saved master stencil data (visio/masters/masters.xml) from the currently opened sheet and detaches shapes while preserving their appearance and data."
                      onClick={() => setConfirmClearMastersOpen(true)}
                      className="flex h-[19px] items-center gap-1 rounded-[3px] px-1.5 text-[10.5px] leading-none font-medium whitespace-nowrap text-[#A4262C] transition-colors hover:bg-[#FDE7E9]"
                    >
                      <Unlink className="h-3 w-3 shrink-0" strokeWidth={1.9} />
                      <span>Clear Master Linking</span>
                    </button>
                  </div>

                  <div className="flex flex-col gap-1 border-l border-[#E1DFDD] pl-1.5">
                    <div className="flex h-6 items-center gap-1">
                      <span className="text-[10px] font-medium text-[#605E5C]">From</span>
                      <select
                        aria-label="Recolor from style"
                        value={recolorFrom}
                        onChange={(e) => setRecolorFrom(e.target.value)}
                        className="h-6 rounded-[2px] border border-[#C8C6C4] bg-white px-1 text-[10.5px] text-[#323130] outline-none focus:border-[#2B579A]"
                      >
                        {QUICK_STYLES.map((s) => (
                          <option key={s.label} value={s.label}>
                            {s.label}
                          </option>
                        ))}
                      </select>
                      <span className="text-[10px] text-[#605E5C]">→</span>
                      <select
                        aria-label="Recolor to style"
                        value={recolorTo}
                        onChange={(e) => setRecolorTo(e.target.value)}
                        className="h-6 rounded-[2px] border border-[#C8C6C4] bg-white px-1 text-[10.5px] text-[#323130] outline-none focus:border-[#2B579A]"
                      >
                        {QUICK_STYLES.map((s) => (
                          <option key={s.label} value={s.label}>
                            {s.label}
                          </option>
                        ))}
                      </select>
                      <button
                        type="button"
                        title={`Recolor all "${recolorFrom}" shapes on the active sheet to "${recolorTo}"`}
                        onClick={() => recolorShapesByStyle(recolorFrom, recolorTo)}
                        className="flex h-6 items-center gap-1 rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 text-[10.5px] font-medium text-[#2B579A] hover:border-[#2B579A] hover:bg-[#E1ECFA]"
                      >
                        <Paintbrush className="h-3 w-3" />
                        <span>Recolor</span>
                      </button>
                    </div>

                    <div className="flex h-6 items-center gap-1">
                      <span className="text-[10px] font-medium text-[#605E5C]">Color</span>
                      <select
                        aria-label="Remove by style color"
                        value={removeStyleLabel}
                        onChange={(e) => setRemoveStyleLabel(e.target.value)}
                        className="h-6 flex-1 rounded-[2px] border border-[#C8C6C4] bg-white px-1 text-[10.5px] text-[#323130] outline-none focus:border-[#2B579A]"
                      >
                        {QUICK_STYLES.map((s) => (
                          <option key={s.label} value={s.label}>
                            {s.label}
                          </option>
                        ))}
                      </select>
                      <button
                        type="button"
                        title={`Delete all "${removeStyleLabel}" shapes on the active sheet`}
                        onClick={() => removeShapesByStyle(removeStyleLabel)}
                        className="flex h-6 items-center gap-1 rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 text-[10.5px] font-medium text-[#A4262C] hover:border-[#A4262C]/60 hover:bg-[#FDE7E9]"
                      >
                        <Trash2 className="h-3 w-3" />
                        <span>Remove by Color</span>
                      </button>
                    </div>
                  </div>
                </div>
              </RibbonGroup>

              {/* Diagram & Routing */}
              <RibbonGroup title="Diagram & Routing">
                <RibbonLargeButton
                  theme={theme}
                  icon={<CheckCircle2 className="h-[18px] w-[18px] text-[#107C10]" />}
                  label="Check Diagram"
                  title="Validate Diagram"
                  onClick={handleValidate}
                />
                <div className="flex flex-col justify-center gap-0.5">
                  {CONNECTOR_STYLES.map((opt) => (
                    <RibbonMiniButton
                      key={opt.id}
                      theme={theme}
                      icon={<GitCommitHorizontal className="h-3 w-3" />}
                      label={opt.label}
                      active={connectorStyle === opt.id}
                      onClick={() => setConnectorStyle(opt.id)}
                    />
                  ))}
                </div>
                <RibbonLargeButton
                  theme={theme}
                  icon={<LayoutGrid className="h-[18px] w-[18px]" />}
                  label="Re-Layout"
                  title="Re-Layout Active Page"
                  onClick={reLayoutActivePage}
                />
              </RibbonGroup>

              {/* Shape Operations */}
              <RibbonGroup title="Shape Operations">
                <RibbonLargeButton
                  theme={theme}
                  icon={<Combine className="h-[18px] w-[18px]" />}
                  label="Union"
                  title="Boolean Union (Select 2+ Shapes)"
                  disabled={!hasMultiSelection}
                  onClick={() => applyBooleanOp('union')}
                  compact
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<Layers className="h-[18px] w-[18px]" />}
                  label="Combine"
                  title="Boolean Combine (Select 2+ Shapes)"
                  disabled={!hasMultiSelection}
                  onClick={() => applyBooleanOp('combine')}
                  compact
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<LayoutGrid className="h-[18px] w-[18px]" />}
                  label="Fragment"
                  title="Boolean Fragment (Select 2+ Shapes)"
                  disabled={!hasMultiSelection}
                  onClick={() => applyBooleanOp('fragment')}
                  compact
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<BoxSelect className="h-[18px] w-[18px]" />}
                  label="Intersect"
                  title="Boolean Intersect (Select 2+ Shapes)"
                  disabled={!hasMultiSelection}
                  onClick={() => applyBooleanOp('intersect')}
                  compact
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<Scissors className="h-[18px] w-[18px]" />}
                  label="Subtract"
                  title="Boolean Subtract (Select 2+ Shapes)"
                  disabled={!hasMultiSelection}
                  onClick={() => applyBooleanOp('subtract')}
                  compact
                />
              </RibbonGroup>

              {/* Data */}
              <RibbonGroup title="Data">
                <RibbonLargeButton
                  theme={theme}
                  icon={<ClipboardList className="h-[18px] w-[18px]" />}
                  label="Data Field"
                  disabled={!primaryShape}
                  title="Add a Shape Data property field to selected shape"
                  onClick={handleInsertShapeDataField}
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<Upload className="h-[18px] w-[18px]" />}
                  label="Import CSV"
                  title="Import CSV rows into matching Shape Data fields"
                  onClick={() => csvInputRef.current?.click()}
                />
              </RibbonGroup>

              {/* Advanced */}
              <RibbonGroup title="Advanced">
                <RibbonLargeButton
                  theme={theme}
                  icon={<Lock className="h-[18px] w-[18px]" />}
                  label="Protection"
                  disabled={!primaryShape}
                  title="Shape Protection"
                  onClick={() => setDialogOpen('protection', true)}
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<Table2 className="h-[18px] w-[18px]" />}
                  label="ShapeSheet"
                  title="Toggle ShapeSheet (Shift+F2)"
                  active={showShapeSheet}
                  onClick={() => toggleViewOption('showShapeSheet')}
                />
              </RibbonGroup>
            </>
          )}

          {activeTab === 'view' && (
            <>
              {/* Page Setup */}
              <RibbonGroup title="Page Setup">
                <RibbonLargeButton
                  theme={theme}
                  icon={<SlidersHorizontal className="h-[18px] w-[18px]" />}
                  label="Page Setup"
                  title="Page Setup"
                  onClick={() => setDialogOpen('pageSetup', true)}
                />
                <div className="flex flex-col justify-center gap-0.5">
                  <RibbonMiniButton
                    theme={theme}
                    icon={<Square className="h-3 w-3 scale-x-75" />}
                    label="Portrait"
                    title="Set Portrait Orientation"
                    active={!isLandscapePage}
                    onClick={() => handleSetOrientation('portrait')}
                  />
                  <RibbonMiniButton
                    theme={theme}
                    icon={<Square className="h-3 w-3 scale-y-75" />}
                    label="Landscape"
                    title="Set Landscape Orientation"
                    active={isLandscapePage}
                    onClick={() => handleSetOrientation('landscape')}
                  />
                </div>
                <RibbonLargeButton
                  theme={theme}
                  dataTrigger
                  icon={<FileSpreadsheet className="h-[18px] w-[18px]" />}
                  label={
                    <span className="inline-flex items-center gap-0.5">
                      Size <ChevronDown className="h-2.5 w-2.5" />
                    </span>
                  }
                  title="Choose Paper Size"
                  active={popover?.id === 'size'}
                  onClick={(el) => togglePopover('size', el)}
                  compact
                />
                <RibbonLargeButton
                  theme={theme}
                  dataTrigger
                  icon={<Layers className="h-[18px] w-[18px]" />}
                  label={
                    <span className="inline-flex items-center gap-0.5">
                      Backgrounds <ChevronDown className="h-2.5 w-2.5" />
                    </span>
                  }
                  title="Assign Background Page"
                  active={popover?.id === 'backgrounds'}
                  onClick={(el) => togglePopover('backgrounds', el)}
                  compact
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<Maximize2 className="h-[18px] w-[18px]" />}
                  label="Auto-Size"
                  title={`Toggle Page Auto-Size (${activeAutoSize ? 'ON' : 'OFF'})`}
                  active={activeAutoSize}
                  onClick={handleToggleAutoSize}
                  compact
                />
                <div className="flex flex-col justify-center gap-0.5">
                  <RibbonMiniButton
                    theme={theme}
                    icon={<FilePlus2 className="h-3 w-3" />}
                    label="Blank Page"
                    title="Insert Blank Page"
                    onClick={() => addPage()}
                  />
                  <RibbonMiniButton
                    theme={theme}
                    icon={<Layers className="h-3 w-3" />}
                    label="Bg Page"
                    title="Insert Background Page"
                    onClick={() =>
                      addPage({
                        isBackground: true,
                        name: `VBackground-${doc.pages.filter((p) => p.isBackground).length + 1}`,
                      })
                    }
                  />
                </div>
              </RibbonGroup>

              {/* Print & Export */}
              <RibbonGroup title="Print & Export">
                <RibbonLargeButton
                  theme={theme}
                  icon={<Printer className="h-[18px] w-[18px]" />}
                  label="Print Preview"
                  title="Print Preview (Ctrl+P)"
                  onClick={() => setDialogOpen('printPreview', true)}
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<Download className="h-[18px] w-[18px]" />}
                  label="Export PDF"
                  title="Export active diagram to vector PDF"
                  disabled={pdfExporting}
                  onClick={() => void handleExportPdf()}
                />
              </RibbonGroup>

              {/* Show */}
              <RibbonGroup title="Show">
                <div className="grid grid-cols-2 gap-x-1 gap-y-0.5">
                  <RibbonShowToggle
                    theme={theme}
                    label="Ruler"
                    checked={showRulers}
                    icon={<Ruler className="h-3 w-3" />}
                    onClick={() => toggleViewOption('showRulers')}
                  />
                  <RibbonShowToggle
                    theme={theme}
                    label="Page Breaks"
                    checked={showPageBreaks}
                    icon={<Printer className="h-3 w-3" />}
                    onClick={() => toggleViewOption('showPageBreaks')}
                  />
                  <RibbonShowToggle
                    theme={theme}
                    label="Grid"
                    checked={showGrid}
                    icon={<Grid3x3 className="h-3 w-3" />}
                    onClick={() => toggleViewOption('showGrid')}
                  />
                  <RibbonShowToggle
                    theme={theme}
                    label="Margins"
                    checked={showPageMargins}
                    icon={<Frame className="h-3 w-3" />}
                    title="Show Page Margin Border"
                    onClick={() => toggleViewOption('showPageMargins')}
                  />
                  <RibbonShowToggle
                    theme={theme}
                    label="Guides"
                    checked={showGuides}
                    icon={<Palette className="h-3 w-3" />}
                    onClick={() => toggleViewOption('showGuides')}
                  />
                  <RibbonShowToggle
                    theme={theme}
                    label="Conn. Pts"
                    checked={showConnectionPoints}
                    icon={<Crosshair className="h-3 w-3" />}
                    onClick={() => toggleViewOption('showConnectionPoints')}
                  />
                </div>
              </RibbonGroup>

              {/* Panes & Aids */}
              <RibbonGroup title="Panes & Aids">
                <RibbonLargeButton
                  theme={theme}
                  icon={<PanelLeft className="h-[18px] w-[18px]" />}
                  label="Shapes"
                  active={showStencilPane}
                  onClick={() => toggleViewOption('showStencilPane')}
                  compact
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<PanelRight className="h-[18px] w-[18px]" />}
                  label="Inspector"
                  active={showInspectorPane}
                  onClick={() => toggleViewOption('showInspectorPane')}
                  compact
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<Table2 className="h-[18px] w-[18px]" />}
                  label="ShapeSheet"
                  active={showShapeSheet}
                  onClick={() => toggleViewOption('showShapeSheet')}
                  compact
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<Magnet className="h-[18px] w-[18px]" />}
                  label="Snap & Glue"
                  onClick={() => setDialogOpen('visualAids', true)}
                  compact
                />
              </RibbonGroup>
            </>
          )}
        </RibbonBody>
      )}

      {/* Viewport-anchored Fixed Popovers (never clipped by ribbon overflow-x-auto) */}
      {popover && (
        <RibbonPopover
          ref={popoverRef}
          anchorRect={popover.rect}
          width={
            popover.id === 'line'
              ? 248
              : popover.id === 'hyperlink'
                ? 260
                : popover.id === 'fill' ||
                    popover.id === 'fontColor' ||
                    popover.id === 'textBkgnd' ||
                    popover.id === 'effects'
                  ? 210
                  : popover.id === 'textDirection'
                    ? 226
                  : popover.id === 'size'
                    ? 200
                    : popover.id === 'backgrounds' || popover.id === 'callout'
                      ? 210
                      : popover.id === 'distribute'
                        ? 180
                        : 164
          }
        >
          {popover.id === 'shapes' && (
            <div className="py-1">
              <div className="px-2.5 pb-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                Drawing Tools
              </div>
              {DRAW_SHAPE_TOOLS.map((item) => (
                <button
                  key={item.tool}
                  type="button"
                  onClick={() => {
                    setActiveTool(item.tool);
                    closePopover();
                  }}
                  className={`flex w-full items-center justify-between px-2.5 py-1.5 text-left text-[11px] transition-colors ${
                    activeTool === item.tool
                      ? 'bg-[#E1ECFA] font-semibold text-[#2B579A]'
                      : 'text-[#201F1E] hover:bg-[#E1ECFA] hover:text-[#2B579A]'
                  }`}
                >
                  <span className="flex items-center gap-2">
                    {item.icon}
                    {item.label}
                  </span>
                  {item.shortcut && (
                    <span className="text-[10px] text-[#605E5C]">{item.shortcut}</span>
                  )}
                </button>
              ))}
            </div>
          )}

          {popover.id === 'fontColor' && (
            <div data-text-format-control="true" className="p-2">
              <div className="mb-1.5 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                Font Color
              </div>
              <ColorPalettePicker
                activeHex={currentTextColor}
                customValue={currentTextColor}
                accentColor="#2B579A"
                onSwatchMouseDown={(e) => {
                  if (editingTextShapeId !== null) e.preventDefault();
                }}
                onSelect={(hex) => {
                  setTextColor(hex);
                  closePopover();
                }}
                onCustomColorChange={(hex) => setTextColor(hex)}
              />
              <button
                type="button"
                onClick={() => {
                  setTextColor('#000000');
                  closePopover();
                }}
                className="mt-1.5 flex w-full items-center border-t border-[#EDEBE9] pt-1.5 text-left text-[11px] text-[#201F1E] hover:text-[#2B579A]"
              >
                Automatic (Black)
              </button>
            </div>
          )}

          {popover.id === 'textBkgnd' && (
            <div className="p-2">
              <div className="mb-1.5 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                Text Background
              </div>
              <div className="mb-2 space-y-1">
                <button
                  type="button"
                  onClick={() => {
                    setSelectedTextBackground(null);
                    closePopover();
                  }}
                  className={`flex w-full items-center gap-2 rounded px-2 py-1 text-[11px] transition-colors ${
                    currentTextBkgnd === null
                      ? 'border border-[#2B579A]/50 bg-[#E1ECFA] font-semibold text-[#2B579A]'
                      : 'border border-transparent text-[#201F1E] hover:bg-[#EDEBE9]'
                  }`}
                >
                  <span
                    className="h-3.5 w-3.5 shrink-0 rounded-[2px] border border-[#8A8886] bg-white"
                    style={{
                      backgroundImage:
                        'linear-gradient(135deg, transparent 45%, #B91C1C 45%, #B91C1C 55%, transparent 55%)',
                    }}
                  />
                  No Fill (Transparent)
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setSelectedTextBackground('#FFFFFF');
                    closePopover();
                  }}
                  className={`flex w-full items-center gap-2 rounded px-2 py-1 text-[11px] transition-colors ${
                    currentTextBkgnd?.toUpperCase() === '#FFFFFF'
                      ? 'border border-[#2B579A]/50 bg-[#E1ECFA] font-semibold text-[#2B579A]'
                      : 'border border-transparent text-[#201F1E] hover:bg-[#EDEBE9]'
                  }`}
                >
                  <span className="h-3.5 w-3.5 shrink-0 rounded-[2px] border border-[#8A8886] bg-white" />
                  White Mask (Default for Lines)
                </button>
              </div>
              <ColorPalettePicker
                activeHex={currentTextBkgnd ?? ''}
                customValue={currentTextBkgnd ?? '#FFFFFF'}
                accentColor="#2B579A"
                onSelect={(hex) => {
                  setSelectedTextBackground(hex);
                  closePopover();
                }}
                onCustomColorChange={(hex) => setSelectedTextBackground(hex)}
              />
            </div>
          )}

          {popover.id === 'fill' && (
            <div className="p-2">
              <div className="mb-1.5 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                Fill Color
              </div>
              <ColorPalettePicker
                activeHex={currentFillPattern === 0 ? '' : currentFillColor}
                customValue={currentFillColor}
                accentColor="#2B579A"
                onSelect={(hex) => {
                  setFillColor(hex);
                  closePopover();
                }}
                onCustomColorChange={(hex) => setFillColor(hex)}
              />
              <div className="mt-2 border-t border-[#E1DFDD] pt-1.5">
                <button
                  type="button"
                  onClick={() => {
                    setNoFill();
                    closePopover();
                  }}
                  className={`flex w-full items-center gap-2 rounded px-2 py-1 text-[11px] transition-colors ${
                    currentFillPattern === 0
                      ? 'bg-[#E1ECFA] font-semibold text-[#2B579A]'
                      : 'text-[#201F1E] hover:bg-[#EDEBE9]'
                  }`}
                >
                  <span className="h-3.5 w-3.5 rounded-[2px] border border-[#8A8886] bg-white" style={{ backgroundImage: 'linear-gradient(135deg, transparent 45%, #B91C1C 45%, #B91C1C 55%, transparent 55%)' }} />
                  No Fill
                </button>
              </div>
              <div className="mt-2 border-t border-[#E1DFDD] pt-1.5">
                <div className="mb-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                  Transparency
                </div>
                <div className="grid grid-cols-4 gap-1">
                  {TRANSPARENCY_PRESETS.map((pct) => (
                    <button
                      key={pct}
                      type="button"
                      onClick={() => {
                        setFillTransparency(pct);
                        closePopover();
                      }}
                      className={`rounded border px-1 py-0.5 text-[10px] transition-colors ${
                        currentFillTransPct === pct
                          ? 'border-[#2B579A] bg-[#E1ECFA] font-semibold text-[#2B579A]'
                          : 'border-[#D2D0CE] bg-white text-[#201F1E] hover:bg-[#EDEBE9]'
                      }`}
                    >
                      {pct}%
                    </button>
                  ))}
                </div>
              </div>
            </div>
          )}

          {popover.id === 'line' && (
            <div className="p-2">
              <div className="mb-1.5 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                Line Color
              </div>
              <ColorPalettePicker
                activeHex={currentLinePattern === 0 ? '' : currentLineColor}
                customValue={currentLineColor}
                accentColor="#2B579A"
                onSelect={(hex) => {
                  setLineColor(hex);
                  closePopover();
                }}
                onCustomColorChange={(hex) => setLineColor(hex)}
              />
              <div className="mt-1.5">
                <button
                  type="button"
                  onClick={() => {
                    setNoLine();
                    closePopover();
                  }}
                  className={`flex w-full items-center gap-2 rounded px-2 py-1 text-[11px] transition-colors ${
                    currentLinePattern === 0
                      ? 'bg-[#E1ECFA] font-semibold text-[#2B579A]'
                      : 'text-[#201F1E] hover:bg-[#EDEBE9]'
                  }`}
                >
                  <span
                    className="h-3.5 w-3.5 rounded-[2px] border border-[#8A8886] bg-white"
                    style={{
                      backgroundImage:
                        'linear-gradient(135deg, transparent 45%, #B91C1C 45%, #B91C1C 55%, transparent 55%)',
                    }}
                  />
                  No Line
                </button>
              </div>

              <div className="mt-2 border-t border-[#E1DFDD] pt-1.5">
                <div className="mb-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                  Weight (pt)
                </div>
                <div className="grid grid-cols-3 gap-1">
                  {LINE_WEIGHTS_PT.map((pt) => (
                    <button
                      key={pt}
                      type="button"
                      onClick={() => {
                        setLineWeightPt(pt);
                        closePopover();
                      }}
                      className={`flex items-center justify-between gap-1 rounded border px-1.5 py-0.5 text-[10px] transition-colors ${
                        Math.abs(currentLineWeightPt - pt) < 0.05
                          ? 'border-[#2B579A] bg-[#E1ECFA] font-semibold text-[#2B579A]'
                          : 'border-[#D2D0CE] bg-white text-[#201F1E] hover:bg-[#EDEBE9]'
                      }`}
                    >
                      <span>{pt}</span>
                      <span
                        className="w-5 rounded-full bg-current"
                        style={{ height: `${Math.min(5, Math.max(1, pt * 0.75))}px` }}
                      />
                    </button>
                  ))}
                </div>
              </div>

              <div className="mt-2 border-t border-[#E1DFDD] pt-1.5">
                <div className="mb-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                  Dashes
                </div>
                <div className="grid grid-cols-2 gap-1">
                  {DASH_PRESETS.map((d) => (
                    <button
                      key={d.pattern}
                      type="button"
                      onClick={() => {
                        setLineDash(d.pattern);
                        closePopover();
                      }}
                      className={`flex items-center justify-between gap-1 rounded border px-1.5 py-1 text-[10px] transition-colors ${
                        currentLinePattern === d.pattern
                          ? 'border-[#2B579A] bg-[#E1ECFA] font-semibold text-[#2B579A]'
                          : 'border-[#D2D0CE] bg-white text-[#201F1E] hover:bg-[#EDEBE9]'
                      }`}
                    >
                      <span>{d.label}</span>
                      <svg width="26" height="6" viewBox="0 0 26 6" aria-hidden="true">
                        <line
                          x1="0"
                          y1="3"
                          x2="26"
                          y2="3"
                          stroke="currentColor"
                          strokeWidth="1.8"
                          strokeDasharray={d.dasharray}
                        />
                      </svg>
                    </button>
                  ))}
                </div>
              </div>

              <div className="mt-2 border-t border-[#E1DFDD] pt-1.5">
                <div className="mb-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                  Arrows
                </div>
                <div className="grid grid-cols-2 gap-1">
                  {ARROW_PRESETS.map((a) => {
                    const active = currentBeginArrow === a.begin && currentEndArrow === a.end;
                    return (
                      <button
                        key={a.label}
                        type="button"
                        onClick={() => {
                          setArrows(a.begin, a.end);
                          closePopover();
                        }}
                        className={`rounded border px-1.5 py-1 text-left text-[10px] transition-colors ${
                          active
                            ? 'border-[#2B579A] bg-[#E1ECFA] font-semibold text-[#2B579A]'
                            : 'border-[#D2D0CE] bg-white text-[#201F1E] hover:bg-[#EDEBE9]'
                        }`}
                      >
                        {a.label}
                      </button>
                    );
                  })}
                </div>
              </div>

              <div className="mt-2 border-t border-[#E1DFDD] pt-1.5">
                <div className="mb-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                  Corner Rounding (Shapes, Lines &amp; Connectors)
                </div>
                <div className="grid grid-cols-3 gap-1">
                  {ROUNDING_PRESETS_IN.map((r) => (
                    <button
                      key={r.value}
                      type="button"
                      onClick={() => {
                        setRounding(r.value);
                        closePopover();
                      }}
                      className={`rounded border px-1 py-0.5 text-[10px] transition-colors ${
                        Math.abs(currentRoundingIn - r.value) < 0.005
                          ? 'border-[#2B579A] bg-[#E1ECFA] font-semibold text-[#2B579A]'
                          : 'border-[#D2D0CE] bg-white text-[#201F1E] hover:bg-[#EDEBE9]'
                      }`}
                    >
                      {r.label}
                    </button>
                  ))}
                </div>
              </div>

              <div className="mt-2 border-t border-[#E1DFDD] pt-1.5">
                <div className="mb-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                  Line Jumps (Connectors)
                </div>
                <div className="flex items-center gap-1">
                  {LINE_JUMP_PRESETS.map((jp) => (
                    <button
                      key={jp.id}
                      type="button"
                      onClick={() => {
                        setLineJumps(jp.id);
                        closePopover();
                      }}
                      className={`flex-1 whitespace-nowrap rounded border px-1.5 py-0.5 text-[10px] transition-colors ${
                        currentLineJumpMode === jp.id
                          ? 'border-[#2B579A] bg-[#E1ECFA] font-semibold text-[#2B579A]'
                          : 'border-[#D2D0CE] bg-white text-[#201F1E] hover:bg-[#EDEBE9]'
                      }`}
                    >
                      {jp.label}
                    </button>
                  ))}
                </div>
              </div>
            </div>
          )}

          {popover.id === 'effects' && (
            <div className="p-2">
              <div className="mb-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                Shadow Presets
              </div>
              <div className="flex flex-col gap-0.5">
                {SHADOW_PRESETS.map((preset) => (
                  <button
                    key={preset.id}
                    type="button"
                    onClick={() => {
                      applyShadowPreset(preset);
                      closePopover();
                    }}
                    className={`flex items-center justify-between rounded px-2 py-1 text-left text-[11px] transition-colors ${
                      preset.id === 'none' && !hasShadow
                        ? 'bg-[#E1ECFA] font-semibold text-[#2B579A]'
                        : 'text-[#201F1E] hover:bg-[#EDEBE9]'
                    }`}
                  >
                    <span>{preset.label}</span>
                    <span
                      className="h-3.5 w-5 rounded-[2px] border border-[#2B579A]/60 bg-[#E1ECFA]"
                      style={
                        preset.pattern > 0
                          ? {
                              boxShadow: `${preset.offsetX * 50}px ${-preset.offsetY * 50}px ${preset.blur * 45}px ${currentShdwColor}66`,
                            }
                          : undefined
                      }
                    />
                  </button>
                ))}
              </div>
              <div className="mt-2 border-t border-[#E1DFDD] pt-1.5">
                <div className="mb-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                  Shadow Color
                </div>
                <div className="mb-1.5 flex items-center gap-1">
                  {SHADOW_SWATCHES.map((hex) => (
                    <button
                      key={hex}
                      type="button"
                      title={hex}
                      onClick={() => setShadowColor(hex)}
                      className={`h-5 w-5 rounded-[2px] border ${
                        currentShdwColor === hex
                          ? 'ring-2 ring-[#2B579A] ring-offset-1'
                          : 'border-[#C8C6C4]'
                      }`}
                      style={{ backgroundColor: hex }}
                    />
                  ))}
                </div>
                <CustomColorRow value={currentShdwColor} onChange={(hex) => setShadowColor(hex)} />
              </div>
            </div>
          )}

          {popover.id === 'textDirection' && (
            <div className="p-1.5">
              <div className="px-1 pb-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                Text Direction
              </div>
              <div className="flex flex-col gap-0.5">
                {(
                  [
                    { mode: 'horizontal', label: 'Horizontal (Left to Right)' },
                    { mode: 'rot90', label: 'Vertical Up (90°)' },
                    { mode: 'rot270', label: 'Vertical Down (270°)' },
                    { mode: 'rot180', label: 'Upside Down (180°)' },
                    { mode: 'stacked', label: 'Stacked Vertical' },
                    { mode: 'followLine', label: 'Follow Line Angle' },
                  ] as const
                ).map((item) => (
                  <button
                    key={item.mode}
                    type="button"
                    onClick={() => {
                      setSelectedTextDirection(item.mode);
                      closePopover();
                    }}
                    className={`flex w-full items-center justify-between rounded px-2 py-1 text-left text-[11px] transition-colors ${
                      currentTextDirMode === item.mode
                        ? 'bg-[#E1ECFA] font-semibold text-[#2B579A]'
                        : 'text-[#201F1E] hover:bg-[#E1ECFA] hover:text-[#2B579A]'
                    }`}
                  >
                    <span>{item.label}</span>
                    {item.mode === 'followLine' && isPrimaryOneD && (
                      <span className="rounded bg-[#E1ECFA] px-1 py-0 text-[9px] font-semibold text-[#2B579A]">
                        1-D
                      </span>
                    )}
                  </button>
                ))}
              </div>
              <form
                className="mt-1.5 border-t border-[#E1DFDD] pt-1.5"
                onSubmit={(e) => {
                  e.preventDefault();
                  const parsed = Number(customTextAngle);
                  if (!Number.isFinite(parsed)) return;
                  setSelectedTextDirection('custom', parsed);
                  closePopover();
                }}
              >
                <label
                  htmlFor="ribbon-custom-txt-angle"
                  className="mb-1 block px-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]"
                >
                  Custom Angle (°)
                </label>
                <div className="flex items-center gap-1 px-1">
                  <input
                    id="ribbon-custom-txt-angle"
                    type="number"
                    step={1}
                    value={customTextAngle}
                    onChange={(e) => setCustomTextAngle(e.target.value)}
                    className="h-6 w-full rounded border border-[#C8C6C4] bg-white px-1.5 font-mono text-[11px] text-[#201F1E] outline-none focus:border-[#2B579A]"
                  />
                  <button
                    type="submit"
                    className="h-6 shrink-0 rounded bg-[#2B579A] px-2 text-[11px] font-medium text-white hover:bg-[#1E447E]"
                  >
                    Apply
                  </button>
                </div>
              </form>
            </div>
          )}

          {popover.id === 'align' && (
            <div className="py-1">
              {alignItems.map((item) => (
                <button
                  key={item.mode}
                  type="button"
                  onClick={() => {
                    alignSelectedShapes(item.mode);
                    closePopover();
                  }}
                  className="flex w-full items-center gap-2 px-2.5 py-1.5 text-left text-[11px] text-[#201F1E] hover:bg-[#E1ECFA] hover:text-[#2B579A]"
                >
                  {item.icon}
                  {item.label}
                </button>
              ))}
            </div>
          )}

          {popover.id === 'distribute' && (
            <div className="py-1">
              {distributeItems.map((item) => (
                <button
                  key={item.mode}
                  type="button"
                  onClick={() => {
                    distributeSelectedShapes(item.mode);
                    closePopover();
                  }}
                  className="flex w-full items-center gap-2 px-2.5 py-1.5 text-left text-[11px] text-[#201F1E] hover:bg-[#E1ECFA] hover:text-[#2B579A]"
                >
                  {item.icon}
                  {item.label}
                </button>
              ))}
            </div>
          )}

          {popover.id === 'hyperlink' && (
            <form
              className="space-y-2 p-2.5"
              onSubmit={(e) => {
                e.preventDefault();
                handleAddHyperlink();
              }}
            >
              <div className="text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                Insert Hyperlink
              </div>
              <div>
                <label className="mb-0.5 block text-[10px] text-[#605E5C]" htmlFor="ribbon-hl-addr">
                  Address
                </label>
                <input
                  id="ribbon-hl-addr"
                  type="text"
                  autoFocus
                  placeholder="https://example.com"
                  value={hyperlinkAddress}
                  onChange={(e) => setHyperlinkAddress(e.target.value)}
                  className="w-full rounded border border-[#C8C6C4] bg-white px-2 py-1 text-[11px] text-[#201F1E] outline-none focus:border-[#2B579A]"
                />
              </div>
              <div>
                <label className="mb-0.5 block text-[10px] text-[#605E5C]" htmlFor="ribbon-hl-desc">
                  Description
                </label>
                <input
                  id="ribbon-hl-desc"
                  type="text"
                  placeholder="Link label (optional)"
                  value={hyperlinkDesc}
                  onChange={(e) => setHyperlinkDesc(e.target.value)}
                  className="w-full rounded border border-[#C8C6C4] bg-white px-2 py-1 text-[11px] text-[#201F1E] outline-none focus:border-[#2B579A]"
                />
              </div>
              <div className="flex justify-end gap-1.5 pt-0.5">
                <button
                  type="button"
                  onClick={closePopover}
                  className="rounded border border-[#C8C6C4] bg-white px-2.5 py-1 text-[11px] text-[#201F1E] hover:bg-[#EDEBE9]"
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  className="rounded bg-[#2B579A] px-2.5 py-1 text-[11px] font-medium text-white hover:bg-[#1E447E]"
                >
                  Add Link
                </button>
              </div>
            </form>
          )}

          {popover.id === 'size' && (
            <div className="py-1">
              <div className="px-2.5 pb-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                Paper Size
              </div>
              {PAPER_PRESET_IDS.map((sizeId) => {
                const spec = PAPER_SIZES[sizeId];
                const dims = isLandscapePage
                  ? `${Math.max(spec.widthIn, spec.heightIn)}" × ${Math.min(spec.widthIn, spec.heightIn)}"`
                  : `${Math.min(spec.widthIn, spec.heightIn)}" × ${Math.max(spec.widthIn, spec.heightIn)}"`;
                const current =
                  Math.abs(
                    Math.min(activePageW, activePageH) - Math.min(spec.widthIn, spec.heightIn),
                  ) < 0.05 &&
                  Math.abs(
                    Math.max(activePageW, activePageH) - Math.max(spec.widthIn, spec.heightIn),
                  ) < 0.05;
                return (
                  <button
                    key={sizeId}
                    type="button"
                    onClick={() => handleSetPaperSize(sizeId)}
                    className={`flex w-full items-center justify-between px-2.5 py-1.5 text-left text-[11px] transition-colors ${
                      current
                        ? 'bg-[#E1ECFA] font-semibold text-[#2B579A]'
                        : 'text-[#201F1E] hover:bg-[#E1ECFA] hover:text-[#2B579A]'
                    }`}
                  >
                    <span>{spec.name}</span>
                    <span className="text-[10px] text-[#605E5C]">{dims}</span>
                  </button>
                );
              })}
            </div>
          )}

          {popover.id === 'callout' && activePage && (
            <div className="py-1">
              <div className="px-2.5 pb-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                Callouts
              </div>
              {(stencils.find((st) => st.id === 'builtin-callouts')?.masters ?? []).map(
                (master, idx) => (
                  <button
                    key={master.uniqueId ?? `${master.name}-${idx}`}
                    type="button"
                    onClick={() => {
                      const pw = activePage.sheet.cells.PageWidth?.numericValue ?? 8.5;
                      const ph = activePage.sheet.cells.PageHeight?.numericValue ?? 11;
                      const off = ((activePage.shapes.length % 5) - 2) * 0.2;
                      dropMaster(master, pw * 0.5 + 1.0 + off, ph * 0.5 + 0.6 + off);
                      closePopover();
                    }}
                    className="flex w-full items-center justify-between px-2.5 py-1.5 text-left text-[11px] text-[#201F1E] transition-colors hover:bg-[#E1ECFA] hover:text-[#2B579A]"
                  >
                    <span className="truncate">{master.name}</span>
                  </button>
                ),
              )}
            </div>
          )}

          {popover.id === 'backgrounds' && activePage && (
            <div className="py-1">
              <div className="px-2.5 pb-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                Page Background
              </div>
              <button
                type="button"
                onClick={() => {
                  setPageBackground(activePage.id, undefined);
                  closePopover();
                }}
                className={`flex w-full items-center justify-between px-2.5 py-1.5 text-left text-[11px] transition-colors ${
                  activePage.backPageId === undefined
                    ? 'bg-[#E1ECFA] font-semibold text-[#2B579A]'
                    : 'text-[#201F1E] hover:bg-[#E1ECFA] hover:text-[#2B579A]'
                }`}
              >
                <span>None</span>
              </button>
              {backgroundPages.map((bg) => (
                <button
                  key={bg.id}
                  type="button"
                  onClick={() => {
                    setPageBackground(activePage.id, bg.id);
                    closePopover();
                  }}
                  className={`flex w-full items-center justify-between px-2.5 py-1.5 text-left text-[11px] transition-colors ${
                    activePage.backPageId === bg.id
                      ? 'bg-[#E1ECFA] font-semibold text-[#2B579A]'
                      : 'text-[#201F1E] hover:bg-[#E1ECFA] hover:text-[#2B579A]'
                  }`}
                >
                  <span className="truncate">{bg.name}</span>
                </button>
              ))}
              {backgroundPages.length === 0 && (
                <div className="px-2.5 py-1 text-[10px] italic text-[#605E5C]">
                  No background pages yet.
                </div>
              )}
              <div className="mt-1 border-t border-[#E1DFDD] pt-1">
                <button
                  type="button"
                  onClick={() => {
                    addPage({
                      isBackground: true,
                      name: `VBackground-${doc.pages.filter((p) => p.isBackground).length + 1}`,
                    });
                    closePopover();
                  }}
                  className="flex w-full items-center gap-1.5 px-2.5 py-1 text-left text-[11px] text-[#2B579A] hover:bg-[#E1ECFA]"
                >
                  <FilePlus2 className="h-3 w-3" />
                  New Background Page
                </button>
              </div>
            </div>
          )}
        </RibbonPopover>
      )}

      {confirmClearMastersOpen && (
        <ClearMasterLinkingDialog
          savedMastersCount={Object.keys(doc.masters).length}
          fileName={doc.metadata.fileName || 'Drawing1.vsdx'}
          onCancel={() => setConfirmClearMastersOpen(false)}
          onConfirm={() => {
            setConfirmClearMastersOpen(false);
            clearMasterLinking();
          }}
        />
      )}
    </nav>
  );
}

// ---------------------------------------------------------------------------
// Sub-components
// ---------------------------------------------------------------------------

function CustomColorRow({
  value,
  onChange,
}: {
  value: string;
  onChange: (hex: string) => void;
}) {
  return (
    <label className="mt-2 flex cursor-pointer items-center justify-between gap-2 rounded border border-[#D2D0CE] bg-[#FAF9F8] px-2 py-1 text-[10px] text-[#323130] hover:bg-[#EDEBE9]">
      <span>Custom Color</span>
      <span className="flex items-center gap-1.5">
        <span className="font-mono text-[10px] text-[#605E5C]">{value.toUpperCase()}</span>
        <input
          type="color"
          value={value}
          onChange={(e) => onChange(e.target.value.toUpperCase())}
          className="h-4 w-5 cursor-pointer border-0 bg-transparent p-0"
        />
      </span>
    </label>
  );
}

function ClearMasterLinkingDialog({
  savedMastersCount,
  fileName,
  onCancel,
  onConfirm,
}: {
  savedMastersCount: number;
  fileName: string;
  onCancel: () => void;
  onConfirm: () => void;
}) {
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        onCancel();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [onCancel]);

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-labelledby="clear-master-linking-title"
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/35 p-4"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) {
          onCancel();
        }
      }}
    >
      <div className="w-full max-w-[440px] overflow-hidden rounded-md border border-[#C8C6C4] bg-white shadow-2xl">
        <div className="flex items-center justify-between border-b border-[#E1DFDD] bg-[#F3F2F1] px-4 py-2.5">
          <div className="flex items-center gap-2">
            <AlertTriangle className="h-4 w-4 text-[#A4262C]" />
            <h2
              id="clear-master-linking-title"
              className="text-[13px] font-semibold text-[#201F1E]"
            >
              Clear Master Linking
            </h2>
          </div>
          <button
            type="button"
            onClick={onCancel}
            aria-label="Close"
            className="rounded px-1.5 py-0.5 text-sm leading-none text-[#605E5C] hover:bg-[#E1DFDD] hover:text-[#201F1E]"
          >
            ×
          </button>
        </div>

        <div className="space-y-2.5 px-4 py-3.5 text-[12px] leading-relaxed text-[#323130]">
          <p>
            Are you sure you want to clear all saved master data (
            <code className="rounded bg-[#F3F2F1] px-1 py-0.5 text-[11px]">
              visio/masters/masters.xml
            </code>
            ) from <span className="font-semibold text-[#201F1E]">{fileName}</span>?
          </p>
          <p className="text-[#605E5C]">
            This will detach all shapes from their Master links while preserving their current
            geometry, text, formatting, and data locally. Newly dropped shapes from updated
            stencils will use the latest stencil definitions.
          </p>
          <div className="rounded border border-[#E1DFDD] bg-[#FAF9F8] px-3 py-2 text-[11px] text-[#605E5C]">
            Saved masters in this sheet:{' '}
            <span className="font-semibold text-[#201F1E]">{savedMastersCount}</span>
          </div>
        </div>

        <div className="flex items-center justify-end gap-2 border-t border-[#E1DFDD] bg-[#FAF9F8] px-4 py-2.5">
          <button
            type="button"
            onClick={onCancel}
            className="rounded border border-[#C8C6C4] bg-white px-3 py-1.5 text-[12px] font-medium text-[#323130] hover:bg-[#F3F2F1]"
          >
            Cancel
          </button>
          <button
            type="button"
            onClick={onConfirm}
            className="inline-flex items-center gap-1.5 rounded bg-[#A4262C] px-3 py-1.5 text-[12px] font-medium text-white hover:bg-[#8E1F24]"
          >
            <Unlink className="h-3.5 w-3.5" />
            Clear Master Linking
          </button>
        </div>
      </div>
    </div>
  );
}
