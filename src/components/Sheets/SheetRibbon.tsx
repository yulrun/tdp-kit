import {
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  type ReactNode,
} from 'react';
import { createPortal } from 'react-dom';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  AlignVerticalJustifyCenter,
  AlignVerticalJustifyEnd,
  AlignVerticalJustifyStart,
  ArrowDownRight,
  ArrowUpRight,
  Bold,
  ChevronDown,
  ChevronUp,
  ClipboardPaste,
  Columns2,
  Columns3,
  Copy,
  Download,
  Eraser,
  FilePlus2,
  Filter,
  FilterX,
  Globe,
  Grid3x3,
  Highlighter,
  IndentDecrease,
  IndentIncrease,
  Italic,
  LayoutPanelLeft,
  Link2,
  Merge,
  MessageSquarePlus,
  Minus,
  Paintbrush,
  PaintBucket,
  PanelRight,
  PenLine,
  Percent,
  Pin,
  Plus,
  Printer,
  RefreshCw,
  Rows3,
  Scissors,
  Search,
  Sigma,
  SortAsc,
  SortDesc,
  Sparkles,
  Strikethrough,
  Table2,
  Tag,
  Trash2,
  Underline,
  WrapText,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import { cellKey, formatRangeA1 } from '@/core/sheets/cellAddress';
import { CONDITIONAL_STYLE_PRESETS } from '@/core/sheets/conditionalFormatting';
import {
  FONT_FAMILY_OPTIONS,
  FONT_SIZE_OPTIONS,
  NUMBER_FORMAT_PRESETS,
  resolveFreezePanesTarget,
} from '@/core/sheets/styleUtils';
import { exportWorkbookToPdf } from '@/core/sheets/formats/print/sheetPrint';
import { useEditorStore } from '@/store/useEditorStore';
import { useSheetStore } from '@/store/useSheetStore';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';
import type { SheetRibbonTabId } from '@/types/sheets';
import { SHELL_THEME_CLASSES, resolveShellTheme } from '@/utils/shellTheme';
import { BorderPickerPanel } from './BorderPickerPanel';
import { ImportGoogleSheetDialog } from './ImportGoogleSheetDialog';
import {
  SheetDefineNameDialog,
  SheetHyperlinkDialog,
  SheetNoteDialog,
} from './SheetDialogs';

const SHEET_TABS: Array<{ id: SheetRibbonTabId; label: string }> = [
  { id: 'home', label: 'Home' },
  { id: 'insert', label: 'Insert' },
  { id: 'pageLayout', label: 'Page Layout' },
  { id: 'formulas', label: 'Formulas' },
  { id: 'data', label: 'Data' },
  { id: 'review', label: 'Review' },
  { id: 'view', label: 'View' },
];

const QUICK_PALETTE = [
  '#FFFFFF', '#F3F2F1', '#D9D9D9', '#8A8886', '#323130', '#000000',
  '#FFC7CE', '#F8CBAD', '#FFEB9C', '#C6EFCE', '#BDD7EE', '#D9E1F2',
  '#FF0000', '#ED7D31', '#FFC000', '#217346', '#2B579A', '#7030A0',
  '#9C0006', '#C55A11', '#9C5700', '#006100', '#1F4E79', '#4A1D70',
];

type RibbonPopoverId =
  | 'freeze'
  | 'paste'
  | 'borders'
  | 'fillColor'
  | 'fontColor'
  | 'cf'
  | 'autoSum'
  | 'clear'
  | null;

function RibbonGroup({ label, children }: { label: string; children: ReactNode }) {
  return (
    <div className="flex shrink-0 flex-col justify-between border-r border-[#D2D0CE] pr-1.5 last:border-r-0">
      <div className="flex flex-1 items-center gap-0.5">{children}</div>
      <div className="pt-0.5 text-center text-[10px] leading-none text-[#605E5C]">{label}</div>
    </div>
  );
}

function RibbonLargeButton({
  icon,
  label,
  active,
  disabled,
  compact,
  title,
  onClick,
}: {
  icon: ReactNode;
  label: string;
  active?: boolean;
  disabled?: boolean;
  compact?: boolean;
  title?: string;
  onClick?: () => void;
}) {
  return (
    <button
      type="button"
      disabled={disabled}
      title={title ?? label}
      onClick={onClick}
      className={`flex flex-col items-center justify-center rounded border py-1 leading-tight transition-colors disabled:cursor-not-allowed disabled:opacity-40 ${
        compact
          ? 'h-[58px] min-w-[36px] px-1 text-[10px]'
          : 'h-[58px] min-w-[44px] px-1.5 text-[10.5px]'
      } ${
        active
          ? 'border-[#217346]/45 bg-[#D6EBDD] font-semibold text-[#185A36]'
          : 'border-transparent text-[#201F1E] hover:bg-[#E7F2EB]'
      }`}
    >
      {icon}
      <span className="mt-1 whitespace-nowrap">{label}</span>
    </button>
  );
}

function RibbonMiniButton({
  icon,
  label,
  active,
  disabled,
  title,
  onClick,
}: {
  icon: ReactNode;
  label: string;
  active?: boolean;
  disabled?: boolean;
  title?: string;
  onClick?: () => void;
}) {
  return (
    <button
      type="button"
      disabled={disabled}
      title={title ?? label}
      onClick={onClick}
      className={`flex items-center gap-1 rounded border px-1 py-0.5 text-[10px] leading-tight transition-colors disabled:cursor-not-allowed disabled:opacity-40 ${
        active
          ? 'border-[#217346]/45 bg-[#D6EBDD] font-medium text-[#185A36]'
          : 'border-transparent text-[#201F1E] hover:bg-[#E7F2EB]'
      }`}
    >
      {icon}
      <span className="whitespace-nowrap">{label}</span>
    </button>
  );
}

function RibbonSmallButton({
  icon,
  label,
  active,
  disabled,
  title,
  onClick,
}: {
  icon?: ReactNode;
  label?: string;
  active?: boolean;
  disabled?: boolean;
  title?: string;
  onClick?: () => void;
}) {
  return (
    <button
      type="button"
      disabled={disabled}
      title={title ?? label}
      onClick={onClick}
      className={`inline-flex h-[22px] items-center gap-1 rounded-[3px] px-1.5 text-[11px] transition-colors disabled:cursor-not-allowed disabled:opacity-45 ${
        active
          ? 'bg-[#D6EBDD] font-semibold text-[#185A36] ring-1 ring-[#217346]/40'
          : 'text-[#323130] hover:bg-[#E7F2EB]'
      }`}
    >
      {icon}
      {label && <span className="whitespace-nowrap">{label}</span>}
    </button>
  );
}

function PortaledPopover({
  anchorEl,
  width,
  testId,
  onClose,
  children,
}: {
  anchorEl: HTMLElement | null;
  width: number;
  testId?: string;
  onClose: () => void;
  children: ReactNode;
}) {
  const portalRef = useRef<HTMLDivElement | null>(null);
  const [pos, setPos] = useState<{ top: number; left: number } | null>(null);

  useLayoutEffect(() => {
    const update = () => {
      if (!anchorEl) return;
      const rect = anchorEl.getBoundingClientRect();
      setPos({
        top: rect.bottom + 2,
        left: Math.max(8, Math.min(rect.left, window.innerWidth - width - 8)),
      });
    };
    update();
    window.addEventListener('resize', update);
    window.addEventListener('scroll', update, true);
    return () => {
      window.removeEventListener('resize', update);
      window.removeEventListener('scroll', update, true);
    };
  }, [anchorEl, width]);

  useEffect(() => {
    const onDocDown = (e: MouseEvent) => {
      const target = e.target as Node;
      if (anchorEl?.contains(target)) return;
      if (portalRef.current?.contains(target)) return;
      onClose();
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    document.addEventListener('mousedown', onDocDown);
    document.addEventListener('keydown', onKeyDown);
    return () => {
      document.removeEventListener('mousedown', onDocDown);
      document.removeEventListener('keydown', onKeyDown);
    };
  }, [anchorEl, onClose]);

  if (!pos || typeof document === 'undefined') return null;
  return createPortal(
    <div
      ref={portalRef}
      data-testid={testId}
      className="fixed z-[9999] rounded border border-[#C8C6C4] bg-white py-1 text-[11px] text-[#323130] shadow-lg"
      style={{ top: pos.top, left: pos.left, width }}
    >
      {children}
    </div>,
    document.body,
  );
}

export function SheetRibbon() {
  const hasOpenDocument = useEditorStore((s) => s.hasOpenDocument);
  const showRibbon = useEditorStore((s) => s.showRibbon);
  const toggleViewOption = useEditorStore((s) => s.toggleViewOption);
  const setShowBackstage = useEditorStore((s) => s.setShowBackstage);

  const hasOpenWorkbook = useSheetStore((s) => s.hasOpenWorkbook);
  const openWorkbooks = useSheetStore((s) => s.openWorkbooks);
  const activeWorkbookId = useSheetStore((s) => s.activeWorkbookId);
  const activeCell = useSheetStore((s) => s.activeCell);
  const selection = useSheetStore((s) => s.selection);
  const activeRibbonTab = useSheetStore((s) => s.activeRibbonTab);
  const setActiveRibbonTab = useSheetStore((s) => s.setActiveRibbonTab);
  const showFormulaBar = useSheetStore((s) => s.showFormulaBar);
  const showGridlines = useSheetStore((s) => s.showGridlines);
  const showHeadings = useSheetStore((s) => s.showHeadings);
  const showFormulas = useSheetStore((s) => s.showFormulas);
  const toggleSheetViewOption = useSheetStore((s) => s.toggleSheetViewOption);
  const formatPainterStyle = useSheetStore((s) => s.formatPainterStyle);
  const startFormatPainter = useSheetStore((s) => s.startFormatPainter);
  const cancelFormatPainter = useSheetStore((s) => s.cancelFormatPainter);
  const setSheetInspectorTab = useSheetStore((s) => s.setSheetInspectorTab);
  const setShowFindReplace = useSheetStore((s) => s.setShowFindReplace);
  const addWorksheet = useSheetStore((s) => s.addWorksheet);
  const copySelection = useSheetStore((s) => s.copySelection);
  const pasteClipboard = useSheetStore((s) => s.pasteClipboard);
  const pasteSpecial = useSheetStore((s) => s.pasteSpecial);
  const insertRows = useSheetStore((s) => s.insertRows);
  const deleteRows = useSheetStore((s) => s.deleteRows);
  const insertCols = useSheetStore((s) => s.insertCols);
  const deleteCols = useSheetStore((s) => s.deleteCols);
  const autoFitColumns = useSheetStore((s) => s.autoFitColumns);
  const setFreezePanes = useSheetStore((s) => s.setFreezePanes);
  const recalculateWorkbook = useSheetStore((s) => s.recalculateWorkbook);
  const setZoom = useSheetStore((s) => s.setZoom);
  const zoom = useSheetStore((s) => s.zoom);
  const newWorkbook = useSheetStore((s) => s.newWorkbook);

  const toggleBold = useSheetStore((s) => s.toggleBold);
  const toggleItalic = useSheetStore((s) => s.toggleItalic);
  const toggleUnderline = useSheetStore((s) => s.toggleUnderline);
  const toggleStrike = useSheetStore((s) => s.toggleStrike);
  const setFontFamily = useSheetStore((s) => s.setFontFamily);
  const setFontSize = useSheetStore((s) => s.setFontSize);
  const stepFontSize = useSheetStore((s) => s.stepFontSize);
  const setFontColor = useSheetStore((s) => s.setFontColor);
  const setFillColor = useSheetStore((s) => s.setFillColor);
  const setHorizontalAlignment = useSheetStore((s) => s.setHorizontalAlignment);
  const setVerticalAlignment = useSheetStore((s) => s.setVerticalAlignment);
  const toggleWrapText = useSheetStore((s) => s.toggleWrapText);
  const adjustIndent = useSheetStore((s) => s.adjustIndent);
  const setNumberFormat = useSheetStore((s) => s.setNumberFormat);
  const adjustDecimals = useSheetStore((s) => s.adjustDecimals);
  const applyBorderPreset = useSheetStore((s) => s.applyBorderPreset);
  const borderColor = useSheetStore((s) => s.borderColor);
  const borderLineStyle = useSheetStore((s) => s.borderLineStyle);
  const borderWeight = useSheetStore((s) => s.borderWeight);
  const setBorderColor = useSheetStore((s) => s.setBorderColor);
  const setBorderLineStyle = useSheetStore((s) => s.setBorderLineStyle);
  const setBorderWeight = useSheetStore((s) => s.setBorderWeight);
  const clearSelection = useSheetStore((s) => s.clearSelection);
  const mergeSelection = useSheetStore((s) => s.mergeSelection);
  const unmergeSelection = useSheetStore((s) => s.unmergeSelection);
  const autoSumSelection = useSheetStore((s) => s.autoSumSelection);
  const sortSelection = useSheetStore((s) => s.sortSelection);
  const toggleAutoFilter = useSheetStore((s) => s.toggleAutoFilter);
  const clearAutoFilter = useSheetStore((s) => s.clearAutoFilter);
  const removeDuplicatesInSelection = useSheetStore((s) => s.removeDuplicatesInSelection);
  const addConditionalFormat = useSheetStore((s) => s.addConditionalFormat);
  const clearConditionalFormats = useSheetStore((s) => s.clearConditionalFormats);
  const tracePrecedents = useSheetStore((s) => s.tracePrecedents);
  const traceDependents = useSheetStore((s) => s.traceDependents);
  const clearFormulaAudit = useSheetStore((s) => s.clearFormulaAudit);
  const formulaAudit = useSheetStore((s) => s.formulaAudit);
  const setCellComment = useSheetStore((s) => s.setCellComment);
  const setCellHyperlink = useSheetStore((s) => s.setCellHyperlink);
  const updatePrintSetup = useSheetStore((s) => s.updatePrintSetup);
  const drawingToolMode = useSheetStore((s) => s.drawingToolMode);
  const setDrawingToolMode = useSheetStore((s) => s.setDrawingToolMode);
  const setStatusMessage = useEditorStore((s) => s.setStatusMessage);

  const activeMode = useWorkspaceStore((s) => s.activeMode);
  const layoutMode = useWorkspaceStore((s) => s.layoutMode);
  const toggleSplitMode = useWorkspaceStore((s) => s.toggleSplitMode);
  const showSheetInspectorPane = useWorkspaceStore((s) => s.showSheetInspectorPane);
  const toggleSheetInspectorPane = useWorkspaceStore((s) => s.toggleSheetInspectorPane);
  const setShowSheetInspectorPane = useWorkspaceStore((s) => s.setShowSheetInspectorPane);

  const [openPopover, setOpenPopover] = useState<RibbonPopoverId>(null);
  const [noteDialogOpen, setNoteDialogOpen] = useState(false);
  const [linkDialogOpen, setLinkDialogOpen] = useState(false);
  const [nameDialogOpen, setNameDialogOpen] = useState(false);
  const [googleDialogOpen, setGoogleDialogOpen] = useState(false);

  const anchorRefs = useRef<Record<string, HTMLElement | null>>({});

  const activeSession = openWorkbooks.find((s) => s.id === activeWorkbookId);
  const activeSheet = activeSession?.workbook.sheets.find(
    (ws) => ws.id === activeSession.activeSheetId,
  );
  const activeCellObj = activeSheet?.cells[cellKey(activeCell.row, activeCell.col)];
  const activeStyle =
    activeCellObj?.styleId && activeSession
      ? activeSession.workbook.styles[activeCellObj.styleId]
      : undefined;

  const isFrozen = Boolean(activeSheet && (activeSheet.frozenRows > 0 || activeSheet.frozenCols > 0));
  const freezeTarget = resolveFreezePanesTarget(
    activeCell,
    selection,
    activeSheet?.rowCount ?? 1000,
    activeSheet?.colCount ?? 100,
  );

  const hasSelectionMerge = Boolean(
    activeSheet?.merges.some(
      (m) =>
        m.startRow <= selection.endRow &&
        m.endRow >= selection.startRow &&
        m.startCol <= selection.endCol &&
        m.endCol >= selection.startCol,
    ),
  );

  const openInspector = (tab: 'format' | 'rules' | 'audit') => {
    setSheetInspectorTab(tab);
    setShowSheetInspectorPane(true);
  };

  const syncSystemClipboard = (payload: { tsv: string; html: string } | null) => {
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
      // Ignore permission errors
    }
  };

  const handleRibbonPaste = () => {
    if (typeof navigator !== 'undefined' && typeof navigator.clipboard?.readText === 'function') {
      void navigator.clipboard
        .readText()
        .then((text) => pasteClipboard({ text }))
        .catch(() => pasteClipboard());
    } else {
      pasteClipboard();
    }
  };

  const shellTheme = resolveShellTheme({
    hasOpenVisio: hasOpenDocument,
    hasOpenWorkbook,
    activeMode,
    layoutMode,
  });
  const theme = SHELL_THEME_CLASSES[shellTheme];

  const handleTabClick = (tab: SheetRibbonTabId) => {
    setOpenPopover(null);
    setActiveRibbonTab(tab);
    if (!showRibbon) toggleViewOption('showRibbon');
  };

  const togglePopover = (id: RibbonPopoverId) => {
    setOpenPopover((curr) => (curr === id ? null : id));
  };

  const currentFillColor = activeStyle?.fill?.pattern !== 'none' ? activeStyle?.fill?.color : undefined;
  const currentFontColor = activeStyle?.font?.color ?? '#000000';
  const printSetup = activeSheet?.printSetup;

  return (
    <div className="no-print flex shrink-0 flex-col border-b border-[#D2D0CE] bg-[#F3F2F1] select-none">
      {/* Tab Strip */}
      <div className={`flex h-7 items-end justify-between ${theme.barBg} px-1 pt-0.5 text-[12px] transition-colors`}>
        <div className="flex items-end">
          <button
            type="button"
            onClick={() => setShowBackstage(true)}
            className={`mr-1 rounded-t ${theme.fileBtn} px-3.5 py-1 leading-none font-medium text-white transition-colors`}
          >
            File
          </button>

          {SHEET_TABS.map((tab) => {
            const isActive = showRibbon && activeRibbonTab === tab.id;
            return (
              <button
                key={tab.id}
                type="button"
                onClick={() => handleTabClick(tab.id)}
                onDoubleClick={() => toggleViewOption('showRibbon')}
                className={`px-3.5 py-1 leading-none transition-colors ${
                  isActive
                    ? `rounded-t bg-[#F3F2F1] font-semibold ${theme.activeTabText}`
                    : 'text-white/90 hover:bg-white/15'
                }`}
              >
                {tab.label}
              </button>
            );
          })}
        </div>

        <div className="ml-auto flex items-center gap-1.5">
          {isFrozen && activeSheet && (
            <span
              className="mb-0.5 rounded bg-white/15 px-1.5 py-0.5 text-[10px] font-medium text-white"
              title="Click View -> Freeze Panes to change or unfreeze"
            >
              Frozen: {activeSheet.frozenRows}R × {activeSheet.frozenCols}C
            </span>
          )}
          <button
            type="button"
            onClick={() => toggleViewOption('showRibbon')}
            title={showRibbon ? 'Collapse the Ribbon (Ctrl+F1)' : 'Expand the Ribbon (Ctrl+F1)'}
            aria-label={showRibbon ? 'Collapse the Ribbon' : 'Expand the Ribbon'}
            className="mb-0.5 flex h-5 w-6 items-center justify-center rounded text-white/85 transition-colors hover:bg-white/15 hover:text-white"
          >
            {showRibbon ? (
              <ChevronUp className="h-3.5 w-3.5" />
            ) : (
              <ChevronDown className="h-3.5 w-3.5" />
            )}
          </button>
        </div>
      </div>

      {/* Ribbon Content (exact 90px to match Visio Ribbon height) */}
      {showRibbon && (
        <div className="flex h-[90px] items-stretch gap-1.5 overflow-x-auto overflow-y-hidden bg-[#F3F2F1] px-1.5 py-1">
          {activeRibbonTab === 'home' && (
            <>
              <RibbonGroup label="Clipboard">
                <div
                  ref={(el) => {
                    anchorRefs.current.paste = el;
                  }}
                  className="flex flex-col items-center"
                >
                  <button
                    type="button"
                    title="Paste (Ctrl+V)"
                    onClick={handleRibbonPaste}
                    className="flex h-[40px] w-[38px] items-center justify-center rounded-t border border-transparent text-[#201F1E] hover:bg-[#E7F2EB]"
                  >
                    <ClipboardPaste className="h-[18px] w-[18px] text-[#217346]" />
                  </button>
                  <button
                    type="button"
                    title="Paste Special"
                    onClick={() => togglePopover('paste')}
                    className="flex h-[18px] w-[38px] items-center justify-center gap-0.5 rounded-b border border-transparent text-[9.5px] text-[#201F1E] hover:bg-[#E7F2EB]"
                  >
                    Paste
                    <ChevronDown className="h-2.5 w-2.5" />
                  </button>
                </div>
                {openPopover === 'paste' && (
                  <PortaledPopover
                    anchorEl={anchorRefs.current.paste}
                    width={156}
                    onClose={() => setOpenPopover(null)}
                  >
                    {[
                      { label: 'Paste All', action: handleRibbonPaste },
                      { label: 'Values Only', action: () => pasteSpecial('values') },
                      { label: 'Formulas Only', action: () => pasteSpecial('formulas') },
                      { label: 'Formats Only', action: () => pasteSpecial('formats') },
                    ].map((opt) => (
                      <button
                        key={opt.label}
                        type="button"
                        onClick={() => {
                          opt.action();
                          setOpenPopover(null);
                        }}
                        className="flex w-full items-center px-3 py-1.5 text-left hover:bg-[#E7F2EB]"
                      >
                        {opt.label}
                      </button>
                    ))}
                  </PortaledPopover>
                )}
                <div className="flex flex-col justify-center gap-0.5">
                  <RibbonMiniButton
                    icon={<Scissors className="h-3 w-3" />}
                    label="Cut"
                    title="Cut (Ctrl+X)"
                    onClick={() => syncSystemClipboard(copySelection(true))}
                  />
                  <RibbonMiniButton
                    icon={<Copy className="h-3 w-3" />}
                    label="Copy"
                    title="Copy (Ctrl+C)"
                    onClick={() => syncSystemClipboard(copySelection(false))}
                  />
                  <RibbonMiniButton
                    icon={<Paintbrush className="h-3 w-3" />}
                    label="Painter"
                    active={Boolean(formatPainterStyle)}
                    title="Format Painter — copy formatting to another range"
                    onClick={() =>
                      formatPainterStyle ? cancelFormatPainter() : startFormatPainter()
                    }
                  />
                </div>
              </RibbonGroup>

              <RibbonGroup label="Font">
                <div className="flex flex-col gap-1">
                  <div className="flex items-center gap-0.5">
                    <select
                      aria-label="Font family"
                      value={activeStyle?.font?.family ?? 'Calibri'}
                      onChange={(e) => setFontFamily(e.target.value)}
                      className="h-[22px] w-[96px] rounded border border-[#C8C6C4] bg-white px-1 text-[10.5px] text-[#201F1E] focus:border-[#217346] focus:outline-none"
                    >
                      {FONT_FAMILY_OPTIONS.map((f) => (
                        <option key={f} value={f}>
                          {f}
                        </option>
                      ))}
                    </select>
                    <select
                      aria-label="Font size"
                      value={activeStyle?.font?.size ?? 11}
                      onChange={(e) => setFontSize(Number(e.target.value))}
                      className="h-[22px] w-[42px] rounded border border-[#C8C6C4] bg-white px-0.5 text-[10.5px] text-[#201F1E] focus:border-[#217346] focus:outline-none"
                    >
                      {FONT_SIZE_OPTIONS.map((sz) => (
                        <option key={sz} value={sz}>
                          {sz}
                        </option>
                      ))}
                    </select>
                    <RibbonSmallButton
                      label="A+"
                      title="Increase Font Size"
                      onClick={() => stepFontSize(1)}
                    />
                    <RibbonSmallButton
                      label="A-"
                      title="Decrease Font Size"
                      onClick={() => stepFontSize(-1)}
                    />
                  </div>
                  <div className="flex items-center gap-0.5">
                    <RibbonSmallButton
                      icon={<Bold className="h-3.5 w-3.5" />}
                      active={Boolean(activeStyle?.font?.bold)}
                      title="Bold (Ctrl+B)"
                      onClick={toggleBold}
                    />
                    <RibbonSmallButton
                      icon={<Italic className="h-3.5 w-3.5" />}
                      active={Boolean(activeStyle?.font?.italic)}
                      title="Italic (Ctrl+I)"
                      onClick={toggleItalic}
                    />
                    <RibbonSmallButton
                      icon={<Underline className="h-3.5 w-3.5" />}
                      active={Boolean(activeStyle?.font?.underline)}
                      title="Underline (Ctrl+U)"
                      onClick={toggleUnderline}
                    />
                    <RibbonSmallButton
                      icon={<Strikethrough className="h-3.5 w-3.5" />}
                      active={Boolean(activeStyle?.font?.strike)}
                      title="Strikethrough"
                      onClick={toggleStrike}
                    />
                    <div
                      ref={(el) => {
                        anchorRefs.current.borders = el;
                      }}
                    >
                      <button
                        type="button"
                        title="Borders"
                        onClick={() => togglePopover('borders')}
                        className="inline-flex h-[22px] items-center gap-0.5 rounded-[3px] px-1 hover:bg-[#E7F2EB]"
                      >
                        <span className="inline-flex flex-col items-center justify-center">
                          <Grid3x3 className="h-3 w-3 text-[#323130]" />
                          <span
                            className="h-[3px] w-3.5 rounded-[1px] border border-[#C8C6C4]"
                            style={{ backgroundColor: borderColor }}
                          />
                        </span>
                        <ChevronDown className="h-2.5 w-2.5 text-[#605E5C]" />
                      </button>
                    </div>
                    {openPopover === 'borders' && (
                      <PortaledPopover
                        anchorEl={anchorRefs.current.borders}
                        width={286}
                        testId="sheet-borders-menu"
                        onClose={() => setOpenPopover(null)}
                      >
                        <BorderPickerPanel
                          color={borderColor}
                          lineStyle={borderLineStyle}
                          weight={borderWeight}
                          onChangeColor={setBorderColor}
                          onChangeLineStyle={setBorderLineStyle}
                          onChangeWeight={setBorderWeight}
                          onApplyPreset={(preset) => {
                            applyBorderPreset(preset);
                            setOpenPopover(null);
                          }}
                        />
                      </PortaledPopover>
                    )}

                    <div
                      ref={(el) => {
                        anchorRefs.current.fillColor = el;
                      }}
                    >
                      <button
                        type="button"
                        title="Fill Color"
                        onClick={() => togglePopover('fillColor')}
                        className="inline-flex h-[22px] flex-col items-center justify-center rounded-[3px] px-1 hover:bg-[#E7F2EB]"
                      >
                        <PaintBucket className="h-3 w-3 text-[#323130]" />
                        <span
                          className="h-[3px] w-3.5 rounded-[1px] border border-[#C8C6C4]"
                          style={{ backgroundColor: currentFillColor ?? '#FFFFFF' }}
                        />
                      </button>
                    </div>
                    {openPopover === 'fillColor' && (
                      <PortaledPopover
                        anchorEl={anchorRefs.current.fillColor}
                        width={172}
                        onClose={() => setOpenPopover(null)}
                      >
                        <div className="px-2 pb-1 text-[10px] font-semibold text-[#605E5C]">
                          Fill Color
                        </div>
                        <div className="grid grid-cols-6 gap-1 px-2 pb-1.5">
                          {QUICK_PALETTE.map((hex) => (
                            <button
                              key={hex}
                              type="button"
                              title={hex}
                              onClick={() => {
                                setFillColor(hex);
                                setOpenPopover(null);
                              }}
                              className="h-5 w-5 rounded-[2px] border border-[#C8C6C4] hover:scale-110"
                              style={{ backgroundColor: hex }}
                            />
                          ))}
                        </div>
                        <button
                          type="button"
                          onClick={() => {
                            setFillColor(null);
                            setOpenPopover(null);
                          }}
                          className="flex w-full items-center border-t border-[#EDEBE9] px-2.5 py-1 text-left hover:bg-[#E7F2EB]"
                        >
                          No Fill
                        </button>
                      </PortaledPopover>
                    )}

                    <div
                      ref={(el) => {
                        anchorRefs.current.fontColor = el;
                      }}
                    >
                      <button
                        type="button"
                        title="Font Color"
                        onClick={() => togglePopover('fontColor')}
                        className="inline-flex h-[22px] flex-col items-center justify-center rounded-[3px] px-1 hover:bg-[#E7F2EB]"
                      >
                        <span className="text-[11px] font-bold leading-none text-[#201F1E]">A</span>
                        <span
                          className="h-[3px] w-3.5 rounded-[1px]"
                          style={{ backgroundColor: currentFontColor }}
                        />
                      </button>
                    </div>
                    {openPopover === 'fontColor' && (
                      <PortaledPopover
                        anchorEl={anchorRefs.current.fontColor}
                        width={172}
                        onClose={() => setOpenPopover(null)}
                      >
                        <div className="px-2 pb-1 text-[10px] font-semibold text-[#605E5C]">
                          Font Color
                        </div>
                        <div className="grid grid-cols-6 gap-1 px-2 pb-1.5">
                          {QUICK_PALETTE.map((hex) => (
                            <button
                              key={hex}
                              type="button"
                              title={hex}
                              onClick={() => {
                                setFontColor(hex);
                                setOpenPopover(null);
                              }}
                              className="h-5 w-5 rounded-[2px] border border-[#C8C6C4] hover:scale-110"
                              style={{ backgroundColor: hex }}
                            />
                          ))}
                        </div>
                        <button
                          type="button"
                          onClick={() => {
                            setFontColor(null);
                            setOpenPopover(null);
                          }}
                          className="flex w-full items-center border-t border-[#EDEBE9] px-2.5 py-1 text-left hover:bg-[#E7F2EB]"
                        >
                          Automatic (Black)
                        </button>
                      </PortaledPopover>
                    )}
                  </div>
                </div>
              </RibbonGroup>

              <RibbonGroup label="Alignment">
                <div className="flex flex-col gap-1">
                  <div className="flex items-center gap-0.5">
                    <RibbonSmallButton
                      icon={<AlignVerticalJustifyStart className="h-3.5 w-3.5" />}
                      active={activeStyle?.alignment?.vertical === 'top'}
                      title="Top Align"
                      onClick={() => setVerticalAlignment('top')}
                    />
                    <RibbonSmallButton
                      icon={<AlignVerticalJustifyCenter className="h-3.5 w-3.5" />}
                      active={activeStyle?.alignment?.vertical === 'middle'}
                      title="Middle Align"
                      onClick={() => setVerticalAlignment('middle')}
                    />
                    <RibbonSmallButton
                      icon={<AlignVerticalJustifyEnd className="h-3.5 w-3.5" />}
                      active={activeStyle?.alignment?.vertical === 'bottom'}
                      title="Bottom Align"
                      onClick={() => setVerticalAlignment('bottom')}
                    />
                    <span className="mx-0.5 h-3.5 w-px bg-[#D2D0CE]" />
                    <RibbonSmallButton
                      icon={<IndentDecrease className="h-3.5 w-3.5" />}
                      title="Decrease Indent"
                      onClick={() => adjustIndent(-1)}
                    />
                    <RibbonSmallButton
                      icon={<IndentIncrease className="h-3.5 w-3.5" />}
                      title="Increase Indent"
                      onClick={() => adjustIndent(1)}
                    />
                  </div>
                  <div className="flex items-center gap-0.5">
                    <RibbonSmallButton
                      icon={<AlignLeft className="h-3.5 w-3.5" />}
                      active={activeStyle?.alignment?.horizontal === 'left'}
                      title="Align Left"
                      onClick={() => setHorizontalAlignment('left')}
                    />
                    <RibbonSmallButton
                      icon={<AlignCenter className="h-3.5 w-3.5" />}
                      active={activeStyle?.alignment?.horizontal === 'center'}
                      title="Align Center"
                      onClick={() => setHorizontalAlignment('center')}
                    />
                    <RibbonSmallButton
                      icon={<AlignRight className="h-3.5 w-3.5" />}
                      active={activeStyle?.alignment?.horizontal === 'right'}
                      title="Align Right"
                      onClick={() => setHorizontalAlignment('right')}
                    />
                    <RibbonSmallButton
                      icon={<WrapText className="h-3.5 w-3.5" />}
                      active={Boolean(activeStyle?.alignment?.wrapText)}
                      title="Wrap Text"
                      onClick={toggleWrapText}
                    />
                    <RibbonSmallButton
                      icon={<Merge className="h-3.5 w-3.5" />}
                      active={hasSelectionMerge}
                      title={hasSelectionMerge ? 'Unmerge Cells' : 'Merge & Center'}
                      onClick={() => (hasSelectionMerge ? unmergeSelection() : mergeSelection(true))}
                    />
                  </div>
                </div>
              </RibbonGroup>

              <RibbonGroup label="Number">
                <div className="flex flex-col gap-1">
                  <select
                    aria-label="Number format"
                    value={activeStyle?.numFmt ?? 'General'}
                    onChange={(e) => {
                      const preset = NUMBER_FORMAT_PRESETS.find((p) => p.numFmt === e.target.value);
                      setNumberFormat(e.target.value, preset?.numFmtId);
                    }}
                    className="h-[22px] w-[108px] rounded border border-[#C8C6C4] bg-white px-1 text-[10.5px] text-[#201F1E] focus:border-[#217346] focus:outline-none"
                  >
                    {NUMBER_FORMAT_PRESETS.map((p) => (
                      <option key={p.id} value={p.numFmt}>
                        {p.label}
                      </option>
                    ))}
                    {!NUMBER_FORMAT_PRESETS.some(
                      (p) => p.numFmt === (activeStyle?.numFmt ?? 'General'),
                    ) && (
                      <option value={activeStyle?.numFmt ?? 'General'}>
                        Custom ({activeStyle?.numFmt})
                      </option>
                    )}
                  </select>
                  <div className="flex items-center gap-0.5">
                    <RibbonSmallButton
                      label="$"
                      title="Currency Format"
                      onClick={() => setNumberFormat('$#,##0.00')}
                    />
                    <RibbonSmallButton
                      icon={<Percent className="h-3.5 w-3.5" />}
                      title="Percentage Format"
                      onClick={() => setNumberFormat('0.00%', 10)}
                    />
                    <RibbonSmallButton
                      label=","
                      title="Comma Style"
                      onClick={() => setNumberFormat('#,##0.00', 4)}
                    />
                    <RibbonSmallButton
                      label=".0→"
                      title="Increase Decimal"
                      onClick={() => adjustDecimals(1)}
                    />
                    <RibbonSmallButton
                      label="←.0"
                      title="Decrease Decimal"
                      onClick={() => adjustDecimals(-1)}
                    />
                  </div>
                </div>
              </RibbonGroup>

              <RibbonGroup label="Styles">
                <div
                  ref={(el) => {
                    anchorRefs.current.cf = el;
                  }}
                >
                  <RibbonLargeButton
                    icon={<Highlighter className="h-[18px] w-[18px] text-[#217346]" />}
                    label="Cond. Format"
                    compact
                    title="Conditional Formatting rules"
                    onClick={() => togglePopover('cf')}
                  />
                </div>
                {openPopover === 'cf' && (
                  <PortaledPopover
                    anchorEl={anchorRefs.current.cf}
                    width={216}
                    onClose={() => setOpenPopover(null)}
                  >
                    <div className="px-3 py-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                      Quick Rules ({formatRangeA1(selection)})
                    </div>
                    <button
                      type="button"
                      onClick={() => {
                        addConditionalFormat({
                          range: selection,
                          operator: 'greaterThan',
                          value1: '0',
                          style: CONDITIONAL_STYLE_PRESETS[2].style,
                        });
                        setOpenPopover(null);
                      }}
                      className="flex w-full items-center px-3 py-1.5 text-left hover:bg-[#E7F2EB]"
                    >
                      Greater Than 0 (Green)
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        addConditionalFormat({
                          range: selection,
                          operator: 'lessThan',
                          value1: '0',
                          style: CONDITIONAL_STYLE_PRESETS[0].style,
                        });
                        setOpenPopover(null);
                      }}
                      className="flex w-full items-center px-3 py-1.5 text-left hover:bg-[#E7F2EB]"
                    >
                      Less Than 0 (Red)
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        addConditionalFormat({
                          range: selection,
                          operator: 'duplicateValues',
                          style: CONDITIONAL_STYLE_PRESETS[0].style,
                        });
                        setOpenPopover(null);
                      }}
                      className="flex w-full items-center px-3 py-1.5 text-left hover:bg-[#E7F2EB]"
                    >
                      Highlight Duplicate Values
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        addConditionalFormat({
                          range: selection,
                          operator: 'dataBar',
                          style: { barColor: '#638EC6' },
                        });
                        setOpenPopover(null);
                      }}
                      className="flex w-full items-center px-3 py-1.5 text-left hover:bg-[#E7F2EB]"
                    >
                      Blue Data Bars
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        addConditionalFormat({
                          range: selection,
                          operator: 'colorScale',
                          style: { minColor: '#F8696B', midColor: '#FFEB84', maxColor: '#63BE7B' },
                        });
                        setOpenPopover(null);
                      }}
                      className="flex w-full items-center px-3 py-1.5 text-left hover:bg-[#E7F2EB]"
                    >
                      Green–Yellow–Red Color Scale
                    </button>
                    <div className="my-1 border-t border-[#EDEBE9]" />
                    <button
                      type="button"
                      onClick={() => {
                        openInspector('rules');
                        setOpenPopover(null);
                      }}
                      className="flex w-full items-center px-3 py-1.5 text-left font-medium text-[#185A36] hover:bg-[#E7F2EB]"
                    >
                      Manage Rules...
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        clearConditionalFormats(true);
                        setOpenPopover(null);
                      }}
                      className="flex w-full items-center px-3 py-1.5 text-left hover:bg-[#E7F2EB]"
                    >
                      Clear Rules from Selection
                    </button>
                  </PortaledPopover>
                )}
                <RibbonLargeButton
                  icon={<Sparkles className="h-[18px] w-[18px] text-[#217346]" />}
                  label="Format"
                  compact
                  title="Open Format Cells Inspector"
                  onClick={() => openInspector('format')}
                />
              </RibbonGroup>

              <RibbonGroup label="Cells">
                <div className="flex flex-col justify-center gap-0.5">
                  <RibbonMiniButton
                    icon={<Rows3 className="h-3 w-3" />}
                    label="Ins Row"
                    onClick={() => insertRows(activeCell.row, 1)}
                  />
                  <RibbonMiniButton
                    icon={<Columns3 className="h-3 w-3" />}
                    label="Ins Col"
                    onClick={() => insertCols(activeCell.col, 1)}
                  />
                  <RibbonMiniButton
                    icon={<Plus className="h-3 w-3" />}
                    label="New Sheet"
                    onClick={() => addWorksheet()}
                  />
                </div>
                <div className="flex flex-col justify-center gap-0.5">
                  <RibbonMiniButton
                    icon={<Trash2 className="h-3 w-3" />}
                    label="Del Row"
                    onClick={() => deleteRows(activeCell.row, 1)}
                  />
                  <RibbonMiniButton
                    icon={<Trash2 className="h-3 w-3" />}
                    label="Del Col"
                    onClick={() => deleteCols(activeCell.col, 1)}
                  />
                  <RibbonMiniButton
                    icon={<FilePlus2 className="h-3 w-3" />}
                    label="New Book"
                    onClick={() => newWorkbook()}
                  />
                </div>
              </RibbonGroup>

              <RibbonGroup label="Editing">
                <div
                  ref={(el) => {
                    anchorRefs.current.autoSum = el;
                  }}
                  className="flex flex-col items-center"
                >
                  <button
                    type="button"
                    title="AutoSum (Alt+=)"
                    onClick={() => autoSumSelection('SUM')}
                    className="flex h-[40px] w-[42px] items-center justify-center rounded-t border border-transparent hover:bg-[#E7F2EB]"
                  >
                    <Sigma className="h-[18px] w-[18px] text-[#217346]" />
                  </button>
                  <button
                    type="button"
                    title="More AutoSum functions"
                    onClick={() => togglePopover('autoSum')}
                    className="flex h-[18px] w-[42px] items-center justify-center gap-0.5 rounded-b border border-transparent text-[9.5px] hover:bg-[#E7F2EB]"
                  >
                    Sum
                    <ChevronDown className="h-2.5 w-2.5" />
                  </button>
                </div>
                {openPopover === 'autoSum' && (
                  <PortaledPopover
                    anchorEl={anchorRefs.current.autoSum}
                    width={140}
                    onClose={() => setOpenPopover(null)}
                  >
                    {['SUM', 'AVERAGE', 'COUNT', 'MAX', 'MIN'].map((fn) => (
                      <button
                        key={fn}
                        type="button"
                        onClick={() => {
                          autoSumSelection(fn);
                          setOpenPopover(null);
                        }}
                        className="flex w-full items-center px-3 py-1.5 text-left hover:bg-[#E7F2EB]"
                      >
                        {fn}
                      </button>
                    ))}
                  </PortaledPopover>
                )}

                <div className="flex flex-col justify-center gap-0.5">
                  <div
                    ref={(el) => {
                      anchorRefs.current.clear = el;
                    }}
                  >
                    <RibbonMiniButton
                      icon={<Eraser className="h-3 w-3" />}
                      label="Clear"
                      onClick={() => togglePopover('clear')}
                    />
                  </div>
                  {openPopover === 'clear' && (
                    <PortaledPopover
                      anchorEl={anchorRefs.current.clear}
                      width={146}
                      onClose={() => setOpenPopover(null)}
                    >
                      <button
                        type="button"
                        onClick={() => {
                          clearSelection('all');
                          setOpenPopover(null);
                        }}
                        className="flex w-full px-3 py-1.5 text-left hover:bg-[#E7F2EB]"
                      >
                        Clear All
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          clearSelection('formats');
                          setOpenPopover(null);
                        }}
                        className="flex w-full px-3 py-1.5 text-left hover:bg-[#E7F2EB]"
                      >
                        Clear Formats
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          clearSelection('contents');
                          setOpenPopover(null);
                        }}
                        className="flex w-full px-3 py-1.5 text-left hover:bg-[#E7F2EB]"
                      >
                        Clear Contents
                      </button>
                    </PortaledPopover>
                  )}
                  <RibbonMiniButton
                    icon={<Search className="h-3 w-3" />}
                    label="Find"
                    title="Find & Replace (Ctrl+F / Ctrl+H)"
                    onClick={() => setShowFindReplace(true, 'find')}
                  />
                  <RibbonMiniButton
                    icon={<Filter className="h-3 w-3" />}
                    label="Filter"
                    active={Boolean(activeSheet?.autoFilter)}
                    onClick={toggleAutoFilter}
                  />
                </div>
              </RibbonGroup>
            </>
          )}

          {activeRibbonTab === 'insert' && (
            <>
              <RibbonGroup label="Tables">
                <RibbonLargeButton
                  icon={<Table2 className="h-5 w-5 text-[#217346]" />}
                  label="New Sheet"
                  onClick={() => addWorksheet()}
                />
                <RibbonLargeButton
                  icon={<Filter className="h-5 w-5 text-[#217346]" />}
                  label="AutoFilter"
                  active={Boolean(activeSheet?.autoFilter)}
                  onClick={toggleAutoFilter}
                />
              </RibbonGroup>
              <RibbonGroup label="Structure">
                <RibbonLargeButton
                  icon={<Rows3 className="h-5 w-5 text-[#217346]" />}
                  label="Insert Row"
                  title="Insert row above active cell"
                  onClick={() => insertRows(activeCell.row, 1)}
                />
                <RibbonLargeButton
                  icon={<Columns3 className="h-5 w-5 text-[#217346]" />}
                  label="Insert Col"
                  title="Insert column left of active cell"
                  onClick={() => insertCols(activeCell.col, 1)}
                />
              </RibbonGroup>
              <RibbonGroup label="Links & Notes">
                <RibbonLargeButton
                  icon={<Link2 className="h-5 w-5 text-[#217346]" />}
                  label="Hyperlink"
                  onClick={() => setLinkDialogOpen(true)}
                />
                <RibbonLargeButton
                  icon={<MessageSquarePlus className="h-5 w-5 text-[#217346]" />}
                  label="Note"
                  onClick={() => setNoteDialogOpen(true)}
                />
              </RibbonGroup>
              <RibbonGroup label="Shapes">
                <RibbonLargeButton
                  icon={<PenLine className="h-5 w-5 text-[#217346]" />}
                  label="Draw Line"
                  active={drawingToolMode === 'drawLine'}
                  title="Draw a line on the worksheet (Esc to exit)"
                  onClick={() =>
                    setDrawingToolMode(drawingToolMode === 'drawLine' ? 'select' : 'drawLine')
                  }
                />
              </RibbonGroup>
            </>
          )}

          {activeRibbonTab === 'pageLayout' && (
            <>
              <RibbonGroup label="Page Setup">
                <div className="flex flex-col gap-1 px-1">
                  <div className="flex items-center gap-1 text-[10.5px]">
                    <span className="w-12 text-[#605E5C]">Orient</span>
                    <select
                      aria-label="Page orientation"
                      value={printSetup?.orientation ?? 'portrait'}
                      onChange={(e) =>
                        updatePrintSetup({
                          orientation: e.target.value as 'portrait' | 'landscape',
                        })
                      }
                      className="h-[22px] w-[96px] rounded border border-[#C8C6C4] bg-white px-1 text-[10.5px]"
                    >
                      <option value="portrait">Portrait</option>
                      <option value="landscape">Landscape</option>
                    </select>
                  </div>
                  <div className="flex items-center gap-1 text-[10.5px]">
                    <span className="w-12 text-[#605E5C]">Paper</span>
                    <select
                      aria-label="Paper size"
                      value={printSetup?.paperSize ?? 1}
                      onChange={(e) =>
                        updatePrintSetup({ paperSize: Number(e.target.value) })
                      }
                      className="h-[22px] w-[96px] rounded border border-[#C8C6C4] bg-white px-1 text-[10.5px]"
                    >
                      <option value={1}>Letter</option>
                      <option value={5}>Legal</option>
                      <option value={3}>Tabloid</option>
                      <option value={9}>A4</option>
                      <option value={8}>A3</option>
                    </select>
                  </div>
                </div>
                <div className="flex flex-col gap-1 px-1">
                  <div className="flex items-center gap-1 text-[10.5px]">
                    <span className="w-12 text-[#605E5C]">Margins</span>
                    <select
                      aria-label="Page margins"
                      value={
                        printSetup?.marginLeft === 0 &&
                        printSetup?.marginRight === 0 &&
                        printSetup?.marginTop === 0 &&
                        printSetup?.marginBottom === 0
                          ? 'none'
                          : printSetup?.marginLeft === 0.25
                            ? 'narrow'
                            : printSetup?.marginLeft === 1
                              ? 'wide'
                              : 'normal'
                      }
                      onChange={(e) => {
                        const v = e.target.value;
                        if (v === 'none') {
                          updatePrintSetup({
                            marginTop: 0,
                            marginBottom: 0,
                            marginLeft: 0,
                            marginRight: 0,
                          });
                        } else if (v === 'narrow') {
                          updatePrintSetup({
                            marginTop: 0.5,
                            marginBottom: 0.5,
                            marginLeft: 0.25,
                            marginRight: 0.25,
                          });
                        } else if (v === 'wide') {
                          updatePrintSetup({
                            marginTop: 1,
                            marginBottom: 1,
                            marginLeft: 1,
                            marginRight: 1,
                          });
                        } else {
                          updatePrintSetup({
                            marginTop: 0.75,
                            marginBottom: 0.75,
                            marginLeft: 0.7,
                            marginRight: 0.7,
                          });
                        }
                      }}
                      className="h-[22px] w-[88px] rounded border border-[#C8C6C4] bg-white px-1 text-[10.5px]"
                    >
                      <option value="none">None (0&quot;)</option>
                      <option value="normal">Normal</option>
                      <option value="narrow">Narrow</option>
                      <option value="wide">Wide</option>
                    </select>
                  </div>
                  <div className="flex items-center gap-1 text-[10.5px]">
                    <span className="w-12 text-[#605E5C]">Scale</span>
                    <select
                      aria-label="Print scale"
                      value={
                        printSetup?.fitToWidth === 1 && printSetup?.fitToHeight === 1
                          ? 'fit1'
                          : printSetup?.fitToWidth === 1 && !printSetup?.fitToHeight
                            ? 'fitCols'
                            : printSetup?.fitToHeight === 1 && !printSetup?.fitToWidth
                              ? 'fitRows'
                              : String(printSetup?.scale ?? 100)
                      }
                      onChange={(e) => {
                        if (e.target.value === 'fit1') {
                          updatePrintSetup({ fitToWidth: 1, fitToHeight: 1 });
                        } else if (e.target.value === 'fitCols') {
                          updatePrintSetup({ fitToWidth: 1, fitToHeight: undefined });
                        } else if (e.target.value === 'fitRows') {
                          updatePrintSetup({ fitToWidth: undefined, fitToHeight: 1 });
                        } else {
                          updatePrintSetup({
                            scale: Number(e.target.value),
                            fitToWidth: undefined,
                            fitToHeight: undefined,
                          });
                        }
                      }}
                      className="h-[22px] w-[88px] rounded border border-[#C8C6C4] bg-white px-1 text-[10.5px]"
                    >
                      <option value="100">100%</option>
                      <option value="75">75%</option>
                      <option value="50">50%</option>
                      <option value="fit1">Fit 1 Page</option>
                      <option value="fitCols">Fit Cols</option>
                      <option value="fitRows">Fit Rows</option>
                    </select>
                  </div>
                </div>
              </RibbonGroup>
              <RibbonGroup label="Sheet Options">
                <div className="flex flex-col gap-0.5">
                  <RibbonSmallButton
                    icon={<Grid3x3 className="h-3.5 w-3.5" />}
                    label="View Gridlines"
                    active={showGridlines}
                    onClick={() => toggleSheetViewOption('showGridlines')}
                  />
                  <RibbonSmallButton
                    icon={<LayoutPanelLeft className="h-3.5 w-3.5" />}
                    label="View Headings"
                    active={showHeadings}
                    onClick={() => toggleSheetViewOption('showHeadings')}
                  />
                </div>
                <div className="flex flex-col gap-0.5">
                  <RibbonSmallButton
                    label="Print Gridlines"
                    active={Boolean(printSetup?.gridLines)}
                    onClick={() => updatePrintSetup({ gridLines: !printSetup?.gridLines })}
                  />
                  <RibbonSmallButton
                    label="Print Headings"
                    active={Boolean(printSetup?.headings)}
                    onClick={() => updatePrintSetup({ headings: !printSetup?.headings })}
                  />
                </div>
                <div className="flex flex-col gap-0.5">
                  <RibbonSmallButton
                    label="Center Horiz"
                    active={Boolean(printSetup?.horizontalCentered)}
                    onClick={() =>
                      updatePrintSetup({
                        horizontalCentered: !printSetup?.horizontalCentered,
                      })
                    }
                  />
                  <RibbonSmallButton
                    label="Center Vert"
                    active={Boolean(printSetup?.verticalCentered)}
                    onClick={() =>
                      updatePrintSetup({
                        verticalCentered: !printSetup?.verticalCentered,
                      })
                    }
                  />
                </div>
              </RibbonGroup>
              <RibbonGroup label="Print & Export">
                <RibbonLargeButton
                  icon={<Printer className="h-5 w-5 text-[#217346]" />}
                  label="Print"
                  title="Open Print Preview & Page Setup"
                  onClick={() => useSheetStore.getState().setShowPrintPreview(true)}
                />
                <RibbonLargeButton
                  icon={<Download className="h-5 w-5 text-[#217346]" />}
                  label="Export PDF"
                  title="Export active workbook to vector PDF"
                  onClick={() => {
                    const wb = activeSession?.workbook;
                    if (!wb) return;
                    void (async () => {
                      try {
                        const pdfBytes = await exportWorkbookToPdf(wb);
                        const copy = new Uint8Array(pdfBytes);
                        const blob = new Blob([copy], { type: 'application/pdf' });
                        const url = URL.createObjectURL(blob);
                        const a = document.createElement('a');
                        a.href = url;
                        a.download = `${(wb.metadata.fileName || 'Book1').replace(/\.[^.]+$/, '')}.pdf`;
                        document.body.appendChild(a);
                        a.click();
                        a.remove();
                        URL.revokeObjectURL(url);
                        setStatusMessage('Exported workbook PDF.');
                      } catch (err) {
                        setStatusMessage(
                          `PDF export failed: ${err instanceof Error ? err.message : String(err)}`,
                        );
                      }
                    })();
                  }}
                />
              </RibbonGroup>
            </>
          )}

          {activeRibbonTab === 'formulas' && (
            <>
              <RibbonGroup label="Function Library">
                <RibbonLargeButton
                  icon={<Sigma className="h-5 w-5 text-[#217346]" />}
                  label="AutoSum"
                  title="Insert AutoSum (Alt+=)"
                  onClick={() => autoSumSelection('SUM')}
                />
              </RibbonGroup>
              <RibbonGroup label="Defined Names">
                <RibbonLargeButton
                  icon={<Tag className="h-5 w-5 text-[#217346]" />}
                  label="Define Name"
                  onClick={() => setNameDialogOpen(true)}
                />
                <RibbonLargeButton
                  icon={<PanelRight className="h-5 w-5 text-[#217346]" />}
                  label="Name Manager"
                  onClick={() => openInspector('audit')}
                />
              </RibbonGroup>
              <RibbonGroup label="Formula Auditing">
                <RibbonLargeButton
                  icon={<ArrowUpRight className="h-5 w-5 text-[#2B579A]" />}
                  label="Precedents"
                  title="Trace cells referenced by this formula"
                  onClick={() => {
                    tracePrecedents();
                    openInspector('audit');
                  }}
                />
                <RibbonLargeButton
                  icon={<ArrowDownRight className="h-5 w-5 text-[#7030A0]" />}
                  label="Dependents"
                  title="Trace formulas that depend on this cell"
                  onClick={() => {
                    traceDependents();
                    openInspector('audit');
                  }}
                />
                <div className="flex flex-col justify-center gap-0.5">
                  <RibbonMiniButton
                    icon={<Eraser className="h-3 w-3" />}
                    label="Clear Arrows"
                    disabled={!formulaAudit}
                    onClick={clearFormulaAudit}
                  />
                  <RibbonMiniButton
                    icon={<Sigma className="h-3 w-3" />}
                    label="Show Formulas"
                    active={showFormulas}
                    title="Show Formulas (Ctrl+`)"
                    onClick={() => toggleSheetViewOption('showFormulas')}
                  />
                </div>
              </RibbonGroup>
              <RibbonGroup label="Calculation">
                <RibbonLargeButton
                  icon={<RefreshCw className="h-5 w-5 text-[#217346]" />}
                  label="Recalculate"
                  title="Recalculate all formulas in the active workbook"
                  onClick={() => recalculateWorkbook()}
                />
              </RibbonGroup>
            </>
          )}

          {activeRibbonTab === 'data' && (
            <>
              <RibbonGroup label="Sort & Filter">
                <RibbonLargeButton
                  icon={<SortAsc className="h-5 w-5 text-[#217346]" />}
                  label="Sort A→Z"
                  title="Sort selected column ascending"
                  onClick={() => sortSelection('asc')}
                />
                <RibbonLargeButton
                  icon={<SortDesc className="h-5 w-5 text-[#217346]" />}
                  label="Sort Z→A"
                  title="Sort selected column descending"
                  onClick={() => sortSelection('desc')}
                />
                <RibbonLargeButton
                  icon={<Filter className="h-5 w-5 text-[#217346]" />}
                  label="Filter"
                  active={Boolean(activeSheet?.autoFilter)}
                  title="Toggle AutoFilter dropdowns on header row"
                  onClick={toggleAutoFilter}
                />
                <RibbonLargeButton
                  icon={<FilterX className="h-5 w-5 text-[#605E5C]" />}
                  label="Clear Filter"
                  disabled={!activeSheet?.autoFilter}
                  title="Clear all active column filters"
                  onClick={clearAutoFilter}
                />
              </RibbonGroup>
              <RibbonGroup label="Data Tools">
                <RibbonLargeButton
                  icon={<Trash2 className="h-5 w-5 text-[#217346]" />}
                  label="Remove Dups"
                  title="Remove duplicate rows inside selection"
                  onClick={() => removeDuplicatesInSelection()}
                />
                <RibbonLargeButton
                  icon={<Columns3 className="h-5 w-5 text-[#217346]" />}
                  label="AutoFit Col"
                  title="AutoFit selected column width"
                  onClick={() => {
                    const cols: number[] = [];
                    for (let c = selection.startCol; c <= selection.endCol; c += 1) cols.push(c);
                    autoFitColumns(cols);
                  }}
                />
              </RibbonGroup>
              <RibbonGroup label="Get Data">
                <RibbonLargeButton
                  icon={<Globe className="h-5 w-5 text-[#217346]" />}
                  label="Google Sheet"
                  title="Import a publicly shared Google Sheet by URL"
                  onClick={() => setGoogleDialogOpen(true)}
                />
              </RibbonGroup>
            </>
          )}

          {activeRibbonTab === 'review' && (
            <>
              <RibbonGroup label="Notes">
                <RibbonLargeButton
                  icon={<MessageSquarePlus className="h-5 w-5 text-[#217346]" />}
                  label={activeCellObj?.comment ? 'Edit Note' : 'New Note'}
                  onClick={() => setNoteDialogOpen(true)}
                />
                <RibbonLargeButton
                  icon={<Trash2 className="h-5 w-5 text-[#A4262C]" />}
                  label="Delete Note"
                  disabled={!activeCellObj?.comment}
                  onClick={() => setCellComment(activeCell.row, activeCell.col, undefined)}
                />
              </RibbonGroup>
              <RibbonGroup label="Editing">
                <RibbonLargeButton
                  icon={<Search className="h-5 w-5 text-[#217346]" />}
                  label="Find & Replace"
                  onClick={() => setShowFindReplace(true, 'replace')}
                />
              </RibbonGroup>
              <RibbonGroup label="Workbook">
                <RibbonLargeButton
                  icon={<PanelRight className="h-5 w-5 text-[#217346]" />}
                  label="Details"
                  active={showSheetInspectorPane}
                  onClick={() => openInspector('audit')}
                />
              </RibbonGroup>
            </>
          )}

          {activeRibbonTab === 'view' && (
            <>
              <RibbonGroup label="Show">
                <div className="flex flex-col gap-0.5">
                  <RibbonSmallButton
                    icon={<Sigma className="h-3.5 w-3.5" />}
                    label="Formula Bar"
                    active={showFormulaBar}
                    onClick={() => toggleSheetViewOption('showFormulaBar')}
                  />
                  <RibbonSmallButton
                    icon={<Grid3x3 className="h-3.5 w-3.5" />}
                    label="Gridlines"
                    active={showGridlines}
                    onClick={() => toggleSheetViewOption('showGridlines')}
                  />
                  <RibbonSmallButton
                    icon={<LayoutPanelLeft className="h-3.5 w-3.5" />}
                    label="Headings"
                    active={showHeadings}
                    onClick={() => toggleSheetViewOption('showHeadings')}
                  />
                </div>
                <div className="flex flex-col justify-center gap-0.5">
                  <RibbonSmallButton
                    label="Show Formulas"
                    active={showFormulas}
                    title="Toggle Show Formulas (Ctrl+`)"
                    onClick={() => toggleSheetViewOption('showFormulas')}
                  />
                </div>
              </RibbonGroup>

              <RibbonGroup label="Window">
                <RibbonLargeButton
                  icon={<Columns2 className="h-5 w-5 text-[#217346]" />}
                  label={layoutMode === 'split' ? 'Exit Split' : 'Split View'}
                  active={layoutMode === 'split'}
                  title="Toggle Split View: Visio | Sheets (Ctrl+Alt+S)"
                  onClick={toggleSplitMode}
                />
                <div
                  ref={(el) => {
                    anchorRefs.current.freeze = el;
                  }}
                >
                  <RibbonLargeButton
                    icon={<Pin className="h-5 w-5 text-[#217346]" />}
                    label={isFrozen ? 'Unfreeze / Freeze' : 'Freeze Panes'}
                    active={isFrozen}
                    title="Freeze rows and columns so they stay visible while scrolling"
                    onClick={() => togglePopover('freeze')}
                  />
                </div>
                {openPopover === 'freeze' && (
                  <PortaledPopover
                    anchorEl={anchorRefs.current.freeze}
                    width={228}
                    testId="sheet-freeze-menu"
                    onClose={() => setOpenPopover(null)}
                  >
                    {isFrozen && (
                      <>
                        <button
                          type="button"
                          onClick={() => {
                            setFreezePanes(0, 0);
                            setOpenPopover(null);
                          }}
                          className="flex w-full flex-col items-start px-3 py-1.5 text-left hover:bg-[#E7F2EB]"
                        >
                          <span className="font-semibold text-[#185A36]">Unfreeze Panes</span>
                          <span className="text-[10px] text-[#605E5C]">
                            Unlock all rows and columns (currently {activeSheet?.frozenRows ?? 0}R ×{' '}
                            {activeSheet?.frozenCols ?? 0}C)
                          </span>
                        </button>
                        <div className="my-1 border-t border-[#EDEBE9]" />
                      </>
                    )}
                    <button
                      type="button"
                      onClick={() => {
                        setFreezePanes(freezeTarget.frozenRows, freezeTarget.frozenCols);
                        setOpenPopover(null);
                      }}
                      className="flex w-full flex-col items-start px-3 py-1.5 text-left hover:bg-[#E7F2EB]"
                    >
                      <span className="font-semibold text-[#201F1E]">Freeze Panes</span>
                      <span className="text-[10px] text-[#605E5C]">
                        {freezeTarget.description}
                      </span>
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setFreezePanes(1, 0);
                        setOpenPopover(null);
                      }}
                      className="flex w-full flex-col items-start px-3 py-1.5 text-left hover:bg-[#E7F2EB]"
                    >
                      <span className="font-semibold text-[#201F1E]">Freeze Top Row</span>
                      <span className="text-[10px] text-[#605E5C]">
                        Keep row 1 visible while scrolling
                      </span>
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setFreezePanes(0, 1);
                        setOpenPopover(null);
                      }}
                      className="flex w-full flex-col items-start px-3 py-1.5 text-left hover:bg-[#E7F2EB]"
                    >
                      <span className="font-semibold text-[#201F1E]">Freeze First Column</span>
                      <span className="text-[10px] text-[#605E5C]">
                        Keep column A visible while scrolling
                      </span>
                    </button>
                    {!isFrozen && (
                      <>
                        <div className="my-1 border-t border-[#EDEBE9]" />
                        <button
                          type="button"
                          disabled
                          className="flex w-full items-center px-3 py-1.5 text-left opacity-45"
                        >
                          Unfreeze Panes
                        </button>
                      </>
                    )}
                  </PortaledPopover>
                )}
              </RibbonGroup>

              <RibbonGroup label="Zoom">
                <RibbonLargeButton
                  icon={<ZoomOut className="h-4 w-4 text-[#217346]" />}
                  label="Out"
                  compact
                  onClick={() => setZoom(zoom - 0.1)}
                />
                <RibbonLargeButton
                  icon={<Minus className="hidden" />}
                  label={`${Math.round(zoom * 100)}%`}
                  compact
                  title="Reset zoom to 100%"
                  onClick={() => setZoom(1)}
                />
                <RibbonLargeButton
                  icon={<ZoomIn className="h-4 w-4 text-[#217346]" />}
                  label="In"
                  compact
                  onClick={() => setZoom(zoom + 0.1)}
                />
              </RibbonGroup>

              <RibbonGroup label="Task Panes">
                <RibbonLargeButton
                  icon={<PanelRight className="h-5 w-5 text-[#217346]" />}
                  label="Inspector"
                  active={showSheetInspectorPane}
                  onClick={toggleSheetInspectorPane}
                />
              </RibbonGroup>
            </>
          )}
        </div>
      )}

      <SheetNoteDialog
        open={noteDialogOpen}
        cellRef={activeCell}
        initialComment={activeCellObj?.comment}
        onSave={(text) => setCellComment(activeCell.row, activeCell.col, text)}
        onRemove={() => setCellComment(activeCell.row, activeCell.col, undefined)}
        onClose={() => setNoteDialogOpen(false)}
      />
      <SheetHyperlinkDialog
        open={linkDialogOpen}
        cellRef={activeCell}
        initialUrl={activeCellObj?.hyperlink}
        initialText={activeCellObj?.value !== null && activeCellObj?.value !== undefined ? String(activeCellObj.value) : ''}
        onSave={(url, text) => setCellHyperlink(activeCell.row, activeCell.col, url, text)}
        onRemove={() => setCellHyperlink(activeCell.row, activeCell.col, undefined)}
        onClose={() => setLinkDialogOpen(false)}
      />
      <SheetDefineNameDialog
        open={nameDialogOpen}
        onClose={() => setNameDialogOpen(false)}
      />
      <ImportGoogleSheetDialog
        open={googleDialogOpen}
        onClose={() => setGoogleDialogOpen(false)}
      />
    </div>
  );
}
