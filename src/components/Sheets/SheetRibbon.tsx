import { useEffect, useRef, useState } from 'react';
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
  ClipboardPaste,
  Columns3,
  Copy,
  Download,
  Eraser,
  Filter,
  FilterX,
  Globe,
  Grid3x3,
  Highlighter,
  IndentDecrease,
  IndentIncrease,
  Italic,
  Link2,
  Maximize2,
  Merge,
  MessageSquarePlus,
  PaintBucket,
  Paintbrush,
  PanelRight,
  PenLine,
  Percent,
  Pin,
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
  Tag,
  Trash2,
  Underline,
  WrapText,
} from 'lucide-react';
import { cellKey, formatRangeA1 } from '@/core/sheets/cellAddress';
import { CONDITIONAL_STYLE_PRESETS } from '@/core/sheets/conditionalFormatting';
import { exportWorkbookToPdf } from '@/core/sheets/formats/print/sheetPrint';
import {
  FONT_FAMILY_OPTIONS,
  FONT_SIZE_OPTIONS,
  NUMBER_FORMAT_PRESETS,
  resolveFreezePanesTarget,
} from '@/core/sheets/styleUtils';
import { ColorPalettePicker } from '@/components/Shell/ColorPalettePicker';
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
} from '@/components/Shell/RibbonPrimitives';
import { useEditorStore } from '@/store/useEditorStore';
import { useSheetStore } from '@/store/useSheetStore';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';
import { SHELL_THEME_CLASSES, resolveShellTheme } from '@/utils/shellTheme';
import { BorderPickerPanel } from './BorderPickerPanel';
import { ImportGoogleSheetDialog } from './ImportGoogleSheetDialog';
import {
  SheetDefineNameDialog,
  SheetHyperlinkDialog,
  SheetNoteDialog,
} from './SheetDialogs';

type RibbonPopoverId =
  | 'freeze'
  | 'paste'
  | 'borders'
  | 'fillColor'
  | 'fontColor'
  | 'cf'
  | 'autoSum'
  | 'clear';

interface OpenPopoverState {
  id: RibbonPopoverId;
  rect: DOMRect;
}

export function SheetRibbon() {
  const hasOpenDocument = useEditorStore((s) => s.hasOpenDocument);
  const showRibbon = useEditorStore((s) => s.showRibbon);
  const toggleViewOption = useEditorStore((s) => s.toggleViewOption);
  const setShowBackstage = useEditorStore((s) => s.setShowBackstage);
  const setStatusMessage = useEditorStore((s) => s.setStatusMessage);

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
  const fitUsedSheetToViewport = useSheetStore((s) => s.fitUsedSheetToViewport);

  const activeMode = useWorkspaceStore((s) => s.activeMode);
  const layoutMode = useWorkspaceStore((s) => s.layoutMode);
  const showSheetInspectorPane = useWorkspaceStore((s) => s.showSheetInspectorPane);
  const toggleSheetInspectorPane = useWorkspaceStore((s) => s.toggleSheetInspectorPane);
  const setShowSheetInspectorPane = useWorkspaceStore((s) => s.setShowSheetInspectorPane);

  const [openPopover, setOpenPopover] = useState<OpenPopoverState | null>(null);
  const [pdfExporting, setPdfExporting] = useState(false);
  const [noteDialogOpen, setNoteDialogOpen] = useState(false);
  const [linkDialogOpen, setLinkDialogOpen] = useState(false);
  const [nameDialogOpen, setNameDialogOpen] = useState(false);
  const [googleDialogOpen, setGoogleDialogOpen] = useState(false);

  const popoverRef = useRef<HTMLDivElement>(null);
  const pasteWrapRef = useRef<HTMLDivElement>(null);
  const autoSumWrapRef = useRef<HTMLDivElement>(null);

  const closePopover = () => setOpenPopover(null);

  const togglePopover = (id: RibbonPopoverId, el: HTMLElement | null) => {
    if (!el) return;
    const rect = el.getBoundingClientRect();
    setOpenPopover((curr) => (curr?.id === id ? null : { id, rect }));
  };

  useEffect(() => {
    if (!openPopover) return;
    const onMouseDown = (e: MouseEvent) => {
      const target = e.target as Node;
      if (popoverRef.current?.contains(target)) return;
      if (target instanceof Element && target.closest('[data-ribbon-trigger="true"]')) return;
      setOpenPopover(null);
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setOpenPopover(null);
    };
    const onScroll = (e: Event) => {
      if (e.target instanceof Node && popoverRef.current?.contains(e.target)) return;
      setOpenPopover(null);
    };
    const onResize = () => setOpenPopover(null);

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
  }, [openPopover]);

  useEffect(() => {
    setOpenPopover(null);
  }, [activeRibbonTab]);

  useEffect(() => {
    const onSheetDialog = (e: Event) => {
      const detail = (e as CustomEvent<string>).detail;
      if (detail === 'note') setNoteDialogOpen(true);
      else if (detail === 'hyperlink') setLinkDialogOpen(true);
      else if (detail === 'defineName') setNameDialogOpen(true);
      else if (detail === 'googleSheet') setGoogleDialogOpen(true);
    };
    window.addEventListener('openvisio:sheet-dialog', onSheetDialog);
    return () => window.removeEventListener('openvisio:sheet-dialog', onSheetDialog);
  }, []);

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

  const handleExportPdf = () => {
    const wb = activeSession?.workbook;
    if (!wb || pdfExporting) return;
    setPdfExporting(true);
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
      } finally {
        setPdfExporting(false);
      }
    })();
  };

  const shellTheme = resolveShellTheme({
    hasOpenVisio: hasOpenDocument,
    hasOpenWorkbook,
    activeMode,
    layoutMode,
  });
  const theme = SHELL_THEME_CLASSES[shellTheme];

  const handleTabClick = (tab: UnifiedRibbonTabId) => {
    closePopover();
    setActiveRibbonTab(tab);
    if (!showRibbon) toggleViewOption('showRibbon');
  };

  const currentFillColor = activeStyle?.fill?.pattern !== 'none' ? activeStyle?.fill?.color : undefined;
  const currentFontColor = activeStyle?.font?.color ?? '#000000';
  const printSetup = activeSheet?.printSetup;
  const paletteAccent = shellTheme === 'visio' ? '#2B579A' : '#217346';

  return (
    <div className="no-print flex shrink-0 flex-col border-b border-[#D2D0CE] bg-[#F3F2F1] select-none">
      <RibbonTabStrip
        theme={theme}
        activeTab={activeRibbonTab}
        showRibbon={showRibbon}
        testIdPrefix="sheet"
        onFileClick={() => setShowBackstage(true)}
        onTabClick={handleTabClick}
        onToggleCollapse={() => toggleViewOption('showRibbon')}
        rightSlot={
          isFrozen && activeSheet ? (
            <span
              className="rounded bg-white/15 px-1.5 py-0.5 text-[10px] font-medium text-white"
              title="Click View -> Freeze Panes to change or unfreeze"
            >
              Frozen: {activeSheet.frozenRows}R × {activeSheet.frozenCols}C
            </span>
          ) : undefined
        }
      />

      {showRibbon && (
        <RibbonBody>
          {activeRibbonTab === 'home' && (
            <>
              <RibbonGroup title="Clipboard">
                <div ref={pasteWrapRef} className="flex flex-col items-center">
                  <button
                    type="button"
                    title="Paste (Ctrl+V)"
                    onClick={handleRibbonPaste}
                    className={`flex h-[39px] w-[42px] items-center justify-center rounded-t-[3px] text-[#323130] transition-colors ${theme.btnHover}`}
                  >
                    <ClipboardPaste className="h-[18px] w-[18px]" />
                  </button>
                  <button
                    type="button"
                    data-ribbon-trigger="true"
                    title="Paste Special"
                    onClick={() => togglePopover('paste', pasteWrapRef.current)}
                    className={`flex h-[19px] w-[42px] items-center justify-center gap-0.5 rounded-b-[3px] text-[10px] leading-none transition-colors ${
                      openPopover?.id === 'paste'
                        ? theme.btnActive
                        : `text-[#323130] ${theme.btnHover}`
                    }`}
                  >
                    Paste
                    <ChevronDown className="h-2.5 w-2.5 opacity-75" />
                  </button>
                </div>

                <div className="flex flex-col justify-center gap-0.5">
                  <RibbonMiniButton
                    theme={theme}
                    icon={<Scissors className="h-3 w-3" />}
                    label="Cut"
                    title="Cut (Ctrl+X)"
                    onClick={() => syncSystemClipboard(copySelection(true))}
                  />
                  <RibbonMiniButton
                    theme={theme}
                    icon={<Copy className="h-3 w-3" />}
                    label="Copy"
                    title="Copy (Ctrl+C)"
                    onClick={() => syncSystemClipboard(copySelection(false))}
                  />
                  <RibbonMiniButton
                    theme={theme}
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

              <RibbonGroup title="Font">
                <div className="flex flex-col justify-center gap-1">
                  <div className="flex items-center gap-0.5">
                    <select
                      aria-label="Font family"
                      value={activeStyle?.font?.family ?? 'Calibri'}
                      onChange={(e) => setFontFamily(e.target.value)}
                      className="h-[22px] w-[96px] rounded-[2px] border border-[#C8C6C4] bg-white px-1 text-[10.5px] text-[#201F1E] focus:outline-none"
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
                      className="h-[22px] w-[44px] rounded-[2px] border border-[#C8C6C4] bg-white px-0.5 text-[10.5px] text-[#201F1E] focus:outline-none"
                    >
                      {FONT_SIZE_OPTIONS.map((sz) => (
                        <option key={sz} value={sz}>
                          {sz}
                        </option>
                      ))}
                    </select>
                    <RibbonSmallButton
                      theme={theme}
                      title="Increase Font Size"
                      onClick={() => stepFontSize(1)}
                    >
                      <span className="font-medium">A+</span>
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      title="Decrease Font Size"
                      onClick={() => stepFontSize(-1)}
                    >
                      <span className="font-medium">A−</span>
                    </RibbonSmallButton>
                  </div>

                  <div className="flex items-center gap-0.5">
                    <RibbonSmallButton
                      theme={theme}
                      active={Boolean(activeStyle?.font?.bold)}
                      title="Bold (Ctrl+B)"
                      onClick={toggleBold}
                    >
                      <Bold className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      active={Boolean(activeStyle?.font?.italic)}
                      title="Italic (Ctrl+I)"
                      onClick={toggleItalic}
                    >
                      <Italic className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      active={Boolean(activeStyle?.font?.underline)}
                      title="Underline (Ctrl+U)"
                      onClick={toggleUnderline}
                    >
                      <Underline className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      active={Boolean(activeStyle?.font?.strike)}
                      title="Strikethrough"
                      onClick={toggleStrike}
                    >
                      <Strikethrough className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      dataTrigger
                      active={openPopover?.id === 'borders'}
                      title="Borders"
                      onClick={(el) => togglePopover('borders', el)}
                    >
                      <span className="flex flex-col items-center justify-center leading-none">
                        <Grid3x3 className="h-3 w-3" />
                        <span
                          className="mt-[1px] block h-[3px] w-3.5 rounded-[1px] border border-black/15"
                          style={{ backgroundColor: borderColor }}
                        />
                      </span>
                      <ChevronDown className="h-2.5 w-2.5 opacity-75" />
                    </RibbonSmallButton>
                    <RibbonDivider />
                    <RibbonColorButton
                      theme={theme}
                      icon={<PaintBucket className="h-3 w-3" />}
                      color={currentFillColor ?? null}
                      active={openPopover?.id === 'fillColor'}
                      title="Fill Color"
                      onClick={(el) => togglePopover('fillColor', el)}
                    />
                    <RibbonColorButton
                      theme={theme}
                      icon={<span className="text-[11px] font-bold leading-none">A</span>}
                      color={currentFontColor}
                      active={openPopover?.id === 'fontColor'}
                      title="Font Color"
                      onClick={(el) => togglePopover('fontColor', el)}
                    />
                  </div>
                </div>
              </RibbonGroup>

              <RibbonGroup title="Alignment">
                <div className="flex flex-col justify-center gap-1">
                  <div className="flex items-center gap-0.5">
                    <RibbonSmallButton
                      theme={theme}
                      active={activeStyle?.alignment?.vertical === 'top'}
                      title="Top Align"
                      onClick={() => setVerticalAlignment('top')}
                    >
                      <AlignVerticalJustifyStart className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      active={activeStyle?.alignment?.vertical === 'middle'}
                      title="Middle Align"
                      onClick={() => setVerticalAlignment('middle')}
                    >
                      <AlignVerticalJustifyCenter className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      active={activeStyle?.alignment?.vertical === 'bottom'}
                      title="Bottom Align"
                      onClick={() => setVerticalAlignment('bottom')}
                    >
                      <AlignVerticalJustifyEnd className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                    <RibbonDivider />
                    <RibbonSmallButton
                      theme={theme}
                      title="Decrease Indent"
                      onClick={() => adjustIndent(-1)}
                    >
                      <IndentDecrease className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      title="Increase Indent"
                      onClick={() => adjustIndent(1)}
                    >
                      <IndentIncrease className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                  </div>

                  <div className="flex items-center gap-0.5">
                    <RibbonSmallButton
                      theme={theme}
                      active={activeStyle?.alignment?.horizontal === 'left'}
                      title="Align Left"
                      onClick={() => setHorizontalAlignment('left')}
                    >
                      <AlignLeft className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      active={activeStyle?.alignment?.horizontal === 'center'}
                      title="Align Center"
                      onClick={() => setHorizontalAlignment('center')}
                    >
                      <AlignCenter className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      active={activeStyle?.alignment?.horizontal === 'right'}
                      title="Align Right"
                      onClick={() => setHorizontalAlignment('right')}
                    >
                      <AlignRight className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      active={Boolean(activeStyle?.alignment?.wrapText)}
                      title="Wrap Text"
                      onClick={toggleWrapText}
                    >
                      <WrapText className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      active={hasSelectionMerge}
                      title={hasSelectionMerge ? 'Unmerge Cells' : 'Merge & Center'}
                      onClick={() => (hasSelectionMerge ? unmergeSelection() : mergeSelection(true))}
                    >
                      <Merge className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                  </div>
                </div>
              </RibbonGroup>

              <RibbonGroup title="Number">
                <div className="flex flex-col justify-center gap-1">
                  <select
                    aria-label="Number format"
                    value={activeStyle?.numFmt ?? 'General'}
                    onChange={(e) => {
                      const preset = NUMBER_FORMAT_PRESETS.find((p) => p.numFmt === e.target.value);
                      setNumberFormat(e.target.value, preset?.numFmtId);
                    }}
                    className="h-[22px] w-[108px] rounded-[2px] border border-[#C8C6C4] bg-white px-1 text-[10.5px] text-[#201F1E] focus:outline-none"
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
                      theme={theme}
                      title="Currency Format"
                      onClick={() => setNumberFormat('$#,##0.00')}
                    >
                      <span className="font-medium">$</span>
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      title="Percentage Format"
                      onClick={() => setNumberFormat('0.00%', 10)}
                    >
                      <Percent className="h-3.5 w-3.5" />
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      title="Comma Style"
                      onClick={() => setNumberFormat('#,##0.00', 4)}
                    >
                      <span className="font-medium">,</span>
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      title="Increase Decimal"
                      onClick={() => adjustDecimals(1)}
                    >
                      <span className="text-[10.5px]">.0→</span>
                    </RibbonSmallButton>
                    <RibbonSmallButton
                      theme={theme}
                      title="Decrease Decimal"
                      onClick={() => adjustDecimals(-1)}
                    >
                      <span className="text-[10.5px]">←.0</span>
                    </RibbonSmallButton>
                  </div>
                </div>
              </RibbonGroup>

              <RibbonGroup title="Styles">
                <RibbonLargeButton
                  theme={theme}
                  dataTrigger
                  compact
                  active={openPopover?.id === 'cf'}
                  icon={<Highlighter className="h-[18px] w-[18px]" />}
                  label={
                    <span className="inline-flex items-center gap-0.5">
                      Cond. Format
                      <ChevronDown className="h-2.5 w-2.5 opacity-75" />
                    </span>
                  }
                  title="Conditional Formatting rules"
                  onClick={(el) => togglePopover('cf', el)}
                />
                <RibbonLargeButton
                  theme={theme}
                  compact
                  icon={<Sparkles className="h-[18px] w-[18px]" />}
                  label="Format"
                  title="Open Format Cells Inspector"
                  onClick={() => openInspector('format')}
                />
              </RibbonGroup>

              <RibbonGroup title="Cells & Insert">
                <div className="grid grid-cols-2 gap-x-0.5 gap-y-0.5">
                  <RibbonMiniButton
                    theme={theme}
                    icon={<Rows3 className="h-3 w-3" />}
                    label="Ins Row"
                    title="Insert row above active cell"
                    onClick={() => insertRows(activeCell.row, 1)}
                  />
                  <RibbonMiniButton
                    theme={theme}
                    icon={<Trash2 className="h-3 w-3" />}
                    label="Del Row"
                    title="Delete active row"
                    onClick={() => deleteRows(activeCell.row, 1)}
                  />
                  <RibbonMiniButton
                    theme={theme}
                    icon={<Columns3 className="h-3 w-3" />}
                    label="Ins Col"
                    title="Insert column left of active cell"
                    onClick={() => insertCols(activeCell.col, 1)}
                  />
                  <RibbonMiniButton
                    theme={theme}
                    icon={<Trash2 className="h-3 w-3" />}
                    label="Del Col"
                    title="Delete active column"
                    onClick={() => deleteCols(activeCell.col, 1)}
                  />
                </div>
                <RibbonDivider className="mx-1 h-10" />
                <div className="flex flex-col justify-center gap-0.5">
                  <RibbonMiniButton
                    theme={theme}
                    icon={<MessageSquarePlus className="h-3 w-3" />}
                    label="Note"
                    title={activeCellObj?.comment ? 'Edit cell note' : 'Insert cell note'}
                    onClick={() => setNoteDialogOpen(true)}
                  />
                  <RibbonMiniButton
                    theme={theme}
                    icon={<Link2 className="h-3 w-3" />}
                    label="Hyperlink"
                    title="Insert or edit hyperlink"
                    onClick={() => setLinkDialogOpen(true)}
                  />
                  <RibbonMiniButton
                    theme={theme}
                    icon={<PenLine className="h-3 w-3" />}
                    label="Draw Line"
                    active={drawingToolMode === 'drawLine'}
                    title="Draw a line on the worksheet (Esc to exit)"
                    onClick={() =>
                      setDrawingToolMode(drawingToolMode === 'drawLine' ? 'select' : 'drawLine')
                    }
                  />
                </div>
              </RibbonGroup>

              <RibbonGroup title="Editing">
                <div ref={autoSumWrapRef} className="flex flex-col items-center">
                  <button
                    type="button"
                    title="AutoSum (Alt+=)"
                    onClick={() => autoSumSelection('SUM')}
                    className={`flex h-[39px] w-[42px] items-center justify-center rounded-t-[3px] text-[#323130] transition-colors ${theme.btnHover}`}
                  >
                    <Sigma className="h-[18px] w-[18px]" />
                  </button>
                  <button
                    type="button"
                    data-ribbon-trigger="true"
                    title="More AutoSum functions"
                    onClick={() => togglePopover('autoSum', autoSumWrapRef.current)}
                    className={`flex h-[19px] w-[42px] items-center justify-center gap-0.5 rounded-b-[3px] text-[10px] leading-none transition-colors ${
                      openPopover?.id === 'autoSum'
                        ? theme.btnActive
                        : `text-[#323130] ${theme.btnHover}`
                    }`}
                  >
                    Sum
                    <ChevronDown className="h-2.5 w-2.5 opacity-75" />
                  </button>
                </div>

                <div className="flex flex-col justify-center gap-0.5">
                  <RibbonMiniButton
                    theme={theme}
                    dataTrigger
                    active={openPopover?.id === 'clear'}
                    icon={<Eraser className="h-3 w-3" />}
                    label={
                      <span className="inline-flex items-center gap-0.5">
                        Clear
                        <ChevronDown className="h-2.5 w-2.5 opacity-75" />
                      </span>
                    }
                    title="Clear cells"
                    onClick={(el) => togglePopover('clear', el)}
                  />
                  <RibbonMiniButton
                    theme={theme}
                    icon={<Search className="h-3 w-3" />}
                    label="Find"
                    title="Find & Replace (Ctrl+F / Ctrl+H)"
                    onClick={() => setShowFindReplace(true, 'find')}
                  />
                  <RibbonMiniButton
                    theme={theme}
                    icon={<Filter className="h-3 w-3" />}
                    label="Filter"
                    active={Boolean(activeSheet?.autoFilter)}
                    title="Toggle AutoFilter dropdowns on header row"
                    onClick={toggleAutoFilter}
                  />
                </div>
              </RibbonGroup>
            </>
          )}

          {activeRibbonTab === 'tools' && (
            <>
              <RibbonGroup title="Sort & Filter">
                <RibbonLargeButton
                  theme={theme}
                  icon={<SortAsc className="h-[18px] w-[18px]" />}
                  label="Sort A→Z"
                  title="Sort selected column ascending"
                  onClick={() => sortSelection('asc')}
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<SortDesc className="h-[18px] w-[18px]" />}
                  label="Sort Z→A"
                  title="Sort selected column descending"
                  onClick={() => sortSelection('desc')}
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<Filter className="h-[18px] w-[18px]" />}
                  label="Filter"
                  active={Boolean(activeSheet?.autoFilter)}
                  title="Toggle AutoFilter dropdowns on header row"
                  onClick={toggleAutoFilter}
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<FilterX className="h-[18px] w-[18px]" />}
                  label="Clear Filter"
                  disabled={!activeSheet?.autoFilter}
                  title="Clear all active column filters"
                  onClick={clearAutoFilter}
                />
              </RibbonGroup>

              <RibbonGroup title="Data Tools">
                <RibbonLargeButton
                  theme={theme}
                  icon={<Trash2 className="h-[18px] w-[18px]" />}
                  label="Remove Dups"
                  title="Remove duplicate rows inside selection"
                  onClick={() => removeDuplicatesInSelection()}
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<Columns3 className="h-[18px] w-[18px]" />}
                  label="AutoFit Col"
                  title="AutoFit selected column width"
                  onClick={() => {
                    const cols: number[] = [];
                    for (let c = selection.startCol; c <= selection.endCol; c += 1) cols.push(c);
                    autoFitColumns(cols);
                  }}
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<Globe className="h-[18px] w-[18px]" />}
                  label="Google Sheet"
                  title="Import a publicly shared Google Sheet by URL"
                  onClick={() => setGoogleDialogOpen(true)}
                />
              </RibbonGroup>

              <RibbonGroup title="Formulas & Names">
                <RibbonLargeButton
                  theme={theme}
                  icon={<Tag className="h-[18px] w-[18px]" />}
                  label="Define Name"
                  title="Create a named range"
                  onClick={() => setNameDialogOpen(true)}
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<PanelRight className="h-[18px] w-[18px]" />}
                  label="Name Manager"
                  title="Open Audit & Name Manager pane"
                  onClick={() => openInspector('audit')}
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<RefreshCw className="h-[18px] w-[18px]" />}
                  label="Recalculate"
                  title="Recalculate all formulas in the active workbook"
                  onClick={() => recalculateWorkbook()}
                />
              </RibbonGroup>

              <RibbonGroup title="Auditing">
                <RibbonLargeButton
                  theme={theme}
                  icon={<ArrowUpRight className="h-[18px] w-[18px] text-[#2B579A]" />}
                  label="Precedents"
                  title="Trace cells referenced by this formula"
                  onClick={() => {
                    tracePrecedents();
                    openInspector('audit');
                  }}
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<ArrowDownRight className="h-[18px] w-[18px] text-[#7030A0]" />}
                  label="Dependents"
                  title="Trace formulas that depend on this cell"
                  onClick={() => {
                    traceDependents();
                    openInspector('audit');
                  }}
                />
                <div className="flex flex-col justify-center gap-0.5">
                  <RibbonMiniButton
                    theme={theme}
                    icon={<Eraser className="h-3 w-3" />}
                    label="Clear Arrows"
                    disabled={!formulaAudit}
                    title="Clear precedent and dependent arrows"
                    onClick={clearFormulaAudit}
                  />
                  <RibbonMiniButton
                    theme={theme}
                    icon={<Sigma className="h-3 w-3" />}
                    label="Show Formulas"
                    active={showFormulas}
                    title="Toggle Show Formulas (Ctrl+`)"
                    onClick={() => toggleSheetViewOption('showFormulas')}
                  />
                </div>
              </RibbonGroup>
            </>
          )}

          {activeRibbonTab === 'view' && (
            <>
              <RibbonGroup title="Page Setup">
                <div className="flex flex-col justify-center gap-1 px-0.5">
                  <div className="flex items-center gap-1 text-[10.5px]">
                    <span className="w-11 text-[#605E5C]">Orient</span>
                    <select
                      aria-label="Page orientation"
                      value={printSetup?.orientation ?? 'portrait'}
                      onChange={(e) =>
                        updatePrintSetup({
                          orientation: e.target.value as 'portrait' | 'landscape',
                        })
                      }
                      className="h-[22px] w-[88px] rounded-[2px] border border-[#C8C6C4] bg-white px-1 text-[10.5px] focus:outline-none"
                    >
                      <option value="portrait">Portrait</option>
                      <option value="landscape">Landscape</option>
                    </select>
                  </div>
                  <div className="flex items-center gap-1 text-[10.5px]">
                    <span className="w-11 text-[#605E5C]">Paper</span>
                    <select
                      aria-label="Paper size"
                      value={printSetup?.paperSize ?? 1}
                      onChange={(e) => updatePrintSetup({ paperSize: Number(e.target.value) })}
                      className="h-[22px] w-[88px] rounded-[2px] border border-[#C8C6C4] bg-white px-1 text-[10.5px] focus:outline-none"
                    >
                      <option value={1}>Letter</option>
                      <option value={5}>Legal</option>
                      <option value={3}>Tabloid</option>
                      <option value={9}>A4</option>
                      <option value={8}>A3</option>
                    </select>
                  </div>
                </div>

                <div className="flex flex-col justify-center gap-1 px-0.5">
                  <div className="flex items-center gap-1 text-[10.5px]">
                    <span className="w-11 text-[#605E5C]">Margins</span>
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
                      className="h-[22px] w-[84px] rounded-[2px] border border-[#C8C6C4] bg-white px-1 text-[10.5px] focus:outline-none"
                    >
                      <option value="none">None (0&quot;)</option>
                      <option value="normal">Normal</option>
                      <option value="narrow">Narrow</option>
                      <option value="wide">Wide</option>
                    </select>
                  </div>
                  <div className="flex items-center gap-1 text-[10.5px]">
                    <span className="w-11 text-[#605E5C]">Scale</span>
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
                      className="h-[22px] w-[84px] rounded-[2px] border border-[#C8C6C4] bg-white px-1 text-[10.5px] focus:outline-none"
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

                <RibbonDivider className="mx-1 h-10" />

                <div className="grid grid-cols-2 gap-x-1 gap-y-0.5">
                  <RibbonShowToggle
                    theme={theme}
                    label="Print Grid"
                    checked={Boolean(printSetup?.gridLines)}
                    title="Include gridlines when printing"
                    onClick={() => updatePrintSetup({ gridLines: !printSetup?.gridLines })}
                  />
                  <RibbonShowToggle
                    theme={theme}
                    label="Center Horiz"
                    checked={Boolean(printSetup?.horizontalCentered)}
                    title="Center horizontally on printed page"
                    onClick={() =>
                      updatePrintSetup({
                        horizontalCentered: !printSetup?.horizontalCentered,
                      })
                    }
                  />
                  <RibbonShowToggle
                    theme={theme}
                    label="Print Headings"
                    checked={Boolean(printSetup?.headings)}
                    title="Include row & column headings when printing"
                    onClick={() => updatePrintSetup({ headings: !printSetup?.headings })}
                  />
                  <RibbonShowToggle
                    theme={theme}
                    label="Center Vert"
                    checked={Boolean(printSetup?.verticalCentered)}
                    title="Center vertically on printed page"
                    onClick={() =>
                      updatePrintSetup({
                        verticalCentered: !printSetup?.verticalCentered,
                      })
                    }
                  />
                </div>
              </RibbonGroup>

              <RibbonGroup title="Print & Export">
                <RibbonLargeButton
                  theme={theme}
                  icon={<Printer className="h-[18px] w-[18px]" />}
                  label="Print Preview"
                  title="Open Print Preview & Page Setup"
                  onClick={() => useSheetStore.getState().setShowPrintPreview(true)}
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<Download className="h-[18px] w-[18px]" />}
                  label={pdfExporting ? 'Exporting…' : 'Export PDF'}
                  disabled={pdfExporting || !activeSession?.workbook}
                  title="Export active workbook to vector PDF"
                  onClick={handleExportPdf}
                />
              </RibbonGroup>

              <RibbonGroup title="Show">
                <div className="grid grid-cols-2 gap-x-1 gap-y-0.5">
                  <RibbonShowToggle
                    theme={theme}
                    label="Formula Bar"
                    checked={showFormulaBar}
                    title="Show or hide the Formula Bar"
                    onClick={() => toggleSheetViewOption('showFormulaBar')}
                  />
                  <RibbonShowToggle
                    theme={theme}
                    label="Headings"
                    checked={showHeadings}
                    title="Show or hide row and column headings"
                    onClick={() => toggleSheetViewOption('showHeadings')}
                  />
                  <RibbonShowToggle
                    theme={theme}
                    label="Gridlines"
                    checked={showGridlines}
                    title="Show or hide worksheet gridlines"
                    onClick={() => toggleSheetViewOption('showGridlines')}
                  />
                  <RibbonShowToggle
                    theme={theme}
                    label="Show Formulas"
                    checked={showFormulas}
                    title="Toggle Show Formulas (Ctrl+`)"
                    onClick={() => toggleSheetViewOption('showFormulas')}
                  />
                </div>
              </RibbonGroup>

              <RibbonGroup title="Panes & Window">
                <RibbonLargeButton
                  theme={theme}
                  icon={<Maximize2 className="h-[18px] w-[18px]" />}
                  label="Center Sheet"
                  title="Fit and center active/used sheet area on screen (Ctrl+Shift+W)"
                  onClick={() => fitUsedSheetToViewport()}
                />
                <RibbonLargeButton
                  theme={theme}
                  dataTrigger
                  icon={<Pin className="h-[18px] w-[18px]" />}
                  label={
                    <span className="inline-flex items-center gap-0.5">
                      {isFrozen ? 'Freeze / Unfreeze' : 'Freeze Panes'}
                      <ChevronDown className="h-2.5 w-2.5 opacity-75" />
                    </span>
                  }
                  active={isFrozen || openPopover?.id === 'freeze'}
                  title="Freeze rows and columns so they stay visible while scrolling"
                  onClick={(el) => togglePopover('freeze', el)}
                />
                <RibbonLargeButton
                  theme={theme}
                  icon={<PanelRight className="h-[18px] w-[18px]" />}
                  label="Inspector"
                  active={showSheetInspectorPane}
                  title="Toggle Sheet Inspector pane"
                  onClick={toggleSheetInspectorPane}
                />
              </RibbonGroup>
            </>
          )}
        </RibbonBody>
      )}

      {/* Portaled Popovers */}
      {openPopover?.id === 'paste' && (
        <RibbonPopover ref={popoverRef} anchorRect={openPopover.rect} width={156}>
          <div className="py-1">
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
                  closePopover();
                }}
                className="flex w-full items-center px-3 py-1.5 text-left hover:bg-[#EDEBE9]"
              >
                {opt.label}
              </button>
            ))}
          </div>
        </RibbonPopover>
      )}

      {openPopover?.id === 'borders' && (
        <RibbonPopover
          ref={popoverRef}
          anchorRect={openPopover.rect}
          width={286}
          testId="sheet-borders-menu"
        >
          <div className="py-1">
            <BorderPickerPanel
              color={borderColor}
              lineStyle={borderLineStyle}
              weight={borderWeight}
              onChangeColor={setBorderColor}
              onChangeLineStyle={setBorderLineStyle}
              onChangeWeight={setBorderWeight}
              onApplyPreset={(preset) => {
                applyBorderPreset(preset);
                closePopover();
              }}
            />
          </div>
        </RibbonPopover>
      )}

      {openPopover?.id === 'fillColor' && (
        <RibbonPopover ref={popoverRef} anchorRect={openPopover.rect} width={208}>
          <div className="p-2">
            <div className="mb-1.5 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
              Fill Color
            </div>
            <ColorPalettePicker
              activeHex={currentFillColor ?? ''}
              customValue={currentFillColor ?? '#FFFFFF'}
              accentColor={paletteAccent}
              onSelect={(hex) => {
                setFillColor(hex);
                closePopover();
              }}
              onCustomColorChange={(hex) => setFillColor(hex)}
            />
          </div>
          <button
            type="button"
            onClick={() => {
              setFillColor(null);
              closePopover();
            }}
            className="flex w-full items-center border-t border-[#EDEBE9] px-2.5 py-1.5 text-left hover:bg-[#EDEBE9]"
          >
            No Fill
          </button>
        </RibbonPopover>
      )}

      {openPopover?.id === 'fontColor' && (
        <RibbonPopover ref={popoverRef} anchorRect={openPopover.rect} width={208}>
          <div className="p-2">
            <div className="mb-1.5 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
              Font Color
            </div>
            <ColorPalettePicker
              activeHex={currentFontColor}
              customValue={currentFontColor}
              accentColor={paletteAccent}
              onSelect={(hex) => {
                setFontColor(hex);
                closePopover();
              }}
              onCustomColorChange={(hex) => setFontColor(hex)}
            />
          </div>
          <button
            type="button"
            onClick={() => {
              setFontColor(null);
              closePopover();
            }}
            className="flex w-full items-center border-t border-[#EDEBE9] px-2.5 py-1.5 text-left hover:bg-[#EDEBE9]"
          >
            Automatic (Black)
          </button>
        </RibbonPopover>
      )}

      {openPopover?.id === 'cf' && (
        <RibbonPopover ref={popoverRef} anchorRect={openPopover.rect} width={216}>
          <div className="py-1">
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
                closePopover();
              }}
              className="flex w-full items-center px-3 py-1.5 text-left hover:bg-[#EDEBE9]"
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
                closePopover();
              }}
              className="flex w-full items-center px-3 py-1.5 text-left hover:bg-[#EDEBE9]"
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
                closePopover();
              }}
              className="flex w-full items-center px-3 py-1.5 text-left hover:bg-[#EDEBE9]"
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
                closePopover();
              }}
              className="flex w-full items-center px-3 py-1.5 text-left hover:bg-[#EDEBE9]"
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
                closePopover();
              }}
              className="flex w-full items-center px-3 py-1.5 text-left hover:bg-[#EDEBE9]"
            >
              Green–Yellow–Red Color Scale
            </button>
            <div className="my-1 border-t border-[#EDEBE9]" />
            <button
              type="button"
              onClick={() => {
                openInspector('rules');
                closePopover();
              }}
              className={`flex w-full items-center px-3 py-1.5 text-left font-medium hover:bg-[#EDEBE9] ${theme.accentText}`}
            >
              Manage Rules...
            </button>
            <button
              type="button"
              onClick={() => {
                clearConditionalFormats(true);
                closePopover();
              }}
              className="flex w-full items-center px-3 py-1.5 text-left hover:bg-[#EDEBE9]"
            >
              Clear Rules from Selection
            </button>
          </div>
        </RibbonPopover>
      )}

      {openPopover?.id === 'autoSum' && (
        <RibbonPopover ref={popoverRef} anchorRect={openPopover.rect} width={140}>
          <div className="py-1">
            {['SUM', 'AVERAGE', 'COUNT', 'MAX', 'MIN'].map((fn) => (
              <button
                key={fn}
                type="button"
                onClick={() => {
                  autoSumSelection(fn);
                  closePopover();
                }}
                className="flex w-full items-center px-3 py-1.5 text-left hover:bg-[#EDEBE9]"
              >
                {fn}
              </button>
            ))}
          </div>
        </RibbonPopover>
      )}

      {openPopover?.id === 'clear' && (
        <RibbonPopover ref={popoverRef} anchorRect={openPopover.rect} width={146}>
          <div className="py-1">
            <button
              type="button"
              onClick={() => {
                clearSelection('all');
                closePopover();
              }}
              className="flex w-full px-3 py-1.5 text-left hover:bg-[#EDEBE9]"
            >
              Clear All
            </button>
            <button
              type="button"
              onClick={() => {
                clearSelection('formats');
                closePopover();
              }}
              className="flex w-full px-3 py-1.5 text-left hover:bg-[#EDEBE9]"
            >
              Clear Formats
            </button>
            <button
              type="button"
              onClick={() => {
                clearSelection('contents');
                closePopover();
              }}
              className="flex w-full px-3 py-1.5 text-left hover:bg-[#EDEBE9]"
            >
              Clear Contents
            </button>
          </div>
        </RibbonPopover>
      )}

      {openPopover?.id === 'freeze' && (
        <RibbonPopover
          ref={popoverRef}
          anchorRect={openPopover.rect}
          width={228}
          testId="sheet-freeze-menu"
        >
          <div className="py-1">
            {isFrozen && (
              <>
                <button
                  type="button"
                  onClick={() => {
                    setFreezePanes(0, 0);
                    closePopover();
                  }}
                  className="flex w-full flex-col items-start px-3 py-1.5 text-left hover:bg-[#EDEBE9]"
                >
                  <span className={`font-semibold ${theme.accentText}`}>Unfreeze Panes</span>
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
                closePopover();
              }}
              className="flex w-full flex-col items-start px-3 py-1.5 text-left hover:bg-[#EDEBE9]"
            >
              <span className="font-semibold text-[#201F1E]">Freeze Panes</span>
              <span className="text-[10px] text-[#605E5C]">{freezeTarget.description}</span>
            </button>
            <button
              type="button"
              onClick={() => {
                setFreezePanes(1, 0);
                closePopover();
              }}
              className="flex w-full flex-col items-start px-3 py-1.5 text-left hover:bg-[#EDEBE9]"
            >
              <span className="font-semibold text-[#201F1E]">Freeze Top Row</span>
              <span className="text-[10px] text-[#605E5C]">Keep row 1 visible while scrolling</span>
            </button>
            <button
              type="button"
              onClick={() => {
                setFreezePanes(0, 1);
                closePopover();
              }}
              className="flex w-full flex-col items-start px-3 py-1.5 text-left hover:bg-[#EDEBE9]"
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
          </div>
        </RibbonPopover>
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
        initialText={
          activeCellObj?.value !== null && activeCellObj?.value !== undefined
            ? String(activeCellObj.value)
            : ''
        }
        onSave={(url, text) => setCellHyperlink(activeCell.row, activeCell.col, url, text)}
        onRemove={() => setCellHyperlink(activeCell.row, activeCell.col, undefined)}
        onClose={() => setLinkDialogOpen(false)}
      />
      <SheetDefineNameDialog open={nameDialogOpen} onClose={() => setNameDialogOpen(false)} />
      <ImportGoogleSheetDialog open={googleDialogOpen} onClose={() => setGoogleDialogOpen(false)} />
    </div>
  );
}
