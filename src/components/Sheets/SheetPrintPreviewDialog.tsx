import { useMemo, useState } from 'react';
import {
  ChevronLeft,
  ChevronRight,
  FileDown,
  Printer,
  X,
} from 'lucide-react';
import { triggerBrowserPrint } from '@/components/Shell/PrintSheetView';
import { colToLetter } from '@/core/sheets/cellAddress';
import {
  buildWorksheetPrintPlan,
  exportWorkbookToPdf,
  renderWorksheetTileToSvgString,
  type SheetPrintOptions,
} from '@/core/sheets/formats/print/sheetPrint';
import { useSheetStore } from '@/store/useSheetStore';
import type { SRangeRef } from '@/types/sheets';

function formatRangeA1(r: SRangeRef): string {
  const sr = Math.min(r.startRow, r.endRow);
  const er = Math.max(r.startRow, r.endRow);
  const sc = Math.min(r.startCol, r.endCol);
  const ec = Math.max(r.startCol, r.endCol);
  const start = `${colToLetter(sc)}${sr + 1}`;
  const end = `${colToLetter(ec)}${er + 1}`;
  return start === end ? start : `${start}:${end}`;
}

export function SheetPrintPreviewDialog() {
  const showPrintPreview = useSheetStore((s) => s.showPrintPreview);
  const setShowPrintPreview = useSheetStore((s) => s.setShowPrintPreview);
  const openWorkbooks = useSheetStore((s) => s.openWorkbooks);
  const activeWorkbookId = useSheetStore((s) => s.activeWorkbookId);
  const selectionRange = useSheetStore((s) => s.selection);
  const updatePrintSetup = useSheetStore((s) => s.updatePrintSetup);
  const updateAllPrintSetup = useSheetStore((s) => s.updateAllPrintSetup);
  const setStatusMessage = useSheetStore((s) => s.setStatusMessage);

  const session = useMemo(
    () => openWorkbooks.find((w) => w.id === activeWorkbookId),
    [openWorkbooks, activeWorkbookId],
  );
  const workbook = session?.workbook;
  const worksheet = useMemo(
    () => workbook?.sheets.find((s) => s.id === session?.activeSheetId) ?? workbook?.sheets[0],
    [workbook, session],
  );

  const [printScope, setPrintScope] = useState<'allSheets' | 'activeSheet' | 'selection'>('allSheets');
  const [pageIdx, setPageIdx] = useState(0);
  const [exportingPdf, setExportingPdf] = useState(false);
  const [customMarginsOpen, setCustomMarginsOpen] = useState(false);

  const visibleSheets = useMemo(() => {
    if (!workbook) return [];
    const vis = workbook.sheets.filter((s) => !s.hidden);
    return vis.length > 0 ? vis : workbook.sheets;
  }, [workbook]);

  const sheetsToPreview = useMemo(() => {
    if (!worksheet) return [];
    if (printScope === 'allSheets') return visibleSheets;
    return [worksheet];
  }, [worksheet, visibleSheets, printScope]);

  const printOptions: SheetPrintOptions = useMemo(
    () => ({
      printScope,
      selectionRange: printScope === 'selection' ? selectionRange : undefined,
    }),
    [printScope, selectionRange],
  );

  const previewEntries = useMemo(() => {
    return sheetsToPreview.flatMap((ws) => {
      const wsPlan = buildWorksheetPrintPlan(ws, printOptions);
      return wsPlan.tiles.map((tile) => ({ ws, plan: wsPlan, tile }));
    });
  }, [sheetsToPreview, printOptions]);

  const safePageIdx = Math.min(pageIdx, Math.max(0, previewEntries.length - 1));
  const activeEntry = previewEntries[safePageIdx] ?? null;
  const plan = activeEntry?.plan ?? null;

  const activeSvg = useMemo(() => {
    if (!workbook || !activeEntry) return '';
    return renderWorksheetTileToSvgString(
      workbook,
      activeEntry.ws,
      activeEntry.plan,
      activeEntry.tile,
    );
  }, [workbook, activeEntry]);

  if (!showPrintPreview || !workbook || !worksheet || !plan) {
    return null;
  }

  const ps = activeEntry?.ws.printSetup ?? worksheet.printSetup;
  const applySetup = (patch: Partial<NonNullable<typeof ps>>) => {
    if (printScope === 'allSheets') {
      updateAllPrintSetup(
        patch,
        visibleSheets.map((s) => s.id),
      );
    } else {
      updatePrintSetup(patch, worksheet.id);
    }
  };
  const isNoneMargins =
    ps?.marginLeft === 0 &&
    ps?.marginRight === 0 &&
    ps?.marginTop === 0 &&
    ps?.marginBottom === 0;
  const isNarrowMargins =
    !ps ||
    (ps.marginLeft === 0.25 &&
      ps.marginRight === 0.25 &&
      ps.marginTop === 0.25 &&
      ps.marginBottom === 0.25);
  const isWideMargins =
    ps?.marginLeft === 1 &&
    ps?.marginRight === 1 &&
    ps?.marginTop === 1 &&
    ps?.marginBottom === 1;
  const isNormalMargins =
    ps?.marginLeft === 0.7 &&
    ps?.marginRight === 0.7 &&
    ps?.marginTop === 0.75 &&
    ps?.marginBottom === 0.75;
  const marginMode = customMarginsOpen
    ? 'custom'
    : isNoneMargins
      ? 'none'
      : isNarrowMargins
        ? 'narrow'
        : isWideMargins
          ? 'wide'
          : isNormalMargins
            ? 'normal'
            : 'custom';

  const useDefaultFit =
    ps?.fitToWidth === undefined && ps?.fitToHeight === undefined && ps?.scale === undefined;
  const scaleMode =
    useDefaultFit || (ps?.fitToWidth === 1 && ps?.fitToHeight === 1)
      ? 'fit1'
      : ps?.fitToWidth === 1 && !ps?.fitToHeight
        ? 'fitCols'
        : ps?.fitToHeight === 1 && !ps?.fitToWidth
          ? 'fitRows'
          : String(ps?.scale ?? 100);

  const handleMarginChange = (mode: string) => {
    if (mode === 'custom') {
      setCustomMarginsOpen(true);
      return;
    }
    setCustomMarginsOpen(false);
    if (mode === 'none') {
      applySetup({ marginTop: 0, marginBottom: 0, marginLeft: 0, marginRight: 0 });
    } else if (mode === 'narrow') {
      applySetup({ marginTop: 0.25, marginBottom: 0.25, marginLeft: 0.25, marginRight: 0.25 });
    } else if (mode === 'wide') {
      applySetup({ marginTop: 1, marginBottom: 1, marginLeft: 1, marginRight: 1 });
    } else {
      applySetup({ marginTop: 0.75, marginBottom: 0.75, marginLeft: 0.7, marginRight: 0.7 });
    }
    setPageIdx(0);
  };

  const handleCustomMarginValue = (
    key: 'marginTop' | 'marginBottom' | 'marginLeft' | 'marginRight',
    raw: string,
  ) => {
    const num = Number(raw);
    if (!Number.isFinite(num)) return;
    const clamped = Math.max(0, Math.min(5, num));
    applySetup({ [key]: clamped });
    setPageIdx(0);
  };

  const handleScaleChange = (mode: string) => {
    if (mode === 'fit1') {
      applySetup({ fitToWidth: 1, fitToHeight: 1 });
    } else if (mode === 'fitCols') {
      applySetup({ fitToWidth: 1, fitToHeight: undefined });
    } else if (mode === 'fitRows') {
      applySetup({ fitToWidth: undefined, fitToHeight: 1 });
    } else {
      applySetup({
        scale: Number(mode) || 100,
        fitToWidth: undefined,
        fitToHeight: undefined,
      });
    }
    setPageIdx(0);
  };

  const handlePrint = () => {
    setShowPrintPreview(false);
    setTimeout(() => {
      triggerBrowserPrint(printOptions);
    }, 60);
  };

  const handleExportPdf = async () => {
    setExportingPdf(true);
    try {
      const sheetIds =
        printScope === 'allSheets' ? visibleSheets.map((s) => s.id) : [worksheet.id];
      const pdfBytes = await exportWorkbookToPdf(workbook, {
        sheetIds,
        ...printOptions,
      });
      const base = (workbook.metadata.fileName || 'Book1').replace(/\.[^.]+$/, '');
      const blob = new Blob([new Uint8Array(pdfBytes)], { type: 'application/pdf' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download =
        printScope === 'allSheets'
          ? `${base}.pdf`
          : `${base}_${worksheet.name.replace(/[^\w-]+/g, '_')}.pdf`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      setStatusMessage(
        printScope === 'allSheets'
          ? 'Exported all sheets as PDF.'
          : `Exported "${worksheet.name}" as PDF.`,
      );
    } finally {
      setExportingPdf(false);
    }
  };

  // Scale paper preview to fit comfortably in preview pane (~520px max dimension)
  const previewScale = Math.min(480 / plan.paperWidthIn, 560 / plan.paperHeightIn);
  const previewPaperW = Math.round(plan.paperWidthIn * previewScale);
  const previewPaperH = Math.round(plan.paperHeightIn * previewScale);
  const marginLpx = Math.round(plan.marginLeftIn * previewScale);
  const marginRpx = Math.round(plan.marginRightIn * previewScale);
  const marginTpx = Math.round(plan.marginTopIn * previewScale);
  const marginBpx = Math.round(plan.marginBottomIn * previewScale);

  return (
    <div
      className="no-print fixed inset-0 z-50 flex items-center justify-center bg-black/40 p-4 select-none"
      role="dialog"
      aria-modal="true"
      aria-label="Sheet Print Preview"
    >
      <div className="flex h-[88vh] max-h-[760px] w-full max-w-[1040px] flex-col overflow-hidden rounded border border-[#C8C6C4] bg-white shadow-2xl">
        {/* Header */}
        <div className="flex h-10 shrink-0 items-center justify-between border-b border-[#D2D0CE] bg-[#217346] px-4 text-white">
          <div className="flex items-center gap-2 text-[13px] font-semibold">
            <Printer className="h-4 w-4" />
            <span>Print Preview &amp; Page Setup — {worksheet.name}</span>
          </div>
          <button
            type="button"
            onClick={() => setShowPrintPreview(false)}
            aria-label="Close Print Preview"
            className="rounded p-1 hover:bg-white/15"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="flex min-h-0 flex-1">
          {/* Left Settings Panel */}
          <aside className="flex w-[290px] shrink-0 flex-col gap-3 overflow-y-auto border-r border-[#D2D0CE] bg-[#FAF9F8] p-4 text-[12px] text-[#201F1E]">
            <div className="flex gap-2">
              <button
                type="button"
                onClick={handlePrint}
                className="flex flex-1 items-center justify-center gap-1.5 rounded bg-[#217346] px-3 py-2 text-[12px] font-semibold text-white hover:bg-[#185A36]"
              >
                <Printer className="h-4 w-4" />
                Print...
              </button>
              <button
                type="button"
                disabled={exportingPdf}
                onClick={() => void handleExportPdf()}
                className="flex items-center justify-center gap-1.5 rounded border border-[#C8C6C4] bg-white px-3 py-2 text-[12px] font-medium text-[#201F1E] hover:bg-[#F3F2F1] disabled:opacity-50"
              >
                <FileDown className="h-4 w-4 text-[#D13438]" />
                {exportingPdf ? 'PDF...' : 'PDF'}
              </button>
            </div>

            <div className="space-y-1">
              <label className="block text-[11px] font-semibold text-[#605E5C]">
                Print What
              </label>
              <select
                aria-label="Print scope"
                value={printScope}
                onChange={(e) => {
                  setPrintScope(e.target.value as 'allSheets' | 'activeSheet' | 'selection');
                  setPageIdx(0);
                }}
                className="h-8 w-full rounded border border-[#C8C6C4] bg-white px-2 text-[12px]"
              >
                <option value="allSheets">All Sheets ({visibleSheets.length})</option>
                <option value="activeSheet">Active Sheet ({worksheet.name})</option>
                <option value="selection" disabled={!selectionRange}>
                  Selection {selectionRange ? `(${formatRangeA1(selectionRange)})` : ''}
                </option>
              </select>
            </div>

            <div className="grid grid-cols-2 gap-2">
              <div className="space-y-1">
                <label className="block text-[11px] font-semibold text-[#605E5C]">
                  Orientation
                </label>
                <select
                  aria-label="Orientation"
                  value={ps?.orientation ?? 'portrait'}
                  onChange={(e) => {
                    applySetup({
                      orientation: e.target.value as 'portrait' | 'landscape',
                    });
                    setPageIdx(0);
                  }}
                  className="h-8 w-full rounded border border-[#C8C6C4] bg-white px-2 text-[12px]"
                >
                  <option value="portrait">Portrait</option>
                  <option value="landscape">Landscape</option>
                </select>
              </div>
              <div className="space-y-1">
                <label className="block text-[11px] font-semibold text-[#605E5C]">
                  Paper Size
                </label>
                <select
                  aria-label="Paper size"
                  value={ps?.paperSize ?? 1}
                  onChange={(e) => {
                    applySetup({ paperSize: Number(e.target.value) as 1 | 3 | 5 | 8 | 9 });
                    setPageIdx(0);
                  }}
                  className="h-8 w-full rounded border border-[#C8C6C4] bg-white px-2 text-[12px]"
                >
                  <option value={1}>Letter (8.5&quot; × 11&quot;)</option>
                  <option value={5}>Legal (8.5&quot; × 14&quot;)</option>
                  <option value={3}>Tabloid (11&quot; × 17&quot;)</option>
                  <option value={9}>A4</option>
                  <option value={8}>A3</option>
                </select>
              </div>
            </div>

            <div className="space-y-1.5">
              <label className="block text-[11px] font-semibold text-[#605E5C]">
                Margins
              </label>
              <select
                aria-label="Margins"
                value={marginMode}
                onChange={(e) => handleMarginChange(e.target.value)}
                className="h-8 w-full rounded border border-[#C8C6C4] bg-white px-2 text-[12px]"
              >
                <option value="none">None (0&quot; — Full Paper)</option>
                <option value="narrow">Narrow (0.25&quot; All Sides)</option>
                <option value="normal">Normal (0.7&quot; L/R, 0.75&quot; T/B)</option>
                <option value="wide">Wide (1.0&quot; All Sides)</option>
                <option value="custom">Custom Margins...</option>
              </select>
              {marginMode === 'custom' && (
                <div className="grid grid-cols-2 gap-2 rounded border border-[#E1DFDD] bg-white p-2">
                  {(
                    [
                      ['marginTop', 'Top (in)', ps?.marginTop ?? 0.25],
                      ['marginBottom', 'Bottom (in)', ps?.marginBottom ?? 0.25],
                      ['marginLeft', 'Left (in)', ps?.marginLeft ?? 0.25],
                      ['marginRight', 'Right (in)', ps?.marginRight ?? 0.25],
                    ] as const
                  ).map(([key, label, val]) => (
                    <label key={key} className="block space-y-0.5 text-[10px] font-semibold text-[#605E5C]">
                      <span>{label}</span>
                      <input
                        type="number"
                        step={0.05}
                        min={0}
                        max={5}
                        value={val}
                        onChange={(e) => handleCustomMarginValue(key, e.target.value)}
                        className="h-7 w-full rounded border border-[#C8C6C4] bg-white px-1.5 text-[11px] font-normal text-[#201F1E]"
                      />
                    </label>
                  ))}
                </div>
              )}
            </div>

            <div className="space-y-1">
              <label className="block text-[11px] font-semibold text-[#605E5C]">
                Scaling
              </label>
              <select
                aria-label="Scaling"
                value={scaleMode}
                onChange={(e) => handleScaleChange(e.target.value)}
                className="h-8 w-full rounded border border-[#C8C6C4] bg-white px-2 text-[12px]"
              >
                <option value="100">Actual Size (100%)</option>
                <option value="75">75%</option>
                <option value="50">50%</option>
                <option value="fit1">Fit Sheet on One Page (1×1)</option>
                <option value="fitCols">Fit All Columns on One Page</option>
                <option value="fitRows">Fit All Rows on One Page</option>
              </select>
            </div>

            <div className="space-y-2 rounded border border-[#E1DFDD] bg-white p-2.5">
              <div className="text-[11px] font-semibold text-[#605E5C]">Center on Page</div>
              <label className="flex cursor-pointer items-center gap-2 text-[12px]">
                <input
                  type="checkbox"
                  checked={ps?.horizontalCentered ?? true}
                  onChange={(e) =>
                    applySetup({ horizontalCentered: e.target.checked })
                  }
                />
                <span>Horizontally</span>
              </label>
              <label className="flex cursor-pointer items-center gap-2 text-[12px]">
                <input
                  type="checkbox"
                  checked={ps?.verticalCentered ?? true}
                  onChange={(e) =>
                    applySetup({ verticalCentered: e.target.checked })
                  }
                />
                <span>Vertically</span>
              </label>
            </div>

            <div className="space-y-2 rounded border border-[#E1DFDD] bg-white p-2.5">
              <div className="text-[11px] font-semibold text-[#605E5C]">Sheet Options</div>
              <label className="flex cursor-pointer items-center gap-2 text-[12px]">
                <input
                  type="checkbox"
                  checked={Boolean(ps?.gridLines ?? false)}
                  onChange={(e) => applySetup({ gridLines: e.target.checked })}
                />
                <span>Print Gridlines</span>
              </label>
              <label className="flex cursor-pointer items-center gap-2 text-[12px]">
                <input
                  type="checkbox"
                  checked={Boolean(ps?.headings)}
                  onChange={(e) => applySetup({ headings: e.target.checked })}
                />
                <span>Print Row &amp; Column Headings</span>
              </label>
            </div>

            <div className="mt-auto rounded border border-[#E1DFDD] bg-white p-2.5 text-[11px] text-[#605E5C]">
              <div>
                Printable Area: <strong>{plan.printableWidthIn.toFixed(2)}&quot; × {plan.printableHeightIn.toFixed(2)}&quot;</strong>
              </div>
              <div>
                Effective Scale: <strong>{Math.round(plan.scale * 100)}%</strong>
              </div>
              <div>
                Range: <strong>{formatRangeA1(plan.usedRange)}</strong>
              </div>
            </div>
          </aside>

          {/* Right Live Preview Canvas */}
          <div className="flex min-w-0 flex-1 flex-col bg-[#E6E6E6]">
            <div className="flex h-9 shrink-0 items-center justify-between border-b border-[#D2D0CE] bg-[#F3F2F1] px-4 text-[11px] text-[#323130]">
              <span>
                Page <strong>{safePageIdx + 1}</strong> of <strong>{previewEntries.length}</strong>
                {printScope === 'allSheets' && activeEntry ? ` — ${activeEntry.ws.name}` : ''}
              </span>
              <div className="flex items-center gap-1">
                <button
                  type="button"
                  disabled={safePageIdx <= 0}
                  onClick={() => setPageIdx((p) => Math.max(0, p - 1))}
                  className="inline-flex h-6 w-6 items-center justify-center rounded border border-[#C8C6C4] bg-white hover:bg-[#FAF9F8] disabled:opacity-40"
                  aria-label="Previous page"
                >
                  <ChevronLeft className="h-3.5 w-3.5" />
                </button>
                <button
                  type="button"
                  disabled={safePageIdx >= previewEntries.length - 1}
                  onClick={() => setPageIdx((p) => Math.min(previewEntries.length - 1, p + 1))}
                  className="inline-flex h-6 w-6 items-center justify-center rounded border border-[#C8C6C4] bg-white hover:bg-[#FAF9F8] disabled:opacity-40"
                  aria-label="Next page"
                >
                  <ChevronRight className="h-3.5 w-3.5" />
                </button>
              </div>
            </div>

            <div className="flex flex-1 items-center justify-center overflow-auto p-6">
              <div
                className="relative shrink-0 bg-white shadow-lg ring-1 ring-black/15"
                style={{
                  width: previewPaperW,
                  height: previewPaperH,
                  paddingLeft: marginLpx,
                  paddingRight: marginRpx,
                  paddingTop: marginTpx,
                  paddingBottom: marginBpx,
                  boxSizing: 'border-box',
                }}
              >
                {(marginLpx > 0 || marginRpx > 0 || marginTpx > 0 || marginBpx > 0) && (
                  <div
                    className="pointer-events-none absolute border border-dashed border-[#0078D4]/40"
                    style={{
                      left: marginLpx,
                      right: marginRpx,
                      top: marginTpx,
                      bottom: marginBpx,
                    }}
                  />
                )}
                <div
                  className="h-full w-full overflow-hidden [&>svg]:block [&>svg]:h-full [&>svg]:w-full"
                  dangerouslySetInnerHTML={{ __html: activeSvg }}
                />
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}
