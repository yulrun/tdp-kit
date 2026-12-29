import { useEffect, useMemo, useState } from 'react';
import {
  ChevronLeft,
  ChevronRight,
  FileDown,
  Printer,
  X,
} from 'lucide-react';
import { triggerBrowserPrint } from '@/components/Shell/PrintSheetView';
import { exportDocumentToPdf, renderPageToSvgString } from '@/core/formats/print/pdfExport';
import {
  computePrintTiles,
  PAPER_SIZES,
  resolvePaperKindForSize,
  type PaperSizeId,
  type PrintTile,
  type PrintTilingPlan,
} from '@/core/formats/print/tiling';
import { useEditorStore } from '@/store/useEditorStore';
import type { VPage } from '@/types/visio';

const PAPER_ID_BY_KIND: Record<number, PaperSizeId> = {
  1: 'letter',
  3: 'tabloid',
  4: 'tabloid',
  5: 'legal',
  8: 'a3',
  9: 'a4',
  25: 'archD',
  26: 'archE',
  66: 'archD',
  67: 'archE',
};

function readNum(raw: number | undefined, valueStr: string | undefined, fallback: number): number {
  if (typeof raw === 'number' && Number.isFinite(raw)) return raw;
  const parsed = Number(valueStr);
  return Number.isFinite(parsed) ? parsed : fallback;
}

interface PreviewTileEntry {
  page: VPage;
  layout: PrintTilingPlan;
  tile: PrintTile;
  marginLeftIn: number;
  marginRightIn: number;
  marginTopIn: number;
  marginBottomIn: number;
}

export function VisioPrintPreviewDialog() {
  const open = useEditorStore((s) => s.showPrintPreviewDialog);
  const setDialogOpen = useEditorStore((s) => s.setDialogOpen);
  const doc = useEditorStore((s) => s.doc);
  const activePageId = useEditorStore((s) => s.activePageId);
  const updatePageCell = useEditorStore((s) => s.updatePageCell);
  const updatePageDocumentSetup = useEditorStore((s) => s.updatePageDocumentSetup);
  const setStatusMessage = useEditorStore((s) => s.setStatusMessage);

  const [printScope, setPrintScope] = useState<'activePage' | 'allPages'>('activePage');
  const [pageIdx, setPageIdx] = useState(0);
  const [exportingPdf, setExportingPdf] = useState(false);
  const [customMarginsOpen, setCustomMarginsOpen] = useState(false);

  const foregroundPages = useMemo(
    () => doc.pages.filter((p) => !p.isBackground),
    [doc.pages],
  );
  const activePage = useMemo(
    () => doc.pages.find((p) => p.id === activePageId) ?? foregroundPages[0] ?? doc.pages[0],
    [doc.pages, activePageId, foregroundPages],
  );

  const pagesToPreview = useMemo(() => {
    if (!activePage) return [];
    if (printScope === 'allPages' && foregroundPages.length > 0) {
      return foregroundPages;
    }
    return [activePage];
  }, [activePage, printScope, foregroundPages]);

  const previewEntries = useMemo<PreviewTileEntry[]>(() => {
    const entries: PreviewTileEntry[] = [];
    for (const p of pagesToPreview) {
      const cells = p.sheet.cells;
      const layout = computePrintTiles(p);
      const marginLeftIn = Math.max(0, readNum(cells.PageLeftMargin?.numericValue, cells.PageLeftMargin?.value, 0.25));
      const marginRightIn = Math.max(0, readNum(cells.PageRightMargin?.numericValue, cells.PageRightMargin?.value, 0.25));
      const marginTopIn = Math.max(0, readNum(cells.PageTopMargin?.numericValue, cells.PageTopMargin?.value, 0.25));
      const marginBottomIn = Math.max(0, readNum(cells.PageBottomMargin?.numericValue, cells.PageBottomMargin?.value, 0.25));
      for (const tile of layout.tiles) {
        entries.push({
          page: p,
          layout,
          tile,
          marginLeftIn,
          marginRightIn,
          marginTopIn,
          marginBottomIn,
        });
      }
    }
    return entries;
  }, [pagesToPreview]);

  const safeIdx = Math.min(pageIdx, Math.max(0, previewEntries.length - 1));
  const activeEntry = previewEntries[safeIdx] ?? null;

  const pageSvgMap = useMemo(() => {
    if (!open) return new Map<number, string>();
    const map = new Map<number, string>();
    for (const p of pagesToPreview) {
      map.set(
        p.id,
        renderPageToSvgString(doc, p, {
          forPrint: true,
          includeBackground: true,
          dpi: 96,
        }),
      );
    }
    return map;
  }, [open, doc, pagesToPreview]);

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setDialogOpen('printPreview', false);
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, setDialogOpen]);

  if (!open || !activePage || !activeEntry) {
    return null;
  }

  const cells = activeEntry.page.sheet.cells;
  const targetPages = printScope === 'allPages' ? pagesToPreview : [activePage];
  const pageW = readNum(cells.PageWidth?.numericValue, cells.PageWidth?.value, 17);
  const pageH = readNum(cells.PageHeight?.numericValue, cells.PageHeight?.value, 11);
  const kindVal = Math.round(readNum(cells.PaperKind?.numericValue, cells.PaperKind?.value, 4));
  const orientVal = Math.round(
    readNum(
      cells.PrintPageOrientation?.numericValue,
      cells.PrintPageOrientation?.value,
      kindVal === 4 || pageW > pageH ? 2 : 1,
    ),
  );
  const paperSize: PaperSizeId = PAPER_ID_BY_KIND[kindVal] ?? 'tabloid';
  const orientation: 'portrait' | 'landscape' =
    kindVal === 4 || orientVal === 2 ? 'landscape' : 'portrait';

  const mL = Math.max(0, readNum(cells.PageLeftMargin?.numericValue, cells.PageLeftMargin?.value, 0.25));
  const mR = Math.max(0, readNum(cells.PageRightMargin?.numericValue, cells.PageRightMargin?.value, 0.25));
  const mT = Math.max(0, readNum(cells.PageTopMargin?.numericValue, cells.PageTopMargin?.value, 0.25));
  const mB = Math.max(0, readNum(cells.PageBottomMargin?.numericValue, cells.PageBottomMargin?.value, 0.25));

  const isNoneMargins = mL === 0 && mR === 0 && mT === 0 && mB === 0;
  const isNarrowMargins = mL === 0.25 && mR === 0.25 && mT === 0.25 && mB === 0.25;
  const isNormalMargins = mL === 0.5 && mR === 0.5 && mT === 0.5 && mB === 0.5;
  const isWideMargins = mL === 1 && mR === 1 && mT === 1 && mB === 1;
  const marginMode = customMarginsOpen
    ? 'custom'
    : isNoneMargins
      ? 'none'
      : isNarrowMargins
        ? 'narrow'
        : isNormalMargins
          ? 'normal'
          : isWideMargins
            ? 'wide'
            : 'custom';

  const fitOnPages = readNum(cells.PrintFitOnPages?.numericValue, cells.PrintFitOnPages?.value, 0) !== 0;
  const fitAcross = Math.max(1, Math.round(readNum(cells.PrintPagesAcross?.numericValue, cells.PrintPagesAcross?.value, 1)));
  const fitDown = Math.max(1, Math.round(readNum(cells.PrintPagesDown?.numericValue, cells.PrintPagesDown?.value, 1)));

  const scaleMode = !fitOnPages
    ? '100'
    : fitAcross === 1 && fitDown === 1
      ? 'fit1x1'
      : fitAcross === 2 && fitDown === 1
        ? 'fit2x1'
        : fitAcross === 1 && fitDown === 2
          ? 'fit1x2'
          : fitAcross === 2 && fitDown === 2
            ? 'fit2x2'
            : 'fit1x1';

  const handleOrientationChange = (next: 'portrait' | 'landscape') => {
    if (next === orientation) return;
    const nextKind = resolvePaperKindForSize(paperSize, next);
    for (const p of targetPages) {
      const pCells = p.sheet.cells;
      const pW = readNum(pCells.PageWidth?.numericValue, pCells.PageWidth?.value, pageW);
      const pH = readNum(pCells.PageHeight?.numericValue, pCells.PageHeight?.value, pageH);
      const nextW = next === 'landscape' ? Math.max(pW, pH) : Math.min(pW, pH);
      const nextH = next === 'landscape' ? Math.min(pW, pH) : Math.max(pW, pH);
      updatePageDocumentSetup(p.id, {
        pageWidthIn: nextW,
        pageHeightIn: nextH,
        paperKind: nextKind,
        orientation: next === 'landscape' ? 2 : 1,
      });
    }
    setPageIdx(0);
  };

  const handlePaperSizeChange = (nextSize: PaperSizeId) => {
    const spec = PAPER_SIZES[nextSize];
    const nextW = orientation === 'landscape' ? Math.max(spec.widthIn, spec.heightIn) : Math.min(spec.widthIn, spec.heightIn);
    const nextH = orientation === 'landscape' ? Math.min(spec.widthIn, spec.heightIn) : Math.max(spec.widthIn, spec.heightIn);
    const nextKind = resolvePaperKindForSize(nextSize, orientation);
    for (const p of targetPages) {
      updatePageDocumentSetup(p.id, {
        pageWidthIn: nextW,
        pageHeightIn: nextH,
        paperKind: nextKind,
        orientation: orientation === 'landscape' ? 2 : 1,
      });
    }
    setPageIdx(0);
  };

  const applyMargins = (top: number, bottom: number, left: number, right: number) => {
    for (const p of targetPages) {
      updatePageCell(p.id, 'PageTopMargin', String(top), `${top} in`);
      updatePageCell(p.id, 'PageBottomMargin', String(bottom), `${bottom} in`);
      updatePageCell(p.id, 'PageLeftMargin', String(left), `${left} in`);
      updatePageCell(p.id, 'PageRightMargin', String(right), `${right} in`);
    }
    setPageIdx(0);
  };

  const handleMarginModeChange = (mode: string) => {
    if (mode === 'custom') {
      setCustomMarginsOpen(true);
      return;
    }
    setCustomMarginsOpen(false);
    if (mode === 'none') {
      applyMargins(0, 0, 0, 0);
    } else if (mode === 'narrow') {
      applyMargins(0.25, 0.25, 0.25, 0.25);
    } else if (mode === 'wide') {
      applyMargins(1, 1, 1, 1);
    } else {
      applyMargins(0.5, 0.5, 0.5, 0.5);
    }
  };

  const handleCustomMarginValue = (
    cellName: 'PageTopMargin' | 'PageBottomMargin' | 'PageLeftMargin' | 'PageRightMargin',
    raw: string,
  ) => {
    const num = Number(raw);
    if (!Number.isFinite(num)) return;
    const clamped = Math.max(0, Math.min(5, num));
    for (const p of targetPages) {
      updatePageCell(p.id, cellName, String(clamped), `${clamped} in`);
    }
    setPageIdx(0);
  };

  const handleScaleChange = (mode: string) => {
    if (mode === '100') {
      for (const p of targetPages) {
        updatePageCell(p.id, 'PrintFitOnPages', '0', '0');
      }
    } else {
      const [across, down] =
        mode === 'fit2x1'
          ? [2, 1]
          : mode === 'fit1x2'
            ? [1, 2]
            : mode === 'fit2x2'
              ? [2, 2]
              : [1, 1];
      for (const p of targetPages) {
        updatePageCell(p.id, 'PrintFitOnPages', '1', '1');
        updatePageCell(p.id, 'PrintPagesAcross', String(across));
        updatePageCell(p.id, 'PrintPagesDown', String(down));
      }
    }
    setPageIdx(0);
  };

  const handlePrint = () => {
    setDialogOpen('printPreview', false);
    setTimeout(() => {
      triggerBrowserPrint();
    }, 60);
  };

  const handleExportPdf = async () => {
    setExportingPdf(true);
    try {
      const bytes = await exportDocumentToPdf(doc, {
        pageIds: printScope === 'activePage' ? [activePage.id] : undefined,
      });
      const base = (doc.metadata.fileName || 'Drawing').replace(/\.[^.]+$/, '');
      const blob = new Blob([new Uint8Array(bytes)], { type: 'application/pdf' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${base}.pdf`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      setStatusMessage(
        printScope === 'activePage'
          ? `Exported "${activePage.name}" as PDF.`
          : 'Exported vector PDF.',
      );
    } finally {
      setExportingPdf(false);
    }
  };

  const { layout, tile, page, marginLeftIn, marginRightIn, marginTopIn, marginBottomIn } = activeEntry;
  const activeSvg = pageSvgMap.get(page.id) ?? '';

  // Scale paper preview to fit comfortably in preview pane (~520px max dimension)
  const previewScale = Math.min(480 / layout.paperWidth, 560 / layout.paperHeight);
  const previewPaperW = Math.round(layout.paperWidth * previewScale);
  const previewPaperH = Math.round(layout.paperHeight * previewScale);
  const marginLpx = Math.round(marginLeftIn * previewScale);
  const marginRpx = Math.round(marginRightIn * previewScale);
  const marginTpx = Math.round(marginTopIn * previewScale);
  const marginBpx = Math.round(marginBottomIn * previewScale);

  const isSingleSheetDirect =
    layout.cols === 1 &&
    layout.rows === 1 &&
    (tile.width > layout.printableWidth / layout.scale + 1e-4 ||
      tile.height > layout.printableHeight / layout.scale + 1e-4);

  const viewportLeftPx = (isSingleSheetDirect ? 0 : marginLeftIn) * previewScale;
  const viewportTopPx = (isSingleSheetDirect ? 0 : marginTopIn) * previewScale;
  const viewportWidthPx = (isSingleSheetDirect ? layout.paperWidth : layout.printableWidth) * previewScale;
  const viewportHeightPx = (isSingleSheetDirect ? layout.paperHeight : layout.printableHeight) * previewScale;

  const tileTopSvgIn = layout.pageHeight - (tile.y + tile.height);
  const svgLeftPx = (isSingleSheetDirect ? 0 : -tile.x * layout.scale) * previewScale;
  const svgTopPx = (isSingleSheetDirect ? 0 : -tileTopSvgIn * layout.scale) * previewScale;
  const scaledPageWidthPx = layout.pageWidth * layout.scale * previewScale;
  const scaledPageHeightPx = layout.pageHeight * layout.scale * previewScale;

  return (
    <div
      className="no-print fixed inset-0 z-50 flex items-center justify-center bg-black/40 p-4 select-none"
      role="dialog"
      aria-modal="true"
      aria-label="Visio Print Preview"
    >
      <div className="flex h-[88vh] max-h-[760px] w-full max-w-[1040px] flex-col overflow-hidden rounded border border-[#C8C6C4] bg-white shadow-2xl">
        {/* Header */}
        <div className="flex h-10 shrink-0 items-center justify-between border-b border-[#D2D0CE] bg-[#2B579A] px-4 text-white">
          <div className="flex items-center gap-2 text-[13px] font-semibold">
            <Printer className="h-4 w-4" />
            <span>Print Preview &amp; Page Setup — {activePage.name}</span>
          </div>
          <button
            type="button"
            onClick={() => setDialogOpen('printPreview', false)}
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
                className="flex flex-1 items-center justify-center gap-1.5 rounded bg-[#2B579A] px-3 py-2 text-[12px] font-semibold text-white hover:bg-[#1E4278]"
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
                  setPrintScope(e.target.value as 'activePage' | 'allPages');
                  setPageIdx(0);
                }}
                className="h-8 w-full rounded border border-[#C8C6C4] bg-white px-2 text-[12px]"
              >
                <option value="activePage">Active Page ({activePage.name})</option>
                <option value="allPages" disabled={foregroundPages.length <= 1}>
                  All Foreground Pages ({foregroundPages.length})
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
                  value={orientation}
                  onChange={(e) =>
                    handleOrientationChange(e.target.value as 'portrait' | 'landscape')
                  }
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
                  aria-label="Paper Size"
                  value={paperSize}
                  onChange={(e) => handlePaperSizeChange(e.target.value as PaperSizeId)}
                  className="h-8 w-full rounded border border-[#C8C6C4] bg-white px-2 text-[12px]"
                >
                  <option value="letter">Letter (8.5&quot; × 11&quot;)</option>
                  <option value="legal">Legal (8.5&quot; × 14&quot;)</option>
                  <option value="tabloid">Tabloid (11&quot; × 17&quot;)</option>
                  <option value="a4">A4 (8.27&quot; × 11.69&quot;)</option>
                  <option value="a3">A3 (11.69&quot; × 16.54&quot;)</option>
                  <option value="archD">Arch D (24&quot; × 36&quot;)</option>
                  <option value="archE">Arch E (36&quot; × 48&quot;)</option>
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
                onChange={(e) => handleMarginModeChange(e.target.value)}
                className="h-8 w-full rounded border border-[#C8C6C4] bg-white px-2 text-[12px]"
              >
                <option value="none">None (0&quot; — Full Paper)</option>
                <option value="narrow">Narrow (0.25&quot; All Sides)</option>
                <option value="normal">Normal (0.5&quot; All Sides)</option>
                <option value="wide">Wide (1.0&quot; All Sides)</option>
                <option value="custom">Custom Margins...</option>
              </select>
              {marginMode === 'custom' && (
                <div className="grid grid-cols-2 gap-2 rounded border border-[#E1DFDD] bg-white p-2">
                  {(
                    [
                      ['PageTopMargin', 'Top (in)', mT],
                      ['PageBottomMargin', 'Bottom (in)', mB],
                      ['PageLeftMargin', 'Left (in)', mL],
                      ['PageRightMargin', 'Right (in)', mR],
                    ] as const
                  ).map(([cellName, label, val]) => (
                    <label key={cellName} className="block space-y-0.5 text-[10px] font-semibold text-[#605E5C]">
                      <span>{label}</span>
                      <input
                        type="number"
                        step={0.05}
                        min={0}
                        max={5}
                        value={val}
                        onChange={(e) => handleCustomMarginValue(cellName, e.target.value)}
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
                <option value="100">Actual Size (100% / 1:1)</option>
                <option value="fit1x1">Fit Drawing on One Page (1×1)</option>
                <option value="fit2x1">Fit to 2×1 Pages</option>
                <option value="fit1x2">Fit to 1×2 Pages</option>
                <option value="fit2x2">Fit to 2×2 Pages</option>
              </select>
            </div>

            <div className="mt-auto rounded border border-[#E1DFDD] bg-white p-2.5 text-[11px] text-[#605E5C]">
              <div>
                Paper: <strong>{layout.paperWidth.toFixed(2)}&quot; × {layout.paperHeight.toFixed(2)}&quot;</strong>
              </div>
              <div>
                Printable Area: <strong>{layout.printableWidth.toFixed(2)}&quot; × {layout.printableHeight.toFixed(2)}&quot;</strong>
              </div>
              <div>
                Effective Scale: <strong>{Math.round(layout.scale * 100)}%</strong>
              </div>
              <div>
                Tile Grid: <strong>{layout.cols} × {layout.rows}</strong>
              </div>
            </div>
          </aside>

          {/* Right Live Preview Canvas */}
          <div className="flex min-w-0 flex-1 flex-col bg-[#E6E6E6]">
            <div className="flex h-9 shrink-0 items-center justify-between border-b border-[#D2D0CE] bg-[#F3F2F1] px-4 text-[11px] text-[#323130]">
              <span>
                Page <strong>{safeIdx + 1}</strong> of <strong>{previewEntries.length}</strong>
                {printScope === 'allPages' ? ` — ${page.name}` : ''}
              </span>
              <div className="flex items-center gap-1">
                <button
                  type="button"
                  disabled={safeIdx <= 0}
                  onClick={() => setPageIdx((p) => Math.max(0, p - 1))}
                  className="inline-flex h-6 w-6 items-center justify-center rounded border border-[#C8C6C4] bg-white hover:bg-[#FAF9F8] disabled:opacity-40"
                  aria-label="Previous page"
                >
                  <ChevronLeft className="h-3.5 w-3.5" />
                </button>
                <button
                  type="button"
                  disabled={safeIdx >= previewEntries.length - 1}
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
                className="relative shrink-0 overflow-hidden bg-white shadow-lg ring-1 ring-black/15"
                style={{
                  width: previewPaperW,
                  height: previewPaperH,
                }}
              >
                <div
                  style={{
                    position: 'absolute',
                    left: viewportLeftPx,
                    top: viewportTopPx,
                    width: viewportWidthPx,
                    height: viewportHeightPx,
                    overflow: 'hidden',
                  }}
                >
                  <div
                    className="[&>svg]:block [&>svg]:h-full [&>svg]:w-full"
                    style={{
                      position: 'absolute',
                      left: svgLeftPx,
                      top: svgTopPx,
                      width: scaledPageWidthPx,
                      height: scaledPageHeightPx,
                    }}
                    dangerouslySetInnerHTML={{ __html: activeSvg }}
                  />
                </div>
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
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}
