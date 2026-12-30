import { useMemo } from 'react';
import { AlertTriangle, CheckCircle2, Maximize2, Table2, X } from 'lucide-react';
import { computeSelectionStats } from '@/core/sheets/selectionStats';
import { countAutoFilterRecords } from '@/core/sheets/sortFilter';
import { useEditorStore } from '@/store/useEditorStore';
import { useSheetStore } from '@/store/useSheetStore';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';
import type { VShape } from '@/types/visio';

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

function readCellNumber(raw: number | undefined, value: string | undefined, fallback = 0): number {
  if (typeof raw === 'number' && Number.isFinite(raw)) return raw;
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : fallback;
}

export function StatusBar() {
  const hasOpenDocument = useEditorStore((s) => s.hasOpenDocument);
  const pages = useEditorStore((s) => s.doc.pages);
  const activePageId = useEditorStore((s) => s.activePageId);
  const selectedShapeIds = useEditorStore((s) => s.selectedShapeIds);
  const statusMessage = useEditorStore((s) => s.statusMessage);
  const setStatusMessage = useEditorStore((s) => s.setStatusMessage);
  const diagnostics = useEditorStore((s) => s.diagnostics);
  const activityLog = useEditorStore((s) => s.activityLog);
  const autoSaveEnabled = useEditorStore((s) => s.autoSaveEnabled);
  const lastAutoSavedAt = useEditorStore((s) => s.lastAutoSavedAt);
  const hasUnsavedChanges = useEditorStore((s) => s.hasUnsavedChanges);
  const zoom = useEditorStore((s) => s.zoom);
  const setZoom = useEditorStore((s) => s.setZoom);
  const fitPageToViewport = useEditorStore((s) => s.fitPageToViewport);
  const showShapeSheet = useEditorStore((s) => s.showShapeSheet);
  const showInspectorPane = useEditorStore((s) => s.showInspectorPane);
  const setActiveInspectorTab = useEditorStore((s) => s.setActiveInspectorTab);
  const toggleViewOption = useEditorStore((s) => s.toggleViewOption);

  const activeMode = useWorkspaceStore((s) => s.activeMode);
  const layoutMode = useWorkspaceStore((s) => s.layoutMode);
  const splitKind = useWorkspaceStore((s) => s.splitKind);
  const focusedPane = useWorkspaceStore((s) => s.focusedPane);
  const isDocSplit = layoutMode === 'split' && splitKind === 'document';
  const focusedPaneLabel = focusedPane === 'left' ? 'Pane A' : 'Pane B';
  const hasOpenWorkbook = useSheetStore((s) => s.hasOpenWorkbook);
  const openWorkbooks = useSheetStore((s) => s.openWorkbooks);
  const activeWorkbookId = useSheetStore((s) => s.activeWorkbookId);
  const sheetZoom = useSheetStore((s) => s.zoom);
  const setSheetZoom = useSheetStore((s) => s.setZoom);
  const fitUsedSheetToViewport = useSheetStore((s) => s.fitUsedSheetToViewport);
  const sheetStatusMessage = useSheetStore((s) => s.statusMessage);
  const setSheetStatusMessage = useSheetStore((s) => s.setStatusMessage);
  const sheetSelection = useSheetStore((s) => s.selection);

  const isSheetActive = hasOpenWorkbook && activeMode === 'sheet';
  const wbSession = isSheetActive
    ? openWorkbooks.find((w) => w.id === activeWorkbookId)
    : undefined;
  const activeSheet =
    wbSession?.workbook.sheets.find((ws) => ws.id === wbSession.activeSheetId) ??
    wbSession?.workbook.sheets[0];

  const isMultiCellSelection =
    sheetSelection.startRow !== sheetSelection.endRow ||
    sheetSelection.startCol !== sheetSelection.endCol;

  const selectionStats = useMemo(() => {
    if (!isSheetActive || !activeSheet || !isMultiCellSelection) return null;
    return computeSelectionStats(activeSheet, sheetSelection);
  }, [isSheetActive, activeSheet, sheetSelection, isMultiCellSelection]);

  const filterCounts = useMemo(() => {
    if (!isSheetActive || !activeSheet?.autoFilter) return null;
    return countAutoFilterRecords(activeSheet, activeSheet.autoFilter);
  }, [isSheetActive, activeSheet]);

  if (isSheetActive) {
    const sheets = wbSession?.workbook.sheets ?? [];
    const activeSheetIdx = Math.max(
      0,
      sheets.findIndex((ws) => ws.id === wbSession?.activeSheetId),
    );
    const sourceFormat = wbSession?.workbook.metadata.sourceFormat ?? 'new';

    const copyStat = (label: string, value: string) => {
      try {
        void navigator.clipboard?.writeText(value);
      } catch {
        // Ignore clipboard denial
      }
      setSheetStatusMessage(`Copied ${label}: ${value}`);
    };

    const fmtStat = (n: number): string =>
      Number.isInteger(n)
        ? n.toLocaleString()
        : n.toLocaleString(undefined, { maximumFractionDigits: 4 });

    return (
      <footer className="no-print flex h-6 shrink-0 items-center justify-between border-t border-[#D2D0CE] bg-[#F3F2F1] px-2.5 text-[11px] text-[#605E5C] select-none">
        <div className="flex min-w-0 items-center gap-3">
          <span className="shrink-0 font-medium text-[#323130]">
            Sheet {sheets.length > 0 ? activeSheetIdx + 1 : 0} of {sheets.length}
          </span>
          <span className="shrink-0 rounded bg-[#E7F2EB] px-1.5 py-0.5 font-mono text-[10px] font-semibold uppercase text-[#185A36]">
            {sourceFormat}
          </span>
          <span className="shrink-0 text-[#185A36]">Ready</span>
          {filterCounts && (
            <span
              data-testid="sheet-filter-count-pill"
              className="shrink-0 rounded bg-[#E7F2EB] px-1.5 py-0.5 text-[10px] font-medium text-[#185A36]"
            >
              {filterCounts.visible} of {filterCounts.total} records
            </span>
          )}
          {sheetStatusMessage && (
            <span className="flex min-w-0 items-center gap-1 border-l border-[#D2D0CE] pl-3 text-[#217346]">
              <span className="max-w-[300px] truncate">{sheetStatusMessage}</span>
              <button
                type="button"
                onClick={() => setSheetStatusMessage(null)}
                title="Dismiss message"
                className="shrink-0 rounded p-0.5 hover:bg-[#E1DFDD]"
              >
                <X className="h-2.5 w-2.5" />
              </button>
            </span>
          )}
        </div>

        <div className="flex shrink-0 items-center gap-2.5">
          {selectionStats && selectionStats.nonEmptyCount > 0 && (
            <div
              data-testid="sheet-selection-stats"
              className="flex items-center gap-2 border-r border-[#D2D0CE] pr-2.5 text-[10.5px] tabular-nums"
            >
              {selectionStats.numericCount > 0 && selectionStats.average !== null && (
                <button
                  type="button"
                  title="Click to copy Average"
                  onClick={() => copyStat('Average', fmtStat(selectionStats.average!))}
                  className="rounded px-1 hover:bg-[#E7F2EB] hover:text-[#185A36]"
                >
                  Avg: <span className="font-semibold text-[#201F1E]">{fmtStat(selectionStats.average)}</span>
                </button>
              )}
              <button
                type="button"
                title="Click to copy Count"
                onClick={() => copyStat('Count', String(selectionStats.nonEmptyCount))}
                className="rounded px-1 hover:bg-[#E7F2EB] hover:text-[#185A36]"
              >
                Count: <span className="font-semibold text-[#201F1E]">{selectionStats.nonEmptyCount}</span>
              </button>
              {selectionStats.numericCount > 0 && selectionStats.min !== null && (
                <button
                  type="button"
                  title="Click to copy Min"
                  onClick={() => copyStat('Min', fmtStat(selectionStats.min!))}
                  className="rounded px-1 hover:bg-[#E7F2EB] hover:text-[#185A36]"
                >
                  Min: <span className="font-semibold text-[#201F1E]">{fmtStat(selectionStats.min)}</span>
                </button>
              )}
              {selectionStats.numericCount > 0 && selectionStats.max !== null && (
                <button
                  type="button"
                  title="Click to copy Max"
                  onClick={() => copyStat('Max', fmtStat(selectionStats.max!))}
                  className="rounded px-1 hover:bg-[#E7F2EB] hover:text-[#185A36]"
                >
                  Max: <span className="font-semibold text-[#201F1E]">{fmtStat(selectionStats.max)}</span>
                </button>
              )}
              {selectionStats.numericCount > 0 && selectionStats.sum !== null && (
                <button
                  type="button"
                  title="Click to copy Sum"
                  onClick={() => copyStat('Sum', fmtStat(selectionStats.sum!))}
                  className="rounded px-1 hover:bg-[#E7F2EB] hover:text-[#185A36]"
                >
                  Sum: <span className="font-semibold text-[#201F1E]">{fmtStat(selectionStats.sum)}</span>
                </button>
              )}
            </div>
          )}
          <div className="flex items-center gap-1.5">
            {isDocSplit && (
              <span
                data-testid="statusbar-zoom-pane-badge"
                className="rounded bg-[#E7F2EB] px-1.5 py-0.5 text-[9.5px] font-semibold uppercase tracking-wide text-[#185A36]"
              >
                {focusedPaneLabel}
              </span>
            )}
            <input
              type="range"
              min={0.25}
              max={4}
              step={0.05}
              value={sheetZoom}
              aria-label="Spreadsheet zoom level"
              onChange={(e) => setSheetZoom(Number(e.target.value))}
              className="h-1 w-24 accent-[#217346]"
            />
            <button
              type="button"
              onClick={() => setSheetZoom(1)}
              title="Reset zoom to 100%"
              className="w-10 rounded px-1 text-right tabular-nums hover:bg-[#E1DFDD] hover:text-[#185A36]"
            >
              {Math.round(sheetZoom * 100)}%
            </button>
            <button
              type="button"
              data-testid="sheet-fit-used-button"
              onClick={() => fitUsedSheetToViewport()}
              title="Fit & Center Used Sheet (Ctrl+Shift+W)"
              className="rounded p-0.5 hover:bg-[#E1DFDD] hover:text-[#185A36]"
            >
              <Maximize2 className="h-3 w-3" />
            </button>
          </div>
        </div>
      </footer>
    );
  }

  const pageIdx = Math.max(0, pages.findIndex((p) => p.id === activePageId));
  const page = pages[pageIdx] ?? pages[0];
  const shape =
    selectedShapeIds.length > 0 && page
      ? findShapeRecursive(page.shapes, selectedShapeIds[0])
      : undefined;

  const widthIn = shape ? readCellNumber(shape.sheet.cells.Width?.numericValue, shape.sheet.cells.Width?.value) : 0;
  const heightIn = shape ? readCellNumber(shape.sheet.cells.Height?.numericValue, shape.sheet.cells.Height?.value) : 0;
  const angleRad = shape ? readCellNumber(shape.sheet.cells.Angle?.numericValue, shape.sheet.cells.Angle?.value) : 0;
  const angleDeg = (angleRad * 180) / Math.PI;

  const errorCount =
    activityLog.length > 0
      ? activityLog.filter((e) => e.severity === 'error').length
      : diagnostics.filter((msg) => /error|circular/i.test(msg)).length;
  const warningCount =
    activityLog.length > 0
      ? activityLog.filter((e) => e.severity === 'warning').length
      : diagnostics.length - errorCount;

  const openDiagnostics = () => {
    if (!showInspectorPane) {
      toggleViewOption('showInspectorPane');
    }
    setActiveInspectorTab('panExplorer');
    window.dispatchEvent(new CustomEvent('openvisio:expand-explorer'));
  };

  return (
    <footer className="no-print flex h-6 shrink-0 items-center justify-between border-t border-[#D2D0CE] bg-[#F3F2F1] px-2.5 text-[11px] text-[#605E5C] select-none">
      {/* Left: Page & Shape Readout */}
      <div className="flex min-w-0 items-center gap-3">
        <span className="shrink-0 font-medium text-[#323130]">
          {hasOpenDocument ? (
            <>
              Page {pageIdx + 1} of {pages.length}
              {page?.isBackground ? ' (Bg)' : ''}
            </>
          ) : (
            <span className="text-[#A19F9D]">No document open</span>
          )}
        </span>

        {hasOpenDocument && shape && (
          <span className="shrink-0 border-l border-[#D2D0CE] pl-3 tabular-nums">
            W: {widthIn.toFixed(2)} in | H: {heightIn.toFixed(2)} in | Angle:{' '}
            {angleDeg.toFixed(1)}°
          </span>
        )}

        {statusMessage && (
          <span className="flex min-w-0 items-center gap-1 border-l border-[#D2D0CE] pl-3 text-[#2B579A]">
            <span className="truncate max-w-[300px]">{statusMessage}</span>
            <button
              type="button"
              onClick={() => setStatusMessage(null)}
              title="Dismiss message"
              className="shrink-0 rounded p-0.5 hover:bg-[#E1DFDD]"
            >
              <X className="h-2.5 w-2.5" />
            </button>
          </span>
        )}
      </div>

      {/* Right: AutoSave + Diagnostics + ShapeSheet + Zoom */}
      <div className="flex shrink-0 items-center gap-2.5">
        {autoSaveEnabled ? (
          <span
            title={
              lastAutoSavedAt
                ? `Last auto-saved to browser recovery storage (IndexedDB) at ${new Date(lastAutoSavedAt).toLocaleTimeString()}`
                : 'AutoSave to browser recovery storage (IndexedDB) is enabled'
            }
            className="flex items-center gap-1 rounded bg-[#DFF6DD] px-1.5 py-0.5 text-[10px] font-medium text-[#107C10]"
          >
            <span className="h-1.5 w-1.5 rounded-full bg-[#107C10]" />
            <span>
              {lastAutoSavedAt
                ? `AutoSave: ${new Date(lastAutoSavedAt).toLocaleTimeString([], {
                    hour: '2-digit',
                    minute: '2-digit',
                    hour12: false,
                  })}`
                : 'AutoSave On'}
            </span>
          </span>
        ) : hasUnsavedChanges ? (
          <span
            title="Document has unsaved changes"
            className="flex items-center gap-1 px-1 py-0.5 text-[10px] font-medium text-[#92400E]"
          >
            <span className="h-1.5 w-1.5 rounded-full bg-[#D97706]" />
            <span>Unsaved</span>
          </span>
        ) : null}

        <button
          type="button"
          onClick={openDiagnostics}
          title="Open Loaded Files & Error Log in Pan & Explorer"
          className={`flex items-center gap-1 rounded px-1.5 py-0.5 text-[10px] font-medium transition-colors ${
            errorCount > 0
              ? 'bg-[#FDE7E9] font-semibold text-[#A4262C] hover:bg-[#F9C6CB]'
              : warningCount > 0
                ? 'bg-[#FEF3C7] font-semibold text-[#92400E] hover:bg-[#FDE68A]'
                : 'text-[#605E5C] hover:bg-[#E1DFDD]'
          }`}
        >
          {errorCount > 0 ? (
            <>
              <span className="h-1.5 w-1.5 rounded-full bg-[#D13438]" />
              <AlertTriangle className="h-3 w-3" />
              <span>
                {errorCount} error{errorCount === 1 ? '' : 's'}
                {warningCount > 0 ? `, ${warningCount} warn` : ''}
              </span>
            </>
          ) : warningCount > 0 ? (
            <>
              <span className="h-1.5 w-1.5 rounded-full bg-[#D97706]" />
              <AlertTriangle className="h-3 w-3" />
              <span>
                {warningCount} warning{warningCount === 1 ? '' : 's'}
              </span>
            </>
          ) : (
            <>
              <CheckCircle2 className="h-3 w-3 text-[#107C10]" />
              <span>Log</span>
            </>
          )}
        </button>

        <button
          type="button"
          disabled={!hasOpenDocument}
          onClick={() => toggleViewOption('showShapeSheet')}
          title="Toggle ShapeSheet (Shift+F2)"
          className={`flex items-center gap-1 rounded px-1.5 py-0.5 disabled:cursor-not-allowed disabled:opacity-45 ${
            showShapeSheet && hasOpenDocument ? 'bg-[#E1ECFA] font-medium text-[#2B579A]' : 'hover:bg-[#E1DFDD]'
          }`}
        >
          <Table2 className="h-3 w-3" />
          ShapeSheet
        </button>

        <div
          className={`flex items-center gap-1.5 border-l border-[#D2D0CE] pl-2.5 ${
            !hasOpenDocument ? 'pointer-events-none opacity-45' : ''
          }`}
        >
          {isDocSplit && (
            <span
              data-testid="statusbar-zoom-pane-badge"
              className="rounded bg-[#E1ECFA] px-1.5 py-0.5 text-[9.5px] font-semibold uppercase tracking-wide text-[#1E447E]"
            >
              {focusedPaneLabel}
            </span>
          )}
          <input
            type="range"
            min={0.1}
            max={4}
            step={0.05}
            value={zoom}
            disabled={!hasOpenDocument}
            aria-label="Zoom level"
            onChange={(e) => setZoom(Number(e.target.value))}
            className="h-1 w-24 accent-[#2B579A]"
          />
          <span className="w-9 text-right tabular-nums">{Math.round(zoom * 100)}%</span>
          <button
            type="button"
            disabled={!hasOpenDocument}
            onClick={() => fitPageToViewport()}
            title="Fit Page (Ctrl+Shift+W)"
            className="rounded p-0.5 hover:bg-[#E1DFDD] hover:text-[#2B579A] disabled:cursor-not-allowed"
          >
            <Maximize2 className="h-3 w-3" />
          </button>
        </div>
      </div>
    </footer>
  );
}
