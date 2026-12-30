import { useCallback, useEffect, useRef, useState } from 'react';
import { ChevronsLeft, ChevronsRight, FileSpreadsheet, FolderOpen, Plus, X } from 'lucide-react';
import { Viewport } from '@/components/Canvas/Viewport';
import { SheetInspectorDock } from '@/components/Sheets/SheetInspectorDock';
import { SheetWorkspace } from '@/components/Sheets/SheetWorkspace';
import { InspectorDock } from '@/components/Shell/InspectorDock';
import { PageTabs } from '@/components/Shell/PageTabs';
import { ShapeSheetDrawer } from '@/components/Shell/ShapeSheetDrawer';
import { StencilPane } from '@/components/Shell/StencilPane';
import { VisioFileIcon } from '@/components/Shell/VisioFileIcon';
import { MasterEditorBanner } from '@/components/Stencils/MasterEditorBanner';
import { useEditorStore } from '@/store/useEditorStore';
import { useSheetStore } from '@/store/useSheetStore';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';

export function SplitWorkspace() {
  const containerRef = useRef<HTMLDivElement>(null);
  const [dragging, setDragging] = useState(false);
  const [topVisioDrawer, setTopVisioDrawer] = useState<'stencil' | 'inspector' | null>(null);

  const splitRatio = useWorkspaceStore((s) => s.splitRatio);
  const activePane = useWorkspaceStore((s) => s.activePane);
  const showSheetInspectorPane = useWorkspaceStore((s) => s.showSheetInspectorPane);
  const focusPane = useWorkspaceStore((s) => s.focusPane);
  const setSplitRatio = useWorkspaceStore((s) => s.setSplitRatio);
  const toggleSheetInspectorPane = useWorkspaceStore((s) => s.toggleSheetInspectorPane);
  const activateVisioDocument = useWorkspaceStore((s) => s.activateVisioDocument);
  const activateSheetWorkbook = useWorkspaceStore((s) => s.activateSheetWorkbook);
  const createNewVisioDocument = useWorkspaceStore((s) => s.createNewVisioDocument);
  const createNewSpreadsheet = useWorkspaceStore((s) => s.createNewSpreadsheet);

  const openDocuments = useEditorStore((s) => s.openDocuments);
  const activeDocumentId = useEditorStore((s) => s.activeDocumentId);
  const hasOpenDocument = useEditorStore((s) => s.hasOpenDocument);
  const doc = useEditorStore((s) => s.doc);
  const hasUnsavedChanges = useEditorStore((s) => s.hasUnsavedChanges);
  const showStencilPane = useEditorStore((s) => s.showStencilPane);
  const showInspectorPane = useEditorStore((s) => s.showInspectorPane);
  const toggleViewOption = useEditorStore((s) => s.toggleViewOption);
  const requestCloseDocument = useEditorStore((s) => s.requestCloseDocument);
  const setShowBackstage = useEditorStore((s) => s.setShowBackstage);

  const openWorkbooks = useSheetStore((s) => s.openWorkbooks);
  const activeWorkbookId = useSheetStore((s) => s.activeWorkbookId);
  const hasOpenWorkbook = useSheetStore((s) => s.hasOpenWorkbook);
  const requestCloseWorkbook = useSheetStore((s) => s.requestCloseWorkbook);

  const updateRatioFromClientX = useCallback(
    (clientX: number) => {
      const container = containerRef.current;
      if (!container) return;
      const rect = container.getBoundingClientRect();
      if (rect.width <= 0) return;
      setSplitRatio((clientX - rect.left) / rect.width);
    },
    [setSplitRatio],
  );

  useEffect(() => {
    if (!dragging) return;
    const onPointerMove = (e: PointerEvent) => {
      updateRatioFromClientX(e.clientX);
    };
    const onPointerUp = () => {
      setDragging(false);
    };
    window.addEventListener('pointermove', onPointerMove);
    window.addEventListener('pointerup', onPointerUp);
    return () => {
      window.removeEventListener('pointermove', onPointerMove);
      window.removeEventListener('pointerup', onPointerUp);
    };
  }, [dragging, updateRatioFromClientX]);

  const openFileDialog = () => {
    setShowBackstage(true);
    window.dispatchEvent(
      new CustomEvent('openvisio:backstage-section', { detail: 'open' }),
    );
  };

  const visioFocused = activePane === 'visio';
  const sheetFocused = activePane === 'sheet';

  return (
    <div
      ref={containerRef}
      data-testid="split-workspace"
      className={`flex flex-1 overflow-hidden bg-[#E8E6E4] ${
        dragging ? 'cursor-col-resize select-none' : ''
      }`}
    >
      {/* Left Pane: Visio */}
      <section
        aria-label="Visio Workspace Pane"
        data-testid="split-pane-visio"
        onMouseDownCapture={() => focusPane('visio')}
        onFocusCapture={() => focusPane('visio')}
        style={{ width: `calc(${(splitRatio * 100).toFixed(3)}% - 3px)` }}
        className={`flex min-w-0 shrink-0 flex-col overflow-hidden border-t-2 bg-[#F3F2F1] transition-colors ${
          visioFocused ? 'border-t-[#2B579A]' : 'border-t-transparent'
        }`}
      >
        {/* Visio Tabs Strip */}
        <div
          role="tablist"
          aria-label="Visio Drawings"
          className="no-print flex h-[28px] shrink-0 items-end gap-0.5 overflow-x-auto overflow-y-hidden border-b border-[#D2D0CE] bg-[#E8E6E4] px-1 pt-[2px] select-none"
        >
          <span
            className={`mr-1 mb-1 shrink-0 rounded px-1.5 py-0.5 text-[9px] font-semibold tracking-wide uppercase ${
              visioFocused
                ? 'bg-[#2B579A] text-white'
                : 'bg-[#D2D0CE] text-[#605E5C]'
            }`}
          >
            Visio
          </span>

          {openDocuments.map((session) => {
            const isActive = session.id === activeDocumentId;
            const sessionDoc = isActive ? doc : session.doc;
            const isDirty = isActive ? hasUnsavedChanges : session.hasUnsavedChanges;
            const fileName = sessionDoc.metadata.fileName;

            return (
              <div
                key={session.id}
                role="tab"
                tabIndex={0}
                aria-selected={isActive}
                title={`${fileName}${isDirty ? ' (unsaved changes)' : ''}`}
                onClick={() => activateVisioDocument(session.id)}
                onAuxClick={(e) => {
                  if (e.button === 1) {
                    e.preventDefault();
                    requestCloseDocument(session.id);
                  }
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' || e.key === ' ') {
                    e.preventDefault();
                    activateVisioDocument(session.id);
                  }
                }}
                className={`group relative flex h-[24px] max-w-[180px] min-w-[96px] shrink-0 cursor-pointer items-center gap-1.5 rounded-t-[4px] border-x border-t px-2 text-[11px] transition-colors ${
                  isActive
                    ? 'z-10 border-[#D2D0CE] border-t-[#2B579A] bg-white font-semibold text-[#201F1E]'
                    : 'border-transparent bg-[#DFDDDB]/80 text-[#605E5C] hover:border-[#D2D0CE] hover:bg-[#F3F2F1] hover:text-[#201F1E]'
                }`}
              >
                <VisioFileIcon className="h-3.5 w-3.5 shrink-0 text-[#2B579A]" />
                <span className="min-w-0 flex-1 truncate">
                  {fileName}
                  {isDirty ? ' *' : ''}
                </span>
                <button
                  type="button"
                  title={`Close ${fileName}`}
                  aria-label={`Close ${fileName}`}
                  onClick={(e) => {
                    e.stopPropagation();
                    requestCloseDocument(session.id);
                  }}
                  className="flex h-4 w-4 shrink-0 items-center justify-center rounded-[2px] text-[#605E5C] opacity-75 hover:bg-[#FDE7E9] hover:text-[#A4262C] group-hover:opacity-100"
                >
                  <X className="h-3 w-3" />
                </button>
              </div>
            );
          })}

          <button
            type="button"
            title="New Visio Drawing"
            aria-label="New Visio Drawing"
            onClick={() => createNewVisioDocument('blank')}
            className="mb-0.5 ml-0.5 flex h-5 w-5 shrink-0 items-center justify-center rounded-[3px] text-[#605E5C] hover:bg-[#D2D0CE]/70 hover:text-[#201F1E]"
          >
            <Plus className="h-3.5 w-3.5" />
          </button>
        </div>

        {hasOpenDocument ? (
          <div className="relative flex min-w-0 flex-1 overflow-hidden">
            <div className="flex min-w-0 flex-1 flex-col overflow-hidden">
              <MasterEditorBanner />
              <Viewport />
              <PageTabs />
              <ShapeSheetDrawer />
            </div>

            {showStencilPane ? (
              <div
                data-testid="split-stencil-drawer"
                onMouseDownCapture={() => setTopVisioDrawer('stencil')}
                className={`no-print absolute inset-y-0 left-0 flex max-w-[calc(100%-20px)] shadow-[4px_0_16px_rgba(0,0,0,0.14)] ${
                  topVisioDrawer === 'stencil' ? 'z-[71]' : 'z-[70]'
                }`}
              >
                <StencilPane />
              </div>
            ) : (
              <button
                type="button"
                title="Expand Shapes Pane"
                aria-label="Expand Shapes Pane"
                data-testid="split-expand-stencil"
                onClick={() => {
                  setTopVisioDrawer('stencil');
                  toggleViewOption('showStencilPane');
                }}
                className="no-print absolute top-1/2 left-0 z-[60] flex h-12 w-[18px] -translate-y-1/2 items-center justify-center rounded-r-[5px] border border-l-0 border-[#C8C6C4] bg-[#F3F2F1]/95 text-[#605E5C] shadow-[1px_1px_4px_rgba(0,0,0,0.1)] backdrop-blur-[2px] transition-all hover:w-[22px] hover:border-[#2B579A]/50 hover:bg-[#E1ECFA] hover:text-[#2B579A]"
              >
                <ChevronsRight className="h-3.5 w-3.5 shrink-0" />
              </button>
            )}

            {showInspectorPane ? (
              <div
                data-testid="split-visio-inspector-drawer"
                onMouseDownCapture={() => setTopVisioDrawer('inspector')}
                className={`no-print absolute inset-y-0 right-0 flex max-w-[calc(100%-20px)] shadow-[-4px_0_16px_rgba(0,0,0,0.14)] ${
                  topVisioDrawer === 'inspector' ? 'z-[71]' : 'z-[70]'
                }`}
              >
                <InspectorDock />
              </div>
            ) : (
              <button
                type="button"
                title="Expand Diagram Inspector"
                aria-label="Expand Diagram Inspector"
                data-testid="split-expand-visio-inspector"
                onClick={() => {
                  setTopVisioDrawer('inspector');
                  toggleViewOption('showInspectorPane');
                }}
                className="no-print absolute top-1/2 right-0 z-[60] flex h-12 w-[18px] -translate-y-1/2 items-center justify-center rounded-l-[5px] border border-r-0 border-[#C8C6C4] bg-[#F3F2F1]/95 text-[#605E5C] shadow-[-1px_1px_4px_rgba(0,0,0,0.1)] backdrop-blur-[2px] transition-all hover:w-[22px] hover:border-[#2B579A]/50 hover:bg-[#E1ECFA] hover:text-[#2B579A]"
              >
                <ChevronsLeft className="h-3.5 w-3.5 shrink-0" />
              </button>
            )}
          </div>
        ) : (
          <div className="flex flex-1 flex-col items-center justify-center gap-3 bg-[#F3F2F1] p-6 text-center">
            <VisioFileIcon className="h-10 w-10 text-[#2B579A]/70" />
            <div>
              <div className="text-[13px] font-semibold text-[#201F1E]">
                No Visio Drawing Open
              </div>
              <div className="mt-0.5 text-[11px] text-[#605E5C]">
                Create a blank drawing or open a .vsdx / .vsd file.
              </div>
            </div>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => createNewVisioDocument('blank')}
                className="flex items-center gap-1.5 rounded bg-[#2B579A] px-3 py-1.5 text-[11px] font-medium text-white hover:bg-[#1E447E]"
              >
                <Plus className="h-3.5 w-3.5" />
                New Visio Drawing
              </button>
              <button
                type="button"
                onClick={openFileDialog}
                className="flex items-center gap-1.5 rounded border border-[#C8C6C4] bg-white px-3 py-1.5 text-[11px] font-medium text-[#201F1E] hover:bg-[#EDEBE9]"
              >
                <FolderOpen className="h-3.5 w-3.5" />
                Open File...
              </button>
            </div>
          </div>
        )}
      </section>

      {/* Resizable Vertical Splitter */}
      <div
        role="separator"
        tabIndex={0}
        aria-label="Resize split workspace"
        aria-orientation="vertical"
        aria-valuemin={20}
        aria-valuemax={85}
        aria-valuenow={Math.round(splitRatio * 100)}
        title="Drag to resize (double-click to reset 70:30)"
        data-testid="split-resizer"
        onPointerDown={(e) => {
          e.preventDefault();
          setDragging(true);
        }}
        onDoubleClick={() => setSplitRatio(0.7)}
        onKeyDown={(e) => {
          if (e.key === 'ArrowLeft') {
            e.preventDefault();
            setSplitRatio(splitRatio - 0.02);
          } else if (e.key === 'ArrowRight') {
            e.preventDefault();
            setSplitRatio(splitRatio + 0.02);
          }
        }}
        className={`no-print group flex w-1.5 shrink-0 cursor-col-resize items-center justify-center border-x border-[#D2D0CE] transition-colors outline-none focus-visible:bg-[#2B579A]/30 ${
          dragging ? 'bg-[#0078D4]/35' : 'bg-[#E1DFDD] hover:bg-[#C8C6C4]'
        }`}
      >
        <div className="h-8 w-0.5 rounded-full bg-[#8A8886] group-hover:bg-[#323130]" />
      </div>

      {/* Right Pane: Spreadsheets */}
      <section
        aria-label="Spreadsheets Workspace Pane"
        data-testid="split-pane-sheet"
        onMouseDownCapture={() => focusPane('sheet')}
        onFocusCapture={() => focusPane('sheet')}
        className={`flex min-w-0 flex-1 flex-col overflow-hidden border-t-2 bg-[#F3F2F1] transition-colors ${
          sheetFocused ? 'border-t-[#217346]' : 'border-t-transparent'
        }`}
      >
        {/* Sheet Tabs Strip */}
        <div
          role="tablist"
          aria-label="Spreadsheets"
          className="no-print flex h-[28px] shrink-0 items-end gap-0.5 overflow-x-auto overflow-y-hidden border-b border-[#D2D0CE] bg-[#E8E6E4] px-1 pt-[2px] select-none"
        >
          <span
            className={`mr-1 mb-1 shrink-0 rounded px-1.5 py-0.5 text-[9px] font-semibold tracking-wide uppercase ${
              sheetFocused
                ? 'bg-[#217346] text-white'
                : 'bg-[#D2D0CE] text-[#605E5C]'
            }`}
          >
            Sheets
          </span>

          {openWorkbooks.map((wbSession) => {
            const isActive = wbSession.id === activeWorkbookId;
            const isDirty = wbSession.hasUnsavedChanges;
            const fileName = wbSession.workbook.metadata.fileName;

            return (
              <div
                key={wbSession.id}
                role="tab"
                tabIndex={0}
                aria-selected={isActive}
                title={`${fileName}${isDirty ? ' (unsaved changes)' : ''}`}
                onClick={() => activateSheetWorkbook(wbSession.id)}
                onAuxClick={(e) => {
                  if (e.button === 1) {
                    e.preventDefault();
                    requestCloseWorkbook(wbSession.id);
                  }
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' || e.key === ' ') {
                    e.preventDefault();
                    activateSheetWorkbook(wbSession.id);
                  }
                }}
                className={`group relative flex h-[24px] max-w-[180px] min-w-[96px] shrink-0 cursor-pointer items-center gap-1.5 rounded-t-[4px] border-x border-t px-2 text-[11px] transition-colors ${
                  isActive
                    ? 'z-10 border-[#D2D0CE] border-t-[#217346] bg-white font-semibold text-[#201F1E]'
                    : 'border-transparent bg-[#DFDDDB]/80 text-[#605E5C] hover:border-[#D2D0CE] hover:bg-[#F3F2F1] hover:text-[#201F1E]'
                }`}
              >
                <FileSpreadsheet className="h-3.5 w-3.5 shrink-0 text-[#217346]" />
                <span className="min-w-0 flex-1 truncate">
                  {fileName}
                  {isDirty ? ' *' : ''}
                </span>
                <button
                  type="button"
                  title={`Close ${fileName}`}
                  aria-label={`Close ${fileName}`}
                  onClick={(e) => {
                    e.stopPropagation();
                    requestCloseWorkbook(wbSession.id);
                  }}
                  className="flex h-4 w-4 shrink-0 items-center justify-center rounded-[2px] text-[#605E5C] opacity-75 hover:bg-[#FDE7E9] hover:text-[#A4262C] group-hover:opacity-100"
                >
                  <X className="h-3 w-3" />
                </button>
              </div>
            );
          })}

          <button
            type="button"
            title="New Spreadsheet"
            aria-label="New Spreadsheet"
            onClick={() => createNewSpreadsheet()}
            className="mb-0.5 ml-0.5 flex h-5 w-5 shrink-0 items-center justify-center rounded-[3px] text-[#605E5C] hover:bg-[#D2D0CE]/70 hover:text-[#201F1E]"
          >
            <Plus className="h-3.5 w-3.5" />
          </button>
        </div>

        {hasOpenWorkbook ? (
          <div className="relative flex min-w-0 flex-1 overflow-hidden">
            <SheetWorkspace />

            {showSheetInspectorPane ? (
              <div
                data-testid="split-sheet-inspector-drawer"
                className="no-print absolute inset-y-0 right-0 z-[70] flex max-w-[calc(100%-20px)] shadow-[-4px_0_16px_rgba(0,0,0,0.14)]"
              >
                <SheetInspectorDock />
              </div>
            ) : (
              <button
                type="button"
                title="Expand Sheet Inspector"
                aria-label="Expand Sheet Inspector"
                data-testid="split-expand-sheet-inspector"
                onClick={toggleSheetInspectorPane}
                className="no-print absolute top-1/2 right-0 z-[60] flex h-12 w-[18px] -translate-y-1/2 items-center justify-center rounded-l-[5px] border border-r-0 border-[#C8C6C4] bg-[#F3F2F1]/95 text-[#605E5C] shadow-[-1px_1px_4px_rgba(0,0,0,0.1)] backdrop-blur-[2px] transition-all hover:w-[22px] hover:border-[#217346]/50 hover:bg-[#E7F2EB] hover:text-[#185A36]"
              >
                <ChevronsLeft className="h-3.5 w-3.5 shrink-0" />
              </button>
            )}
          </div>
        ) : (
          <div className="flex flex-1 flex-col items-center justify-center gap-3 bg-[#F3F2F1] p-6 text-center">
            <FileSpreadsheet className="h-10 w-10 text-[#217346]/70" />
            <div>
              <div className="text-[13px] font-semibold text-[#201F1E]">
                No Spreadsheet Open
              </div>
              <div className="mt-0.5 text-[11px] text-[#605E5C]">
                Create a blank workbook or open an .xlsx / .csv / .ods file.
              </div>
            </div>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => createNewSpreadsheet()}
                className="flex items-center gap-1.5 rounded bg-[#217346] px-3 py-1.5 text-[11px] font-medium text-white hover:bg-[#185A36]"
              >
                <Plus className="h-3.5 w-3.5" />
                New Spreadsheet
              </button>
              <button
                type="button"
                onClick={openFileDialog}
                className="flex items-center gap-1.5 rounded border border-[#C8C6C4] bg-white px-3 py-1.5 text-[11px] font-medium text-[#201F1E] hover:bg-[#EDEBE9]"
              >
                <FolderOpen className="h-3.5 w-3.5" />
                Open File...
              </button>
            </div>
          </div>
        )}
      </section>
    </div>
  );
}
