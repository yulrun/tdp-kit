import { useCallback, useEffect, useRef, useState, type DragEvent } from 'react';
import { createPortal } from 'react-dom';
import {
  ArrowLeftToLine,
  ArrowRightToLine,
  ChevronsLeft,
  ChevronsRight,
  Columns2,
  FileSpreadsheet,
  FolderOpen,
  Plus,
  X,
} from 'lucide-react';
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
import {
  tabKey,
  useWorkspaceStore,
  type SplitPaneSide,
  type WorkspaceTabRef,
} from '@/store/useWorkspaceStore';

const TAB_DRAG_MIME = 'application/x-tdp-workspace-tab';

interface TabContextMenuState {
  tab: WorkspaceTabRef;
  pane: SplitPaneSide;
  x: number;
  y: number;
}

interface ResolvedTabMeta {
  fileName: string;
  isDirty: boolean;
}

function serializeTab(tab: WorkspaceTabRef): string {
  return JSON.stringify(tab);
}

function parseTabFromDataTransfer(dt: DataTransfer | null): WorkspaceTabRef | null {
  if (!dt) return null;
  const raw = dt.getData(TAB_DRAG_MIME);
  if (!raw) return null;
  try {
    const parsed = JSON.parse(raw) as Partial<WorkspaceTabRef>;
    if ((parsed.kind === 'visio' || parsed.kind === 'sheet') && typeof parsed.id === 'string') {
      return { kind: parsed.kind, id: parsed.id };
    }
  } catch {
    return null;
  }
  return null;
}

function hasWorkspaceTabType(dt: DataTransfer | null): boolean {
  if (!dt) return false;
  return Array.from(dt.types ?? []).includes(TAB_DRAG_MIME);
}

function sameTab(a: WorkspaceTabRef | null | undefined, b: WorkspaceTabRef | null | undefined): boolean {
  if (!a || !b) return false;
  return a.kind === b.kind && a.id === b.id;
}

export function SplitWorkspace() {
  const containerRef = useRef<HTMLDivElement>(null);
  const tabMenuRef = useRef<HTMLDivElement>(null);
  const plusMenuRef = useRef<HTMLDivElement>(null);

  const [draggingResizer, setDraggingResizer] = useState(false);
  const [topVisioDrawer, setTopVisioDrawer] = useState<'stencil' | 'inspector' | null>(null);

  // Tab drag-and-drop state
  const [draggingTab, setDraggingTab] = useState<{
    tab: WorkspaceTabRef;
    fromPane: SplitPaneSide;
  } | null>(null);
  const [dropTarget, setDropTarget] = useState<{
    pane: SplitPaneSide;
    index: number | null;
  } | null>(null);

  // Menus
  const [tabContextMenu, setTabContextMenu] = useState<TabContextMenuState | null>(null);
  const [plusMenuPane, setPlusMenuPane] = useState<SplitPaneSide | null>(null);

  const splitKind = useWorkspaceStore((s) => s.splitKind);
  const splitRatio = useWorkspaceStore((s) => s.splitRatio);
  const documentSplitRatio = useWorkspaceStore((s) => s.documentSplitRatio);
  const focusedPane = useWorkspaceStore((s) => s.focusedPane);
  const paneTabs = useWorkspaceStore((s) => s.paneTabs);
  const paneActiveTab = useWorkspaceStore((s) => s.paneActiveTab);
  const documentSplitTarget = useWorkspaceStore((s) => s.documentSplitTarget);
  const documentSplitPages = useWorkspaceStore((s) => s.documentSplitPages);
  const documentSplitSheets = useWorkspaceStore((s) => s.documentSplitSheets);
  const documentSplitZooms = useWorkspaceStore((s) => s.documentSplitZooms);
  const showSheetInspectorPane = useWorkspaceStore((s) => s.showSheetInspectorPane);

  const focusPane = useWorkspaceStore((s) => s.focusPane);
  const setSplitRatio = useWorkspaceStore((s) => s.setSplitRatio);
  const setDocumentSplitRatio = useWorkspaceStore((s) => s.setDocumentSplitRatio);
  const exitSplitMode = useWorkspaceStore((s) => s.exitSplitMode);
  const activateTabInPane = useWorkspaceStore((s) => s.activateTabInPane);
  const moveTabToPane = useWorkspaceStore((s) => s.moveTabToPane);
  const setDocumentSplitPage = useWorkspaceStore((s) => s.setDocumentSplitPage);
  const setDocumentSplitSheet = useWorkspaceStore((s) => s.setDocumentSplitSheet);
  const setDocumentSplitZoom = useWorkspaceStore((s) => s.setDocumentSplitZoom);
  const toggleSheetInspectorPane = useWorkspaceStore((s) => s.toggleSheetInspectorPane);
  const createNewVisioDocumentInPane = useWorkspaceStore((s) => s.createNewVisioDocumentInPane);
  const createNewSpreadsheetInPane = useWorkspaceStore((s) => s.createNewSpreadsheetInPane);

  const openDocuments = useEditorStore((s) => s.openDocuments);
  const activeDocumentId = useEditorStore((s) => s.activeDocumentId);
  const doc = useEditorStore((s) => s.doc);
  const hasUnsavedChanges = useEditorStore((s) => s.hasUnsavedChanges);
  const showStencilPane = useEditorStore((s) => s.showStencilPane);
  const showInspectorPane = useEditorStore((s) => s.showInspectorPane);
  const toggleViewOption = useEditorStore((s) => s.toggleViewOption);
  const requestCloseDocument = useEditorStore((s) => s.requestCloseDocument);
  const setShowBackstage = useEditorStore((s) => s.setShowBackstage);

  const openWorkbooks = useSheetStore((s) => s.openWorkbooks);
  const requestCloseWorkbook = useSheetStore((s) => s.requestCloseWorkbook);

  const isDocumentSplit = splitKind === 'document' && documentSplitTarget !== null;
  const currentRatio = isDocumentSplit ? documentSplitRatio : splitRatio;

  const updateRatioFromClientX = useCallback(
    (clientX: number) => {
      const container = containerRef.current;
      if (!container) return;
      const rect = container.getBoundingClientRect();
      if (rect.width <= 0) return;
      const next = (clientX - rect.left) / rect.width;
      if (isDocumentSplit) {
        setDocumentSplitRatio(next);
      } else {
        setSplitRatio(next);
      }
    },
    [isDocumentSplit, setDocumentSplitRatio, setSplitRatio],
  );

  useEffect(() => {
    if (!draggingResizer) return;
    const onPointerMove = (e: PointerEvent) => {
      updateRatioFromClientX(e.clientX);
    };
    const onPointerUp = () => {
      setDraggingResizer(false);
    };
    window.addEventListener('pointermove', onPointerMove);
    window.addEventListener('pointerup', onPointerUp);
    return () => {
      window.removeEventListener('pointermove', onPointerMove);
      window.removeEventListener('pointerup', onPointerUp);
    };
  }, [draggingResizer, updateRatioFromClientX]);

  // Close menus on outside click / Escape
  useEffect(() => {
    if (!tabContextMenu && !plusMenuPane) return;
    const onMouseDown = (e: MouseEvent) => {
      const target = e.target as Node;
      if (tabContextMenu && tabMenuRef.current && !tabMenuRef.current.contains(target)) {
        setTabContextMenu(null);
      }
      if (plusMenuPane && plusMenuRef.current && !plusMenuRef.current.contains(target)) {
        setPlusMenuPane(null);
      }
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setTabContextMenu(null);
        setPlusMenuPane(null);
      }
    };
    document.addEventListener('mousedown', onMouseDown);
    document.addEventListener('keydown', onKeyDown);
    return () => {
      document.removeEventListener('mousedown', onMouseDown);
      document.removeEventListener('keydown', onKeyDown);
    };
  }, [tabContextMenu, plusMenuPane]);

  const openFileDialog = () => {
    setShowBackstage(true);
    window.dispatchEvent(new CustomEvent('openvisio:backstage-section', { detail: 'open' }));
  };

  const resolveTabMeta = (tab: WorkspaceTabRef): ResolvedTabMeta | null => {
    if (tab.kind === 'visio') {
      const session = openDocuments.find((s) => s.id === tab.id);
      if (!session) return null;
      const isActive = session.id === activeDocumentId;
      const sessionDoc = isActive ? doc : session.doc;
      return {
        fileName: sessionDoc.metadata.fileName,
        isDirty: isActive ? hasUnsavedChanges : session.hasUnsavedChanges,
      };
    }
    const wbSession = openWorkbooks.find((w) => w.id === tab.id);
    if (!wbSession) return null;
    return {
      fileName: wbSession.workbook.metadata.fileName,
      isDirty: wbSession.hasUnsavedChanges,
    };
  };

  const closeTab = (tab: WorkspaceTabRef) => {
    if (tab.kind === 'visio') {
      requestCloseDocument(tab.id);
    } else {
      requestCloseWorkbook(tab.id);
    }
  };

  const clearDragState = () => {
    setDraggingTab(null);
    setDropTarget(null);
  };

  const canAcceptTabDrag = (e: DragEvent): boolean => {
    return draggingTab !== null || hasWorkspaceTabType(e.dataTransfer);
  };

  const handlePaneDrop = (e: DragEvent, targetPane: SplitPaneSide, targetIndex?: number) => {
    e.preventDefault();
    e.stopPropagation();
    const tab = draggingTab?.tab ?? parseTabFromDataTransfer(e.dataTransfer);
    if (tab) {
      moveTabToPane(tab, targetPane, targetIndex);
    }
    clearDragState();
  };

  const renderVisioFloatingDrawers = () => (
    <>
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
    </>
  );

  const renderSheetFloatingDrawers = () => (
    <>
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
    </>
  );

  const renderResizer = () => (
    <div
      role="separator"
      tabIndex={0}
      aria-label="Resize split workspace"
      aria-orientation="vertical"
      aria-valuemin={20}
      aria-valuemax={isDocumentSplit ? 80 : 85}
      aria-valuenow={Math.round(currentRatio * 100)}
      title={
        isDocumentSplit
          ? 'Drag to resize (double-click to reset 50:50)'
          : 'Drag to resize (double-click to reset 70:30)'
      }
      data-testid="split-resizer"
      onPointerDown={(e) => {
        e.preventDefault();
        setDraggingResizer(true);
      }}
      onDoubleClick={() => (isDocumentSplit ? setDocumentSplitRatio(0.5) : setSplitRatio(0.7))}
      onKeyDown={(e) => {
        if (e.key === 'ArrowLeft') {
          e.preventDefault();
          if (isDocumentSplit) setDocumentSplitRatio(documentSplitRatio - 0.02);
          else setSplitRatio(splitRatio - 0.02);
        } else if (e.key === 'ArrowRight') {
          e.preventDefault();
          if (isDocumentSplit) setDocumentSplitRatio(documentSplitRatio + 0.02);
          else setSplitRatio(splitRatio + 0.02);
        }
      }}
      className={`no-print group flex w-1.5 shrink-0 cursor-col-resize items-center justify-center border-x border-[#D2D0CE] transition-colors outline-none focus-visible:bg-[#2B579A]/30 ${
        draggingResizer ? 'bg-[#0078D4]/35' : 'bg-[#E1DFDD] hover:bg-[#C8C6C4]'
      }`}
    >
      <div className="h-8 w-0.5 rounded-full bg-[#8A8886] group-hover:bg-[#323130]" />
    </div>
  );

  // ==================== Document Split Screen ====================
  if (isDocumentSplit && documentSplitTarget) {
    const isVisioDoc = documentSplitTarget.kind === 'visio';
    const targetDocSession = isVisioDoc
      ? openDocuments.find((d) => d.id === documentSplitTarget.id)
      : undefined;
    const targetWbSession = !isVisioDoc
      ? openWorkbooks.find((w) => w.id === documentSplitTarget.id)
      : undefined;

    const targetDoc =
      targetDocSession?.id === activeDocumentId ? doc : targetDocSession?.doc;
    const targetWb = targetWbSession?.workbook;
    const fileName = isVisioDoc
      ? (targetDoc?.metadata.fileName ?? 'Drawing')
      : (targetWb?.metadata.fileName ?? 'Workbook');

    const renderDocPane = (side: SplitPaneSide) => {
      const otherSide: SplitPaneSide = side === 'left' ? 'right' : 'left';
      const isFocused = focusedPane === side;
      const paneWidthStyle =
        side === 'left'
          ? { width: `calc(${(documentSplitRatio * 100).toFixed(3)}% - 3px)` }
          : undefined;

      const activePageId = documentSplitPages[side];
      const otherPageId = documentSplitPages[otherSide];
      const activePageName = isVisioDoc
        ? targetDoc?.pages.find((p) => p.id === activePageId)?.name
        : undefined;

      const activeSheetId = documentSplitSheets[side];
      const otherSheetId = documentSplitSheets[otherSide];
      const activeSheetName = !isVisioDoc
        ? targetWb?.sheets.find((s) => s.id === activeSheetId)?.name
        : undefined;

      const accentBorder = isFocused
        ? isVisioDoc
          ? 'border-t-[#2B579A]'
          : 'border-t-[#217346]'
        : 'border-t-transparent';

      const pillClass = isFocused
        ? isVisioDoc
          ? 'bg-[#2B579A] text-white'
          : 'bg-[#217346] text-white'
        : 'bg-[#D2D0CE] text-[#605E5C]';

      return (
        <section
          aria-label={side === 'left' ? 'Document Left Pane' : 'Document Right Pane'}
          data-testid={`split-pane-${side}`}
          onMouseDownCapture={() => {
            if (!isFocused) focusPane(side);
          }}
          style={paneWidthStyle}
          className={`flex min-w-0 flex-col overflow-hidden border-t-2 bg-[#F3F2F1] transition-colors ${
            side === 'left' ? 'shrink-0' : 'flex-1'
          } ${accentBorder}`}
        >
          {/* Compact Document Split Header */}
          <div className="no-print flex h-[28px] shrink-0 items-center justify-between gap-2 border-b border-[#D2D0CE] bg-[#E8E6E4] px-2 text-[11px] select-none">
            <div className="flex min-w-0 items-center gap-1.5">
              <span
                className={`shrink-0 rounded px-1.5 py-0.5 text-[9px] font-semibold tracking-wide uppercase ${pillClass}`}
              >
                {side === 'left' ? 'Pane A' : 'Pane B'}
              </span>
              {isVisioDoc ? (
                <VisioFileIcon className="h-3.5 w-3.5 shrink-0 text-[#2B579A]" />
              ) : (
                <FileSpreadsheet className="h-3.5 w-3.5 shrink-0 text-[#217346]" />
              )}
              <span className="truncate font-semibold text-[#201F1E]">{fileName}</span>
              {(activePageName || activeSheetName) && (
                <span
                  className={`shrink-0 rounded px-1.5 py-0.5 text-[10px] font-medium ${
                    isVisioDoc
                      ? 'bg-[#E1ECFA] text-[#1E447E]'
                      : 'bg-[#E7F2EB] text-[#185A36]'
                  }`}
                >
                  {activePageName ?? activeSheetName}
                </span>
              )}
            </div>

            <div className="flex shrink-0 items-center gap-1.5">
              <button
                type="button"
                data-testid={`doc-split-zoom-${side}`}
                onClick={(e) => {
                  e.stopPropagation();
                  focusPane(side);
                  setDocumentSplitZoom(side, 1);
                }}
                title="Pane zoom (click to reset to 100%)"
                className="shrink-0 rounded border border-transparent px-1.5 py-0.5 text-[10px] font-medium tabular-nums text-[#605E5C] hover:border-[#C8C6C4] hover:bg-white hover:text-[#201F1E]"
              >
                {Math.round(documentSplitZooms[side] * 100)}%
              </button>
              {side === 'right' && (
                <button
                  type="button"
                  onClick={() => exitSplitMode()}
                  title="Exit Document Split Screen"
                  className="flex shrink-0 items-center gap-1 rounded border border-[#C8C6C4] bg-white px-1.5 py-0.5 text-[10px] font-medium text-[#323130] hover:bg-[#F3F2F1]"
                >
                  <Columns2 className="h-3 w-3" />
                  <span>Exit Doc Split</span>
                </button>
              )}
            </div>
          </div>

          <div className="relative flex min-w-0 flex-1 overflow-hidden">
            {isVisioDoc ? (
              <div className="flex min-w-0 flex-1 flex-col overflow-hidden">
                {isFocused && <MasterEditorBanner />}
                <Viewport
                  documentId={documentSplitTarget.id}
                  pageIdOverride={activePageId ?? undefined}
                  zoomOverride={documentSplitZooms[side]}
                  isFocusedPane={isFocused}
                  paneKey={`doc-${side}`}
                  onFocusPane={() => focusPane(side)}
                />
                <PageTabs
                  documentId={documentSplitTarget.id}
                  activePageIdOverride={activePageId ?? undefined}
                  disabledPageId={otherPageId ?? undefined}
                  onSelectPageOverride={(pageId) => setDocumentSplitPage(side, pageId)}
                  onAfterAddPage={(newPageId) => setDocumentSplitPage(side, newPageId)}
                  onBeforeInteract={() => {
                    if (!isFocused) focusPane(side);
                  }}
                />
                {isFocused && <ShapeSheetDrawer />}
              </div>
            ) : (
              <SheetWorkspace
                workbookId={documentSplitTarget.id}
                sheetIdOverride={activeSheetId ?? undefined}
                disabledSheetId={otherSheetId ?? undefined}
                zoomOverride={documentSplitZooms[side]}
                isFocusedPane={isFocused}
                onSelectSheetOverride={(sheetId) => setDocumentSplitSheet(side, sheetId)}
                onFocusPane={() => focusPane(side)}
              />
            )}
          </div>
        </section>
      );
    };

    return (
      <div
        data-testid="split-workspace"
        data-split-kind="document"
        className={`flex flex-1 overflow-hidden bg-[#E8E6E4] ${
          draggingResizer ? 'cursor-col-resize select-none' : ''
        }`}
      >
        {isVisioDoc &&
          (showStencilPane ? (
            <StencilPane />
          ) : (
            <button
              type="button"
              data-testid="doc-split-expand-stencil"
              title="Expand Shapes Pane"
              aria-label="Expand Shapes Pane"
              onClick={() => toggleViewOption('showStencilPane')}
              className="no-print flex w-6 shrink-0 flex-col items-center gap-2 border-r border-[#D2D0CE] bg-[#F3F2F1] py-2 text-[#605E5C] transition-colors hover:bg-[#E1DFDD] hover:text-[#201F1E]"
            >
              <ChevronsRight className="h-3.5 w-3.5 shrink-0" />
              <span
                className="text-[10px] font-medium tracking-wide"
                style={{ writingMode: 'vertical-rl' }}
              >
                Shapes
              </span>
            </button>
          ))}

        <div ref={containerRef} className="flex min-w-0 flex-1 overflow-hidden">
          {renderDocPane('left')}
          {renderResizer()}
          {renderDocPane('right')}
        </div>

        {!isVisioDoc ? (
          showSheetInspectorPane ? (
            <SheetInspectorDock />
          ) : (
            <button
              type="button"
              data-testid="doc-split-expand-sheet-inspector"
              title="Expand Sheet Inspector"
              aria-label="Expand Sheet Inspector"
              onClick={toggleSheetInspectorPane}
              className="no-print flex w-6 shrink-0 flex-col items-center gap-2 border-l border-[#D2D0CE] bg-[#F3F2F1] py-2 text-[#605E5C] transition-colors hover:bg-[#E7F2EB] hover:text-[#185A36]"
            >
              <ChevronsLeft className="h-3.5 w-3.5 shrink-0" />
              <span
                className="text-[10px] font-medium tracking-wide"
                style={{ writingMode: 'vertical-rl' }}
              >
                Sheet
              </span>
            </button>
          )
        ) : showInspectorPane ? (
          <InspectorDock />
        ) : (
          <button
            type="button"
            data-testid="doc-split-expand-visio-inspector"
            title="Expand Inspector Pane"
            aria-label="Expand Inspector Pane"
            onClick={() => toggleViewOption('showInspectorPane')}
            className="no-print flex w-6 shrink-0 flex-col items-center gap-2 border-l border-[#D2D0CE] bg-[#F3F2F1] py-2 text-[#605E5C] transition-colors hover:bg-[#E1DFDD] hover:text-[#201F1E]"
          >
            <ChevronsLeft className="h-3.5 w-3.5 shrink-0" />
            <span
              className="text-[10px] font-medium tracking-wide"
              style={{ writingMode: 'vertical-rl' }}
            >
              Inspector
            </span>
          </button>
        )}
      </div>
    );
  }

  // ==================== Standard Split Screen ====================
  const renderStandardPane = (side: SplitPaneSide) => {
    const tabs = paneTabs[side];
    const activeTab = paneActiveTab[side];
    const isFocused = focusedPane === side;
    const isVisioActive = activeTab?.kind === 'visio';
    const isSheetActive = activeTab?.kind === 'sheet';

    const topBorderClass = !isFocused
      ? 'border-t-transparent'
      : isVisioActive
        ? 'border-t-[#2B579A]'
        : isSheetActive
          ? 'border-t-[#217346]'
          : 'border-t-[#8A8886]';

    const badgeBgClass = !isFocused
      ? 'bg-[#D2D0CE] text-[#605E5C]'
      : isVisioActive
        ? 'bg-[#2B579A] text-white'
        : isSheetActive
          ? 'bg-[#217346] text-white'
          : 'bg-[#605E5C] text-white';

    const badgeLabel = isVisioActive
      ? 'Visio'
      : isSheetActive
        ? 'Sheets'
        : side === 'left'
          ? 'Left'
          : 'Right';

    const dropOverlayVisible =
      draggingTab !== null && draggingTab.fromPane !== side && dropTarget?.pane === side;

    const accentColor = isVisioActive ? '#2B579A' : isSheetActive ? '#217346' : '#0078D4';

    const paneWidthStyle =
      side === 'left'
        ? { width: `calc(${(splitRatio * 100).toFixed(3)}% - 3px)` }
        : undefined;

    return (
      <section
        aria-label={side === 'left' ? 'Left Workspace Pane' : 'Right Workspace Pane'}
        data-testid={`split-pane-${side}`}
        onMouseDownCapture={() => {
          if (!isFocused) focusPane(side);
        }}
        onDragOver={(e) => {
          if (!canAcceptTabDrag(e)) return;
          e.preventDefault();
          e.dataTransfer.dropEffect = 'move';
          if (dropTarget?.pane !== side) {
            setDropTarget({ pane: side, index: tabs.length });
          }
        }}
        onDragLeave={(e) => {
          if (
            e.currentTarget.contains(e.relatedTarget as Node | null)
          ) {
            return;
          }
          if (dropTarget?.pane === side) {
            setDropTarget(null);
          }
        }}
        onDrop={(e) => handlePaneDrop(e, side)}
        style={paneWidthStyle}
        className={`relative flex min-w-0 flex-col overflow-hidden border-t-2 bg-[#F3F2F1] transition-colors ${
          side === 'left' ? 'shrink-0' : 'flex-1'
        } ${topBorderClass}`}
      >
        {/* Tab Strip */}
        <div
          role="tablist"
          aria-label={side === 'left' ? 'Left Pane Tabs' : 'Right Pane Tabs'}
          data-testid={`split-tabstrip-${side}`}
          onDragOver={(e) => {
            if (!canAcceptTabDrag(e)) return;
            e.preventDefault();
            e.dataTransfer.dropEffect = 'move';
            setDropTarget({ pane: side, index: tabs.length });
          }}
          onDrop={(e) => handlePaneDrop(e, side, tabs.length)}
          className="no-print relative flex h-[28px] shrink-0 items-end gap-0.5 overflow-x-auto overflow-y-hidden border-b border-[#D2D0CE] bg-[#E8E6E4] px-1 pt-[2px] select-none"
        >
          <span
            className={`mr-1 mb-1 shrink-0 rounded px-1.5 py-0.5 text-[9px] font-semibold tracking-wide uppercase ${badgeBgClass}`}
          >
            {badgeLabel}
          </span>

          {tabs.map((tab, idx) => {
            const meta = resolveTabMeta(tab);
            if (!meta) return null;
            const key = tabKey(tab);
            const isTabActive = sameTab(tab, activeTab);
            const isDraggingThis = sameTab(draggingTab?.tab, tab);
            const showDropBefore =
              dropTarget?.pane === side &&
              dropTarget.index === idx &&
              !sameTab(draggingTab?.tab, tab);

            const activeBorderTop =
              tab.kind === 'visio' ? 'border-t-[#2B579A]' : 'border-t-[#217346]';

            return (
              <div
                key={key}
                role="tab"
                tabIndex={0}
                draggable
                aria-selected={isTabActive}
                data-testid={`split-tab-${tab.kind}-${tab.id}`}
                title={`${meta.fileName}${meta.isDirty ? ' (unsaved changes)' : ''} — Drag to reorder or move between panes`}
                onDragStart={(e) => {
                  setTabContextMenu(null);
                  setPlusMenuPane(null);
                  setDraggingTab({ tab, fromPane: side });
                  e.dataTransfer.effectAllowed = 'move';
                  e.dataTransfer.setData(TAB_DRAG_MIME, serializeTab(tab));
                }}
                onDragOver={(e) => {
                  if (!canAcceptTabDrag(e)) return;
                  e.preventDefault();
                  e.stopPropagation();
                  e.dataTransfer.dropEffect = 'move';
                  const rect = e.currentTarget.getBoundingClientRect();
                  const before = e.clientX < rect.left + rect.width / 2;
                  setDropTarget({ pane: side, index: before ? idx : idx + 1 });
                }}
                onDrop={(e) => {
                  const rect = e.currentTarget.getBoundingClientRect();
                  const before = e.clientX < rect.left + rect.width / 2;
                  handlePaneDrop(e, side, before ? idx : idx + 1);
                }}
                onDragEnd={clearDragState}
                onClick={() => activateTabInPane(side, tab)}
                onAuxClick={(e) => {
                  if (e.button === 1) {
                    e.preventDefault();
                    closeTab(tab);
                  }
                }}
                onContextMenu={(e) => {
                  e.preventDefault();
                  e.stopPropagation();
                  const clampedX = Math.max(8, Math.min(e.clientX, window.innerWidth - 196));
                  const clampedY = Math.max(8, Math.min(e.clientY, window.innerHeight - 96));
                  setTabContextMenu({ tab, pane: side, x: clampedX, y: clampedY });
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' || e.key === ' ') {
                    e.preventDefault();
                    activateTabInPane(side, tab);
                  }
                }}
                className={`group relative flex h-[24px] max-w-[180px] min-w-[92px] shrink-0 cursor-pointer items-center gap-1.5 rounded-t-[4px] border-x border-t px-2 text-[11px] transition-colors ${
                  isTabActive
                    ? `z-10 border-[#D2D0CE] ${activeBorderTop} bg-white font-semibold text-[#201F1E]`
                    : 'border-transparent bg-[#DFDDDB]/80 text-[#605E5C] hover:border-[#D2D0CE] hover:bg-[#F3F2F1] hover:text-[#201F1E]'
                } ${isDraggingThis ? 'opacity-45' : ''}`}
              >
                {showDropBefore && (
                  <span
                    className="pointer-events-none absolute top-0 bottom-0 -left-[2px] z-20 w-[2px] rounded-full"
                    style={{ backgroundColor: accentColor }}
                  />
                )}
                {tab.kind === 'visio' ? (
                  <VisioFileIcon className="h-3.5 w-3.5 shrink-0 text-[#2B579A]" />
                ) : (
                  <FileSpreadsheet className="h-3.5 w-3.5 shrink-0 text-[#217346]" />
                )}
                <span className="min-w-0 flex-1 truncate">
                  {meta.fileName}
                  {meta.isDirty ? ' *' : ''}
                </span>
                <button
                  type="button"
                  title={`Close ${meta.fileName}`}
                  aria-label={`Close ${meta.fileName}`}
                  onClick={(e) => {
                    e.stopPropagation();
                    closeTab(tab);
                  }}
                  className="flex h-4 w-4 shrink-0 items-center justify-center rounded-[2px] text-[#605E5C] opacity-75 hover:bg-[#FDE7E9] hover:text-[#A4262C] group-hover:opacity-100"
                >
                  <X className="h-3 w-3" />
                </button>
              </div>
            );
          })}

          {dropTarget?.pane === side &&
            dropTarget.index === tabs.length &&
            tabs.length > 0 && (
              <span
                className="pointer-events-none mb-0.5 h-[22px] w-[2px] shrink-0 rounded-full"
                style={{ backgroundColor: accentColor }}
              />
            )}

          {/* Per-pane New Tab (+) Menu */}
          <div className="relative mb-0.5 ml-0.5 shrink-0" ref={plusMenuPane === side ? plusMenuRef : undefined}>
            <button
              type="button"
              title="New file in this pane"
              aria-label={`New file in ${side} pane`}
              data-testid={`split-new-tab-${side}`}
              onClick={() => setPlusMenuPane((prev) => (prev === side ? null : side))}
              className="flex h-5 w-5 items-center justify-center rounded-[3px] text-[#605E5C] hover:bg-[#D2D0CE]/70 hover:text-[#201F1E]"
            >
              <Plus className="h-3.5 w-3.5" />
            </button>

            {plusMenuPane === side && (
              <div
                role="menu"
                className="absolute top-full left-0 z-[120] mt-1 w-44 rounded border border-[#C8C6C4] bg-white py-1 text-[11px] text-[#323130] shadow-lg"
              >
                <button
                  type="button"
                  role="menuitem"
                  onClick={() => {
                    setPlusMenuPane(null);
                    createNewVisioDocumentInPane(side, 'blank');
                  }}
                  className="flex w-full items-center gap-2 px-2.5 py-1.5 text-left hover:bg-[#E1ECFA]"
                >
                  <VisioFileIcon className="h-3.5 w-3.5 text-[#2B579A]" />
                  <span>New Visio Drawing</span>
                </button>
                <button
                  type="button"
                  role="menuitem"
                  onClick={() => {
                    setPlusMenuPane(null);
                    createNewSpreadsheetInPane(side);
                  }}
                  className="flex w-full items-center gap-2 px-2.5 py-1.5 text-left hover:bg-[#E7F2EB]"
                >
                  <FileSpreadsheet className="h-3.5 w-3.5 text-[#217346]" />
                  <span>New Spreadsheet</span>
                </button>
              </div>
            )}
          </div>
        </div>

        {/* Pane Content */}
        {activeTab ? (
          <div className="relative flex min-w-0 flex-1 overflow-hidden">
            {isVisioActive ? (
              <>
                <div className="flex min-w-0 flex-1 flex-col overflow-hidden">
                  {isFocused && <MasterEditorBanner />}
                  <Viewport
                    documentId={activeTab.id}
                    isFocusedPane={isFocused}
                    paneKey={`split-${side}`}
                    onFocusPane={() => focusPane(side)}
                  />
                  <PageTabs
                    documentId={activeTab.id}
                    onBeforeInteract={() => {
                      if (!isFocused) focusPane(side);
                    }}
                  />
                  {isFocused && <ShapeSheetDrawer />}
                </div>
                {isFocused && renderVisioFloatingDrawers()}
              </>
            ) : (
              <>
                <SheetWorkspace
                  workbookId={activeTab.id}
                  isFocusedPane={isFocused}
                  onFocusPane={() => focusPane(side)}
                />
                {isFocused && renderSheetFloatingDrawers()}
              </>
            )}
          </div>
        ) : (
          <div
            className={`flex flex-1 flex-col items-center justify-center gap-3 p-6 text-center transition-colors ${
              dropOverlayVisible ? 'bg-[#E1ECFA]/60' : 'bg-[#F3F2F1]'
            }`}
          >
            {side === 'left' ? (
              <VisioFileIcon className="h-10 w-10 text-[#2B579A]/60" />
            ) : (
              <FileSpreadsheet className="h-10 w-10 text-[#217346]/60" />
            )}
            <div>
              <div className="text-[13px] font-semibold text-[#201F1E]">
                {dropOverlayVisible
                  ? `Drop tab to move to ${side === 'left' ? 'Left' : 'Right'} Pane`
                  : 'Empty Pane'}
              </div>
              <div className="mt-0.5 text-[11px] text-[#605E5C]">
                Drag a tab here, create a new file, or open one from disk.
              </div>
            </div>
            <div className="flex flex-wrap items-center justify-center gap-2">
              <button
                type="button"
                onClick={() => createNewVisioDocumentInPane(side, 'blank')}
                className="flex items-center gap-1.5 rounded bg-[#2B579A] px-3 py-1.5 text-[11px] font-medium text-white hover:bg-[#1E447E]"
              >
                <Plus className="h-3.5 w-3.5" />
                New Visio Drawing
              </button>
              <button
                type="button"
                onClick={() => createNewSpreadsheetInPane(side)}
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

        {/* Cross-pane Drag Overlay */}
        {dropOverlayVisible && activeTab && (
          <div className="pointer-events-none absolute inset-x-2 top-[34px] bottom-2 z-[90] flex items-center justify-center rounded-md border-2 border-dashed border-[#0078D4] bg-[#E1ECFA]/65 backdrop-blur-[1px]">
            <div className="rounded bg-white/95 px-3 py-1.5 text-[12px] font-semibold text-[#0078D4] shadow">
              Drop to move to {side === 'left' ? 'Left' : 'Right'} Pane
            </div>
          </div>
        )}
      </section>
    );
  };

  return (
    <div
      ref={containerRef}
      data-testid="split-workspace"
      data-split-kind="workspace"
      className={`flex flex-1 overflow-hidden bg-[#E8E6E4] ${
        draggingResizer ? 'cursor-col-resize select-none' : ''
      }`}
    >
      {renderStandardPane('left')}
      {renderResizer()}
      {renderStandardPane('right')}

      {/* Portaled Tab Right-Click Context Menu */}
      {tabContextMenu &&
        typeof document !== 'undefined' &&
        createPortal(
          <div
            ref={tabMenuRef}
            role="menu"
            data-testid="split-tab-context-menu"
            style={{
              position: 'fixed',
              left: tabContextMenu.x,
              top: tabContextMenu.y,
              zIndex: 9999,
            }}
            onContextMenu={(e) => e.preventDefault()}
            className="w-44 rounded border border-[#C8C6C4] bg-white py-1 text-[11px] text-[#323130] shadow-lg select-none"
          >
            {tabContextMenu.pane === 'left' ? (
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  moveTabToPane(tabContextMenu.tab, 'right');
                  setTabContextMenu(null);
                }}
                className="flex w-full items-center gap-2 px-2.5 py-1.5 text-left hover:bg-[#F3F2F1]"
              >
                <ArrowRightToLine className="h-3.5 w-3.5 text-[#605E5C]" />
                <span>Move to Right Pane</span>
              </button>
            ) : (
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  moveTabToPane(tabContextMenu.tab, 'left');
                  setTabContextMenu(null);
                }}
                className="flex w-full items-center gap-2 px-2.5 py-1.5 text-left hover:bg-[#F3F2F1]"
              >
                <ArrowLeftToLine className="h-3.5 w-3.5 text-[#605E5C]" />
                <span>Move to Left Pane</span>
              </button>
            )}
            <div className="my-1 border-t border-[#EDEBE9]" />
            <button
              type="button"
              role="menuitem"
              onClick={() => {
                closeTab(tabContextMenu.tab);
                setTabContextMenu(null);
              }}
              className="flex w-full items-center gap-2 px-2.5 py-1.5 text-left text-[#A4262C] hover:bg-[#FDE7E9]"
            >
              <X className="h-3.5 w-3.5" />
              <span>Close</span>
            </button>
          </div>,
          document.body,
        )}
    </div>
  );
}
