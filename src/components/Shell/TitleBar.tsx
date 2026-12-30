import { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ChevronDown,
  Columns2,
  GitCommitHorizontal,
  LayoutPanelLeft,
  MousePointer2,
  Redo2,
  Save,
  Search,
  Undo2,
} from 'lucide-react';
import { DownloadLatestButton } from '@/components/Shell/DownloadLatestButton';
import { exportDocumentToPdf } from '@/core/formats/print/pdfExport';
import { exportWorkbookToPdf } from '@/core/sheets/formats/print/sheetPrint';
import { useEditorStore } from '@/store/useEditorStore';
import { useSheetStore } from '@/store/useSheetStore';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';
import { SHELL_THEME_CLASSES, resolveShellTheme } from '@/utils/shellTheme';
import {
  deleteAutoSaveSnapshot,
  getAutoSaveSnapshotKey,
} from '@/utils/autoSaveStorage';
import { saveBytesWithPicker, triggerFallbackDownload } from '@/utils/fileSystemAccess';

interface CommandItem {
  id: string;
  label: string;
  keywords: string;
  shortcut?: string;
  run: () => void;
}

export function TitleBar() {
  const hasOpenDocument = useEditorStore((s) => s.hasOpenDocument);
  const doc = useEditorStore((s) => s.doc);
  const fileName = doc.metadata.fileName;
  const legacyUpgradePrompt = useEditorStore((s) => s.legacyUpgradePrompt);
  const activeTool = useEditorStore((s) => s.activeTool);
  const setActiveTool = useEditorStore((s) => s.setActiveTool);

  const activeMode = useWorkspaceStore((s) => s.activeMode);
  const layoutMode = useWorkspaceStore((s) => s.layoutMode);
  const splitKind = useWorkspaceStore((s) => s.splitKind);
  const activePane = useWorkspaceStore((s) => s.activePane);
  const toggleSplitMode = useWorkspaceStore((s) => s.toggleSplitMode);
  const enterStandardSplit = useWorkspaceStore((s) => s.enterStandardSplit);
  const enterDocumentSplit = useWorkspaceStore((s) => s.enterDocumentSplit);
  const exitSplitMode = useWorkspaceStore((s) => s.exitSplitMode);
  const hasOpenWorkbook = useSheetStore((s) => s.hasOpenWorkbook);
  const openWorkbooks = useSheetStore((s) => s.openWorkbooks);
  const activeWorkbookId = useSheetStore((s) => s.activeWorkbookId);
  const isSheetActive = hasOpenWorkbook && activeMode === 'sheet';
  const hasAnyOpenDoc = hasOpenDocument || hasOpenWorkbook;
  const activeSheetSession = isSheetActive
    ? openWorkbooks.find((w) => w.id === activeWorkbookId)
    : undefined;
  const activeWorkbook = activeSheetSession?.workbook;

  const canUndo = useEditorStore((s) => s.canUndo);
  const canRedo = useEditorStore((s) => s.canRedo);
  const undoLabel = useEditorStore((s) => s.undoLabel);
  const redoLabel = useEditorStore((s) => s.redoLabel);
  const undo = useEditorStore((s) => s.undo);
  const redo = useEditorStore((s) => s.redo);

  const sheetCanUndo = activeSheetSession?.canUndo ?? false;
  const sheetCanRedo = activeSheetSession?.canRedo ?? false;
  const sheetUndoLabel = activeSheetSession?.undoLabel ?? null;
  const sheetRedoLabel = activeSheetSession?.redoLabel ?? null;
  const sheetUndo = useSheetStore((s) => s.undo);
  const sheetRedo = useSheetStore((s) => s.redo);

  const autoSaveEnabled = useEditorStore((s) => s.autoSaveEnabled);
  const autoSaveIntervalMinutes = useEditorStore((s) => s.autoSaveIntervalMinutes);
  const setAutoSaveEnabled = useEditorStore((s) => s.setAutoSaveEnabled);
  const setShowBackstage = useEditorStore((s) => s.setShowBackstage);
  const setDialogOpen = useEditorStore((s) => s.setDialogOpen);
  const toggleViewOption = useEditorStore((s) => s.toggleViewOption);
  const showInspectorPane = useEditorStore((s) => s.showInspectorPane);
  const setActiveInspectorTab = useEditorStore((s) => s.setActiveInspectorTab);
  const applyBooleanOp = useEditorStore((s) => s.applyBooleanOp);
  const validateDiagram = useEditorStore((s) => s.validateDiagram);
  const reLayoutActivePage = useEditorStore((s) => s.reLayoutActivePage);
  const fitPageToViewport = useEditorStore((s) => s.fitPageToViewport);
  const newDocument = useEditorStore((s) => s.newDocument);
  const setStatusMessage = useEditorStore((s) => s.setStatusMessage);

  const [query, setQuery] = useState('');
  const [dropdownOpen, setDropdownOpen] = useState(false);
  const [highlightIndex, setHighlightIndex] = useState(0);
  const [splitMenuOpen, setSplitMenuOpen] = useState(false);
  const searchInputRef = useRef<HTMLInputElement>(null);
  const splitMenuRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!splitMenuOpen) return;
    const onMouseDown = (e: MouseEvent) => {
      if (splitMenuRef.current && !splitMenuRef.current.contains(e.target as Node)) {
        setSplitMenuOpen(false);
      }
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setSplitMenuOpen(false);
    };
    document.addEventListener('mousedown', onMouseDown);
    document.addEventListener('keydown', onKeyDown);
    return () => {
      document.removeEventListener('mousedown', onMouseDown);
      document.removeEventListener('keydown', onKeyDown);
    };
  }, [splitMenuOpen]);

  const canDocSplit = isSheetActive
    ? Boolean(activeWorkbook && activeWorkbook.sheets.length >= 2)
    : hasOpenDocument && doc.pages.length >= 2;
  const docSplitDisabledReason = isSheetActive
    ? 'Requires at least 2 worksheets in the active workbook'
    : 'Requires at least 2 pages in the active drawing';

  const handleQuickSave = async () => {
    if (isSheetActive && activeWorkbook) {
      const sheetStore = useSheetStore.getState();
      try {
        const srcFmt = activeWorkbook.metadata.sourceFormat;
        const saveExt =
          srcFmt === 'new' || srcFmt === 'xls' ? 'xlsx' : srcFmt;
        const prevName = activeWorkbook.metadata.fileName;
        const base = prevName.replace(/\.(xlsx|xlsm|xls|ods|csv|tsv|tab)$/i, '');
        const outName = `${base}.${saveExt}`;
        const bytes = await sheetStore.saveWorkbookBytes(saveExt, activeWorkbook.id);
        const result = await saveBytesWithPicker(bytes, outName, saveExt);
        if (result.saved) {
          sheetStore.markWorkbookSaved(result.fileName, saveExt);
          sheetStore.setStatusMessage(`Saved "${result.fileName}".`);
        } else if (result.method === 'cancelled') {
          sheetStore.setStatusMessage('Save cancelled.');
        }
      } catch (err) {
        sheetStore.setStatusMessage(
          `Save failed: ${err instanceof Error ? err.message : String(err)}`,
        );
      }
      return;
    }

    const store = useEditorStore.getState();
    try {
      const prevName = store.doc.metadata.fileName;
      const bytes = await store.saveDocumentBytes('vsdx');
      const outName =
        prevName.replace(/\.(vsdx|vssx|vstx|vsdm|vssm|vstm|vsd|vss|vst)$/i, '') + '.vsdx';
      const result = await saveBytesWithPicker(bytes, outName, 'vsdx');
      if (result.saved) {
        if (result.fileName !== prevName) {
          store.updateDocumentMetadata({ fileName: result.fileName });
        }
        store.markDocumentSaved(false);
        const prevKey = getAutoSaveSnapshotKey(prevName);
        const nextKey = getAutoSaveSnapshotKey(result.fileName);
        await deleteAutoSaveSnapshot(prevKey);
        if (nextKey !== prevKey) {
          await deleteAutoSaveSnapshot(nextKey);
        }
        store.setStatusMessage(`Saved "${result.fileName}".`);
      } else if (result.method === 'cancelled') {
        store.setStatusMessage('Save cancelled.');
      }
    } catch (err) {
      store.setStatusMessage(`Save failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  };

  const shellTheme = resolveShellTheme({
    hasOpenVisio: hasOpenDocument,
    hasOpenWorkbook,
    activeMode,
    layoutMode,
  });

  const openBackstageSection = (section: 'info' | 'new' | 'open' | 'save' | 'export') => {
    setShowBackstage(true);
    window.dispatchEvent(new CustomEvent('openvisio:backstage-section', { detail: section }));
  };

  const sheetCommands = useMemo<CommandItem[]>(
    () => [
      {
        id: 'sheet-save',
        label: 'Save Workbook (.xlsx)',
        keywords: 'save download xlsx xls workbook file',
        shortcut: 'Ctrl+S',
        run: () => void handleQuickSave(),
      },
      {
        id: 'sheet-open',
        label: 'Open File (.xlsx / .xls / .csv)',
        keywords: 'open import excel csv tsv ods file',
        shortcut: 'Ctrl+O',
        run: () => openBackstageSection('open'),
      },
      {
        id: 'sheet-export-pdf',
        label: 'Export Workbook PDF',
        keywords: 'pdf export print workbook vector',
        run: () => {
          const wb = useSheetStore
            .getState()
            .openWorkbooks.find((w) => w.id === useSheetStore.getState().activeWorkbookId)
            ?.workbook;
          if (!wb) return;
          void (async () => {
            try {
              const bytes = await exportWorkbookToPdf(wb);
              const outName = `${(wb.metadata.fileName || 'Book1').replace(/\.[^.]+$/, '')}.pdf`;
              triggerFallbackDownload(new Uint8Array(bytes), outName, 'application/pdf');
              setStatusMessage('Exported workbook PDF.');
            } catch (err) {
              setStatusMessage(
                `PDF export failed: ${err instanceof Error ? err.message : String(err)}`,
              );
            }
          })();
        },
      },
      {
        id: 'sheet-print',
        label: 'Print Preview',
        keywords: 'print preview page setup paper margins',
        shortcut: 'Ctrl+P',
        run: () => useSheetStore.getState().setShowPrintPreview(true),
      },
      {
        id: 'sheet-find',
        label: 'Find & Replace',
        keywords: 'find search replace text cell',
        shortcut: 'Ctrl+F',
        run: () => useSheetStore.getState().setShowFindReplace(true, 'find'),
      },
      {
        id: 'sheet-autosum',
        label: 'AutoSum (SUM)',
        keywords: 'sum autosum formula total add',
        shortcut: 'Alt+=',
        run: () => useSheetStore.getState().autoSumSelection('SUM'),
      },
      {
        id: 'sheet-new-sheet',
        label: 'New Worksheet',
        keywords: 'add new sheet tab worksheet',
        run: () => useSheetStore.getState().addWorksheet(),
      },
      {
        id: 'sheet-insert-row',
        label: 'Insert Row',
        keywords: 'insert add row',
        run: () => {
          const st = useSheetStore.getState();
          st.insertRows(st.activeCell.row, 1);
        },
      },
      {
        id: 'sheet-insert-col',
        label: 'Insert Column',
        keywords: 'insert add column col',
        run: () => {
          const st = useSheetStore.getState();
          st.insertCols(st.activeCell.col, 1);
        },
      },
      {
        id: 'sheet-filter',
        label: 'Toggle AutoFilter',
        keywords: 'filter autofilter header sort',
        run: () => useSheetStore.getState().toggleAutoFilter(),
      },
      {
        id: 'sheet-sort-asc',
        label: 'Sort A → Z (Ascending)',
        keywords: 'sort ascending az order',
        run: () => useSheetStore.getState().sortSelection('asc'),
      },
      {
        id: 'sheet-sort-desc',
        label: 'Sort Z → A (Descending)',
        keywords: 'sort descending za order',
        run: () => useSheetStore.getState().sortSelection('desc'),
      },
      {
        id: 'sheet-remove-dups',
        label: 'Remove Duplicates',
        keywords: 'remove duplicate rows unique clean',
        run: () => useSheetStore.getState().removeDuplicatesInSelection(),
      },
      {
        id: 'sheet-autofit',
        label: 'AutoFit Selected Columns',
        keywords: 'autofit resize column width',
        run: () => {
          const st = useSheetStore.getState();
          const cols: number[] = [];
          for (let c = st.selection.startCol; c <= st.selection.endCol; c += 1) cols.push(c);
          st.autoFitColumns(cols);
        },
      },
      {
        id: 'sheet-recalc',
        label: 'Recalculate Workbook',
        keywords: 'recalculate refresh formulas compute',
        run: () => useSheetStore.getState().recalculateWorkbook(),
      },
      {
        id: 'sheet-precedents',
        label: 'Trace Precedents',
        keywords: 'audit precedents formula references trace',
        run: () => {
          const st = useSheetStore.getState();
          st.tracePrecedents();
          st.setSheetInspectorTab('audit');
          useWorkspaceStore.getState().setShowSheetInspectorPane(true);
        },
      },
      {
        id: 'sheet-dependents',
        label: 'Trace Dependents',
        keywords: 'audit dependents formula references trace',
        run: () => {
          const st = useSheetStore.getState();
          st.traceDependents();
          st.setSheetInspectorTab('audit');
          useWorkspaceStore.getState().setShowSheetInspectorPane(true);
        },
      },
      {
        id: 'sheet-note',
        label: 'Insert / Edit Note',
        keywords: 'note comment annotation cell',
        run: () =>
          window.dispatchEvent(new CustomEvent('openvisio:sheet-dialog', { detail: 'note' })),
      },
      {
        id: 'sheet-hyperlink',
        label: 'Insert Hyperlink',
        keywords: 'hyperlink link url cell',
        run: () =>
          window.dispatchEvent(
            new CustomEvent('openvisio:sheet-dialog', { detail: 'hyperlink' }),
          ),
      },
      {
        id: 'sheet-define-name',
        label: 'Define Name',
        keywords: 'define named range manager formula',
        run: () =>
          window.dispatchEvent(
            new CustomEvent('openvisio:sheet-dialog', { detail: 'defineName' }),
          ),
      },
      {
        id: 'sheet-google',
        label: 'Import Google Sheet',
        keywords: 'google sheet import url csv online',
        run: () =>
          window.dispatchEvent(
            new CustomEvent('openvisio:sheet-dialog', { detail: 'googleSheet' }),
          ),
      },
      {
        id: 'sheet-show-formulas',
        label: 'Toggle Show Formulas',
        keywords: 'show formulas view toggle',
        shortcut: 'Ctrl+`',
        run: () => useSheetStore.getState().toggleSheetViewOption('showFormulas'),
      },
      {
        id: 'sheet-gridlines',
        label: 'Toggle Gridlines',
        keywords: 'gridlines show hide view',
        run: () => useSheetStore.getState().toggleSheetViewOption('showGridlines'),
      },
      {
        id: 'sheet-headings',
        label: 'Toggle Headings',
        keywords: 'headings row column headers show hide view',
        run: () => useSheetStore.getState().toggleSheetViewOption('showHeadings'),
      },
      {
        id: 'sheet-formula-bar',
        label: 'Toggle Formula Bar',
        keywords: 'formula bar show hide view',
        run: () => useSheetStore.getState().toggleSheetViewOption('showFormulaBar'),
      },
      {
        id: 'sheet-inspector',
        label: 'Toggle Sheet Inspector',
        keywords: 'inspector pane format rules audit',
        run: () => useWorkspaceStore.getState().toggleSheetInspectorPane(),
      },
      {
        id: 'sheet-fit-used',
        label: 'Center & Fit Used Sheet',
        keywords: 'zoom fit center used active sheet window',
        shortcut: 'Ctrl+Shift+W',
        run: () => useSheetStore.getState().fitUsedSheetToViewport(),
      },
      {
        id: 'sheet-split-view',
        label: layoutMode === 'split' ? 'Exit Split View' : 'Split View (Visio | Sheets)',
        keywords: 'split view dual workspace visio sheets side by side',
        shortcut: 'Ctrl+Alt+S',
        run: () => toggleSplitMode(),
      },
      {
        id: 'sheet-doc-split',
        label: 'Document Split Screen',
        keywords: 'document split screen two sheets pages side by side active workbook',
        run: () => {
          enterDocumentSplit();
        },
      },
    ],
    [enterDocumentSplit, layoutMode, setStatusMessage, toggleSplitMode],
  );

  const visioCommands = useMemo<CommandItem[]>(
    () => [
      {
        id: 'save',
        label: 'Save Drawing (.vsdx)',
        keywords: 'save download vsdx file',
        shortcut: 'Ctrl+S',
        run: () => void handleQuickSave(),
      },
      {
        id: 'open',
        label: 'Open File (.vsdx / .vsd)',
        keywords: 'open import vsd vsdx vssx file',
        shortcut: 'Ctrl+O',
        run: () => openBackstageSection('open'),
      },
      {
        id: 'export-pdf',
        label: 'Export Vector PDF',
        keywords: 'pdf export print vector tiled',
        run: () => {
          void (async () => {
            const bytes = await exportDocumentToPdf(doc);
            const copy = new Uint8Array(bytes);
            const outName = fileName.replace(/\.[^.]+$/, '') + '.pdf';
            triggerFallbackDownload(copy, outName, 'application/pdf');
            setStatusMessage('Exported vector PDF.');
          })();
        },
      },
      {
        id: 'print',
        label: 'Print Preview',
        keywords: 'print preview sheet paper',
        shortcut: 'Ctrl+P',
        run: () => {
          if (isSheetActive) {
            useSheetStore.getState().setShowPrintPreview(true);
            return;
          }
          setDialogOpen('printPreview', true);
        },
      },
      {
        id: 'layers',
        label: 'Layers Manager',
        keywords: 'layer visibility print lock assign',
        run: () => setDialogOpen('layers', true),
      },
      {
        id: 'page-setup',
        label: 'Page Setup',
        keywords: 'page setup size paper orientation margin scale background',
        run: () => setDialogOpen('pageSetup', true),
      },
      {
        id: 'protection',
        label: 'Shape Protection',
        keywords: 'lock protection width height rotate move delete',
        run: () => setDialogOpen('protection', true),
      },
      {
        id: 'visual-aids',
        label: 'Snap & Glue (Visual Aids)',
        keywords: 'snap glue grid guide threshold alignment',
        run: () => setDialogOpen('visualAids', true),
      },
      {
        id: 'shapesheet',
        label: 'Toggle ShapeSheet Window',
        keywords: 'shapesheet formula cell spreadsheet developer',
        shortcut: 'Shift+F2',
        run: () => toggleViewOption('showShapeSheet'),
      },
      {
        id: 'grid',
        label: 'Toggle Grid',
        keywords: 'grid show hide view',
        run: () => toggleViewOption('showGrid'),
      },
      {
        id: 'ruler',
        label: 'Toggle Rulers',
        keywords: 'ruler inches show hide view',
        run: () => toggleViewOption('showRulers'),
      },
      {
        id: 'guides',
        label: 'Toggle Guides',
        keywords: 'guide show hide view',
        run: () => toggleViewOption('showGuides'),
      },
      {
        id: 'page-breaks',
        label: 'Toggle Page Breaks',
        keywords: 'page breaks tiling print show hide',
        run: () => toggleViewOption('showPageBreaks'),
      },
      {
        id: 'union',
        label: 'Boolean Operation: Union',
        keywords: 'union merge boolean developer shape ops',
        run: () => applyBooleanOp('union'),
      },
      {
        id: 'combine',
        label: 'Boolean Operation: Combine',
        keywords: 'combine boolean developer shape ops',
        run: () => applyBooleanOp('combine'),
      },
      {
        id: 'fragment',
        label: 'Boolean Operation: Fragment',
        keywords: 'fragment split boolean developer shape ops',
        run: () => applyBooleanOp('fragment'),
      },
      {
        id: 'intersect',
        label: 'Boolean Operation: Intersect',
        keywords: 'intersect boolean developer shape ops',
        run: () => applyBooleanOp('intersect'),
      },
      {
        id: 'subtract',
        label: 'Boolean Operation: Subtract',
        keywords: 'subtract trim boolean developer shape ops',
        run: () => applyBooleanOp('subtract'),
      },
      {
        id: 'validate',
        label: 'Validate Diagram',
        keywords: 'validate check diagnostics warning errors',
        run: () => {
          validateDiagram();
          if (!showInspectorPane) toggleViewOption('showInspectorPane');
          setActiveInspectorTab('panExplorer');
          window.dispatchEvent(new CustomEvent('openvisio:expand-explorer'));
        },
      },
      {
        id: 'relayout',
        label: 'Re-Layout Active Page',
        keywords: 'layout arrange organize auto',
        run: () => reLayoutActivePage(),
      },
      {
        id: 'fit-page',
        label: 'Fit Page to Window',
        keywords: 'zoom fit page window',
        shortcut: 'Ctrl+Shift+W',
        run: () => fitPageToViewport(),
      },
      {
        id: 'split-view',
        label: layoutMode === 'split' ? 'Exit Split View' : 'Split View (Visio | Sheets)',
        keywords: 'split view dual workspace visio sheets side by side',
        shortcut: 'Ctrl+Alt+S',
        run: () => toggleSplitMode(),
      },
      {
        id: 'doc-split',
        label: 'Document Split Screen',
        keywords: 'document split screen two pages sheets side by side active drawing',
        run: () => {
          enterDocumentSplit();
        },
      },
      {
        id: 'new-flowchart',
        label: 'New Basic Flowchart',
        keywords: 'new template flowchart',
        run: () => newDocument('flowchart'),
      },
      {
        id: 'new-network',
        label: 'New Network Diagram',
        keywords: 'new template network router firewall',
        run: () => newDocument('network'),
      },
      {
        id: 'new-floorplan',
        label: 'New Office Floor Plan',
        keywords: 'new template floor plan architecture',
        run: () => newDocument('floorplan'),
      },
    ],
    [
      applyBooleanOp,
      doc,
      enterDocumentSplit,
      fileName,
      newDocument,
      reLayoutActivePage,
      setActiveInspectorTab,
      setDialogOpen,
      setStatusMessage,
      fitPageToViewport,
      showInspectorPane,
      toggleSplitMode,
      toggleViewOption,
      validateDiagram,
      layoutMode,
    ],
  );

  const activeCommands = isSheetActive ? sheetCommands : visioCommands;

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return activeCommands.slice(0, 8);
    return activeCommands.filter(
      (c) => c.label.toLowerCase().includes(q) || c.keywords.toLowerCase().includes(q),
    );
  }, [activeCommands, query]);

  const executeCommand = (cmd: CommandItem) => {
    setDropdownOpen(false);
    setQuery('');
    setHighlightIndex(0);
    searchInputRef.current?.blur();
    cmd.run();
  };

  return (
    <header
      className={`no-print grid h-8 shrink-0 grid-cols-[minmax(0,1fr)_auto_minmax(0,1fr)] items-center gap-3 border-b border-white/25 px-2 text-white select-none ${SHELL_THEME_CLASSES.neutral.barBg}`}
    >
      {/* Left: Brand + Quick Access Toolbar */}
      <div className="flex min-w-0 items-center justify-start gap-1">
        <img
          src="/assets/icons/icon-64.png"
          alt="TDP Development Suite"
          title="TDP Development Suite"
          width={20}
          height={20}
          draggable={false}
          className="h-5 w-5 rounded-[3px] object-contain ring-1 ring-white/25"
        />
        <div className="mx-1 h-4 w-px bg-white/25" />
        <button
          type="button"
          title={
            isSheetActive
              ? activeWorkbook?.metadata.legacyUpgradeRequired
                ? 'Save & upgrade legacy .xls to .xlsx (Ctrl+S)'
                : 'Save Workbook (Ctrl+S)'
              : 'Save as .vsdx (Ctrl+S)'
          }
          disabled={isSheetActive ? !activeWorkbook : !hasOpenDocument}
          onClick={() => void handleQuickSave()}
          className="rounded p-1 hover:bg-white/15 disabled:cursor-not-allowed disabled:opacity-40"
        >
          <Save className="h-3.5 w-3.5" />
        </button>
        <button
          type="button"
          role="switch"
          aria-checked={autoSaveEnabled}
          onClick={() => setAutoSaveEnabled(!autoSaveEnabled)}
          title={`AutoSave (every ${autoSaveIntervalMinutes} min) to browser recovery storage (IndexedDB)`}
          className={`ml-0.5 flex items-center gap-1 rounded-full px-1.5 py-0.5 text-[10px] font-medium transition-colors ${
            autoSaveEnabled
              ? 'bg-white/25 text-white ring-1 ring-white/40'
              : 'bg-white/10 text-white/80 hover:bg-white/20'
          }`}
        >
          <span>AutoSave</span>
          <span
            className={`relative inline-flex h-3 w-5 items-center rounded-full transition-colors ${
              autoSaveEnabled ? 'bg-[#107C10]' : 'bg-white/30'
            }`}
          >
            <span
              className={`inline-block h-2 w-2 rounded-full bg-white shadow transition-transform ${
                autoSaveEnabled ? 'translate-x-2.5' : 'translate-x-0.5'
              }`}
            />
          </span>
          <span className="w-[15px] text-left text-[9px] font-semibold">
            {autoSaveEnabled ? 'On' : 'Off'}
          </span>
        </button>
        <button
          type="button"
          title={
            isSheetActive
              ? sheetUndoLabel
                ? `Undo: ${sheetUndoLabel} (Ctrl+Z)`
                : 'Undo (Ctrl+Z)'
              : undoLabel
                ? `Undo: ${undoLabel} (Ctrl+Z)`
                : 'Undo (Ctrl+Z)'
          }
          disabled={isSheetActive ? !sheetCanUndo : !hasOpenDocument || !canUndo}
          onClick={isSheetActive ? sheetUndo : undo}
          className="rounded p-1 hover:bg-white/15 disabled:cursor-not-allowed disabled:opacity-40"
        >
          <Undo2 className="h-3.5 w-3.5" />
        </button>
        <button
          type="button"
          title={
            isSheetActive
              ? sheetRedoLabel
                ? `Redo: ${sheetRedoLabel} (Ctrl+Y)`
                : 'Redo (Ctrl+Y)'
              : redoLabel
                ? `Redo: ${redoLabel} (Ctrl+Y)`
                : 'Redo (Ctrl+Y)'
          }
          disabled={isSheetActive ? !sheetCanRedo : !hasOpenDocument || !canRedo}
          onClick={isSheetActive ? sheetRedo : redo}
          className="rounded p-1 hover:bg-white/15 disabled:cursor-not-allowed disabled:opacity-40"
        >
          <Redo2 className="h-3.5 w-3.5" />
        </button>
        {!isSheetActive && (
          <>
            <div className="mx-0.5 h-4 w-px bg-white/25" />
            <button
              type="button"
              title="Pointer Tool (Ctrl+1)"
              disabled={!hasOpenDocument}
              onClick={() => setActiveTool('pointer')}
              className={`rounded p-1 disabled:cursor-not-allowed disabled:opacity-40 ${
                activeTool === 'pointer' && hasOpenDocument ? 'bg-white/25' : 'hover:bg-white/15'
              }`}
            >
              <MousePointer2 className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              title="Connector Tool (Ctrl+3)"
              disabled={!hasOpenDocument}
              onClick={() => setActiveTool('connector')}
              className={`rounded p-1 disabled:cursor-not-allowed disabled:opacity-40 ${
                activeTool === 'connector' && hasOpenDocument ? 'bg-white/25' : 'hover:bg-white/15'
              }`}
            >
              <GitCommitHorizontal className="h-3.5 w-3.5" />
            </button>
          </>
        )}
      </div>

      {/* Center: Document Title + Split Mode Pane Badge + Legacy badge */}
      <div className="flex min-w-0 items-center justify-center gap-2 text-[12px] font-normal tracking-wide text-white/95">
        {layoutMode === 'split' && (
          <span
            data-testid="titlebar-split-badge"
            className={`shrink-0 rounded px-1.5 py-0.5 text-[10px] font-semibold tracking-wide uppercase ${
              activePane === 'sheet' && hasOpenWorkbook
                ? 'bg-[#217346] text-white'
                : 'bg-[#2B579A] text-white'
            }`}
          >
            {splitKind === 'document'
              ? activePane === 'sheet' && hasOpenWorkbook
                ? 'Doc Split · Sheets'
                : 'Doc Split · Visio'
              : activePane === 'sheet' && hasOpenWorkbook
                ? 'Sheets'
                : 'Visio'}
          </span>
        )}
        <span className="truncate">
          {isSheetActive && activeWorkbook
            ? `${activeWorkbook.metadata.fileName} — TDP Development Suite`
            : hasOpenDocument
              ? `${fileName} — TDP Development Suite`
              : 'TDP Development Suite'}
        </span>
        {isSheetActive && activeWorkbook?.metadata.legacyUpgradeRequired && (
          <button
            type="button"
            onClick={() => openBackstageSection('save')}
            title="Legacy binary .xls file — click to upgrade and save as .xlsx"
            className="flex shrink-0 items-center gap-1 rounded bg-[#FEF3C7] px-1.5 py-0.5 text-[10px] font-semibold text-[#92400E] hover:bg-[#FDE68A]"
          >
            <AlertTriangle className="h-3 w-3" />
            LEGACY (.xls)
          </button>
        )}
        {!isSheetActive && hasOpenDocument && legacyUpgradePrompt && (
          <button
            type="button"
            onClick={() => openBackstageSection('save')}
            title="Legacy binary file — click to upgrade and save as .vsdx"
            className="flex shrink-0 items-center gap-1 rounded bg-[#FEF3C7] px-1.5 py-0.5 text-[10px] font-semibold text-[#92400E] hover:bg-[#FDE68A]"
          >
            <AlertTriangle className="h-3 w-3" />
            LEGACY (.vsd)
          </button>
        )}
      </div>

      {/* Right: Split View split-button + Download button + Office-style Quick Search */}
      <div className="flex min-w-0 shrink-0 items-center justify-end gap-2">
        <div ref={splitMenuRef} className="relative flex items-stretch">
          <button
            type="button"
            data-testid="toggle-split-view"
            aria-pressed={layoutMode === 'split'}
            onClick={toggleSplitMode}
            title={
              layoutMode === 'split'
                ? 'Return to Standard View (Ctrl+Alt+S)'
                : 'Split View: Visio | Sheets (Ctrl+Alt+S)'
            }
            className={`flex items-center gap-1 rounded-l px-2 py-0.5 text-[11px] font-medium transition-colors ${
              layoutMode === 'split'
                ? 'bg-white/25 text-white ring-1 ring-white/40'
                : 'bg-white/10 text-white/90 hover:bg-white/20'
            }`}
          >
            <Columns2 className="h-3.5 w-3.5" />
            <span className="hidden sm:inline">
              {layoutMode === 'split'
                ? splitKind === 'document'
                  ? 'Exit Doc Split'
                  : 'Exit Split'
                : 'Split View'}
            </span>
          </button>
          <button
            type="button"
            data-testid="split-view-menu-toggle"
            aria-label="Split View options"
            aria-haspopup="menu"
            aria-expanded={splitMenuOpen}
            title="Split View modes"
            onClick={() => setSplitMenuOpen((v) => !v)}
            className={`flex items-center rounded-r border-l border-white/20 px-1 py-0.5 text-white/90 transition-colors ${
              layoutMode === 'split' || splitMenuOpen
                ? 'bg-white/25 ring-1 ring-white/40'
                : 'bg-white/10 hover:bg-white/20'
            }`}
          >
            <ChevronDown className="h-3 w-3" />
          </button>

          {splitMenuOpen && (
            <div
              role="menu"
              data-testid="split-view-menu"
              className="absolute top-full right-0 z-50 mt-1 w-72 overflow-hidden rounded border border-[#C8C6C4] bg-white py-1 text-[#201F1E] shadow-xl"
            >
              <button
                type="button"
                role="menuitem"
                data-testid="menu-standard-split"
                onClick={() => {
                  setSplitMenuOpen(false);
                  enterStandardSplit();
                }}
                className={`flex w-full items-start gap-2.5 px-3 py-2 text-left text-[11px] hover:bg-[#F3F2F1] ${
                  layoutMode === 'split' && splitKind === 'workspace' ? 'bg-[#E1ECFA]/60' : ''
                }`}
              >
                <Columns2 className="mt-0.5 h-3.5 w-3.5 shrink-0 text-[#2B579A]" />
                <div className="min-w-0 flex-1">
                  <div className="flex items-center justify-between font-semibold text-[#201F1E]">
                    <span>Standard Split Screen</span>
                    <span className="text-[10px] font-normal text-[#605E5C]">Ctrl+Alt+S</span>
                  </div>
                  <div className="mt-0.5 text-[10.5px] text-[#605E5C]">
                    Drag open Visio &amp; Sheets tabs freely between left and right panes.
                  </div>
                </div>
              </button>

              <button
                type="button"
                role="menuitem"
                data-testid="menu-document-split"
                disabled={!canDocSplit}
                title={!canDocSplit ? docSplitDisabledReason : undefined}
                onClick={() => {
                  if (!canDocSplit) return;
                  setSplitMenuOpen(false);
                  enterDocumentSplit();
                }}
                className={`flex w-full items-start gap-2.5 px-3 py-2 text-left text-[11px] ${
                  !canDocSplit
                    ? 'cursor-not-allowed opacity-50'
                    : layoutMode === 'split' && splitKind === 'document'
                      ? 'bg-[#E1ECFA]/60 hover:bg-[#F3F2F1]'
                      : 'hover:bg-[#F3F2F1]'
                }`}
              >
                <LayoutPanelLeft className="mt-0.5 h-3.5 w-3.5 shrink-0 text-[#217346]" />
                <div className="min-w-0 flex-1">
                  <div className="font-semibold text-[#201F1E]">Document Split Screen</div>
                  <div className="mt-0.5 text-[10.5px] text-[#605E5C]">
                    {canDocSplit
                      ? 'View 2 separate pages or sheets from the active document side by side.'
                      : docSplitDisabledReason}
                  </div>
                </div>
              </button>

              {layoutMode === 'split' && (
                <>
                  <div className="my-1 border-t border-[#EDEBE9]" />
                  <button
                    type="button"
                    role="menuitem"
                    onClick={() => {
                      setSplitMenuOpen(false);
                      exitSplitMode();
                    }}
                    className="flex w-full items-center gap-2 px-3 py-1.5 text-left text-[11px] font-medium text-[#A4262C] hover:bg-[#FDE7E9]"
                  >
                    Exit Split View
                  </button>
                </>
              )}
            </div>
          )}
        </div>
        <DownloadLatestButton />
        <div className={`relative flex items-center ${!hasAnyOpenDoc ? 'opacity-45' : ''}`}>
        <div className="flex items-center gap-1.5 rounded bg-white/15 px-2 py-0.5 text-[11px] text-white/85 focus-within:bg-white focus-within:text-[#201F1E]">
          <Search className="h-3 w-3 shrink-0" />
          <input
            ref={searchInputRef}
            type="text"
            disabled={!hasAnyOpenDoc}
            value={query}
            onFocus={() => setDropdownOpen(true)}
            onBlur={() => setTimeout(() => setDropdownOpen(false), 150)}
            onChange={(e) => {
              setQuery(e.target.value);
              setHighlightIndex(0);
              setDropdownOpen(true);
            }}
            onKeyDown={(e) => {
              if (e.key === 'ArrowDown') {
                e.preventDefault();
                setHighlightIndex((i) => Math.min(filtered.length - 1, i + 1));
              } else if (e.key === 'ArrowUp') {
                e.preventDefault();
                setHighlightIndex((i) => Math.max(0, i - 1));
              } else if (e.key === 'Enter' && filtered[highlightIndex]) {
                e.preventDefault();
                executeCommand(filtered[highlightIndex]);
              } else if (e.key === 'Escape') {
                setDropdownOpen(false);
                setQuery('');
                searchInputRef.current?.blur();
              }
            }}
            placeholder="Tell me what you want to do"
            className="w-44 bg-transparent text-[11px] placeholder-white/75 outline-none focus:placeholder-[#605E5C]"
          />
        </div>

        {dropdownOpen && (
          <div className="absolute top-full right-0 z-50 mt-1 w-64 overflow-hidden rounded border border-[#C8C6C4] bg-white py-1 text-[#201F1E] shadow-xl">
            {filtered.length === 0 ? (
              <div className="px-3 py-2 text-[11px] text-[#605E5C]">No matching commands.</div>
            ) : (
              filtered.map((cmd, idx) => (
                <button
                  key={cmd.id}
                  type="button"
                  onMouseDown={(e) => {
                    e.preventDefault();
                    executeCommand(cmd);
                  }}
                  onMouseEnter={() => setHighlightIndex(idx)}
                  className={`flex w-full items-center justify-between px-3 py-1.5 text-left text-[11px] ${
                    idx === highlightIndex
                      ? SHELL_THEME_CLASSES[shellTheme].dropdownActive
                      : 'hover:bg-[#F3F2F1]'
                  }`}
                >
                  <span className="truncate font-medium">{cmd.label}</span>
                  {cmd.shortcut && (
                    <span className="ml-2 shrink-0 text-[10px] text-[#605E5C]">{cmd.shortcut}</span>
                  )}
                </button>
              ))
            )}
          </div>
        )}
        </div>
      </div>
    </header>
  );
}
