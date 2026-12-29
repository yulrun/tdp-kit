import { useCallback, useEffect, useRef, useState } from 'react';
import { AlertTriangle, FileSpreadsheet } from 'lucide-react';
import { cellKey, formatRangeA1 } from '@/core/sheets/cellAddress';
import { insertOrReplaceRefInFormula } from '@/core/sheets/formula/formulaEditing';
import { formatCellInput } from '@/core/sheets/workbookFactory';
import { useSheetStore } from '@/store/useSheetStore';
import type { SRangeRef } from '@/types/sheets';
import { SheetFormulaBar } from './SheetFormulaBar';
import { SheetGrid, type SheetGridScrollHandle } from './SheetGrid';
import { SheetTabs } from './SheetTabs';

export function SheetWorkspace() {
  const openWorkbooks = useSheetStore((s) => s.openWorkbooks);
  const activeWorkbookId = useSheetStore((s) => s.activeWorkbookId);
  const showFormulaBar = useSheetStore((s) => s.showFormulaBar);
  const showGridlines = useSheetStore((s) => s.showGridlines);
  const showHeadings = useSheetStore((s) => s.showHeadings);
  const zoom = useSheetStore((s) => s.zoom);
  const activeCell = useSheetStore((s) => s.activeCell);
  const selection = useSheetStore((s) => s.selection);
  const clipboard = useSheetStore((s) => s.clipboard);

  const setActiveSheet = useSheetStore((s) => s.setActiveSheet);
  const addWorksheet = useSheetStore((s) => s.addWorksheet);
  const duplicateWorksheet = useSheetStore((s) => s.duplicateWorksheet);
  const renameWorksheet = useSheetStore((s) => s.renameWorksheet);
  const deleteWorksheet = useSheetStore((s) => s.deleteWorksheet);
  const reorderWorksheet = useSheetStore((s) => s.reorderWorksheet);
  const setWorksheetTabColor = useSheetStore((s) => s.setWorksheetTabColor);
  const setSelection = useSheetStore((s) => s.setSelection);
  const setCellInput = useSheetStore((s) => s.setCellInput);
  const clearCellRange = useSheetStore((s) => s.clearCellRange);
  const fillRangeFromSource = useSheetStore((s) => s.fillRangeFromSource);
  const copySelection = useSheetStore((s) => s.copySelection);
  const pasteClipboard = useSheetStore((s) => s.pasteClipboard);
  const clearClipboard = useSheetStore((s) => s.clearClipboard);
  const setColWidth = useSheetStore((s) => s.setColWidth);
  const setRowHeight = useSheetStore((s) => s.setRowHeight);
  const autoFitColumns = useSheetStore((s) => s.autoFitColumns);
  const autoFitRows = useSheetStore((s) => s.autoFitRows);
  const undo = useSheetStore((s) => s.undo);
  const redo = useSheetStore((s) => s.redo);

  const gridHandleRef = useRef<SheetGridScrollHandle | null>(null);
  const formulaBarInputRef = useRef<HTMLInputElement | null>(null);

  const [isEditing, setIsEditing] = useState(false);
  const [editSource, setEditSource] = useState<'cell' | 'bar'>('cell');
  const [draft, setDraft] = useState('');
  const [caretPos, setCaretPos] = useState(0);
  const activeRefSpanRef = useRef<{ start: number; end: number } | null>(null);

  const session = openWorkbooks.find((s) => s.id === activeWorkbookId);
  const workbook = session?.workbook;
  const activeSheet =
    workbook?.sheets.find((ws) => ws.id === session?.activeSheetId) ?? workbook?.sheets[0];

  const currentCell = activeSheet?.cells[cellKey(activeCell.row, activeCell.col)];
  const rawCellValue = formatCellInput(currentCell);

  // Cancel editing when switching workbooks or sheets
  useEffect(() => {
    setIsEditing(false);
    setDraft('');
    setCaretPos(0);
    activeRefSpanRef.current = null;
  }, [activeWorkbookId, activeSheet?.id]);

  // Keep draft synchronized with active cell when not editing
  useEffect(() => {
    if (!isEditing) {
      setDraft(rawCellValue);
      setCaretPos(rawCellValue.length);
      activeRefSpanRef.current = null;
    }
  }, [rawCellValue, isEditing, activeCell.row, activeCell.col]);

  const startBarEdit = useCallback(
    (initialDraft?: string, initialCaret?: number) => {
      const next = initialDraft !== undefined ? initialDraft : rawCellValue;
      setEditSource('bar');
      setDraft(next);
      setCaretPos(initialCaret ?? next.length);
      setIsEditing(true);
      activeRefSpanRef.current = null;
    },
    [rawCellValue],
  );

  const startCellEdit = useCallback(
    (initialDraft?: string, initialCaret?: number) => {
      const next = initialDraft !== undefined ? initialDraft : rawCellValue;
      setEditSource('cell');
      setDraft(next);
      setCaretPos(initialCaret ?? next.length);
      setIsEditing(true);
      activeRefSpanRef.current = null;
    },
    [rawCellValue],
  );

  const handleDraftChange = useCallback((nextDraft: string, nextCaret: number) => {
    setDraft(nextDraft);
    setCaretPos(nextCaret);
    activeRefSpanRef.current = null;
  }, []);

  const commitEdit = useCallback(
    (moveDir: 'down' | 'right' | 'up' | 'left' | 'none' = 'none') => {
      if (!activeSheet || !isEditing) return;
      setCellInput(activeCell.row, activeCell.col, draft, activeSheet.id);
      setIsEditing(false);
      activeRefSpanRef.current = null;

      if (moveDir !== 'none') {
        const dR = moveDir === 'down' ? 1 : moveDir === 'up' ? -1 : 0;
        const dC = moveDir === 'right' ? 1 : moveDir === 'left' ? -1 : 0;
        const nextRow = Math.max(0, activeCell.row + dR);
        const nextCol = Math.max(0, activeCell.col + dC);
        setSelection({ row: nextRow, col: nextCol });
        gridHandleRef.current?.scrollToCell(nextRow, nextCol);
      }
      gridHandleRef.current?.focusGrid();
    },
    [activeSheet, isEditing, setCellInput, activeCell.row, activeCell.col, draft, setSelection],
  );

  const cancelEdit = useCallback(() => {
    setIsEditing(false);
    setDraft(rawCellValue);
    setCaretPos(rawCellValue.length);
    activeRefSpanRef.current = null;
    gridHandleRef.current?.focusGrid();
  }, [rawCellValue]);

  const handleInsertOrReplaceFormulaRef = useCallback(
    (range: SRangeRef, isExtendingDrag: boolean) => {
      const refText = formatRangeA1(range);
      const replaceSpan = isExtendingDrag ? activeRefSpanRef.current ?? undefined : undefined;
      const result = insertOrReplaceRefInFormula(draft, caretPos, refText, replaceSpan);
      setDraft(result.text);
      setCaretPos(result.caretPos);
      activeRefSpanRef.current = result.span;
    },
    [draft, caretPos],
  );

  const handleFinalizeFormulaRefDrag = useCallback(() => {
    activeRefSpanRef.current = null;
    if (editSource === 'bar') {
      requestAnimationFrame(() => {
        const el = formulaBarInputRef.current;
        if (el) {
          el.focus();
          el.setSelectionRange(caretPos, caretPos);
        }
      });
    }
  }, [editSource, caretPos]);

  const handleNavigateRange = useCallback(
    (range: SRangeRef) => {
      setSelection({ row: range.startRow, col: range.startCol }, range);
      gridHandleRef.current?.scrollToCell(range.startRow, range.startCol);
      gridHandleRef.current?.focusGrid();
    },
    [setSelection],
  );

  if (!session || !workbook || !activeSheet) return null;

  return (
    <div className="flex flex-1 flex-col overflow-hidden bg-white">
      {/* Formula Bar */}
      {showFormulaBar && (
        <SheetFormulaBar
          activeCell={activeCell}
          selection={selection}
          activeSheetName={activeSheet.name}
          namedRanges={workbook.namedRanges}
          rawCellValue={rawCellValue}
          isEditing={isEditing}
          editSource={editSource}
          draft={draft}
          caretPos={caretPos}
          onStartBarEdit={startBarEdit}
          onDraftChange={handleDraftChange}
          onCaretChange={setCaretPos}
          onCommitEdit={commitEdit}
          onCancelEdit={cancelEdit}
          onNavigateRange={handleNavigateRange}
          inputRefExternal={formulaBarInputRef}
        />
      )}

      {/* Workbook Info Strip */}
      <div className="flex shrink-0 items-center justify-between gap-2 border-b border-[#C6E1CF] bg-[#F2F9F4] px-3 py-1 text-[11px] text-[#185A36]">
        <div className="flex min-w-0 items-center gap-2">
          <FileSpreadsheet className="h-3.5 w-3.5 shrink-0 text-[#217346]" />
          <span className="truncate font-semibold">{workbook.metadata.fileName}</span>
          <span className="rounded bg-[#217346]/10 px-1.5 py-0.5 text-[10px] font-semibold uppercase">
            {workbook.metadata.sourceFormat}
          </span>
          {workbook.metadata.hasMacros && (
            <span className="rounded bg-[#FEF3C7] px-1.5 py-0.5 text-[10px] font-semibold text-[#92400E]">
              Macros preserved (no VBA exec)
            </span>
          )}
          {workbook.metadata.legacyUpgradeRequired && (
            <span className="inline-flex items-center gap-1 rounded bg-[#FEF3C7] px-1.5 py-0.5 text-[10px] font-semibold text-[#92400E]">
              <AlertTriangle className="h-3 w-3" />
              Legacy .xls — Save upgrades to .xlsx
            </span>
          )}
        </div>
        <div className="flex shrink-0 items-center gap-2 text-[10.5px] text-[#217346]/90">
          <span>
            {session.formulaCount} formula{session.formulaCount === 1 ? '' : 's'}
          </span>
          {session.circularRefs.length > 0 && (
            <span className="inline-flex items-center gap-1 rounded bg-[#FDE7E9] px-1.5 py-0.5 text-[10px] font-semibold text-[#A4262C]">
              <AlertTriangle className="h-3 w-3" />
              Circular ref: {session.circularRefs.slice(0, 3).join(', ')}
              {session.circularRefs.length > 3
                ? ` (+${session.circularRefs.length - 3})`
                : ''}
            </span>
          )}
        </div>
      </div>

      {/* Virtualized Spreadsheet Grid */}
      <SheetGrid
        workbookId={session.id}
        workbook={workbook}
        worksheet={activeSheet}
        activeCell={activeCell}
        selection={selection}
        clipboard={clipboard}
        showGridlines={showGridlines}
        showHeadings={showHeadings}
        zoom={zoom}
        isEditing={isEditing}
        editSource={editSource}
        draft={draft}
        caretPos={caretPos}
        onSelect={(active, range) => setSelection(active, range)}
        onStartCellEdit={startCellEdit}
        onDraftChange={handleDraftChange}
        onCaretChange={setCaretPos}
        onCommitEdit={commitEdit}
        onCancelEdit={cancelEdit}
        onInsertOrReplaceFormulaRef={handleInsertOrReplaceFormulaRef}
        onFinalizeFormulaRefDrag={handleFinalizeFormulaRefDrag}
        onClearRange={(range) => clearCellRange(range, activeSheet.id)}
        onFillRange={(src, target) => fillRangeFromSource(src, target, activeSheet.id)}
        onCopy={copySelection}
        onPaste={pasteClipboard}
        onClearClipboard={clearClipboard}
        onSetColWidth={(cols, widthUnits) => setColWidth(cols, widthUnits, activeSheet.id)}
        onSetRowHeight={(rows, heightPt) => setRowHeight(rows, heightPt, activeSheet.id)}
        onAutoFitColumns={(cols) => autoFitColumns(cols, activeSheet.id)}
        onAutoFitRows={(rows) => autoFitRows(rows, activeSheet.id)}
        onUndo={undo}
        onRedo={redo}
        scrollHandleRef={gridHandleRef}
      />

      {/* Bottom Worksheet Tabs */}
      <SheetTabs
        sheets={workbook.sheets}
        activeSheetId={activeSheet.id}
        onSelectSheet={setActiveSheet}
        onAddSheet={() => addWorksheet()}
        onRenameSheet={renameWorksheet}
        onDuplicateSheet={duplicateWorksheet}
        onDeleteSheet={deleteWorksheet}
        onReorderSheet={reorderWorksheet}
        onSetTabColor={setWorksheetTabColor}
      />
    </div>
  );
}
