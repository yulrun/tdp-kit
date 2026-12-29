import { useEffect, useMemo, useState, type CSSProperties } from 'react';
import { AlertTriangle, FileSpreadsheet, Plus, X } from 'lucide-react';
import { cellKey, colToLetter, formatA1 } from '@/core/sheets/cellAddress';
import { formatCellValueWithStyle } from '@/core/sheets/numberFormat';
import {
  DEFAULT_CELL_STYLE,
  formatCellInput,
  getWorksheetUsedBounds,
} from '@/core/sheets/workbookFactory';
import { useSheetStore } from '@/store/useSheetStore';
import type { SBorderStyle, SCellBorderSide, SCellStyle, SMergedRange } from '@/types/sheets';

const MIN_VIEW_ROWS = 30;
const MIN_VIEW_COLS = 16;
const MAX_PREVIEW_ROWS = 200;
const MAX_PREVIEW_COLS = 52;

function mapBorderCss(side?: SCellBorderSide): string | undefined {
  if (!side) return undefined;
  const color = side.color ?? '#000000';
  const styleWidths: Record<SBorderStyle, string> = {
    thin: `1px solid ${color}`,
    medium: `2px solid ${color}`,
    thick: `3px solid ${color}`,
    dashed: `1px dashed ${color}`,
    dotted: `1px dotted ${color}`,
    double: `3px double ${color}`,
  };
  return styleWidths[side.style];
}

function buildCellStyleCss(style: SCellStyle | undefined, zoom: number): CSSProperties {
  if (!style) return {};
  const css: CSSProperties = {};
  if (style.font?.bold) css.fontWeight = 700;
  if (style.font?.italic) css.fontStyle = 'italic';
  const decorations: string[] = [];
  if (style.font?.underline) decorations.push('underline');
  if (style.font?.strike) decorations.push('line-through');
  if (decorations.length > 0) css.textDecoration = decorations.join(' ');
  if (style.font?.color) css.color = style.font.color;
  if (style.font?.family) css.fontFamily = style.font.family;
  if (style.font?.size) css.fontSize = `${Math.round(style.font.size * 1.15 * zoom)}px`;

  if (style.fill?.pattern !== 'none' && style.fill?.color) {
    css.backgroundColor = style.fill.color;
  }

  if (style.alignment?.horizontal) {
    css.textAlign = style.alignment.horizontal;
  }
  if (style.alignment?.vertical) {
    css.verticalAlign = style.alignment.vertical;
  }
  if (style.alignment?.wrapText) {
    css.whiteSpace = 'pre-wrap';
  }

  const bt = mapBorderCss(style.borders?.top);
  const br = mapBorderCss(style.borders?.right);
  const bb = mapBorderCss(style.borders?.bottom);
  const bl = mapBorderCss(style.borders?.left);
  if (bt) css.borderTop = bt;
  if (br) css.borderRight = br;
  if (bb) css.borderBottom = bb;
  if (bl) css.borderLeft = bl;

  return css;
}

export function SheetWorkspace() {
  const openWorkbooks = useSheetStore((s) => s.openWorkbooks);
  const activeWorkbookId = useSheetStore((s) => s.activeWorkbookId);
  const showFormulaBar = useSheetStore((s) => s.showFormulaBar);
  const showGridlines = useSheetStore((s) => s.showGridlines);
  const showHeadings = useSheetStore((s) => s.showHeadings);
  const zoom = useSheetStore((s) => s.zoom);
  const setActiveSheet = useSheetStore((s) => s.setActiveSheet);
  const addWorksheet = useSheetStore((s) => s.addWorksheet);
  const renameWorksheet = useSheetStore((s) => s.renameWorksheet);
  const deleteWorksheet = useSheetStore((s) => s.deleteWorksheet);
  const setCellInput = useSheetStore((s) => s.setCellInput);

  const [editingSheetId, setEditingSheetId] = useState<string | null>(null);
  const [editingName, setEditingName] = useState('');
  const [selectedCell, setSelectedCell] = useState<{ row: number; col: number }>({
    row: 0,
    col: 0,
  });
  const [formulaDraft, setFormulaDraft] = useState('');
  const [isFormulaFocused, setIsFormulaFocused] = useState(false);

  const session = openWorkbooks.find((s) => s.id === activeWorkbookId);
  const workbook = session?.workbook;
  const activeSheet =
    workbook?.sheets.find((ws) => ws.id === session?.activeSheetId) ?? workbook?.sheets[0];

  // Reset selection when switching workbooks or sheets.
  useEffect(() => {
    setSelectedCell({ row: 0, col: 0 });
    setIsFormulaFocused(false);
  }, [activeWorkbookId, activeSheet?.id]);

  const currentCell = activeSheet?.cells[cellKey(selectedCell.row, selectedCell.col)];
  const currentCellRaw = formatCellInput(currentCell);

  useEffect(() => {
    if (!isFormulaFocused) {
      setFormulaDraft(currentCellRaw);
    }
  }, [currentCellRaw, isFormulaFocused, selectedCell.row, selectedCell.col, activeSheet?.id]);

  const mergeMaps = useMemo(() => {
    const origins = new Map<string, SMergedRange>();
    const covered = new Set<string>();
    if (!activeSheet) return { origins, covered };
    for (const m of activeSheet.merges) {
      origins.set(cellKey(m.startRow, m.startCol), m);
      for (let r = m.startRow; r <= m.endRow; r += 1) {
        for (let c = m.startCol; c <= m.endCol; c += 1) {
          if (r === m.startRow && c === m.startCol) continue;
          covered.add(cellKey(r, c));
        }
      }
    }
    return { origins, covered };
  }, [activeSheet]);

  if (!session || !workbook || !activeSheet) return null;

  const bounds = getWorksheetUsedBounds(activeSheet);
  const hasUsed = bounds.maxRow >= 0 && bounds.maxCol >= 0;
  const rawViewRows = Math.max(MIN_VIEW_ROWS, hasUsed ? bounds.maxRow + 5 : 0);
  const rawViewCols = Math.max(MIN_VIEW_COLS, hasUsed ? bounds.maxCol + 3 : 0);
  const viewRows = Math.min(MAX_PREVIEW_ROWS, rawViewRows);
  const viewCols = Math.min(MAX_PREVIEW_COLS, rawViewCols);
  const isTruncatedRows = hasUsed && bounds.maxRow + 1 > MAX_PREVIEW_ROWS;
  const isTruncatedCols = hasUsed && bounds.maxCol + 1 > MAX_PREVIEW_COLS;

  const defaultColW = Math.round((activeSheet.defaultColWidth ?? 11.5) * 7.5 * zoom);
  const defaultRowH = Math.round((activeSheet.defaultRowHeight ?? 16.5) * 1.333 * zoom);
  const headerWidthPx = Math.round(44 * zoom);

  const getColWidthPx = (col: number) => {
    const meta = activeSheet.colMeta[col];
    if (meta?.hidden) return 0;
    if (meta?.width !== undefined) {
      return Math.max(24, Math.round(meta.width * 7.5 * zoom));
    }
    return Math.max(36, defaultColW);
  };

  const getRowHeightPx = (row: number) => {
    const meta = activeSheet.rowMeta[row];
    if (meta?.hidden) return 0;
    if (meta?.height !== undefined) {
      return Math.max(14, Math.round(meta.height * 1.333 * zoom));
    }
    return Math.max(18, defaultRowH);
  };

  const commitFormula = () => {
    setCellInput(selectedCell.row, selectedCell.col, formulaDraft, activeSheet.id);
    setIsFormulaFocused(false);
  };

  const commitRename = () => {
    if (editingSheetId && editingName.trim()) {
      renameWorksheet(editingSheetId, editingName.trim());
    }
    setEditingSheetId(null);
    setEditingName('');
  };

  return (
    <div className="flex flex-1 flex-col overflow-hidden bg-white">
      {/* Formula Bar */}
      {showFormulaBar && (
        <div className="flex h-[28px] shrink-0 items-center gap-1.5 border-b border-[#D2D0CE] bg-[#FAF9F8] px-2 text-[11px]">
          <div
            data-testid="sheet-name-box"
            className="flex h-[20px] w-[72px] shrink-0 items-center justify-center rounded-[2px] border border-[#C8C6C4] bg-white font-mono text-[11px] font-medium text-[#201F1E]"
          >
            {formatA1(selectedCell.row, selectedCell.col)}
          </div>
          <div className="h-4 w-px bg-[#D2D0CE]" />
          <div className="flex h-[20px] w-[24px] shrink-0 items-center justify-center font-serif text-[13px] font-semibold italic text-[#217346]">
            fx
          </div>
          <input
            type="text"
            aria-label="Formula bar"
            value={isFormulaFocused ? formulaDraft : currentCellRaw}
            onFocus={() => {
              setFormulaDraft(currentCellRaw);
              setIsFormulaFocused(true);
            }}
            onChange={(e) => setFormulaDraft(e.target.value)}
            onBlur={() => {
              if (isFormulaFocused) {
                commitFormula();
              }
            }}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                e.preventDefault();
                commitFormula();
                (e.currentTarget as HTMLInputElement).blur();
              } else if (e.key === 'Escape') {
                e.preventDefault();
                setFormulaDraft(currentCellRaw);
                setIsFormulaFocused(false);
                (e.currentTarget as HTMLInputElement).blur();
              }
            }}
            placeholder="Enter value or formula (e.g. =SUM(A1:A10))"
            className="h-[20px] flex-1 rounded-[2px] border border-[#C8C6C4] bg-white px-2 text-[11px] text-[#323130] placeholder-[#8A8886] outline-none focus:border-[#217346]"
          />
        </div>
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

      {/* Spreadsheet Grid */}
      <div className="flex-1 overflow-auto bg-white">
        <table className="border-collapse select-none" style={{ tableLayout: 'fixed' }}>
          {showHeadings && (
            <thead>
              <tr>
                <th
                  className="sticky top-0 left-0 z-20 border-r border-b border-[#C8C6C4] bg-[#F3F2F1]"
                  style={{ width: headerWidthPx, height: Math.max(18, defaultRowH) }}
                />
                {Array.from({ length: viewCols }, (_, colIdx) => {
                  const colW = getColWidthPx(colIdx);
                  if (colW === 0) return null;
                  const isColSelected = selectedCell.col === colIdx;
                  return (
                    <th
                      key={colIdx}
                      className={`sticky top-0 z-10 border-r border-b border-[#C8C6C4] text-center text-[11px] font-medium ${
                        isColSelected
                          ? 'bg-[#D7ECE0] font-semibold text-[#185A36]'
                          : 'bg-[#F3F2F1] text-[#323130]'
                      }`}
                      style={{ width: colW, minWidth: colW, height: Math.max(18, defaultRowH) }}
                    >
                      {colToLetter(colIdx)}
                    </th>
                  );
                })}
              </tr>
            </thead>
          )}
          <tbody>
            {Array.from({ length: viewRows }, (_, rowIdx) => {
              const rowH = getRowHeightPx(rowIdx);
              if (rowH === 0) return null;
              const isRowSelected = selectedCell.row === rowIdx;
              return (
                <tr key={rowIdx} style={{ height: rowH }}>
                  {showHeadings && (
                    <th
                      className={`sticky left-0 z-10 border-r border-b border-[#C8C6C4] text-center text-[11px] font-medium tabular-nums ${
                        isRowSelected
                          ? 'bg-[#D7ECE0] font-semibold text-[#185A36]'
                          : 'bg-[#F3F2F1] text-[#323130]'
                      }`}
                      style={{ width: headerWidthPx, height: rowH }}
                    >
                      {rowIdx + 1}
                    </th>
                  )}
                  {Array.from({ length: viewCols }, (_, colIdx) => {
                    const colW = getColWidthPx(colIdx);
                    if (colW === 0) return null;
                    const key = cellKey(rowIdx, colIdx);
                    if (mergeMaps.covered.has(key)) return null;

                    const merge = mergeMaps.origins.get(key);
                    const colSpan = merge ? merge.endCol - merge.startCol + 1 : undefined;
                    const rowSpan = merge ? merge.endRow - merge.startRow + 1 : undefined;

                    const cell = activeSheet.cells[key];
                    const style = cell?.styleId
                      ? workbook.styles[cell.styleId] ?? DEFAULT_CELL_STYLE
                      : undefined;
                    const formatted = formatCellValueWithStyle(cell, workbook.styles, {
                      date1904: workbook.date1904,
                    });
                    const display = formatted.text;
                    const isActiveCell =
                      selectedCell.row === rowIdx && selectedCell.col === colIdx;
                    const inlineStyle = buildCellStyleCss(style, zoom);

                    // Auto alignment when alignment isn't explicitly set
                    if (!inlineStyle.textAlign) {
                      if (cell?.type === 'number') {
                        inlineStyle.textAlign = 'right';
                      } else if (cell?.type === 'boolean' || cell?.type === 'error') {
                        inlineStyle.textAlign = 'center';
                      }
                    }

                    // Conditional number format color overrides font color (Excel behavior)
                    if (formatted.color) {
                      inlineStyle.color = formatted.color;
                    }
                    if (cell?.type === 'error') {
                      inlineStyle.color = '#A4262C';
                    }

                    const tooltip = cell?.formula
                      ? `${formatA1(rowIdx, colIdx)}: =${cell.formula}`
                      : cell?.spilledFrom
                        ? `${formatA1(rowIdx, colIdx)} (spilled from ${cell.spilledFrom})`
                        : cell?.comment;

                    return (
                      <td
                        key={key}
                        colSpan={colSpan}
                        rowSpan={rowSpan}
                        onClick={() => setSelectedCell({ row: rowIdx, col: colIdx })}
                        className={`overflow-hidden text-ellipsis whitespace-nowrap px-1.5 text-[11px] text-[#323130] ${
                          showGridlines ? 'border-r border-b border-[#E1DFDD]' : ''
                        } ${
                          isActiveCell ? 'outline-2 -outline-offset-2 outline-[#217346]' : ''
                        } ${cell?.spilledFrom ? 'bg-[#F8FCFA]' : ''}`}
                        style={{
                          width: colW,
                          maxWidth: colSpan ? undefined : colW,
                          height: rowSpan ? undefined : rowH,
                          ...inlineStyle,
                        }}
                        title={tooltip}
                      >
                        {display}
                      </td>
                    );
                  })}
                </tr>
              );
            })}
          </tbody>
        </table>

        {(isTruncatedRows || isTruncatedCols) && (
          <div className="border-t border-[#E1DFDD] bg-[#FAF9F8] px-3 py-1.5 text-[11px] text-[#605E5C]">
            Preview capped at {MAX_PREVIEW_ROWS} rows × {MAX_PREVIEW_COLS} columns (sheet has{' '}
            {bounds.maxRow + 1} rows × {bounds.maxCol + 1} columns). All cells remain preserved in
            memory and on save. Virtualized scrolling arrives in MT4.
          </div>
        )}
      </div>

      {/* Bottom Worksheet Tabs */}
      <div className="no-print flex h-[28px] shrink-0 items-center gap-1 border-t border-[#D2D0CE] bg-[#F3F2F1] px-2 select-none">
        <button
          type="button"
          title="Add worksheet"
          aria-label="Add worksheet"
          onClick={() => addWorksheet()}
          className="mr-1 flex h-5 w-5 shrink-0 items-center justify-center rounded-full border border-[#C8C6C4] bg-white text-[#217346] transition-colors hover:border-[#217346] hover:bg-[#E7F2EB]"
        >
          <Plus className="h-3 w-3" />
        </button>

        <div className="flex min-w-0 flex-1 items-end gap-0.5 overflow-x-auto overflow-y-hidden">
          {workbook.sheets.map((ws) => {
            const isActive = ws.id === activeSheet.id;
            const isEditing = editingSheetId === ws.id;

            return (
              <div
                key={ws.id}
                onClick={() => setActiveSheet(ws.id)}
                onDoubleClick={() => {
                  setEditingSheetId(ws.id);
                  setEditingName(ws.name);
                }}
                className={`group flex h-[24px] shrink-0 cursor-pointer items-center gap-1.5 rounded-b-[2px] border-x border-b px-2.5 text-[11px] transition-colors ${
                  isActive
                    ? 'border-[#C8C6C4] border-b-2 border-b-[#217346] bg-white font-semibold text-[#185A36]'
                    : 'border-transparent bg-[#E8E6E4] text-[#323130] hover:bg-[#DFDDDB]'
                }`}
              >
                {ws.tabColor && (
                  <span
                    className="h-2 w-2 shrink-0 rounded-full"
                    style={{ backgroundColor: ws.tabColor }}
                  />
                )}
                {isEditing ? (
                  <input
                    autoFocus
                    type="text"
                    value={editingName}
                    onClick={(e) => e.stopPropagation()}
                    onChange={(e) => setEditingName(e.target.value)}
                    onBlur={commitRename}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') commitRename();
                      if (e.key === 'Escape') {
                        setEditingSheetId(null);
                        setEditingName('');
                      }
                    }}
                    className="h-[18px] w-20 rounded border border-[#217346] bg-white px-1 text-[11px] font-normal text-[#201F1E] outline-none"
                  />
                ) : (
                  <span className="max-w-[140px] truncate">{ws.name}</span>
                )}

                {workbook.sheets.length > 1 && !isEditing && (
                  <button
                    type="button"
                    title={`Delete ${ws.name}`}
                    aria-label={`Delete ${ws.name}`}
                    onClick={(e) => {
                      e.stopPropagation();
                      deleteWorksheet(ws.id);
                    }}
                    className="flex h-3.5 w-3.5 items-center justify-center rounded-sm text-[#605E5C] opacity-0 transition-opacity hover:bg-[#FDE7E9] hover:text-[#A4262C] group-hover:opacity-100"
                  >
                    <X className="h-2.5 w-2.5" />
                  </button>
                )}
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
}
