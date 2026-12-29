import { useState } from 'react';
import { FileSpreadsheet, Plus, X } from 'lucide-react';
import { useSheetStore } from '@/store/useSheetStore';

const PREVIEW_COLS = Array.from({ length: 16 }, (_, i) => String.fromCharCode(65 + i));
const PREVIEW_ROWS = Array.from({ length: 30 }, (_, i) => i + 1);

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

  const [editingSheetId, setEditingSheetId] = useState<string | null>(null);
  const [editingName, setEditingName] = useState('');

  const session = openWorkbooks.find((s) => s.id === activeWorkbookId);
  if (!session) return null;

  const { workbook } = session;
  const activeSheet =
    workbook.sheets.find((ws) => ws.id === session.activeSheetId) ?? workbook.sheets[0];
  const colWidthPx = Math.round(92 * zoom);
  const rowHeightPx = Math.round(22 * zoom);
  const headerWidthPx = Math.round(42 * zoom);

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
          <div className="flex h-[20px] w-[72px] shrink-0 items-center justify-center rounded-[2px] border border-[#C8C6C4] bg-white font-mono text-[11px] font-medium text-[#201F1E]">
            A1
          </div>
          <div className="h-4 w-px bg-[#D2D0CE]" />
          <div className="flex h-[20px] w-[24px] shrink-0 items-center justify-center font-serif text-[13px] font-semibold italic text-[#217346]">
            fx
          </div>
          <input
            type="text"
            readOnly
            value=""
            aria-label="Formula bar"
            placeholder="Formula editing and live cell evaluation arrive in Stages 3–4 (MT3–MT4)"
            className="h-[20px] flex-1 rounded-[2px] border border-[#C8C6C4] bg-white px-2 text-[11px] text-[#323130] placeholder-[#8A8886] outline-none"
          />
        </div>
      )}

      {/* Stage 1 Shell Info Strip */}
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
        </div>
        <span className="shrink-0 text-[10.5px] text-[#217346]/90">
          Stage 1 shell active — full parsing &amp; formula engine next (MT2–MT4)
        </span>
      </div>

      {/* Spreadsheet Grid Preview */}
      <div className="flex-1 overflow-auto bg-white">
        <table className="border-collapse select-none" style={{ tableLayout: 'fixed' }}>
          {showHeadings && (
            <thead>
              <tr>
                <th
                  className="sticky top-0 left-0 z-20 border-r border-b border-[#C8C6C4] bg-[#F3F2F1]"
                  style={{ width: headerWidthPx, height: rowHeightPx }}
                />
                {PREVIEW_COLS.map((col) => (
                  <th
                    key={col}
                    className="sticky top-0 z-10 border-r border-b border-[#C8C6C4] bg-[#F3F2F1] text-center text-[11px] font-medium text-[#323130]"
                    style={{ width: colWidthPx, height: rowHeightPx }}
                  >
                    {col}
                  </th>
                ))}
              </tr>
            </thead>
          )}
          <tbody>
            {PREVIEW_ROWS.map((rowNum) => (
              <tr key={rowNum}>
                {showHeadings && (
                  <th
                    className="sticky left-0 z-10 border-r border-b border-[#C8C6C4] bg-[#F3F2F1] text-center text-[11px] font-medium text-[#323130] tabular-nums"
                    style={{ width: headerWidthPx, height: rowHeightPx }}
                  >
                    {rowNum}
                  </th>
                )}
                {PREVIEW_COLS.map((col, colIdx) => {
                  const isActiveCell = rowNum === 1 && colIdx === 0;
                  return (
                    <td
                      key={`${col}${rowNum}`}
                      className={`${
                        showGridlines ? 'border-r border-b border-[#E1DFDD]' : ''
                      } ${
                        isActiveCell ? 'outline-2 -outline-offset-2 outline-[#217346]' : ''
                      } px-1.5 text-[11px] text-[#323130]`}
                      style={{ width: colWidthPx, height: rowHeightPx }}
                    />
                  );
                })}
              </tr>
            ))}
          </tbody>
        </table>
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
            const isActive = ws.id === activeSheet?.id;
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
