import { AlertTriangle, ChevronsRight, FileSpreadsheet, Plus } from 'lucide-react';
import { getWorksheetUsedBounds } from '@/core/sheets/workbookFactory';
import { useSheetStore } from '@/store/useSheetStore';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';

export function SheetInspectorDock() {
  const openWorkbooks = useSheetStore((s) => s.openWorkbooks);
  const activeWorkbookId = useSheetStore((s) => s.activeWorkbookId);
  const showFormulaBar = useSheetStore((s) => s.showFormulaBar);
  const showGridlines = useSheetStore((s) => s.showGridlines);
  const showHeadings = useSheetStore((s) => s.showHeadings);
  const toggleSheetViewOption = useSheetStore((s) => s.toggleSheetViewOption);
  const setActiveSheet = useSheetStore((s) => s.setActiveSheet);
  const addWorksheet = useSheetStore((s) => s.addWorksheet);
  const toggleSheetInspectorPane = useWorkspaceStore((s) => s.toggleSheetInspectorPane);

  const session = openWorkbooks.find((s) => s.id === activeWorkbookId);
  const workbook = session?.workbook;
  const activeSheet =
    workbook?.sheets.find((ws) => ws.id === session?.activeSheetId) ?? workbook?.sheets[0];
  const activeBounds = activeSheet ? getWorksheetUsedBounds(activeSheet) : null;
  const hasUsed = Boolean(activeBounds && activeBounds.maxRow >= 0 && activeBounds.maxCol >= 0);
  const activeCellCount = activeBounds?.cellCount ?? 0;
  const preservedCount = workbook?.preservedParts?.length ?? 0;

  return (
    <aside className="no-print flex w-72 shrink-0 flex-col border-l border-[#D2D0CE] bg-[#FAF9F8] select-none">
      {/* Header */}
      <div className="flex h-[30px] items-center justify-between border-b border-[#D2D0CE] bg-[#F3F2F1] px-2">
        <div className="flex items-center gap-1.5 text-[11px] font-semibold text-[#185A36]">
          <FileSpreadsheet className="h-3.5 w-3.5 text-[#217346]" />
          <span>Workbook Details</span>
        </div>
        <button
          type="button"
          title="Collapse Sheet Inspector"
          aria-label="Collapse Sheet Inspector"
          onClick={toggleSheetInspectorPane}
          className="flex h-5 w-5 items-center justify-center rounded-[2px] border border-[#C8C6C4] bg-white text-[#605E5C] transition-colors hover:border-[#217346] hover:bg-[#E7F2EB] hover:text-[#185A36]"
        >
          <ChevronsRight className="h-3.5 w-3.5" />
        </button>
      </div>

      {/* Body */}
      <div className="flex-1 space-y-3 overflow-y-auto p-3 text-[11px] text-[#323130]">
        {workbook && activeSheet ? (
          <>
            <div className="rounded border border-[#D2D0CE] bg-white p-2.5">
              <div className="mb-1.5 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                File Info
              </div>
              <dl className="space-y-1">
                <div className="flex justify-between gap-2">
                  <dt className="text-[#605E5C]">Name</dt>
                  <dd className="truncate font-medium text-[#201F1E]">
                    {workbook.metadata.fileName}
                  </dd>
                </div>
                <div className="flex justify-between gap-2">
                  <dt className="text-[#605E5C]">Format</dt>
                  <dd className="font-mono uppercase text-[#185A36]">
                    {workbook.metadata.sourceFormat}
                  </dd>
                </div>
                {typeof workbook.metadata.byteSize === 'number' && (
                  <div className="flex justify-between gap-2">
                    <dt className="text-[#605E5C]">Size</dt>
                    <dd className="tabular-nums">
                      {Math.max(1, Math.round(workbook.metadata.byteSize / 1024))} KB
                    </dd>
                  </div>
                )}
                <div className="flex justify-between gap-2">
                  <dt className="text-[#605E5C]">Populated cells</dt>
                  <dd className="tabular-nums">{activeCellCount}</dd>
                </div>
                {hasUsed && activeBounds && (
                  <div className="flex justify-between gap-2">
                    <dt className="text-[#605E5C]">Used range</dt>
                    <dd className="tabular-nums">
                      {activeBounds.maxRow + 1}×{activeBounds.maxCol + 1}
                    </dd>
                  </div>
                )}
                <div className="flex justify-between gap-2">
                  <dt className="text-[#605E5C]">Merged ranges</dt>
                  <dd className="tabular-nums">{activeSheet.merges.length}</dd>
                </div>
                <div className="flex justify-between gap-2">
                  <dt className="text-[#605E5C]">Named ranges</dt>
                  <dd className="tabular-nums">{workbook.namedRanges.length}</dd>
                </div>
                <div className="flex justify-between gap-2">
                  <dt className="text-[#605E5C]">Formulas</dt>
                  <dd className="tabular-nums">{session?.formulaCount ?? 0}</dd>
                </div>
                {preservedCount > 0 && (
                  <div className="flex justify-between gap-2">
                    <dt className="text-[#605E5C]">Preserved parts</dt>
                    <dd className="tabular-nums">{preservedCount}</dd>
                  </div>
                )}
              </dl>
              {workbook.metadata.hasMacros && (
                <p className="mt-2 rounded border border-[#D97706]/40 bg-[#FEF3C7] px-2 py-1 text-[10px] text-[#92400E]">
                  Macro-enabled workbook (.xlsm): VBA execution is disabled; opaque{' '}
                  <span className="font-mono">vbaProject.bin</span> is preserved byte-for-byte on
                  .xlsm save.
                </p>
              )}
              {workbook.metadata.legacyUpgradeRequired && (
                <p className="mt-2 flex items-start gap-1.5 rounded border border-[#D97706]/40 bg-[#FEF3C7] px-2 py-1 text-[10px] text-[#92400E]">
                  <AlertTriangle className="mt-0.5 h-3 w-3 shrink-0" />
                  <span>
                    Legacy binary <span className="font-mono">.xls</span> loaded. Save upgrades
                    non-destructively to <span className="font-mono">.xlsx</span>.
                  </span>
                </p>
              )}
            </div>

            <div className="rounded border border-[#D2D0CE] bg-white p-2.5">
              <div className="mb-1.5 flex items-center justify-between">
                <span className="text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                  Worksheets ({workbook.sheets.length})
                </span>
                <button
                  type="button"
                  onClick={() => addWorksheet()}
                  className="inline-flex items-center gap-0.5 rounded px-1.5 py-0.5 text-[10px] font-medium text-[#217346] hover:bg-[#E7F2EB]"
                >
                  <Plus className="h-3 w-3" />
                  Add
                </button>
              </div>
              <div className="space-y-0.5">
                {workbook.sheets.map((ws) => {
                  const isActive = ws.id === session.activeSheetId;
                  const cellCount = getWorksheetUsedBounds(ws).cellCount;
                  return (
                    <button
                      key={ws.id}
                      type="button"
                      onClick={() => setActiveSheet(ws.id)}
                      className={`flex w-full items-center justify-between rounded px-2 py-1 text-left transition-colors ${
                        isActive
                          ? 'bg-[#E7F2EB] font-semibold text-[#185A36]'
                          : 'hover:bg-[#F3F2F1]'
                      }`}
                    >
                      <span className="truncate">{ws.name}</span>
                      <span className="text-[10px] text-[#605E5C] tabular-nums">
                        {cellCount} cell{cellCount === 1 ? '' : 's'}
                      </span>
                    </button>
                  );
                })}
              </div>
            </div>

            <div className="rounded border border-[#D2D0CE] bg-white p-2.5">
              <div className="mb-1.5 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                View Options
              </div>
              <div className="space-y-1.5">
                <label className="flex cursor-pointer items-center justify-between">
                  <span>Formula Bar</span>
                  <input
                    type="checkbox"
                    checked={showFormulaBar}
                    onChange={() => toggleSheetViewOption('showFormulaBar')}
                    className="accent-[#217346]"
                  />
                </label>
                <label className="flex cursor-pointer items-center justify-between">
                  <span>Gridlines</span>
                  <input
                    type="checkbox"
                    checked={showGridlines}
                    onChange={() => toggleSheetViewOption('showGridlines')}
                    className="accent-[#217346]"
                  />
                </label>
                <label className="flex cursor-pointer items-center justify-between">
                  <span>Row &amp; Column Headings</span>
                  <input
                    type="checkbox"
                    checked={showHeadings}
                    onChange={() => toggleSheetViewOption('showHeadings')}
                    className="accent-[#217346]"
                  />
                </label>
              </div>
            </div>

            {session && session.circularRefs.length > 0 && (
              <div className="rounded border border-[#A4262C]/40 bg-[#FDE7E9]/60 p-2.5">
                <div className="mb-1 flex items-center gap-1 text-[10px] font-semibold uppercase tracking-wide text-[#A4262C]">
                  <AlertTriangle className="h-3 w-3 shrink-0" />
                  <span>Circular References ({session.circularRefs.length})</span>
                </div>
                <ul className="space-y-0.5 font-mono text-[10px] text-[#7A1C21]">
                  {session.circularRefs.slice(0, 10).map((ref) => (
                    <li key={ref}>• {ref}</li>
                  ))}
                  {session.circularRefs.length > 10 && (
                    <li className="font-sans italic text-[#A4262C]">
                      …and {session.circularRefs.length - 10} more.
                    </li>
                  )}
                </ul>
              </div>
            )}

            {workbook.warnings.length > 0 && (
              <div className="rounded border border-[#D97706]/40 bg-[#FFFBEB] p-2.5">
                <div className="mb-1 text-[10px] font-semibold uppercase tracking-wide text-[#92400E]">
                  Import Notices ({workbook.warnings.length})
                </div>
                <ul className="space-y-1 text-[10px] text-[#78350F]">
                  {workbook.warnings.slice(0, 8).map((w, i) => (
                    <li key={i} className="leading-snug">
                      • {w}
                    </li>
                  ))}
                  {workbook.warnings.length > 8 && (
                    <li className="italic text-[#92400E]">
                      …and {workbook.warnings.length - 8} more.
                    </li>
                  )}
                </ul>
              </div>
            )}
          </>
        ) : (
          <p className="text-[#605E5C]">No workbook active.</p>
        )}
      </div>
    </aside>
  );
}
