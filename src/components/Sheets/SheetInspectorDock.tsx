import { useState, type ComponentType } from 'react';
import {
  AlertTriangle,
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowDownRight,
  ArrowUpRight,
  Bold,
  ChevronsRight,
  Eraser,
  FileSearch,
  FileSpreadsheet,
  Italic,
  ListFilter,
  Merge,
  Paintbrush,
  Plus,
  Strikethrough,
  Trash2,
  Underline,
  WrapText,
} from 'lucide-react';
import { cellKey, formatRangeA1, parseA1, parseRangeA1 } from '@/core/sheets/cellAddress';
import { CONDITIONAL_STYLE_PRESETS } from '@/core/sheets/conditionalFormatting';
import { formatCellValueWithStyle } from '@/core/sheets/numberFormat';
import {
  FONT_FAMILY_OPTIONS,
  FONT_SIZE_OPTIONS,
  NUMBER_FORMAT_PRESETS,
} from '@/core/sheets/styleUtils';
import { getWorksheetUsedBounds } from '@/core/sheets/workbookFactory';
import { useEditorStore } from '@/store/useEditorStore';
import { useSheetStore, type SheetInspectorTabId } from '@/store/useSheetStore';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';
import type { SConditionalFormatOperator } from '@/types/sheets';
import { SHELL_THEME_CLASSES, resolveShellTheme } from '@/utils/shellTheme';
import { BorderPickerPanel } from './BorderPickerPanel';

const SWATCHES = [
  '#FFFFFF', '#F3F2F1', '#D9D9D9', '#8A8886', '#323130', '#000000',
  '#FFC7CE', '#FFEB9C', '#C6EFCE', '#BDD7EE', '#D9E1F2', '#F8CBAD',
  '#C00000', '#ED7D31', '#FFC000', '#217346', '#2B579A', '#7030A0',
];

const CF_OPERATORS: Array<{ value: SConditionalFormatOperator; label: string; args: 0 | 1 | 2 }> = [
  { value: 'greaterThan', label: 'Greater Than', args: 1 },
  { value: 'lessThan', label: 'Less Than', args: 1 },
  { value: 'between', label: 'Between', args: 2 },
  { value: 'equalTo', label: 'Equal To', args: 1 },
  { value: 'notEqualTo', label: 'Not Equal To', args: 1 },
  { value: 'textContains', label: 'Text Contains', args: 1 },
  { value: 'blank', label: 'Is Blank', args: 0 },
  { value: 'notBlank', label: 'Not Blank', args: 0 },
  { value: 'duplicateValues', label: 'Duplicate Values', args: 0 },
  { value: 'uniqueValues', label: 'Unique Values', args: 0 },
  { value: 'topN', label: 'Top N', args: 1 },
  { value: 'bottomN', label: 'Bottom N', args: 1 },
  { value: 'aboveAverage', label: 'Above Average', args: 0 },
  { value: 'belowAverage', label: 'Below Average', args: 0 },
  { value: 'dataBar', label: 'Data Bar', args: 0 },
  { value: 'colorScale', label: '3-Color Scale', args: 0 },
  { value: 'formula', label: 'Custom Formula', args: 1 },
];

export function SheetInspectorDock() {
  const openWorkbooks = useSheetStore((s) => s.openWorkbooks);
  const activeWorkbookId = useSheetStore((s) => s.activeWorkbookId);
  const activeCell = useSheetStore((s) => s.activeCell);
  const selection = useSheetStore((s) => s.selection);
  const sheetInspectorTab = useSheetStore((s) => s.sheetInspectorTab);
  const setSheetInspectorTab = useSheetStore((s) => s.setSheetInspectorTab);
  const showFormulaBar = useSheetStore((s) => s.showFormulaBar);
  const showGridlines = useSheetStore((s) => s.showGridlines);
  const showHeadings = useSheetStore((s) => s.showHeadings);
  const showFormulas = useSheetStore((s) => s.showFormulas);
  const toggleSheetViewOption = useSheetStore((s) => s.toggleSheetViewOption);
  const setActiveSheet = useSheetStore((s) => s.setActiveSheet);
  const addWorksheet = useSheetStore((s) => s.addWorksheet);
  const setSelection = useSheetStore((s) => s.setSelection);
  const formulaAudit = useSheetStore((s) => s.formulaAudit);
  const tracePrecedents = useSheetStore((s) => s.tracePrecedents);
  const traceDependents = useSheetStore((s) => s.traceDependents);
  const clearFormulaAudit = useSheetStore((s) => s.clearFormulaAudit);

  const toggleBold = useSheetStore((s) => s.toggleBold);
  const toggleItalic = useSheetStore((s) => s.toggleItalic);
  const toggleUnderline = useSheetStore((s) => s.toggleUnderline);
  const toggleStrike = useSheetStore((s) => s.toggleStrike);
  const setFontFamily = useSheetStore((s) => s.setFontFamily);
  const setFontSize = useSheetStore((s) => s.setFontSize);
  const setFontColor = useSheetStore((s) => s.setFontColor);
  const setFillColor = useSheetStore((s) => s.setFillColor);
  const setHorizontalAlignment = useSheetStore((s) => s.setHorizontalAlignment);
  const setVerticalAlignment = useSheetStore((s) => s.setVerticalAlignment);
  const toggleWrapText = useSheetStore((s) => s.toggleWrapText);
  const setNumberFormat = useSheetStore((s) => s.setNumberFormat);
  const applyBorderPreset = useSheetStore((s) => s.applyBorderPreset);
  const borderColor = useSheetStore((s) => s.borderColor);
  const borderLineStyle = useSheetStore((s) => s.borderLineStyle);
  const borderWeight = useSheetStore((s) => s.borderWeight);
  const setBorderColor = useSheetStore((s) => s.setBorderColor);
  const setBorderLineStyle = useSheetStore((s) => s.setBorderLineStyle);
  const setBorderWeight = useSheetStore((s) => s.setBorderWeight);
  const mergeSelection = useSheetStore((s) => s.mergeSelection);
  const unmergeSelection = useSheetStore((s) => s.unmergeSelection);

  const addConditionalFormat = useSheetStore((s) => s.addConditionalFormat);
  const deleteConditionalFormat = useSheetStore((s) => s.deleteConditionalFormat);
  const clearConditionalFormats = useSheetStore((s) => s.clearConditionalFormats);
  const addNamedRange = useSheetStore((s) => s.addNamedRange);
  const deleteNamedRange = useSheetStore((s) => s.deleteNamedRange);
  const selectedDrawingId = useSheetStore((s) => s.selectedDrawingId);
  const updateDrawingShape = useSheetStore((s) => s.updateDrawingShape);
  const deleteDrawingShape = useSheetStore((s) => s.deleteDrawingShape);

  const hasOpenDocument = useEditorStore((s) => s.hasOpenDocument);
  const hasOpenWorkbook = useSheetStore((s) => s.hasOpenWorkbook);
  const activeMode = useWorkspaceStore((s) => s.activeMode);
  const layoutMode = useWorkspaceStore((s) => s.layoutMode);
  const toggleSheetInspectorPane = useWorkspaceStore((s) => s.toggleSheetInspectorPane);

  const shellTheme = resolveShellTheme({
    hasOpenVisio: hasOpenDocument,
    hasOpenWorkbook,
    activeMode,
    layoutMode,
  });
  const theme = SHELL_THEME_CLASSES[shellTheme];

  const [customFmt, setCustomFmt] = useState('');
  const [cfOp, setCfOp] = useState<SConditionalFormatOperator>('greaterThan');
  const [cfVal1, setCfVal1] = useState('0');
  const [cfVal2, setCfVal2] = useState('100');
  const [cfPresetIdx, setCfPresetIdx] = useState(2);
  const [cfBarColor, setCfBarColor] = useState('#638EC6');
  const [cfStopIfTrue, setCfStopIfTrue] = useState(false);

  const [newName, setNewName] = useState('');
  const [newRef, setNewRef] = useState('');
  const [nameError, setNameError] = useState<string | null>(null);

  const session = openWorkbooks.find((s) => s.id === activeWorkbookId);
  const workbook = session?.workbook;
  const activeSheet =
    workbook?.sheets.find((ws) => ws.id === session?.activeSheetId) ?? workbook?.sheets[0];
  const activeCellObj = activeSheet?.cells[cellKey(activeCell.row, activeCell.col)];
  const activeStyle =
    activeCellObj?.styleId && workbook ? workbook.styles[activeCellObj.styleId] : undefined;

  const activeBounds = activeSheet ? getWorksheetUsedBounds(activeSheet) : null;
  const hasUsed = Boolean(activeBounds && activeBounds.maxRow >= 0 && activeBounds.maxCol >= 0);
  const activeCellCount = activeBounds?.cellCount ?? 0;

  const cfOpMeta = CF_OPERATORS.find((o) => o.value === cfOp) ?? CF_OPERATORS[0];

  const previewText =
    activeCellObj && workbook
      ? formatCellValueWithStyle(activeCellObj, workbook.styles, {
          date1904: workbook.date1904,
        }).text
      : '';

  const jumpToAuditLink = (sheetId: string, row: number, col: number, range?: { startRow: number; startCol: number; endRow: number; endCol: number }) => {
    if (session && sheetId !== session.activeSheetId) {
      setActiveSheet(sheetId);
    }
    setSelection({ row, col }, range);
  };

  const navigateToNamedRange = (formula: string, sheetId?: string) => {
    if (!workbook) return;
    const raw = formula.replace(/^=/, '').trim();
    const bang = raw.lastIndexOf('!');
    let targetSheetId = sheetId ?? session?.activeSheetId;
    let refPart = raw;
    if (bang >= 0) {
      const sheetName = raw.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'");
      const found = workbook.sheets.find((s) => s.name.toLowerCase() === sheetName.toLowerCase());
      if (found) targetSheetId = found.id;
      refPart = raw.slice(bang + 1);
    }
    const rng = parseRangeA1(refPart.replace(/\$/g, ''));
    const single = !rng ? parseA1(refPart.replace(/\$/g, '')) : null;
    if (targetSheetId && targetSheetId !== session?.activeSheetId) {
      setActiveSheet(targetSheetId);
    }
    if (rng) setSelection({ row: rng.startRow, col: rng.startCol }, rng);
    else if (single) setSelection(single);
  };

  const tabs: ReadonlyArray<{
    id: SheetInspectorTabId;
    label: string;
    icon: ComponentType<{ className?: string }>;
  }> = [
    { id: 'format', label: 'Format', icon: Paintbrush },
    { id: 'rules', label: 'Rules', icon: ListFilter },
    { id: 'audit', label: 'Audit', icon: FileSearch },
  ];

  return (
    <aside
      className={`no-print flex ${layoutMode === 'split' ? 'w-[280px]' : 'w-[300px]'} max-w-full shrink-0 flex-col border-l border-[#D2D0CE] bg-[#FAF9F8] select-none`}
    >
      {/* Unified Header */}
      <div className="flex h-[30px] shrink-0 items-center justify-between border-b border-[#D2D0CE] bg-[#F3F2F1] px-2">
        <div className={`flex items-center gap-1.5 text-[11px] font-semibold ${theme.accentText}`}>
          <FileSpreadsheet className={`h-3.5 w-3.5 ${theme.accentIcon}`} />
          <span>Sheet Inspector</span>
        </div>
        <button
          type="button"
          title="Collapse Sheet Inspector"
          aria-label="Collapse Sheet Inspector"
          onClick={toggleSheetInspectorPane}
          className={`flex h-5 w-5 items-center justify-center rounded-[2px] border border-[#C8C6C4] bg-white text-[#605E5C] transition-colors ${theme.collapseBtnHover}`}
        >
          <ChevronsRight className="h-3.5 w-3.5" />
        </button>
      </div>

      {/* Unified Icon+Label Tabs */}
      <div
        role="tablist"
        aria-label="Sheet Inspector Panes"
        className="flex shrink-0 border-b border-[#D2D0CE] bg-[#F3F2F1]"
      >
        {tabs.map(({ id, label, icon: Icon }) => {
          const active = sheetInspectorTab === id;
          return (
            <button
              key={id}
              type="button"
              role="tab"
              aria-selected={active}
              title={label}
              onClick={() => setSheetInspectorTab(id)}
              className={`flex min-w-0 flex-1 flex-col items-center justify-center gap-0.5 border-b-2 px-1 py-1.5 text-[10px] font-medium leading-tight whitespace-nowrap transition-colors ${
                active
                  ? `${theme.accentBorder} bg-white font-semibold ${theme.accentText}`
                  : 'border-transparent text-[#605E5C] hover:bg-[#EDEBE9] hover:text-[#201F1E]'
              }`}
            >
              <Icon className="h-3.5 w-3.5 shrink-0" />
              <span className="truncate">{label}</span>
            </button>
          );
        })}
      </div>

      {/* Body */}
      <div className="flex-1 space-y-2.5 overflow-y-auto p-2.5 text-[11px] text-[#323130]">
        {!workbook || !activeSheet ? (
          <p className="text-[#605E5C]">No workbook active.</p>
        ) : sheetInspectorTab === 'format' ? (
          <>
            {selectedDrawingId &&
              (() => {
                const selShape = activeSheet.drawings?.find((d) => d.id === selectedDrawingId);
                if (!selShape) return null;
                const strokeColor = selShape.stroke?.color ?? '#2563EB';
                const strokeWidthPt = selShape.stroke?.widthEmu
                  ? Math.round((selShape.stroke.widthEmu / 12700) * 100) / 100
                  : 1.5;
                const dashPreset = selShape.stroke?.dash ?? 'solid';
                const headType = selShape.stroke?.headEnd?.type ?? 'none';
                const tailType = selShape.stroke?.tailEnd?.type ?? 'none';
                return (
                  <div
                    data-testid="sheet-inspector-selected-drawing"
                    className="rounded border border-[#217346] bg-[#F7FCF9] p-2"
                  >
                    <div className="mb-1.5 flex items-center justify-between">
                      <span className="text-[10px] font-semibold uppercase tracking-wide text-[#185A36]">
                        Selected Shape: {selShape.name ?? selShape.preset}
                      </span>
                      <button
                        type="button"
                        onClick={() => deleteDrawingShape(selShape.id, activeSheet.id)}
                        className="rounded border border-[#C00000]/40 bg-white px-1.5 py-0.5 text-[10px] text-[#C00000] hover:bg-[#FDE8E8]"
                      >
                        Delete
                      </button>
                    </div>
                    <div className="space-y-1.5 text-[10.5px]">
                      <div className="flex items-center justify-between gap-2">
                        <span className="text-[#605E5C]">Color</span>
                        <div className="flex items-center gap-1">
                          {['#000000', '#2563EB', '#DC2626', '#16A34A', '#D97706'].map((c) => (
                            <button
                              key={c}
                              type="button"
                              title={c}
                              onClick={() =>
                                updateDrawingShape(
                                  selShape.id,
                                  (prev) => ({
                                    ...prev,
                                    stroke: { ...(prev.stroke ?? { widthPt: 1.5 }), color: c },
                                  }),
                                  'Change line color',
                                  activeSheet.id,
                                )
                              }
                              className={`h-4 w-4 rounded-sm border ${
                                strokeColor.toUpperCase() === c ? 'ring-1 ring-[#217346]' : 'border-[#C8C6C4]'
                              }`}
                              style={{ backgroundColor: c }}
                            />
                          ))}
                          <input
                            type="color"
                            value={strokeColor}
                            onChange={(e) =>
                              updateDrawingShape(
                                selShape.id,
                                (prev) => ({
                                  ...prev,
                                  stroke: { ...(prev.stroke ?? { widthPt: 1.5 }), color: e.target.value },
                                }),
                                'Change line color',
                                activeSheet.id,
                              )
                            }
                            className="h-4 w-5 cursor-pointer border-0 bg-transparent p-0"
                          />
                        </div>
                      </div>
                      <div className="flex items-center justify-between gap-2">
                        <span className="text-[#605E5C]">Width</span>
                        <div className="flex gap-1">
                          {[0.75, 1.5, 2.25, 3].map((w) => (
                            <button
                              key={w}
                              type="button"
                              onClick={() =>
                                updateDrawingShape(
                                  selShape.id,
                                  (prev) => ({
                                    ...prev,
                                    stroke: { ...(prev.stroke ?? {}), widthEmu: Math.round(w * 12700) },
                                  }),
                                  'Change line width',
                                  activeSheet.id,
                                )
                              }
                              className={`rounded border px-1.5 py-0.5 text-[10px] ${
                                Math.abs(strokeWidthPt - w) < 0.1
                                  ? 'border-[#217346] bg-[#E7F2EB] font-semibold text-[#185A36]'
                                  : 'border-[#D2D0CE] bg-white'
                              }`}
                            >
                              {w}pt
                            </button>
                          ))}
                        </div>
                      </div>
                      <div className="flex items-center justify-between gap-2">
                        <span className="text-[#605E5C]">Dash</span>
                        <select
                          value={dashPreset}
                          onChange={(e) =>
                            updateDrawingShape(
                              selShape.id,
                              (prev) => ({
                                ...prev,
                                stroke: {
                                  ...(prev.stroke ?? { color: '#2563EB' }),
                                  dash: e.target.value as 'solid' | 'dash' | 'dot' | 'dashDot',
                                },
                              }),
                              'Change line dash',
                              activeSheet.id,
                            )
                          }
                          className="rounded border border-[#C8C6C4] bg-white px-1.5 py-0.5 text-[10px]"
                        >
                          <option value="solid">Solid</option>
                          <option value="dash">Dashed</option>
                          <option value="dot">Dotted</option>
                          <option value="dashDot">Dash-Dot</option>
                        </select>
                      </div>
                      <div className="grid grid-cols-2 gap-1.5">
                        <label className="flex flex-col gap-0.5">
                          <span className="text-[10px] text-[#605E5C]">Start Arrow</span>
                          <select
                            value={headType}
                            onChange={(e) =>
                              updateDrawingShape(
                                selShape.id,
                                (prev) => ({
                                  ...prev,
                                  stroke: {
                                    ...(prev.stroke ?? { color: '#2563EB' }),
                                    headEnd: {
                                      type: e.target.value as
                                        | 'none'
                                        | 'triangle'
                                        | 'arrow'
                                        | 'stealth'
                                        | 'diamond'
                                        | 'oval',
                                    },
                                  },
                                }),
                                'Change start arrow',
                                activeSheet.id,
                              )
                            }
                            className="rounded border border-[#C8C6C4] bg-white px-1 py-0.5 text-[10px]"
                          >
                            <option value="none">None</option>
                            <option value="triangle">Triangle</option>
                            <option value="arrow">Open</option>
                            <option value="stealth">Stealth</option>
                            <option value="diamond">Diamond</option>
                            <option value="oval">Oval</option>
                          </select>
                        </label>
                        <label className="flex flex-col gap-0.5">
                          <span className="text-[10px] text-[#605E5C]">End Arrow</span>
                          <select
                            value={tailType}
                            onChange={(e) =>
                              updateDrawingShape(
                                selShape.id,
                                (prev) => ({
                                  ...prev,
                                  stroke: {
                                    ...(prev.stroke ?? { color: '#2563EB' }),
                                    tailEnd: {
                                      type: e.target.value as
                                        | 'none'
                                        | 'triangle'
                                        | 'arrow'
                                        | 'stealth'
                                        | 'diamond'
                                        | 'oval',
                                    },
                                  },
                                }),
                                'Change end arrow',
                                activeSheet.id,
                              )
                            }
                            className="rounded border border-[#C8C6C4] bg-white px-1 py-0.5 text-[10px]"
                          >
                            <option value="none">None</option>
                            <option value="triangle">Triangle</option>
                            <option value="arrow">Open</option>
                            <option value="stealth">Stealth</option>
                            <option value="diamond">Diamond</option>
                            <option value="oval">Oval</option>
                          </select>
                        </label>
                      </div>
                    </div>
                  </div>
                );
              })()}
            <div className="rounded border border-[#D2D0CE] bg-white p-2">
              <div className="mb-1.5 flex items-center justify-between text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                <span>Number Format</span>
                <span className="font-mono font-normal text-[#185A36]">
                  {formatRangeA1(selection)}
                </span>
              </div>
              <div className="grid grid-cols-2 gap-1">
                {NUMBER_FORMAT_PRESETS.map((p) => (
                  <button
                    key={p.id}
                    type="button"
                    onClick={() => setNumberFormat(p.numFmt, p.numFmtId)}
                    className={`rounded border px-1.5 py-1 text-left text-[10.5px] ${
                      (activeStyle?.numFmt ?? 'General') === p.numFmt
                        ? 'border-[#217346] bg-[#E7F2EB] font-semibold text-[#185A36]'
                        : 'border-[#EDEBE9] hover:bg-[#F3F2F1]'
                    }`}
                  >
                    {p.label}
                  </button>
                ))}
              </div>
              <div className="mt-2 flex gap-1">
                <input
                  type="text"
                  value={customFmt}
                  onChange={(e) => setCustomFmt(e.target.value)}
                  placeholder={activeStyle?.numFmt ?? 'Custom code e.g. 0.00" kg"'}
                  className="min-w-0 flex-1 rounded border border-[#C8C6C4] px-1.5 py-1 font-mono text-[10px] focus:border-[#217346] focus:outline-none"
                />
                <button
                  type="button"
                  disabled={!customFmt.trim()}
                  onClick={() => {
                    setNumberFormat(customFmt.trim());
                    setCustomFmt('');
                  }}
                  className="rounded bg-[#217346] px-2 py-1 text-[10px] font-medium text-white hover:bg-[#185A36] disabled:opacity-40"
                >
                  Apply
                </button>
              </div>
              {previewText && (
                <div className="mt-1.5 rounded bg-[#F3F2F1] px-2 py-1 text-[10px] text-[#323130]">
                  Preview: <span className="font-mono font-semibold">{previewText}</span>
                </div>
              )}
            </div>

            <div className="rounded border border-[#D2D0CE] bg-white p-2">
              <div className="mb-1.5 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                Font
              </div>
              <div className="flex gap-1">
                <select
                  value={activeStyle?.font?.family ?? 'Calibri'}
                  onChange={(e) => setFontFamily(e.target.value)}
                  className="h-6 min-w-0 flex-1 rounded border border-[#C8C6C4] bg-white px-1 text-[10.5px]"
                >
                  {FONT_FAMILY_OPTIONS.map((f) => (
                    <option key={f} value={f}>
                      {f}
                    </option>
                  ))}
                </select>
                <select
                  value={activeStyle?.font?.size ?? 11}
                  onChange={(e) => setFontSize(Number(e.target.value))}
                  className="h-6 w-12 rounded border border-[#C8C6C4] bg-white px-1 text-[10.5px]"
                >
                  {FONT_SIZE_OPTIONS.map((sz) => (
                    <option key={sz} value={sz}>
                      {sz}
                    </option>
                  ))}
                </select>
              </div>
              <div className="mt-1.5 flex items-center gap-1">
                {[
                  { icon: <Bold className="h-3.5 w-3.5" />, active: activeStyle?.font?.bold, onClick: toggleBold, label: 'Bold' },
                  { icon: <Italic className="h-3.5 w-3.5" />, active: activeStyle?.font?.italic, onClick: toggleItalic, label: 'Italic' },
                  { icon: <Underline className="h-3.5 w-3.5" />, active: activeStyle?.font?.underline, onClick: toggleUnderline, label: 'Underline' },
                  { icon: <Strikethrough className="h-3.5 w-3.5" />, active: activeStyle?.font?.strike, onClick: toggleStrike, label: 'Strike' },
                ].map((btn) => (
                  <button
                    key={btn.label}
                    type="button"
                    title={btn.label}
                    onClick={btn.onClick}
                    className={`flex h-6 w-7 items-center justify-center rounded border ${
                      btn.active
                        ? 'border-[#217346] bg-[#D6EBDD] text-[#185A36]'
                        : 'border-[#C8C6C4] bg-white hover:bg-[#E7F2EB]'
                    }`}
                  >
                    {btn.icon}
                  </button>
                ))}
              </div>
              <div className="mt-2">
                <div className="mb-1 flex items-center justify-between text-[10px] text-[#605E5C]">
                  <span>Font Color</span>
                  <button
                    type="button"
                    onClick={() => setFontColor(null)}
                    className="text-[#185A36] hover:underline"
                  >
                    Auto
                  </button>
                </div>
                <div className="grid grid-cols-9 gap-1">
                  {SWATCHES.map((hex) => (
                    <button
                      key={`fc-${hex}`}
                      type="button"
                      onClick={() => setFontColor(hex)}
                      className="h-4 w-full rounded-[2px] border border-[#C8C6C4]"
                      style={{ backgroundColor: hex }}
                    />
                  ))}
                </div>
              </div>
            </div>

            <div className="rounded border border-[#D2D0CE] bg-white p-2">
              <div className="mb-1 flex items-center justify-between text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                <span>Fill Color</span>
                <button
                  type="button"
                  onClick={() => setFillColor(null)}
                  className="font-normal normal-case text-[#185A36] hover:underline"
                >
                  No Fill
                </button>
              </div>
              <div className="grid grid-cols-9 gap-1">
                {SWATCHES.map((hex) => (
                  <button
                    key={`bg-${hex}`}
                    type="button"
                    onClick={() => setFillColor(hex)}
                    className="h-4 w-full rounded-[2px] border border-[#C8C6C4]"
                    style={{ backgroundColor: hex }}
                  />
                ))}
              </div>
            </div>

            <div className="rounded border border-[#D2D0CE] bg-white p-2">
              <div className="mb-1.5 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                Borders
              </div>
              <BorderPickerPanel
                compact
                color={borderColor}
                lineStyle={borderLineStyle}
                weight={borderWeight}
                onChangeColor={setBorderColor}
                onChangeLineStyle={setBorderLineStyle}
                onChangeWeight={setBorderWeight}
                onApplyPreset={(preset) => applyBorderPreset(preset)}
              />
            </div>

            <div className="rounded border border-[#D2D0CE] bg-white p-2">
              <div className="mb-1.5 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                Alignment
              </div>
              <div className="flex items-center justify-between gap-1">
                <div className="flex gap-0.5">
                  {[
                    { icon: <AlignLeft className="h-3.5 w-3.5" />, v: 'left' as const },
                    { icon: <AlignCenter className="h-3.5 w-3.5" />, v: 'center' as const },
                    { icon: <AlignRight className="h-3.5 w-3.5" />, v: 'right' as const },
                  ].map((b) => (
                    <button
                      key={b.v}
                      type="button"
                      onClick={() => setHorizontalAlignment(b.v)}
                      className={`flex h-6 w-6 items-center justify-center rounded border ${
                        activeStyle?.alignment?.horizontal === b.v
                          ? 'border-[#217346] bg-[#D6EBDD] text-[#185A36]'
                          : 'border-[#C8C6C4] bg-white hover:bg-[#E7F2EB]'
                      }`}
                    >
                      {b.icon}
                    </button>
                  ))}
                </div>
                <div className="flex gap-0.5 text-[9.5px]">
                  {(['top', 'middle', 'bottom'] as const).map((v) => (
                    <button
                      key={v}
                      type="button"
                      onClick={() => setVerticalAlignment(v)}
                      className={`h-6 rounded border px-1.5 capitalize ${
                        activeStyle?.alignment?.vertical === v
                          ? 'border-[#217346] bg-[#D6EBDD] font-semibold text-[#185A36]'
                          : 'border-[#C8C6C4] bg-white hover:bg-[#E7F2EB]'
                      }`}
                    >
                      {v[0].toUpperCase()}
                    </button>
                  ))}
                </div>
              </div>
              <div className="mt-1.5 flex gap-1">
                <button
                  type="button"
                  onClick={toggleWrapText}
                  className={`flex flex-1 items-center justify-center gap-1 rounded border py-1 text-[10px] ${
                    activeStyle?.alignment?.wrapText
                      ? 'border-[#217346] bg-[#D6EBDD] font-semibold text-[#185A36]'
                      : 'border-[#C8C6C4] bg-white hover:bg-[#E7F2EB]'
                  }`}
                >
                  <WrapText className="h-3 w-3" />
                  Wrap
                </button>
                <button
                  type="button"
                  onClick={() => mergeSelection(true)}
                  className="flex flex-1 items-center justify-center gap-1 rounded border border-[#C8C6C4] bg-white py-1 text-[10px] hover:bg-[#E7F2EB]"
                >
                  <Merge className="h-3 w-3" />
                  Merge
                </button>
                <button
                  type="button"
                  onClick={unmergeSelection}
                  className="flex-1 rounded border border-[#C8C6C4] bg-white py-1 text-[10px] hover:bg-[#E7F2EB]"
                >
                  Unmerge
                </button>
              </div>
            </div>
          </>
        ) : sheetInspectorTab === 'rules' ? (
          <>
            <div className="rounded border border-[#D2D0CE] bg-white p-2.5 space-y-2">
              <div className="flex items-center justify-between text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                <span>New Rule</span>
                <span className="font-mono font-normal text-[#185A36]">
                  {formatRangeA1(selection)}
                </span>
              </div>
              <select
                value={cfOp}
                onChange={(e) => setCfOp(e.target.value as SConditionalFormatOperator)}
                className="w-full rounded border border-[#C8C6C4] bg-white px-1.5 py-1 text-[11px]"
              >
                {CF_OPERATORS.map((o) => (
                  <option key={o.value} value={o.value}>
                    {o.label}
                  </option>
                ))}
              </select>

              {cfOpMeta.args >= 1 && (
                <input
                  type="text"
                  value={cfVal1}
                  onChange={(e) => setCfVal1(e.target.value)}
                  placeholder={cfOp === 'formula' ? '=A1>10' : cfOp === 'topN' || cfOp === 'bottomN' ? 'N (e.g. 3)' : 'Value 1'}
                  className="w-full rounded border border-[#C8C6C4] px-2 py-1 text-[11px]"
                />
              )}
              {cfOpMeta.args === 2 && (
                <input
                  type="text"
                  value={cfVal2}
                  onChange={(e) => setCfVal2(e.target.value)}
                  placeholder="Value 2"
                  className="w-full rounded border border-[#C8C6C4] px-2 py-1 text-[11px]"
                />
              )}

              {cfOp === 'dataBar' ? (
                <div className="flex items-center justify-between">
                  <span className="text-[10.5px] text-[#605E5C]">Bar color</span>
                  <input
                    type="color"
                    value={cfBarColor}
                    onChange={(e) => setCfBarColor(e.target.value)}
                    className="h-6 w-10 cursor-pointer rounded border border-[#C8C6C4]"
                  />
                </div>
              ) : cfOp === 'colorScale' ? (
                <div className="text-[10px] text-[#605E5C]">
                  Uses Red → Yellow → Green 3-color gradient across numeric range.
                </div>
              ) : (
                <select
                  value={cfPresetIdx}
                  onChange={(e) => setCfPresetIdx(Number(e.target.value))}
                  className="w-full rounded border border-[#C8C6C4] bg-white px-1.5 py-1 text-[10.5px]"
                >
                  {CONDITIONAL_STYLE_PRESETS.map((p, idx) => (
                    <option key={p.id} value={idx}>
                      {p.label}
                    </option>
                  ))}
                </select>
              )}

              <label className="flex cursor-pointer items-center gap-1.5 text-[10.5px]">
                <input
                  type="checkbox"
                  checked={cfStopIfTrue}
                  onChange={(e) => setCfStopIfTrue(e.target.checked)}
                  className="accent-[#217346]"
                />
                Stop if true
              </label>

              <button
                type="button"
                onClick={() => {
                  const style =
                    cfOp === 'dataBar'
                      ? { barColor: cfBarColor }
                      : cfOp === 'colorScale'
                        ? { minColor: '#F8696B', midColor: '#FFEB84', maxColor: '#63BE7B' }
                        : CONDITIONAL_STYLE_PRESETS[cfPresetIdx].style;
                  addConditionalFormat({
                    range: selection,
                    operator: cfOp,
                    value1: cfOpMeta.args >= 1 ? cfVal1 : undefined,
                    value2: cfOpMeta.args === 2 ? cfVal2 : undefined,
                    style,
                    stopIfTrue: cfStopIfTrue || undefined,
                  });
                }}
                className="flex w-full items-center justify-center gap-1 rounded bg-[#217346] py-1 text-[11px] font-medium text-white hover:bg-[#185A36]"
              >
                <Plus className="h-3.5 w-3.5" />
                Add Rule
              </button>
            </div>

            <div className="rounded border border-[#D2D0CE] bg-white p-2.5">
              <div className="mb-1.5 flex items-center justify-between">
                <span className="text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                  Active Rules ({activeSheet.conditionalFormats?.length ?? 0})
                </span>
                {(activeSheet.conditionalFormats?.length ?? 0) > 0 && (
                  <button
                    type="button"
                    onClick={() => clearConditionalFormats(false)}
                    className="text-[10px] text-[#A4262C] hover:underline"
                  >
                    Clear All
                  </button>
                )}
              </div>
              {!activeSheet.conditionalFormats?.length ? (
                <p className="text-[10.5px] text-[#605E5C]">No conditional formatting rules on this sheet.</p>
              ) : (
                <div className="space-y-1.5">
                  {activeSheet.conditionalFormats.map((rule) => (
                    <div
                      key={rule.id}
                      className="flex items-start justify-between gap-2 rounded border border-[#EDEBE9] bg-[#FAF9F8] p-1.5"
                    >
                      <button
                        type="button"
                        onClick={() =>
                          setSelection(
                            { row: rule.range.startRow, col: rule.range.startCol },
                            rule.range,
                          )
                        }
                        className="min-w-0 flex-1 text-left"
                      >
                        <div className="flex items-center gap-1.5">
                          <span
                            className="h-2.5 w-2.5 shrink-0 rounded-[2px] border border-[#C8C6C4]"
                            style={{
                              backgroundColor:
                                rule.style.fillColor ??
                                rule.style.barColor ??
                                rule.style.maxColor ??
                                rule.style.textColor ??
                                '#217346',
                            }}
                          />
                          <span className="truncate font-semibold text-[#201F1E]">
                            {CF_OPERATORS.find((o) => o.value === rule.operator)?.label ?? rule.operator}
                          </span>
                        </div>
                        <div className="mt-0.5 font-mono text-[9.5px] text-[#605E5C]">
                          {formatRangeA1(rule.range)}
                          {rule.value1 ? ` · ${rule.value1}` : ''}
                          {rule.value2 ? `..${rule.value2}` : ''}
                          {rule.stopIfTrue ? ' · Stop' : ''}
                        </div>
                      </button>
                      <button
                        type="button"
                        title="Delete rule"
                        onClick={() => deleteConditionalFormat(rule.id)}
                        className="rounded p-1 text-[#605E5C] hover:bg-[#FDE7E9] hover:text-[#A4262C]"
                      >
                        <Trash2 className="h-3 w-3" />
                      </button>
                    </div>
                  ))}
                </div>
              )}
            </div>
          </>
        ) : (
          <>
            <div className="rounded border border-[#D2D0CE] bg-white p-2.5 space-y-1.5">
              <div className="text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                Formula Auditing
              </div>
              <div className="grid grid-cols-2 gap-1">
                <button
                  type="button"
                  onClick={() => tracePrecedents()}
                  className="flex items-center justify-center gap-1 rounded border border-[#C8C6C4] bg-white py-1 text-[10px] hover:bg-[#E1ECFA]"
                >
                  <ArrowUpRight className="h-3 w-3 text-[#2B579A]" />
                  Precedents
                </button>
                <button
                  type="button"
                  onClick={() => traceDependents()}
                  className="flex items-center justify-center gap-1 rounded border border-[#C8C6C4] bg-white py-1 text-[10px] hover:bg-[#F3E8FF]"
                >
                  <ArrowDownRight className="h-3 w-3 text-[#7030A0]" />
                  Dependents
                </button>
              </div>
              {formulaAudit && (
                <div className="space-y-1 rounded bg-[#FAF9F8] p-1.5 text-[10px]">
                  <div className="flex items-center justify-between">
                    <span className="font-semibold text-[#201F1E]">Trace Results</span>
                    <button
                      type="button"
                      onClick={clearFormulaAudit}
                      className="inline-flex items-center gap-0.5 text-[#605E5C] hover:text-[#201F1E]"
                    >
                      <Eraser className="h-2.5 w-2.5" />
                      Clear
                    </button>
                  </div>
                  <div>
                    <div className="text-[#2B579A] font-medium">
                      Precedents ({formulaAudit.precedents.length})
                    </div>
                    {formulaAudit.precedents.length === 0 ? (
                      <div className="text-[#605E5C]">None</div>
                    ) : (
                      <div className="mt-0.5 flex flex-wrap gap-1">
                        {formulaAudit.precedents.map((p, i) => (
                          <button
                            key={`p-${i}`}
                            type="button"
                            onClick={() => jumpToAuditLink(p.sheetId, p.row, p.col, p.range)}
                            className="rounded bg-[#E1ECFA] px-1.5 py-0.5 font-mono text-[9.5px] text-[#1F4E79] hover:underline"
                          >
                            {p.a1}
                          </button>
                        ))}
                      </div>
                    )}
                  </div>
                  <div>
                    <div className="text-[#7030A0] font-medium">
                      Dependents ({formulaAudit.dependents.length})
                    </div>
                    {formulaAudit.dependents.length === 0 ? (
                      <div className="text-[#605E5C]">None</div>
                    ) : (
                      <div className="mt-0.5 flex flex-wrap gap-1">
                        {formulaAudit.dependents.map((d, i) => (
                          <button
                            key={`d-${i}`}
                            type="button"
                            onClick={() => jumpToAuditLink(d.sheetId, d.row, d.col, d.range)}
                            className="rounded bg-[#F3E8FF] px-1.5 py-0.5 font-mono text-[9.5px] text-[#5B21B6] hover:underline"
                          >
                            {d.a1}
                          </button>
                        ))}
                      </div>
                    )}
                  </div>
                </div>
              )}
              <label className="flex cursor-pointer items-center justify-between pt-0.5 text-[10.5px]">
                <span>Show Formulas</span>
                <input
                  type="checkbox"
                  checked={showFormulas}
                  onChange={() => toggleSheetViewOption('showFormulas')}
                  className="accent-[#217346]"
                />
              </label>
            </div>

            <div className="rounded border border-[#D2D0CE] bg-white p-2.5 space-y-1.5">
              <div className="text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                Named Ranges ({workbook.namedRanges.length})
              </div>
              <div className="space-y-1">
                {workbook.namedRanges.map((nr) => (
                  <div
                    key={`${nr.sheetId ?? 'wb'}:${nr.name}`}
                    className="flex items-center justify-between rounded border border-[#EDEBE9] px-1.5 py-1"
                  >
                    <button
                      type="button"
                      onClick={() => navigateToNamedRange(nr.formula, nr.sheetId)}
                      className="min-w-0 flex-1 text-left"
                    >
                      <div className="truncate font-semibold text-[#185A36]">{nr.name}</div>
                      <div className="truncate font-mono text-[9.5px] text-[#605E5C]">
                        {nr.formula}
                      </div>
                    </button>
                    <button
                      type="button"
                      title="Delete name"
                      onClick={() => deleteNamedRange(nr.name, nr.sheetId)}
                      className="rounded p-1 text-[#605E5C] hover:bg-[#FDE7E9] hover:text-[#A4262C]"
                    >
                      <Trash2 className="h-3 w-3" />
                    </button>
                  </div>
                ))}
              </div>
              <div className="space-y-1 border-t border-[#EDEBE9] pt-1.5">
                <input
                  type="text"
                  value={newName}
                  onChange={(e) => {
                    setNewName(e.target.value);
                    setNameError(null);
                  }}
                  placeholder="Name (e.g. TaxRate)"
                  className="w-full rounded border border-[#C8C6C4] px-1.5 py-1 text-[10.5px]"
                />
                <div className="flex gap-1">
                  <input
                    type="text"
                    value={newRef}
                    onChange={(e) => setNewRef(e.target.value)}
                    placeholder={`${activeSheet.name}!${formatRangeA1(selection)}`}
                    className="min-w-0 flex-1 rounded border border-[#C8C6C4] px-1.5 py-1 font-mono text-[10px]"
                  />
                  <button
                    type="button"
                    onClick={() => {
                      const ref =
                        newRef.trim() || `${activeSheet.name}!${formatRangeA1(selection)}`;
                      const ok = addNamedRange({ name: newName, formula: ref });
                      if (!ok) {
                        setNameError('Invalid or duplicate name.');
                        return;
                      }
                      setNewName('');
                      setNewRef('');
                      setNameError(null);
                    }}
                    className="rounded bg-[#217346] px-2 py-1 text-[10px] font-medium text-white hover:bg-[#185A36]"
                  >
                    Add
                  </button>
                </div>
                {nameError && <p className="text-[10px] text-[#A4262C]">{nameError}</p>}
              </div>
            </div>

            {session && session.circularRefs.length > 0 && (
              <div className="rounded border border-[#A4262C]/40 bg-[#FDE7E9]/60 p-2">
                <div className="mb-1 flex items-center gap-1 text-[10px] font-semibold uppercase tracking-wide text-[#A4262C]">
                  <AlertTriangle className="h-3 w-3 shrink-0" />
                  <span>Circular Refs ({session.circularRefs.length})</span>
                </div>
                <ul className="space-y-0.5 font-mono text-[10px] text-[#7A1C21]">
                  {session.circularRefs.slice(0, 8).map((ref) => (
                    <li key={ref}>• {ref}</li>
                  ))}
                </ul>
              </div>
            )}

            <div className="rounded border border-[#D2D0CE] bg-white p-2.5">
              <div className="mb-1.5 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                Workbook Info
              </div>
              <dl className="space-y-0.5 text-[10.5px]">
                <div className="flex justify-between gap-2">
                  <dt className="text-[#605E5C]">File</dt>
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
                <div className="flex justify-between gap-2">
                  <dt className="text-[#605E5C]">Cells / Formulas</dt>
                  <dd className="tabular-nums">
                    {activeCellCount} / {session?.formulaCount ?? 0}
                  </dd>
                </div>
                {hasUsed && activeBounds && (
                  <div className="flex justify-between gap-2">
                    <dt className="text-[#605E5C]">Used range</dt>
                    <dd className="tabular-nums">
                      {activeBounds.maxRow + 1}×{activeBounds.maxCol + 1}
                    </dd>
                  </div>
                )}
              </dl>

              <div className="mt-2 flex items-center justify-between border-t border-[#EDEBE9] pt-1.5">
                <span className="text-[10px] font-semibold uppercase text-[#605E5C]">
                  Sheets ({workbook.sheets.length})
                </span>
                <button
                  type="button"
                  onClick={() => addWorksheet()}
                  className="inline-flex items-center gap-0.5 rounded px-1 py-0.5 text-[10px] text-[#217346] hover:bg-[#E7F2EB]"
                >
                  <Plus className="h-3 w-3" />
                  Add
                </button>
              </div>
              <div className="mt-1 space-y-0.5">
                {workbook.sheets.map((ws) => (
                  <button
                    key={ws.id}
                    type="button"
                    onClick={() => setActiveSheet(ws.id)}
                    className={`flex w-full items-center justify-between rounded px-1.5 py-0.5 text-left text-[10.5px] ${
                      ws.id === session?.activeSheetId
                        ? 'bg-[#E7F2EB] font-semibold text-[#185A36]'
                        : 'hover:bg-[#F3F2F1]'
                    }`}
                  >
                    <span className="truncate">{ws.name}</span>
                    <span className="text-[9.5px] text-[#605E5C] tabular-nums">
                      {getWorksheetUsedBounds(ws).cellCount}
                    </span>
                  </button>
                ))}
              </div>
            </div>

            <div className="rounded border border-[#D2D0CE] bg-white p-2.5">
              <div className="mb-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                View Options
              </div>
              <div className="space-y-1 text-[10.5px]">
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
                  <span>Headings</span>
                  <input
                    type="checkbox"
                    checked={showHeadings}
                    onChange={() => toggleSheetViewOption('showHeadings')}
                    className="accent-[#217346]"
                  />
                </label>
              </div>
            </div>

            {workbook.warnings.length > 0 && (
              <div className="rounded border border-[#D97706]/40 bg-[#FFFBEB] p-2">
                <div className="mb-1 text-[10px] font-semibold uppercase tracking-wide text-[#92400E]">
                  Import Notices ({workbook.warnings.length})
                </div>
                <ul className="space-y-0.5 text-[10px] text-[#78350F]">
                  {workbook.warnings.slice(0, 6).map((w, i) => (
                    <li key={i}>• {w}</li>
                  ))}
                </ul>
              </div>
            )}
          </>
        )}
      </div>
    </aside>
  );
}
