import type { ReactNode } from 'react';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  Bold,
  ChevronDown,
  ChevronUp,
  ClipboardPaste,
  Columns3,
  Copy,
  FilePlus2,
  Filter,
  Grid3x3,
  Italic,
  LayoutPanelLeft,
  Merge,
  PaintBucket,
  Paintbrush,
  PanelRight,
  Percent,
  Plus,
  Printer,
  RefreshCw,
  Rows3,
  Scissors,
  Sigma,
  SortAsc,
  Table2,
  Underline,
  WrapText,
  ZoomIn,
} from 'lucide-react';
import { useEditorStore } from '@/store/useEditorStore';
import { useSheetStore } from '@/store/useSheetStore';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';
import type { SheetRibbonTabId } from '@/types/sheets';
import { SHELL_THEME_CLASSES, resolveShellTheme } from '@/utils/shellTheme';

const SHEET_TABS: Array<{ id: SheetRibbonTabId; label: string }> = [
  { id: 'home', label: 'Home' },
  { id: 'insert', label: 'Insert' },
  { id: 'pageLayout', label: 'Page Layout' },
  { id: 'formulas', label: 'Formulas' },
  { id: 'data', label: 'Data' },
  { id: 'review', label: 'Review' },
  { id: 'view', label: 'View' },
];

function RibbonGroup({
  label,
  children,
}: {
  label: string;
  children: ReactNode;
}) {
  return (
    <div className="flex shrink-0 flex-col justify-between border-r border-[#D2D0CE] pr-1 last:border-r-0">
      <div className="flex flex-1 items-center gap-0.5">{children}</div>
      <div className="pt-0.5 text-center text-[10px] leading-none text-[#605E5C]">
        {label}
      </div>
    </div>
  );
}

function RibbonLargeButton({
  icon,
  label,
  active,
  disabled,
  compact,
  title,
  onClick,
}: {
  icon: ReactNode;
  label: string;
  active?: boolean;
  disabled?: boolean;
  compact?: boolean;
  title?: string;
  onClick?: () => void;
}) {
  return (
    <button
      type="button"
      disabled={disabled}
      title={title ?? label}
      onClick={onClick}
      className={`flex flex-col items-center justify-center rounded border py-1 leading-tight transition-colors disabled:cursor-not-allowed disabled:opacity-40 ${
        compact
          ? 'h-[58px] min-w-[34px] px-0.5 text-[10px]'
          : 'h-[58px] min-w-[44px] px-1.5 text-[10.5px]'
      } ${
        active
          ? 'border-[#217346]/45 bg-[#D6EBDD] font-semibold text-[#185A36]'
          : 'border-transparent text-[#201F1E] hover:bg-[#E7F2EB]'
      }`}
    >
      {icon}
      <span className="mt-1 whitespace-nowrap">{label}</span>
    </button>
  );
}

function RibbonMiniButton({
  icon,
  label,
  active,
  disabled,
  title,
  onClick,
}: {
  icon: ReactNode;
  label: string;
  active?: boolean;
  disabled?: boolean;
  title?: string;
  onClick?: () => void;
}) {
  return (
    <button
      type="button"
      disabled={disabled}
      title={title ?? label}
      onClick={onClick}
      className={`flex items-center gap-1 rounded border px-1 py-0.5 text-[10px] leading-tight transition-colors disabled:cursor-not-allowed disabled:opacity-40 ${
        active
          ? 'border-[#217346]/45 bg-[#D6EBDD] font-medium text-[#185A36]'
          : 'border-transparent text-[#201F1E] hover:bg-[#E7F2EB]'
      }`}
    >
      {icon}
      <span className="whitespace-nowrap">{label}</span>
    </button>
  );
}

function RibbonSmallButton({
  icon,
  label,
  active,
  disabled,
  title,
  onClick,
}: {
  icon?: ReactNode;
  label?: string;
  active?: boolean;
  disabled?: boolean;
  title?: string;
  onClick?: () => void;
}) {
  return (
    <button
      type="button"
      disabled={disabled}
      title={title ?? label}
      onClick={onClick}
      className={`inline-flex h-[24px] items-center gap-1 rounded-[3px] px-1.5 text-[11px] transition-colors disabled:cursor-not-allowed disabled:opacity-45 ${
        active
          ? 'bg-[#D6EBDD] font-semibold text-[#185A36] ring-1 ring-[#217346]/40'
          : 'text-[#323130] hover:bg-[#E7F2EB]'
      }`}
    >
      {icon}
      {label && <span>{label}</span>}
    </button>
  );
}

export function SheetRibbon() {
  const hasOpenDocument = useEditorStore((s) => s.hasOpenDocument);
  const showRibbon = useEditorStore((s) => s.showRibbon);
  const toggleViewOption = useEditorStore((s) => s.toggleViewOption);
  const setShowBackstage = useEditorStore((s) => s.setShowBackstage);

  const hasOpenWorkbook = useSheetStore((s) => s.hasOpenWorkbook);
  const activeRibbonTab = useSheetStore((s) => s.activeRibbonTab);
  const setActiveRibbonTab = useSheetStore((s) => s.setActiveRibbonTab);
  const showFormulaBar = useSheetStore((s) => s.showFormulaBar);
  const showGridlines = useSheetStore((s) => s.showGridlines);
  const showHeadings = useSheetStore((s) => s.showHeadings);
  const toggleSheetViewOption = useSheetStore((s) => s.toggleSheetViewOption);
  const addWorksheet = useSheetStore((s) => s.addWorksheet);
  const recalculateWorkbook = useSheetStore((s) => s.recalculateWorkbook);
  const setZoom = useSheetStore((s) => s.setZoom);
  const zoom = useSheetStore((s) => s.zoom);
  const newWorkbook = useSheetStore((s) => s.newWorkbook);

  const activeMode = useWorkspaceStore((s) => s.activeMode);
  const layoutMode = useWorkspaceStore((s) => s.layoutMode);
  const showSheetInspectorPane = useWorkspaceStore((s) => s.showSheetInspectorPane);
  const toggleSheetInspectorPane = useWorkspaceStore((s) => s.toggleSheetInspectorPane);

  const shellTheme = resolveShellTheme({
    hasOpenVisio: hasOpenDocument,
    hasOpenWorkbook,
    activeMode,
    layoutMode,
  });
  const theme = SHELL_THEME_CLASSES[shellTheme];

  const handleTabClick = (tab: SheetRibbonTabId) => {
    setActiveRibbonTab(tab);
    if (!showRibbon) {
      toggleViewOption('showRibbon');
    }
  };

  return (
    <div className="no-print flex shrink-0 flex-col border-b border-[#D2D0CE] bg-[#F3F2F1] select-none">
      {/* Tab Strip */}
      <div className={`flex h-7 items-end justify-between ${theme.barBg} px-1 pt-0.5 text-[12px] transition-colors`}>
        <div className="flex items-end">
          <button
            type="button"
            onClick={() => setShowBackstage(true)}
            className={`mr-1 rounded-t ${theme.fileBtn} px-3.5 py-1 leading-none font-medium text-white transition-colors`}
          >
            File
          </button>

          {SHEET_TABS.map((tab) => {
            const isActive = showRibbon && activeRibbonTab === tab.id;
            return (
              <button
                key={tab.id}
                type="button"
                onClick={() => handleTabClick(tab.id)}
                onDoubleClick={() => toggleViewOption('showRibbon')}
                className={`px-3.5 py-1 leading-none transition-colors ${
                  isActive
                    ? `rounded-t bg-[#F3F2F1] font-semibold ${theme.activeTabText}`
                    : 'text-white/90 hover:bg-white/15'
                }`}
              >
                {tab.label}
              </button>
            );
          })}
        </div>

        <div className="ml-auto flex items-center gap-1.5">
          <button
            type="button"
            onClick={() => toggleViewOption('showRibbon')}
            title={showRibbon ? 'Collapse the Ribbon (Ctrl+F1)' : 'Expand the Ribbon (Ctrl+F1)'}
            aria-label={showRibbon ? 'Collapse the Ribbon' : 'Expand the Ribbon'}
            className="mb-0.5 flex h-5 w-6 items-center justify-center rounded text-white/85 transition-colors hover:bg-white/15 hover:text-white"
          >
            {showRibbon ? (
              <ChevronUp className="h-3.5 w-3.5" />
            ) : (
              <ChevronDown className="h-3.5 w-3.5" />
            )}
          </button>
        </div>
      </div>

      {/* Ribbon Content (90px to match Visio Ribbon height exactly) */}
      {showRibbon && (
        <div className="flex h-[90px] items-stretch gap-1 overflow-x-auto overflow-y-hidden bg-[#F3F2F1] px-1.5 py-1">
          {activeRibbonTab === 'home' && (
            <>
              <RibbonGroup label="Clipboard">
                <RibbonLargeButton
                  icon={<ClipboardPaste className="h-[18px] w-[18px]" />}
                  label="Paste"
                  compact
                  disabled
                  title="Paste (arrives in Stage 4 — MT4)"
                />
                <div className="flex flex-col justify-center gap-0.5">
                  <RibbonMiniButton
                    icon={<Scissors className="h-3 w-3" />}
                    label="Cut"
                    disabled
                    title="Cut (arrives in Stage 4 — MT4)"
                  />
                  <RibbonMiniButton
                    icon={<Copy className="h-3 w-3" />}
                    label="Copy"
                    disabled
                    title="Copy (arrives in Stage 4 — MT4)"
                  />
                  <RibbonMiniButton
                    icon={<Paintbrush className="h-3 w-3" />}
                    label="Painter"
                    disabled
                    title="Format Painter (arrives in Stage 5 — MT5)"
                  />
                </div>
              </RibbonGroup>

              <RibbonGroup label="Font">
                <div className="flex flex-col gap-1">
                  <div className="flex items-center gap-1">
                    <span className="inline-flex h-[22px] w-[96px] items-center rounded border border-[#C8C6C4] bg-white px-1.5 text-[10.5px] text-[#605E5C]">
                      Calibri
                    </span>
                    <span className="inline-flex h-[22px] w-[36px] items-center justify-center rounded border border-[#C8C6C4] bg-white text-[10.5px] text-[#605E5C]">
                      11
                    </span>
                  </div>
                  <div className="flex items-center gap-0.5">
                    <RibbonSmallButton icon={<Bold className="h-3.5 w-3.5" />} disabled title="Bold (MT5)" />
                    <RibbonSmallButton icon={<Italic className="h-3.5 w-3.5" />} disabled title="Italic (MT5)" />
                    <RibbonSmallButton icon={<Underline className="h-3.5 w-3.5" />} disabled title="Underline (MT5)" />
                    <RibbonSmallButton icon={<PaintBucket className="h-3.5 w-3.5" />} disabled title="Fill Color (MT5)" />
                  </div>
                </div>
              </RibbonGroup>

              <RibbonGroup label="Alignment">
                <div className="flex flex-col gap-1">
                  <div className="flex items-center gap-0.5">
                    <RibbonSmallButton icon={<AlignLeft className="h-3.5 w-3.5" />} disabled title="Align Left (MT5)" />
                    <RibbonSmallButton icon={<AlignCenter className="h-3.5 w-3.5" />} disabled title="Align Center (MT5)" />
                    <RibbonSmallButton icon={<AlignRight className="h-3.5 w-3.5" />} disabled title="Align Right (MT5)" />
                  </div>
                  <div className="flex items-center gap-1">
                    <RibbonSmallButton icon={<WrapText className="h-3.5 w-3.5" />} label="Wrap" disabled title="Wrap Text (MT5)" />
                    <RibbonSmallButton icon={<Merge className="h-3.5 w-3.5" />} label="Merge" disabled title="Merge & Center (MT5)" />
                  </div>
                </div>
              </RibbonGroup>

              <RibbonGroup label="Number">
                <div className="flex flex-col gap-1">
                  <span className="inline-flex h-[22px] w-[96px] items-center rounded border border-[#C8C6C4] bg-white px-1.5 text-[10.5px] text-[#605E5C]">
                    General
                  </span>
                  <div className="flex items-center gap-0.5">
                    <RibbonSmallButton label="$" disabled title="Currency Format (MT3/MT5)" />
                    <RibbonSmallButton icon={<Percent className="h-3.5 w-3.5" />} disabled title="Percentage Format (MT3/MT5)" />
                    <RibbonSmallButton label="," disabled title="Comma Style (MT3/MT5)" />
                  </div>
                </div>
              </RibbonGroup>

              <RibbonGroup label="Cells">
                <RibbonLargeButton
                  icon={<Plus className="h-5 w-5 text-[#217346]" />}
                  label="Add Sheet"
                  title="Add a new worksheet tab"
                  onClick={() => addWorksheet()}
                />
                <RibbonLargeButton
                  icon={<FilePlus2 className="h-5 w-5 text-[#217346]" />}
                  label="New Book"
                  title="Create a new blank workbook"
                  onClick={() => newWorkbook()}
                />
              </RibbonGroup>

              <RibbonGroup label="Editing">
                <RibbonLargeButton
                  icon={<Sigma className="h-5 w-5 text-[#217346]" />}
                  label="AutoSum"
                  disabled
                  title="AutoSum (arrives in Stage 3/5)"
                />
              </RibbonGroup>
            </>
          )}

          {activeRibbonTab === 'insert' && (
            <>
              <RibbonGroup label="Tables">
                <RibbonLargeButton
                  icon={<Table2 className="h-5 w-5 text-[#217346]" />}
                  label="New Sheet"
                  onClick={() => addWorksheet()}
                />
              </RibbonGroup>
              <RibbonGroup label="Structure">
                <RibbonLargeButton
                  icon={<Rows3 className="h-5 w-5 text-[#605E5C]" />}
                  label="Insert Row"
                  disabled
                  title="Insert Row (arrives in Stage 4 — MT4)"
                />
                <RibbonLargeButton
                  icon={<Columns3 className="h-5 w-5 text-[#605E5C]" />}
                  label="Insert Col"
                  disabled
                  title="Insert Column (arrives in Stage 4 — MT4)"
                />
              </RibbonGroup>
            </>
          )}

          {activeRibbonTab === 'pageLayout' && (
            <>
              <RibbonGroup label="Sheet Options">
                <div className="flex flex-col gap-0.5">
                  <RibbonSmallButton
                    icon={<Grid3x3 className="h-3.5 w-3.5" />}
                    label="Gridlines"
                    active={showGridlines}
                    onClick={() => toggleSheetViewOption('showGridlines')}
                  />
                  <RibbonSmallButton
                    icon={<LayoutPanelLeft className="h-3.5 w-3.5" />}
                    label="Headings"
                    active={showHeadings}
                    onClick={() => toggleSheetViewOption('showHeadings')}
                  />
                </div>
              </RibbonGroup>
              <RibbonGroup label="Page Setup">
                <RibbonLargeButton
                  icon={<Printer className="h-5 w-5 text-[#605E5C]" />}
                  label="Print Setup"
                  disabled
                  title="Print Setup & PDF Export (arrives in Stage 6 — MT6)"
                />
              </RibbonGroup>
            </>
          )}

          {activeRibbonTab === 'formulas' && (
            <RibbonGroup label="Calculation">
              <RibbonLargeButton
                icon={<RefreshCw className="h-5 w-5 text-[#217346]" />}
                label="Recalculate"
                title="Recalculate all formulas in the active workbook"
                onClick={() => recalculateWorkbook()}
              />
            </RibbonGroup>
          )}

          {activeRibbonTab === 'data' && (
            <RibbonGroup label="Sort & Filter">
              <RibbonLargeButton
                icon={<SortAsc className="h-5 w-5 text-[#605E5C]" />}
                label="Sort"
                disabled
                title="Sort & AutoFilter arrive in Stage 5 (MT5)"
              />
              <RibbonLargeButton
                icon={<Filter className="h-5 w-5 text-[#605E5C]" />}
                label="Filter"
                disabled
                title="AutoFilter arrives in Stage 5 (MT5)"
              />
            </RibbonGroup>
          )}

          {activeRibbonTab === 'review' && (
            <RibbonGroup label="Workbook">
              <RibbonLargeButton
                icon={<PanelRight className="h-5 w-5 text-[#217346]" />}
                label="Details"
                active={showSheetInspectorPane}
                onClick={toggleSheetInspectorPane}
              />
            </RibbonGroup>
          )}

          {activeRibbonTab === 'view' && (
            <>
              <RibbonGroup label="Show">
                <div className="flex flex-col gap-0.5">
                  <RibbonSmallButton
                    icon={<Sigma className="h-3.5 w-3.5" />}
                    label="Formula Bar"
                    active={showFormulaBar}
                    onClick={() => toggleSheetViewOption('showFormulaBar')}
                  />
                  <RibbonSmallButton
                    icon={<Grid3x3 className="h-3.5 w-3.5" />}
                    label="Gridlines"
                    active={showGridlines}
                    onClick={() => toggleSheetViewOption('showGridlines')}
                  />
                  <RibbonSmallButton
                    icon={<LayoutPanelLeft className="h-3.5 w-3.5" />}
                    label="Headings"
                    active={showHeadings}
                    onClick={() => toggleSheetViewOption('showHeadings')}
                  />
                </div>
              </RibbonGroup>

              <RibbonGroup label="Zoom">
                <RibbonLargeButton
                  icon={<ZoomIn className="h-5 w-5 text-[#217346]" />}
                  label={`${Math.round(zoom * 100)}%`}
                  title="Reset zoom to 100%"
                  onClick={() => setZoom(1)}
                />
              </RibbonGroup>

              <RibbonGroup label="Task Panes">
                <RibbonLargeButton
                  icon={<PanelRight className="h-5 w-5 text-[#217346]" />}
                  label="Inspector"
                  active={showSheetInspectorPane}
                  onClick={toggleSheetInspectorPane}
                />
              </RibbonGroup>
            </>
          )}
        </div>
      )}
    </div>
  );
}
