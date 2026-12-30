import { forwardRef, useLayoutEffect, useState, type ReactNode } from 'react';
import { createPortal } from 'react-dom';
import { Check, ChevronDown, ChevronUp } from 'lucide-react';
import type { ShellThemeClasses } from '@/utils/shellTheme';

export type UnifiedRibbonTabId = 'home' | 'tools' | 'view';

export const UNIFIED_RIBBON_TABS: ReadonlyArray<{ id: UnifiedRibbonTabId; label: string }> = [
  { id: 'home', label: 'Home' },
  { id: 'tools', label: 'Tools' },
  { id: 'view', label: 'View' },
];

export interface RibbonTabStripProps {
  theme: ShellThemeClasses;
  activeTab: UnifiedRibbonTabId;
  showRibbon: boolean;
  disabled?: boolean;
  onFileClick: () => void;
  onTabClick: (tab: UnifiedRibbonTabId) => void;
  onToggleCollapse: () => void;
  rightSlot?: ReactNode;
  testIdPrefix?: string;
}

export function RibbonTabStrip({
  theme,
  activeTab,
  showRibbon,
  disabled = false,
  onFileClick,
  onTabClick,
  onToggleCollapse,
  rightSlot,
  testIdPrefix,
}: RibbonTabStripProps) {
  return (
    <div
      className={`flex h-[28px] items-end gap-0.5 px-1 text-[12px] text-white transition-colors ${theme.barBg}`}
      role="tablist"
      aria-label="Ribbon tabs"
    >
      <button
        type="button"
        data-testid={testIdPrefix ? `${testIdPrefix}-tab-file` : undefined}
        onClick={onFileClick}
        className={`mr-1 flex h-[24px] items-center rounded-t-[2px] px-3.5 text-[11.5px] font-medium text-white transition-colors ${theme.fileBtn}`}
      >
        File
      </button>

      {UNIFIED_RIBBON_TABS.map((tab) => {
        const isActive = !disabled && showRibbon && activeTab === tab.id;
        return (
          <button
            key={tab.id}
            type="button"
            role="tab"
            aria-selected={isActive}
            disabled={disabled}
            data-testid={testIdPrefix ? `${testIdPrefix}-tab-${tab.id}` : undefined}
            onClick={() => onTabClick(tab.id)}
            onDoubleClick={() => {
              if (!disabled) onToggleCollapse();
            }}
            className={`flex h-[24px] items-center rounded-t-[2px] px-3.5 text-[11.5px] whitespace-nowrap transition-colors ${
              disabled
                ? 'cursor-not-allowed text-white/45'
                : isActive
                  ? `bg-[#F3F2F1] font-semibold ${theme.activeTabText}`
                  : 'text-white/95 hover:bg-white/15'
            }`}
          >
            {tab.label}
          </button>
        );
      })}

      <div className="ml-auto flex h-full items-center gap-1.5 pr-1">
        {rightSlot}
        <button
          type="button"
          onClick={onToggleCollapse}
          disabled={disabled}
          aria-label={showRibbon ? 'Collapse Ribbon' : 'Expand Ribbon'}
          title={showRibbon ? 'Collapse Ribbon' : 'Expand Ribbon'}
          className="flex h-5 w-5 items-center justify-center rounded-[2px] text-white/85 transition-colors hover:bg-white/15 hover:text-white disabled:cursor-not-allowed disabled:opacity-40"
        >
          {showRibbon ? (
            <ChevronUp className="h-3.5 w-3.5" />
          ) : (
            <ChevronDown className="h-3.5 w-3.5" />
          )}
        </button>
      </div>
    </div>
  );
}

export interface RibbonBodyProps {
  children: ReactNode;
  disabled?: boolean;
  className?: string;
}

export function RibbonBody({ children, disabled = false, className = '' }: RibbonBodyProps) {
  return (
    <div
      className={`flex h-[92px] items-stretch gap-1.5 overflow-x-auto bg-[#F3F2F1] px-2 py-1 text-[#201F1E] ${
        disabled ? 'pointer-events-none opacity-45 grayscale' : ''
      } ${className}`}
    >
      {children}
    </div>
  );
}

export interface RibbonGroupProps {
  title: string;
  children: ReactNode;
  className?: string;
}

export function RibbonGroup({ title, children, className = '' }: RibbonGroupProps) {
  return (
    <div
      className={`flex shrink-0 flex-col justify-between border-r border-[#D2D0CE] pr-1.5 last:border-r-0 ${className}`}
    >
      <div className="flex flex-1 items-center gap-0.5">{children}</div>
      <div className="mt-0.5 text-center text-[10px] leading-none whitespace-nowrap text-[#605E5C]">
        {title}
      </div>
    </div>
  );
}

export interface RibbonDividerProps {
  className?: string;
}

export function RibbonDivider({ className = '' }: RibbonDividerProps) {
  return <div className={`mx-0.5 h-4 w-px shrink-0 bg-[#D2D0CE] ${className}`} />;
}

export interface RibbonLargeButtonProps {
  theme: ShellThemeClasses;
  icon: ReactNode;
  label: ReactNode;
  title?: string;
  active?: boolean;
  disabled?: boolean;
  compact?: boolean;
  dataTrigger?: boolean;
  testId?: string;
  onClick: (el: HTMLButtonElement) => void;
}

export function RibbonLargeButton({
  theme,
  icon,
  label,
  title,
  active = false,
  disabled = false,
  compact = false,
  dataTrigger = false,
  testId,
  onClick,
}: RibbonLargeButtonProps) {
  return (
    <button
      type="button"
      data-ribbon-trigger={dataTrigger ? 'true' : undefined}
      data-testid={testId}
      disabled={disabled}
      title={title}
      onClick={(e) => onClick(e.currentTarget)}
      className={`flex h-[58px] shrink-0 flex-col items-center justify-center gap-0.5 rounded-[3px] px-1.5 py-1 text-[10.5px] leading-tight transition-colors ${
        compact ? 'min-w-[38px]' : 'min-w-[44px]'
      } ${
        disabled
          ? 'cursor-not-allowed text-[#A19F9D] opacity-45'
          : active
            ? theme.btnActive
            : `text-[#323130] ${theme.btnHover}`
      }`}
    >
      <span className="flex h-5 w-5 items-center justify-center">{icon}</span>
      <span className="text-center whitespace-nowrap">{label}</span>
    </button>
  );
}

export interface RibbonMiniButtonProps {
  theme: ShellThemeClasses;
  icon: ReactNode;
  label: ReactNode;
  title?: string;
  active?: boolean;
  disabled?: boolean;
  dataTrigger?: boolean;
  testId?: string;
  className?: string;
  onClick: (el: HTMLButtonElement) => void;
}

export function RibbonMiniButton({
  theme,
  icon,
  label,
  title,
  active = false,
  disabled = false,
  dataTrigger = false,
  testId,
  className = '',
  onClick,
}: RibbonMiniButtonProps) {
  return (
    <button
      type="button"
      data-ribbon-trigger={dataTrigger ? 'true' : undefined}
      data-testid={testId}
      disabled={disabled}
      title={title}
      onClick={(e) => onClick(e.currentTarget)}
      className={`flex h-[19px] items-center gap-1 rounded-[3px] px-1.5 text-[10.5px] leading-none whitespace-nowrap transition-colors ${
        disabled
          ? 'cursor-not-allowed text-[#A19F9D] opacity-45'
          : active
            ? theme.btnActive
            : `text-[#323130] ${theme.btnHover}`
      } ${className}`}
    >
      <span className="flex h-3.5 w-3.5 shrink-0 items-center justify-center">{icon}</span>
      <span>{label}</span>
    </button>
  );
}

export interface RibbonSmallButtonProps {
  theme: ShellThemeClasses;
  title?: string;
  active?: boolean;
  disabled?: boolean;
  dataTrigger?: boolean;
  testId?: string;
  className?: string;
  onMouseDown?: (e: React.MouseEvent<HTMLButtonElement>) => void;
  onClick: (el: HTMLButtonElement) => void;
  children: ReactNode;
}

export function RibbonSmallButton({
  theme,
  title,
  active = false,
  disabled = false,
  dataTrigger = false,
  testId,
  className = '',
  onMouseDown,
  onClick,
  children,
}: RibbonSmallButtonProps) {
  return (
    <button
      type="button"
      data-ribbon-trigger={dataTrigger ? 'true' : undefined}
      data-testid={testId}
      disabled={disabled}
      title={title}
      onMouseDown={onMouseDown}
      onClick={(e) => onClick(e.currentTarget)}
      className={`flex h-[22px] min-w-[22px] items-center justify-center gap-0.5 rounded-[3px] px-1 text-[11px] leading-none transition-colors ${
        disabled
          ? 'cursor-not-allowed text-[#A19F9D] opacity-45'
          : active
            ? theme.btnActive
            : `text-[#323130] ${theme.btnHover}`
      } ${className}`}
    >
      {children}
    </button>
  );
}

export interface RibbonColorButtonProps {
  theme: ShellThemeClasses;
  icon: ReactNode;
  color: string | null;
  title?: string;
  active?: boolean;
  disabled?: boolean;
  dataTextFormatControl?: boolean;
  testId?: string;
  onMouseDown?: (e: React.MouseEvent<HTMLButtonElement>) => void;
  onClick: (el: HTMLButtonElement) => void;
}

export function RibbonColorButton({
  theme,
  icon,
  color,
  title,
  active = false,
  disabled = false,
  dataTextFormatControl = false,
  testId,
  onMouseDown,
  onClick,
}: RibbonColorButtonProps) {
  return (
    <button
      type="button"
      data-ribbon-trigger="true"
      data-text-format-control={dataTextFormatControl ? 'true' : undefined}
      data-testid={testId}
      disabled={disabled}
      title={title}
      onMouseDown={onMouseDown}
      onClick={(e) => onClick(e.currentTarget)}
      className={`flex h-[22px] items-center gap-0.5 rounded-[3px] px-1 transition-colors ${
        disabled
          ? 'cursor-not-allowed text-[#A19F9D] opacity-45'
          : active
            ? theme.btnActive
            : `text-[#323130] ${theme.btnHover}`
      }`}
    >
      <span className="flex flex-col items-center justify-center leading-none">
        <span className="flex h-3.5 w-3.5 items-center justify-center">{icon}</span>
        {color === null ? (
          <span
            className="mt-[1px] block h-[3px] w-3.5 rounded-[1px] border border-[#8A8886] bg-white"
            style={{
              backgroundImage:
                'linear-gradient(135deg, transparent 35%, #B91C1C 35%, #B91C1C 65%, transparent 65%)',
            }}
          />
        ) : (
          <span
            className="mt-[1px] block h-[3px] w-3.5 rounded-[1px] border border-black/15"
            style={{ backgroundColor: color || 'transparent' }}
          />
        )}
      </span>
      <ChevronDown className="h-2.5 w-2.5 opacity-75" />
    </button>
  );
}

export interface RibbonShowToggleProps {
  theme: ShellThemeClasses;
  label: string;
  checked: boolean;
  icon?: ReactNode;
  title?: string;
  disabled?: boolean;
  testId?: string;
  onClick: () => void;
}

export function RibbonShowToggle({
  theme,
  label,
  checked,
  icon,
  title,
  disabled = false,
  testId,
  onClick,
}: RibbonShowToggleProps) {
  return (
    <button
      type="button"
      role="checkbox"
      aria-checked={checked}
      data-testid={testId}
      disabled={disabled}
      title={title ?? label}
      onClick={onClick}
      className={`flex h-[19px] items-center gap-1 rounded-[3px] px-1.5 text-[10.5px] leading-none whitespace-nowrap transition-colors ${
        disabled
          ? 'cursor-not-allowed text-[#A19F9D] opacity-45'
          : checked
            ? theme.btnActive
            : `text-[#323130] ${theme.btnHover}`
      }`}
    >
      <span
        className={`flex h-3 w-3 shrink-0 items-center justify-center rounded-[2px] border ${
          checked
            ? `${theme.accentBorder} bg-white`
            : 'border-[#8A8886] bg-white'
        }`}
      >
        {checked && <Check className={`h-2.5 w-2.5 stroke-[2.5] ${theme.accentIcon}`} />}
      </span>
      {icon && <span className="flex h-3 w-3 shrink-0 items-center justify-center opacity-80">{icon}</span>}
      <span>{label}</span>
    </button>
  );
}

export interface RibbonPopoverProps {
  anchorRect: DOMRect;
  width?: number;
  maxHeight?: number;
  testId?: string;
  className?: string;
  children: ReactNode;
}

export const RibbonPopover = forwardRef<HTMLDivElement, RibbonPopoverProps>(
  function RibbonPopover(
    { anchorRect, width = 200, maxHeight, testId, className = '', children },
    ref,
  ) {
    const [pos, setPos] = useState<{ left: number; top: number }>(() => {
      const vw = typeof window !== 'undefined' ? window.innerWidth : 1280;
      const left = Math.max(8, Math.min(anchorRect.left, vw - width - 8));
      const top = anchorRect.bottom + 3;
      return { left, top };
    });

    useLayoutEffect(() => {
      const vw = window.innerWidth;
      const vh = window.innerHeight;
      const left = Math.max(8, Math.min(anchorRect.left, vw - width - 8));
      const estHeight = maxHeight ?? 320;
      let top = anchorRect.bottom + 3;
      if (top + estHeight > vh - 8 && anchorRect.top > estHeight) {
        top = Math.max(8, anchorRect.top - estHeight - 3);
      } else {
        top = Math.min(top, Math.max(8, vh - 120));
      }
      setPos({ left, top });
    }, [anchorRect, width, maxHeight]);

    if (typeof document === 'undefined') return null;

    return createPortal(
      <div
        ref={ref}
        data-testid={testId}
        style={{
          position: 'fixed',
          left: pos.left,
          top: pos.top,
          width,
          maxHeight: maxHeight ?? 'calc(100vh - 16px)',
          zIndex: 9999,
        }}
        className={`overflow-y-auto rounded border border-[#C8C6C4] bg-white text-[11px] text-[#201F1E] shadow-xl ${className}`}
      >
        {children}
      </div>,
      document.body,
    );
  },
);
