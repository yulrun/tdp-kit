import type { DocumentToolMode } from '@/utils/fileClassification';
import type { WorkspaceLayoutMode } from '@/store/useWorkspaceStore';

export type ShellThemeKind = 'neutral' | 'visio' | 'sheet';

export interface ResolveShellThemeInput {
  hasOpenVisio: boolean;
  hasOpenWorkbook: boolean;
  activeMode: DocumentToolMode;
  layoutMode: WorkspaceLayoutMode;
}

export function resolveShellTheme({
  hasOpenVisio,
  hasOpenWorkbook,
  activeMode,
  layoutMode,
}: ResolveShellThemeInput): ShellThemeKind {
  if ((!hasOpenVisio && !hasOpenWorkbook) || layoutMode === 'split') {
    return 'neutral';
  }
  if (hasOpenWorkbook && activeMode === 'sheet') {
    return 'sheet';
  }
  if (hasOpenVisio) {
    return 'visio';
  }
  return hasOpenWorkbook ? 'sheet' : 'neutral';
}

export interface ShellThemeClasses {
  barBg: string;
  fileBtn: string;
  activeNavBg: string;
  activeTabText: string;
  btnHover: string;
  btnActive: string;
  accentText: string;
  accentIcon: string;
  accentBorder: string;
  dropdownActive: string;
  collapseBtnHover: string;
}

export const SHELL_THEME_CLASSES: Record<ShellThemeKind, ShellThemeClasses> = {
  neutral: {
    barBg: 'bg-[#3B3A39]',
    fileBtn: 'bg-[#292827] hover:bg-[#1F1E1D]',
    activeNavBg: 'bg-[#292827]',
    activeTabText: 'text-[#323130]',
    btnHover: 'hover:bg-[#E1DFDD]',
    btnActive: 'bg-[#E1DFDD] text-[#201F1E] ring-1 ring-[#8A8886]/60',
    accentText: 'text-[#323130]',
    accentIcon: 'text-[#484644]',
    accentBorder: 'border-[#484644]',
    dropdownActive: 'bg-[#EDEBE9] text-[#201F1E]',
    collapseBtnHover: 'hover:border-[#605E5C] hover:bg-[#EDEBE9] hover:text-[#201F1E]',
  },
  visio: {
    barBg: 'bg-[#2B579A]',
    fileBtn: 'bg-[#1E447E] hover:bg-[#163667]',
    activeNavBg: 'bg-[#1E447E]',
    activeTabText: 'text-[#2B579A]',
    btnHover: 'hover:bg-[#E1DFDD]',
    btnActive: 'bg-[#E1ECFA] text-[#2B579A] ring-1 ring-[#2B579A]/45',
    accentText: 'text-[#2B579A]',
    accentIcon: 'text-[#2B579A]',
    accentBorder: 'border-[#2B579A]',
    dropdownActive: 'bg-[#E1ECFA] text-[#2B579A]',
    collapseBtnHover: 'hover:border-[#2B579A]/50 hover:bg-[#E1ECFA] hover:text-[#2B579A]',
  },
  sheet: {
    barBg: 'bg-[#217346]',
    fileBtn: 'bg-[#185A36] hover:bg-[#124529]',
    activeNavBg: 'bg-[#185A36]',
    activeTabText: 'text-[#185A36]',
    btnHover: 'hover:bg-[#E1DFDD]',
    btnActive: 'bg-[#D6EBDD] text-[#185A36] ring-1 ring-[#217346]/45',
    accentText: 'text-[#185A36]',
    accentIcon: 'text-[#217346]',
    accentBorder: 'border-[#217346]',
    dropdownActive: 'bg-[#E7F2EB] text-[#185A36]',
    collapseBtnHover: 'hover:border-[#217346]/50 hover:bg-[#E7F2EB] hover:text-[#185A36]',
  },
};
