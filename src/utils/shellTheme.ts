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
}

export const SHELL_THEME_CLASSES: Record<ShellThemeKind, ShellThemeClasses> = {
  neutral: {
    barBg: 'bg-[#3B3A39]',
    fileBtn: 'bg-[#292827] hover:bg-[#1F1E1D]',
    activeNavBg: 'bg-[#292827]',
    activeTabText: 'text-[#323130]',
  },
  visio: {
    barBg: 'bg-[#2B579A]',
    fileBtn: 'bg-[#1E447E] hover:bg-[#163667]',
    activeNavBg: 'bg-[#1E447E]',
    activeTabText: 'text-[#2B579A]',
  },
  sheet: {
    barBg: 'bg-[#217346]',
    fileBtn: 'bg-[#185A36] hover:bg-[#124529]',
    activeNavBg: 'bg-[#185A36]',
    activeTabText: 'text-[#185A36]',
  },
};
