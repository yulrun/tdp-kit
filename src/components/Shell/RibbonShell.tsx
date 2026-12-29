import { Ribbon } from '@/components/Shell/Ribbon';
import { SheetRibbon } from '@/components/Sheets/SheetRibbon';
import { useSheetStore } from '@/store/useSheetStore';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';

export function RibbonShell() {
  const activeMode = useWorkspaceStore((s) => s.activeMode);
  const hasOpenWorkbook = useSheetStore((s) => s.hasOpenWorkbook);

  if (hasOpenWorkbook && activeMode === 'sheet') {
    return <SheetRibbon />;
  }

  return <Ribbon />;
}
