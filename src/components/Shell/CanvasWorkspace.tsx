import { Viewport } from '@/components/Canvas/Viewport';
import { SheetWorkspace } from '@/components/Sheets/SheetWorkspace';
import { StartScreen } from '@/components/Shell/StartScreen';
import { useEditorStore } from '@/store/useEditorStore';
import { useSheetStore } from '@/store/useSheetStore';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';

export function CanvasWorkspace() {
  const hasOpenDocument = useEditorStore((s) => s.hasOpenDocument);
  const hasOpenWorkbook = useSheetStore((s) => s.hasOpenWorkbook);
  const activeMode = useWorkspaceStore((s) => s.activeMode);

  if (!hasOpenDocument && !hasOpenWorkbook) {
    return <StartScreen />;
  }

  if (hasOpenWorkbook && activeMode === 'sheet') {
    return <SheetWorkspace />;
  }

  return <Viewport />;
}
