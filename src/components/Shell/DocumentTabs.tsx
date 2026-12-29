import { useEffect, useRef, useState } from 'react';
import { FilePlus2, FileSpreadsheet, Plus, X } from 'lucide-react';
import { useEditorStore } from '@/store/useEditorStore';
import { useSheetStore } from '@/store/useSheetStore';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';

export function DocumentTabs() {
  const openDocuments = useEditorStore((s) => s.openDocuments);
  const activeDocumentId = useEditorStore((s) => s.activeDocumentId);
  const doc = useEditorStore((s) => s.doc);
  const hasUnsavedChanges = useEditorStore((s) => s.hasUnsavedChanges);
  const requestCloseDocument = useEditorStore((s) => s.requestCloseDocument);

  const openWorkbooks = useSheetStore((s) => s.openWorkbooks);
  const activeWorkbookId = useSheetStore((s) => s.activeWorkbookId);
  const requestCloseWorkbook = useSheetStore((s) => s.requestCloseWorkbook);

  const tabOrder = useWorkspaceStore((s) => s.tabOrder);
  const activeMode = useWorkspaceStore((s) => s.activeMode);
  const activateVisioDocument = useWorkspaceStore((s) => s.activateVisioDocument);
  const activateSheetWorkbook = useWorkspaceStore((s) => s.activateSheetWorkbook);
  const createNewVisioDocument = useWorkspaceStore((s) => s.createNewVisioDocument);
  const createNewSpreadsheet = useWorkspaceStore((s) => s.createNewSpreadsheet);

  const [menuPos, setMenuPos] = useState<{ top: number; left: number } | null>(null);
  const plusBtnRef = useRef<HTMLButtonElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!menuPos) return;
    const handlePointerDown = (e: MouseEvent) => {
      const target = e.target as Node | null;
      if (
        menuRef.current?.contains(target) ||
        plusBtnRef.current?.contains(target)
      ) {
        return;
      }
      setMenuPos(null);
    };
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setMenuPos(null);
    };
    window.addEventListener('mousedown', handlePointerDown);
    window.addEventListener('keydown', handleKeyDown);
    return () => {
      window.removeEventListener('mousedown', handlePointerDown);
      window.removeEventListener('keydown', handleKeyDown);
    };
  }, [menuPos]);

  if (tabOrder.length === 0) {
    return null;
  }

  const toggleNewMenu = () => {
    if (menuPos) {
      setMenuPos(null);
      return;
    }
    const rect = plusBtnRef.current?.getBoundingClientRect();
    if (!rect) return;
    const left = Math.min(rect.left, Math.max(8, window.innerWidth - 196));
    setMenuPos({ top: rect.bottom + 2, left });
  };

  return (
    <div
      role="tablist"
      aria-label="Open Documents"
      className="no-print flex h-[30px] shrink-0 items-end gap-0.5 overflow-x-auto overflow-y-hidden border-b border-[#D2D0CE] bg-[#E8E6E4] px-1 pt-[3px] select-none"
    >
      {tabOrder.map((ref) => {
        if (ref.kind === 'visio') {
          const session = openDocuments.find((d) => d.id === ref.id);
          if (!session) return null;
          const isCurrentVisio = session.id === activeDocumentId;
          const isActive = activeMode === 'visio' && isCurrentVisio;
          const sessionDoc = isCurrentVisio ? doc : session.doc;
          const isDirty = isCurrentVisio ? hasUnsavedChanges : session.hasUnsavedChanges;
          const fileName = sessionDoc.metadata.fileName;

          return (
            <div
              key={`visio:${session.id}`}
              role="tab"
              tabIndex={0}
              aria-selected={isActive}
              title={`${fileName}${isDirty ? ' (unsaved changes)' : ''}`}
              onClick={() => {
                if (!isActive) activateVisioDocument(session.id);
              }}
              onAuxClick={(e) => {
                if (e.button === 1) {
                  e.preventDefault();
                  requestCloseDocument(session.id);
                }
              }}
              onKeyDown={(e) => {
                if (e.key === 'Enter' || e.key === ' ') {
                  e.preventDefault();
                  if (!isActive) activateVisioDocument(session.id);
                }
              }}
              className={`group relative flex h-[26px] max-w-[210px] min-w-[110px] shrink-0 cursor-pointer items-center gap-1.5 rounded-t-[4px] border-x border-t px-2 text-[11px] transition-colors ${
                isActive
                  ? 'z-10 border-[#D2D0CE] border-t-[#2B579A] bg-white font-semibold text-[#201F1E] shadow-[0_-1px_0_0_#2B579A_inset]'
                  : 'border-transparent bg-[#DFDDDB]/80 text-[#605E5C] hover:border-[#D2D0CE] hover:bg-[#F3F2F1] hover:text-[#201F1E]'
              }`}
            >
              <img
                src="/assets/icons/icon-32.png"
                alt=""
                width={14}
                height={14}
                draggable={false}
                className="h-3.5 w-3.5 shrink-0 rounded-[2px] object-contain"
              />
              <span className="min-w-0 flex-1 truncate">
                {fileName}
                {isDirty ? ' *' : ''}
              </span>
              <button
                type="button"
                title={`Close ${fileName}`}
                aria-label={`Close ${fileName}`}
                onClick={(e) => {
                  e.stopPropagation();
                  requestCloseDocument(session.id);
                }}
                className={`flex h-4 w-4 shrink-0 items-center justify-center rounded-[2px] transition-colors ${
                  isActive
                    ? 'text-[#605E5C] hover:bg-[#FDE7E9] hover:text-[#A4262C]'
                    : 'text-[#605E5C]/80 opacity-75 hover:bg-[#FDE7E9] hover:text-[#A4262C] group-hover:opacity-100'
                }`}
              >
                <X className="h-3 w-3" />
              </button>
            </div>
          );
        }

        const wbSession = openWorkbooks.find((w) => w.id === ref.id);
        if (!wbSession) return null;
        const isActive = activeMode === 'sheet' && wbSession.id === activeWorkbookId;
        const isDirty = wbSession.hasUnsavedChanges;
        const fileName = wbSession.workbook.metadata.fileName;

        return (
          <div
            key={`sheet:${wbSession.id}`}
            role="tab"
            tabIndex={0}
            aria-selected={isActive}
            title={`${fileName}${isDirty ? ' (unsaved changes)' : ''}`}
            onClick={() => {
              if (!isActive) activateSheetWorkbook(wbSession.id);
            }}
            onAuxClick={(e) => {
              if (e.button === 1) {
                e.preventDefault();
                requestCloseWorkbook(wbSession.id);
              }
            }}
            onKeyDown={(e) => {
              if (e.key === 'Enter' || e.key === ' ') {
                e.preventDefault();
                if (!isActive) activateSheetWorkbook(wbSession.id);
              }
            }}
            className={`group relative flex h-[26px] max-w-[210px] min-w-[110px] shrink-0 cursor-pointer items-center gap-1.5 rounded-t-[4px] border-x border-t px-2 text-[11px] transition-colors ${
              isActive
                ? 'z-10 border-[#D2D0CE] border-t-[#217346] bg-white font-semibold text-[#201F1E] shadow-[0_-1px_0_0_#217346_inset]'
                : 'border-transparent bg-[#DFDDDB]/80 text-[#605E5C] hover:border-[#D2D0CE] hover:bg-[#F3F2F1] hover:text-[#201F1E]'
            }`}
          >
            <FileSpreadsheet className="h-3.5 w-3.5 shrink-0 text-[#217346]" />
            <span className="min-w-0 flex-1 truncate">
              {fileName}
              {isDirty ? ' *' : ''}
            </span>
            <button
              type="button"
              title={`Close ${fileName}`}
              aria-label={`Close ${fileName}`}
              onClick={(e) => {
                e.stopPropagation();
                requestCloseWorkbook(wbSession.id);
              }}
              className={`flex h-4 w-4 shrink-0 items-center justify-center rounded-[2px] transition-colors ${
                isActive
                  ? 'text-[#605E5C] hover:bg-[#FDE7E9] hover:text-[#A4262C]'
                  : 'text-[#605E5C]/80 opacity-75 hover:bg-[#FDE7E9] hover:text-[#A4262C] group-hover:opacity-100'
              }`}
            >
              <X className="h-3 w-3" />
            </button>
          </div>
        );
      })}

      <button
        ref={plusBtnRef}
        type="button"
        title="New Document"
        aria-label="New Document"
        aria-haspopup="menu"
        aria-expanded={menuPos !== null}
        onClick={toggleNewMenu}
        className="mb-0.5 ml-0.5 flex h-5 w-5 shrink-0 items-center justify-center rounded-[3px] text-[#605E5C] transition-colors hover:bg-[#D2D0CE]/70 hover:text-[#201F1E]"
      >
        <Plus className="h-3.5 w-3.5" />
      </button>

      {menuPos && (
        <div
          ref={menuRef}
          role="menu"
          style={{ top: menuPos.top, left: menuPos.left }}
          className="fixed z-50 w-48 overflow-hidden rounded border border-[#C8C6C4] bg-white py-1 text-[11px] text-[#201F1E] shadow-lg"
        >
          <button
            type="button"
            role="menuitem"
            onClick={() => {
              setMenuPos(null);
              createNewVisioDocument('blank');
            }}
            className="flex w-full items-center gap-2 px-3 py-1.5 text-left hover:bg-[#E1ECFA] hover:text-[#2B579A]"
          >
            <FilePlus2 className="h-3.5 w-3.5 text-[#2B579A]" />
            <span>New Visio Drawing</span>
          </button>
          <button
            type="button"
            role="menuitem"
            onClick={() => {
              setMenuPos(null);
              createNewSpreadsheet();
            }}
            className="flex w-full items-center gap-2 px-3 py-1.5 text-left hover:bg-[#E7F2EB] hover:text-[#185A36]"
          >
            <FileSpreadsheet className="h-3.5 w-3.5 text-[#217346]" />
            <span>New Spreadsheet</span>
          </button>
        </div>
      )}
    </div>
  );
}
