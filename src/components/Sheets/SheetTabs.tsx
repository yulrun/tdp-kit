import { useEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  ChevronLeft,
  ChevronRight,
  Copy,
  List,
  MoreHorizontal,
  Palette,
  Pencil,
  Plus,
  Trash2,
} from 'lucide-react';
import type { SWorksheet } from '@/types/sheets';
import { SHEET_TEMPLATE_OPTIONS } from '@/core/sheets/sheetTemplates';
import { NewItemTemplateMenu } from '@/components/Shell/NewItemTemplateMenu';

const TAB_COLOR_SWATCHES = [
  '#217346',
  '#107C41',
  '#0078D4',
  '#5C2D91',
  '#D83B01',
  '#E81123',
  '#FFB900',
  '#605E5C',
];

export interface SheetTabsProps {
  sheets: SWorksheet[];
  activeSheetId: string;
  disabledSheetId?: string;
  onSelectSheet: (sheetId: string) => void;
  onAddSheet: (templateId?: string) => void;
  onRenameSheet: (sheetId: string, nextName: string) => void;
  onDuplicateSheet: (sheetId: string) => void;
  onDeleteSheet: (sheetId: string) => void;
  onReorderSheet: (sheetId: string, toIndex: number) => void;
  onSetTabColor: (sheetId: string, color: string | undefined) => void;
}

export function SheetTabs({
  sheets,
  activeSheetId,
  disabledSheetId,
  onSelectSheet,
  onAddSheet,
  onRenameSheet,
  onDuplicateSheet,
  onDeleteSheet,
  onReorderSheet,
  onSetTabColor,
}: SheetTabsProps) {
  const scrollerRef = useRef<HTMLDivElement | null>(null);
  const menuRef = useRef<HTMLDivElement | null>(null);
  const listRef = useRef<HTMLDivElement | null>(null);
  const addButtonRef = useRef<HTMLButtonElement | null>(null);

  const [editingSheetId, setEditingSheetId] = useState<string | null>(null);
  const [editingName, setEditingName] = useState('');
  const [menuState, setMenuState] = useState<{ sheetId: string; x: number; y: number } | null>(null);
  const [showListMenu, setShowListMenu] = useState(false);
  const [addMenuRect, setAddMenuRect] = useState<DOMRect | null>(null);
  const [draggingId, setDraggingId] = useState<string | null>(null);
  const [dropTargetIdx, setDropTargetIdx] = useState<number | null>(null);

  const menuSheetId = menuState?.sheetId ?? null;

  useEffect(() => {
    const onDocClick = (e: MouseEvent) => {
      if (menuState && menuRef.current && !menuRef.current.contains(e.target as Node)) {
        setMenuState(null);
      }
      if (showListMenu && listRef.current && !listRef.current.contains(e.target as Node)) {
        setShowListMenu(false);
      }
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setMenuState(null);
        setShowListMenu(false);
      }
    };
    document.addEventListener('mousedown', onDocClick);
    document.addEventListener('keydown', onKeyDown);
    return () => {
      document.removeEventListener('mousedown', onDocClick);
      document.removeEventListener('keydown', onKeyDown);
    };
  }, [menuState, showListMenu]);

  const openMenuAt = (sheetId: string, x: number, y: number) => {
    const clampedX = Math.max(8, Math.min(x, window.innerWidth - 208));
    const clampedY = Math.max(12, Math.min(y, window.innerHeight - 12));
    setMenuState({ sheetId, x: clampedX, y: clampedY });
  };

  const startRename = (ws: SWorksheet) => {
    setMenuState(null);
    setEditingSheetId(ws.id);
    setEditingName(ws.name);
  };

  const commitRename = () => {
    if (editingSheetId && editingName.trim()) {
      onRenameSheet(editingSheetId, editingName.trim());
    }
    setEditingSheetId(null);
    setEditingName('');
  };

  const scrollTabs = (delta: number) => {
    scrollerRef.current?.scrollBy({ left: delta, behavior: 'smooth' });
  };

  const activeMenuSheet = sheets.find((s) => s.id === menuSheetId);

  return (
    <div className="no-print relative flex h-[30px] shrink-0 items-center gap-0.5 border-t border-[#D2D0CE] bg-[#F3F2F1] px-1.5 select-none">
      {/* Scroll Controls */}
      <button
        type="button"
        title="Scroll tabs left"
        aria-label="Scroll tabs left"
        onClick={() => scrollTabs(-140)}
        className="flex h-5 w-5 shrink-0 items-center justify-center rounded text-[#605E5C] hover:bg-[#E1DFDD] hover:text-[#201F1E]"
      >
        <ChevronLeft className="h-3.5 w-3.5" />
      </button>
      <button
        type="button"
        title="Scroll tabs right"
        aria-label="Scroll tabs right"
        onClick={() => scrollTabs(140)}
        className="flex h-5 w-5 shrink-0 items-center justify-center rounded text-[#605E5C] hover:bg-[#E1DFDD] hover:text-[#201F1E]"
      >
        <ChevronRight className="h-3.5 w-3.5" />
      </button>

      {/* Sheet List Dropdown */}
      <div className="relative" ref={listRef}>
        <button
          type="button"
          title="All sheets"
          aria-label="All sheets"
          onClick={() => setShowListMenu((v) => !v)}
          className="flex h-5 w-5 shrink-0 items-center justify-center rounded text-[#605E5C] hover:bg-[#E1DFDD] hover:text-[#201F1E]"
        >
          <List className="h-3.5 w-3.5" />
        </button>
        {showListMenu && (
          <div className="absolute bottom-[28px] left-0 z-50 min-w-[160px] max-w-[240px] rounded border border-[#C8C6C4] bg-white py-1 shadow-lg">
            {sheets.map((ws) => {
              const isDisabled = ws.id === disabledSheetId;
              return (
                <button
                  key={ws.id}
                  type="button"
                  disabled={isDisabled}
                  title={isDisabled ? `${ws.name} — Already open in other pane` : ws.name}
                  onClick={() => {
                    if (isDisabled) return;
                    onSelectSheet(ws.id);
                    setShowListMenu(false);
                  }}
                  className={`flex w-full items-center gap-2 px-2.5 py-1 text-left text-[11px] ${
                    isDisabled
                      ? 'cursor-not-allowed text-[#A19F9D] opacity-55'
                      : ws.id === activeSheetId
                        ? 'font-semibold text-[#185A36] hover:bg-[#E7F2EB]'
                        : 'text-[#323130] hover:bg-[#E7F2EB]'
                  }`}
                >
                  <span
                    className="h-2 w-2 shrink-0 rounded-full"
                    style={{ backgroundColor: ws.tabColor ?? '#C8C6C4' }}
                  />
                  <span className="min-w-0 flex-1 truncate">{ws.name}</span>
                  {isDisabled && (
                    <span className="shrink-0 text-[9.5px] text-[#8A8886]">
                      Open in other pane
                    </span>
                  )}
                </button>
              );
            })}
          </div>
        )}
      </div>

      {/* Add Sheet */}
      <button
        ref={addButtonRef}
        type="button"
        title="Add worksheet"
        aria-label="Add worksheet"
        aria-haspopup="menu"
        aria-expanded={Boolean(addMenuRect)}
        onClick={(e) => {
          setMenuState(null);
          setShowListMenu(false);
          if (addMenuRect) {
            setAddMenuRect(null);
          } else {
            setAddMenuRect(e.currentTarget.getBoundingClientRect());
          }
        }}
        className="mx-1 flex h-5 w-5 shrink-0 items-center justify-center rounded-full border border-[#C8C6C4] bg-white text-[#217346] transition-colors hover:border-[#217346] hover:bg-[#E7F2EB]"
      >
        <Plus className="h-3 w-3" />
      </button>

      <NewItemTemplateMenu
        open={Boolean(addMenuRect)}
        anchorRect={addMenuRect}
        anchorRef={addButtonRef}
        accent="excel"
        title="New Sheet"
        options={SHEET_TEMPLATE_OPTIONS}
        onSelect={(templateId) => onAddSheet(templateId)}
        onClose={() => setAddMenuRect(null)}
        testId="excel-new-sheet-menu"
      />

      {/* Tab Strip */}
      <div
        ref={scrollerRef}
        className="flex min-w-0 flex-1 items-end gap-0.5 overflow-x-auto overflow-y-hidden"
        onDragOver={(e) => {
          if (!draggingId) return;
          e.preventDefault();
        }}
        onDrop={() => {
          if (draggingId && dropTargetIdx !== null) {
            onReorderSheet(draggingId, dropTargetIdx);
          }
          setDraggingId(null);
          setDropTargetIdx(null);
        }}
      >
        {sheets.map((ws, idx) => {
          const isActive = ws.id === activeSheetId;
          const isDisabled = ws.id === disabledSheetId;
          const isEditing = editingSheetId === ws.id;
          const showDropBefore = draggingId !== null && dropTargetIdx === idx && draggingId !== ws.id;

          return (
            <div
              key={ws.id}
              draggable={!isEditing && !isDisabled}
              aria-disabled={isDisabled || undefined}
              title={isDisabled ? `${ws.name} — Already open in other pane` : undefined}
              onDragStart={(e) => {
                if (isDisabled) {
                  e.preventDefault();
                  return;
                }
                setDraggingId(ws.id);
                setMenuState(null);
                e.dataTransfer.effectAllowed = 'move';
                e.dataTransfer.setData('text/plain', ws.id);
              }}
              onDragOver={(e) => {
                if (!draggingId || draggingId === ws.id) return;
                e.preventDefault();
                const rect = e.currentTarget.getBoundingClientRect();
                const before = e.clientX < rect.left + rect.width / 2;
                const target = before ? idx : Math.min(sheets.length - 1, idx + 1);
                setDropTargetIdx(target);
              }}
              onDragEnd={() => {
                setDraggingId(null);
                setDropTargetIdx(null);
              }}
              onDrop={(e) => {
                e.preventDefault();
                e.stopPropagation();
                if (draggingId && draggingId !== ws.id) {
                  const target = dropTargetIdx ?? idx;
                  onReorderSheet(draggingId, target);
                }
                setDraggingId(null);
                setDropTargetIdx(null);
              }}
              onClick={() => {
                if (isDisabled) return;
                onSelectSheet(ws.id);
              }}
              onDoubleClick={() => {
                if (isDisabled) return;
                startRename(ws);
              }}
              onContextMenu={(e) => {
                e.preventDefault();
                e.stopPropagation();
                if (isDisabled) return;
                onSelectSheet(ws.id);
                openMenuAt(ws.id, e.clientX, e.clientY);
              }}
              className={`group relative flex h-[25px] shrink-0 items-center gap-1 rounded-b-[2px] border-x border-b px-2.5 text-[11px] transition-colors ${
                isDisabled
                  ? 'cursor-not-allowed border-transparent bg-[#EBE9E7] text-[#A19F9D] opacity-60'
                  : isActive
                    ? 'cursor-pointer border-[#C8C6C4] bg-white font-semibold text-[#185A36]'
                    : 'cursor-pointer border-transparent bg-[#E8E6E4] text-[#323130] hover:bg-[#DFDDDB]'
              } ${draggingId === ws.id ? 'opacity-50' : ''}`}
              style={{
                borderBottomWidth: !isDisabled && (isActive || ws.tabColor) ? '3px' : undefined,
                borderBottomColor: isDisabled
                  ? undefined
                  : (ws.tabColor ?? (isActive ? '#217346' : undefined)),
              }}
            >
              {showDropBefore && (
                <span className="pointer-events-none absolute top-0 bottom-0 -left-[2px] w-[2px] bg-[#217346]" />
              )}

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
                  className="h-[18px] w-24 rounded border border-[#217346] bg-white px-1 text-[11px] font-normal text-[#201F1E] outline-none"
                />
              ) : (
                <span className="max-w-[140px] truncate">{ws.name}</span>
              )}

              {!isEditing && !isDisabled && (
                <button
                  type="button"
                  title={`Actions for ${ws.name}`}
                  aria-label={`Actions for ${ws.name}`}
                  onClick={(e) => {
                    e.stopPropagation();
                    if (menuSheetId === ws.id) {
                      setMenuState(null);
                    } else {
                      const rect = e.currentTarget.getBoundingClientRect();
                      openMenuAt(ws.id, rect.left, rect.top - 4);
                    }
                  }}
                  className={`flex h-4 w-4 items-center justify-center rounded-sm text-[#605E5C] transition-opacity hover:bg-[#D2D0CE] hover:text-[#201F1E] ${
                    menuSheetId === ws.id ? 'opacity-100' : 'opacity-0 group-hover:opacity-100'
                  }`}
                >
                  <MoreHorizontal className="h-3 w-3" />
                </button>
              )}
            </div>
          );
        })}
      </div>

      {/* Portaled Tab Actions Menu Popover */}
      {activeMenuSheet &&
        menuState &&
        typeof document !== 'undefined' &&
        createPortal(
          <div
            ref={menuRef}
            role="menu"
            data-testid="sheet-tab-context-menu"
            style={{
              position: 'fixed',
              left: menuState.x,
              bottom: Math.max(8, window.innerHeight - menuState.y),
              zIndex: 9999,
            }}
            onContextMenu={(e) => e.preventDefault()}
            className="w-[196px] rounded border border-[#C8C6C4] bg-white py-1 text-[11px] text-[#323130] shadow-lg select-none"
          >
            <div className="truncate border-b border-[#EDEBE9] px-2.5 py-1 text-[10.5px] font-semibold text-[#605E5C]">
              {activeMenuSheet.name}
            </div>
            <button
              type="button"
              onClick={() => startRename(activeMenuSheet)}
              className="flex w-full items-center gap-2 px-2.5 py-1.5 text-left hover:bg-[#E7F2EB]"
            >
              <Pencil className="h-3.5 w-3.5 text-[#605E5C]" />
              Rename
            </button>
            <button
              type="button"
              onClick={() => {
                onDuplicateSheet(activeMenuSheet.id);
                setMenuState(null);
              }}
              className="flex w-full items-center gap-2 px-2.5 py-1.5 text-left hover:bg-[#E7F2EB]"
            >
              <Copy className="h-3.5 w-3.5 text-[#605E5C]" />
              Duplicate
            </button>

            <div className="my-1 border-t border-[#EDEBE9]" />
            <div className="px-2.5 py-1">
              <div className="mb-1.5 flex items-center gap-1.5 text-[10px] font-medium text-[#605E5C]">
                <Palette className="h-3 w-3" />
                Tab Color
              </div>
              <div className="flex flex-wrap items-center gap-1">
                {TAB_COLOR_SWATCHES.map((color) => (
                  <button
                    key={color}
                    type="button"
                    title={color}
                    aria-label={`Set tab color ${color}`}
                    onClick={() => {
                      onSetTabColor(activeMenuSheet.id, color);
                      setMenuState(null);
                    }}
                    className={`h-4 w-4 rounded-sm border transition-transform hover:scale-110 ${
                      activeMenuSheet.tabColor === color
                        ? 'border-[#201F1E] ring-1 ring-[#201F1E]'
                        : 'border-black/15'
                    }`}
                    style={{ backgroundColor: color }}
                  />
                ))}
                <button
                  type="button"
                  title="No color"
                  onClick={() => {
                    onSetTabColor(activeMenuSheet.id, undefined);
                    setMenuState(null);
                  }}
                  className="ml-0.5 rounded border border-[#C8C6C4] px-1.5 py-0.5 text-[9.5px] text-[#605E5C] hover:bg-[#F3F2F1]"
                >
                  None
                </button>
              </div>
            </div>

            {sheets.length > 1 && (
              <>
                <div className="my-1 border-t border-[#EDEBE9]" />
                <button
                  type="button"
                  onClick={() => {
                    onDeleteSheet(activeMenuSheet.id);
                    setMenuState(null);
                  }}
                  className="flex w-full items-center gap-2 px-2.5 py-1.5 text-left text-[#A4262C] hover:bg-[#FDE7E9]"
                >
                  <Trash2 className="h-3.5 w-3.5" />
                  Delete
                </button>
              </>
            )}
          </div>,
          document.body,
        )}
    </div>
  );
}
