import {
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  type JSX,
  type ReactNode,
} from 'react';
import { createPortal } from 'react-dom';
import { Check, ChevronRight } from 'lucide-react';

export interface SheetContextMenuItem {
  id: string;
  label?: string;
  shortcut?: string;
  icon?: ReactNode;
  checked?: boolean;
  disabled?: boolean;
  danger?: boolean;
  separator?: boolean;
  swatch?: string;
  submenu?: SheetContextMenuItem[];
  onSelect?: () => void;
}

export interface SheetContextMenuProps {
  x: number;
  y: number;
  items: SheetContextMenuItem[];
  onClose: () => void;
  testId?: string;
}

const VIEWPORT_MARGIN = 6;

interface MenuListProps {
  items: SheetContextMenuItem[];
  onClose: () => void;
  depth: number;
}

function SubmenuPopup({
  items,
  onClose,
  depth,
  anchorEl,
}: {
  items: SheetContextMenuItem[];
  onClose: () => void;
  depth: number;
  anchorEl: HTMLDivElement | null;
}): JSX.Element {
  const panelRef = useRef<HTMLDivElement>(null);
  const [coords, setCoords] = useState<{ left: number; top: number }>({ left: 0, top: 0 });
  const [positioned, setPositioned] = useState(false);

  useLayoutEffect(() => {
    const panel = panelRef.current;
    if (!panel || !anchorEl) return;
    const anchorRect = anchorEl.getBoundingClientRect();
    const panelRect = panel.getBoundingClientRect();
    const vw = window.innerWidth;
    const vh = window.innerHeight;

    let left = anchorRect.right - 2;
    if (left + panelRect.width > vw - VIEWPORT_MARGIN) {
      left = anchorRect.left - panelRect.width + 2;
    }
    if (left < VIEWPORT_MARGIN) {
      left = Math.max(VIEWPORT_MARGIN, vw - panelRect.width - VIEWPORT_MARGIN);
    }

    let top = anchorRect.top - 4;
    if (top + panelRect.height > vh - VIEWPORT_MARGIN) {
      top = vh - panelRect.height - VIEWPORT_MARGIN;
    }
    if (top < VIEWPORT_MARGIN) {
      top = VIEWPORT_MARGIN;
    }

    setCoords({ left, top });
    setPositioned(true);
  }, [anchorEl, items]);

  return (
    <div
      ref={panelRef}
      role="menu"
      style={{
        position: 'fixed',
        left: coords.left,
        top: coords.top,
        zIndex: 9999 + depth,
        visibility: positioned ? 'visible' : 'hidden',
      }}
      className="min-w-[186px] rounded-[2px] border border-[#C8C6C4] bg-white py-1 text-[11px] text-[#201F1E] shadow-[0_6px_20px_rgba(0,0,0,0.14),0_1px_4px_rgba(0,0,0,0.08)] select-none"
      onContextMenu={(e) => e.preventDefault()}
    >
      <MenuList items={items} onClose={onClose} depth={depth + 1} />
    </div>
  );
}

function MenuList({ items, onClose, depth }: MenuListProps): JSX.Element {
  const [activeSubmenuId, setActiveSubmenuId] = useState<string | null>(null);
  const rowRefs = useRef<Record<string, HTMLDivElement | null>>({});

  return (
    <>
      {items.map((item) => {
        if (item.separator) {
          return <div key={item.id} role="separator" className="my-1 h-px bg-[#EDEBE9]" />;
        }

        const hasSubmenu = Boolean(item.submenu && item.submenu.length > 0);
        const isDisabled = Boolean(item.disabled);
        const isSubmenuOpen = !isDisabled && hasSubmenu && activeSubmenuId === item.id;

        const rowClass = isDisabled
          ? 'text-[#A19F9D] cursor-default'
          : item.danger
            ? 'text-[#201F1E] hover:bg-[#FDE7E9] hover:text-[#A4262C] cursor-pointer'
            : isSubmenuOpen
              ? 'bg-[#E7F2EB] text-[#185A36] cursor-pointer'
              : 'text-[#201F1E] hover:bg-[#E7F2EB] hover:text-[#185A36] cursor-pointer';

        return (
          <div
            key={item.id}
            ref={(el) => {
              rowRefs.current[item.id] = el;
            }}
            role="menuitem"
            aria-disabled={isDisabled || undefined}
            aria-haspopup={hasSubmenu ? 'menu' : undefined}
            aria-expanded={hasSubmenu ? isSubmenuOpen : undefined}
            className={`relative mx-1 flex h-[24px] items-center justify-between gap-4 rounded-[2px] px-2 transition-colors ${rowClass}`}
            onMouseEnter={() => {
              if (!isDisabled && hasSubmenu) setActiveSubmenuId(item.id);
              else setActiveSubmenuId(null);
            }}
            onClick={(e) => {
              e.stopPropagation();
              if (isDisabled) return;
              if (hasSubmenu) {
                setActiveSubmenuId(item.id);
                return;
              }
              item.onSelect?.();
              onClose();
            }}
          >
            <span className="flex min-w-0 items-center gap-2">
              <span className="flex h-3.5 w-3.5 shrink-0 items-center justify-center">
                {item.checked ? (
                  <Check className="h-3 w-3 text-[#217346]" />
                ) : item.swatch ? (
                  <span
                    className="h-2.5 w-2.5 rounded-full border border-[#8A8886]/50"
                    style={{ backgroundColor: item.swatch }}
                  />
                ) : (
                  item.icon ?? null
                )}
              </span>
              <span className="truncate">{item.label}</span>
            </span>

            <span className="flex shrink-0 items-center gap-1 text-[10px] text-[#605E5C]">
              {item.shortcut && <span>{item.shortcut}</span>}
              {hasSubmenu && <ChevronRight className="h-3 w-3" />}
            </span>

            {isSubmenuOpen && item.submenu && (
              <SubmenuPopup
                items={item.submenu}
                onClose={onClose}
                depth={depth + 1}
                anchorEl={rowRefs.current[item.id]}
              />
            )}
          </div>
        );
      })}
    </>
  );
}

export function SheetContextMenu({
  x,
  y,
  items,
  onClose,
  testId = 'sheet-context-menu',
}: SheetContextMenuProps): JSX.Element | null {
  const menuRef = useRef<HTMLDivElement>(null);
  const [coords, setCoords] = useState<{ left: number; top: number }>({ left: x, top: y });
  const [positioned, setPositioned] = useState(false);

  useLayoutEffect(() => {
    const el = menuRef.current;
    if (!el) return;
    const rect = el.getBoundingClientRect();
    const vw = window.innerWidth;
    const vh = window.innerHeight;
    let left = x;
    let top = y;
    if (left + rect.width > vw - VIEWPORT_MARGIN) {
      left = Math.max(VIEWPORT_MARGIN, vw - rect.width - VIEWPORT_MARGIN);
    }
    if (top + rect.height > vh - VIEWPORT_MARGIN) {
      top = Math.max(VIEWPORT_MARGIN, vh - rect.height - VIEWPORT_MARGIN);
    }
    if (left < VIEWPORT_MARGIN) left = VIEWPORT_MARGIN;
    if (top < VIEWPORT_MARGIN) top = VIEWPORT_MARGIN;
    setCoords({ left, top });
    setPositioned(true);
  }, [x, y, items]);

  useEffect(() => {
    const onPointerDown = (e: MouseEvent) => {
      const target = e.target as Node;
      if (menuRef.current?.contains(target)) return;
      // Ignore clicks inside portaled submenus if any
      if (target instanceof Element && target.closest('[role="menu"]')) return;
      onClose();
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        onClose();
      }
    };
    const onScrollOrResize = () => onClose();
    document.addEventListener('mousedown', onPointerDown, true);
    document.addEventListener('keydown', onKeyDown, true);
    window.addEventListener('resize', onScrollOrResize);
    return () => {
      document.removeEventListener('mousedown', onPointerDown, true);
      document.removeEventListener('keydown', onKeyDown, true);
      window.removeEventListener('resize', onScrollOrResize);
    };
  }, [onClose]);

  if (typeof document === 'undefined') return null;

  return createPortal(
    <div
      ref={menuRef}
      role="menu"
      data-testid={testId}
      style={{
        position: 'fixed',
        left: coords.left,
        top: coords.top,
        zIndex: 9999,
        visibility: positioned ? 'visible' : 'hidden',
      }}
      className="min-w-[206px] rounded-[2px] border border-[#C8C6C4] bg-white py-1 text-[11px] text-[#201F1E] shadow-[0_6px_20px_rgba(0,0,0,0.14),0_1px_4px_rgba(0,0,0,0.08)] select-none"
      onContextMenu={(e) => e.preventDefault()}
    >
      <MenuList items={items} onClose={onClose} depth={0} />
    </div>,
    document.body,
  );
}
