import { useEffect, useRef, type RefObject } from 'react';
import { createPortal } from 'react-dom';
import { FilePlus2, FileSpreadsheet, LayoutTemplate } from 'lucide-react';

export interface NewItemTemplateOption {
  id: string;
  label: string;
  description?: string;
  dividerAfter?: boolean;
}

export interface NewItemTemplateMenuProps {
  open: boolean;
  anchorRect: DOMRect | null;
  anchorRef?: RefObject<HTMLElement | null>;
  accent: 'visio' | 'excel';
  title: string;
  options: readonly NewItemTemplateOption[];
  onSelect: (templateId: string) => void;
  onClose: () => void;
  testId?: string;
}

const ACCENT_STYLES = {
  visio: {
    icon: 'text-[#2B579A]',
    hover: 'hover:bg-[#E1ECFA] hover:text-[#2B579A]',
  },
  excel: {
    icon: 'text-[#217346]',
    hover: 'hover:bg-[#E7F2EB] hover:text-[#185A36]',
  },
} as const;

/**
 * Shared portaled popup menu for creating a new Visio Page or Excel Sheet
 * from a template list. Formatted identically across both editors.
 */
export function NewItemTemplateMenu({
  open,
  anchorRect,
  anchorRef,
  accent,
  title,
  options,
  onSelect,
  onClose,
  testId,
}: NewItemTemplateMenuProps) {
  const menuRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    if (!open) return;
    const onMouseDown = (e: MouseEvent) => {
      const target = e.target as Node;
      if (menuRef.current && menuRef.current.contains(target)) return;
      if (anchorRef?.current && anchorRef.current.contains(target)) return;
      onClose();
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        onClose();
      }
    };
    document.addEventListener('mousedown', onMouseDown);
    document.addEventListener('keydown', onKeyDown);
    return () => {
      document.removeEventListener('mousedown', onMouseDown);
      document.removeEventListener('keydown', onKeyDown);
    };
  }, [open, anchorRef, onClose]);

  if (!open || !anchorRect || typeof document === 'undefined') {
    return null;
  }

  const menuWidth = 236;
  const left = Math.max(8, Math.min(anchorRect.left, window.innerWidth - menuWidth - 8));
  const bottom = Math.max(8, window.innerHeight - anchorRect.top + 4);
  const styles = ACCENT_STYLES[accent];

  return createPortal(
    <div
      ref={menuRef}
      role="menu"
      aria-label={title}
      data-testid={testId}
      style={{
        position: 'fixed',
        left,
        bottom,
        width: menuWidth,
        zIndex: 9999,
      }}
      onContextMenu={(e) => e.preventDefault()}
      className="overflow-hidden rounded border border-[#C8C6C4] bg-white py-1 text-[11px] text-[#323130] shadow-xl select-none"
    >
      <div className="border-b border-[#EDEBE9] px-3 py-1.5 text-[10.5px] font-semibold tracking-wide text-[#605E5C]">
        {title}
      </div>

      <div className="max-h-[280px] overflow-y-auto py-0.5">
        {options.map((opt) => {
          const isBlank = opt.id === 'blank';
          const IconComponent = isBlank
            ? FilePlus2
            : accent === 'excel'
              ? FileSpreadsheet
              : LayoutTemplate;

          return (
            <div key={opt.id}>
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  onSelect(opt.id);
                  onClose();
                }}
                className={`flex w-full items-start gap-2.5 px-3 py-1.5 text-left transition-colors ${styles.hover}`}
              >
                <IconComponent className={`mt-0.5 h-3.5 w-3.5 shrink-0 ${styles.icon}`} />
                <div className="min-w-0 flex-1">
                  <div className="truncate font-medium">{opt.label}</div>
                  {opt.description && (
                    <div className="truncate text-[10px] text-[#7A7876]">
                      {opt.description}
                    </div>
                  )}
                </div>
              </button>
              {opt.dividerAfter && <div className="my-1 h-px bg-[#EDEBE9]" />}
            </div>
          );
        })}
      </div>
    </div>,
    document.body,
  );
}
