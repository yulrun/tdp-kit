import { useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { Check, X } from 'lucide-react';
import { formatA1, formatRangeA1, parseRangeA1 } from '@/core/sheets/cellAddress';
import {
  extractFormulaHighlights,
  filterFunctionCatalog,
  findActiveFunctionCallContext,
  findActiveFunctionToken,
} from '@/core/sheets/formula/formulaEditing';
import type { SheetFunctionCatalogEntry } from '@/core/sheets/formula/functions';
import type { SCellRef, SNamedRange, SRangeRef } from '@/types/sheets';

export interface SheetFormulaBarProps {
  activeCell: SCellRef;
  selection: SRangeRef;
  activeSheetName: string;
  namedRanges: SNamedRange[];
  rawCellValue: string;
  isEditing: boolean;
  editSource: 'cell' | 'bar';
  draft: string;
  caretPos: number;
  onStartBarEdit: (initialDraft?: string, initialCaret?: number) => void;
  onDraftChange: (nextDraft: string, nextCaret: number) => void;
  onCaretChange: (nextCaret: number) => void;
  onCommitEdit: (moveDir?: 'down' | 'none') => void;
  onCancelEdit: () => void;
  onNavigateRange: (range: SRangeRef) => void;
  inputRefExternal?: React.RefObject<HTMLInputElement | null>;
}

function renderSignatureWithActiveArg(entry: SheetFunctionCatalogEntry, argIndex: number) {
  const openIdx = entry.signature.indexOf('(');
  const closeIdx = entry.signature.lastIndexOf(')');
  if (openIdx < 0 || closeIdx <= openIdx) {
    return <span>{entry.signature}</span>;
  }
  const fnPrefix = entry.signature.slice(0, openIdx + 1);
  const argsBody = entry.signature.slice(openIdx + 1, closeIdx);
  const suffix = entry.signature.slice(closeIdx);
  if (!argsBody.trim()) {
    return <span>{entry.signature}</span>;
  }
  const parts = argsBody.split(',');
  const clampedIdx = Math.min(argIndex, parts.length - 1);
  return (
    <span>
      <span>{fnPrefix}</span>
      {parts.map((part, idx) => (
        <span key={`${idx}-${part}`}>
          {idx > 0 && <span>,</span>}
          <span
            className={
              idx === clampedIdx
                ? 'rounded-[2px] bg-[#E7F2EB] px-0.5 font-bold text-[#185A36]'
                : 'text-[#605E5C]'
            }
          >
            {part}
          </span>
        </span>
      ))}
      <span>{suffix}</span>
    </span>
  );
}

export function SheetFormulaBar({
  activeCell,
  selection,
  activeSheetName,
  namedRanges,
  rawCellValue,
  isEditing,
  editSource,
  draft,
  caretPos,
  onStartBarEdit,
  onDraftChange,
  onCaretChange,
  onCommitEdit,
  onCancelEdit,
  onNavigateRange,
  inputRefExternal,
}: SheetFormulaBarProps) {
  const internalInputRef = useRef<HTMLInputElement | null>(null);
  const formulaInputRef = inputRefExternal ?? internalInputRef;
  const formulaBoxRef = useRef<HTMLDivElement | null>(null);
  const backdropRef = useRef<HTMLDivElement | null>(null);

  const [isNameBoxFocused, setIsNameBoxFocused] = useState(false);
  const [nameBoxDraft, setNameBoxDraft] = useState('');
  const [acSelectedIdx, setAcSelectedIdx] = useState(0);
  const [acDismissedFor, setAcDismissedFor] = useState<string | null>(null);
  const [popupPos, setPopupPos] = useState<{ top: number; left: number; maxWidth: number } | null>(null);

  const displayAddress = useMemo(() => {
    const isSingle =
      selection.startRow === selection.endRow && selection.startCol === selection.endCol;
    if (isSingle) return formatA1(activeCell.row, activeCell.col);
    const rangeStr = formatRangeA1(selection);
    const match = namedRanges.find(
      (nr) => nr.formula.replace(/\$/g, '').toUpperCase() === rangeStr.toUpperCase(),
    );
    return match ? match.name : rangeStr;
  }, [activeCell, selection, namedRanges]);

  useEffect(() => {
    if (!isNameBoxFocused) {
      setNameBoxDraft(displayAddress);
    }
  }, [displayAddress, isNameBoxFocused]);

  const activeText = isEditing ? draft : rawCellValue;
  const isFormulaText = activeText.startsWith('=');

  const highlights = useMemo(
    () => (isFormulaText ? extractFormulaHighlights(activeText, activeSheetName) : []),
    [isFormulaText, activeText, activeSheetName],
  );

  const showBarAutocomplete = isEditing && editSource === 'bar';
  const activeFnToken = useMemo(
    () => (showBarAutocomplete ? findActiveFunctionToken(draft, caretPos) : null),
    [showBarAutocomplete, draft, caretPos],
  );

  const acMatches = useMemo(() => {
    if (!activeFnToken) return [];
    if (acDismissedFor === `${activeFnToken.start}:${activeFnToken.prefix}`) return [];
    return filterFunctionCatalog(activeFnToken.prefix, 10);
  }, [activeFnToken, acDismissedFor]);

  useEffect(() => {
    setAcSelectedIdx(0);
  }, [activeFnToken?.prefix, activeFnToken?.start]);

  const callContext = useMemo(
    () => (isEditing && draft.startsWith('=') ? findActiveFunctionCallContext(draft, caretPos) : null),
    [isEditing, draft, caretPos],
  );

  const showAutocompletePopup = showBarAutocomplete && acMatches.length > 0;
  const showSignaturePopup =
    isEditing && editSource === 'bar' && acMatches.length === 0 && Boolean(callContext?.entry);
  const hasPopup = showAutocompletePopup || showSignaturePopup;

  useLayoutEffect(() => {
    if (!hasPopup) {
      setPopupPos(null);
      return;
    }
    const updatePos = () => {
      const rect = formulaBoxRef.current?.getBoundingClientRect();
      if (!rect) return;
      setPopupPos({
        top: rect.bottom + 2,
        left: Math.max(8, Math.min(rect.left, window.innerWidth - 408)),
        maxWidth: Math.min(400, window.innerWidth - 16),
      });
    };
    updatePos();
    window.addEventListener('resize', updatePos);
    window.addEventListener('scroll', updatePos, true);
    return () => {
      window.removeEventListener('resize', updatePos);
      window.removeEventListener('scroll', updatePos, true);
    };
  }, [hasPopup]);

  const syncScroll = () => {
    if (backdropRef.current && formulaInputRef.current) {
      backdropRef.current.scrollLeft = formulaInputRef.current.scrollLeft;
    }
  };

  useEffect(() => {
    syncScroll();
  });

  const acceptAutocomplete = (entry: SheetFunctionCatalogEntry) => {
    if (!activeFnToken) return;
    const before = draft.slice(0, activeFnToken.start);
    const after = draft.slice(activeFnToken.end);
    const inserted = `${entry.name}(`;
    const nextDraft = `${before}${inserted}${after}`;
    const nextCaret = before.length + inserted.length;
    setAcDismissedFor(null);
    onDraftChange(nextDraft, nextCaret);
    requestAnimationFrame(() => {
      const el = formulaInputRef.current;
      if (el) {
        el.focus();
        el.setSelectionRange(nextCaret, nextCaret);
      }
    });
  };

  const commitNameBox = () => {
    const raw = nameBoxDraft.trim();
    setIsNameBoxFocused(false);
    if (!raw) return;

    const named = namedRanges.find((nr) => nr.name.toLowerCase() === raw.toLowerCase());
    const targetExpr = named ? named.formula.replace(/^=/, '') : raw;
    const parsed = parseRangeA1(targetExpr);
    if (parsed) {
      onNavigateRange(parsed);
    } else {
      setNameBoxDraft(displayAddress);
    }
  };

  const renderHighlightedNodes = () => {
    if (!isFormulaText || highlights.length === 0) {
      return <span>{activeText || '\u00A0'}</span>;
    }
    const nodes: React.ReactNode[] = [];
    let cursor = 0;
    for (const span of highlights) {
      if (span.start > cursor) {
        nodes.push(
          <span key={`t-${cursor}`}>{activeText.slice(cursor, span.start)}</span>,
        );
      }
      nodes.push(
        <span
          key={`h-${span.start}`}
          style={{ color: span.color, fontWeight: 600 }}
        >
          {activeText.slice(span.start, span.end)}
        </span>,
      );
      cursor = span.end;
    }
    if (cursor < activeText.length) {
      nodes.push(<span key={`t-${cursor}`}>{activeText.slice(cursor)}</span>);
    }
    return nodes;
  };

  return (
    <div className="relative z-30 flex h-[30px] shrink-0 items-center gap-1 border-b border-[#D2D0CE] bg-[#FAF9F8] px-2 text-[11px]">
      {/* Editable Name Box */}
      <input
        type="text"
        data-testid="sheet-name-box"
        aria-label="Name box"
        value={isNameBoxFocused ? nameBoxDraft : displayAddress}
        onFocus={(e) => {
          setNameBoxDraft(displayAddress);
          setIsNameBoxFocused(true);
          requestAnimationFrame(() => e.target.select());
        }}
        onChange={(e) => setNameBoxDraft(e.target.value)}
        onBlur={() => {
          if (isNameBoxFocused) {
            setIsNameBoxFocused(false);
            setNameBoxDraft(displayAddress);
          }
        }}
        onKeyDown={(e) => {
          if (e.key === 'Enter') {
            e.preventDefault();
            commitNameBox();
            e.currentTarget.blur();
          } else if (e.key === 'Escape') {
            e.preventDefault();
            setNameBoxDraft(displayAddress);
            setIsNameBoxFocused(false);
            e.currentTarget.blur();
          }
        }}
        className="h-[22px] w-[86px] shrink-0 rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 text-center font-mono text-[11px] font-medium text-[#201F1E] outline-none focus:border-[#217346]"
      />

      <div className="h-4 w-px bg-[#D2D0CE]" />

      {/* Cancel / Commit buttons */}
      <div className="flex shrink-0 items-center gap-0.5">
        <button
          type="button"
          title="Cancel (Esc)"
          aria-label="Cancel edit"
          disabled={!isEditing}
          onMouseDown={(e) => {
            e.preventDefault();
            onCancelEdit();
          }}
          className="flex h-[20px] w-[20px] items-center justify-center rounded-[2px] text-[#605E5C] transition-colors hover:bg-[#FDE7E9] hover:text-[#A4262C] disabled:opacity-35 disabled:hover:bg-transparent disabled:hover:text-[#605E5C]"
        >
          <X className="h-3.5 w-3.5" />
        </button>
        <button
          type="button"
          title="Enter (Commit)"
          aria-label="Commit edit"
          disabled={!isEditing}
          onMouseDown={(e) => {
            e.preventDefault();
            onCommitEdit('none');
          }}
          className="flex h-[20px] w-[20px] items-center justify-center rounded-[2px] text-[#605E5C] transition-colors hover:bg-[#E7F2EB] hover:text-[#185A36] disabled:opacity-35 disabled:hover:bg-transparent disabled:hover:text-[#605E5C]"
        >
          <Check className="h-3.5 w-3.5" />
        </button>
      </div>

      {/* fx button */}
      <button
        type="button"
        title="Insert Function"
        aria-label="Insert Function"
        onMouseDown={(e) => {
          e.preventDefault();
          const next = rawCellValue.startsWith('=') ? rawCellValue : '=';
          onStartBarEdit(next, next.length);
          requestAnimationFrame(() => {
            const el = formulaInputRef.current;
            if (el) {
              el.focus();
              el.setSelectionRange(next.length, next.length);
            }
          });
        }}
        className="flex h-[22px] w-[24px] shrink-0 items-center justify-center rounded-[2px] font-serif text-[13px] font-semibold italic text-[#217346] transition-colors hover:bg-[#E7F2EB]"
      >
        fx
      </button>

      {/* Formula Input with Syntax-Highlighted Overlay */}
      <div
        ref={formulaBoxRef}
        className={`relative h-[22px] flex-1 overflow-hidden rounded-[2px] border bg-white ${
          isEditing && editSource === 'bar' ? 'border-[#217346]' : 'border-[#C8C6C4]'
        }`}
      >
        {/* Colored Backdrop */}
        <div
          ref={backdropRef}
          aria-hidden="true"
          className="pointer-events-none absolute inset-0 overflow-hidden whitespace-pre px-2 py-[3px] font-mono text-[11px] leading-[15px] text-[#323130]"
        >
          {activeText ? (
            renderHighlightedNodes()
          ) : (
            <span className="font-sans text-[#8A8886]">
              Enter value or formula (e.g. =SUM(A1:A10))
            </span>
          )}
        </div>

        {/* Actual Editable Input (transparent text so colored spans shine through) */}
        <input
          ref={formulaInputRef}
          type="text"
          aria-label="Formula bar"
          spellCheck={false}
          autoComplete="off"
          value={activeText}
          onFocus={(e) => {
            if (!isEditing) {
              onStartBarEdit(rawCellValue, e.currentTarget.selectionStart ?? rawCellValue.length);
            }
          }}
          onChange={(e) => {
            const nextVal = e.target.value;
            const nextCaret = e.target.selectionStart ?? nextVal.length;
            setAcDismissedFor(null);
            if (!isEditing) {
              onStartBarEdit(nextVal, nextCaret);
            } else {
              onDraftChange(nextVal, nextCaret);
            }
          }}
          onSelect={(e) => {
            if (isEditing) {
              onCaretChange(e.currentTarget.selectionStart ?? draft.length);
            }
            syncScroll();
          }}
          onScroll={syncScroll}
          onKeyDown={(e) => {
            if (acMatches.length > 0) {
              if (e.key === 'ArrowDown') {
                e.preventDefault();
                setAcSelectedIdx((prev) => (prev + 1) % acMatches.length);
                return;
              }
              if (e.key === 'ArrowUp') {
                e.preventDefault();
                setAcSelectedIdx((prev) => (prev - 1 + acMatches.length) % acMatches.length);
                return;
              }
              if (e.key === 'Tab') {
                e.preventDefault();
                acceptAutocomplete(acMatches[acSelectedIdx] ?? acMatches[0]);
                return;
              }
              if (e.key === 'Escape') {
                e.preventDefault();
                e.stopPropagation();
                if (activeFnToken) {
                  setAcDismissedFor(`${activeFnToken.start}:${activeFnToken.prefix}`);
                }
                return;
              }
            }

            if (e.key === 'Enter') {
              e.preventDefault();
              onCommitEdit('down');
              e.currentTarget.blur();
            } else if (e.key === 'Escape') {
              e.preventDefault();
              onCancelEdit();
              e.currentTarget.blur();
            }
          }}
          className="relative z-10 h-full w-full bg-transparent px-2 py-[3px] font-mono text-[11px] leading-[15px] text-transparent caret-[#201F1E] outline-none selection:bg-[#217346]/25"
        />
      </div>

      {/* Function Autocomplete Dropdown (portaled above grid & sticky headers) */}
      {showAutocompletePopup &&
        popupPos &&
        typeof document !== 'undefined' &&
        createPortal(
          <div
            data-testid="sheet-formula-autocomplete"
            className="fixed z-[9999] w-[400px] overflow-hidden rounded border border-[#C8C6C4] bg-white shadow-lg"
            style={{
              top: popupPos.top,
              left: popupPos.left,
              maxWidth: popupPos.maxWidth,
            }}
          >
            <div className="max-h-[240px] overflow-y-auto py-0.5">
              {acMatches.map((entry, idx) => {
                const selected = idx === acSelectedIdx;
                return (
                  <button
                    key={entry.name}
                    type="button"
                    onMouseDown={(e) => {
                      e.preventDefault();
                      acceptAutocomplete(entry);
                    }}
                    onMouseEnter={() => setAcSelectedIdx(idx)}
                    className={`flex w-full flex-col gap-0.5 px-2.5 py-1.5 text-left transition-colors ${
                      selected ? 'bg-[#E7F2EB] text-[#185A36]' : 'text-[#201F1E] hover:bg-[#F3F2F1]'
                    }`}
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="font-mono text-[11px] font-semibold">
                        <span className="text-[#217346]">fx</span> {entry.signature}
                      </span>
                      <span className="shrink-0 rounded bg-[#F3F2F1] px-1.5 py-0.5 text-[9.5px] font-medium text-[#605E5C]">
                        {entry.category}
                      </span>
                    </div>
                    {entry.description && (
                      <span className="truncate text-[10px] text-[#605E5C]">
                        {entry.description}
                      </span>
                    )}
                  </button>
                );
              })}
            </div>
            <div className="border-t border-[#E1DFDD] bg-[#FAF9F8] px-2.5 py-1 text-[10px] text-[#605E5C]">
              Use <kbd className="rounded border border-[#C8C6C4] bg-white px-1 font-mono">↑↓</kbd> to navigate,{' '}
              <kbd className="rounded border border-[#C8C6C4] bg-white px-1 font-mono">Tab</kbd> to insert
            </div>
          </div>,
          document.body,
        )}

      {/* Active Function Call Signature Tooltip (portaled when autocomplete isn't covering it) */}
      {showSignaturePopup &&
        callContext?.entry &&
        popupPos &&
        typeof document !== 'undefined' &&
        createPortal(
          <div
            data-testid="sheet-formula-signature"
            className="fixed z-[9999] rounded border border-[#C8C6C4] bg-white px-2.5 py-1 font-mono text-[11px] text-[#201F1E] shadow-md"
            style={{
              top: popupPos.top,
              left: popupPos.left,
              maxWidth: popupPos.maxWidth,
            }}
          >
            {renderSignatureWithActiveArg(callContext.entry, callContext.argIndex)}
            {callContext.entry.description && (
              <div className="mt-0.5 font-sans text-[10px] text-[#605E5C]">
                {callContext.entry.description}
              </div>
            )}
          </div>,
          document.body,
        )}
    </div>
  );
}
