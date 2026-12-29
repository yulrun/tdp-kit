import { useEffect, useMemo, useState } from 'react';
import { createPortal } from 'react-dom';
import { ChevronDown, ChevronUp, Link2, MessageSquare, Search, Tag, X } from 'lucide-react';
import { colToLetter, formatA1, formatRangeA1 } from '@/core/sheets/cellAddress';
import { colWidthUnitsToPx, rowHeightPtToPx } from '@/core/sheets/gridGeometry';
import { findMatchingCells } from '@/core/sheets/sortFilter';
import { useSheetStore } from '@/store/useSheetStore';
import type { SCellRef } from '@/types/sheets';

export function SheetFindReplacePanel() {
  const showFindReplace = useSheetStore((s) => s.showFindReplace);
  const findReplaceMode = useSheetStore((s) => s.findReplaceMode);
  const setShowFindReplace = useSheetStore((s) => s.setShowFindReplace);
  const openWorkbooks = useSheetStore((s) => s.openWorkbooks);
  const activeWorkbookId = useSheetStore((s) => s.activeWorkbookId);
  const setSelection = useSheetStore((s) => s.setSelection);
  const replaceInSheet = useSheetStore((s) => s.replaceInSheet);

  const [query, setQuery] = useState('');
  const [replacement, setReplacement] = useState('');
  const [matchCase, setMatchCase] = useState(false);
  const [entireCell, setEntireCell] = useState(false);
  const [searchFormulas, setSearchFormulas] = useState(false);
  const [matchIndex, setMatchIndex] = useState(0);

  const session = openWorkbooks.find((s) => s.id === activeWorkbookId);
  const ws = session?.workbook.sheets.find((s) => s.id === session.activeSheetId);

  const matches = useMemo<SCellRef[]>(() => {
    if (!ws || !query) return [];
    return findMatchingCells(ws, query, { matchCase, entireCell, searchFormulas });
  }, [ws, query, matchCase, entireCell, searchFormulas]);

  useEffect(() => {
    setMatchIndex(0);
  }, [query, matchCase, entireCell, searchFormulas, session?.activeSheetId]);

  if (!showFindReplace || !ws || typeof document === 'undefined') return null;

  const currentMatch = matches.length > 0 ? matches[matchIndex % matches.length] : null;

  const jumpTo = (idx: number) => {
    if (matches.length === 0) return;
    const wrapped = ((idx % matches.length) + matches.length) % matches.length;
    setMatchIndex(wrapped);
    const ref = matches[wrapped];
    setSelection(ref);
  };

  return createPortal(
    <div
      data-testid="sheet-find-replace-dialog"
      className="fixed right-6 top-28 z-[9998] w-[320px] rounded border border-[#C8C6C4] bg-white text-[11px] text-[#201F1E] shadow-[0_8px_24px_rgba(0,0,0,0.16)]"
    >
      <div className="flex items-center justify-between border-b border-[#D2D0CE] bg-[#F3F2F1] px-2.5 py-1.5">
        <div className="flex items-center gap-1.5 font-semibold text-[#185A36]">
          <Search className="h-3.5 w-3.5 text-[#217346]" />
          <span>Find &amp; Replace</span>
        </div>
        <button
          type="button"
          aria-label="Close Find and Replace"
          onClick={() => setShowFindReplace(false)}
          className="rounded p-0.5 text-[#605E5C] hover:bg-[#E1DFDD] hover:text-[#201F1E]"
        >
          <X className="h-3.5 w-3.5" />
        </button>
      </div>

      <div className="flex border-b border-[#EDEBE9] bg-[#FAF9F8] px-2 pt-1">
        <button
          type="button"
          onClick={() => setShowFindReplace(true, 'find')}
          className={`border-b-2 px-2.5 py-1 font-medium transition-colors ${
            findReplaceMode === 'find'
              ? 'border-[#217346] text-[#185A36]'
              : 'border-transparent text-[#605E5C] hover:text-[#201F1E]'
          }`}
        >
          Find
        </button>
        <button
          type="button"
          onClick={() => setShowFindReplace(true, 'replace')}
          className={`border-b-2 px-2.5 py-1 font-medium transition-colors ${
            findReplaceMode === 'replace'
              ? 'border-[#217346] text-[#185A36]'
              : 'border-transparent text-[#605E5C] hover:text-[#201F1E]'
          }`}
        >
          Replace
        </button>
      </div>

      <div className="space-y-2 p-2.5">
        <div>
          <label className="mb-0.5 block text-[10px] font-medium text-[#605E5C]">Find what</label>
          <input
            type="text"
            autoFocus
            value={query}
            onChange={(e) => setQuery(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                e.preventDefault();
                jumpTo(matchIndex + (e.shiftKey ? -1 : 1));
              } else if (e.key === 'Escape') {
                setShowFindReplace(false);
              }
            }}
            placeholder="Search cell values..."
            className="w-full rounded border border-[#C8C6C4] px-2 py-1 text-[11px] focus:border-[#217346] focus:outline-none"
          />
        </div>

        {findReplaceMode === 'replace' && (
          <div>
            <label className="mb-0.5 block text-[10px] font-medium text-[#605E5C]">
              Replace with
            </label>
            <input
              type="text"
              value={replacement}
              onChange={(e) => setReplacement(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Escape') setShowFindReplace(false);
              }}
              placeholder="Replacement value..."
              className="w-full rounded border border-[#C8C6C4] px-2 py-1 text-[11px] focus:border-[#217346] focus:outline-none"
            />
          </div>
        )}

        <div className="flex flex-wrap gap-x-3 gap-y-1 text-[10.5px] text-[#323130]">
          <label className="flex cursor-pointer items-center gap-1">
            <input
              type="checkbox"
              checked={matchCase}
              onChange={(e) => setMatchCase(e.target.checked)}
              className="accent-[#217346]"
            />
            Match case
          </label>
          <label className="flex cursor-pointer items-center gap-1">
            <input
              type="checkbox"
              checked={entireCell}
              onChange={(e) => setEntireCell(e.target.checked)}
              className="accent-[#217346]"
            />
            Entire cell
          </label>
          <label className="flex cursor-pointer items-center gap-1">
            <input
              type="checkbox"
              checked={searchFormulas}
              onChange={(e) => setSearchFormulas(e.target.checked)}
              className="accent-[#217346]"
            />
            Formulas
          </label>
        </div>

        <div className="flex items-center justify-between border-t border-[#EDEBE9] pt-2">
          <span className="text-[10px] text-[#605E5C] tabular-nums">
            {query
              ? matches.length > 0
                ? `${(matchIndex % matches.length) + 1} of ${matches.length}${
                    currentMatch ? ` (${formatA1(currentMatch.row, currentMatch.col)})` : ''
                  }`
                : 'No matches'
              : 'Enter search text'}
          </span>

          <div className="flex items-center gap-1">
            <button
              type="button"
              disabled={matches.length === 0}
              onClick={() => jumpTo(matchIndex - 1)}
              title="Previous match"
              className="flex h-6 w-6 items-center justify-center rounded border border-[#C8C6C4] bg-white hover:bg-[#E7F2EB] disabled:opacity-40"
            >
              <ChevronUp className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              disabled={matches.length === 0}
              onClick={() => jumpTo(matchIndex + 1)}
              title="Next match"
              className="flex h-6 w-6 items-center justify-center rounded border border-[#C8C6C4] bg-white hover:bg-[#E7F2EB] disabled:opacity-40"
            >
              <ChevronDown className="h-3.5 w-3.5" />
            </button>
          </div>
        </div>

        {findReplaceMode === 'replace' && (
          <div className="flex justify-end gap-1.5 pt-0.5">
            <button
              type="button"
              disabled={!currentMatch}
              onClick={() => {
                if (!currentMatch) return;
                replaceInSheet(
                  query,
                  replacement,
                  { matchCase, entireCell, searchFormulas },
                  false,
                  currentMatch,
                );
              }}
              className="rounded border border-[#C8C6C4] bg-white px-2.5 py-1 text-[11px] font-medium hover:bg-[#E7F2EB] disabled:opacity-40"
            >
              Replace
            </button>
            <button
              type="button"
              disabled={matches.length === 0}
              onClick={() => {
                replaceInSheet(
                  query,
                  replacement,
                  { matchCase, entireCell, searchFormulas },
                  true,
                );
              }}
              className="rounded bg-[#217346] px-2.5 py-1 text-[11px] font-medium text-white hover:bg-[#185A36] disabled:opacity-40"
            >
              Replace All
            </button>
          </div>
        )}
      </div>
    </div>,
    document.body,
  );
}

export function SheetNoteDialog({
  open,
  cellRef,
  initialComment,
  onSave,
  onRemove,
  onClose,
}: {
  open: boolean;
  cellRef: SCellRef;
  initialComment?: string;
  onSave: (comment: string) => void;
  onRemove: () => void;
  onClose: () => void;
}) {
  const [text, setText] = useState(initialComment ?? '');

  useEffect(() => {
    if (open) setText(initialComment ?? '');
  }, [open, initialComment]);

  if (!open || typeof document === 'undefined') return null;

  return createPortal(
    <div className="fixed inset-0 z-[9999] flex items-center justify-center bg-black/25">
      <div
        role="dialog"
        aria-label="Edit Cell Note"
        className="w-[340px] rounded border border-[#C8C6C4] bg-white text-[11px] text-[#201F1E] shadow-xl"
      >
        <div className="flex items-center justify-between border-b border-[#D2D0CE] bg-[#F3F2F1] px-3 py-2">
          <span className="flex items-center gap-1.5 font-semibold text-[#185A36]">
            <MessageSquare className="h-3.5 w-3.5 text-[#217346]" />
            Note — {formatA1(cellRef.row, cellRef.col)}
          </span>
          <button
            type="button"
            onClick={onClose}
            className="rounded p-0.5 text-[#605E5C] hover:bg-[#E1DFDD]"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
        <div className="p-3">
          <textarea
            autoFocus
            rows={4}
            value={text}
            onChange={(e) => setText(e.target.value)}
            placeholder="Write a note or comment for this cell..."
            className="w-full resize-none rounded border border-[#C8C6C4] p-2 text-[11px] focus:border-[#217346] focus:outline-none"
          />
          <div className="mt-3 flex items-center justify-between">
            {initialComment ? (
              <button
                type="button"
                onClick={() => {
                  onRemove();
                  onClose();
                }}
                className="rounded px-2 py-1 text-[11px] text-[#A4262C] hover:bg-[#FDE7E9]"
              >
                Delete Note
              </button>
            ) : (
              <span />
            )}
            <div className="flex gap-1.5">
              <button
                type="button"
                onClick={onClose}
                className="rounded border border-[#C8C6C4] bg-white px-2.5 py-1 hover:bg-[#F3F2F1]"
              >
                Cancel
              </button>
              <button
                type="button"
                onClick={() => {
                  onSave(text);
                  onClose();
                }}
                className="rounded bg-[#217346] px-3 py-1 font-medium text-white hover:bg-[#185A36]"
              >
                Save
              </button>
            </div>
          </div>
        </div>
      </div>
    </div>,
    document.body,
  );
}

export function SheetHyperlinkDialog({
  open,
  cellRef,
  initialUrl,
  initialText,
  onSave,
  onRemove,
  onClose,
}: {
  open: boolean;
  cellRef: SCellRef;
  initialUrl?: string;
  initialText?: string;
  onSave: (url: string, displayText: string) => void;
  onRemove: () => void;
  onClose: () => void;
}) {
  const [url, setUrl] = useState(initialUrl ?? '');
  const [displayText, setDisplayText] = useState(initialText ?? '');

  useEffect(() => {
    if (open) {
      setUrl(initialUrl ?? '');
      setDisplayText(initialText ?? '');
    }
  }, [open, initialUrl, initialText]);

  if (!open || typeof document === 'undefined') return null;

  return createPortal(
    <div className="fixed inset-0 z-[9999] flex items-center justify-center bg-black/25">
      <div
        role="dialog"
        aria-label="Insert Hyperlink"
        className="w-[360px] rounded border border-[#C8C6C4] bg-white text-[11px] text-[#201F1E] shadow-xl"
      >
        <div className="flex items-center justify-between border-b border-[#D2D0CE] bg-[#F3F2F1] px-3 py-2">
          <span className="flex items-center gap-1.5 font-semibold text-[#185A36]">
            <Link2 className="h-3.5 w-3.5 text-[#217346]" />
            Hyperlink — {formatA1(cellRef.row, cellRef.col)}
          </span>
          <button
            type="button"
            onClick={onClose}
            className="rounded p-0.5 text-[#605E5C] hover:bg-[#E1DFDD]"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
        <div className="space-y-2.5 p-3">
          <div>
            <label className="mb-0.5 block text-[10px] font-medium text-[#605E5C]">
              Text to display
            </label>
            <input
              type="text"
              value={displayText}
              onChange={(e) => setDisplayText(e.target.value)}
              placeholder="Optional display text"
              className="w-full rounded border border-[#C8C6C4] px-2 py-1 text-[11px] focus:border-[#217346] focus:outline-none"
            />
          </div>
          <div>
            <label className="mb-0.5 block text-[10px] font-medium text-[#605E5C]">
              Address (URL)
            </label>
            <input
              type="text"
              autoFocus
              value={url}
              onChange={(e) => setUrl(e.target.value)}
              placeholder="https://example.com"
              className="w-full rounded border border-[#C8C6C4] px-2 py-1 text-[11px] focus:border-[#217346] focus:outline-none"
            />
          </div>
          <div className="flex items-center justify-between pt-1">
            {initialUrl ? (
              <button
                type="button"
                onClick={() => {
                  onRemove();
                  onClose();
                }}
                className="rounded px-2 py-1 text-[11px] text-[#A4262C] hover:bg-[#FDE7E9]"
              >
                Remove Link
              </button>
            ) : (
              <span />
            )}
            <div className="flex gap-1.5">
              <button
                type="button"
                onClick={onClose}
                className="rounded border border-[#C8C6C4] bg-white px-2.5 py-1 hover:bg-[#F3F2F1]"
              >
                Cancel
              </button>
              <button
                type="button"
                disabled={!url.trim()}
                onClick={() => {
                  onSave(url.trim(), displayText.trim());
                  onClose();
                }}
                className="rounded bg-[#217346] px-3 py-1 font-medium text-white hover:bg-[#185A36] disabled:opacity-40"
              >
                OK
              </button>
            </div>
          </div>
        </div>
      </div>
    </div>,
    document.body,
  );
}

export function SheetDefineNameDialog({
  open,
  onClose,
}: {
  open: boolean;
  onClose: () => void;
}) {
  const openWorkbooks = useSheetStore((s) => s.openWorkbooks);
  const activeWorkbookId = useSheetStore((s) => s.activeWorkbookId);
  const selection = useSheetStore((s) => s.selection);
  const addNamedRange = useSheetStore((s) => s.addNamedRange);

  const session = openWorkbooks.find((s) => s.id === activeWorkbookId);
  const ws = session?.workbook.sheets.find((s) => s.id === session.activeSheetId);

  const [name, setName] = useState('');
  const [formula, setFormula] = useState('');
  const [scope, setScope] = useState<'workbook' | 'sheet'>('workbook');
  const [comment, setComment] = useState('');
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    if (open && ws) {
      setName('');
      setFormula(`${ws.name.includes(' ') ? `'${ws.name}'` : ws.name}!${formatRangeA1(selection)}`);
      setScope('workbook');
      setComment('');
      setError(null);
    }
  }, [open, ws, selection]);

  if (!open || !ws || typeof document === 'undefined') return null;

  return createPortal(
    <div className="fixed inset-0 z-[9999] flex items-center justify-center bg-black/25">
      <div
        role="dialog"
        aria-label="Define Name"
        className="w-[360px] rounded border border-[#C8C6C4] bg-white text-[11px] text-[#201F1E] shadow-xl"
      >
        <div className="flex items-center justify-between border-b border-[#D2D0CE] bg-[#F3F2F1] px-3 py-2">
          <span className="flex items-center gap-1.5 font-semibold text-[#185A36]">
            <Tag className="h-3.5 w-3.5 text-[#217346]" />
            New Name
          </span>
          <button
            type="button"
            onClick={onClose}
            className="rounded p-0.5 text-[#605E5C] hover:bg-[#E1DFDD]"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
        <div className="space-y-2.5 p-3">
          <div>
            <label className="mb-0.5 block text-[10px] font-medium text-[#605E5C]">Name</label>
            <input
              type="text"
              autoFocus
              value={name}
              onChange={(e) => {
                setName(e.target.value);
                setError(null);
              }}
              placeholder="e.g. TaxRate or Q1_Sales"
              className="w-full rounded border border-[#C8C6C4] px-2 py-1 text-[11px] focus:border-[#217346] focus:outline-none"
            />
          </div>
          <div>
            <label className="mb-0.5 block text-[10px] font-medium text-[#605E5C]">Scope</label>
            <select
              value={scope}
              onChange={(e) => setScope(e.target.value as 'workbook' | 'sheet')}
              className="w-full rounded border border-[#C8C6C4] bg-white px-2 py-1 text-[11px] focus:border-[#217346] focus:outline-none"
            >
              <option value="workbook">Workbook</option>
              <option value="sheet">{ws.name}</option>
            </select>
          </div>
          <div>
            <label className="mb-0.5 block text-[10px] font-medium text-[#605E5C]">
              Refers to
            </label>
            <input
              type="text"
              value={formula}
              onChange={(e) => setFormula(e.target.value)}
              className="w-full rounded border border-[#C8C6C4] px-2 py-1 font-mono text-[11px] focus:border-[#217346] focus:outline-none"
            />
          </div>
          <div>
            <label className="mb-0.5 block text-[10px] font-medium text-[#605E5C]">Comment</label>
            <input
              type="text"
              value={comment}
              onChange={(e) => setComment(e.target.value)}
              placeholder="Optional description"
              className="w-full rounded border border-[#C8C6C4] px-2 py-1 text-[11px] focus:border-[#217346] focus:outline-none"
            />
          </div>
          {error && <p className="text-[10px] text-[#A4262C]">{error}</p>}
          <div className="flex justify-end gap-1.5 pt-1">
            <button
              type="button"
              onClick={onClose}
              className="rounded border border-[#C8C6C4] bg-white px-2.5 py-1 hover:bg-[#F3F2F1]"
            >
              Cancel
            </button>
            <button
              type="button"
              onClick={() => {
                const ok = addNamedRange({
                  name,
                  formula,
                  sheetId: scope === 'sheet' ? ws.id : undefined,
                  comment: comment.trim() || undefined,
                });
                if (!ok) {
                  setError('Enter a valid unique name (letters, digits, underscores) and reference.');
                  return;
                }
                onClose();
              }}
              className="rounded bg-[#217346] px-3 py-1 font-medium text-white hover:bg-[#185A36]"
            >
              OK
            </button>
          </div>
        </div>
      </div>
    </div>,
    document.body,
  );
}

export interface SheetDimensionDialogProps {
  open: boolean;
  axis: 'row' | 'col';
  indices: number[];
  initialValue: number | null; // null when multi-selection has mixed sizes
  defaultValue: number;
  onApply: (value: number) => void;
  onResetDefault: () => void;
  onClose: () => void;
}

function formatDimensionTarget(axis: 'row' | 'col', indices: number[]): string {
  if (indices.length === 0) return axis === 'row' ? 'Row' : 'Column';
  const sorted = [...indices].sort((a, b) => a - b);
  const first = sorted[0];
  const last = sorted[sorted.length - 1];
  const contiguous = last - first + 1 === sorted.length;
  if (axis === 'row') {
    if (sorted.length === 1) return `Row ${first + 1}`;
    if (contiguous) return `Rows ${first + 1}–${last + 1} (${sorted.length} rows)`;
    return `${sorted.length} selected rows`;
  }
  if (sorted.length === 1) return `Column ${colToLetter(first)}`;
  if (contiguous) {
    return `Columns ${colToLetter(first)}–${colToLetter(last)} (${sorted.length} cols)`;
  }
  return `${sorted.length} selected columns`;
}

export function SheetDimensionDialog({
  open,
  axis,
  indices,
  initialValue,
  defaultValue,
  onApply,
  onResetDefault,
  onClose,
}: SheetDimensionDialogProps) {
  const [rawValue, setRawValue] = useState(initialValue !== null ? String(initialValue) : '');
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    if (!open) return;
    setRawValue(initialValue !== null ? String(initialValue) : '');
    setError(null);
  }, [open, initialValue, axis, indices]);

  if (!open || typeof document === 'undefined') return null;

  const isRow = axis === 'row';
  const title = isRow ? 'Row Height' : 'Column Width';
  const minVal = 1;
  const maxVal = isRow ? 409 : 255;
  const unitLabel = isRow ? 'points (pt)' : 'characters';
  const defaultUnitShort = isRow ? 'pt' : 'chars';
  const parsed = rawValue.trim() === '' ? NaN : Number(rawValue);
  const isValidPreview = Number.isFinite(parsed) && parsed >= minVal && parsed <= maxVal;
  const pxPreview = isValidPreview
    ? isRow
      ? rowHeightPtToPx(parsed, 1)
      : colWidthUnitsToPx(parsed, 1)
    : null;

  const handleSubmit = () => {
    const trimmed = rawValue.trim();
    const num = trimmed === '' ? NaN : Number(trimmed);
    if (!Number.isFinite(num) || num < minVal || num > maxVal) {
      setError(`Enter a number between ${minVal} and ${maxVal} ${defaultUnitShort}.`);
      return;
    }
    const rounded = isRow ? Math.round(num * 10) / 10 : Math.round(num * 100) / 100;
    onApply(rounded);
    onClose();
  };

  return createPortal(
    <div
      className="fixed inset-0 z-[9999] flex items-center justify-center bg-black/25 p-4"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div
        data-testid={isRow ? 'sheet-row-height-dialog' : 'sheet-col-width-dialog'}
        className="w-[320px] rounded border border-[#C8C6C4] bg-white text-[11px] text-[#201F1E] shadow-xl"
      >
        <div className="flex items-center justify-between border-b border-[#D2D0CE] bg-[#F3F2F1] px-3 py-2">
          <div className="flex items-center gap-1.5">
            <span className="font-semibold text-[#185A36]">{title}</span>
            <span className="rounded bg-[#E7F2EB] px-1.5 py-0.5 text-[10px] font-medium text-[#185A36]">
              {formatDimensionTarget(axis, indices)}
            </span>
          </div>
          <button
            type="button"
            aria-label={`Close ${title}`}
            onClick={onClose}
            className="rounded p-0.5 hover:bg-[#E1DFDD]"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>

        <form
          onSubmit={(e) => {
            e.preventDefault();
            handleSubmit();
          }}
          className="space-y-2.5 p-3"
        >
          <div>
            <label className="mb-1 block text-[10.5px] font-medium text-[#323130]">
              {title} ({unitLabel})
            </label>
            <div className="flex items-center gap-2">
              <input
                type="number"
                step="0.5"
                min={minVal}
                max={maxVal}
                autoFocus
                onFocus={(e) => e.currentTarget.select()}
                value={rawValue}
                placeholder={initialValue === null ? 'Mixed' : String(defaultValue)}
                onChange={(e) => {
                  setRawValue(e.target.value);
                  if (error) setError(null);
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Escape') {
                    e.stopPropagation();
                    onClose();
                  }
                }}
                className="w-full rounded border border-[#C8C6C4] px-2 py-1 text-[11px] tabular-nums focus:border-[#217346] focus:outline-none"
              />
              <span className="shrink-0 rounded border border-[#EDEBE9] bg-[#FAF9F8] px-1.5 py-1 text-[10px] tabular-nums text-[#605E5C]">
                {pxPreview !== null ? `≈ ${pxPreview} px` : '— px'}
              </span>
            </div>
            <div className="mt-1 flex items-center justify-between text-[10px] text-[#605E5C]">
              <span>
                Range: {minVal}–{maxVal} {defaultUnitShort}
              </span>
              <span>
                Default: {defaultValue} {defaultUnitShort}
              </span>
            </div>
          </div>

          {error && <p className="text-[10px] text-[#A4262C]">{error}</p>}

          <div className="flex items-center justify-between gap-2 pt-1">
            <button
              type="button"
              onClick={() => {
                onResetDefault();
                onClose();
              }}
              className="rounded border border-[#C8C6C4] bg-white px-2.5 py-1 text-[10.5px] text-[#323130] hover:bg-[#F3F2F1]"
            >
              Reset to Default
            </button>
            <div className="flex gap-1.5">
              <button
                type="button"
                onClick={onClose}
                className="rounded border border-[#C8C6C4] bg-white px-2.5 py-1 hover:bg-[#F3F2F1]"
              >
                Cancel
              </button>
              <button
                type="submit"
                className="rounded bg-[#217346] px-3 py-1 font-medium text-white hover:bg-[#185A36]"
              >
                OK
              </button>
            </div>
          </div>
        </form>
      </div>
    </div>,
    document.body,
  );
}
