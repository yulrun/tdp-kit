import { useState, type FormEvent } from 'react';
import { Globe, Loader2, X } from 'lucide-react';
import { fetchGoogleSheetAsXlsx, parseGoogleSheetsUrl } from '@/core/sheets/formats/googleSheets';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';

interface ImportGoogleSheetDialogProps {
  open: boolean;
  onClose: () => void;
}

export function ImportGoogleSheetDialog({ open, onClose }: ImportGoogleSheetDialogProps) {
  const [url, setUrl] = useState('');
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  if (!open) return null;

  const parsed = parseGoogleSheetsUrl(url);

  const handleSubmit = async (e: FormEvent) => {
    e.preventDefault();
    if (!url.trim()) return;
    setLoading(true);
    setError(null);
    try {
      const { bytes, fileName } = await fetchGoogleSheetAsXlsx(url);
      await useWorkspaceStore.getState().openAnyFileBytes(bytes, fileName);
      setUrl('');
      onClose();
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setLoading(false);
    }
  };

  return (
    <div
      data-testid="import-google-sheet-dialog"
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/40 p-4"
    >
      <div className="w-full max-w-[460px] rounded border border-[#C8C6C4] bg-white shadow-xl">
        <div className="flex items-center justify-between border-b border-[#EDEBE9] bg-[#F3F2F1] px-4 py-2.5">
          <div className="flex items-center gap-2 text-[13px] font-semibold text-[#185A36]">
            <Globe className="h-4 w-4 text-[#217346]" />
            <span>Open Public Google Sheet</span>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded p-1 text-[#605E5C] hover:bg-[#E1DFDD]"
            aria-label="Close"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <form onSubmit={handleSubmit} className="space-y-3 p-4 text-[12px] text-[#323130]">
          <p className="text-[11.5px] text-[#605E5C]">
            Paste a link to a publicly shared Google Sheet (<em>&ldquo;Anyone with the link can view&rdquo;</em>). OpenVisio Pro downloads it directly as an <code>.xlsx</code> workbook with formulas, styles, and sheets intact.
          </p>

          <label className="block space-y-1">
            <span className="font-medium text-[#323130]">Google Sheets URL</span>
            <input
              type="url"
              autoFocus
              required
              value={url}
              onChange={(e) => {
                setUrl(e.target.value);
                if (error) setError(null);
              }}
              placeholder="https://docs.google.com/spreadsheets/d/..."
              className="w-full rounded border border-[#C8C6C4] px-2.5 py-1.5 text-[12px] focus:border-[#217346] focus:outline-none"
            />
          </label>

          {url.trim() && parsed && (
            <div className="rounded bg-[#E7F2EB] px-2.5 py-1.5 text-[11px] text-[#185A36]">
              Spreadsheet ID detected: <span className="font-mono">{parsed.spreadsheetId}</span>
              {parsed.gid ? ` (tab gid=${parsed.gid})` : ''}
            </div>
          )}

          {error && (
            <div className="rounded border border-[#C00000]/30 bg-[#FDE8E8] px-2.5 py-2 text-[11.5px] text-[#A4262C]">
              {error}
            </div>
          )}

          <div className="flex items-center justify-end gap-2 pt-1">
            <button
              type="button"
              onClick={onClose}
              disabled={loading}
              className="rounded border border-[#C8C6C4] bg-white px-3 py-1.5 text-[12px] hover:bg-[#F3F2F1] disabled:opacity-50"
            >
              Cancel
            </button>
            <button
              type="submit"
              disabled={loading || !url.trim()}
              className="flex items-center gap-1.5 rounded bg-[#217346] px-3 py-1.5 text-[12px] font-semibold text-white hover:bg-[#185A36] disabled:opacity-50"
            >
              {loading && <Loader2 className="h-3.5 w-3.5 animate-spin" />}
              <span>{loading ? 'Importing...' : 'Open Sheet'}</span>
            </button>
          </div>
        </form>
      </div>
    </div>
  );
}
