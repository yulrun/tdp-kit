/**
 * Pure TypeScript Google Sheets public/shared URL importer.
 * Zero React / DOM imports.
 *
 * Converts standard Google Sheets URLs into the public `.xlsx` export endpoint
 * (`https://docs.google.com/spreadsheets/d/<ID>/export?format=xlsx`) — no OAuth required
 * for sheets shared as "Anyone with the link can view" or "Published to the web".
 */

export interface ParsedGoogleSheetUrl {
  spreadsheetId: string;
  gid?: string;
  exportUrl: string;
}

export interface GoogleSheetFetchResult {
  bytes: Uint8Array;
  fileName: string;
  spreadsheetId: string;
  gid?: string;
}

const SPREADSHEET_ID_RE =
  /^https?:\/\/docs\.google\.com\/spreadsheets\/(?:u\/\d+\/)?d\/(?:e\/)?([a-zA-Z0-9_-]{12,})(?:\/|$|\?|#)/i;

const GID_RE = /(?:[?&#])gid=(\d+)/i;

/**
 * Parses a Google Sheets URL and returns its spreadsheet ID, optional `gid`,
 * and direct `.xlsx` export URL. Returns `null` if the URL is not a valid Google Sheets link.
 */
export function parseGoogleSheetsUrl(rawUrl: string): ParsedGoogleSheetUrl | null {
  const trimmed = rawUrl.trim();
  if (!trimmed) return null;

  const normalized = /^https?:\/\//i.test(trimmed) ? trimmed : `https://${trimmed}`;
  const match = SPREADSHEET_ID_RE.exec(normalized);
  if (!match) return null;

  const spreadsheetId = match[1];
  const isPublishedE = /\/spreadsheets\/(?:u\/\d+\/)?d\/e\//i.test(normalized);
  const gidMatch = GID_RE.exec(normalized);
  const gid = gidMatch?.[1];

  const base = isPublishedE
    ? `https://docs.google.com/spreadsheets/d/e/${spreadsheetId}/pub?output=xlsx`
    : `https://docs.google.com/spreadsheets/d/${spreadsheetId}/export?format=xlsx`;

  const exportUrl = gid ? `${base}&gid=${gid}` : base;

  return {
    spreadsheetId,
    gid,
    exportUrl,
  };
}

function extractFilenameFromContentDisposition(header: string | null): string | null {
  if (!header) return null;
  const utf8Match = /filename\*=UTF-8''([^;\r\n]+)/i.exec(header);
  if (utf8Match?.[1]) {
    try {
      return decodeURIComponent(utf8Match[1].trim().replace(/^["']|["']$/g, ''));
    } catch {
      // fall through
    }
  }
  const plainMatch = /filename="?([^";\r\n]+)"?/i.exec(header);
  if (plainMatch?.[1]) {
    return plainMatch[1].trim();
  }
  return null;
}

/**
 * Fetches a public/shared Google Sheet as `.xlsx` bytes.
 * Accepts an optional `fetchImpl` for unit testing.
 */
export async function fetchGoogleSheetAsXlsx(
  rawUrl: string,
  fetchImpl: typeof fetch = fetch,
): Promise<GoogleSheetFetchResult> {
  const parsed = parseGoogleSheetsUrl(rawUrl);
  if (!parsed) {
    throw new Error(
      'Invalid Google Sheets URL. Expected a link like https://docs.google.com/spreadsheets/d/...',
    );
  }

  let response: Response;
  try {
    response = await fetchImpl(parsed.exportUrl, {
      method: 'GET',
      mode: 'cors',
      credentials: 'omit',
    });
  } catch (err) {
    const detail = err instanceof Error ? err.message : String(err);
    throw new Error(
      `Could not download Google Sheet (${detail}). Ensure the sheet is shared as "Anyone with the link" or published to the web, or download it as .xlsx from Google Sheets and open the file directly.`,
    );
  }

  if (!response.ok) {
    if (response.status === 401 || response.status === 403) {
      throw new Error(
        'Access denied (HTTP 401/403). Make sure the Google Sheet sharing is set to "Anyone with the link can view".',
      );
    }
    if (response.status === 404) {
      throw new Error('Google Sheet not found (HTTP 404). Check the spreadsheet URL.');
    }
    throw new Error(`Google Sheets export failed with HTTP ${response.status}.`);
  }

  const buffer = await response.arrayBuffer();
  const bytes = new Uint8Array(buffer);

  // Verify ZIP magic bytes ("PK") so an HTML login redirect isn't misread as a workbook
  if (bytes.length < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
    throw new Error(
      'Google Sheets did not return a valid .xlsx workbook (the sheet may require sign-in or is not publicly shared).',
    );
  }

  const headerName = extractFilenameFromContentDisposition(
    response.headers.get('content-disposition'),
  );
  const rawName = headerName || `GoogleSheet-${parsed.spreadsheetId.slice(0, 8)}.xlsx`;
  const fileName = rawName.toLowerCase().endsWith('.xlsx') ? rawName : `${rawName}.xlsx`;

  return {
    bytes,
    fileName,
    spreadsheetId: parsed.spreadsheetId,
    gid: parsed.gid,
  };
}
