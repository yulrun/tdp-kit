/**
 * CSV / TSV codec via `papaparse`.
 * Pure TypeScript — zero React / DOM imports.
 */

import Papa from 'papaparse';
import type { SWorkbook } from '../../../../types/sheets';
import { cellKey } from '../../cellAddress';
import {
  DEFAULT_CELL_STYLE,
  DEFAULT_STYLE_ID,
  getBaseWorkbookTitle,
  getWorksheetUsedBounds,
  parseLiteralValue,
} from '../../workbookFactory';

const textDecoder = new TextDecoder('utf-8');
const textEncoder = new TextEncoder();

/** Reads a UTF-8 `.csv` or `.tsv` file (stripping optional BOM) into a single-sheet `SWorkbook`. */
export function readDelimitedBytes(
  bytes: Uint8Array,
  fileName: string,
  format: 'csv' | 'tsv',
): SWorkbook {
  let text = textDecoder.decode(bytes);
  if (text.startsWith('\uFEFF')) {
    text = text.slice(1);
  }

  const parsed = Papa.parse<string[]>(text, {
    delimiter: format === 'tsv' ? '\t' : ',',
    skipEmptyLines: false,
  });

  const rows = parsed.data ?? [];
  const cells: Record<string, { value: string | number | boolean | null; type: 'empty' | 'string' | 'number' | 'boolean' | 'error' }> = {};
  let maxRow = 0;
  let maxCol = 0;

  for (let r = 0; r < rows.length; r += 1) {
    const row = rows[r];
    if (!Array.isArray(row)) continue;
    // Skip trailing solitary empty row caused by final newline
    if (r === rows.length - 1 && row.length === 1 && row[0] === '') {
      continue;
    }
    for (let c = 0; c < row.length; c += 1) {
      const raw = row[c] ?? '';
      const parsedCell = parseLiteralValue(raw);
      if (parsedCell.type === 'empty') continue;
      cells[cellKey(r, c)] = parsedCell;
      if (r + 1 > maxRow) maxRow = r + 1;
      if (c + 1 > maxCol) maxCol = c + 1;
    }
  }

  const sheetId = `ws-${format}-1`;
  const sheetName = getBaseWorkbookTitle(fileName).slice(0, 31) || 'Sheet1';
  const now = new Date().toISOString();

  const warnings = (parsed.errors ?? []).map(
    (e) => `Row ${(e.row ?? 0) + 1}: ${e.message}`,
  );

  return {
    id: `wb-${Date.now()}`,
    metadata: {
      fileName,
      title: getBaseWorkbookTitle(fileName),
      createdAt: now,
      modifiedAt: now,
      sourceFormat: format,
      byteSize: bytes.byteLength,
      hasMacros: false,
      legacyUpgradeRequired: false,
    },
    sheets: [
      {
        id: sheetId,
        name: sheetName,
        sheetId: 1,
        rowCount: Math.max(100, maxRow),
        colCount: Math.max(26, maxCol),
        showGridlines: true,
        showHeadings: true,
        frozenRows: 0,
        frozenCols: 0,
        cells,
        merges: [],
        colMeta: {},
        rowMeta: {},
      },
    ],
    activeSheetId: sheetId,
    styles: {
      [DEFAULT_STYLE_ID]: {
        ...DEFAULT_CELL_STYLE,
        font: DEFAULT_CELL_STYLE.font ? { ...DEFAULT_CELL_STYLE.font } : undefined,
      },
    },
    namedRanges: [],
    warnings,
    parseWarnings: warnings.map((message) => ({ code: 'CSV_PARSE', message })),
  };
}

/** Serializes the active (or specified) worksheet of an `SWorkbook` into UTF-8 `.csv` or `.tsv` bytes. */
export function writeDelimitedBytes(
  workbook: SWorkbook,
  format: 'csv' | 'tsv',
  sheetId?: string,
): Uint8Array {
  const targetId = sheetId ?? workbook.activeSheetId;
  const ws = workbook.sheets.find((s) => s.id === targetId) ?? workbook.sheets[0];
  if (!ws) return textEncoder.encode('');

  const bounds = getWorksheetUsedBounds(ws);
  if (bounds.maxRow < 0 || bounds.maxCol < 0) {
    return textEncoder.encode('');
  }

  const matrix: string[][] = [];
  for (let r = 0; r <= bounds.maxRow; r += 1) {
    const row: string[] = [];
    for (let c = 0; c <= bounds.maxCol; c += 1) {
      const cell = ws.cells[cellKey(r, c)];
      if (!cell || cell.type === 'empty' || cell.value === null) {
        row.push('');
      } else if (cell.type === 'boolean') {
        row.push(cell.value ? 'TRUE' : 'FALSE');
      } else {
        row.push(String(cell.value));
      }
    }
    matrix.push(row);
  }

  const serialized = Papa.unparse(matrix, {
    delimiter: format === 'tsv' ? '\t' : ',',
    newline: '\n',
  });
  return textEncoder.encode(serialized);
}
