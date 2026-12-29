/**
 * Unified spreadsheet I/O dispatcher supporting `.xlsx`, `.xlsm`, `.xls`,
 * `.ods`, `.csv`, and `.tsv`.
 * Pure TypeScript — zero React / DOM imports.
 */

import JSZip from 'jszip';
import type {
  SpreadsheetFormat,
  SpreadsheetWritableFormat,
  SWorkbook,
} from '../../../types/sheets';
import { readDelimitedBytes, writeDelimitedBytes } from './csv/codec';
import { readOdsBytes } from './ods/reader';
import { writeOdsBytes } from './ods/writer';
import { readXlsBytes } from './xls/reader';
import { readXlsxBytes } from './xlsx/reader';
import { writeXlsxBytes } from './xlsx/writer';

const OLE2_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

function isOle2Bytes(bytes: Uint8Array): boolean {
  if (bytes.length < 8) return false;
  for (let i = 0; i < OLE2_MAGIC.length; i += 1) {
    if (bytes[i] !== OLE2_MAGIC[i]) return false;
  }
  return true;
}

function isZipBytes(bytes: Uint8Array): boolean {
  return bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b;
}

/** Detects spreadsheet format from file extension with magic-bytes fallback. */
export async function detectSpreadsheetFormat(
  bytes: Uint8Array,
  fileName: string,
): Promise<SpreadsheetFormat> {
  const lower = fileName.trim().toLowerCase();

  // Check magic bytes first for binary container disambiguation
  if (isOle2Bytes(bytes)) {
    return 'xls';
  }
  if (isZipBytes(bytes)) {
    if (lower.endsWith('.ods')) return 'ods';
    if (lower.endsWith('.xlsm')) return 'xlsm';
    if (lower.endsWith('.xlsx')) return 'xlsx';
    try {
      const zip = await JSZip.loadAsync(bytes);
      if (zip.file('content.xml') && !zip.file('xl/workbook.xml')) return 'ods';
      if (Object.keys(zip.files).some((k) => /vbaProject\.bin$/i.test(k))) return 'xlsm';
    } catch {
      // fall through to extension
    }
    return 'xlsx';
  }

  if (lower.endsWith('.tsv') || lower.endsWith('.tab')) return 'tsv';
  if (lower.endsWith('.csv')) return 'csv';
  if (lower.endsWith('.ods')) return 'ods';
  if (lower.endsWith('.xls')) return 'xls';
  if (lower.endsWith('.xlsm')) return 'xlsm';
  return 'xlsx';
}

/** Reads any supported spreadsheet format into a canonical `SWorkbook`. */
export async function readWorkbookBytes(
  bytes: Uint8Array,
  fileName: string,
): Promise<SWorkbook> {
  const fmt = await detectSpreadsheetFormat(bytes, fileName);
  switch (fmt) {
    case 'xlsx':
    case 'xlsm':
      return readXlsxBytes(bytes, fileName);
    case 'xls':
      return readXlsBytes(bytes, fileName);
    case 'csv':
    case 'tsv':
      return readDelimitedBytes(bytes, fileName, fmt);
    case 'ods':
      return readOdsBytes(bytes, fileName);
  }
}

/** Normalizes target save format (upgrades legacy `.xls` to `.xlsx`). */
export function resolveWritableFormat(
  format?: SpreadsheetFormat | 'new',
): SpreadsheetWritableFormat {
  if (!format || format === 'new' || format === 'xls') return 'xlsx';
  return format;
}

/** Serializes an `SWorkbook` into the requested output format bytes. */
export async function writeWorkbookBytes(
  workbook: SWorkbook,
  format?: SpreadsheetFormat | 'new',
): Promise<Uint8Array> {
  const target = resolveWritableFormat(format ?? workbook.metadata.sourceFormat);
  switch (target) {
    case 'xlsx':
    case 'xlsm':
      return writeXlsxBytes(workbook, target);
    case 'csv':
    case 'tsv':
      return writeDelimitedBytes(workbook, target);
    case 'ods':
      return writeOdsBytes(workbook);
  }
}
