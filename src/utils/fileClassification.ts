/**
 * File classification helpers for the multi-tool Visio + Spreadsheet workspace.
 */

export type DocumentToolMode = 'visio' | 'sheet';
export type FileKind = 'visio' | 'sheet' | 'unknown';
export type SpreadsheetSourceFormat = 'xlsx' | 'xlsm' | 'xls' | 'ods' | 'csv' | 'tsv' | 'new';

export const VISIO_EXTENSIONS = [
  '.vsdx',
  '.vssx',
  '.vstx',
  '.vsdm',
  '.vssm',
  '.vstm',
  '.vsd',
  '.vss',
  '.vst',
] as const;

export const SPREADSHEET_EXTENSIONS = [
  '.xlsx',
  '.xlsm',
  '.xls',
  '.ods',
  '.csv',
  '.tsv',
] as const;

export const ALL_OPEN_EXTENSIONS_STRING = [
  ...VISIO_EXTENSIONS,
  ...SPREADSHEET_EXTENSIONS,
].join(',');

export function getFileExtension(fileName: string): string {
  const trimmed = fileName.trim();
  const lastDot = trimmed.lastIndexOf('.');
  if (lastDot < 0 || lastDot === trimmed.length - 1) {
    return '';
  }
  return trimmed.slice(lastDot).toLowerCase();
}

export function isVisioFileName(fileName: string): boolean {
  const ext = getFileExtension(fileName);
  return (VISIO_EXTENSIONS as readonly string[]).includes(ext);
}

export function isSpreadsheetFileName(fileName: string): boolean {
  const ext = getFileExtension(fileName);
  return (SPREADSHEET_EXTENSIONS as readonly string[]).includes(ext);
}

export function classifyFileKind(fileName: string): FileKind {
  if (isVisioFileName(fileName)) return 'visio';
  if (isSpreadsheetFileName(fileName)) return 'sheet';
  return 'unknown';
}

export function detectWorkbookSourceFormat(fileName: string): SpreadsheetSourceFormat {
  switch (getFileExtension(fileName)) {
    case '.xlsx':
      return 'xlsx';
    case '.xlsm':
      return 'xlsm';
    case '.xls':
      return 'xls';
    case '.ods':
      return 'ods';
    case '.csv':
      return 'csv';
    case '.tsv':
      return 'tsv';
    default:
      return 'new';
  }
}
