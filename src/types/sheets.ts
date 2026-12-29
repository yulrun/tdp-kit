/**
 * Canonical types for the multi-tool Spreadsheet (Excel / Google Sheets) module.
 * Designed to scale cleanly through Stages 2–7 without touching Visio types.
 */

export type WorkbookSourceFormat = 'new' | 'xlsx' | 'xlsm' | 'xls' | 'ods' | 'csv' | 'tsv';

export type SheetRibbonTabId =
  | 'home'
  | 'insert'
  | 'pageLayout'
  | 'formulas'
  | 'data'
  | 'review'
  | 'view';

export interface SWorkbookMetadata {
  fileName: string;
  title: string;
  creator?: string;
  createdAt?: string;
  modifiedAt?: string;
  sourceFormat: WorkbookSourceFormat;
  byteSize?: number;
  hasMacros?: boolean;
}

export interface SWorksheet {
  id: string;
  name: string;
  tabColor?: string;
  rowCount: number;
  colCount: number;
  showGridlines: boolean;
  showHeadings: boolean;
  frozenRows: number;
  frozenCols: number;
}

export interface SWorkbook {
  id: string;
  metadata: SWorkbookMetadata;
  sheets: SWorksheet[];
  activeSheetId: string;
  warnings: string[];
}

export interface OpenWorkbookSession {
  id: string;
  workbook: SWorkbook;
  activeSheetId: string;
  zoom: number;
  hasUnsavedChanges: boolean;
  lastAutoSavedAt: string | null;
}
