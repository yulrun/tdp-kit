/**
 * Canonical types for the multi-tool Spreadsheet (Excel / Google Sheets) module.
 * Pure TypeScript types — zero React / DOM dependencies.
 * Designed to scale cleanly through Stages 2–7 without touching Visio types.
 */

export type WorkbookSourceFormat = 'new' | 'xlsx' | 'xlsm' | 'xls' | 'ods' | 'csv' | 'tsv';
export type SpreadsheetFormat = 'xlsx' | 'xlsm' | 'xls' | 'ods' | 'csv' | 'tsv';
export type SpreadsheetWritableFormat = 'xlsx' | 'xlsm' | 'ods' | 'csv' | 'tsv';

export type SheetRibbonTabId =
  | 'home'
  | 'insert'
  | 'pageLayout'
  | 'formulas'
  | 'data'
  | 'review'
  | 'view';

export type SCellValueType = 'empty' | 'string' | 'number' | 'boolean' | 'error';

export type SCellErrorCode =
  | '#DIV/0!'
  | '#N/A'
  | '#NAME?'
  | '#NULL!'
  | '#NUM!'
  | '#REF!'
  | '#VALUE!'
  | '#SPILL!'
  | '#CALC!';

export type SCellValue = string | number | boolean | null;

export interface SCellRef {
  row: number; // 0-based
  col: number; // 0-based
}

export interface SRangeRef {
  startRow: number; // 0-based inclusive
  startCol: number; // 0-based inclusive
  endRow: number; // 0-based inclusive
  endCol: number; // 0-based inclusive
}

export type SMergedRange = SRangeRef;

export type SBorderStyle =
  | 'hair'
  | 'thin'
  | 'medium'
  | 'thick'
  | 'dashed'
  | 'dotted'
  | 'double'
  | 'dashDot'
  | 'dashDotDot'
  | 'slantDashDot';

export type SBorderWeight = 'thin' | 'medium' | 'thick';
export type SBorderLineStyle = 'solid' | 'dashed' | 'dotted' | 'double';

export interface SCellBorderSide {
  style: SBorderStyle;
  color?: string; // #RRGGBB
  weight?: SBorderWeight;
}

export interface SCellBorders {
  top?: SCellBorderSide;
  right?: SCellBorderSide;
  bottom?: SCellBorderSide;
  left?: SCellBorderSide;
}

export interface SCellFont {
  family?: string;
  size?: number; // points
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string; // #RRGGBB
}

export interface SCellFill {
  color?: string; // #RRGGBB
  pattern?: 'solid' | 'none';
}

export interface SCellAlignment {
  horizontal?: 'left' | 'center' | 'right' | 'justify';
  vertical?: 'top' | 'middle' | 'bottom';
  wrapText?: boolean;
  indent?: number;
  textRotation?: number;
}

export interface SCellStyle {
  id: string;
  numFmt?: string;
  numFmtId?: number;
  font?: SCellFont;
  fill?: SCellFill;
  borders?: SCellBorders;
  alignment?: SCellAlignment;
}

export interface SCell {
  value: SCellValue;
  type: SCellValueType;
  formula?: string; // stored without leading '=' (e.g. "SUM(A1:A5)")
  spilledFrom?: string; // anchor cellKey "row:col" for dynamic array spill outputs
  styleId?: string;
  comment?: string;
  hyperlink?: string;
}

export interface SRowMeta {
  height?: number; // points
  hidden?: boolean;
  styleId?: string;
}

export interface SColMeta {
  width?: number; // Excel character width units (~7-8px per unit)
  hidden?: boolean;
  styleId?: string;
}

export interface SNamedRange {
  name: string;
  formula: string;
  sheetId?: string;
  comment?: string;
}

export interface SPrintSetup {
  orientation?: 'portrait' | 'landscape';
  paperSize?: number;
  scale?: number;
  fitToWidth?: number;
  fitToHeight?: number;
  marginTop?: number; // inches
  marginBottom?: number;
  marginLeft?: number;
  marginRight?: number;
  gridLines?: boolean;
  headings?: boolean;
}

export type SConditionalFormatOperator =
  | 'greaterThan'
  | 'lessThan'
  | 'between'
  | 'equalTo'
  | 'notEqualTo'
  | 'textContains'
  | 'blank'
  | 'notBlank'
  | 'duplicateValues'
  | 'uniqueValues'
  | 'topN'
  | 'bottomN'
  | 'aboveAverage'
  | 'belowAverage'
  | 'dataBar'
  | 'colorScale'
  | 'formula';

export interface SConditionalFormatStyle {
  fillColor?: string;
  textColor?: string;
  bold?: boolean;
  italic?: boolean;
  barColor?: string;
  minColor?: string;
  midColor?: string;
  maxColor?: string;
}

export interface SConditionalFormatRule {
  id: string;
  range: SRangeRef;
  operator: SConditionalFormatOperator;
  value1?: string;
  value2?: string;
  style: SConditionalFormatStyle;
  stopIfTrue?: boolean;
  priority?: number;
}

export interface SAutoFilterColumn {
  allowedValues?: string[];
  search?: string;
}

export interface SAutoFilterState {
  range: SRangeRef;
  columns: Record<number, SAutoFilterColumn>;
}

export interface SParseWarning {
  code: string;
  message: string;
  context?: string;
}

export interface SWorkbookMetadata {
  fileName: string;
  title: string;
  subject?: string;
  creator?: string;
  createdAt?: string;
  modifiedAt?: string;
  sourceFormat: WorkbookSourceFormat;
  byteSize?: number;
  hasMacros?: boolean;
  legacyUpgradeRequired?: boolean;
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
  cells: Record<string, SCell>; // sparse map keyed by "${row}:${col}"
  merges: SMergedRange[];
  colMeta: Record<number, SColMeta>;
  rowMeta: Record<number, SRowMeta>;
  defaultColWidth?: number;
  defaultRowHeight?: number;
  printSetup?: SPrintSetup;
  conditionalFormats?: SConditionalFormatRule[];
  autoFilter?: SAutoFilterState;
  xmlPath?: string;
  sheetId?: number;
  rId?: string;
  hidden?: boolean;
}

export interface SWorkbook {
  id: string;
  metadata: SWorkbookMetadata;
  sheets: SWorksheet[];
  activeSheetId: string;
  styles: Record<string, SCellStyle>;
  namedRanges: SNamedRange[];
  date1904?: boolean;
  rawArchiveBytes?: Uint8Array;
  preservedParts?: string[];
  warnings: string[];
  parseWarnings?: SParseWarning[];
}

export interface OpenWorkbookSession {
  id: string;
  workbook: SWorkbook;
  activeSheetId: string;
  zoom: number;
  hasUnsavedChanges: boolean;
  lastAutoSavedAt: string | null;
  canUndo: boolean;
  canRedo: boolean;
  undoLabel: string | null;
  redoLabel: string | null;
  circularRefs: string[];
  formulaCount: number;
}
