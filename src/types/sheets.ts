/**
 * Canonical types for the multi-tool Spreadsheet (Excel / Google Sheets) module.
 * Pure TypeScript types — zero React / DOM dependencies.
 * Designed to scale cleanly through Stages 2–7 without touching Visio types.
 */

export type WorkbookSourceFormat = 'new' | 'xlsx' | 'xlsm' | 'xls' | 'ods' | 'csv' | 'tsv';
export type SpreadsheetFormat = 'xlsx' | 'xlsm' | 'xls' | 'ods' | 'csv' | 'tsv';
export type SpreadsheetWritableFormat = 'xlsx' | 'xlsm' | 'ods' | 'csv' | 'tsv';

export type SheetRibbonTabId = 'home' | 'tools' | 'view';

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
  horizontalCentered?: boolean;
  verticalCentered?: boolean;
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

export interface SDrawingCellPoint {
  col: number; // 0-based
  colOffEmu: number; // EMUs (9525 = 1px @ 96 DPI)
  row: number; // 0-based
  rowOffEmu: number; // EMUs
}

export type SDrawingAnchor =
  | {
      type: 'twoCell';
      from: SDrawingCellPoint;
      to: SDrawingCellPoint;
      editAs?: 'twoCell' | 'oneCell' | 'absolute';
    }
  | {
      type: 'oneCell';
      from: SDrawingCellPoint;
      widthEmu: number;
      heightEmu: number;
    }
  | {
      type: 'absolute';
      xEmu: number;
      yEmu: number;
      widthEmu: number;
      heightEmu: number;
    };

export type SDrawingDashStyle =
  | 'solid'
  | 'sysDot'
  | 'sysDash'
  | 'dash'
  | 'dashDot'
  | 'lgDash'
  | 'lgDashDot'
  | 'lgDashDotDot'
  | 'dot';

export interface SDrawingArrowEnd {
  type: 'none' | 'triangle' | 'stealth' | 'diamond' | 'oval' | 'arrow';
  width?: 'sm' | 'med' | 'lg';
  length?: 'sm' | 'med' | 'lg';
}

export interface SDrawingStroke {
  color?: string; // #RRGGBB
  opacity?: number; // 0..1
  widthEmu?: number; // EMUs (9525 = 1px @ 96 DPI)
  dash?: SDrawingDashStyle;
  cap?: 'flat' | 'rnd' | 'sq';
  join?: 'round' | 'bevel' | 'miter';
  headEnd?: SDrawingArrowEnd;
  tailEnd?: SDrawingArrowEnd;
  noLine?: boolean;
}

export interface SDrawingFill {
  type: 'none' | 'solid';
  color?: string; // #RRGGBB
  opacity?: number; // 0..1
}

export interface SDrawingGroupSubBox {
  u0: number; // normalized [0..1] within group anchor
  v0: number;
  u1: number;
  v1: number;
}

export interface SDrawingShape {
  id: string;
  name?: string;
  kind: 'shape' | 'connector';
  preset: string; // e.g. 'line', 'straightConnector1', 'rect', 'ellipse', ...
  anchor: SDrawingAnchor;
  groupSubBox?: SDrawingGroupSubBox;
  flipH?: boolean;
  flipV?: boolean;
  rotationDeg?: number;
  adjustValues?: Record<string, number>;
  stroke?: SDrawingStroke;
  fill?: SDrawingFill;
  text?: string;
  textColor?: string;
  fontSizePt?: number;
  fontFamily?: string;
  textAlign?: 'left' | 'center' | 'right';
  verticalAlign?: 'top' | 'middle' | 'bottom';
  hidden?: boolean;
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
  drawings?: SDrawingShape[];
  drawingsDirty?: boolean;
  drawingPath?: string;
  drawingRelId?: string;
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
  selectionBySheet?: Record<string, { activeCell: SCellRef; selection: SRangeRef }>;
  hasUnsavedChanges: boolean;
  lastAutoSavedAt: string | null;
  canUndo: boolean;
  canRedo: boolean;
  undoLabel: string | null;
  redoLabel: string | null;
  circularRefs: string[];
  formulaCount: number;
}
