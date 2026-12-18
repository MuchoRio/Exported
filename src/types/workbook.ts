export type PaperSizeId = 'A4' | 'A3' | 'Letter' | 'Legal' | 'F4' | 'Tabloid';

export type CellScalar = string | number | boolean | null;

export type CellValueType =
  | 'string'
  | 'number'
  | 'boolean'
  | 'date'
  | 'formula'
  | 'error'
  | 'empty';

export interface CellBorderSide {
  style: 'thin' | 'medium' | 'thick' | 'dashed' | 'dotted' | 'double';
  color: string;
}

export interface CellStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  fontSize?: number;
  fontFamily?: string;
  fontColor?: string;
  bgColor?: string;
  align?: 'left' | 'center' | 'right';
  valign?: 'top' | 'middle' | 'bottom';
  wrapText?: boolean;
  numFmt?: string;
  borderTop?: CellBorderSide;
  borderRight?: CellBorderSide;
  borderBottom?: CellBorderSide;
  borderLeft?: CellBorderSide;
}

export interface CellData {
  row: number;
  col: number;
  address: string;
  rawValue: CellScalar;
  displayValue: string;
  formula?: string;
  type: CellValueType;
  style: CellStyle;
  isError?: boolean;
  errorCode?: string;
  evaluatedByEngine?: boolean;
}

export interface MergedRange {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

export interface ImageCropRect {
  l: number;
  t: number;
  r: number;
  b: number;
}

export interface SheetImage {
  id: string;
  mediaPath: string;
  mimeType: string;
  bytes: Uint8Array;
  dataUrl: string;
  fromCol: number;
  fromColOffEmu: number;
  fromRow: number;
  fromRowOffEmu: number;
  toCol: number;
  toColOffEmu: number;
  toRow: number;
  toRowOffEmu: number;
  extCxEmu?: number;
  extCyEmu?: number;
  srcRect?: ImageCropRect;
}

export interface ConditionalRule {
  sqref: string;
  type: 'expression' | 'cellIs';
  operator?: string;
  formula: string;
  dxfStyle: Partial<CellStyle>;
  priority: number;
}

export interface SheetData {
  name: string;
  index: number;
  rows: number;
  cols: number;
  cells: Record<string, CellData>;
  merges: MergedRange[];
  colWidths: Record<number, number>;
  rowHeights: Record<number, number>;
  frozenRows: number;
  frozenCols: number;
  defaultOrientation?: 'portrait' | 'landscape';
  images: SheetImage[];
  defaultRowHeightPt: number;
  defaultColWidthChars: number;
  hasExplicitBorders: boolean;
  fitToPage: boolean;
  pageScale?: number;
  paperSizeCode?: number;
}

export interface WorkbookData {
  id: string;
  fileName: string;
  fileSize: number;
  sourceType: 'xlsx' | 'csv' | 'tsv';
  sheets: SheetData[];
  parsedAt: number;
}

export interface ColumnStat {
  colIndex: number;
  colLetter: string;
  header: string;
  numericCount: number;
  sum: number;
  avg: number;
  min: number;
  max: number;
}

export interface FormulaErrorInfo {
  address: string;
  code: string;
  formula?: string;
  rawValue: string;
}

export interface SheetAnalytics {
  sheetName: string;
  totalRows: number;
  totalCols: number;
  nonEmptyCells: number;
  formulaCount: number;
  evaluatedFormulaCount: number;
  errorCells: FormulaErrorInfo[];
  columnStats: ColumnStat[];
  emptyRowsTrimmed: number;
  emptyColsTrimmed: number;
}

export type FitMode = 'fit-columns' | 'auto-content' | 'fit-page' | 'tile-actual';

export interface SheetRecommendation {
  paperSize: PaperSizeId;
  orientation: 'portrait' | 'landscape';
  fitMode: FitMode;
  repeatHeaderRows: number;
  minFontPt: number;
  reasons: string[];
}
