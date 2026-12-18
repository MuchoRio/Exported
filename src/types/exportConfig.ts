import type { FitMode, ImageCropRect, PaperSizeId } from './workbook.ts';

export type OrientationSetting = 'auto' | 'portrait' | 'landscape';
export type MarginPresetId = 'narrow' | 'normal' | 'wide';
export type ThemePresetId = 'original' | 'corporate' | 'minimal';
export type FormulaDisplayMode = 'values' | 'formulas';
export type GridlinesMode = 'auto' | 'always' | 'never';

export interface SheetOverride {
  selected?: boolean;
  hiddenCols?: number[];
  printArea?: string;
}

export interface ExportSettings {
  paperSize: PaperSizeId;
  orientation: OrientationSetting;
  fitMode: FitMode;
  marginPreset: MarginPresetId;
  themePreset: ThemePresetId;
  showGridlines: GridlinesMode;
  showSheetTitle: boolean;
  showHeader: boolean;
  showFooter: boolean;
  showPageNumbers: boolean;
  showTimestamp: boolean;
  watermarkText: string;
  repeatHeaderRows: number;
  repeatLeftCols: number;
  minFontPt: number;
  customScalePct: number;
  trimEmptyRows: boolean;
  trimEmptyCols: boolean;
  formulaMode: FormulaDisplayMode;
  sheetOverrides: Record<string, SheetOverride>;
}

export interface LayoutCellBox {
  row: number;
  col: number;
  xMm: number;
  yMm: number;
  widthMm: number;
  heightMm: number;
  rowSpan: number;
  colSpan: number;
  lines: string[];
  fontSizePt: number;
  lineHeightMm: number;
  wrapText: boolean;
  style: {
    bold: boolean;
    italic: boolean;
    underline: boolean;
    strike: boolean;
    fontColor: string;
    bgColor?: string;
    align: 'left' | 'center' | 'right';
    valign: 'top' | 'middle' | 'bottom';
    isError: boolean;
    isHeaderRepeat: boolean;
    borderTop?: { style: string; color: string };
    borderRight?: { style: string; color: string };
    borderBottom?: { style: string; color: string };
    borderLeft?: { style: string; color: string };
  };
}

export interface LayoutImageBox {
  id: string;
  mediaPath: string;
  mimeType: string;
  bytes: Uint8Array;
  dataUrl: string;
  xMm: number;
  yMm: number;
  widthMm: number;
  heightMm: number;
  srcRect?: ImageCropRect;
}

export interface PaginatedPage {
  pageNumber: number;
  sheetName: string;
  sheetIndex: number;
  widthMm: number;
  heightMm: number;
  orientation: 'portrait' | 'landscape';
  marginMm: { top: number; right: number; bottom: number; left: number };
  scaleFactor: number;
  effectiveFontPt: number;
  tileColIndex: number;
  tileColTotal: number;
  cells: LayoutCellBox[];
  images: LayoutImageBox[];
  showGridlines: boolean;
  headerTitle?: string;
}

export interface PaginatedDocument {
  pages: PaginatedPage[];
  totalPages: number;
  generatedAtIso: string;
}
