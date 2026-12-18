import type { ExportSettings, MarginPresetId } from '../types/exportConfig.ts';
import type { PaperSizeId } from '../types/workbook.ts';

export interface PaperDimension {
  id: PaperSizeId;
  label: string;
  shortLabel: string;
  widthMm: number;
  heightMm: number;
}

export const PAPER_SIZES: Record<PaperSizeId, PaperDimension> = {
  A4: { id: 'A4', label: 'A4 (210 x 297 mm)', shortLabel: 'A4', widthMm: 210, heightMm: 297 },
  A3: { id: 'A3', label: 'A3 (297 x 420 mm)', shortLabel: 'A3', widthMm: 297, heightMm: 420 },
  Letter: { id: 'Letter', label: 'Letter (216 x 279 mm)', shortLabel: 'Letter', widthMm: 215.9, heightMm: 279.4 },
  Legal: { id: 'Legal', label: 'Legal (216 x 356 mm)', shortLabel: 'Legal', widthMm: 215.9, heightMm: 355.6 },
  F4: { id: 'F4', label: 'F4 / Folio (215 x 330 mm)', shortLabel: 'F4', widthMm: 215, heightMm: 330 },
  Tabloid: { id: 'Tabloid', label: 'Tabloid (279 x 432 mm)', shortLabel: 'Tabloid', widthMm: 279.4, heightMm: 431.8 },
};

export const MARGIN_PRESETS: Record<
  MarginPresetId,
  { id: MarginPresetId; label: string; top: number; right: number; bottom: number; left: number }
> = {
  narrow: { id: 'narrow', label: 'Narrow (8 mm)', top: 8, right: 8, bottom: 8, left: 8 },
  normal: { id: 'normal', label: 'Normal (14 mm)', top: 14, right: 14, bottom: 14, left: 14 },
  wide: { id: 'wide', label: 'Wide (20 mm)', top: 18, right: 20, bottom: 18, left: 20 },
};

export const DEFAULT_EXPORT_SETTINGS: ExportSettings = {
  paperSize: 'A4',
  orientation: 'auto',
  fitMode: 'fit-columns',
  marginPreset: 'narrow',
  themePreset: 'original',
  showGridlines: 'auto',
  showSheetTitle: false,
  showHeader: false,
  showFooter: false,
  showPageNumbers: false,
  showTimestamp: false,
  watermarkText: '',
  repeatHeaderRows: 0,
  repeatLeftCols: 0,
  minFontPt: 5.5,
  customScalePct: 100,
  trimEmptyRows: true,
  trimEmptyCols: true,
  formulaMode: 'values',
  sheetOverrides: {},
};

export function resolvePaperMm(
  paperId: PaperSizeId,
  orientation: 'portrait' | 'landscape',
): { widthMm: number; heightMm: number } {
  const spec = PAPER_SIZES[paperId];
  if (orientation === 'landscape') {
    return {
      widthMm: Math.max(spec.widthMm, spec.heightMm),
      heightMm: Math.min(spec.widthMm, spec.heightMm),
    };
  }
  return {
    widthMm: Math.min(spec.widthMm, spec.heightMm),
    heightMm: Math.max(spec.widthMm, spec.heightMm),
  };
}
