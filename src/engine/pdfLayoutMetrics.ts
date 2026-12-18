import type { ExportSettings, LayoutCellBox } from '../types/exportConfig.ts';
import type { CellData, MergedRange, SheetData } from '../types/workbook.ts';
import { makeCellKey } from './cellRef.ts';

function charWidthMm(fontPt: number, bold: boolean): number {
  return fontPt * 0.3528 * (bold ? 0.54 : 0.49);
}

export function wrapTextLines(
  text: string,
  maxWidthMm: number,
  fontPt: number,
  bold: boolean,
): string[] {
  if (!text) return [''];
  const cw = Math.max(0.65, charWidthMm(fontPt, bold));
  const maxChars = Math.max(1, Math.floor(maxWidthMm / cw));
  const lines: string[] = [];

  for (const paragraph of text.split(/\r?\n/)) {
    if (paragraph.length <= maxChars) {
      lines.push(paragraph);
      continue;
    }
    let current = '';
    const words = paragraph.split(/(\s+)/);
    for (const part of words) {
      if (!part) continue;
      if (part.length > maxChars) {
        if (current.trim().length > 0) {
          lines.push(current.trimEnd());
          current = '';
        }
        for (let i = 0; i < part.length; i += maxChars) {
          const slice = part.slice(i, i + maxChars);
          if (i + maxChars < part.length) lines.push(slice);
          else current = slice;
        }
      } else if (current.length + part.length <= maxChars) {
        current += part;
      } else {
        if (current.trim().length > 0) lines.push(current.trimEnd());
        current = part.trimStart();
      }
    }
    if (current.length > 0) lines.push(current.trimEnd());
  }
  return lines.length > 0 ? lines : [''];
}

export function resolveCellText(cell: CellData | undefined, formulaMode: ExportSettings['formulaMode']): string {
  if (!cell) return '';
  if (formulaMode === 'formulas' && cell.formula) {
    return cell.formula.startsWith('=') ? cell.formula : `=${cell.formula}`;
  }
  return cell.displayValue;
}

export function resolveMergedBorders(
  sheet: SheetData,
  merge: MergedRange | undefined,
  baseCell: CellData | undefined,
) {
  const base = baseCell?.style ?? {};
  if (!merge) {
    return {
      borderTop: base.borderTop,
      borderRight: base.borderRight,
      borderBottom: base.borderBottom,
      borderLeft: base.borderLeft,
    };
  }
  const topRight = sheet.cells[makeCellKey(merge.startRow, merge.endCol)]?.style;
  const bottomLeft = sheet.cells[makeCellKey(merge.endRow, merge.startCol)]?.style;
  const bottomRight = sheet.cells[makeCellKey(merge.endRow, merge.endCol)]?.style;

  return {
    borderTop: base.borderTop ?? topRight?.borderTop,
    borderRight: topRight?.borderRight ?? bottomRight?.borderRight ?? base.borderRight,
    borderBottom: bottomLeft?.borderBottom ?? bottomRight?.borderBottom ?? base.borderBottom,
    borderLeft: base.borderLeft ?? bottomLeft?.borderLeft,
  };
}

export function resolveCellBoxStyle(
  sheet: SheetData,
  merge: MergedRange | undefined,
  cell: CellData | undefined,
  rowOffset: number,
  isHeaderRepeat: boolean,
  settings: ExportSettings,
): LayoutCellBox['style'] {
  const base = cell?.style ?? {};
  const isError = Boolean(cell?.isError);
  let fontColor = base.fontColor ?? '#18181B';
  let bgColor = base.bgColor;
  let bold = Boolean(base.bold);

  if (settings.themePreset === 'corporate') {
    bgColor = isHeaderRepeat ? '#0F766E' : rowOffset % 2 === 1 ? '#F8FAFC' : undefined;
    fontColor = isHeaderRepeat ? '#FFFFFF' : '#1E293B';
    bold = isHeaderRepeat || bold;
  } else if (settings.themePreset === 'minimal') {
    bgColor = undefined;
    fontColor = '#111827';
  }

  if (isError) {
    fontColor = '#B91C1C';
    bgColor = bgColor ?? '#FEF2F2';
  }

  const align =
    base.align ??
    (cell?.type === 'number' || cell?.type === 'date' ? 'right' : 'left');

  const borders = resolveMergedBorders(sheet, merge, cell);

  return {
    bold,
    italic: Boolean(base.italic),
    underline: Boolean(base.underline),
    strike: Boolean(base.strike),
    fontColor,
    bgColor,
    align,
    valign: base.valign ?? 'middle',
    isError,
    isHeaderRepeat,
    ...borders,
  };
}

export function buildColumnTiles(
  visibleCols: number[],
  colWidthsMm: Map<number, number>,
  availWidthMm: number,
  repeatLeftCount: number,
): number[][] {
  const repeatCols = visibleCols.slice(0, Math.min(repeatLeftCount, Math.max(0, visibleCols.length - 1)));
  const repeatWidth = repeatCols.reduce((sum, c) => sum + (colWidthsMm.get(c) ?? 20), 0);
  const bodyCols = visibleCols.slice(repeatCols.length);

  if (bodyCols.length === 0) return [visibleCols];
  const tiles: number[][] = [];
  let current: number[] = [...repeatCols];
  let currentWidth = repeatWidth;

  for (const col of bodyCols) {
    const w = colWidthsMm.get(col) ?? 20;
    if (current.length > repeatCols.length && currentWidth + w > availWidthMm + 0.1) {
      tiles.push(current);
      current = [...repeatCols, col];
      currentWidth = repeatWidth + w;
    } else {
      current.push(col);
      currentWidth += w;
    }
  }
  if (current.length > 0) tiles.push(current);
  return tiles;
}

export function computeRowMetricsForTile(
  sheet: SheetData,
  rowIndices: number[],
  tileCols: number[],
  colWidthsMm: Map<number, number>,
  mergeLookup: Map<string, MergedRange>,
  skipMergeCell: Set<string>,
  scale: number,
  minFontPt: number,
  formulaMode: ExportSettings['formulaMode'],
) {
  const tileColSet = new Set(tileCols);
  const padX = Math.max(0.7, 1.1 * scale);
  const padY = Math.max(0.45, 0.75 * scale);
  const rowHeights = new Map<number, number>();
  const wrappedCache = new Map<string, string[]>();
  const cellFonts = new Map<string, { fontPt: number; lineHeightMm: number }>();

  for (const r of rowIndices) {
    const excelRowPt = sheet.rowHeights[r] ?? sheet.defaultRowHeightPt ?? 15;
    let maxH = Math.max(3.2, excelRowPt * 0.3528 * scale);

    for (const c of tileCols) {
      const key = makeCellKey(r, c);
      if (skipMergeCell.has(key)) continue;
      const cell = sheet.cells[key];
      let text = resolveCellText(cell, formulaMode);
      // Keep signature placeholder "(      )" on a single clean line
      if (/^\(\s{6,}\)$/.test(text)) text = '(              )';

      const merge = mergeLookup.get(key);
      let boxW = colWidthsMm.get(c) ?? 20;
      if (merge) {
        boxW = 0;
        for (let mc = merge.startCol; mc <= merge.endCol; mc++) {
          if (tileColSet.has(mc)) boxW += colWidthsMm.get(mc) ?? 0;
        }
      }

      const rawPt = cell?.style.fontSize ?? 10;
      const cellFontPt = Math.max(minFontPt * 0.78, Math.min(18, rawPt * scale));
      const cellLineH = cellFontPt * 0.3528 * 1.24;
      cellFonts.set(key, { fontPt: cellFontPt, lineHeightMm: cellLineH });

      const usableW = Math.max(3.5, boxW - padX * 2);
      const shouldWrap = Boolean(cell?.style.wrapText) || text.includes('\n');
      const lines = shouldWrap
        ? wrapTextLines(text, usableW, cellFontPt, Boolean(cell?.style.bold))
        : text.length * charWidthMm(cellFontPt, Boolean(cell?.style.bold)) > usableW * 1.08
          ? wrapTextLines(text, usableW, cellFontPt, Boolean(cell?.style.bold))
          : [text];

      wrappedCache.set(key, lines);
      const neededH = lines.length * cellLineH + padY * 2;
      if (!merge || merge.endRow === merge.startRow) {
        maxH = Math.max(maxH, neededH);
      } else {
        maxH = Math.max(maxH, neededH / (merge.endRow - merge.startRow + 1));
      }
    }
    rowHeights.set(r, maxH);
  }
  return { rowHeights, wrappedCache, cellFonts };
}
