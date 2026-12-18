import { MARGIN_PRESETS, resolvePaperMm } from '../constants/papers.ts';
import type { ExportSettings, LayoutCellBox, PaginatedDocument, PaginatedPage } from '../types/exportConfig.ts';
import type { MergedRange, SheetData } from '../types/workbook.ts';
import { makeCellKey, parseA1Range } from './cellRef.ts';
import { buildPageImages } from './pdfLayoutImages.ts';
import {
  buildColumnTiles,
  computeRowMetricsForTile,
  resolveCellBoxStyle,
  resolveCellText,
} from './pdfLayoutMetrics.ts';
import { computeTrimmedBounds } from './sheetAnalytics.ts';

export { wrapTextLines } from './pdfLayoutMetrics.ts';

function buildMergeMaps(merges: MergedRange[]) {
  const mergeLookup = new Map<string, MergedRange>();
  const skipMergeCell = new Set<string>();
  for (const m of merges) {
    mergeLookup.set(makeCellKey(m.startRow, m.startCol), m);
    for (let r = m.startRow; r <= m.endRow; r++) {
      for (let c = m.startCol; c <= m.endCol; c++) {
        if (r !== m.startRow || c !== m.startCol) skipMergeCell.add(makeCellKey(r, c));
      }
    }
  }
  return { mergeLookup, skipMergeCell };
}

function estimateNaturalColWidths(
  sheet: SheetData,
  visibleCols: number[],
  rowIndices: number[],
  mergeLookup: Map<string, MergedRange>,
  skipMergeCell: Set<string>,
  formulaMode: ExportSettings['formulaMode'],
): Map<number, number> {
  const naturalColMm = new Map<number, number>();
  for (const c of visibleCols) {
    const excelW = sheet.colWidths[c];
    if (excelW !== undefined && excelW > 0) {
      naturalColMm.set(c, Math.max(11, Math.min(260, excelW * 2.0 + 1.5)));
      continue;
    }
    let longest = 4;
    for (const r of rowIndices) {
      const key = makeCellKey(r, c);
      if (skipMergeCell.has(key)) continue;
      const merge = mergeLookup.get(key);
      if (merge && merge.endCol > merge.startCol) continue;
      const text = resolveCellText(sheet.cells[key], formulaMode);
      const maxLine = Math.max(0, ...text.split('\n').map((l) => l.length));
      longest = Math.max(longest, Math.min(48, maxLine));
    }
    const fallbackW = Math.max(sheet.defaultColWidthChars * 2.0, longest * 1.95 + 3.5);
    naturalColMm.set(c, Math.max(12, Math.min(180, fallbackW)));
  }
  return naturalColMm;
}

export function paginateSheet(
  sheet: SheetData,
  settings: ExportSettings,
  startPageNumber: number,
): PaginatedPage[] {
  const override = settings.sheetOverrides[sheet.name] ?? {};
  const trimmed = computeTrimmedBounds(sheet);
  let minRow = settings.trimEmptyRows ? trimmed.minRow : 0;
  let maxRow = settings.trimEmptyRows ? trimmed.maxRow : sheet.rows - 1;
  let minCol = settings.trimEmptyCols ? trimmed.minCol : 0;
  let maxCol = settings.trimEmptyCols ? trimmed.maxCol : sheet.cols - 1;

  if (override.printArea) {
    const custom = parseA1Range(override.printArea);
    if (custom) {
      minRow = custom.startRow; maxRow = custom.endRow;
      minCol = custom.startCol; maxCol = custom.endCol;
    }
  }

  const hiddenSet = new Set(override.hiddenCols ?? []);
  const visibleCols: number[] = [];
  for (let c = minCol; c <= maxCol; c++) {
    if (!hiddenSet.has(c) && sheet.colWidths[c] !== 0) visibleCols.push(c);
  }
  const rowIndices: number[] = [];
  for (let r = minRow; r <= maxRow; r++) rowIndices.push(r);

  const margin = MARGIN_PRESETS[settings.marginPreset];
  const resolvedGridlines =
    settings.showGridlines === 'always'
      ? true
      : settings.showGridlines === 'never'
        ? false
        : !sheet.hasExplicitBorders;

  if (rowIndices.length === 0 || visibleCols.length === 0) {
    const orient = settings.orientation === 'auto' ? 'portrait' : settings.orientation;
    const dim = resolvePaperMm(settings.paperSize, orient);
    return [{
      pageNumber: startPageNumber, sheetName: sheet.name, sheetIndex: sheet.index,
      widthMm: dim.widthMm, heightMm: dim.heightMm, orientation: orient, marginMm: margin,
      scaleFactor: 1, effectiveFontPt: 9, tileColIndex: 1, tileColTotal: 1,
      cells: [], images: [], showGridlines: resolvedGridlines,
      headerTitle: settings.showSheetTitle ? sheet.name : undefined,
    }];
  }

  const { mergeLookup, skipMergeCell } = buildMergeMaps(sheet.merges);
  const naturalColMm = estimateNaturalColWidths(
    sheet, visibleCols, rowIndices, mergeLookup, skipMergeCell, settings.formulaMode,
  );
  const totalNaturalWidth = visibleCols.reduce((s, c) => s + (naturalColMm.get(c) ?? 22), 0);
  const portraitDim = resolvePaperMm(settings.paperSize, 'portrait');
  const portraitAvailW = portraitDim.widthMm - margin.left - margin.right;

  const orientation: 'portrait' | 'landscape' =
    settings.orientation !== 'auto'
      ? settings.orientation
      : sheet.defaultOrientation
        ? sheet.defaultOrientation
        : totalNaturalWidth > portraitAvailW * 1.35 && visibleCols.length >= 8
          ? 'landscape'
          : 'portrait';

  const paperDim = resolvePaperMm(settings.paperSize, orientation);
  const availWidthMm = paperDim.widthMm - margin.left - margin.right;
  const headerReserveMm = settings.showHeader || settings.showSheetTitle ? 7 : 0;
  const footerReserveMm = settings.showFooter || settings.showPageNumbers || settings.showTimestamp ? 7 : 0;
  const availHeightMm = paperDim.heightMm - margin.top - margin.bottom - headerReserveMm - footerReserveMm;
  const userScaleMul = Math.max(0.5, Math.min(1.3, (settings.customScalePct || 100) / 100));

  let scaleFactor = 1;
  const colWidthsMm = new Map<number, number>();
  const applyScaleToCols = (sFactor: number) => {
    for (const c of visibleCols) colWidthsMm.set(c, Math.max(6, (naturalColMm.get(c) ?? 20) * sFactor));
  };

  if (settings.fitMode === 'tile-actual') {
    scaleFactor = Math.min(1, userScaleMul);
    for (const c of visibleCols) colWidthsMm.set(c, Math.min(availWidthMm, (naturalColMm.get(c) ?? 22) * scaleFactor));
  } else {
    scaleFactor = Math.min(1, (availWidthMm / Math.max(1, totalNaturalWidth)) * userScaleMul);
    applyScaleToCols(scaleFactor);
    const sumScaled = visibleCols.reduce((s, c) => s + (colWidthsMm.get(c) ?? 12), 0);
    if (sumScaled > availWidthMm) {
      const fix = availWidthMm / sumScaled;
      scaleFactor *= fix;
      for (const c of visibleCols) colWidthsMm.set(c, (colWidthsMm.get(c) ?? 12) * fix);
    }
  }

  const colTiles =
    settings.fitMode === 'tile-actual'
      ? buildColumnTiles(visibleCols, colWidthsMm, availWidthMm, settings.repeatLeftCols)
      : [visibleCols];

  const repeatHeaderCount =
    settings.fitMode === 'fit-page' ? 0 : Math.min(settings.repeatHeaderRows, Math.max(0, rowIndices.length - 1));
  const headerRows = rowIndices.slice(0, repeatHeaderCount);
  const bodyRows = rowIndices.slice(repeatHeaderCount);
  const pages: PaginatedPage[] = [];
  let pageNum = startPageNumber;

  for (let tileIdx = 0; tileIdx < colTiles.length; tileIdx++) {
    const tileCols = colTiles[tileIdx] ?? visibleCols;
    const tileColSet = new Set(tileCols);
    let tileScale = scaleFactor;
    let metrics = computeRowMetricsForTile(
      sheet, rowIndices, tileCols, colWidthsMm, mergeLookup, skipMergeCell,
      tileScale, settings.minFontPt, settings.formulaMode,
    );

    if (settings.fitMode === 'fit-page') {
      for (let pass = 0; pass < 2; pass++) {
        const totalBodyH = rowIndices.reduce((s, r) => s + (metrics.rowHeights.get(r) ?? 5), 0);
        if (totalBodyH <= availHeightMm) break;
        const shrink = (availHeightMm / totalBodyH) * (pass === 0 ? 0.97 : 0.985);
        tileScale = Math.max(0.32, tileScale * shrink);
        applyScaleToCols(tileScale);
        metrics = computeRowMetricsForTile(
          sheet, rowIndices, tileCols, colWidthsMm, mergeLookup, skipMergeCell,
          tileScale, settings.minFontPt, settings.formulaMode,
        );
      }
    }

    const rowPages: number[][] = [];
    if (settings.fitMode === 'fit-page') {
      rowPages.push(rowIndices);
    } else {
      let currentRows: number[] = [...headerRows];
      let currentY = headerRows.reduce((s, r) => s + (metrics.rowHeights.get(r) ?? 5), 0);
      for (const r of bodyRows) {
        const rh = metrics.rowHeights.get(r) ?? 5;
        if (currentRows.length > headerRows.length && currentY + rh > availHeightMm) {
          rowPages.push(currentRows);
          currentRows = [...headerRows, r];
          currentY = headerRows.reduce((s, hr) => s + (metrics.rowHeights.get(hr) ?? 5), 0) + rh;
        } else {
          currentRows.push(r);
          currentY += rh;
        }
      }
      if (currentRows.length > 0) rowPages.push(currentRows);
    }

    const tableWidthMm = tileCols.reduce((s, c) => s + (colWidthsMm.get(c) ?? 20), 0);
    const xStartOffset = margin.left + Math.max(0, (availWidthMm - tableWidthMm) / 2);

    for (const pageRows of rowPages) {
      const boxes: LayoutCellBox[] = [];
      const colXMap = new Map<number, number>();
      const rowYMap = new Map<number, number>();
      let xColCursor = xStartOffset;
      for (const c of tileCols) { colXMap.set(c, xColCursor); xColCursor += colWidthsMm.get(c) ?? 20; }

      let yCursor = margin.top + headerReserveMm;
      const pageRowSet = new Set(pageRows);

      pageRows.forEach((r, rowOffset) => {
        const rh = metrics.rowHeights.get(r) ?? 5;
        rowYMap.set(r, yCursor);
        let xCursor = xStartOffset;
        const isHeaderRepeat = rowOffset < headerRows.length && repeatHeaderCount > 0;

        for (const c of tileCols) {
          const w = colWidthsMm.get(c) ?? 20;
          const key = makeCellKey(r, c);
          if (!skipMergeCell.has(key)) {
            const merge = mergeLookup.get(key);
            let spanW = w;
            let spanH = rh;
            let colSpan = 1;
            let rowSpan = 1;
            if (merge) {
              spanW = 0; colSpan = 0;
              for (let mc = merge.startCol; mc <= merge.endCol; mc++) {
                if (tileColSet.has(mc)) { spanW += colWidthsMm.get(mc) ?? 0; colSpan++; }
              }
              spanH = 0; rowSpan = 0;
              for (let mr = merge.startRow; mr <= merge.endRow; mr++) {
                if (pageRowSet.has(mr)) { spanH += metrics.rowHeights.get(mr) ?? 5; rowSpan++; }
              }
            }
            const cell = sheet.cells[key];
            const fontSpec = metrics.cellFonts.get(key) ?? { fontPt: Math.max(5, 10 * tileScale), lineHeightMm: 4 };
            boxes.push({
              row: r, col: c, xMm: xCursor, yMm: yCursor,
              widthMm: Math.max(w, spanW), heightMm: Math.max(rh, spanH),
              rowSpan: Math.max(1, rowSpan), colSpan: Math.max(1, colSpan),
              lines: metrics.wrappedCache.get(key) ?? [''],
              fontSizePt: fontSpec.fontPt, lineHeightMm: fontSpec.lineHeightMm,
              wrapText: Boolean(cell?.style.wrapText),
              style: resolveCellBoxStyle(sheet, merge, cell, rowOffset, isHeaderRepeat, settings),
            });
          }
          xCursor += w;
        }
        yCursor += rh;
      });

      const images = buildPageImages(
        sheet, tileColSet, colXMap, colWidthsMm, rowYMap, metrics.rowHeights,
        tileScale, paperDim.widthMm, paperDim.heightMm,
      );

      pages.push({
        pageNumber: pageNum++, sheetName: sheet.name, sheetIndex: sheet.index,
        widthMm: paperDim.widthMm, heightMm: paperDim.heightMm, orientation, marginMm: margin,
        scaleFactor: tileScale, effectiveFontPt: Math.max(5, 10 * tileScale),
        tileColIndex: tileIdx + 1, tileColTotal: colTiles.length,
        cells: boxes, images, showGridlines: resolvedGridlines,
        headerTitle: settings.showSheetTitle ? sheet.name : undefined,
      });
    }
  }
  return pages;
}

export function buildPaginatedDocument(sheets: SheetData[], settings: ExportSettings): PaginatedDocument {
  const selectedSheets = sheets.filter((s) => settings.sheetOverrides[s.name]?.selected !== false);
  const activeSheets = selectedSheets.length > 0 ? selectedSheets : sheets.slice(0, 1);
  const allPages: PaginatedPage[] = [];
  let pageCursor = 1;
  for (const sheet of activeSheets) {
    const sheetPages = paginateSheet(sheet, settings, pageCursor);
    allPages.push(...sheetPages);
    pageCursor += sheetPages.length;
  }
  return { pages: allPages, totalPages: allPages.length, generatedAtIso: new Date().toISOString() };
}
