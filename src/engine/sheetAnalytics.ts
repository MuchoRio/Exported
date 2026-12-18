import type {
  ColumnStat,
  FormulaErrorInfo,
  SheetAnalytics,
  SheetData,
  SheetRecommendation,
} from '../types/workbook.ts';
import { colIndexToLetters, makeCellKey } from './cellRef.ts';

export function computeTrimmedBounds(sheet: SheetData): {
  minRow: number;
  maxRow: number;
  minCol: number;
  maxCol: number;
} {
  let minRow = Number.POSITIVE_INFINITY;
  let maxRow = -1;
  let minCol = Number.POSITIVE_INFINITY;
  let maxCol = -1;

  for (const cell of Object.values(sheet.cells)) {
    const s = cell.style;
    const hasVisual =
      cell.displayValue.trim() !== '' ||
      Boolean(cell.formula) ||
      Boolean(s.bgColor) ||
      Boolean(s.borderTop || s.borderRight || s.borderBottom || s.borderLeft);
    if (!hasVisual) continue;
    minRow = Math.min(minRow, cell.row);
    maxRow = Math.max(maxRow, cell.row);
    minCol = Math.min(minCol, cell.col);
    maxCol = Math.max(maxCol, cell.col);
  }

  for (const m of sheet.merges) {
    minRow = Math.min(minRow, m.startRow);
    maxRow = Math.max(maxRow, m.endRow);
    minCol = Math.min(minCol, m.startCol);
    maxCol = Math.max(maxCol, m.endCol);
  }

  for (const img of sheet.images) {
    minRow = Math.min(minRow, img.fromRow);
    maxRow = Math.max(maxRow, img.toRow);
    minCol = Math.min(minCol, img.fromCol);
    maxCol = Math.max(maxCol, img.toCol);
  }

  if (maxRow < 0 || maxCol < 0) {
    return { minRow: 0, maxRow: -1, minCol: 0, maxCol: -1 };
  }
  return { minRow, maxRow, minCol, maxCol };
}

export function analyzeSheet(sheet: SheetData): SheetAnalytics {
  let nonEmptyCells = 0;
  let formulaCount = 0;
  let evaluatedFormulaCount = 0;
  const errorCells: FormulaErrorInfo[] = [];
  const colNums = new Map<number, number[]>();

  for (const cell of Object.values(sheet.cells)) {
    if (cell.displayValue.trim() !== '') nonEmptyCells++;
    if (cell.formula) formulaCount++;
    if (cell.evaluatedByEngine) evaluatedFormulaCount++;
    if (cell.isError) {
      errorCells.push({
        address: cell.address,
        code: cell.errorCode ?? '#ERROR!',
        formula: cell.formula,
        rawValue: cell.displayValue,
      });
    }
    if (typeof cell.rawValue === 'number' && Number.isFinite(cell.rawValue) && cell.type === 'number') {
      const arr = colNums.get(cell.col) ?? [];
      arr.push(cell.rawValue);
      colNums.set(cell.col, arr);
    }
  }

  const columnStats: ColumnStat[] = [];
  for (const [colIndex, nums] of [...colNums.entries()].sort((a, b) => a[0] - b[0])) {
    if (nums.length === 0) continue;
    let headerText = `Column ${colIndexToLetters(colIndex)}`;
    for (let r = 0; r < Math.min(3, sheet.rows); r++) {
      const candidate = sheet.cells[makeCellKey(r, colIndex)];
      if (candidate && candidate.type === 'string' && candidate.displayValue.trim() !== '') {
        headerText = candidate.displayValue.trim();
        break;
      }
    }
    const sum = nums.reduce((a, b) => a + b, 0);
    columnStats.push({
      colIndex,
      colLetter: colIndexToLetters(colIndex),
      header: headerText,
      numericCount: nums.length,
      sum,
      avg: sum / nums.length,
      min: Math.min(...nums),
      max: Math.max(...nums),
    });
  }

  const bounds = computeTrimmedBounds(sheet);
  const usedRows = bounds.maxRow >= 0 ? bounds.maxRow - bounds.minRow + 1 : 0;
  const usedCols = bounds.maxCol >= 0 ? bounds.maxCol - bounds.minCol + 1 : 0;

  return {
    sheetName: sheet.name,
    totalRows: usedRows,
    totalCols: usedCols,
    nonEmptyCells,
    formulaCount,
    evaluatedFormulaCount,
    errorCells,
    columnStats,
    emptyRowsTrimmed: Math.max(0, sheet.rows - usedRows),
    emptyColsTrimmed: Math.max(0, sheet.cols - usedCols),
  };
}

export function recommendSheetLayout(sheet: SheetData, hiddenCols: number[] = []): SheetRecommendation {
  const bounds = computeTrimmedBounds(sheet);
  const hiddenSet = new Set(hiddenCols);
  let activeCols = 0;
  let estimatedNaturalWidthMm = 0;
  for (let c = bounds.minCol; c <= bounds.maxCol; c++) {
    if (hiddenSet.has(c)) continue;
    const excelChars = sheet.colWidths[c] ?? sheet.defaultColWidthChars ?? 11;
    if (excelChars <= 0) continue;
    activeCols++;
    estimatedNaturalWidthMm += Math.max(12, Math.min(260, excelChars * 2.0 + 1.5));
  }
  activeCols = Math.max(1, activeCols);
  const activeRows = bounds.maxRow >= 0 ? bounds.maxRow - bounds.minRow + 1 : 1;
  if (estimatedNaturalWidthMm === 0) estimatedNaturalWidthMm = activeCols * 24;

  const reasons: string[] = [];
  let paperSize: SheetRecommendation['paperSize'] = 'A4';
  let orientation: SheetRecommendation['orientation'] = sheet.defaultOrientation ?? 'portrait';
  let fitMode: SheetRecommendation['fitMode'] = sheet.fitToPage ? 'fit-page' : 'fit-columns';
  let minFontPt = 5.5;

  if (sheet.fitToPage) {
    paperSize = 'A4';
    orientation = sheet.defaultOrientation ?? (estimatedNaturalWidthMm > 300 ? 'landscape' : 'portrait');
    fitMode = 'fit-page';
    reasons.push(`Workbook enables Fit-to-Page (${activeCols} cols x ${activeRows} rows on ${paperSize} ${orientation}).`);
    return { paperSize, orientation, fitMode, repeatHeaderRows: 0, minFontPt, reasons };
  }

  if (activeCols >= 12 || estimatedNaturalWidthMm > 300) {
    paperSize = activeCols >= 16 || estimatedNaturalWidthMm > 410 ? 'A3' : 'A4';
    orientation = 'landscape';
    fitMode = activeCols >= 18 ? 'tile-actual' : 'fit-columns';
    minFontPt = 6.5;
    reasons.push(
      `${activeCols} active columns (~${Math.round(estimatedNaturalWidthMm)} mm natural width) need ${paperSize} Landscape so text stays legible.`,
    );
  } else if (activeCols >= 8 || (estimatedNaturalWidthMm > 220 && sheet.defaultOrientation !== 'portrait')) {
    paperSize = 'A4';
    orientation = 'landscape';
    fitMode = 'fit-columns';
    minFontPt = 7;
    reasons.push(`${activeCols} columns fit cleanly across A4 Landscape without cramped horizontal wrapping.`);
  } else {
    paperSize = 'A4';
    orientation = sheet.defaultOrientation ?? 'portrait';
    fitMode = activeRows <= 26 ? 'fit-page' : 'fit-columns';
    minFontPt = 7;
    reasons.push(`${activeCols} columns and ${activeRows} rows fit naturally on A4 ${orientation}.`);
  }

  let repeatHeaderRows = sheet.frozenRows > 0 ? Math.min(sheet.frozenRows, 3) : 0;
  if (repeatHeaderRows === 0 && activeRows > 35 && fitMode !== 'fit-page') {
    const firstRowHasText = Array.from({ length: activeCols }, (_, i) => {
      const cell = sheet.cells[makeCellKey(bounds.minRow, bounds.minCol + i)];
      return cell && cell.type === 'string';
    }).some(Boolean);
    if (firstRowHasText) {
      repeatHeaderRows = 1;
      reasons.push('Multi-page height detected: repeating Row 1 as table header across page breaks.');
    }
  } else if (repeatHeaderRows > 0) {
    reasons.push(`Frozen pane detected: repeating top ${repeatHeaderRows} header row(s) on every page.`);
  }

  return { paperSize, orientation, fitMode, repeatHeaderRows, minFontPt, reasons };
}
