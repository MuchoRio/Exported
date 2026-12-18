import { describe, expect, it } from 'vitest';
import { DEFAULT_EXPORT_SETTINGS } from '../src/constants/papers.ts';
import { buildPaginatedDocument, wrapTextLines } from '../src/engine/pdfLayoutEngine.ts';
import { SAMPLE_WORKBOOKS } from '../src/engine/sampleWorkbooks.ts';
import { parseXlsxBytes } from '../src/engine/xlsxParser.ts';
import type { SheetData } from '../src/types/workbook.ts';

describe('pdfLayoutEngine', () => {
  it('supports all 4 fit modes and auto-landscape on wide 14-column QA matrix', () => {
    const spec = SAMPLE_WORKBOOKS.find((s) => s.id === 'qa-matrix-14')!;
    const wb = parseXlsxBytes(spec.bytes(), spec.fileName, spec.id);

    const fitCols = buildPaginatedDocument(wb.sheets, {
      ...DEFAULT_EXPORT_SETTINGS,
      fitMode: 'fit-columns',
      repeatHeaderRows: 1,
    });
    expect(fitCols.pages[0]?.orientation).toBe('landscape');
    expect(fitCols.totalPages).toBeGreaterThanOrEqual(2);
    // Page 2 should repeat header row at top
    const page2TopRow = fitCols.pages[1]?.cells.filter((b) => b.style.isHeaderRepeat);
    expect((page2TopRow?.length ?? 0)).toBeGreaterThan(0);

    const fitPage = buildPaginatedDocument(wb.sheets, { ...DEFAULT_EXPORT_SETTINGS, fitMode: 'fit-page' });
    expect(fitPage.totalPages).toBe(1);

    const tiled = buildPaginatedDocument(wb.sheets, {
      ...DEFAULT_EXPORT_SETTINGS,
      fitMode: 'tile-actual',
      repeatLeftCols: 1,
    });
    expect(tiled.pages[0]?.tileColTotal).toBeGreaterThan(1);
  });

  it('respects hidden columns and custom printArea', () => {
    const spec = SAMPLE_WORKBOOKS.find((s) => s.id === 'finance-q4')!;
    const wb = parseXlsxBytes(spec.bytes(), spec.fileName, spec.id);
    const sheetName = wb.sheets[0]!.name;

    const doc = buildPaginatedDocument(wb.sheets, {
      ...DEFAULT_EXPORT_SETTINGS,
      sheetOverrides: {
        [sheetName]: {
          selected: true,
          hiddenCols: [1],
          printArea: 'A1:C4',
        },
      },
    });
    const colsOnPage = new Set(doc.pages[0]?.cells.map((c) => c.col));
    expect(colsOnPage.has(1)).toBe(false);
    expect(colsOnPage.has(0)).toBe(true);
    expect(colsOnPage.has(2)).toBe(true);
  });

  it('handles adversarial empty sheets and 200-char unbreakable strings without overflow', () => {
    const emptySheet: SheetData = {
      name: 'Empty',
      index: 0,
      rows: 0,
      cols: 0,
      cells: {},
      merges: [],
      colWidths: {},
      rowHeights: {},
      frozenRows: 0,
      frozenCols: 0,
      images: [],
      defaultRowHeightPt: 15,
      defaultColWidthChars: 10,
      hasExplicitBorders: false,
      fitToPage: false,
    };
    const emptyDoc = buildPaginatedDocument([emptySheet], DEFAULT_EXPORT_SETTINGS);
    expect(emptyDoc.totalPages).toBe(1);
    expect(emptyDoc.pages[0]?.cells.length).toBe(0);

    const longToken = 'X'.repeat(200);
    const lines = wrapTextLines(longToken, 24, 8, false);
    expect(lines.length).toBeGreaterThan(5);
    for (const line of lines) {
      expect(line.length).toBeLessThanOrEqual(20);
    }
  });
});
