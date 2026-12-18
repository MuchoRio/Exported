import { describe, expect, it } from 'vitest';
import { applyConditionalFormatting } from '../src/engine/conditionalFormatting.ts';
import { evaluateFormulaString } from '../src/engine/formulaEvaluator.ts';
import { decodeXmlEntities } from '../src/engine/xlsxParser.ts';
import { formatCellValue } from '../src/engine/xlsxNumberFormat.ts';
import type { SheetData } from '../src/types/workbook.ts';

describe('Excel locale dates, times, entities, and conditional formatting', () => {
  it('formats time-only h:mm;@ without 1899-12-31 and Indonesian [$-421] dates cleanly', () => {
    expect(formatCellValue(0.333333333333, 'h:mm;@', 181)).toBe('8:00');
    expect(formatCellValue(0.709722222222222, 'h:mm;@', 181)).toBe('17:02');
    expect(formatCellValue(46342, '[$-421]dd\\ mmmm\\ yyyy;@', 180)).toBe('16 November 2026');
    expect(formatCellValue(46357, '[$-421]dd\\ mmmm\\ yyyy;@', 180)).toBe('01 Desember 2026');
  });

  it('decodes OOXML numeric/hex character entities and evaluates OR/WEEKDAY/TIME/TEXT', () => {
    expect(decodeXmlEntities('Line 1&#10;Line 2 &amp; Line 3_x000D_')).toBe('Line 1\nLine 2 & Line 3\r');

    const dummySheet: SheetData = {
      name: 'S',
      index: 0,
      rows: 1,
      cols: 1,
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
    const ctx = { sheetsByName: new Map([['s', dummySheet]]), currentSheet: dummySheet, visiting: new Set<string>() };
    // Serial 46347 = 2026-11-21 (Saturday -> WEEKDAY(..., 2) = 6)
    expect(evaluateFormulaString('=OR(WEEKDAY(46347,2)=6,WEEKDAY(46347,2)=7)', ctx)).toBe(true);
    expect(evaluateFormulaString('=OR(WEEKDAY(46342,2)=6,WEEKDAY(46342,2)=7)', ctx)).toBe(false);
    expect(evaluateFormulaString('=TEXT(TIME(8,5,0),"hh:mm")', ctx)).toBe('08:05');
  });

  it('applies conditional formatting rules across multi-column rows with $A13 relative shift', () => {
    const sheet: SheetData = {
      name: 'Timesheet',
      index: 0,
      rows: 3,
      cols: 3,
      cells: {
        '0:0': { row: 0, col: 0, address: 'A1', rawValue: 46342, displayValue: '16 Nov', type: 'date', style: {} },
        '1:0': { row: 1, col: 0, address: 'A2', rawValue: 46347, displayValue: '21 Nov', type: 'date', style: {} },
      },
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

    applyConditionalFormatting(sheet, new Map([['timesheet', sheet]]), [
      {
        sqref: 'A1:C2',
        type: 'expression',
        formula: 'OR(WEEKDAY($A1,2)=6,WEEKDAY($A1,2)=7)',
        dxfStyle: { bgColor: '#D48987' },
        priority: 1,
      },
    ]);

    expect(sheet.cells['0:0']?.style.bgColor).toBeUndefined();
    expect(sheet.cells['1:0']?.style.bgColor).toBe('#D48987');
    expect(sheet.cells['1:2']?.style.bgColor).toBe('#D48987');
  });
});
