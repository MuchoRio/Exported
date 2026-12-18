import { describe, expect, it } from 'vitest';
import { evaluateFormulaString, evaluateWorkbookFormulas, FormulaError } from '../src/engine/formulaEvaluator.ts';
import type { SheetData } from '../src/types/workbook.ts';

function makeSheet(name: string, entries: Array<{ r: number; c: number; v?: number | string | null; f?: string }>): SheetData {
  const cells: SheetData['cells'] = {};
  let maxR = 0;
  let maxC = 0;
  for (const e of entries) {
    maxR = Math.max(maxR, e.r + 1);
    maxC = Math.max(maxC, e.c + 1);
    const addr = `${String.fromCharCode(65 + e.c)}${e.r + 1}`;
    cells[`${e.r}:${e.c}`] = {
      row: e.r,
      col: e.c,
      address: addr,
      rawValue: e.v ?? null,
      displayValue: e.v !== undefined && e.v !== null ? String(e.v) : '',
      formula: e.f,
      type: e.f ? 'formula' : typeof e.v === 'number' ? 'number' : 'string',
      style: {},
    };
  }
  return {
    name,
    index: 0,
    rows: maxR,
    cols: maxC,
    cells,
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
}

describe('formulaEvaluator', () => {
  it('evaluates arithmetic operator precedence and built-in math/logic functions', () => {
    const sheet = makeSheet('Main', [
      { r: 0, c: 0, v: 10 },
      { r: 1, c: 0, v: 20 },
      { r: 2, c: 0, v: 30 },
      { r: 0, c: 1, v: 'PASS' },
      { r: 1, c: 1, v: 'FAIL' },
      { r: 2, c: 1, v: 'PASS' },
    ]);
    const ctx = { sheetsByName: new Map([['main', sheet]]), currentSheet: sheet, visiting: new Set<string>() };

    expect(evaluateFormulaString('=2+3*4^2', ctx)).toBe(50);
    expect(evaluateFormulaString('=SUM(A1:A3)', ctx)).toBe(60);
    expect(evaluateFormulaString('=AVERAGE(A1:A3)', ctx)).toBe(20);
    expect(evaluateFormulaString('=IF(SUM(A1:A3)>50,"OK","LOW")', ctx)).toBe('OK');
    expect(evaluateFormulaString('=COUNTIF(B1:B3,"PASS")', ctx)).toBe(2);
    expect(evaluateFormulaString('=SUMIF(B1:B3,"PASS",A1:A3)', ctx)).toBe(40);
    expect(evaluateFormulaString('=ROUND(12.3456,2)', ctx)).toBe(12.35);
    expect(evaluateFormulaString('=CONCAT(UPPER("ok"),"-",LEN("abc"))', ctx)).toBe('OK-3');
  });

  it('resolves cross-sheet references cleanly', () => {
    const s1 = makeSheet('Summary', [{ r: 0, c: 0, f: "'Data Sheet'!B1*2" }]);
    const s2 = makeSheet('Data Sheet', [{ r: 0, c: 1, v: 25 }]);
    evaluateWorkbookFormulas([s1, s2]);
    expect(s1.cells['0:0']?.rawValue).toBe(50);
  });

  it('catches division by zero and circular references without crashing', () => {
    const sheet = makeSheet('Errors', [
      { r: 0, c: 0, v: 10 },
      { r: 0, c: 1, v: 0 },
      { r: 0, c: 2, f: 'A1/B1' },
      { r: 1, c: 0, f: 'B2+1' },
      { r: 1, c: 1, f: 'A2+1' },
    ]);
    evaluateWorkbookFormulas([sheet]);
    expect(sheet.cells['0:2']?.isError).toBe(true);
    expect(sheet.cells['0:2']?.errorCode).toBe('#DIV/0!');
    expect(sheet.cells['1:0']?.isError).toBe(true);
    expect(sheet.cells['1:0']?.errorCode).toBe('#REF!');
  });

  it('throws #NAME? on unknown functions and #ERROR! on malformed tokens', () => {
    const sheet = makeSheet('Bad', []);
    const ctx = { sheetsByName: new Map([['bad', sheet]]), currentSheet: sheet, visiting: new Set<string>() };
    expect(() => evaluateFormulaString('=UNKNOWN_FN(1)', ctx)).toThrowError(FormulaError);
    expect(() => evaluateFormulaString('=1+@', ctx)).toThrowError('#ERROR!');
  });
});
