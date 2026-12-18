import { describe, expect, it } from 'vitest';
import { parseCsvBytes } from '../src/engine/csvParser.ts';
import { SAMPLE_WORKBOOKS } from '../src/engine/sampleWorkbooks.ts';
import { parseXlsxBytes } from '../src/engine/xlsxParser.ts';

describe('xlsxParser and csvParser', () => {
  it('parses all built-in sample XLSX workbooks and evaluates uncached formulas', () => {
    for (const sample of SAMPLE_WORKBOOKS) {
      const wb = parseXlsxBytes(sample.bytes(), sample.fileName, sample.id);
      expect(wb.sheets.length).toBeGreaterThanOrEqual(1);
      expect(wb.sourceType).toBe('xlsx');
    }

    const finSpec = SAMPLE_WORKBOOKS.find((s) => s.id === 'finance-q4')!;
    const finWb = parseXlsxBytes(finSpec.bytes(), finSpec.fileName, finSpec.id);
    expect(finWb.sheets[0]?.merges.length).toBe(1);
    expect(finWb.sheets[0]?.cells['2:4']?.rawValue).toBe(146600000);
    expect(finWb.sheets[0]?.cells['2:4']?.displayValue).toContain('Rp');
    expect(finWb.sheets[0]?.cells['6:4']?.displayValue).toBe('EXCEEDED');

    const auditSpec = SAMPLE_WORKBOOKS.find((s) => s.id === 'formula-audit')!;
    const auditWb = parseXlsxBytes(auditSpec.bytes(), auditSpec.fileName, auditSpec.id);
    expect(auditWb.sheets[0]?.cells['2:4']?.isError).toBe(true);
    expect(auditWb.sheets[0]?.cells['2:4']?.errorCode).toBe('#DIV/0!');
    expect(auditWb.sheets[0]?.cells['3:1']?.rawValue).toBe(12000);
  });

  it('parses RFC-4180 CSV with BOM, quoted delimiters, escaped quotes, and multiline fields', () => {
    const csv = '\uFEFF"Name";"Notes";"Amount"\r\n"Alex, M.";"Line 1\n""Quoted""";1250\r\n"Sam";"Clean";2500';
    const bytes = new TextEncoder().encode(csv);
    const wb = parseCsvBytes(bytes, 'report.csv', 'csv-1');
    const sheet = wb.sheets[0]!;
    expect(sheet.rows).toBe(3);
    expect(sheet.cols).toBe(3);
    expect(sheet.cells['1:0']?.displayValue).toBe('Alex, M.');
    expect(sheet.cells['1:1']?.displayValue).toBe('Line 1\n"Quoted"');
    expect(sheet.cells['1:2']?.rawValue).toBe(1250);
  });
});
