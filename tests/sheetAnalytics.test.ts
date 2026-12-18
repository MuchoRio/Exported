import { describe, expect, it } from 'vitest';
import { SAMPLE_WORKBOOKS } from '../src/engine/sampleWorkbooks.ts';
import { analyzeSheet, recommendSheetLayout } from '../src/engine/sheetAnalytics.ts';
import { parseXlsxBytes } from '../src/engine/xlsxParser.ts';

describe('sheetAnalytics and Smart Advisor', () => {
  it('detects formula errors and computes numeric column stats', () => {
    const auditSpec = SAMPLE_WORKBOOKS.find((s) => s.id === 'formula-audit')!;
    const auditWb = parseXlsxBytes(auditSpec.bytes(), auditSpec.fileName, auditSpec.id);
    const analytics = analyzeSheet(auditWb.sheets[0]!);

    expect(analytics.formulaCount).toBe(7);
    expect(analytics.errorCells.length).toBe(1);
    expect(analytics.errorCells[0]?.address).toBe('E3');
    expect(analytics.errorCells[0]?.code).toBe('#DIV/0!');
    expect(analytics.columnStats.length).toBeGreaterThan(0);
  });

  it('recommends landscape + repeatHeaderRows for 14-column QA matrix and portrait for narrow sheets', () => {
    const qaSpec = SAMPLE_WORKBOOKS.find((s) => s.id === 'qa-matrix-14')!;
    const qaWb = parseXlsxBytes(qaSpec.bytes(), qaSpec.fileName, qaSpec.id);
    const qaRec = recommendSheetLayout(qaWb.sheets[0]!);
    expect(qaRec.orientation).toBe('landscape');
    expect(qaRec.repeatHeaderRows).toBe(1);

    const finSpec = SAMPLE_WORKBOOKS.find((s) => s.id === 'finance-q4')!;
    const finWb = parseXlsxBytes(finSpec.bytes(), finSpec.fileName, finSpec.id);
    const finRec = recommendSheetLayout(finWb.sheets[0]!);
    expect(finRec.paperSize).toBe('A4');
  });
});
