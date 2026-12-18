import { unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { DEFAULT_EXPORT_SETTINGS } from '../src/constants/papers.ts';
import {
  createBatchPdfZip,
  renderMergedPdfBytes,
  renderPdfBytes,
  sanitizePdfText,
} from '../src/engine/pdfExporter.ts';
import { buildPaginatedDocument } from '../src/engine/pdfLayoutEngine.ts';
import { SAMPLE_WORKBOOKS } from '../src/engine/sampleWorkbooks.ts';
import { parseXlsxBytes } from '../src/engine/xlsxParser.ts';

describe('pdfExporter', () => {
  it('generates valid vector PDF bytes for single, merged, and ZIP batch exports', () => {
    const finSpec = SAMPLE_WORKBOOKS.find((s) => s.id === 'finance-q4')!;
    const qaSpec = SAMPLE_WORKBOOKS.find((s) => s.id === 'qa-matrix-14')!;
    const finWb = parseXlsxBytes(finSpec.bytes(), finSpec.fileName, finSpec.id);
    const qaWb = parseXlsxBytes(qaSpec.bytes(), qaSpec.fileName, qaSpec.id);

    const settings = { ...DEFAULT_EXPORT_SETTINGS, watermarkText: 'CONFIDENTIAL', showTimestamp: true };
    const finDoc = buildPaginatedDocument(finWb.sheets, settings);
    const qaDoc = buildPaginatedDocument(qaWb.sheets, settings);

    const singleBytes = renderPdfBytes(finDoc, finWb.fileName, settings);
    const singleHeader = new TextDecoder().decode(singleBytes.slice(0, 8));
    expect(singleHeader.startsWith('%PDF-')).toBe(true);
    expect(singleBytes.byteLength).toBeGreaterThan(1500);

    const mergedBytes = renderMergedPdfBytes([
      { fileName: finWb.fileName, doc: finDoc, settings },
      { fileName: qaWb.fileName, doc: qaDoc, settings },
    ]);
    expect(new TextDecoder().decode(mergedBytes.slice(0, 8)).startsWith('%PDF-')).toBe(true);
    expect(mergedBytes.byteLength).toBeGreaterThan(singleBytes.byteLength);

    const zipBytes = createBatchPdfZip([
      { fileName: finWb.fileName, pdfBytes: singleBytes },
      { fileName: qaWb.fileName, pdfBytes: renderPdfBytes(qaDoc, qaWb.fileName, settings) },
    ]);
    const unzipped = unzipSync(zipBytes);
    expect(Object.keys(unzipped)).toEqual(['Q4_Financial_Report.pdf', 'QA_Test_Matrix_14Cols.pdf']);
  });

  it('sanitizes non-WinAnsi typography cleanly', () => {
    expect(sanitizePdfText('A\u2014B \u201CHello\u201D \u2026 \u{1F600}')).toBe('A-B "Hello" ... ?');
  });
});
