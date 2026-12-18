import { parseCsvBytes } from '../engine/csvParser.ts';
import { createBatchPdfZip, renderMergedPdfBytesAsync, renderPdfBytesAsync } from '../engine/pdfExporter.ts';
import { buildPaginatedDocument } from '../engine/pdfLayoutEngine.ts';
import { parseXlsxBytes } from '../engine/xlsxParser.ts';
import type { ExportSettings, PaginatedDocument } from '../types/exportConfig.ts';
import type { WorkbookData } from '../types/workbook.ts';

export type WorkerRequest =
  | { id: number; type: 'parse'; fileName: string; bytes: Uint8Array; workbookId: string }
  | { id: number; type: 'export-single'; fileName: string; doc: PaginatedDocument; settings: ExportSettings }
  | { id: number; type: 'export-merge'; items: Array<{ fileName: string; doc: PaginatedDocument; settings: ExportSettings }> }
  | { id: number; type: 'export-zip'; items: Array<{ fileName: string; doc: PaginatedDocument; settings: ExportSettings }> };

export type WorkerResponse =
  | { id: number; ok: true; workbook?: WorkbookData; bytes?: Uint8Array }
  | { id: number; ok: false; error: string };

self.onmessage = async (event: MessageEvent<WorkerRequest>) => {
  const req = event.data;
  try {
    if (req.type === 'parse') {
      const lower = req.fileName.toLowerCase();
      const workbook =
        lower.endsWith('.csv') || lower.endsWith('.tsv')
          ? parseCsvBytes(req.bytes, req.fileName, req.workbookId)
          : parseXlsxBytes(req.bytes, req.fileName, req.workbookId);
      const res: WorkerResponse = { id: req.id, ok: true, workbook };
      self.postMessage(res);
      return;
    }

    if (req.type === 'export-single') {
      const bytes = await renderPdfBytesAsync(req.doc, req.fileName, req.settings);
      const res: WorkerResponse = { id: req.id, ok: true, bytes };
      self.postMessage(res, { transfer: [bytes.buffer] });
      return;
    }

    if (req.type === 'export-merge') {
      const bytes = await renderMergedPdfBytesAsync(req.items);
      const res: WorkerResponse = { id: req.id, ok: true, bytes };
      self.postMessage(res, { transfer: [bytes.buffer] });
      return;
    }

    if (req.type === 'export-zip') {
      const pdfEntries = await Promise.all(
        req.items.map(async (item) => ({
          fileName: item.fileName,
          pdfBytes: await renderPdfBytesAsync(item.doc, item.fileName, item.settings),
        })),
      );
      const zipBytes = createBatchPdfZip(pdfEntries);
      const res: WorkerResponse = { id: req.id, ok: true, bytes: zipBytes };
      self.postMessage(res, { transfer: [zipBytes.buffer] });
    }
  } catch (err) {
    const res: WorkerResponse = {
      id: req.id,
      ok: false,
      error: err instanceof Error ? err.message : 'Worker processing failed',
    };
    self.postMessage(res);
  }
};

export { buildPaginatedDocument };
