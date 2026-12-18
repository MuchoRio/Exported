import { parseCsvBytes } from '../engine/csvParser.ts';
import { createBatchPdfZip, renderMergedPdfBytesAsync, renderPdfBytesAsync } from '../engine/pdfExporter.ts';
import { parseXlsxBytes } from '../engine/xlsxParser.ts';
import type { ExportSettings, PaginatedDocument } from '../types/exportConfig.ts';
import type { WorkbookData } from '../types/workbook.ts';
import type { WorkerRequest, WorkerResponse } from './exportWorker.ts';

let workerInstance: Worker | null = null;
let reqSeq = 1;
const pending = new Map<number, { resolve: (res: WorkerResponse) => void; reject: (err: Error) => void }>();

function getWorker(): Worker | null {
  if (typeof Worker === 'undefined') return null;
  if (!workerInstance) {
    try {
      workerInstance = new Worker(new URL('./exportWorker.ts', import.meta.url), { type: 'module' });
      workerInstance.onmessage = (event: MessageEvent<WorkerResponse>) => {
        const entry = pending.get(event.data.id);
        if (!entry) return;
        pending.delete(event.data.id);
        entry.resolve(event.data);
      };
      workerInstance.onerror = (ev) => {
        for (const [, entry] of pending) {
          entry.reject(new Error(ev.message || 'Worker error'));
        }
        pending.clear();
        workerInstance = null;
      };
    } catch {
      return null;
    }
  }
  return workerInstance;
}

async function runInWorker(req: WorkerRequest): Promise<WorkerResponse | null> {
  const worker = getWorker();
  if (!worker) return null;
  return new Promise((resolve, reject) => {
    pending.set(req.id, { resolve, reject });
    worker.postMessage(req);
  });
}

export async function parseWorkbookAsync(
  bytes: Uint8Array,
  fileName: string,
  workbookId: string,
): Promise<WorkbookData> {
  const res = await runInWorker({
    id: reqSeq++,
    type: 'parse',
    fileName,
    bytes,
    workbookId,
  });
  if (res) {
    if (!res.ok || !res.workbook) throw new Error(res.ok ? 'Missing workbook' : res.error);
    return res.workbook;
  }
  const lower = fileName.toLowerCase();
  return lower.endsWith('.csv') || lower.endsWith('.tsv')
    ? parseCsvBytes(bytes, fileName, workbookId)
    : parseXlsxBytes(bytes, fileName, workbookId);
}

export async function exportSinglePdfAsync(
  doc: PaginatedDocument,
  fileName: string,
  settings: ExportSettings,
): Promise<Uint8Array> {
  const res = await runInWorker({ id: reqSeq++, type: 'export-single', fileName, doc, settings });
  if (res) {
    if (!res.ok || !res.bytes) throw new Error(res.ok ? 'Missing PDF output' : res.error);
    return res.bytes;
  }
  return renderPdfBytesAsync(doc, fileName, settings);
}

export async function exportMergedPdfAsync(
  items: Array<{ fileName: string; doc: PaginatedDocument; settings: ExportSettings }>,
): Promise<Uint8Array> {
  const res = await runInWorker({ id: reqSeq++, type: 'export-merge', items });
  if (res) {
    if (!res.ok || !res.bytes) throw new Error(res.ok ? 'Missing merged PDF' : res.error);
    return res.bytes;
  }
  return renderMergedPdfBytesAsync(items);
}

export async function exportZipPdfsAsync(
  items: Array<{ fileName: string; doc: PaginatedDocument; settings: ExportSettings }>,
): Promise<Uint8Array> {
  const res = await runInWorker({ id: reqSeq++, type: 'export-zip', items });
  if (res) {
    if (!res.ok || !res.bytes) throw new Error(res.ok ? 'Missing ZIP output' : res.error);
    return res.bytes;
  }
  const pdfs = await Promise.all(
    items.map(async (item) => ({
      fileName: item.fileName,
      pdfBytes: await renderPdfBytesAsync(item.doc, item.fileName, item.settings),
    })),
  );
  return createBatchPdfZip(pdfs);
}
