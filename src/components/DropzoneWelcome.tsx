import { FileSpreadsheet, ShieldCheck, UploadCloud } from 'lucide-react';
import { useRef, useState } from 'react';
import { SAMPLE_WORKBOOKS } from '../engine/sampleWorkbooks.ts';

interface DropzoneWelcomeProps {
  isParsing: boolean;
  errorMessage: string | null;
  onLoadFiles: (files: FileList) => void;
  onLoadSample: (sampleId: string) => void;
}

export function DropzoneWelcome({
  isParsing,
  errorMessage,
  onLoadFiles,
  onLoadSample,
}: DropzoneWelcomeProps) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);

  return (
    <main className="flex flex-1 flex-col items-center justify-center px-4 py-8 sm:px-6">
      <div className="w-full max-w-3xl space-y-6">
        <div className="space-y-2 text-center">
          <div
            className="mx-auto inline-flex items-center gap-1.5 whitespace-nowrap rounded-full border px-3 py-1 text-xs font-medium"
            style={{
              backgroundColor: 'var(--accent-soft)',
              borderColor: 'var(--border-subtle)',
              color: 'var(--accent-text)',
            }}
          >
            <ShieldCheck className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
            <span>100% Browser-Local Processing</span>
          </div>
          <h1 className="text-2xl font-bold tracking-tight sm:text-3xl">
            Responsive XLSX & CSV to Vector PDF
          </h1>
          <p className="mx-auto max-w-xl text-sm" style={{ color: 'var(--text-muted)' }}>
            Auto-fits wide spreadsheets, evaluates uncached Excel formulas, detects formula errors before export, and outputs crisp selectable PDFs.
          </p>
        </div>

        <div
          onDragOver={(e) => {
            e.preventDefault();
            setDragging(true);
          }}
          onDragLeave={() => setDragging(false)}
          onDrop={(e) => {
            e.preventDefault();
            setDragging(false);
            if (e.dataTransfer.files.length > 0) onLoadFiles(e.dataTransfer.files);
          }}
          className="flex flex-col items-center justify-center rounded-2xl border-2 border-dashed p-8 text-center transition-colors sm:p-12"
          style={{
            backgroundColor: dragging ? 'var(--accent-soft)' : 'var(--bg-panel)',
            borderColor: dragging ? 'var(--accent)' : 'var(--border-strong)',
          }}
        >
          <input
            id="dropzone-file-input"
            name="uploadFiles"
            ref={inputRef}
            type="file"
            multiple
            accept=".xlsx,.csv,.tsv"
            className="hidden"
            onChange={(e) => {
              if (e.target.files) onLoadFiles(e.target.files);
              e.target.value = '';
            }}
          />
          <div
            className="mb-4 flex h-12 w-12 items-center justify-center rounded-xl"
            style={{ backgroundColor: 'var(--accent-soft)', color: 'var(--accent-text)' }}
          >
            <UploadCloud className="h-6 w-6" aria-hidden="true" />
          </div>
          <p className="text-base font-semibold">
            {isParsing ? 'Parsing workbook...' : 'Drop .xlsx, .csv, or .tsv files here'}
          </p>
          <p className="mt-1 text-xs" style={{ color: 'var(--text-muted)' }}>
            Supports multi-file batch export, merged PDF bundles, and ZIP archives
          </p>
          <button
            type="button"
            disabled={isParsing}
            onClick={() => inputRef.current?.click()}
            className="mt-5 inline-flex min-h-10 shrink-0 items-center gap-2 whitespace-nowrap rounded-lg px-5 text-sm font-semibold text-white transition-opacity hover:opacity-95 disabled:opacity-50"
            style={{ backgroundColor: 'var(--accent)' }}
          >
            <FileSpreadsheet className="h-4 w-4" aria-hidden="true" />
            <span>Select Spreadsheets</span>
          </button>

          {errorMessage && (
            <div
              className="mt-4 rounded-lg border px-3 py-2 text-xs font-medium"
              style={{
                backgroundColor: 'var(--err-bg)',
                borderColor: 'var(--err-border)',
                color: 'var(--err-text)',
              }}
            >
              {errorMessage}
            </div>
          )}
        </div>

        <section className="space-y-3">
          <div className="flex items-center justify-between">
            <h2 className="text-xs font-semibold uppercase tracking-wider" style={{ color: 'var(--text-muted)' }}>
              Try Built-In Sample Workbooks
            </h2>
          </div>
          <div className="grid grid-cols-1 gap-3 sm:grid-cols-3">
            {SAMPLE_WORKBOOKS.map((sample) => (
              <button
                key={sample.id}
                type="button"
                disabled={isParsing}
                onClick={() => onLoadSample(sample.id)}
                className="flex min-h-10 flex-col items-start rounded-xl border p-4 text-left transition-colors hover:opacity-95 disabled:opacity-50"
                style={{
                  backgroundColor: 'var(--bg-panel)',
                  borderColor: 'var(--border-subtle)',
                }}
              >
                <span className="whitespace-nowrap text-sm font-semibold">{sample.title}</span>
                <span className="mt-1 text-xs leading-relaxed" style={{ color: 'var(--text-muted)' }}>
                  {sample.summary}
                </span>
                <span
                  className="mt-3 whitespace-nowrap text-xs font-semibold"
                  style={{ color: 'var(--accent-text)' }}
                >
                  Open in Studio
                </span>
              </button>
            ))}
          </div>
        </section>
      </div>
    </main>
  );
}
