import {
  Download,
  FileArchive,
  FilePlus2,
  FileSpreadsheet,
  Layers,
  Moon,
  Printer,
  Sun,
  X,
} from 'lucide-react';
import { useRef } from 'react';
import type { StudioEntry } from '../hooks/useWorkbookStudio.ts';

interface StudioHeaderProps {
  entries: StudioEntry[];
  activeWbId: string | null;
  darkMode: boolean;
  isExporting: boolean;
  onToggleDark: () => void;
  onSelectWorkbook: (id: string) => void;
  onRemoveWorkbook: (id: string) => void;
  onAddFiles: (files: FileList) => void;
  onExportSingle: () => void;
  onExportMerged: () => void;
  onExportZip: () => void;
  onNativePrint: () => void;
}

export function StudioHeader({
  entries,
  activeWbId,
  darkMode,
  isExporting,
  onToggleDark,
  onSelectWorkbook,
  onRemoveWorkbook,
  onAddFiles,
  onExportSingle,
  onExportMerged,
  onExportZip,
  onNativePrint,
}: StudioHeaderProps) {
  const inputRef = useRef<HTMLInputElement>(null);
  const hasWorkbook = entries.length > 0;

  return (
    <header
      className="no-print flex flex-wrap items-center justify-between gap-2 border-b px-3 py-2 sm:px-5"
      style={{
        backgroundColor: 'var(--bg-panel)',
        borderColor: 'var(--border-subtle)',
      }}
    >
      <div className="flex min-w-0 items-center gap-3">
        <div className="flex shrink-0 items-center gap-2">
          <div
            className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg text-white"
            style={{ backgroundColor: 'var(--accent)' }}
          >
            <FileSpreadsheet className="h-5 w-5" aria-hidden="true" />
          </div>
          <div className="leading-tight">
            <div className="whitespace-nowrap text-sm font-bold tracking-tight">Exported</div>
            <div className="whitespace-nowrap text-[11px]" style={{ color: 'var(--text-muted)' }}>
              XLSX to PDF Studio
            </div>
          </div>
        </div>

        {hasWorkbook && (
          <div className="hidden min-w-0 items-center gap-1.5 overflow-x-auto md:flex">
            {entries.map((entry) => {
              const active = entry.workbook.id === activeWbId;
              return (
                <div
                  key={entry.workbook.id}
                  className="flex min-h-9 shrink-0 items-center gap-1 rounded-lg border px-2.5 text-xs font-medium transition-colors"
                  style={{
                    backgroundColor: active ? 'var(--accent-soft)' : 'var(--bg-subtle)',
                    borderColor: active ? 'var(--accent)' : 'var(--border-subtle)',
                    color: active ? 'var(--accent-text)' : 'var(--text-primary)',
                  }}
                >
                  <button
                    type="button"
                    onClick={() => onSelectWorkbook(entry.workbook.id)}
                    className="max-w-[160px] truncate whitespace-nowrap text-left"
                    title={entry.workbook.fileName}
                  >
                    {entry.workbook.fileName}
                  </button>
                  <button
                    type="button"
                    onClick={() => onRemoveWorkbook(entry.workbook.id)}
                    aria-label={`Remove ${entry.workbook.fileName}`}
                    className="rounded p-0.5 hover:opacity-75"
                  >
                    <X className="h-3.5 w-3.5" aria-hidden="true" />
                  </button>
                </div>
              );
            })}
          </div>
        )}
      </div>

      <div className="flex shrink-0 items-center gap-2">
        <input
          id="header-add-file-input"
          name="addFiles"
          ref={inputRef}
          type="file"
          multiple
          accept=".xlsx,.csv,.tsv"
          className="hidden"
          onChange={(e) => {
            if (e.target.files) onAddFiles(e.target.files);
            e.target.value = '';
          }}
        />
        <button
          type="button"
          onClick={() => inputRef.current?.click()}
          className="inline-flex min-h-10 shrink-0 items-center gap-1.5 whitespace-nowrap rounded-lg border px-3 text-xs font-medium transition-colors hover:opacity-90"
          style={{
            backgroundColor: 'var(--bg-subtle)',
            borderColor: 'var(--border-subtle)',
            color: 'var(--text-primary)',
          }}
        >
          <FilePlus2 className="h-4 w-4" aria-hidden="true" />
          <span>Add File</span>
        </button>

        <button
          type="button"
          onClick={onToggleDark}
          aria-label={darkMode ? 'Switch to Light Mode' : 'Switch to Dark Mode'}
          className="inline-flex min-h-10 w-10 shrink-0 items-center justify-center rounded-lg border transition-colors hover:opacity-90"
          style={{
            backgroundColor: 'var(--bg-subtle)',
            borderColor: 'var(--border-subtle)',
            color: 'var(--text-primary)',
          }}
        >
          {darkMode ? <Sun className="h-4 w-4" aria-hidden="true" /> : <Moon className="h-4 w-4" aria-hidden="true" />}
        </button>

        {hasWorkbook && (
          <>
            <button
              type="button"
              onClick={onNativePrint}
              className="hidden min-h-10 shrink-0 items-center gap-1.5 whitespace-nowrap rounded-lg border px-3 text-xs font-medium transition-colors hover:opacity-90 sm:inline-flex"
              style={{
                backgroundColor: 'var(--bg-subtle)',
                borderColor: 'var(--border-subtle)',
                color: 'var(--text-primary)',
              }}
            >
              <Printer className="h-4 w-4" aria-hidden="true" />
              <span>Print</span>
            </button>

            {entries.length > 1 && (
              <>
                <button
                  type="button"
                  disabled={isExporting}
                  onClick={onExportMerged}
                  className="hidden min-h-10 shrink-0 items-center gap-1.5 whitespace-nowrap rounded-lg border px-3 text-xs font-medium transition-colors hover:opacity-90 disabled:opacity-50 lg:inline-flex"
                  style={{
                    backgroundColor: 'var(--bg-subtle)',
                    borderColor: 'var(--border-subtle)',
                    color: 'var(--text-primary)',
                  }}
                >
                  <Layers className="h-4 w-4" aria-hidden="true" />
                  <span>Merge All</span>
                </button>
                <button
                  type="button"
                  disabled={isExporting}
                  onClick={onExportZip}
                  className="hidden min-h-10 shrink-0 items-center gap-1.5 whitespace-nowrap rounded-lg border px-3 text-xs font-medium transition-colors hover:opacity-90 disabled:opacity-50 lg:inline-flex"
                  style={{
                    backgroundColor: 'var(--bg-subtle)',
                    borderColor: 'var(--border-subtle)',
                    color: 'var(--text-primary)',
                  }}
                >
                  <FileArchive className="h-4 w-4" aria-hidden="true" />
                  <span>Export ZIP</span>
                </button>
              </>
            )}

            <button
              type="button"
              disabled={isExporting}
              onClick={onExportSingle}
              className="inline-flex min-h-10 shrink-0 items-center gap-1.5 whitespace-nowrap rounded-lg px-3.5 text-xs font-semibold text-white transition-opacity hover:opacity-95 disabled:opacity-50"
              style={{ backgroundColor: 'var(--accent)' }}
            >
              <Download className="h-4 w-4" aria-hidden="true" />
              <span>{isExporting ? 'Exporting...' : 'Export PDF'}</span>
            </button>
          </>
        )}
      </div>
    </header>
  );
}
