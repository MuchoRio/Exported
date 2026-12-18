import { ChevronLeft, ChevronRight, Code2, Eye, ZoomIn, ZoomOut } from 'lucide-react';
import { useEffect, useRef, useState } from 'react';
import type { ExportSettings, PaginatedDocument } from '../types/exportConfig.ts';
import type { SheetData } from '../types/workbook.ts';
import { MM_TO_PX, PaperSheetRenderer } from './PaperSheetRenderer.tsx';

interface PdfPreviewCanvasProps {
  doc: PaginatedDocument;
  fileName: string;
  sheets: SheetData[];
  activeSheetIdx: number;
  settings: ExportSettings;
  currentPage: number;
  zoom: number | 'fit';
  onSelectSheet: (idx: number) => void;
  onPageChange: (page: number) => void;
  onZoomChange: (zoom: number | 'fit') => void;
  onToggleFormulaMode: () => void;
}

export function PdfPreviewCanvas({
  doc,
  fileName,
  sheets,
  activeSheetIdx,
  settings,
  currentPage,
  zoom,
  onSelectSheet,
  onPageChange,
  onZoomChange,
  onToggleFormulaMode,
}: PdfPreviewCanvasProps) {
  const containerRef = useRef<HTMLDivElement>(null);
  const [containerWidth, setContainerWidth] = useState<number>(800);

  useEffect(() => {
    const el = containerRef.current;
    if (!el) return;
    const update = () => setContainerWidth(Math.max(280, el.clientWidth - 32));
    update();
    const ro = new ResizeObserver(update);
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  const page = doc.pages[currentPage - 1] ?? doc.pages[0];
  if (!page) {
    return (
      <div className="flex flex-1 items-center justify-center p-6 text-sm" style={{ color: 'var(--text-muted)' }}>
        No pages to preview.
      </div>
    );
  }

  const baseWidthPx = page.widthMm * MM_TO_PX;
  const baseHeightPx = page.heightMm * MM_TO_PX;
  const fitScale = Math.min(1.15, Math.max(0.15, containerWidth / baseWidthPx));
  const activeScale = zoom === 'fit' ? fitScale : zoom;
  const scaledW = Math.round(baseWidthPx * activeScale);
  const scaledH = Math.round(baseHeightPx * activeScale);

  return (
    <section
      className="flex min-w-0 flex-1 flex-col overflow-hidden"
      style={{ backgroundColor: 'var(--bg-desk)' }}
    >
      <div
        className="no-print flex flex-wrap items-center justify-between gap-2 border-b px-3 py-2"
        style={{ backgroundColor: 'var(--bg-panel)', borderColor: 'var(--border-subtle)' }}
      >
        <div className="flex min-w-0 items-center gap-1.5">
          <button
            type="button"
            disabled={currentPage <= 1}
            onClick={() => onPageChange(Math.max(1, currentPage - 1))}
            aria-label="Previous page"
            className="inline-flex min-h-9 w-9 shrink-0 items-center justify-center rounded-lg border disabled:opacity-40"
            style={{ borderColor: 'var(--border-subtle)', backgroundColor: 'var(--bg-subtle)' }}
          >
            <ChevronLeft className="h-4 w-4" aria-hidden="true" />
          </button>
          <span className="whitespace-nowrap px-1.5 text-xs font-medium tabular-nums">
            Page {currentPage} / {doc.totalPages}
          </span>
          <button
            type="button"
            disabled={currentPage >= doc.totalPages}
            onClick={() => onPageChange(Math.min(doc.totalPages, currentPage + 1))}
            aria-label="Next page"
            className="inline-flex min-h-9 w-9 shrink-0 items-center justify-center rounded-lg border disabled:opacity-40"
            style={{ borderColor: 'var(--border-subtle)', backgroundColor: 'var(--bg-subtle)' }}
          >
            <ChevronRight className="h-4 w-4" aria-hidden="true" />
          </button>
          <span className="hidden whitespace-nowrap text-xs sm:inline" style={{ color: 'var(--text-muted)' }}>
            {page.sheetName} ({settings.paperSize} {page.orientation})
          </span>
        </div>

        <div className="flex items-center gap-1.5">
          <button
            type="button"
            onClick={onToggleFormulaMode}
            className="inline-flex min-h-9 shrink-0 items-center gap-1.5 whitespace-nowrap rounded-lg border px-2.5 text-xs font-medium"
            style={{
              backgroundColor: settings.formulaMode === 'formulas' ? 'var(--accent-soft)' : 'var(--bg-subtle)',
              borderColor: settings.formulaMode === 'formulas' ? 'var(--accent)' : 'var(--border-subtle)',
              color: settings.formulaMode === 'formulas' ? 'var(--accent-text)' : 'var(--text-primary)',
            }}
          >
            {settings.formulaMode === 'formulas' ? (
              <Code2 className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
            ) : (
              <Eye className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
            )}
            <span>{settings.formulaMode === 'formulas' ? 'Formulas' : 'Values'}</span>
          </button>

          <button
            type="button"
            onClick={() => onZoomChange(zoom === 'fit' ? 0.85 : Math.max(0.4, Number((zoom - 0.15).toFixed(2))))}
            aria-label="Zoom out"
            className="inline-flex min-h-9 w-9 shrink-0 items-center justify-center rounded-lg border"
            style={{ borderColor: 'var(--border-subtle)', backgroundColor: 'var(--bg-subtle)' }}
          >
            <ZoomOut className="h-4 w-4" aria-hidden="true" />
          </button>
          <button
            type="button"
            onClick={() => onZoomChange('fit')}
            className="inline-flex min-h-9 shrink-0 items-center whitespace-nowrap rounded-lg border px-2.5 text-xs font-medium tabular-nums"
            style={{
              borderColor: zoom === 'fit' ? 'var(--accent)' : 'var(--border-subtle)',
              backgroundColor: zoom === 'fit' ? 'var(--accent-soft)' : 'var(--bg-subtle)',
              color: zoom === 'fit' ? 'var(--accent-text)' : 'var(--text-primary)',
            }}
          >
            {zoom === 'fit' ? `Fit (${Math.round(activeScale * 100)}%)` : `${Math.round(activeScale * 100)}%`}
          </button>
          <button
            type="button"
            onClick={() => onZoomChange(zoom === 'fit' ? 1.1 : Math.min(1.6, Number((zoom + 0.15).toFixed(2))))}
            aria-label="Zoom in"
            className="inline-flex min-h-9 w-9 shrink-0 items-center justify-center rounded-lg border"
            style={{ borderColor: 'var(--border-subtle)', backgroundColor: 'var(--bg-subtle)' }}
          >
            <ZoomIn className="h-4 w-4" aria-hidden="true" />
          </button>
        </div>
      </div>

      {sheets.length > 1 && (
        <div
          className="no-print flex items-center gap-1.5 overflow-x-auto border-b px-3 py-1.5"
          style={{ backgroundColor: 'var(--bg-subtle)', borderColor: 'var(--border-subtle)' }}
        >
          {sheets.map((s, idx) => {
            const active = idx === activeSheetIdx;
            return (
              <button
                key={s.name}
                type="button"
                onClick={() => onSelectSheet(idx)}
                className="min-h-8 shrink-0 whitespace-nowrap rounded-md border px-2.5 text-xs font-medium transition-colors"
                style={{
                  backgroundColor: active ? 'var(--bg-panel)' : 'transparent',
                  borderColor: active ? 'var(--accent)' : 'transparent',
                  color: active ? 'var(--accent-text)' : 'var(--text-muted)',
                }}
              >
                {s.name}
              </button>
            );
          })}
        </div>
      )}

      <div ref={containerRef} className="flex-1 overflow-auto p-4 sm:p-6">
        <div className="relative mx-auto" style={{ width: scaledW, height: scaledH }}>
          <PaperSheetRenderer
            page={page}
            totalPages={doc.totalPages}
            generatedAtIso={doc.generatedAtIso}
            fileName={fileName}
            settings={settings}
            className="paper-elevation absolute top-0 left-0 origin-top-left"
            style={{ transform: `scale(${activeScale})` }}
          />
        </div>
      </div>
    </section>
  );
}
