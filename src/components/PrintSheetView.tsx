import type { ExportSettings, PaginatedDocument } from '../types/exportConfig.ts';
import { PaperSheetRenderer } from './PaperSheetRenderer.tsx';

interface PrintSheetViewProps {
  doc: PaginatedDocument | null;
  fileName: string;
  settings: ExportSettings;
}

export function PrintSheetView({ doc, fileName, settings }: PrintSheetViewProps) {
  if (!doc) return null;

  return (
    <div className="print-only-root">
      {doc.pages.map((page) => (
        <PaperSheetRenderer
          key={page.pageNumber}
          page={page}
          totalPages={doc.totalPages}
          generatedAtIso={doc.generatedAtIso}
          fileName={fileName}
          settings={settings}
          className="print-sheet-page"
        />
      ))}
    </div>
  );
}
