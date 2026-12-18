import { DEFAULT_EXPORT_SETTINGS } from '../constants/papers.ts';
import { recommendSheetLayout } from '../engine/sheetAnalytics.ts';
import type { ExportSettings } from '../types/exportConfig.ts';
import type { WorkbookData } from '../types/workbook.ts';

export function readInitialDarkMode(): boolean {
  try {
    return typeof localStorage !== 'undefined' && localStorage.getItem('exported:darkMode') === 'true';
  } catch {
    return false;
  }
}

export function triggerDownload(bytes: Uint8Array, fileName: string, mime: string): void {
  const copy = new Uint8Array(bytes);
  const blob = new Blob([copy], { type: mime });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = fileName;
  document.body.appendChild(link);
  link.click();
  link.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 1500);
}

export function buildInitialSettings(wb: WorkbookData): ExportSettings {
  const rec = wb.sheets[0] ? recommendSheetLayout(wb.sheets[0]) : null;
  return {
    ...DEFAULT_EXPORT_SETTINGS,
    paperSize: rec?.paperSize ?? 'A4',
    orientation: rec?.orientation ?? 'auto',
    fitMode: rec?.fitMode ?? 'fit-columns',
    repeatHeaderRows: rec?.repeatHeaderRows ?? 0,
    minFontPt: rec?.minFontPt ?? 5.5,
  };
}
