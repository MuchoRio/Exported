import { useCallback, useEffect, useMemo, useState } from 'react';
import { DEFAULT_EXPORT_SETTINGS } from '../constants/papers.ts';
import { buildPaginatedDocument } from '../engine/pdfLayoutEngine.ts';
import { SAMPLE_WORKBOOKS } from '../engine/sampleWorkbooks.ts';
import { analyzeSheet, recommendSheetLayout } from '../engine/sheetAnalytics.ts';
import type { ExportSettings, PaginatedDocument } from '../types/exportConfig.ts';
import type { SheetAnalytics, SheetRecommendation, WorkbookData } from '../types/workbook.ts';
import {
  exportMergedPdfAsync,
  exportSinglePdfAsync,
  exportZipPdfsAsync,
  parseWorkbookAsync,
} from '../workers/workerClient.ts';
import { buildInitialSettings, readInitialDarkMode, triggerDownload } from './studioHelpers.ts';

export type InspectorTabId = 'layout' | 'style' | 'sheets' | 'insights';
export type MobilePaneId = 'preview' | 'settings' | 'insights';

export interface StudioEntry {
  workbook: WorkbookData;
  settings: ExportSettings;
}

export function useWorkbookStudio() {
  const [entries, setEntries] = useState<StudioEntry[]>([]);
  const [activeWbId, setActiveWbId] = useState<string | null>(null);
  const [activeSheetIdx, setActiveSheetIdx] = useState<number>(0);
  const [activeTab, setActiveTab] = useState<InspectorTabId>('layout');
  const [mobilePane, setMobilePane] = useState<MobilePaneId>('preview');
  const [zoom, setZoom] = useState<number | 'fit'>('fit');
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [darkMode, setDarkMode] = useState<boolean>(readInitialDarkMode);
  const [isParsing, setIsParsing] = useState<boolean>(false);
  const [isExporting, setIsExporting] = useState<boolean>(false);
  const [statusMessage, setStatusMessage] = useState<string | null>(null);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);

  useEffect(() => {
    document.documentElement.classList.toggle('dark', darkMode);
    try { localStorage.setItem('exported:darkMode', String(darkMode)); } catch { /* ignore */ }
  }, [darkMode]);

  const activeEntry = useMemo(
    () => entries.find((e) => e.workbook.id === activeWbId) ?? entries[0] ?? null,
    [entries, activeWbId],
  );

  const activeWorkbook = activeEntry?.workbook ?? null;
  const activeSettings = activeEntry?.settings ?? DEFAULT_EXPORT_SETTINGS;
  const activeSheet = activeWorkbook?.sheets[activeSheetIdx] ?? activeWorkbook?.sheets[0] ?? null;

  const updateSettings = useCallback(
    (updater: (prev: ExportSettings) => ExportSettings) => {
      if (!activeWorkbook) return;
      setEntries((prev) =>
        prev.map((item) =>
          item.workbook.id === activeWorkbook.id
            ? { ...item, settings: updater(item.settings) }
            : item,
        ),
      );
    },
    [activeWorkbook],
  );

  const loadFiles = useCallback(async (files: FileList | File[]) => {
    const arr = Array.from(files);
    if (arr.length === 0) return;
    setIsParsing(true);
    setErrorMessage(null);
    try {
      const parsed: StudioEntry[] = [];
      for (const file of arr) {
        const lower = file.name.toLowerCase();
        if (!lower.endsWith('.xlsx') && !lower.endsWith('.csv') && !lower.endsWith('.tsv')) {
          throw new Error(`Unsupported format for "${file.name}". Use .xlsx, .csv, or .tsv.`);
        }
        const buf = new Uint8Array(await file.arrayBuffer());
        const id = `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
        const wb = await parseWorkbookAsync(buf, file.name, id);
        parsed.push({ workbook: wb, settings: buildInitialSettings(wb) });
      }
      setEntries((prev) => [...prev, ...parsed]);
      const last = parsed[parsed.length - 1];
      if (last) {
        setActiveWbId(last.workbook.id);
        setActiveSheetIdx(0);
        setCurrentPage(1);
        setStatusMessage(`Loaded ${parsed.length} file(s) locally`);
      }
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : 'Failed to parse spreadsheet');
    } finally {
      setIsParsing(false);
    }
  }, []);

  const loadSample = useCallback(async (sampleId: string) => {
    const spec = SAMPLE_WORKBOOKS.find((s) => s.id === sampleId);
    if (!spec) return;
    setIsParsing(true);
    setErrorMessage(null);
    try {
      const id = `sample-${spec.id}-${Date.now()}`;
      const wb = await parseWorkbookAsync(spec.bytes(), spec.fileName, id);
      const entry: StudioEntry = { workbook: wb, settings: buildInitialSettings(wb) };
      setEntries((prev) => {
        const filtered = prev.filter((item) => item.workbook.fileName !== spec.fileName);
        return [...filtered, entry];
      });
      setActiveWbId(wb.id);
      setActiveSheetIdx(0);
      setCurrentPage(1);
      setStatusMessage(`Sample "${spec.fileName}" ready`);
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : 'Failed to load sample');
    } finally {
      setIsParsing(false);
    }
  }, []);

  const removeWorkbook = useCallback(
    (id: string) => {
      setEntries((prev) => {
        const next = prev.filter((item) => item.workbook.id !== id);
        if (activeWbId === id) {
          setActiveWbId(next[0]?.workbook.id ?? null);
          setActiveSheetIdx(0);
          setCurrentPage(1);
        }
        return next;
      });
    },
    [activeWbId],
  );

  const paginatedDoc: PaginatedDocument | null = useMemo(() => {
    if (!activeWorkbook) return null;
    return buildPaginatedDocument(activeWorkbook.sheets, activeSettings);
  }, [activeWorkbook, activeSettings]);

  const sheetAnalytics: SheetAnalytics[] = useMemo(() => {
    if (!activeWorkbook) return [];
    return activeWorkbook.sheets.map(analyzeSheet);
  }, [activeWorkbook]);

  const activeSheetAnalytics = sheetAnalytics[activeSheetIdx] ?? sheetAnalytics[0] ?? null;

  const activeRecommendation: SheetRecommendation | null = useMemo(() => {
    if (!activeSheet) return null;
    const hiddenCols = activeSettings.sheetOverrides[activeSheet.name]?.hiddenCols ?? [];
    return recommendSheetLayout(activeSheet, hiddenCols);
  }, [activeSheet, activeSettings.sheetOverrides]);

  const applyRecommendation = useCallback(() => {
    if (!activeRecommendation) return;
    updateSettings((prev) => ({
      ...prev,
      paperSize: activeRecommendation.paperSize,
      orientation: activeRecommendation.orientation,
      fitMode: activeRecommendation.fitMode,
      repeatHeaderRows: activeRecommendation.repeatHeaderRows,
      minFontPt: activeRecommendation.minFontPt,
    }));
    setStatusMessage('Smart responsive layout applied');
  }, [activeRecommendation, updateSettings]);

  const resetToSmartFit = useCallback(() => {
    if (!activeRecommendation) return;
    updateSettings((prev) => ({
      ...prev,
      paperSize: activeRecommendation.paperSize,
      orientation: activeRecommendation.orientation,
      fitMode: activeRecommendation.fitMode,
      repeatHeaderRows: activeRecommendation.repeatHeaderRows,
      minFontPt: activeRecommendation.minFontPt,
      customScalePct: 100,
      marginPreset: 'narrow',
      watermarkText: '',
    }));
    setStatusMessage('Reset to Smart Fit defaults');
  }, [activeRecommendation, updateSettings]);

  useEffect(() => {
    if (paginatedDoc && currentPage > paginatedDoc.totalPages) {
      setCurrentPage(Math.max(1, paginatedDoc.totalPages));
    }
  }, [paginatedDoc, currentPage]);

  const exportActivePdf = useCallback(async () => {
    if (!activeWorkbook || !paginatedDoc) return;
    setIsExporting(true);
    setErrorMessage(null);
    try {
      const pdfBytes = await exportSinglePdfAsync(paginatedDoc, activeWorkbook.fileName, activeSettings);
      const outName = `${activeWorkbook.fileName.replace(/\.(xlsx|csv|tsv)$/i, '')}.pdf`;
      triggerDownload(pdfBytes, outName, 'application/pdf');
      setStatusMessage(`Exported ${outName} (${paginatedDoc.totalPages} pages)`);
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : 'PDF export failed');
    } finally {
      setIsExporting(false);
    }
  }, [activeWorkbook, activeSettings, paginatedDoc]);

  const exportMergedPdf = useCallback(async () => {
    if (entries.length === 0) return;
    setIsExporting(true);
    setErrorMessage(null);
    try {
      const items = entries.map((e) => ({
        fileName: e.workbook.fileName,
        doc: buildPaginatedDocument(e.workbook.sheets, e.settings),
        settings: e.settings,
      }));
      const pdfBytes = await exportMergedPdfAsync(items);
      triggerDownload(pdfBytes, 'Exported_Merged_Bundle.pdf', 'application/pdf');
      setStatusMessage(`Merged ${entries.length} workbooks into 1 PDF`);
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : 'Merged PDF export failed');
    } finally {
      setIsExporting(false);
    }
  }, [entries]);

  const exportBatchZip = useCallback(async () => {
    if (entries.length === 0) return;
    setIsExporting(true);
    setErrorMessage(null);
    try {
      const items = entries.map((e) => ({
        fileName: e.workbook.fileName,
        doc: buildPaginatedDocument(e.workbook.sheets, e.settings),
        settings: e.settings,
      }));
      const zipBytes = await exportZipPdfsAsync(items);
      triggerDownload(zipBytes, 'Exported_PDF_Batch.zip', 'application/zip');
      setStatusMessage(`Exported ${entries.length} PDFs inside ZIP`);
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : 'ZIP export failed');
    } finally {
      setIsExporting(false);
    }
  }, [entries]);

  return {
    entries,
    activeWorkbook,
    activeSettings,
    activeSheet,
    activeSheetIdx,
    setActiveSheetIdx,
    setActiveWbId,
    removeWorkbook,
    activeTab,
    setActiveTab,
    mobilePane,
    setMobilePane,
    zoom,
    setZoom,
    currentPage,
    setCurrentPage,
    darkMode,
    setDarkMode,
    isParsing,
    isExporting,
    statusMessage,
    errorMessage,
    paginatedDoc,
    sheetAnalytics,
    activeSheetAnalytics,
    activeRecommendation,
    applyRecommendation,
    resetToSmartFit,
    updateSettings,
    loadFiles,
    loadSample,
    exportActivePdf,
    exportMergedPdf,
    exportBatchZip,
  };
}
