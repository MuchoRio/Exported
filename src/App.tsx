import { useEffect, useState } from 'react';
import { DropzoneWelcome } from './components/DropzoneWelcome.tsx';
import { InspectorPanel } from './components/InspectorPanel.tsx';
import { MobileNavBar } from './components/MobileNavBar.tsx';
import { PdfPreviewCanvas } from './components/PdfPreviewCanvas.tsx';
import { PrintSheetView } from './components/PrintSheetView.tsx';
import { SmartAdvisorBanner } from './components/SmartAdvisorBanner.tsx';
import { StudioHeader } from './components/StudioHeader.tsx';
import { useWorkbookStudio } from './hooks/useWorkbookStudio.ts';

function useIsDesktopLg(): boolean {
  const [isLg, setIsLg] = useState<boolean>(() =>
    typeof window !== 'undefined' ? window.innerWidth >= 1024 : true,
  );
  useEffect(() => {
    const mq = window.matchMedia('(min-width: 1024px)');
    const onChange = () => setIsLg(mq.matches);
    onChange();
    mq.addEventListener('change', onChange);
    return () => mq.removeEventListener('change', onChange);
  }, []);
  return isLg;
}

export default function App() {
  const studio = useWorkbookStudio();
  const isDesktop = useIsDesktopLg();

  const handleOpenInsights = () => {
    studio.setActiveTab('insights');
    if (!isDesktop) studio.setMobilePane('insights');
  };

  const handleMobilePane = (pane: 'preview' | 'settings' | 'insights') => {
    studio.setMobilePane(pane);
    if (pane === 'insights') studio.setActiveTab('insights');
    else if (pane === 'settings' && studio.activeTab === 'insights') studio.setActiveTab('layout');
  };

  return (
    <div className="flex h-full min-h-0 flex-col overflow-hidden">
      <StudioHeader
        entries={studio.entries}
        activeWbId={studio.activeWorkbook?.id ?? null}
        darkMode={studio.darkMode}
        isExporting={studio.isExporting}
        onToggleDark={() => studio.setDarkMode((d) => !d)}
        onSelectWorkbook={(id) => {
          studio.setActiveWbId(id);
          studio.setActiveSheetIdx(0);
          studio.setCurrentPage(1);
        }}
        onRemoveWorkbook={studio.removeWorkbook}
        onAddFiles={studio.loadFiles}
        onExportSingle={studio.exportActivePdf}
        onExportMerged={studio.exportMergedPdf}
        onExportZip={studio.exportBatchZip}
        onNativePrint={() => window.print()}
      />

      {!studio.activeWorkbook || !studio.paginatedDoc ? (
        <DropzoneWelcome
          isParsing={studio.isParsing}
          errorMessage={studio.errorMessage}
          onLoadFiles={studio.loadFiles}
          onLoadSample={studio.loadSample}
        />
      ) : (
        <>
          <SmartAdvisorBanner
            recommendation={studio.activeRecommendation}
            analytics={studio.activeSheetAnalytics}
            settings={studio.activeSettings}
            onApplyRecommendation={studio.applyRecommendation}
            onOpenInsights={handleOpenInsights}
          />

          {(studio.statusMessage || studio.errorMessage) && (
            <div
              className="no-print flex items-center justify-between border-b px-4 py-1.5 text-xs font-medium"
              style={{
                backgroundColor: studio.errorMessage ? 'var(--err-bg)' : 'var(--bg-subtle)',
                borderColor: studio.errorMessage ? 'var(--err-border)' : 'var(--border-subtle)',
                color: studio.errorMessage ? 'var(--err-text)' : 'var(--text-muted)',
              }}
            >
              <span className="truncate">{studio.errorMessage ?? studio.statusMessage}</span>
              <span className="shrink-0 whitespace-nowrap tabular-nums">
                {studio.paginatedDoc.totalPages} page(s)
              </span>
            </div>
          )}

          <div className="flex min-h-0 flex-1 overflow-hidden">
            {(isDesktop || studio.mobilePane === 'preview') && (
              <PdfPreviewCanvas
                doc={studio.paginatedDoc}
                fileName={studio.activeWorkbook.fileName}
                sheets={studio.activeWorkbook.sheets}
                activeSheetIdx={studio.activeSheetIdx}
                settings={studio.activeSettings}
                currentPage={studio.currentPage}
                zoom={studio.zoom}
                onSelectSheet={(idx) => {
                  studio.setActiveSheetIdx(idx);
                  const targetName = studio.activeWorkbook?.sheets[idx]?.name;
                  if (targetName && studio.paginatedDoc) {
                    const pageMatch = studio.paginatedDoc.pages.find((p) => p.sheetName === targetName);
                    if (pageMatch) studio.setCurrentPage(pageMatch.pageNumber);
                  }
                }}
                onPageChange={studio.setCurrentPage}
                onZoomChange={studio.setZoom}
                onToggleFormulaMode={() =>
                  studio.updateSettings((prev) => ({
                    ...prev,
                    formulaMode: prev.formulaMode === 'values' ? 'formulas' : 'values',
                  }))
                }
              />
            )}

            {(isDesktop || studio.mobilePane !== 'preview') && (
              <InspectorPanel
                activeTab={studio.activeTab}
                onTabChange={studio.setActiveTab}
                settings={studio.activeSettings}
                sheets={studio.activeWorkbook.sheets}
                activeSheetIdx={studio.activeSheetIdx}
                analytics={studio.activeSheetAnalytics}
                onSelectSheet={(idx) => {
                  studio.setActiveSheetIdx(idx);
                  const targetName = studio.activeWorkbook?.sheets[idx]?.name;
                  if (targetName && studio.paginatedDoc) {
                    const pageMatch = studio.paginatedDoc.pages.find((p) => p.sheetName === targetName);
                    if (pageMatch) studio.setCurrentPage(pageMatch.pageNumber);
                  }
                }}
                onChange={studio.updateSettings}
                onResetSmartFit={studio.resetToSmartFit}
              />
            )}
          </div>

          <MobileNavBar
            pane={studio.mobilePane}
            isExporting={studio.isExporting}
            onPaneChange={handleMobilePane}
            onExport={studio.exportActivePdf}
          />

          <PrintSheetView
            doc={studio.paginatedDoc}
            fileName={studio.activeWorkbook.fileName}
            settings={studio.activeSettings}
          />
        </>
      )}
    </div>
  );
}
