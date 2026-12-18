import { AlertTriangle, CheckCircle2, Sparkles } from 'lucide-react';
import type { ExportSettings } from '../types/exportConfig.ts';
import type { SheetAnalytics, SheetRecommendation } from '../types/workbook.ts';

interface SmartAdvisorBannerProps {
  recommendation: SheetRecommendation | null;
  analytics: SheetAnalytics | null;
  settings: ExportSettings;
  onApplyRecommendation: () => void;
  onOpenInsights: () => void;
}

export function SmartAdvisorBanner({
  recommendation,
  analytics,
  settings,
  onApplyRecommendation,
  onOpenInsights,
}: SmartAdvisorBannerProps) {
  if (!recommendation && !analytics) return null;

  const isAlreadyAligned =
    recommendation &&
    settings.paperSize === recommendation.paperSize &&
    settings.orientation === recommendation.orientation &&
    settings.fitMode === recommendation.fitMode;

  const errorCount = analytics?.errorCells.length ?? 0;

  return (
    <div
      className="no-print flex flex-wrap items-center justify-between gap-2 border-b px-3 py-2 sm:px-5"
      style={{
        backgroundColor: 'var(--bg-panel)',
        borderColor: 'var(--border-subtle)',
      }}
    >
      {recommendation && (
        <div className="flex min-w-0 basis-full items-center gap-2 text-xs sm:basis-auto sm:flex-1">
          <Sparkles className="h-4 w-4 shrink-0" style={{ color: 'var(--accent-text)' }} aria-hidden="true" />
          <p className="min-w-0 sm:truncate" title={recommendation.reasons.join(' ')}>
            <span className="font-semibold">Advisor:</span>{' '}
            <span style={{ color: 'var(--text-muted)' }}>
              {recommendation.paperSize} {recommendation.orientation} ({recommendation.fitMode})
              {recommendation.reasons[0] ? `, ${recommendation.reasons[0]}` : ''}
            </span>
          </p>
        </div>
      )}

      <div className="flex shrink-0 items-center gap-2">
        {errorCount > 0 && (
          <button
            type="button"
            onClick={onOpenInsights}
            className="inline-flex min-h-9 shrink-0 items-center gap-1.5 whitespace-nowrap rounded-lg border px-2.5 text-xs font-semibold transition-opacity hover:opacity-90"
            style={{
              backgroundColor: 'var(--err-bg)',
              borderColor: 'var(--err-border)',
              color: 'var(--err-text)',
            }}
          >
            <AlertTriangle className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
            <span>{errorCount} Formula Error(s)</span>
          </button>
        )}

        {recommendation && (
          <button
            type="button"
            onClick={onApplyRecommendation}
            className="inline-flex min-h-9 shrink-0 items-center gap-1.5 whitespace-nowrap rounded-lg border px-3 text-xs font-semibold transition-colors"
            style={{
              backgroundColor: isAlreadyAligned ? 'var(--bg-subtle)' : 'var(--accent-soft)',
              borderColor: isAlreadyAligned ? 'var(--border-subtle)' : 'var(--accent)',
              color: isAlreadyAligned ? 'var(--text-muted)' : 'var(--accent-text)',
            }}
          >
            {isAlreadyAligned && <CheckCircle2 className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />}
            <span>{isAlreadyAligned ? 'Optimal Applied' : 'Apply Smart Fit'}</span>
          </button>
        )}
      </div>
    </div>
  );
}
