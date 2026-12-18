import { AlertTriangle, Calculator, CheckCircle2 } from 'lucide-react';
import type { SheetAnalytics } from '../types/workbook.ts';

interface InsightsTabProps {
  analytics: SheetAnalytics | null;
}

function fmtStat(n: number): string {
  return Number.isInteger(n)
    ? n.toLocaleString('en-US')
    : n.toLocaleString('en-US', { maximumFractionDigits: 2 });
}

export function InsightsTab({ analytics }: InsightsTabProps) {
  if (!analytics) {
    return (
      <div className="p-4 text-xs" style={{ color: 'var(--text-muted)' }}>
        No active sheet metrics available.
      </div>
    );
  }

  return (
    <div className="space-y-4 text-xs">
      <div className="grid grid-cols-2 gap-2">
        {[
          { label: 'Active Grid', value: `${analytics.totalRows}r x ${analytics.totalCols}c` },
          { label: 'Non-Empty Cells', value: analytics.nonEmptyCells.toLocaleString('en-US') },
          { label: 'Formulas Found', value: `${analytics.formulaCount} (${analytics.evaluatedFormulaCount} eval)` },
          { label: 'Trimmed Empty', value: `${analytics.emptyRowsTrimmed}r / ${analytics.emptyColsTrimmed}c` },
        ].map((card) => (
          <div
            key={card.label}
            className="rounded-lg border p-2.5"
            style={{ backgroundColor: 'var(--bg-subtle)', borderColor: 'var(--border-subtle)' }}
          >
            <div className="text-[11px]" style={{ color: 'var(--text-muted)' }}>
              {card.label}
            </div>
            <div className="mt-0.5 whitespace-nowrap text-sm font-bold tabular-nums">{card.value}</div>
          </div>
        ))}
      </div>

      <div className="space-y-2 border-t pt-3" style={{ borderColor: 'var(--border-subtle)' }}>
        <div className="flex items-center gap-1.5 font-semibold">
          {analytics.errorCells.length > 0 ? (
            <AlertTriangle className="h-4 w-4 shrink-0" style={{ color: 'var(--err-text)' }} aria-hidden="true" />
          ) : (
            <CheckCircle2 className="h-4 w-4 shrink-0" style={{ color: 'var(--accent-text)' }} aria-hidden="true" />
          )}
          <span>Formula & Error Audit</span>
        </div>

        {analytics.errorCells.length === 0 ? (
          <div
            className="rounded-lg border px-3 py-2 text-xs"
            style={{
              backgroundColor: 'var(--accent-soft)',
              borderColor: 'var(--border-subtle)',
              color: 'var(--accent-text)',
            }}
          >
            Zero formula errors detected in {analytics.sheetName}. Safe for PDF export.
          </div>
        ) : (
          <div className="space-y-1.5">
            {analytics.errorCells.map((err) => (
              <div
                key={err.address}
                className="rounded-lg border px-3 py-2"
                style={{
                  backgroundColor: 'var(--err-bg)',
                  borderColor: 'var(--err-border)',
                  color: 'var(--err-text)',
                }}
              >
                <div className="flex items-center justify-between font-semibold">
                  <span>Cell {err.address}</span>
                  <span className="whitespace-nowrap">{err.code}</span>
                </div>
                {err.formula && (
                  <div className="mt-0.5 font-mono text-[11px] opacity-90">
                    ={err.formula.replace(/^=/, '')}
                  </div>
                )}
              </div>
            ))}
          </div>
        )}
      </div>

      <div className="space-y-2 border-t pt-3" style={{ borderColor: 'var(--border-subtle)' }}>
        <div className="flex items-center gap-1.5 font-semibold">
          <Calculator className="h-4 w-4 shrink-0" style={{ color: 'var(--accent-text)' }} aria-hidden="true" />
          <span>Numeric Column Analytics</span>
        </div>

        {analytics.columnStats.length === 0 ? (
          <p style={{ color: 'var(--text-muted)' }}>No numeric columns detected on this sheet.</p>
        ) : (
          <div className="space-y-2">
            {analytics.columnStats.map((stat) => (
              <div
                key={stat.colIndex}
                className="rounded-lg border p-2.5"
                style={{ backgroundColor: 'var(--bg-subtle)', borderColor: 'var(--border-subtle)' }}
              >
                <div className="flex items-center justify-between gap-2 font-semibold">
                  <span className="min-w-0 truncate">
                    [{stat.colLetter}] {stat.header}
                  </span>
                  <span className="shrink-0 whitespace-nowrap text-[11px]" style={{ color: 'var(--text-muted)' }}>
                    n={stat.numericCount}
                  </span>
                </div>
                <div className="mt-1.5 grid grid-cols-2 gap-x-3 gap-y-1 text-[11px] tabular-nums">
                  <div>
                    <span style={{ color: 'var(--text-muted)' }}>Sum: </span>
                    <span className="font-semibold">{fmtStat(stat.sum)}</span>
                  </div>
                  <div>
                    <span style={{ color: 'var(--text-muted)' }}>Avg: </span>
                    <span className="font-semibold">{fmtStat(stat.avg)}</span>
                  </div>
                  <div>
                    <span style={{ color: 'var(--text-muted)' }}>Min: </span>
                    <span className="font-semibold">{fmtStat(stat.min)}</span>
                  </div>
                  <div>
                    <span style={{ color: 'var(--text-muted)' }}>Max: </span>
                    <span className="font-semibold">{fmtStat(stat.max)}</span>
                  </div>
                </div>
              </div>
            ))}
          </div>
        )}
      </div>
    </div>
  );
}
