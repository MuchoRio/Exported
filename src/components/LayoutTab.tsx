import { MARGIN_PRESETS, PAPER_SIZES } from '../constants/papers.ts';
import type { ExportSettings, MarginPresetId, OrientationSetting } from '../types/exportConfig.ts';
import type { FitMode, PaperSizeId } from '../types/workbook.ts';

interface LayoutTabProps {
  settings: ExportSettings;
  onChange: (updater: (prev: ExportSettings) => ExportSettings) => void;
  onResetSmartFit: () => void;
}

const FIT_OPTIONS: Array<{ id: FitMode; label: string; hint: string }> = [
  { id: 'fit-columns', label: 'Fit Columns', hint: 'Fit all columns onto 1 page width' },
  { id: 'auto-content', label: 'Auto Content', hint: 'Proportional widths + smart wrap' },
  { id: 'fit-page', label: 'Fit 1 Page', hint: 'Shrink full sheet onto 1 crisp page' },
  { id: 'tile-actual', label: 'Tile Actual', hint: 'Split wide columns across pages' },
];

export function LayoutTab({ settings, onChange, onResetSmartFit }: LayoutTabProps) {
  return (
    <div className="space-y-4 text-xs">
      <div className="flex items-center justify-between gap-2">
        <span className="font-semibold">Page Setup</span>
        <button
          type="button"
          onClick={onResetSmartFit}
          className="min-h-8 shrink-0 whitespace-nowrap rounded-md border px-2.5 text-[11px] font-semibold transition-colors hover:opacity-90"
          style={{
            backgroundColor: 'var(--accent-soft)',
            borderColor: 'var(--accent)',
            color: 'var(--accent-text)',
          }}
        >
          Reset to Smart Fit
        </button>
      </div>
      <div className="space-y-1.5">
        <label className="block font-semibold" htmlFor="paper-size-select">
          Paper Size
        </label>
        <select
          id="paper-size-select"
          name="paperSize"
          value={settings.paperSize}
          onChange={(e) => onChange((prev) => ({ ...prev, paperSize: e.target.value as PaperSizeId }))}
          className="h-10 w-full rounded-lg border px-2.5 text-xs font-medium"
          style={{
            backgroundColor: 'var(--bg-subtle)',
            borderColor: 'var(--border-subtle)',
            color: 'var(--text-primary)',
          }}
        >
          {Object.values(PAPER_SIZES).map((p) => (
            <option key={p.id} value={p.id}>
              {p.label}
            </option>
          ))}
        </select>
      </div>

      <div className="space-y-1.5">
        <span className="block font-semibold">Orientation</span>
        <div className="grid grid-cols-3 gap-1.5">
          {(['auto', 'portrait', 'landscape'] as OrientationSetting[]).map((orient) => {
            const active = settings.orientation === orient;
            return (
              <button
                key={orient}
                type="button"
                onClick={() => onChange((prev) => ({ ...prev, orientation: orient }))}
                className="min-h-10 whitespace-nowrap rounded-lg border px-2 font-medium capitalize transition-colors"
                style={{
                  backgroundColor: active ? 'var(--accent-soft)' : 'var(--bg-subtle)',
                  borderColor: active ? 'var(--accent)' : 'var(--border-subtle)',
                  color: active ? 'var(--accent-text)' : 'var(--text-primary)',
                }}
              >
                {orient}
              </button>
            );
          })}
        </div>
      </div>

      <div className="space-y-1.5">
        <span className="block font-semibold">Responsive Scaling Mode</span>
        <div className="grid grid-cols-2 gap-1.5">
          {FIT_OPTIONS.map((opt) => {
            const active = settings.fitMode === opt.id;
            return (
              <button
                key={opt.id}
                type="button"
                onClick={() => onChange((prev) => ({ ...prev, fitMode: opt.id }))}
                className="flex min-h-10 flex-col items-start justify-center rounded-lg border px-2.5 py-2 text-left transition-colors"
                style={{
                  backgroundColor: active ? 'var(--accent-soft)' : 'var(--bg-subtle)',
                  borderColor: active ? 'var(--accent)' : 'var(--border-subtle)',
                  color: active ? 'var(--accent-text)' : 'var(--text-primary)',
                }}
              >
                <span className="whitespace-nowrap font-semibold">{opt.label}</span>
                <span className="mt-0.5 text-[11px] leading-tight" style={{ color: 'var(--text-muted)' }}>
                  {opt.hint}
                </span>
              </button>
            );
          })}
        </div>
      </div>

      <label className="block space-y-1.5" htmlFor="custom-scale-range">
        <div className="flex items-center justify-between">
          <span className="font-semibold">Content Scale Adjust</span>
          <span className="tabular-nums font-semibold" style={{ color: 'var(--accent-text)' }}>
            {settings.customScalePct}%
          </span>
        </div>
        <input
          id="custom-scale-range"
          name="customScalePct"
          type="range"
          min={60}
          max={120}
          step={5}
          value={settings.customScalePct}
          onChange={(e) => onChange((prev) => ({ ...prev, customScalePct: Number(e.target.value) || 100 }))}
          className="w-full accent-[#0F766E]"
        />
      </label>

      <div className="space-y-1.5">
        <span className="block font-semibold">Margins</span>
        <div className="grid grid-cols-3 gap-1.5">
          {(Object.keys(MARGIN_PRESETS) as MarginPresetId[]).map((id) => {
            const active = settings.marginPreset === id;
            return (
              <button
                key={id}
                type="button"
                onClick={() => onChange((prev) => ({ ...prev, marginPreset: id }))}
                className="min-h-10 whitespace-nowrap rounded-lg border px-2 font-medium capitalize transition-colors"
                style={{
                  backgroundColor: active ? 'var(--accent-soft)' : 'var(--bg-subtle)',
                  borderColor: active ? 'var(--accent)' : 'var(--border-subtle)',
                  color: active ? 'var(--accent-text)' : 'var(--text-primary)',
                }}
              >
                {id}
              </button>
            );
          })}
        </div>
      </div>

      <div className="grid grid-cols-2 gap-3">
        <label className="space-y-1" htmlFor="repeat-header-rows">
          <span className="block font-semibold">Repeat Top Rows</span>
          <input
            id="repeat-header-rows"
            name="repeatHeaderRows"
            type="number"
            min={0}
            max={5}
            value={settings.repeatHeaderRows}
            onChange={(e) =>
              onChange((prev) => ({ ...prev, repeatHeaderRows: Math.max(0, Math.min(5, Number(e.target.value) || 0)) }))
            }
            className="h-10 w-full rounded-lg border px-2.5 text-xs"
            style={{
              backgroundColor: 'var(--bg-subtle)',
              borderColor: 'var(--border-subtle)',
              color: 'var(--text-primary)',
            }}
          />
        </label>

        <label className="space-y-1" htmlFor="min-font-pt">
          <span className="block font-semibold">Min Font (pt)</span>
          <input
            id="min-font-pt"
            name="minFontPt"
            type="number"
            min={4.5}
            max={11}
            step={0.5}
            value={settings.minFontPt}
            onChange={(e) =>
              onChange((prev) => ({ ...prev, minFontPt: Math.max(4.5, Math.min(11, Number(e.target.value) || 5.5)) }))
            }
            className="h-10 w-full rounded-lg border px-2.5 text-xs"
            style={{
              backgroundColor: 'var(--bg-subtle)',
              borderColor: 'var(--border-subtle)',
              color: 'var(--text-primary)',
            }}
          />
        </label>
      </div>

      {settings.fitMode === 'tile-actual' && (
        <label className="block space-y-1" htmlFor="repeat-left-cols">
          <span className="block font-semibold">Repeat Left ID Columns (Tile Mode)</span>
          <input
            id="repeat-left-cols"
            name="repeatLeftCols"
            type="number"
            min={0}
            max={4}
            value={settings.repeatLeftCols}
            onChange={(e) =>
              onChange((prev) => ({ ...prev, repeatLeftCols: Math.max(0, Math.min(4, Number(e.target.value) || 0)) }))
            }
            className="h-10 w-full rounded-lg border px-2.5 text-xs"
            style={{
              backgroundColor: 'var(--bg-subtle)',
              borderColor: 'var(--border-subtle)',
              color: 'var(--text-primary)',
            }}
          />
        </label>
      )}

      <div className="space-y-2 border-t pt-3" style={{ borderColor: 'var(--border-subtle)' }}>
        <label className="flex min-h-9 cursor-pointer items-center justify-between gap-2" htmlFor="trim-empty-rows">
          <span>Trim empty trailing rows</span>
          <input
            id="trim-empty-rows"
            name="trimEmptyRows"
            type="checkbox"
            checked={settings.trimEmptyRows}
            onChange={(e) => onChange((prev) => ({ ...prev, trimEmptyRows: e.target.checked }))}
            className="h-4 w-4 accent-[#0F766E]"
          />
        </label>
        <label className="flex min-h-9 cursor-pointer items-center justify-between gap-2" htmlFor="trim-empty-cols">
          <span>Trim empty trailing columns</span>
          <input
            id="trim-empty-cols"
            name="trimEmptyCols"
            type="checkbox"
            checked={settings.trimEmptyCols}
            onChange={(e) => onChange((prev) => ({ ...prev, trimEmptyCols: e.target.checked }))}
            className="h-4 w-4 accent-[#0F766E]"
          />
        </label>
      </div>
    </div>
  );
}
