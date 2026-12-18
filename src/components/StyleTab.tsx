import type { ExportSettings, GridlinesMode, ThemePresetId } from '../types/exportConfig.ts';

interface StyleTabProps {
  settings: ExportSettings;
  onChange: (updater: (prev: ExportSettings) => ExportSettings) => void;
}

const THEMES: Array<{ id: ThemePresetId; label: string; desc: string }> = [
  { id: 'original', label: 'Original Excel', desc: 'Preserve workbook fills, borders, and colors' },
  { id: 'corporate', label: 'Clean Corporate', desc: 'Teal headers with subtle zebra striping' },
  { id: 'minimal', label: 'Ink-Saver Minimal', desc: 'Strip fills for crisp monochrome printing' },
];

export function StyleTab({ settings, onChange }: StyleTabProps) {
  return (
    <div className="space-y-4 text-xs">
      <div className="space-y-1.5">
        <span className="block font-semibold">PDF Theme Preset</span>
        <div className="space-y-1.5">
          {THEMES.map((t) => {
            const active = settings.themePreset === t.id;
            return (
              <button
                key={t.id}
                type="button"
                onClick={() => onChange((prev) => ({ ...prev, themePreset: t.id }))}
                className="flex min-h-10 w-full flex-col items-start rounded-lg border px-3 py-2 text-left transition-colors"
                style={{
                  backgroundColor: active ? 'var(--accent-soft)' : 'var(--bg-subtle)',
                  borderColor: active ? 'var(--accent)' : 'var(--border-subtle)',
                  color: active ? 'var(--accent-text)' : 'var(--text-primary)',
                }}
              >
                <span className="whitespace-nowrap font-semibold">{t.label}</span>
                <span className="mt-0.5 text-[11px]" style={{ color: 'var(--text-muted)' }}>
                  {t.desc}
                </span>
              </button>
            );
          })}
        </div>
      </div>

      <div className="space-y-1.5 border-t pt-3" style={{ borderColor: 'var(--border-subtle)' }}>
        <span className="block font-semibold">Table Gridlines</span>
        <div className="grid grid-cols-3 gap-1.5">
          {(['auto', 'always', 'never'] as GridlinesMode[]).map((mode) => {
            const active = settings.showGridlines === mode;
            return (
              <button
                key={mode}
                type="button"
                onClick={() => onChange((prev) => ({ ...prev, showGridlines: mode }))}
                className="min-h-9 whitespace-nowrap rounded-lg border px-2 font-medium capitalize transition-colors"
                style={{
                  backgroundColor: active ? 'var(--accent-soft)' : 'var(--bg-subtle)',
                  borderColor: active ? 'var(--accent)' : 'var(--border-subtle)',
                  color: active ? 'var(--accent-text)' : 'var(--text-primary)',
                }}
              >
                {mode}
              </button>
            );
          })}
        </div>
        <p className="text-[11px]" style={{ color: 'var(--text-muted)' }}>
          Auto hides light gridlines when Excel cells already define borders.
        </p>
      </div>

      <div className="space-y-1.5 border-t pt-3" style={{ borderColor: 'var(--border-subtle)' }}>
        <span className="block font-semibold">Page Header & Footer Chrome</span>
        {[
          { key: 'showSheetTitle' as const, label: 'Show sheet tab name in header' },
          { key: 'showHeader' as const, label: 'Show file name in header' },
          { key: 'showFooter' as const, label: 'Show footer attribution' },
          { key: 'showPageNumbers' as const, label: 'Show Page X of Y' },
          { key: 'showTimestamp' as const, label: 'Include export UTC timestamp' },
        ].map((item) => (
          <label key={item.key} htmlFor={`style-${item.key}`} className="flex min-h-9 cursor-pointer items-center justify-between gap-2">
            <span>{item.label}</span>
            <input
              id={`style-${item.key}`}
              name={item.key}
              type="checkbox"
              checked={settings[item.key]}
              onChange={(e) => onChange((prev) => ({ ...prev, [item.key]: e.target.checked }))}
              className="h-4 w-4 accent-[#0F766E]"
            />
          </label>
        ))}
      </div>

      <div className="space-y-1.5 border-t pt-3" style={{ borderColor: 'var(--border-subtle)' }}>
        <label className="block space-y-1" htmlFor="watermark-input">
          <span className="block font-semibold">Diagonal Watermark (Optional)</span>
          <input
            id="watermark-input"
            name="watermarkText"
            type="text"
            maxLength={32}
            placeholder="e.g. CONFIDENTIAL or DRAFT"
            value={settings.watermarkText}
            onChange={(e) => onChange((prev) => ({ ...prev, watermarkText: e.target.value }))}
            className="h-10 w-full rounded-lg border px-2.5 text-xs"
            style={{
              backgroundColor: 'var(--bg-subtle)',
              borderColor: 'var(--border-subtle)',
              color: 'var(--text-primary)',
            }}
          />
        </label>
      </div>
    </div>
  );
}
