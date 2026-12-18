import { colIndexToLetters, makeCellKey } from '../engine/cellRef.ts';
import type { ExportSettings } from '../types/exportConfig.ts';
import type { SheetData } from '../types/workbook.ts';

interface SheetsColumnsTabProps {
  sheets: SheetData[];
  activeSheetIdx: number;
  settings: ExportSettings;
  onSelectSheet: (idx: number) => void;
  onChange: (updater: (prev: ExportSettings) => ExportSettings) => void;
}

export function SheetsColumnsTab({
  sheets,
  activeSheetIdx,
  settings,
  onSelectSheet,
  onChange,
}: SheetsColumnsTabProps) {
  const activeSheet = sheets[activeSheetIdx] ?? sheets[0];
  if (!activeSheet) return null;

  const activeOverride = settings.sheetOverrides[activeSheet.name] ?? {};
  const hiddenSet = new Set(activeOverride.hiddenCols ?? []);

  const toggleSheetSelected = (sheetName: string, checked: boolean) => {
    onChange((prev) => ({
      ...prev,
      sheetOverrides: {
        ...prev.sheetOverrides,
        [sheetName]: {
          ...prev.sheetOverrides[sheetName],
          selected: checked,
        },
      },
    }));
  };

  const toggleColumnHidden = (colIndex: number) => {
    onChange((prev) => {
      const current = prev.sheetOverrides[activeSheet.name]?.hiddenCols ?? [];
      const next = current.includes(colIndex)
        ? current.filter((c) => c !== colIndex)
        : [...current, colIndex];
      return {
        ...prev,
        sheetOverrides: {
          ...prev.sheetOverrides,
          [activeSheet.name]: {
            ...prev.sheetOverrides[activeSheet.name],
            hiddenCols: next,
          },
        },
      };
    });
  };

  return (
    <div className="space-y-4 text-xs">
      <div className="space-y-1.5">
        <span className="block font-semibold">Included Sheets ({sheets.length})</span>
        <div className="space-y-1.5">
          {sheets.map((s, idx) => {
            const isSelected = settings.sheetOverrides[s.name]?.selected !== false;
            const isCurrent = idx === activeSheetIdx;
            return (
              <div
                key={s.name}
                className="flex min-h-10 items-center justify-between gap-2 rounded-lg border px-2.5 py-1.5"
                style={{
                  backgroundColor: isCurrent ? 'var(--accent-soft)' : 'var(--bg-subtle)',
                  borderColor: isCurrent ? 'var(--accent)' : 'var(--border-subtle)',
                }}
              >
                <div className="flex min-w-0 flex-1 items-center gap-2">
                  <input
                    id={`sheet-select-${idx}`}
                    name={`sheet-${idx}`}
                    type="checkbox"
                    checked={isSelected}
                    aria-label={`Include ${s.name} in PDF`}
                    onChange={(e) => toggleSheetSelected(s.name, e.target.checked)}
                    className="h-4 w-4 shrink-0 accent-[#0F766E]"
                  />
                  <button
                    type="button"
                    onClick={() => onSelectSheet(idx)}
                    className="min-w-0 flex-1 truncate text-left font-medium"
                  >
                    {s.name}
                  </button>
                </div>
                <span className="shrink-0 whitespace-nowrap text-[11px]" style={{ color: 'var(--text-muted)' }}>
                  {s.rows}r x {s.cols}c
                </span>
              </div>
            );
          })}
        </div>
      </div>

      <div className="space-y-1.5 border-t pt-3" style={{ borderColor: 'var(--border-subtle)' }}>
        <label className="block space-y-1" htmlFor="print-area-input">
          <span className="block font-semibold">Print Area Range ({activeSheet.name})</span>
          <input
            id="print-area-input"
            name="printArea"
            type="text"
            placeholder="Optional e.g. A1:G25"
            value={activeOverride.printArea ?? ''}
            onChange={(e) => {
              const val = e.target.value.toUpperCase();
              onChange((prev) => ({
                ...prev,
                sheetOverrides: {
                  ...prev.sheetOverrides,
                  [activeSheet.name]: {
                    ...prev.sheetOverrides[activeSheet.name],
                    printArea: val,
                  },
                },
              }));
            }}
            className="h-10 w-full rounded-lg border px-2.5 text-xs uppercase"
            style={{
              backgroundColor: 'var(--bg-subtle)',
              borderColor: 'var(--border-subtle)',
              color: 'var(--text-primary)',
            }}
          />
        </label>
      </div>

      <div className="space-y-2 border-t pt-3" style={{ borderColor: 'var(--border-subtle)' }}>
        <div className="flex items-center justify-between">
          <span className="font-semibold">Column Visibility ({activeSheet.name})</span>
          {hiddenSet.size > 0 && (
            <button
              type="button"
              onClick={() =>
                onChange((prev) => ({
                  ...prev,
                  sheetOverrides: {
                    ...prev.sheetOverrides,
                    [activeSheet.name]: {
                      ...prev.sheetOverrides[activeSheet.name],
                      hiddenCols: [],
                    },
                  },
                }))
              }
              className="whitespace-nowrap text-[11px] font-semibold"
              style={{ color: 'var(--accent-text)' }}
            >
              Show All
            </button>
          )}
        </div>

        <div className="max-h-56 space-y-1 overflow-y-auto pr-1">
          {Array.from({ length: activeSheet.cols }, (_, c) => {
            const visible = !hiddenSet.has(c) && activeSheet.colWidths[c] !== 0;
            const headerCell =
              activeSheet.cells[makeCellKey(0, c)] ?? activeSheet.cells[makeCellKey(1, c)];
            const label = headerCell?.displayValue.trim() || `Column ${colIndexToLetters(c)}`;
            return (
              <label
                key={c}
                className="flex min-h-9 cursor-pointer items-center justify-between gap-2 rounded-md border px-2.5 py-1"
                style={{
                  backgroundColor: 'var(--bg-subtle)',
                  borderColor: 'var(--border-subtle)',
                }}
              >
                <span className="min-w-0 truncate">
                  <span className="font-mono font-semibold" style={{ color: 'var(--accent-text)' }}>
                    {colIndexToLetters(c)}
                  </span>{' '}
                  {label}
                </span>
                <input
                  id={`col-visible-${c}`}
                  name={`col-${c}`}
                  type="checkbox"
                  checked={visible}
                  onChange={() => toggleColumnHidden(c)}
                  className="h-4 w-4 shrink-0 accent-[#0F766E]"
                />
              </label>
            );
          })}
        </div>
      </div>
    </div>
  );
}
