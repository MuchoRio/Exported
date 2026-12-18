import { BarChart3, Columns3, Palette, SlidersHorizontal } from 'lucide-react';
import type { InspectorTabId } from '../hooks/useWorkbookStudio.ts';
import type { ExportSettings } from '../types/exportConfig.ts';
import type { SheetAnalytics, SheetData } from '../types/workbook.ts';
import { InsightsTab } from './InsightsTab.tsx';
import { LayoutTab } from './LayoutTab.tsx';
import { SheetsColumnsTab } from './SheetsColumnsTab.tsx';
import { StyleTab } from './StyleTab.tsx';

interface InspectorPanelProps {
  activeTab: InspectorTabId;
  onTabChange: (tab: InspectorTabId) => void;
  settings: ExportSettings;
  sheets: SheetData[];
  activeSheetIdx: number;
  analytics: SheetAnalytics | null;
  onSelectSheet: (idx: number) => void;
  onChange: (updater: (prev: ExportSettings) => ExportSettings) => void;
  onResetSmartFit: () => void;
}

const TABS: Array<{ id: InspectorTabId; label: string; Icon: typeof SlidersHorizontal }> = [
  { id: 'layout', label: 'Layout', Icon: SlidersHorizontal },
  { id: 'style', label: 'Style', Icon: Palette },
  { id: 'sheets', label: 'Sheets', Icon: Columns3 },
  { id: 'insights', label: 'Insights', Icon: BarChart3 },
];

export function InspectorPanel({
  activeTab,
  onTabChange,
  settings,
  sheets,
  activeSheetIdx,
  analytics,
  onSelectSheet,
  onChange,
  onResetSmartFit,
}: InspectorPanelProps) {
  const errCount = analytics?.errorCells.length ?? 0;

  return (
    <aside
      className="no-print flex h-full w-full flex-col border-l lg:w-[340px] lg:shrink-0"
      style={{
        backgroundColor: 'var(--bg-panel)',
        borderColor: 'var(--border-subtle)',
      }}
    >
      <div
        className="grid grid-cols-4 gap-1 border-b p-1.5"
        style={{ borderColor: 'var(--border-subtle)', backgroundColor: 'var(--bg-subtle)' }}
      >
        {TABS.map(({ id, label, Icon }) => {
          const active = activeTab === id;
          return (
            <button
              key={id}
              type="button"
              onClick={() => onTabChange(id)}
              className="relative flex min-h-10 items-center justify-center gap-1 whitespace-nowrap rounded-md px-1 text-xs font-semibold transition-colors"
              style={{
                backgroundColor: active ? 'var(--bg-panel)' : 'transparent',
                color: active ? 'var(--accent-text)' : 'var(--text-muted)',
              }}
            >
              <Icon className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
              <span>{label}</span>
              {id === 'insights' && errCount > 0 && (
                <span
                  className="ml-0.5 inline-flex h-4 min-w-4 items-center justify-center rounded-full px-1 text-[10px] font-bold text-white"
                  style={{ backgroundColor: '#B91C1C' }}
                >
                  {errCount}
                </span>
              )}
            </button>
          );
        })}
      </div>

      <div className="flex-1 overflow-y-auto p-4">
        {activeTab === 'layout' && (
          <LayoutTab settings={settings} onChange={onChange} onResetSmartFit={onResetSmartFit} />
        )}
        {activeTab === 'style' && <StyleTab settings={settings} onChange={onChange} />}
        {activeTab === 'sheets' && (
          <SheetsColumnsTab
            sheets={sheets}
            activeSheetIdx={activeSheetIdx}
            settings={settings}
            onSelectSheet={onSelectSheet}
            onChange={onChange}
          />
        )}
        {activeTab === 'insights' && <InsightsTab analytics={analytics} />}
      </div>
    </aside>
  );
}
