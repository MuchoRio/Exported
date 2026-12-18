import { BarChart3, Download, Eye, SlidersHorizontal } from 'lucide-react';
import type { MobilePaneId } from '../hooks/useWorkbookStudio.ts';

interface MobileNavBarProps {
  pane: MobilePaneId;
  isExporting: boolean;
  onPaneChange: (pane: MobilePaneId) => void;
  onExport: () => void;
}

export function MobileNavBar({ pane, isExporting, onPaneChange, onExport }: MobileNavBarProps) {
  const items: Array<{ id: MobilePaneId; label: string; Icon: typeof Eye }> = [
    { id: 'preview', label: 'Preview', Icon: Eye },
    { id: 'settings', label: 'Settings', Icon: SlidersHorizontal },
    { id: 'insights', label: 'Insights', Icon: BarChart3 },
  ];

  return (
    <nav
      className="no-print flex items-center justify-between gap-2 border-t px-3 py-2 lg:hidden"
      style={{
        backgroundColor: 'var(--bg-panel)',
        borderColor: 'var(--border-subtle)',
      }}
    >
      <div className="grid flex-1 grid-cols-3 gap-1">
        {items.map(({ id, label, Icon }) => {
          const active = pane === id;
          return (
            <button
              key={id}
              type="button"
              onClick={() => onPaneChange(id)}
              className="flex min-h-10 items-center justify-center gap-1 whitespace-nowrap rounded-lg px-2 text-xs font-semibold"
              style={{
                backgroundColor: active ? 'var(--accent-soft)' : 'var(--bg-subtle)',
                color: active ? 'var(--accent-text)' : 'var(--text-muted)',
              }}
            >
              <Icon className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
              <span>{label}</span>
            </button>
          );
        })}
      </div>

      <button
        type="button"
        disabled={isExporting}
        onClick={onExport}
        className="inline-flex min-h-10 shrink-0 items-center gap-1.5 whitespace-nowrap rounded-lg px-3.5 text-xs font-semibold text-white disabled:opacity-50"
        style={{ backgroundColor: 'var(--accent)' }}
      >
        <Download className="h-4 w-4 shrink-0" aria-hidden="true" />
        <span>PDF</span>
      </button>
    </nav>
  );
}
