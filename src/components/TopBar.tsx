import React from 'react';
import { Download } from 'lucide-react';

export type WorkspaceTab = 'register' | 'intake' | 'studio' | 'audit' | 'settings';

interface TopBarProps {
  activeTab: WorkspaceTab;
  onSelectTab: (tab: WorkspaceTab) => void;
  hasPresentation: boolean;
  isExporting: boolean;
  onExportPptx: () => void;
}

const NAV_ITEMS: { id: WorkspaceTab; label: string }[] = [
  { id: 'register', label: 'DWOP Register' },
  { id: 'intake', label: 'New DWOP' },
  { id: 'studio', label: 'Slide Studio' },
  { id: 'audit', label: 'Engineering Audit' },
  { id: 'settings', label: 'Deck Settings' },
];

export const TopBar: React.FC<TopBarProps> = ({
  activeTab,
  onSelectTab,
  hasPresentation,
  isExporting,
  onExportPptx,
}) => {
  return (
    <header className="sticky top-0 z-30 bg-white border-b border-slate-200 px-6 h-16 flex items-center justify-between gap-8">
      <button
        type="button"
        onClick={() => onSelectTab('register')}
        className="text-lg font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-offset-4 focus-visible:outline-blue-600 cursor-pointer"
      >
        WellCraft DWOP
      </button>

      <nav
        aria-label="Primary Workspace"
        className="flex items-center gap-7 overflow-x-auto"
      >
        {NAV_ITEMS.map((item) => {
          const isActive = activeTab === item.id;
          return (
            <button
              key={item.id}
              type="button"
              onClick={() => onSelectTab(item.id)}
              className={`relative py-5 text-sm font-medium transition-colors whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-blue-600 ${
                isActive
                  ? 'text-slate-900'
                  : 'text-slate-500 hover:text-slate-900'
              }`}
            >
              {item.label}
              {isActive && (
                <span
                  aria-hidden="true"
                  className="absolute inset-x-0 bottom-0 h-0.5 bg-blue-700"
                />
              )}
            </button>
          );
        })}
      </nav>

      <div className="shrink-0">
        <button
          type="button"
          disabled={!hasPresentation || isExporting}
          onClick={onExportPptx}
          className={`inline-flex items-center gap-2 px-4 py-2 text-sm font-semibold rounded-md transition-colors whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-blue-600 ${
            hasPresentation && !isExporting
              ? 'bg-slate-900 text-white hover:bg-slate-800 cursor-pointer'
              : 'bg-slate-100 text-slate-400 cursor-not-allowed'
          }`}
        >
          <Download className="w-4 h-4" />
          <span>{isExporting ? 'Building PPTX...' : 'Export PowerPoint'}</span>
        </button>
      </div>
    </header>
  );
};
