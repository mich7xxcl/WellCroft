import React, { useMemo, useState } from 'react';
import {
  Copy,
  Download,
  ExternalLink,
  FilePlus2,
  FolderOpen,
  Search,
  ShieldAlert,
  Trash2,
} from 'lucide-react';
import type { DwopRegisterEntry, DwopStatus } from '../types/dwop';

interface DwopRegisterHomeProps {
  entries: DwopRegisterEntry[];
  activeRegisterId: string | null;
  isLoading: boolean;
  onCreateNewDwop: () => void;
  onLoadReferenceAndIntake: () => void;
  onOpenEntryInStudio: (entry: DwopRegisterEntry, slideIdx?: number) => void;
  onOpenEntryAudit: (entry: DwopRegisterEntry) => void;
  onExportEntryPptx: (entry: DwopRegisterEntry) => void;
  onUpdateEntryStatus: (id: string, status: DwopStatus) => void;
  onDuplicateEntry: (id: string) => void;
  onDeleteEntry: (id: string) => void;
}

const STATUS_LABELS: Record<DwopStatus, string> = {
  draft: 'Draft',
  in_review: 'In Review',
  approved: 'Approved',
  archived: 'Archived',
};

const STATUS_TEXT_CLASS: Record<DwopStatus, string> = {
  draft: 'text-slate-700',
  in_review: 'text-amber-700',
  approved: 'text-emerald-700',
  archived: 'text-slate-400',
};

function formatShortDate(iso: string): string {
  try {
    const d = new Date(iso);
    return d.toLocaleDateString(undefined, {
      month: 'short',
      day: 'numeric',
      year: 'numeric',
    });
  } catch {
    return iso;
  }
}

export const DwopRegisterHome: React.FC<DwopRegisterHomeProps> = ({
  entries,
  activeRegisterId,
  isLoading,
  onCreateNewDwop,
  onLoadReferenceAndIntake,
  onOpenEntryInStudio,
  onOpenEntryAudit,
  onExportEntryPptx,
  onUpdateEntryStatus,
  onDuplicateEntry,
  onDeleteEntry,
}) => {
  const [searchQuery, setSearchQuery] = useState('');
  const [statusFilter, setStatusFilter] = useState<'all' | DwopStatus>('all');
  const [selectedId, setSelectedId] = useState<string | null>(activeRegisterId);
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);

  const filteredEntries = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return entries.filter((entry) => {
      if (statusFilter !== 'all' && entry.status !== statusFilter) return false;
      if (!q) return true;
      return (
        entry.wellName.toLowerCase().includes(q) ||
        entry.operator.toLowerCase().includes(q) ||
        entry.fieldBlock.toLowerCase().includes(q) ||
        entry.rigName.toLowerCase().includes(q) ||
        entry.wellType.toLowerCase().includes(q)
      );
    });
  }, [entries, searchQuery, statusFilter]);

  const selectedEntry = useMemo(() => {
    if (filteredEntries.length === 0) return null;
    return (
      filteredEntries.find((e) => e.id === selectedId) ||
      filteredEntries.find((e) => e.id === activeRegisterId) ||
      filteredEntries[0]
    );
  }, [filteredEntries, selectedId, activeRegisterId]);

  const counts = useMemo(() => {
    const total = entries.length;
    const approved = entries.filter((e) => e.status === 'approved').length;
    const active = entries.filter(
      (e) => e.status === 'draft' || e.status === 'in_review'
    ).length;
    const criticalFlags = entries.reduce((sum, e) => sum + (e.criticalFlagsCount || 0), 0);
    return { total, approved, active, criticalFlags };
  }, [entries]);

  return (
    <div className="max-w-[1400px] mx-auto px-6 py-8 space-y-6">
      {/* Page Header */}
      <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-4 pb-6 border-b border-slate-200">
        <div>
          <h1 className="text-2xl font-bold tracking-tight text-slate-900">
            DWOP Register
          </h1>
          <p className="mt-1.5 text-sm text-slate-600 max-w-2xl">
            Manage, review, and export synthesized Drilling Well On Paper presentations across wells, rigs, and approval stages.
          </p>
        </div>

        <div className="flex items-center gap-3 shrink-0">
          <button
            type="button"
            onClick={onCreateNewDwop}
            className="inline-flex items-center gap-2 px-4 py-2 text-sm font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <FilePlus2 className="w-4 h-4" />
            <span>Create New DWOP</span>
          </button>
        </div>
      </div>

      {/* 4-Column Summary Strip */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
        <div className="bg-white border border-slate-200 rounded-md px-4 py-3.5">
          <div className="text-xs font-medium text-slate-500">Total DWOP Presentations</div>
          <div className="mt-1 text-2xl font-bold text-slate-900 font-mono tabular-nums">
            {counts.total}
          </div>
        </div>
        <div className="bg-white border border-slate-200 rounded-md px-4 py-3.5">
          <div className="text-xs font-medium text-slate-500">Approved Pre-Spud</div>
          <div className="mt-1 text-2xl font-bold text-emerald-700 font-mono tabular-nums">
            {counts.approved}
          </div>
        </div>
        <div className="bg-white border border-slate-200 rounded-md px-4 py-3.5">
          <div className="text-xs font-medium text-slate-500">Draft & In Review</div>
          <div className="mt-1 text-2xl font-bold text-amber-700 font-mono tabular-nums">
            {counts.active}
          </div>
        </div>
        <div className="bg-white border border-slate-200 rounded-md px-4 py-3.5">
          <div className="text-xs font-medium text-slate-500">Critical Engineering Flags</div>
          <div className="mt-1 text-2xl font-bold text-red-700 font-mono tabular-nums">
            {counts.criticalFlags}
          </div>
        </div>
      </div>

      {/* Search & Filter Toolbar */}
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-3">
        <div className="relative flex-1 max-w-md">
          <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
          <input
            type="text"
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            placeholder="Search by well name, operator, field, or rig..."
            className="w-full pl-9 pr-3 py-2 text-sm bg-white border border-slate-300 rounded-md focus:outline-none focus:border-blue-700"
          />
        </div>

        <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-md overflow-x-auto">
          {(
            [
              ['all', 'All'],
              ['draft', 'Draft'],
              ['in_review', 'In Review'],
              ['approved', 'Approved'],
              ['archived', 'Archived'],
            ] as ['all' | DwopStatus, string][]
          ).map(([key, label]) => (
            <button
              key={key}
              type="button"
              onClick={() => setStatusFilter(key)}
              className={`px-3 py-1.5 text-xs font-medium rounded transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                statusFilter === key
                  ? 'bg-white text-slate-900 shadow-sm'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              {label}
            </button>
          ))}
        </div>
      </div>

      {/* Main Content Area: Loading / Empty / Register Grid + Quick Inspector */}
      {isLoading ? (
        <div className="bg-white border border-slate-200 rounded-md p-6 space-y-3">
          <div className="h-5 bg-slate-100 rounded w-1/3" />
          <div className="h-10 bg-slate-100 rounded w-full" />
          <div className="h-10 bg-slate-100 rounded w-full" />
          <div className="h-10 bg-slate-100 rounded w-full" />
        </div>
      ) : entries.length === 0 ? (
        <div className="bg-white border border-slate-200 rounded-md p-12 text-center">
          <div className="mx-auto w-11 h-11 rounded-md bg-slate-100 flex items-center justify-center mb-3">
            <FolderOpen className="w-5 h-5 text-slate-600" />
          </div>
          <h2 className="text-base font-bold text-slate-900">
            Your DWOP Register is Empty
          </h2>
          <p className="mt-1.5 text-sm text-slate-600 max-w-lg mx-auto">
            Synthesize your first DWOP presentation from well design files, BHA Run Plans, A4 directional plots, and anti-collision/magnetic reports. Every generated deck is automatically saved here.
          </p>
          <div className="mt-6 flex flex-wrap items-center justify-center gap-3">
            <button
              type="button"
              onClick={onCreateNewDwop}
              className="px-4 py-2 text-sm font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors cursor-pointer"
            >
              Create First DWOP
            </button>
            <button
              type="button"
              onClick={onLoadReferenceAndIntake}
              className="px-4 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors cursor-pointer"
            >
              Start with Reference Well Package
            </button>
          </div>
        </div>
      ) : filteredEntries.length === 0 ? (
        <div className="bg-white border border-slate-200 rounded-md p-10 text-center">
          <p className="text-sm font-semibold text-slate-800">
            No DWOP records match your current search or filter
          </p>
          <button
            type="button"
            onClick={() => {
              setSearchQuery('');
              setStatusFilter('all');
            }}
            className="mt-3 text-xs font-semibold text-blue-700 hover:text-blue-900 cursor-pointer"
          >
            Reset Filters
          </button>
        </div>
      ) : (
        <div className="grid grid-cols-1 xl:grid-cols-12 gap-6 items-start">
          {/* Left 8 Columns: Register Table */}
          <div className="xl:col-span-8 bg-white border border-slate-200 rounded-md overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                    <th className="py-3 px-4">Well & Field</th>
                    <th className="py-3 px-3">Operator & Rig</th>
                    <th className="py-3 px-3">Slides / Audit</th>
                    <th className="py-3 px-3">Status</th>
                    <th className="py-3 px-3">Updated</th>
                    <th className="py-3 px-4 text-right">Actions</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-sm">
                  {filteredEntries.map((entry) => {
                    const isSelected = selectedEntry?.id === entry.id;
                    return (
                      <tr
                        key={entry.id}
                        onClick={() => setSelectedId(entry.id)}
                        className={`cursor-pointer transition-colors ${
                          isSelected ? 'bg-blue-50/60' : 'hover:bg-slate-50'
                        }`}
                      >
                        <td className="py-3 px-4">
                          <div className="font-semibold text-slate-900">{entry.wellName}</div>
                          <div className="text-xs text-slate-500 truncate max-w-[200px]">
                            {entry.fieldBlock} · {entry.targetTD}
                          </div>
                        </td>
                        <td className="py-3 px-3">
                          <div className="text-slate-800 text-xs font-medium truncate max-w-[170px]">
                            {entry.operator}
                          </div>
                          <div className="text-xs text-slate-500 truncate max-w-[170px]">
                            {entry.rigName}
                          </div>
                        </td>
                        <td className="py-3 px-3 text-xs tabular-nums">
                          <div className="font-medium text-slate-800">
                            {entry.slideCount} slides
                          </div>
                          <div
                            className={
                              entry.criticalFlagsCount > 0
                                ? 'text-red-700 font-semibold'
                                : 'text-slate-500'
                            }
                          >
                            {entry.criticalFlagsCount} critical · {entry.warningFlagsCount} watch
                          </div>
                        </td>
                        <td
                          className="py-3 px-3"
                          onClick={(e) => e.stopPropagation()}
                        >
                          <select
                            aria-label={`Status for ${entry.wellName}`}
                            value={entry.status}
                            onChange={(e) =>
                              onUpdateEntryStatus(entry.id, e.target.value as DwopStatus)
                            }
                            className={`text-xs font-semibold bg-white border border-slate-200 rounded px-2 py-1 focus:outline-none focus:border-blue-600 ${
                              STATUS_TEXT_CLASS[entry.status]
                            }`}
                          >
                            {(Object.keys(STATUS_LABELS) as DwopStatus[]).map((st) => (
                              <option key={st} value={st}>
                                {STATUS_LABELS[st]}
                              </option>
                            ))}
                          </select>
                        </td>
                        <td className="py-3 px-3 text-xs text-slate-500 font-mono tabular-nums whitespace-nowrap">
                          {formatShortDate(entry.updatedAt)}
                        </td>
                        <td
                          className="py-3 px-4 text-right whitespace-nowrap"
                          onClick={(e) => e.stopPropagation()}
                        >
                          <div className="inline-flex items-center gap-1">
                            <button
                              type="button"
                              onClick={() => onOpenEntryInStudio(entry)}
                              title="Open in Slide Studio"
                              className="px-2.5 py-1 text-xs font-semibold text-blue-700 hover:bg-blue-50 rounded transition-colors cursor-pointer"
                            >
                              Open
                            </button>
                            <button
                              type="button"
                              onClick={() => onExportEntryPptx(entry)}
                              title="Download PowerPoint (.pptx)"
                              className="p-1.5 text-slate-500 hover:text-slate-900 hover:bg-slate-100 rounded transition-colors cursor-pointer"
                            >
                              <Download className="w-3.5 h-3.5" />
                            </button>
                            <button
                              type="button"
                              onClick={() => onDuplicateEntry(entry.id)}
                              title="Duplicate DWOP Revision"
                              className="p-1.5 text-slate-500 hover:text-slate-900 hover:bg-slate-100 rounded transition-colors cursor-pointer"
                            >
                              <Copy className="w-3.5 h-3.5" />
                            </button>
                            {confirmDeleteId === entry.id ? (
                              <button
                                type="button"
                                onClick={() => {
                                  onDeleteEntry(entry.id);
                                  setConfirmDeleteId(null);
                                }}
                                className="px-2 py-1 text-xs font-semibold text-white bg-red-600 hover:bg-red-700 rounded cursor-pointer"
                              >
                                Confirm
                              </button>
                            ) : (
                              <button
                                type="button"
                                onClick={() => setConfirmDeleteId(entry.id)}
                                title="Delete DWOP"
                                className="p-1.5 text-slate-400 hover:text-red-600 hover:bg-red-50 rounded transition-colors cursor-pointer"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            )}
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>

          {/* Right 4 Columns: Selected DWOP Quick Inspector */}
          {selectedEntry && (
            <aside className="xl:col-span-4 bg-white border border-slate-200 rounded-md p-5 space-y-5">
              <div className="flex items-start justify-between gap-3 border-b border-slate-200 pb-4">
                <div className="min-w-0">
                  <div className="text-xs font-medium text-slate-500">
                    {selectedEntry.operator} · {STATUS_LABELS[selectedEntry.status]}
                  </div>
                  <h2 className="mt-1 text-lg font-bold text-slate-900 truncate">
                    {selectedEntry.wellName}
                  </h2>
                  <p className="text-xs text-slate-600 mt-0.5">
                    {selectedEntry.wellType} · {selectedEntry.rigName}
                  </p>
                </div>
                <button
                  type="button"
                  onClick={() => onOpenEntryInStudio(selectedEntry)}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-slate-900 hover:bg-slate-800 rounded transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                >
                  <span>Open Studio</span>
                  <ExternalLink className="w-3.5 h-3.5" />
                </button>
              </div>

              <div className="grid grid-cols-2 gap-3 text-xs">
                <div>
                  <span className="text-slate-500 block">Target TD</span>
                  <span className="font-semibold text-slate-900 font-mono tabular-nums">
                    {selectedEntry.targetTD}
                  </span>
                </div>
                <div>
                  <span className="text-slate-500 block">Field / Block</span>
                  <span className="font-semibold text-slate-900 truncate block">
                    {selectedEntry.fieldBlock}
                  </span>
                </div>
                <div>
                  <span className="text-slate-500 block">Source Documents</span>
                  <span className="font-semibold text-slate-900 tabular-nums">
                    {selectedEntry.sourceDocNames.length} files
                  </span>
                </div>
                <div>
                  <span className="text-slate-500 block">Visual Assets</span>
                  <span className="font-semibold text-slate-900 tabular-nums">
                    {selectedEntry.visualAssets.length} embedded
                  </span>
                </div>
              </div>

              {/* Quick Actions */}
              <div className="flex items-center gap-2 pt-1">
                <button
                  type="button"
                  onClick={() => onExportEntryPptx(selectedEntry)}
                  className="flex-1 inline-flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded transition-colors cursor-pointer"
                >
                  <Download className="w-3.5 h-3.5" />
                  <span>Export PowerPoint</span>
                </button>
                <button
                  type="button"
                  onClick={() => onOpenEntryAudit(selectedEntry)}
                  className="inline-flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-semibold text-slate-700 bg-slate-100 hover:bg-slate-200 rounded transition-colors cursor-pointer"
                >
                  <ShieldAlert className="w-3.5 h-3.5" />
                  <span>Audit ({selectedEntry.criticalFlagsCount + selectedEntry.warningFlagsCount})</span>
                </button>
              </div>

              {/* Slide Jump Index */}
              <div className="border-t border-slate-200 pt-4">
                <div className="text-xs font-semibold text-slate-900 mb-2">
                  Slide Deck Contents (Click to Jump)
                </div>
                <div className="max-h-60 overflow-y-auto divide-y divide-slate-100 border border-slate-200 rounded">
                  {selectedEntry.presentation.slides.map((s, idx) => (
                    <button
                      key={s.id}
                      type="button"
                      onClick={() => onOpenEntryInStudio(selectedEntry, idx)}
                      className="w-full px-3 py-2 text-left hover:bg-slate-50 flex items-center gap-2 transition-colors cursor-pointer"
                    >
                      <span className="text-[11px] font-mono tabular-nums text-slate-400 w-5 shrink-0">
                        {String(idx + 1).padStart(2, '0')}
                      </span>
                      <span className="text-xs font-medium text-slate-800 truncate flex-1">
                        {s.title}
                      </span>
                    </button>
                  ))}
                </div>
              </div>
            </aside>
          )}
        </div>
      )}
    </div>
  );
};
