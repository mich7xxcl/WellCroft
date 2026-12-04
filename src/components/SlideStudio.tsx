import React, { useEffect, useState } from 'react';
import {
  ArrowDown,
  ArrowUp,
  ChevronLeft,
  ChevronRight,
  Edit3,
  Loader2,
  Plus,
  Scissors,
  Sparkles,
  Trash2,
  Undo2,
} from 'lucide-react';
import type {
  CompanyPptxTemplate,
  DeckTheme,
  DocCategory,
  DwopPresentation,
  DwopSlide,
  UploadedEngineeringDoc,
} from '../types/dwop';
import { SlideCanvas } from './SlideCanvas';
import { DocumentSnipperModal } from './DocumentSnipperModal';

interface SlideStudioProps {
  presentation: DwopPresentation | null;
  uploadedDocs: UploadedEngineeringDoc[];
  savedSnips: UploadedEngineeringDoc[];
  theme: DeckTheme;
  footerClassification: string;
  companyTemplate?: CompanyPptxTemplate | null;
  selectedSlideIndex: number;
  canUndo: boolean;
  undoCount: number;
  onUndo: () => void;
  onSelectSlide: (idx: number) => void;
  onUpdateSlide: (idx: number, updated: DwopSlide, options?: { isTextTyping?: boolean }) => void;
  onMoveSlide: (idx: number, direction: 'up' | 'down') => void;
  onDeleteSlide: (idx: number) => void;
  onAddBlankSlide: () => void;
  onSaveSnip: (snipDoc: UploadedEngineeringDoc, targetSlideIdx?: number) => void;
  onUpdateSnip?: (snipId: string, patch: { name?: string; category?: DocCategory }) => void;
  onDeleteSnip: (snipId: string) => void;
  onAttachExistingSnip: (snipDoc: UploadedEngineeringDoc, targetSlideIdx: number) => void;
  onRefineSlideWithAi: (idx: number, instruction: string) => Promise<void>;
  onGoToIntake: () => void;
}

function guessCategoryFromLayout(layout: DwopSlide['layout']): DocCategory {
  if (layout === 'bha_run_plan' || layout === 'bha_params_offsets' || layout === 'bha_hydraulics') {
    return 'bha_bit';
  }
  if (layout === 'directional_a4') return 'a4_plot';
  if (layout === 'anti_collision_mag' || layout === 'acr_clearance') return 'collision_magnetic';
  if (layout === 'casing_schematic') return 'well_design';
  if (layout === 'torque_drag' || layout === 'ppfg_mud_window' || layout === 'fluids_stability') {
    return 'engineering_analysis';
  }
  return 'pre_well_plan';
}

export const SlideStudio: React.FC<SlideStudioProps> = ({
  presentation,
  uploadedDocs,
  savedSnips,
  theme,
  footerClassification,
  companyTemplate,
  selectedSlideIndex,
  canUndo,
  undoCount,
  onUndo,
  onSelectSlide,
  onUpdateSlide,
  onMoveSlide,
  onDeleteSlide,
  onAddBlankSlide,
  onSaveSnip,
  onUpdateSnip,
  onDeleteSnip,
  onAttachExistingSnip,
  onRefineSlideWithAi,
  onGoToIntake,
}) => {
  const [isEditing, setIsEditing] = useState(false);
  const [aiPrompt, setAiPrompt] = useState('');
  const [isRefining, setIsRefining] = useState(false);
  const [refineError, setRefineError] = useState<string | null>(null);
  const [snipModalOpen, setSnipModalOpen] = useState(false);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'z' && !e.shiftKey) {
        const activeTag = document.activeElement?.tagName.toLowerCase();
        const isInputFocused =
          activeTag === 'input' ||
          activeTag === 'textarea' ||
          activeTag === 'select' ||
          (document.activeElement as HTMLElement | null)?.isContentEditable;
        if (!isInputFocused && canUndo) {
          e.preventDefault();
          onUndo();
        }
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [canUndo, onUndo]);

  if (!presentation || presentation.slides.length === 0) {
    return (
      <div className="max-w-xl mx-auto my-20 bg-white border border-slate-200 rounded-md p-8 text-center">
        <h2 className="text-lg font-bold text-slate-900">No DWOP Presentation Generated Yet</h2>
        <p className="mt-2 text-sm text-slate-600">
          Stage your well design files, BHAs, A4 plots, engineering analyses, and anti-collision/magnetic reports in Document Intake to synthesize a structured PowerPoint deck.
        </p>
        <button
          type="button"
          onClick={onGoToIntake}
          className="mt-5 px-4 py-2 text-sm font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors cursor-pointer"
        >
          Go to Document Intake
        </button>
      </div>
    );
  }

  const safeIndex = Math.min(selectedSlideIndex, presentation.slides.length - 1);
  const activeSlide = presentation.slides[safeIndex];
  const imageDocs = uploadedDocs.filter((d) => d.isImage);

  const handleRefineSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!aiPrompt.trim() || isRefining) return;
    setRefineError(null);
    setIsRefining(true);
    try {
      await onRefineSlideWithAi(safeIndex, aiPrompt.trim());
      setAiPrompt('');
    } catch (err) {
      setRefineError((err as Error).message || 'Failed to refine slide.');
    } finally {
      setIsRefining(false);
    }
  };

  return (
    <div className="max-w-[1440px] mx-auto px-6 py-6 grid grid-cols-1 lg:grid-cols-12 gap-6 items-start">
      {/* Left Rail: Slide Outline */}
      <aside className="lg:col-span-3 bg-white border border-slate-200 rounded-md overflow-hidden">
        <div className="px-4 py-3 border-b border-slate-200 flex items-center justify-between bg-slate-50">
          <div>
            <h2 className="text-xs font-bold text-slate-900 uppercase tracking-wide">
              DWOP Slide Outline
            </h2>
            <p className="text-[11px] text-slate-500 mt-0.5 tabular-nums">
              {presentation.slides.length} Slides · {presentation.metadata.wellName}
            </p>
          </div>
          <button
            type="button"
            onClick={onAddBlankSlide}
            title="Add Slide"
            className="p-1.5 text-slate-600 hover:text-slate-900 hover:bg-slate-200/70 rounded transition-colors cursor-pointer"
          >
            <Plus className="w-4 h-4" />
          </button>
        </div>

        <div className="divide-y divide-slate-100 max-h-[calc(100vh-220px)] overflow-y-auto">
          {presentation.slides.map((s, idx) => {
            const isSelected = idx === safeIndex;
            return (
              <div
                key={s.id}
                className={`group px-3.5 py-2.5 flex items-start justify-between gap-2 transition-colors ${
                  isSelected ? 'bg-blue-50/80' : 'hover:bg-slate-50'
                }`}
              >
                <button
                  type="button"
                  onClick={() => onSelectSlide(idx)}
                  className="text-left min-w-0 flex-1 cursor-pointer"
                >
                  <div className="flex items-center gap-2">
                    <span
                      className={`text-xs font-mono tabular-nums font-semibold ${
                        isSelected ? 'text-blue-700' : 'text-slate-400'
                      }`}
                    >
                      {String(idx + 1).padStart(2, '0')}.
                    </span>
                    <span
                      className={`text-xs font-semibold truncate ${
                        isSelected ? 'text-slate-900' : 'text-slate-700'
                      }`}
                    >
                      {s.title}
                    </span>
                  </div>
                  <div className="mt-0.5 pl-6 text-[11px] text-slate-500 truncate">
                    {s.sectionKicker}
                  </div>
                </button>

                <div className="flex items-center gap-0.5 opacity-0 group-hover:opacity-100 transition-opacity shrink-0">
                  <button
                    type="button"
                    disabled={idx === 0}
                    onClick={() => onMoveSlide(idx, 'up')}
                    title="Move Up"
                    className="p-1 text-slate-400 hover:text-slate-700 disabled:opacity-30 cursor-pointer"
                  >
                    <ArrowUp className="w-3.5 h-3.5" />
                  </button>
                  <button
                    type="button"
                    disabled={idx === presentation.slides.length - 1}
                    onClick={() => onMoveSlide(idx, 'down')}
                    title="Move Down"
                    className="p-1 text-slate-400 hover:text-slate-700 disabled:opacity-30 cursor-pointer"
                  >
                    <ArrowDown className="w-3.5 h-3.5" />
                  </button>
                  {presentation.slides.length > 1 && (
                    <button
                      type="button"
                      onClick={() => onDeleteSlide(idx)}
                      title="Delete Slide"
                      className="p-1 text-slate-400 hover:text-red-600 cursor-pointer"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  )}
                </div>
              </div>
            );
          })}
        </div>
      </aside>

      {/* Main Viewport: Slide Toolbar + 16:9 Canvas + AI Refine + Speaker Notes */}
      <div className="lg:col-span-9 space-y-4">
        {/* Studio Toolbar */}
        <div className="bg-white border border-slate-200 rounded-md px-4 py-2.5 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2">
            <button
              type="button"
              disabled={safeIndex === 0}
              onClick={() => onSelectSlide(safeIndex - 1)}
              className="p-1.5 border border-slate-200 rounded text-slate-600 hover:bg-slate-50 disabled:opacity-40 cursor-pointer"
              aria-label="Previous slide"
            >
              <ChevronLeft className="w-4 h-4" />
            </button>
            <span className="text-xs font-mono tabular-nums text-slate-600 px-1">
              Slide {safeIndex + 1} / {presentation.slides.length}
            </span>
            <button
              type="button"
              disabled={safeIndex === presentation.slides.length - 1}
              onClick={() => onSelectSlide(safeIndex + 1)}
              className="p-1.5 border border-slate-200 rounded text-slate-600 hover:bg-slate-50 disabled:opacity-40 cursor-pointer"
              aria-label="Next slide"
            >
              <ChevronRight className="w-4 h-4" />
            </button>
          </div>

          <div className="flex flex-wrap items-center gap-2.5">
            {imageDocs.length > 0 && activeSlide.layout !== 'title' && (
              <select
                aria-label="Attached visual asset"
                value={activeSlide.visualAssetId || ''}
                onChange={(e) =>
                  onUpdateSlide(safeIndex, {
                    ...activeSlide,
                    visualAssetId: e.target.value || undefined,
                  })
                }
                className="text-xs border border-slate-200 rounded px-2.5 py-1.5 text-slate-700 bg-white focus:outline-none focus:border-blue-600 max-w-[210px] truncate"
              >
                <option value="">No Embedded Image</option>
                {imageDocs.map((img) => (
                  <option key={img.id} value={img.id}>
                    {img.isSnip ? 'Snip: ' : 'Embed: '}
                    {img.name}
                  </option>
                ))}
              </select>
            )}

            {activeSlide.layout !== 'title' && activeSlide.layout !== 'closing' && (
              <button
                type="button"
                onClick={() => setSnipModalOpen(true)}
                title="Capture one or more BHAs, A4 Plots, or Engineering Charts and embed onto slides"
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md border border-blue-200 bg-blue-50 text-blue-800 hover:bg-blue-100 transition-colors cursor-pointer whitespace-nowrap"
              >
                <Scissors className="w-3.5 h-3.5" />
                <span>Snip onto Slides</span>
              </button>
            )}

            <button
              type="button"
              disabled={!canUndo}
              onClick={onUndo}
              title={canUndo ? 'Undo last presentation change (Ctrl+Z)' : 'Nothing to undo'}
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md border transition-colors whitespace-nowrap ${
                canUndo
                  ? 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50 cursor-pointer'
                  : 'bg-slate-50 text-slate-400 border-slate-200 cursor-not-allowed'
              }`}
            >
              <Undo2 className="w-3.5 h-3.5" />
              <span>Undo{undoCount > 0 ? ` (${undoCount})` : ''}</span>
            </button>

            <button
              type="button"
              onClick={() => setIsEditing((prev) => !prev)}
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md border transition-colors cursor-pointer whitespace-nowrap ${
                isEditing
                  ? 'bg-slate-900 text-white border-slate-900'
                  : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
              }`}
            >
              <Edit3 className="w-3.5 h-3.5" />
              <span>{isEditing ? 'Close Editor' : 'Edit Slide Content'}</span>
            </button>
          </div>
        </div>

        {/* AI Engineer Refinement Bar */}
        <form
          onSubmit={handleRefineSubmit}
          className="bg-white border border-slate-200 rounded-md p-2.5 flex items-center gap-2.5"
        >
          <Sparkles className="w-4 h-4 text-blue-700 shrink-0 ml-1" />
          <input
            type="text"
            value={aiPrompt}
            onChange={(e) => setAiPrompt(e.target.value)}
            placeholder="Ask Senior Drilling Engineer AI to refine this slide (e.g., 'Add a kick tolerance check at 9-5/8 shoe and tighten ECD wording')..."
            className="flex-1 text-sm text-slate-900 placeholder:text-slate-400 bg-transparent focus:outline-none"
          />
          <button
            type="submit"
            disabled={!aiPrompt.trim() || isRefining}
            className={`inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold rounded transition-colors whitespace-nowrap shrink-0 ${
              aiPrompt.trim() && !isRefining
                ? 'bg-blue-700 text-white hover:bg-blue-800 cursor-pointer'
                : 'bg-slate-100 text-slate-400 cursor-not-allowed'
            }`}
          >
            {isRefining ? (
              <>
                <Loader2 className="w-3.5 h-3.5 animate-spin" />
                <span>Refining...</span>
              </>
            ) : (
              <span>Refine Slide</span>
            )}
          </button>
        </form>

        {refineError && (
          <div className="p-3 bg-red-50 border border-red-200 rounded text-xs text-red-700">
            {refineError}
          </div>
        )}

        {/* Inline Slide Editor */}
        {isEditing && (
          <div className="bg-white border border-slate-200 rounded-md p-4 space-y-4">
            <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Section Kicker
                </label>
                <input
                  type="text"
                  value={activeSlide.sectionKicker}
                  onChange={(e) =>
                    onUpdateSlide(
                      safeIndex,
                      { ...activeSlide, sectionKicker: e.target.value },
                      { isTextTyping: true }
                    )
                  }
                  className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded focus:outline-none focus:border-blue-700"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Slide Title
                </label>
                <input
                  type="text"
                  value={activeSlide.title}
                  onChange={(e) =>
                    onUpdateSlide(
                      safeIndex,
                      { ...activeSlide, title: e.target.value },
                      { isTextTyping: true }
                    )
                  }
                  className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded focus:outline-none focus:border-blue-700"
                />
              </div>
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Key Operational Takeaway
              </label>
              <input
                type="text"
                value={activeSlide.keyTakeaway}
                onChange={(e) =>
                  onUpdateSlide(
                    safeIndex,
                    { ...activeSlide, keyTakeaway: e.target.value },
                    { isTextTyping: true }
                  )
                }
                className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded focus:outline-none focus:border-blue-700"
              />
            </div>

            {activeSlide.bulletGroups.length > 0 && (
              <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                {activeSlide.bulletGroups.map((grp, gIdx) => (
                  <div key={gIdx} className="space-y-2 border border-slate-200 rounded p-3">
                    <input
                      type="text"
                      value={grp.heading}
                      onChange={(e) => {
                        const nextGroups = activeSlide.bulletGroups.map((item, idx) =>
                          idx === gIdx ? { ...item, heading: e.target.value } : item
                        );
                        onUpdateSlide(
                          safeIndex,
                          { ...activeSlide, bulletGroups: nextGroups },
                          { isTextTyping: true }
                        );
                      }}
                      className="w-full text-xs font-bold text-slate-900 border-b border-slate-200 pb-1 focus:outline-none"
                    />
                    <textarea
                      rows={4}
                      value={grp.points.join('\n')}
                      onChange={(e) => {
                        const pts = e.target.value.split('\n');
                        const nextGroups = activeSlide.bulletGroups.map((item, idx) =>
                          idx === gIdx ? { ...item, points: pts } : item
                        );
                        onUpdateSlide(
                          safeIndex,
                          { ...activeSlide, bulletGroups: nextGroups },
                          { isTextTyping: true }
                        );
                      }}
                      className="w-full text-xs text-slate-700 border border-slate-200 rounded p-2 focus:outline-none focus:border-blue-700"
                    />
                  </div>
                ))}
              </div>
            )}

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                DWOP Facilitator Speaker Notes
              </label>
              <textarea
                rows={3}
                value={activeSlide.speakerNotes}
                onChange={(e) =>
                  onUpdateSlide(
                    safeIndex,
                    { ...activeSlide, speakerNotes: e.target.value },
                    { isTextTyping: true }
                  )
                }
                className="w-full px-3 py-2 text-xs text-slate-700 border border-slate-300 rounded focus:outline-none focus:border-blue-700"
              />
            </div>
          </div>
        )}

        {/* 16:9 PowerPoint Slide Canvas */}
        <SlideCanvas
          slide={activeSlide}
          presentation={presentation}
          uploadedDocs={uploadedDocs}
          theme={theme}
          footerClassification={footerClassification}
          companyTemplate={companyTemplate}
        />

        {/* Facilitator Speaker Notes Panel */}
        <div className="bg-white border border-slate-200 rounded-md p-4">
          <div className="text-xs font-bold text-slate-900 uppercase tracking-wide">
            DWOP Facilitator Speaker Notes (Embedded in PowerPoint Notes)
          </div>
          <p className="mt-1.5 text-sm text-slate-700 leading-relaxed whitespace-pre-line">
            {activeSlide.speakerNotes || 'No facilitator notes recorded for this slide.'}
          </p>
        </div>
      </div>

      <DocumentSnipperModal
        isOpen={snipModalOpen}
        documents={uploadedDocs}
        savedSnips={savedSnips}
        initialCategory={guessCategoryFromLayout(activeSlide.layout)}
        mode="studio"
        slides={presentation.slides}
        activeSlideIndex={safeIndex}
        onClose={() => setSnipModalOpen(false)}
        onSaveSnip={onSaveSnip}
        onUpdateSnip={onUpdateSnip}
        onDeleteSnip={onDeleteSnip}
        onAttachExistingSnip={onAttachExistingSnip}
      />
    </div>
  );
};
