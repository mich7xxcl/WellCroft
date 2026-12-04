/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import { useEffect, useRef, useState } from 'react';
import { TopBar, type WorkspaceTab } from './components/TopBar';
import { DwopRegisterHome } from './components/DwopRegisterHome';
import { DocumentIntake } from './components/DocumentIntake';
import { SlideStudio } from './components/SlideStudio';
import { EngineeringAuditView } from './components/EngineeringAuditView';
import { DeckSettingsView } from './components/DeckSettingsView';
import { buildReferenceWellPackage } from './data/sampleWellPackage';
import { exportDwopToPptx } from './utils/pptxExporter';
import {
  CURRENT_TEMPLATE_PARSER_VERSION,
  parseCompanyPptxTemplate,
  reparseCompanyPptxTemplate,
} from './utils/pptxTemplateParser';
import type {
  DocCategory,
  DwopPresentation,
  DwopProjectSettings,
  DwopRegisterEntry,
  DwopSlide,
  DwopStatus,
  EngineeringAuditFlag,
  RegisterVisualAsset,
  UploadedEngineeringDoc,
} from './types/dwop';

const INITIAL_SETTINGS: DwopProjectSettings = {
  wellName: '',
  fieldBlock: '',
  operator: '',
  rigName: '',
  wellType: '',
  unitSystem: 'api_field',
  audience: 'baker_hughes_dwop',
  theme: 'executive_navy',
  footerClassification: 'Pre-Spud Technical DWOP',
  wellPlanSummary: '',
  additionalEngineerNotes: '',
  companyTemplate: null,
};

function clonePresentation(pres: DwopPresentation): DwopPresentation {
  return JSON.parse(JSON.stringify(pres)) as DwopPresentation;
}

function docsToVisualAssets(docs: UploadedEngineeringDoc[]): RegisterVisualAsset[] {
  return docs
    .filter((d) => d.isImage && (d.previewUrl || d.base64Data))
    .map((d) => ({
      id: d.id,
      name: d.name,
      category: d.category,
      mimeType: d.mimeType,
      previewUrl: d.previewUrl || d.base64Data,
      isSnip: d.isSnip,
      sourceDocName: d.sourceDocName,
      sourcePage: d.sourcePage,
    }));
}

function visualAssetsToDocs(assets: RegisterVisualAsset[]): UploadedEngineeringDoc[] {
  return assets.map((a) => ({
    id: a.id,
    name: a.name,
    category: a.category,
    mimeType: a.mimeType,
    size: 0,
    isImage: true,
    isPdf: false,
    previewUrl: a.previewUrl,
    base64Data: a.previewUrl,
    isSnip: a.isSnip,
    sourceDocName: a.sourceDocName,
    sourcePage: a.sourcePage,
  }));
}

export default function App() {
  const [activeTab, setActiveTab] = useState<WorkspaceTab>('register');
  const [registerEntries, setRegisterEntries] = useState<DwopRegisterEntry[]>([]);
  const [isLoadingRegister, setIsLoadingRegister] = useState(true);
  const [activeRegisterId, setActiveRegisterId] = useState<string | null>(null);

  const [documents, setDocuments] = useState<UploadedEngineeringDoc[]>([]);
  const [savedSnips, setSavedSnips] = useState<UploadedEngineeringDoc[]>([]);
  const [settings, setSettings] = useState<DwopProjectSettings>(INITIAL_SETTINGS);
  const [presentation, setPresentation] = useState<DwopPresentation | null>(null);
  const [undoStack, setUndoStack] = useState<DwopPresentation[]>([]);
  const [selectedSlideIndex, setSelectedSlideIndex] = useState(0);

  const lastTypingSnapshotRef = useRef<number>(0);

  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [analysisStage, setAnalysisStage] = useState('');
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [isExporting, setIsExporting] = useState(false);
  const [noticeMessage, setNoticeMessage] = useState<string | null>(null);

  const pushUndoSnapshot = (pres: DwopPresentation | null, isTextTyping = false) => {
    if (!pres) return;
    if (isTextTyping) {
      const now = Date.now();
      if (now - lastTypingSnapshotRef.current < 900) {
        return;
      }
      lastTypingSnapshotRef.current = now;
    } else {
      lastTypingSnapshotRef.current = 0;
    }
    setUndoStack((prev) => [...prev.slice(-34), clonePresentation(pres)]);
  };

  useEffect(() => {
    let cancelled = false;
    async function loadInitialWorkspace() {
      setIsLoadingRegister(true);
      try {
        const [dwopsRes, tplRes, snipsRes] = await Promise.all([
          fetch('/api/dwops'),
          fetch('/api/template'),
          fetch('/api/snips'),
        ]);
        if (!dwopsRes.ok) {
          throw new Error('Failed to load DWOP register.');
        }
        const dwopsData = (await dwopsRes.json()) as { entries?: DwopRegisterEntry[] };
        const tplData = tplRes.ok
          ? ((await tplRes.json()) as { template?: DwopProjectSettings['companyTemplate'] })
          : { template: null };
        const snipsData = snipsRes.ok
          ? ((await snipsRes.json()) as { snips?: UploadedEngineeringDoc[] })
          : { snips: [] };

        if (!cancelled) {
          if (Array.isArray(dwopsData.entries)) {
            setRegisterEntries(dwopsData.entries);
          }
          if (Array.isArray(snipsData.snips) && snipsData.snips.length > 0) {
            setSavedSnips(snipsData.snips);
            setDocuments((prev) => {
              const seen = new Set(prev.map((d) => d.id));
              const extra = snipsData.snips!.filter((s) => !seen.has(s.id));
              return [...prev, ...extra];
            });
          }
          if (tplData.template) {
            let loadedTpl = tplData.template;
            if (
              loadedTpl.rawTemplateBase64 &&
              (loadedTpl.parserVersion ?? 0) < CURRENT_TEMPLATE_PARSER_VERSION
            ) {
              try {
                const upgraded = await reparseCompanyPptxTemplate(loadedTpl);
                if (upgraded) {
                  loadedTpl = upgraded;
                  void persistCompanyTemplate(upgraded);
                }
              } catch {
                // Keep loadedTpl if silent re-parse fails
              }
            }
            if (!cancelled) {
              setSettings((prev) => ({
                ...prev,
                companyTemplate: loadedTpl,
                theme: 'company_template',
              }));
            }
          }
        }
      } catch (err) {
        if (!cancelled) {
          setErrorMessage((err as Error).message || 'Could not load DWOP register.');
        }
      } finally {
        if (!cancelled) {
          setIsLoadingRegister(false);
        }
      }
    }
    void loadInitialWorkspace();
    return () => {
      cancelled = true;
    };
  }, []);

  const persistRegisterPatch = async (
    id: string,
    patch: Partial<DwopRegisterEntry>
  ) => {
    try {
      const res = await fetch(`/api/dwops/${encodeURIComponent(id)}`, {
        method: 'PATCH',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(patch),
      });
      if (!res.ok) return;
      const data = (await res.json()) as { entry?: DwopRegisterEntry };
      if (data.entry) {
        setRegisterEntries((prev) =>
          prev.map((e) => (e.id === data.entry!.id ? data.entry! : e))
        );
      }
    } catch {
      // Non-fatal background sync failure; local editor state remains intact
    }
  };

  const persistCompanyTemplate = async (
    template: DwopProjectSettings['companyTemplate']
  ) => {
    try {
      if (template) {
        await fetch('/api/template', {
          method: 'PUT',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ template }),
        });
      } else {
        await fetch('/api/template', { method: 'DELETE' });
      }
    } catch {
      // Non-fatal persistence fallback
    }
  };

  const persistSnipToServer = async (snip: UploadedEngineeringDoc) => {
    try {
      await fetch('/api/snips', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ snip }),
      });
    } catch {
      // Non-fatal persistence fallback
    }
  };

  const deleteSnipFromServer = async (id: string) => {
    try {
      await fetch(`/api/snips/${encodeURIComponent(id)}`, { method: 'DELETE' });
    } catch {
      // Non-fatal persistence fallback
    }
  };

  const handleAddDocuments = (newDocs: UploadedEngineeringDoc[]) => {
    setDocuments((prev) => {
      const seen = new Set(prev.map((d) => d.id));
      return [...prev, ...newDocs.filter((d) => !seen.has(d.id))];
    });
    const newSnips = newDocs.filter((d) => d.isSnip);
    if (newSnips.length > 0) {
      setSavedSnips((prev) => {
        const seen = new Set(newSnips.map((s) => s.id));
        return [...newSnips, ...prev.filter((s) => !seen.has(s.id))];
      });
      newSnips.forEach((s) => {
        void persistSnipToServer(s);
      });
    }
    setErrorMessage(null);
  };

  const handleRemoveDocument = (id: string) => {
    const target = documents.find((d) => d.id === id);
    setDocuments((prev) => prev.filter((d) => d.id !== id));
    if (target?.isSnip && !activeRegisterId) {
      setSavedSnips((prev) => prev.filter((s) => s.id !== id));
      void deleteSnipFromServer(id);
    }
  };

  const handleUpdateDocumentCategory = (id: string, category: DocCategory) => {
    setDocuments((prev) =>
      prev.map((d) => (d.id === id ? { ...d, category } : d))
    );
    const target = documents.find((d) => d.id === id) || savedSnips.find((s) => s.id === id);
    if (target?.isSnip) {
      setSavedSnips((prev) =>
        prev.map((s) => (s.id === id ? { ...s, category } : s))
      );
      void fetch(`/api/snips/${encodeURIComponent(id)}`, {
        method: 'PATCH',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ category }),
      }).catch(() => {});
    }
  };

  const handleUpdateSettings = (partial: Partial<DwopProjectSettings>) => {
    setSettings((prev) => ({ ...prev, ...partial }));
    if (partial.companyTemplate !== undefined) {
      void persistCompanyTemplate(partial.companyTemplate);
    }
    if (
      activeRegisterId &&
      (partial.theme !== undefined || partial.footerClassification !== undefined)
    ) {
      const patch: Partial<DwopRegisterEntry> = {};
      if (partial.theme !== undefined) patch.theme = partial.theme;
      if (partial.footerClassification !== undefined) {
        patch.footerClassification = partial.footerClassification;
      }
      void persistRegisterPatch(activeRegisterId, patch);
    }
  };

  const handleUploadCompanyTemplate = async (file: File) => {
    setErrorMessage(null);
    try {
      const parsed = await parseCompanyPptxTemplate(file);
      setSettings((prev) => ({
        ...prev,
        companyTemplate: parsed,
        theme: 'company_template',
      }));
      void persistCompanyTemplate(parsed);
      if (activeRegisterId) {
        void persistRegisterPatch(activeRegisterId, { theme: 'company_template' });
      }
      setNoticeMessage(
        `Applied Master Template "${parsed.fileName}" (${parsed.fonts.heading}, ${parsed.slideWidthIn}×${parsed.slideHeightIn} in) across all slides.`
      );
    } catch (err) {
      const msg = (err as Error).message || 'Could not parse PowerPoint template.';
      setErrorMessage(msg);
      throw err;
    }
  };

  const handleClearCompanyTemplate = () => {
    setSettings((prev) => ({
      ...prev,
      companyTemplate: null,
      theme: prev.theme === 'company_template' ? 'executive_navy' : prev.theme,
    }));
    void persistCompanyTemplate(null);
    if (activeRegisterId) {
      void persistRegisterPatch(activeRegisterId, { theme: 'executive_navy' });
    }
    setNoticeMessage('Removed Master Template; reverted to Executive Navy theme.');
  };

  const handleLoadReferencePackage = () => {
    const sampleDocs = buildReferenceWellPackage();
    setDocuments(sampleDocs);
    setSettings((prev) => ({
      ...prev,
      wellName: '16/28-B-07Z',
      fieldBlock: 'Fulmar Terrace (Block 16/28)',
      operator: 'Caledonia North Sea Energy',
      rigName: 'Noble Intrepid Jack-Up',
      wellType: '3D S-Curve Development Producer',
      wellPlanSummary:
        'KOP 2,650 ft MD (3.5°/100ft build to 52.4° inc @ 124.5° Az); 13-3/8" Shoe @ 5,200 ft MD; 9-5/8" Shoe @ 11,150 ft MD; Drop 2.2°/100ft into Fulmar target TD 15,840 ft MD / 11,420 ft TVD.',
    }));
    setErrorMessage(null);
    setNoticeMessage('Reference well package staged (6 documents including A4 directional plot).');
  };

  const handleCreateNewDwop = () => {
    setActiveRegisterId(null);
    setPresentation(null);
    setUndoStack([]);
    setDocuments([]);
    setSelectedSlideIndex(0);
    setSettings((prev) => ({
      ...INITIAL_SETTINGS,
      companyTemplate: prev.companyTemplate || null,
      theme: prev.companyTemplate ? 'company_template' : 'executive_navy',
    }));
    setErrorMessage(null);
    setNoticeMessage(null);
    setActiveTab('intake');
  };

  const handleLoadReferenceAndIntake = () => {
    setActiveRegisterId(null);
    setPresentation(null);
    setUndoStack([]);
    setSelectedSlideIndex(0);
    handleLoadReferencePackage();
    setActiveTab('intake');
  };

  const hydrateEntryToWorkspace = (entry: DwopRegisterEntry, slideIdx = 0) => {
    setActiveRegisterId(entry.id);
    setPresentation(entry.presentation);
    setUndoStack([]);
    setSelectedSlideIndex(
      Math.max(0, Math.min(slideIdx, Math.max(0, entry.presentation.slides.length - 1)))
    );
    const entryDocs = visualAssetsToDocs(entry.visualAssets || []);
    const seenIds = new Set(entryDocs.map((d) => d.id));
    const extraSaved = savedSnips.filter((s) => !seenIds.has(s.id));
    setDocuments([...entryDocs, ...extraSaved]);
    setSettings((prev) => ({
      ...prev,
      wellName: entry.wellName,
      fieldBlock: entry.fieldBlock,
      operator: entry.operator,
      rigName: entry.rigName,
      wellType: entry.wellType,
      unitSystem: entry.unitSystem,
      audience: entry.audience,
      theme:
        prev.companyTemplate && prev.theme === 'company_template'
          ? 'company_template'
          : entry.theme === 'company_template' && !prev.companyTemplate
            ? 'executive_navy'
            : entry.theme,
      footerClassification: entry.footerClassification,
    }));
    setErrorMessage(null);
  };

  const handleOpenEntryInStudio = (entry: DwopRegisterEntry, slideIdx = 0) => {
    hydrateEntryToWorkspace(entry, slideIdx);
    setActiveTab('studio');
  };

  const handleOpenEntryAudit = (entry: DwopRegisterEntry) => {
    hydrateEntryToWorkspace(entry, 0);
    setActiveTab('audit');
  };

  const handleExportEntryPptx = async (entry: DwopRegisterEntry) => {
    if (isExporting) return;
    setIsExporting(true);
    setErrorMessage(null);
    try {
      const docs = visualAssetsToDocs(entry.visualAssets || []);
      const resolvedTheme =
        settings.companyTemplate && settings.theme === 'company_template'
          ? 'company_template'
          : entry.theme === 'company_template' && !settings.companyTemplate
            ? 'executive_navy'
            : entry.theme;
      await exportDwopToPptx(
        entry.presentation,
        docs,
        resolvedTheme,
        entry.footerClassification,
        settings.companyTemplate
      );
      setNoticeMessage(`PowerPoint (.pptx) exported for ${entry.wellName}.`);
    } catch (err) {
      setErrorMessage((err as Error).message || 'Failed to build PowerPoint file.');
    } finally {
      setIsExporting(false);
    }
  };

  const handleUpdateEntryStatus = async (id: string, status: DwopStatus) => {
    setRegisterEntries((prev) =>
      prev.map((e) => (e.id === id ? { ...e, status } : e))
    );
    await persistRegisterPatch(id, { status });
  };

  const handleDuplicateEntry = async (id: string) => {
    try {
      const res = await fetch(`/api/dwops/${encodeURIComponent(id)}/duplicate`, {
        method: 'POST',
      });
      const data = (await res.json()) as { entry?: DwopRegisterEntry; error?: string };
      if (!res.ok || !data.entry) {
        throw new Error(data.error || 'Failed to duplicate DWOP.');
      }
      setRegisterEntries((prev) => [data.entry!, ...prev]);
      setNoticeMessage(`Created revision "${data.entry.wellName}" in DWOP Register.`);
    } catch (err) {
      setErrorMessage((err as Error).message || 'Failed to duplicate DWOP.');
    }
  };

  const handleDeleteEntry = async (id: string) => {
    try {
      const res = await fetch(`/api/dwops/${encodeURIComponent(id)}`, {
        method: 'DELETE',
      });
      if (!res.ok) {
        throw new Error('Failed to delete DWOP record.');
      }
      setRegisterEntries((prev) => prev.filter((e) => e.id !== id));
      if (activeRegisterId === id) {
        setActiveRegisterId(null);
        setPresentation(null);
      }
      setNoticeMessage('Removed DWOP presentation from the register.');
    } catch (err) {
      setErrorMessage((err as Error).message || 'Failed to delete DWOP record.');
    }
  };

  const handleGenerateDwop = async () => {
    const hasWellPlan = Boolean((settings.wellPlanSummary || '').trim());
    if ((documents.length === 0 && !hasWellPlan) || isAnalyzing) return;
    setIsAnalyzing(true);
    setErrorMessage(null);
    setNoticeMessage(null);

    const stages = [
      'Parsing well plan, BHAs, and A4 trajectory...',
      'Extracting Torque & Drag, Hydraulics, PPFG & Anti-Collision...',
      'Drafting DWOP slide deck & facilitator notes...',
    ];
    let stageIdx = 0;
    setAnalysisStage(stages[0]);
    const timer = window.setInterval(() => {
      stageIdx = (stageIdx + 1) % stages.length;
      setAnalysisStage(stages[stageIdx]);
    }, 3500);

    try {
      const { companyTemplate: _omitTpl, ...promptSettings } = settings;
      const response = await fetch('/api/dwop/analyze', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ settings: promptSettings, documents }),
      });

      const payload = (await response.json()) as {
        presentation?: DwopPresentation;
        error?: string;
      };

      if (!response.ok || !payload.presentation) {
        throw new Error(payload.error || 'Failed to synthesize DWOP presentation.');
      }

      const generated = payload.presentation;
      setPresentation(generated);
      setUndoStack([]);
      setSelectedSlideIndex(0);
      setActiveTab('studio');

      const visualAssets = docsToVisualAssets(documents);

      try {
        const saveRes = await fetch('/api/dwops', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            status: 'draft',
            wellName: settings.wellName || generated.metadata.wellName,
            operator: settings.operator || generated.metadata.operator,
            fieldBlock: settings.fieldBlock || generated.metadata.fieldBlock,
            rigName: settings.rigName || generated.metadata.rigName,
            wellType: settings.wellType || generated.metadata.wellType,
            targetTD: generated.metadata.targetTD,
            audience: settings.audience,
            unitSystem: settings.unitSystem,
            theme: settings.theme,
            footerClassification: settings.footerClassification,
            sourceDocNames: documents.map((d) => d.name),
            presentation: generated,
            visualAssets,
          }),
        });
        if (saveRes.ok) {
          const savePayload = (await saveRes.json()) as { entry?: DwopRegisterEntry };
          if (savePayload.entry) {
            setRegisterEntries((prev) => [savePayload.entry!, ...prev]);
            setActiveRegisterId(savePayload.entry.id);
          }
        }
      } catch {
        // Synthesis succeeded even if register auto-save failed
      }

      setNoticeMessage(
        `Synthesized ${generated.slides.length}-slide DWOP deck for ${generated.metadata.wellName} and saved to DWOP Register.`
      );
    } catch (err) {
      setErrorMessage((err as Error).message || 'Unexpected error during DWOP synthesis.');
    } finally {
      window.clearInterval(timer);
      setIsAnalyzing(false);
      setAnalysisStage('');
    }
  };

  const handleUndo = () => {
    if (undoStack.length === 0) return;
    const previous = undoStack[undoStack.length - 1];
    setUndoStack((prev) => prev.slice(0, -1));
    lastTypingSnapshotRef.current = 0;
    setPresentation(previous);
    setSelectedSlideIndex((idx) =>
      Math.max(0, Math.min(idx, Math.max(0, previous.slides.length - 1)))
    );
    if (activeRegisterId) {
      void persistRegisterPatch(activeRegisterId, { presentation: previous });
    }
    setNoticeMessage('Undid last presentation change.');
  };

  const handleUpdateSlide = (
    idx: number,
    updated: DwopSlide,
    options?: { isTextTyping?: boolean }
  ) => {
    if (!presentation) return;
    pushUndoSnapshot(presentation, Boolean(options?.isTextTyping));
    const nextSlides = presentation.slides.map((s, i) =>
      i === idx ? { ...updated, slideNumber: i + 1 } : s
    );
    const nextPres = { ...presentation, slides: nextSlides };
    setPresentation(nextPres);
    if (activeRegisterId) {
      void persistRegisterPatch(activeRegisterId, { presentation: nextPres });
    }
  };

  const handleMoveSlide = (idx: number, direction: 'up' | 'down') => {
    if (!presentation) return;
    const targetIdx = direction === 'up' ? idx - 1 : idx + 1;
    if (targetIdx < 0 || targetIdx >= presentation.slides.length) return;
    pushUndoSnapshot(presentation);
    const copy = [...presentation.slides];
    const [item] = copy.splice(idx, 1);
    copy.splice(targetIdx, 0, item);
    const renumbered = copy.map((s, i) => ({ ...s, slideNumber: i + 1 }));
    setSelectedSlideIndex(targetIdx);
    const nextPres = { ...presentation, slides: renumbered };
    setPresentation(nextPres);
    if (activeRegisterId) {
      void persistRegisterPatch(activeRegisterId, { presentation: nextPres });
    }
  };

  const handleDeleteSlide = (idx: number) => {
    if (!presentation || presentation.slides.length <= 1) return;
    pushUndoSnapshot(presentation);
    const filtered = presentation.slides
      .filter((_, i) => i !== idx)
      .map((s, i) => ({ ...s, slideNumber: i + 1 }));
    setSelectedSlideIndex(Math.min(idx, filtered.length - 1));
    const nextPres = { ...presentation, slides: filtered };
    setPresentation(nextPres);
    if (activeRegisterId) {
      void persistRegisterPatch(activeRegisterId, { presentation: nextPres });
    }
  };

  const handleAddBlankSlide = () => {
    if (!presentation) return;
    pushUndoSnapshot(presentation);
    const nextNum = presentation.slides.length + 1;
    const newSlide: DwopSlide = {
      id: `slide-custom-${Date.now()}`,
      slideNumber: nextNum,
      sectionKicker: `${String(nextNum).padStart(2, '0')} · Additional Topic`,
      title: 'Supplemental Operational Contingency',
      layout: 'section_operations',
      keyTakeaway: 'Define section-specific operational procedures and escalation triggers.',
      bulletGroups: [
        {
          heading: 'Operational Procedure',
          points: [
            'Confirm pre-job safety briefing and rig floor JSA prior to BHA pick-up.',
            'Monitor hookload trend and torque baseline every stand.',
          ],
        },
        {
          heading: 'Contingency Triggers',
          points: [
            'Escalate to Drilling Superintendent if overpull exceeds 35 klbf above modeled pickup.',
          ],
        },
      ],
      metrics: [],
      speakerNotes: 'Review operational contingencies with rig crew and service leads.',
    };
    const updated = [...presentation.slides, newSlide];
    setSelectedSlideIndex(updated.length - 1);
    const nextPres = { ...presentation, slides: updated };
    setPresentation(nextPres);
    if (activeRegisterId) {
      void persistRegisterPatch(activeRegisterId, { presentation: nextPres });
    }
  };

  const handleSaveSnip = (snipDoc: UploadedEngineeringDoc, targetSlideIdx?: number) => {
    const nextDocs = documents.some((d) => d.id === snipDoc.id)
      ? documents.map((d) => (d.id === snipDoc.id ? snipDoc : d))
      : [...documents, snipDoc];
    setDocuments(nextDocs);
    setSavedSnips((prev) => [snipDoc, ...prev.filter((s) => s.id !== snipDoc.id)]);
    void persistSnipToServer(snipDoc);

    if (typeof targetSlideIdx === 'number' && presentation && presentation.slides[targetSlideIdx]) {
      pushUndoSnapshot(presentation);
      const caption = snipDoc.name.replace(/\.png$/i, '').replace(/_/g, ' ');
      const nextSlides = presentation.slides.map((s, i) =>
        i === targetSlideIdx
          ? {
              ...s,
              visualAssetId: snipDoc.id,
              visualCaption: caption,
            }
          : s
      );
      const nextPres = { ...presentation, slides: nextSlides };
      setPresentation(nextPres);
      if (activeRegisterId) {
        void persistRegisterPatch(activeRegisterId, {
          presentation: nextPres,
          visualAssets: docsToVisualAssets(nextDocs),
        });
      }
      setNoticeMessage(
        `Saved snip "${snipDoc.name}" and embedded on Slide ${targetSlideIdx + 1}.`
      );
      return;
    }

    if (activeRegisterId) {
      void persistRegisterPatch(activeRegisterId, {
        visualAssets: docsToVisualAssets(nextDocs),
      });
    }
    setNoticeMessage(`Saved snip "${snipDoc.name}" to Snip Library.`);
  };

  const handleAttachExistingSnip = (snipDoc: UploadedEngineeringDoc, targetSlideIdx: number) => {
    if (!presentation || !presentation.slides[targetSlideIdx]) return;
    const nextDocs = documents.some((d) => d.id === snipDoc.id)
      ? documents
      : [...documents, snipDoc];
    setDocuments(nextDocs);

    pushUndoSnapshot(presentation);
    const caption = snipDoc.name.replace(/\.png$/i, '').replace(/_/g, ' ');
    const nextSlides = presentation.slides.map((s, i) =>
      i === targetSlideIdx
        ? {
            ...s,
            visualAssetId: snipDoc.id,
            visualCaption: caption,
          }
        : s
    );
    const nextPres = { ...presentation, slides: nextSlides };
    setPresentation(nextPres);
    if (activeRegisterId) {
      void persistRegisterPatch(activeRegisterId, {
        presentation: nextPres,
        visualAssets: docsToVisualAssets(nextDocs),
      });
    }
    setNoticeMessage(`Embedded "${snipDoc.name}" on Slide ${targetSlideIdx + 1}.`);
  };

  const handleUpdateSnip = (
    snipId: string,
    patch: { name?: string; category?: DocCategory }
  ) => {
    const cleanName = patch.name?.trim();
    const updater = (doc: UploadedEngineeringDoc): UploadedEngineeringDoc => {
      if (doc.id !== snipId) return doc;
      const nextName = cleanName
        ? cleanName.toLowerCase().endsWith('.png')
          ? cleanName
          : `${cleanName}.png`
        : doc.name;
      return {
        ...doc,
        name: nextName,
        category: patch.category || doc.category,
      };
    };

    const nextDocs = documents.map(updater);
    setDocuments(nextDocs);
    setSavedSnips((prev) => prev.map(updater));

    const bodyPatch: { name?: string; category?: DocCategory } = {};
    if (cleanName) {
      bodyPatch.name = cleanName.toLowerCase().endsWith('.png')
        ? cleanName
        : `${cleanName}.png`;
    }
    if (patch.category) {
      bodyPatch.category = patch.category;
    }

    void fetch(`/api/snips/${encodeURIComponent(snipId)}`, {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(bodyPatch),
    }).catch(() => {});

    if (activeRegisterId) {
      void persistRegisterPatch(activeRegisterId, {
        visualAssets: docsToVisualAssets(nextDocs),
      });
    }
  };

  const handleDeleteSnip = (snipId: string) => {
    const nextDocs = documents.filter((d) => d.id !== snipId);
    setDocuments(nextDocs);
    setSavedSnips((prev) => prev.filter((s) => s.id !== snipId));
    void deleteSnipFromServer(snipId);

    if (presentation) {
      const affected = presentation.slides.some((s) => s.visualAssetId === snipId);
      if (affected) {
        pushUndoSnapshot(presentation);
        const nextSlides = presentation.slides.map((s) =>
          s.visualAssetId === snipId
            ? { ...s, visualAssetId: undefined, visualCaption: undefined }
            : s
        );
        const nextPres = { ...presentation, slides: nextSlides };
        setPresentation(nextPres);
        if (activeRegisterId) {
          void persistRegisterPatch(activeRegisterId, {
            presentation: nextPres,
            visualAssets: docsToVisualAssets(nextDocs),
          });
        }
      } else if (activeRegisterId) {
        void persistRegisterPatch(activeRegisterId, {
          visualAssets: docsToVisualAssets(nextDocs),
        });
      }
    }
  };

  const handleRefineSlideWithAi = async (idx: number, instruction: string) => {
    if (!presentation) return;
    const slide = presentation.slides[idx];
    const response = await fetch('/api/dwop/refine-slide', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        slide,
        instruction,
        wellContext: `${presentation.metadata.wellName} (${presentation.metadata.wellType}, ${presentation.metadata.targetTD})`,
        unitSystem: presentation.metadata.unitSystem,
      }),
    });

    const payload = (await response.json()) as { slide?: DwopSlide; error?: string };
    if (!response.ok || !payload.slide) {
      throw new Error(payload.error || 'Failed to refine slide.');
    }

    handleUpdateSlide(idx, payload.slide);
    setNoticeMessage(`Updated Slide ${idx + 1}: "${payload.slide.title}"`);
  };

  const handleInjectFlagToActions = (flag: EngineeringAuditFlag) => {
    if (!presentation) return;
    pushUndoSnapshot(presentation);
    let actionIdx = presentation.slides.findIndex((s) => s.layout === 'actions_raci');
    if (actionIdx === -1) {
      actionIdx = presentation.slides.length - 1;
    }
    const nextSlides = presentation.slides.map((s, i) => {
      if (i !== actionIdx) return s;
      const existingTable = s.table || {
        title: 'Pre-Spud Action Register',
        headers: ['Action Item', 'Discipline', 'Owner', 'Due', 'Status'],
        rows: [],
      };
      const newRow = [
        flag.recommendation,
        flag.discipline,
        'Lead Drilling Eng.',
        'Prior to Spud',
        flag.severity === 'critical' ? 'Critical Open' : 'Open',
      ];
      return {
        ...s,
        table: {
          ...existingTable,
          rows: [...existingTable.rows, newRow],
        },
      };
    });
    const nextPres = { ...presentation, slides: nextSlides };
    setPresentation(nextPres);
    if (activeRegisterId) {
      void persistRegisterPatch(activeRegisterId, { presentation: nextPres });
    }
    setNoticeMessage(`Added "${flag.discipline}" action item to the Action Register slide.`);
  };

  const handleExportPptx = async () => {
    if (!presentation || isExporting) return;
    setIsExporting(true);
    setErrorMessage(null);
    try {
      await exportDwopToPptx(
        presentation,
        documents,
        settings.theme,
        settings.footerClassification,
        settings.companyTemplate
      );
      setNoticeMessage('PowerPoint presentation (.pptx) generated and downloaded.');
    } catch (err) {
      setErrorMessage((err as Error).message || 'Failed to build PowerPoint file.');
    } finally {
      setIsExporting(false);
    }
  };

  return (
    <div className="min-h-screen flex flex-col bg-slate-50 text-slate-900">
      <TopBar
        activeTab={activeTab}
        onSelectTab={setActiveTab}
        hasPresentation={Boolean(presentation && presentation.slides.length > 0)}
        isExporting={isExporting}
        onExportPptx={handleExportPptx}
      />

      {noticeMessage && (
        <div className="bg-blue-50 border-b border-blue-200 px-6 py-2 flex items-center justify-between text-xs text-blue-900">
          <span>{noticeMessage}</span>
          <button
            type="button"
            onClick={() => setNoticeMessage(null)}
            className="text-blue-700 hover:text-blue-900 font-semibold cursor-pointer"
          >
            Dismiss
          </button>
        </div>
      )}

      {errorMessage && activeTab !== 'intake' && (
        <div className="bg-red-50 border-b border-red-200 px-6 py-2 flex items-center justify-between text-xs text-red-900">
          <span>{errorMessage}</span>
          <button
            type="button"
            onClick={() => setErrorMessage(null)}
            className="text-red-700 hover:text-red-900 font-semibold cursor-pointer"
          >
            Dismiss
          </button>
        </div>
      )}

      <main className="flex-1">
        {activeTab === 'register' && (
          <DwopRegisterHome
            entries={registerEntries}
            activeRegisterId={activeRegisterId}
            isLoading={isLoadingRegister}
            onCreateNewDwop={handleCreateNewDwop}
            onLoadReferenceAndIntake={handleLoadReferenceAndIntake}
            onOpenEntryInStudio={handleOpenEntryInStudio}
            onOpenEntryAudit={handleOpenEntryAudit}
            onExportEntryPptx={handleExportEntryPptx}
            onUpdateEntryStatus={handleUpdateEntryStatus}
            onDuplicateEntry={handleDuplicateEntry}
            onDeleteEntry={handleDeleteEntry}
          />
        )}

        {activeTab === 'intake' && (
          <DocumentIntake
            documents={documents}
            savedSnips={savedSnips}
            settings={settings}
            isAnalyzing={isAnalyzing}
            analysisStage={analysisStage}
            errorMessage={errorMessage}
            onAddDocuments={handleAddDocuments}
            onRemoveDocument={handleRemoveDocument}
            onUpdateDocumentCategory={handleUpdateDocumentCategory}
            onSaveSnip={(snipDoc) => handleSaveSnip(snipDoc)}
            onUpdateSnip={handleUpdateSnip}
            onDeleteSnip={handleDeleteSnip}
            onUpdateSettings={handleUpdateSettings}
            onUploadCompanyTemplate={handleUploadCompanyTemplate}
            onClearCompanyTemplate={handleClearCompanyTemplate}
            onOpenTemplateSettings={() => setActiveTab('settings')}
            onLoadReferencePackage={handleLoadReferencePackage}
            onGenerateDwop={handleGenerateDwop}
          />
        )}

        {activeTab === 'studio' && (
          <SlideStudio
            presentation={presentation}
            uploadedDocs={documents}
            savedSnips={savedSnips}
            theme={settings.theme}
            footerClassification={settings.footerClassification}
            companyTemplate={settings.companyTemplate}
            selectedSlideIndex={selectedSlideIndex}
            canUndo={undoStack.length > 0}
            undoCount={undoStack.length}
            onUndo={handleUndo}
            onSelectSlide={setSelectedSlideIndex}
            onUpdateSlide={handleUpdateSlide}
            onMoveSlide={handleMoveSlide}
            onDeleteSlide={handleDeleteSlide}
            onAddBlankSlide={handleAddBlankSlide}
            onSaveSnip={handleSaveSnip}
            onUpdateSnip={handleUpdateSnip}
            onDeleteSnip={handleDeleteSnip}
            onAttachExistingSnip={handleAttachExistingSnip}
            onRefineSlideWithAi={handleRefineSlideWithAi}
            onGoToIntake={() => setActiveTab('intake')}
          />
        )}

        {activeTab === 'audit' && (
          <EngineeringAuditView
            presentation={presentation}
            onInjectFlagToActions={handleInjectFlagToActions}
            onGoToIntake={() => setActiveTab('intake')}
          />
        )}

        {activeTab === 'settings' && (
          <DeckSettingsView
            settings={settings}
            onUpdateSettings={handleUpdateSettings}
            onUploadCompanyTemplate={handleUploadCompanyTemplate}
            onClearCompanyTemplate={handleClearCompanyTemplate}
          />
        )}
      </main>
    </div>
  );
}
