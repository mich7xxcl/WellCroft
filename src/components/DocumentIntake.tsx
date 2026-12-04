import React, { useRef, useState } from 'react';
import {
  FileText,
  Image as ImageIcon,
  Layers,
  Loader2,
  Navigation,
  Scissors,
  Trash2,
  Upload,
  Compass,
  Activity,
  ShieldAlert,
  ClipboardList,
} from 'lucide-react';
import {
  DOC_CATEGORY_META,
  type AudienceMode,
  type DocCategory,
  type DwopProjectSettings,
  type UnitSystem,
  type UploadedEngineeringDoc,
} from '../types/dwop';
import { DocumentSnipperModal } from './DocumentSnipperModal';

interface DocumentIntakeProps {
  documents: UploadedEngineeringDoc[];
  savedSnips: UploadedEngineeringDoc[];
  settings: DwopProjectSettings;
  isAnalyzing: boolean;
  analysisStage: string;
  errorMessage: string | null;
  onAddDocuments: (docs: UploadedEngineeringDoc[]) => void;
  onRemoveDocument: (id: string) => void;
  onUpdateDocumentCategory: (id: string, category: DocCategory) => void;
  onSaveSnip: (snipDoc: UploadedEngineeringDoc) => void;
  onUpdateSnip?: (snipId: string, patch: { name?: string; category?: DocCategory }) => void;
  onDeleteSnip: (snipId: string) => void;
  onUpdateSettings: (partial: Partial<DwopProjectSettings>) => void;
  onUploadCompanyTemplate: (file: File) => Promise<void>;
  onClearCompanyTemplate: () => void;
  onOpenTemplateSettings: () => void;
  onLoadReferencePackage: () => void;
  onGenerateDwop: () => void;
}

const CATEGORY_ORDER: DocCategory[] = [
  'pre_well_plan',
  'well_design',
  'well_plan',
  'a4_plot',
  'bha_bit',
  'engineering_analysis',
  'collision_magnetic',
];

function getCategoryIcon(cat: DocCategory) {
  switch (cat) {
    case 'well_design':
      return <Layers className="w-4 h-4 text-slate-600" />;
    case 'well_plan':
      return <Navigation className="w-4 h-4 text-slate-600" />;
    case 'bha_bit':
      return <Activity className="w-4 h-4 text-slate-600" />;
    case 'a4_plot':
      return <Compass className="w-4 h-4 text-slate-600" />;
    case 'engineering_analysis':
      return <FileText className="w-4 h-4 text-slate-600" />;
    case 'pre_well_plan':
      return <ClipboardList className="w-4 h-4 text-slate-600" />;
    case 'collision_magnetic':
      return <ShieldAlert className="w-4 h-4 text-slate-600" />;
  }
}

function guessCategoryFromFilename(filename: string): DocCategory {
  const f = filename.toLowerCase();
  if (f.includes('a4') || f.includes('plot')) {
    return 'a4_plot';
  }
  if (f.includes('collis') || f.includes('anti') || f.includes('mag') || f.includes('igrf') || f.includes('bggm') || f.includes('acr')) {
    return 'collision_magnetic';
  }
  if (f.includes('bha') || f.includes('bit') || f.includes('motor') || f.includes('rss')) {
    return 'bha_bit';
  }
  if (f.includes('pre_well') || f.includes('pre-well') || f.includes('prewell') || f.includes('bod') || f.includes('basis') || f.includes('afe')) {
    return 'pre_well_plan';
  }
  if (f.includes('well_plan') || f.includes('well-plan') || f.includes('wellplan') || f.includes('plan') || f.includes('traj') || f.includes('survey') || f.includes('compass') || f.endsWith('.las')) {
    return 'well_plan';
  }
  if (f.includes('casing') || f.includes('wellhead') || f.includes('bop') || f.includes('stress') || f.includes('design') || f.includes('schem')) {
    return 'well_design';
  }
  if (f.includes('torque') || f.includes('drag') || f.includes('hyd') || f.includes('ecd') || f.includes('ppfg') || f.includes('mud') || f.includes('cement') || f.includes('eng') || f.includes('vib')) {
    return 'engineering_analysis';
  }
  return 'pre_well_plan';
}

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

async function readFileAsUploadedDoc(
  file: File,
  forcedCategory?: DocCategory
): Promise<UploadedEngineeringDoc> {
  const mime = file.type || '';
  const lower = file.name.toLowerCase();
  const isImage =
    mime.startsWith('image/') ||
    lower.endsWith('.png') ||
    lower.endsWith('.jpg') ||
    lower.endsWith('.jpeg') ||
    lower.endsWith('.webp');
  const isPdf = mime === 'application/pdf' || lower.endsWith('.pdf');
  const category = forcedCategory || guessCategoryFromFilename(file.name);
  const id = `doc-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;

  if (isImage || isPdf) {
    const dataUrl = await new Promise<string>((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result || ''));
      reader.onerror = () => reject(new Error(`Failed to read file ${file.name}`));
      reader.readAsDataURL(file);
    });
    const base64Data = dataUrl.includes(',') ? dataUrl.split(',')[1] : dataUrl;
    const resolvedMime =
      mime ||
      (isPdf
        ? 'application/pdf'
        : lower.endsWith('.png')
          ? 'image/png'
          : lower.endsWith('.webp')
            ? 'image/webp'
            : 'image/jpeg');

    return {
      id,
      name: file.name,
      category,
      mimeType: resolvedMime,
      size: file.size,
      isImage,
      isPdf,
      base64Data,
      previewUrl: isImage ? dataUrl : undefined,
    };
  }

  const textContent = await file.text();
  return {
    id,
    name: file.name,
    category,
    mimeType: mime || 'text/plain',
    size: file.size,
    isImage: false,
    isPdf: false,
    textContent,
  };
}

export const DocumentIntake: React.FC<DocumentIntakeProps> = ({
  documents,
  savedSnips,
  settings,
  isAnalyzing,
  analysisStage,
  errorMessage,
  onAddDocuments,
  onRemoveDocument,
  onUpdateDocumentCategory,
  onSaveSnip,
  onUpdateSnip,
  onDeleteSnip,
  onUpdateSettings,
  onUploadCompanyTemplate,
  onClearCompanyTemplate,
  onOpenTemplateSettings,
  onLoadReferencePackage,
  onGenerateDwop,
}) => {
  const globalInputRef = useRef<HTMLInputElement | null>(null);
  const categoryInputRef = useRef<HTMLInputElement | null>(null);
  const templateInputRef = useRef<HTMLInputElement | null>(null);
  const [targetCategory, setTargetCategory] = useState<DocCategory>('well_design');
  const [isDragging, setIsDragging] = useState(false);
  const [snipModalOpen, setSnipModalOpen] = useState(false);
  const [snipTargetDocId, setSnipTargetDocId] = useState<string | undefined>(undefined);
  const [snipTargetCategory, setSnipTargetCategory] = useState<DocCategory | undefined>(undefined);

  const openSnipperForDoc = (doc?: UploadedEngineeringDoc) => {
    setSnipTargetDocId(doc?.id);
    setSnipTargetCategory(doc?.category);
    setSnipModalOpen(true);
  };

  const snippableCount = documents.filter(
    (d) => !d.isSnip && ((d.isPdf && d.base64Data) || (d.isImage && (d.previewUrl || d.base64Data)))
  ).length;
  const wellPlanFileCount = documents.filter((d) => d.category === 'well_plan').length;
  const unattachedSnips = savedSnips.filter(
    (s) => !documents.some((d) => d.id === s.id)
  );

  const handleFilesSelected = async (fileList: FileList | null, forcedCategory?: DocCategory) => {
    if (!fileList || fileList.length === 0) return;
    const files = Array.from(fileList);
    const templateFiles = files.filter((f) => {
      const lower = f.name.toLowerCase();
      return lower.endsWith('.pptx') || lower.endsWith('.potx');
    });
    const docFiles = files.filter((f) => {
      const lower = f.name.toLowerCase();
      return !lower.endsWith('.pptx') && !lower.endsWith('.potx');
    });

    if (templateFiles.length > 0) {
      await onUploadCompanyTemplate(templateFiles[0]);
    }
    if (docFiles.length > 0) {
      const parsed = await Promise.all(
        docFiles.map((f) => readFileAsUploadedDoc(f, forcedCategory))
      );
      onAddDocuments(parsed);
    }
  };

  const triggerCategoryUpload = (cat: DocCategory) => {
    setTargetCategory(cat);
    setTimeout(() => {
      categoryInputRef.current?.click();
    }, 0);
  };

  const handleDrop = async (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    await handleFilesSelected(e.dataTransfer.files);
  };

  return (
    <div className="max-w-[1360px] mx-auto px-6 py-8">
      <div className="flex flex-col lg:flex-row lg:items-end justify-between gap-4 pb-6 border-b border-slate-200">
        <div>
          <h1 className="text-2xl font-bold tracking-tight text-slate-900">
            Well Engineering Package Intake
          </h1>
          <p className="mt-1.5 text-sm text-slate-600 max-w-2xl">
            Upload your Basis of Design, casing schematics, BHAs, A4 directional plots, engineering analyses, and anti-collision or magnetic reports to synthesize a structured DWOP PowerPoint presentation.
          </p>
        </div>

        <div className="flex items-center gap-3 shrink-0">
          <button
            type="button"
            onClick={onLoadReferencePackage}
            className="px-4 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-md hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            Load Reference Well Package
          </button>
          <button
            type="button"
            onClick={() => globalInputRef.current?.click()}
            className="inline-flex items-center gap-2 px-4 py-2 text-sm font-semibold text-white bg-blue-700 rounded-md hover:bg-blue-800 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Upload className="w-4 h-4" />
            <span>Upload Engineering Files</span>
          </button>
        </div>
      </div>

      <input
        ref={globalInputRef}
        type="file"
        multiple
        accept=".pdf,.png,.jpg,.jpeg,.webp,.csv,.txt,.las,.xml,.json,.html,.md,.pptx,.potx"
        className="hidden"
        onChange={(e) => {
          handleFilesSelected(e.target.files);
          e.target.value = '';
        }}
      />
      <input
        ref={templateInputRef}
        type="file"
        accept=".pptx,.potx"
        className="hidden"
        onChange={async (e) => {
          const file = e.target.files?.[0];
          e.target.value = '';
          if (file) {
            await onUploadCompanyTemplate(file);
          }
        }}
      />
      <input
        ref={categoryInputRef}
        type="file"
        multiple
        accept=".pdf,.png,.jpg,.jpeg,.webp,.csv,.txt,.las,.xml,.json,.html,.md"
        className="hidden"
        onChange={(e) => {
          handleFilesSelected(e.target.files, targetCategory);
          e.target.value = '';
        }}
      />

      {errorMessage && (
        <div
          role="alert"
          className="mt-6 p-4 bg-red-50 border border-red-200 rounded-md text-sm text-red-800"
        >
          <span className="font-semibold">Synthesis Error: </span>
          {errorMessage}
        </div>
      )}

      <div className="mt-6 grid grid-cols-1 lg:grid-cols-12 gap-8 items-start">
        {/* Left 8 Columns: Dropzone + Categorized Slots + Uploaded File Roster */}
        <div className="lg:col-span-8 space-y-6">
          <div
            onDragOver={(e) => {
              e.preventDefault();
              setIsDragging(true);
            }}
            onDragLeave={() => setIsDragging(false)}
            onDrop={handleDrop}
            className={`border-2 border-dashed rounded-lg p-6 text-center transition-colors ${
              isDragging
                ? 'border-blue-600 bg-blue-50/70'
                : 'border-slate-300 bg-white hover:border-slate-400'
            }`}
          >
            <div className="mx-auto w-10 h-10 rounded-md bg-slate-100 flex items-center justify-center mb-3">
              <Upload className="w-5 h-5 text-slate-700" />
            </div>
            <p className="text-sm font-semibold text-slate-900">
              Drop PDF reports, A4 plot images, BHA sheets, or CSV/LAS engineering data here
            </p>
            <p className="mt-1 text-xs text-slate-500">
              Supports multi-page PDFs · PNG/JPG A4 plots & schematics · CSV/TXT/LAS/XML/HTML exports
            </p>
            <button
              type="button"
              onClick={() => globalInputRef.current?.click()}
              className="mt-4 px-4 py-1.5 text-xs font-semibold text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-md transition-colors cursor-pointer"
            >
              Browse Local Files
            </button>
          </div>

          {/* 6 Engineering Discipline Intake Slots */}
          <div>
            <div className="flex items-baseline justify-between mb-3">
              <h2 className="text-sm font-semibold text-slate-900">
                01. Engineering Document Categories
              </h2>
              <span className="text-xs text-slate-500 tabular-nums">
                {documents.length} {documents.length === 1 ? 'file' : 'files'} staged
              </span>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-3 gap-4">
              {CATEGORY_ORDER.map((cat) => {
                const meta = DOC_CATEGORY_META[cat];
                const count = documents.filter((d) => d.category === cat).length;
                return (
                  <div
                    key={cat}
                    className="bg-white border border-slate-200 rounded-md p-4 flex flex-col justify-between"
                  >
                    <div>
                      <div className="flex items-center justify-between gap-2">
                        <div className="flex items-center gap-2 min-w-0">
                          {getCategoryIcon(cat)}
                          <h3 className="text-sm font-semibold text-slate-900 truncate">
                            {meta.label}
                          </h3>
                        </div>
                        <span className="text-xs font-mono tabular-nums text-slate-500 shrink-0">
                          {count}
                        </span>
                      </div>
                      <p className="mt-2 text-xs text-slate-500 leading-relaxed">
                        {meta.examples}
                      </p>
                    </div>

                    <div className="mt-4 pt-3 border-t border-slate-100 flex items-center justify-between gap-2">
                      <span className="text-[11px] text-slate-400 truncate">
                        {meta.acceptedHint}
                      </span>
                      <button
                        type="button"
                        onClick={() => triggerCategoryUpload(cat)}
                        className="text-xs font-semibold text-blue-700 hover:text-blue-900 whitespace-nowrap shrink-0 cursor-pointer"
                      >
                        + Add File
                      </button>
                    </div>
                  </div>
                );
              })}
            </div>
          </div>

          {/* Uploaded Documents Table */}
          <div className="bg-white border border-slate-200 rounded-md overflow-hidden">
            <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50">
              <div>
                <h2 className="text-sm font-semibold text-slate-900">
                  02. Staged Source Documents
                </h2>
                <span className="text-xs text-slate-500 tabular-nums">
                  {documents.filter((d) => d.isImage).length} visual assets / snips ready for slide embedding
                </span>
              </div>
              <button
                type="button"
                onClick={() => openSnipperForDoc(documents.find((d) => d.isPdf || (d.isImage && !d.isSnip)))}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-blue-700 bg-white border border-blue-200 rounded hover:bg-blue-50 transition-colors cursor-pointer"
              >
                <Scissors className="w-3.5 h-3.5" />
                <span>
                  {snippableCount > 0 ? 'Snip BHA / A4 Plot / Chart' : 'Snip from PDF / Image'}
                </span>
              </button>
            </div>

            {documents.length === 0 ? (
              <div className="p-8 text-center">
                <p className="text-sm font-medium text-slate-700">
                  No engineering files staged yet
                </p>
                <p className="mt-1 text-xs text-slate-500">
                  Upload your well design package above, or load the Reference North Sea Well Package to preview the full DWOP workflow.
                </p>
              </div>
            ) : (
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="border-b border-slate-200 text-xs font-semibold text-slate-500 bg-white">
                      <th className="py-2.5 px-4">File</th>
                      <th className="py-2.5 px-3">Engineering Category</th>
                      <th className="py-2.5 px-3">Type</th>
                      <th className="py-2.5 px-3 text-right">Size</th>
                      <th className="py-2.5 px-4 text-right">Action</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-sm">
                    {documents.map((doc) => (
                      <tr key={doc.id} className="hover:bg-slate-50/70">
                        <td className="py-2.5 px-4">
                          <div className="flex items-center gap-2.5 min-w-0">
                            {doc.isImage && (doc.previewUrl || doc.base64Data) ? (
                              <img
                                src={
                                  doc.previewUrl ||
                                  (doc.base64Data?.startsWith('data:')
                                    ? doc.base64Data
                                    : `data:${doc.mimeType || 'image/png'};base64,${doc.base64Data}`)
                                }
                                alt={doc.name}
                                className="w-9 h-7 object-contain bg-white border border-slate-200 rounded-xs shrink-0"
                              />
                            ) : doc.isImage ? (
                              <ImageIcon className="w-4 h-4 text-blue-700 shrink-0" />
                            ) : (
                              <FileText className="w-4 h-4 text-slate-500 shrink-0" />
                            )}
                            <div className="min-w-0">
                              <span className="font-medium text-slate-900 truncate block max-w-[260px]">
                                {doc.name}
                              </span>
                              {doc.isSnip && doc.sourceDocName && (
                                <span className="text-[11px] text-blue-700 block truncate max-w-[260px]">
                                  Snip from {doc.sourceDocName}
                                  {doc.sourcePage ? ` (p.${doc.sourcePage})` : ''}
                                </span>
                              )}
                            </div>
                          </div>
                        </td>
                        <td className="py-2.5 px-3">
                          <select
                            aria-label={`Category for ${doc.name}`}
                            value={doc.category}
                            onChange={(e) =>
                              onUpdateDocumentCategory(doc.id, e.target.value as DocCategory)
                            }
                            className="text-xs bg-white border border-slate-200 rounded px-2 py-1 text-slate-700 focus:outline-none focus:border-blue-600"
                          >
                            {CATEGORY_ORDER.map((c) => (
                              <option key={c} value={c}>
                                {DOC_CATEGORY_META[c].label}
                              </option>
                            ))}
                          </select>
                        </td>
                        <td className="py-2.5 px-3 text-xs text-slate-500">
                          {doc.isSnip
                            ? 'Snipped Visual (Embeds Direct)'
                            : doc.isImage
                              ? 'Image (Embeddable)'
                              : doc.isPdf
                                ? 'PDF Report'
                                : 'Data / Text'}
                        </td>
                        <td className="py-2.5 px-3 text-xs font-mono tabular-nums text-slate-500 text-right">
                          {formatBytes(doc.size)}
                        </td>
                        <td className="py-2.5 px-4 text-right">
                          <div className="inline-flex items-center gap-1.5">
                            {!doc.isSnip && (doc.isPdf || doc.isImage) && (
                              <button
                                type="button"
                                onClick={() => openSnipperForDoc(doc)}
                                title={`Snip BHA, A4 Plot, or Chart from ${doc.name}`}
                                className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-blue-700 bg-blue-50 hover:bg-blue-100 rounded transition-colors cursor-pointer"
                              >
                                <Scissors className="w-3 h-3" />
                                <span>Snip</span>
                              </button>
                            )}
                            <button
                              type="button"
                              onClick={() => onRemoveDocument(doc.id)}
                              aria-label={`Remove ${doc.name}`}
                              className="p-1 text-slate-400 hover:text-red-600 transition-colors cursor-pointer"
                            >
                              <Trash2 className="w-4 h-4" />
                            </button>
                          </div>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}

            {unattachedSnips.length > 0 && (
              <div className="border-t border-slate-200 bg-slate-50/80 px-4 py-3">
                <div className="flex items-center justify-between gap-2 mb-2">
                  <span className="text-xs font-semibold text-slate-800">
                    Saved Snip Library ({unattachedSnips.length} available from earlier sessions)
                  </span>
                  <button
                    type="button"
                    onClick={() => onAddDocuments(unattachedSnips)}
                    className="text-xs font-semibold text-blue-700 hover:text-blue-900 cursor-pointer"
                  >
                    + Stage All Snips
                  </button>
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                  {unattachedSnips.map((snip) => (
                    <div
                      key={snip.id}
                      className="flex items-center gap-2 p-2 bg-white border border-slate-200 rounded"
                    >
                      <img
                        src={snip.previewUrl || snip.base64Data}
                        alt={snip.name}
                        className="w-10 h-7 object-contain bg-slate-50 border border-slate-200 rounded-xs shrink-0"
                      />
                      <div className="min-w-0 flex-1">
                        <div className="text-xs font-medium text-slate-900 truncate">
                          {snip.name}
                        </div>
                        <div className="text-[11px] text-slate-500 truncate">
                          {DOC_CATEGORY_META[snip.category]?.shortLabel || snip.category}
                        </div>
                      </div>
                      <button
                        type="button"
                        onClick={() => onAddDocuments([snip])}
                        className="px-2 py-1 text-[11px] font-semibold text-blue-700 bg-blue-50 hover:bg-blue-100 rounded cursor-pointer shrink-0"
                      >
                        + Stage
                      </button>
                      <button
                        type="button"
                        onClick={() => onDeleteSnip(snip.id)}
                        aria-label={`Delete saved snip ${snip.name}`}
                        className="p-1 text-slate-400 hover:text-red-600 cursor-pointer shrink-0"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  ))}
                </div>
              </div>
            )}
          </div>
        </div>

        {/* Right 4 Columns: Well Context & Synthesis Action */}
        <aside className="lg:col-span-4 bg-white border border-slate-200 rounded-md p-5 space-y-5">
          <div>
            <h2 className="text-sm font-semibold text-slate-900">
              03. Well Parameters & Synthesis Options
            </h2>
            <p className="mt-1 text-xs text-slate-500">
              Leave blank to auto-extract from uploaded programs, or specify overrides below.
            </p>
          </div>

          <div className="space-y-3.5">
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Well Name / Slot
              </label>
              <input
                type="text"
                value={settings.wellName}
                onChange={(e) => onUpdateSettings({ wellName: e.target.value })}
                placeholder="e.g. 16/28-B-07Z"
                className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-md focus:outline-none focus:border-blue-700"
              />
            </div>

            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Operator
                </label>
                <input
                  type="text"
                  value={settings.operator}
                  onChange={(e) => onUpdateSettings({ operator: e.target.value })}
                  placeholder="Auto-detect"
                  className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-md focus:outline-none focus:border-blue-700"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Rig / Unit
                </label>
                <input
                  type="text"
                  value={settings.rigName}
                  onChange={(e) => onUpdateSettings({ rigName: e.target.value })}
                  placeholder="Auto-detect"
                  className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-md focus:outline-none focus:border-blue-700"
                />
              </div>
            </div>

            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Field / Block
                </label>
                <input
                  type="text"
                  value={settings.fieldBlock}
                  onChange={(e) => onUpdateSettings({ fieldBlock: e.target.value })}
                  placeholder="Auto-detect"
                  className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-md focus:outline-none focus:border-blue-700"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Well Profile
                </label>
                <input
                  type="text"
                  value={settings.wellType}
                  onChange={(e) => onUpdateSettings({ wellType: e.target.value })}
                  placeholder="e.g. 3D S-Curve"
                  className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-md focus:outline-none focus:border-blue-700"
                />
              </div>
            </div>

            <div>
              <span className="block text-xs font-medium text-slate-700 mb-1.5">
                Engineering Unit System
              </span>
              <div className="grid grid-cols-3 gap-1 p-1 bg-slate-100 rounded-md">
                {(
                  [
                    ['api_field', 'API Field'],
                    ['si_metric', 'SI Metric'],
                    ['mixed_offshore', 'Mixed'],
                  ] as [UnitSystem, string][]
                ).map(([unitKey, label]) => (
                  <button
                    key={unitKey}
                    type="button"
                    onClick={() => onUpdateSettings({ unitSystem: unitKey })}
                    className={`py-1.5 text-xs font-medium rounded transition-colors cursor-pointer whitespace-nowrap ${
                      settings.unitSystem === unitKey
                        ? 'bg-white text-slate-900 shadow-sm'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    {label}
                  </button>
                ))}
              </div>
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                DWOP Presentation Scope
              </label>
              <select
                value={settings.audience}
                onChange={(e) => onUpdateSettings({ audience: e.target.value as AudienceMode })}
                className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-md focus:outline-none focus:border-blue-700"
              >
                <option value="baker_hughes_dwop">Baker Hughes / DD-MWD-LWD Standard (15–20 Slides)</option>
                <option value="full_dwop">Full Multi-Discipline Operator DWOP (12–13 Slides)</option>
                <option value="executive_review">Executive Pre-Spud Readiness (8–9 Slides)</option>
                <option value="directional_bha_focus">Directional, BHA & Anti-Collision Deep Dive</option>
              </select>
            </div>

            <div>
              <div className="flex items-center justify-between mb-1">
                <label className="block text-xs font-medium text-slate-700">
                  Well Plan (File or Trajectory / Survey Summary)
                </label>
                <button
                  type="button"
                  onClick={() => triggerCategoryUpload('well_plan')}
                  className="text-[11px] font-semibold text-blue-700 hover:text-blue-900 cursor-pointer"
                >
                  + Attach File{wellPlanFileCount > 0 ? ` (${wellPlanFileCount})` : ''}
                </button>
              </div>
              <textarea
                rows={3}
                value={settings.wellPlanSummary || ''}
                onChange={(e) =>
                  onUpdateSettings({ wellPlanSummary: e.target.value })
                }
                placeholder="Paste key well plan stations or attach a Compass/Landmark plan file (e.g. KOP 2,650 ft, Build 3.5°/100ft to 52° @ 124.5° Az, Target TD 15,840 ft MD / 11,420 ft TVD)."
                className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-md focus:outline-none focus:border-blue-700 resize-y"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Drilling Engineer Focus Notes
              </label>
              <textarea
                rows={2}
                value={settings.additionalEngineerNotes}
                onChange={(e) =>
                  onUpdateSettings({ additionalEngineerNotes: e.target.value })
                }
                placeholder="e.g. Highlight 13-3/8&quot; casing drift clearance vs 12-1/4&quot; RSS and shallow gas diverter procedures."
                className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-md focus:outline-none focus:border-blue-700 resize-none"
              />
            </div>

            {/* Master Template Slot */}
            <div className="pt-2 border-t border-slate-200">
              <div className="flex items-center justify-between mb-1.5">
                <span className="text-xs font-medium text-slate-700">
                  Master Template
                </span>
                {settings.companyTemplate && (
                  <button
                    type="button"
                    onClick={onOpenTemplateSettings}
                    className="text-[11px] font-semibold text-blue-700 hover:text-blue-900 cursor-pointer"
                  >
                    Configure Master Template
                  </button>
                )}
              </div>

              {settings.companyTemplate ? (
                <div className="border border-slate-200 bg-slate-50 rounded-md p-2.5 flex items-center justify-between gap-2.5">
                  {settings.companyTemplate.contentBackdropDataUrl && (
                    <div className="w-12 h-7 rounded-xs border border-slate-300 bg-white overflow-hidden shrink-0">
                      <img
                        src={settings.companyTemplate.contentBackdropDataUrl}
                        alt="Active Master Template layout"
                        className="w-full h-full object-fill"
                      />
                    </div>
                  )}
                  <div className="min-w-0 flex-1">
                    <div className="text-xs font-semibold text-slate-900 truncate">
                      {settings.companyTemplate.fileName}
                    </div>
                    <div className="flex items-center gap-1.5 mt-0.5">
                      <span
                        className="w-2.5 h-2.5 rounded-xs border border-slate-300 inline-block shrink-0"
                        style={{ backgroundColor: `#${settings.companyTemplate.colors.headerBarBg}` }}
                      />
                      <span
                        className="w-2.5 h-2.5 rounded-xs border border-slate-300 inline-block shrink-0"
                        style={{ backgroundColor: `#${settings.companyTemplate.colors.accent1}` }}
                      />
                      <span className="text-[11px] text-slate-500 truncate">
                        {settings.theme === 'company_template'
                          ? 'Active · Every slide uses this Master Template'
                          : 'Uploaded · Click to activate'}
                      </span>
                    </div>
                  </div>
                  {settings.theme !== 'company_template' && (
                    <button
                      type="button"
                      onClick={() => onUpdateSettings({ theme: 'company_template' })}
                      className="px-2 py-1 text-[10px] font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded shrink-0 cursor-pointer"
                    >
                      Use
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={onClearCompanyTemplate}
                    aria-label="Remove master template"
                    className="p-1 text-slate-400 hover:text-red-600 shrink-0 cursor-pointer"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                  </button>
                </div>
              ) : (
                <button
                  type="button"
                  onClick={() => templateInputRef.current?.click()}
                  className="w-full py-2 px-3 border border-dashed border-slate-300 rounded-md text-xs font-medium text-slate-600 hover:border-blue-600 hover:text-blue-700 transition-colors cursor-pointer"
                >
                  + Upload Master Template (.pptx / .potx)
                </button>
              )}
            </div>
          </div>

          <div className="pt-2 border-t border-slate-200">
            <button
              type="button"
              disabled={(documents.length === 0 && !(settings.wellPlanSummary || '').trim()) || isAnalyzing}
              onClick={onGenerateDwop}
              className={`w-full py-2.5 px-4 text-sm font-semibold rounded-md flex items-center justify-center gap-2 transition-colors whitespace-nowrap ${
                (documents.length > 0 || Boolean((settings.wellPlanSummary || '').trim())) && !isAnalyzing
                  ? 'bg-blue-700 text-white hover:bg-blue-800 cursor-pointer'
                  : 'bg-slate-100 text-slate-400 cursor-not-allowed'
              }`}
            >
              {isAnalyzing ? (
                <>
                  <Loader2 className="w-4 h-4 animate-spin" />
                  <span>{analysisStage || 'Analyzing Well Package...'}</span>
                </>
              ) : (
                <span>Synthesize DWOP Presentation</span>
              )}
            </button>
            <p className="mt-2 text-xs text-slate-500 text-center">
              Cross-checks casing drift, anti-collision SF, PPFG margins, BHA hydraulics, and T&D limits.
            </p>
          </div>
        </aside>
      </div>

      <DocumentSnipperModal
        isOpen={snipModalOpen}
        documents={documents}
        savedSnips={savedSnips}
        initialDocId={snipTargetDocId}
        initialCategory={snipTargetCategory}
        mode="intake"
        onClose={() => setSnipModalOpen(false)}
        onSaveSnip={(snipDoc) => onSaveSnip(snipDoc)}
        onUpdateSnip={onUpdateSnip}
        onDeleteSnip={onDeleteSnip}
      />
    </div>
  );
};
