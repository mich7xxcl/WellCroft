import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {
  Check,
  ChevronLeft,
  ChevronRight,
  Crop,
  FileText,
  Image as ImageIcon,
  Loader2,
  Maximize2,
  RotateCcw,
  Scissors,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import {
  DOC_CATEGORY_META,
  type DocCategory,
  type DwopSlide,
  type UploadedEngineeringDoc,
} from '../types/dwop';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

interface DocumentSnipperModalProps {
  isOpen: boolean;
  documents: UploadedEngineeringDoc[];
  savedSnips?: UploadedEngineeringDoc[];
  initialDocId?: string;
  initialCategory?: DocCategory;
  initialSnipName?: string;
  mode: 'intake' | 'studio';
  slides?: DwopSlide[];
  activeSlideIndex?: number;
  onClose: () => void;
  onSaveSnip: (snipDoc: UploadedEngineeringDoc, targetSlideIndex?: number) => void;
  onUpdateSnip?: (snipId: string, patch: { name?: string; category?: DocCategory }) => void;
  onDeleteSnip?: (snipId: string) => void;
  onAttachExistingSnip?: (snipDoc: UploadedEngineeringDoc, targetSlideIndex: number) => void;
}

interface PixelRect {
  x: number;
  y: number;
  w: number;
  h: number;
}

const SNIP_ROLE_PRESETS: { label: string; category: DocCategory; suffix: string }[] = [
  { label: 'BHA Diagram', category: 'bha_bit', suffix: 'BHA_Diagram' },
  { label: 'A4 Plot', category: 'a4_plot', suffix: 'A4_Plot' },
  { label: 'Eng. Chart / T&D', category: 'engineering_analysis', suffix: 'Eng_Analysis' },
  { label: 'PPFG / ECD', category: 'engineering_analysis', suffix: 'PPFG_ECD' },
  { label: 'Well Plan', category: 'well_plan', suffix: 'Well_Plan' },
  { label: 'Casing Schematic', category: 'well_design', suffix: 'Casing_Schematic' },
  { label: 'Spider / ACR', category: 'collision_magnetic', suffix: 'ACR_Spider' },
];

function decodeBase64ToBytes(raw: string): Uint8Array {
  const clean = raw.includes(',') ? raw.split(',')[1] : raw;
  const binary = atob(clean);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

function buildDefaultSnipName(
  doc: UploadedEngineeringDoc | undefined,
  pageNum: number,
  suffix?: string,
  seq?: number
): string {
  const base = (doc?.name || 'Engineering_Doc')
    .replace(/\.[^.]+$/, '')
    .replace(/[^a-zA-Z0-9_-]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 28);
  const pageTag = doc?.isPdf ? `_p${pageNum}` : '';
  const roleTag = suffix ? `_${suffix}` : '_Snip';
  const seqTag = seq && seq > 1 ? `_${seq}` : '';
  return `${base}${roleTag}${pageTag}${seqTag}`;
}

function ensureUniqueSnipFilename(desiredBase: string, existingSnips: UploadedEngineeringDoc[]): string {
  const clean = desiredBase.replace(/\.png$/i, '').trim() || `Snip_${Date.now()}`;
  const existingNames = new Set(existingSnips.map((s) => s.name.toLowerCase()));
  if (!existingNames.has(`${clean.toLowerCase()}.png`)) {
    return `${clean}.png`;
  }
  let counter = 2;
  while (existingNames.has(`${clean.toLowerCase()}_${counter}.png`)) {
    counter++;
  }
  return `${clean}_${counter}.png`;
}

function incrementSuggestedBase(base: string): string {
  const clean = base.replace(/\.png$/i, '').trim();
  const match = clean.match(/^(.*)_(\d+)$/);
  if (match) {
    return `${match[1]}_${Number(match[2]) + 1}`;
  }
  return `${clean}_2`;
}

export const DocumentSnipperModal: React.FC<DocumentSnipperModalProps> = ({
  isOpen,
  documents,
  savedSnips = [],
  initialDocId,
  initialCategory,
  initialSnipName,
  mode,
  slides = [],
  activeSlideIndex = 0,
  onClose,
  onSaveSnip,
  onUpdateSnip,
  onDeleteSnip,
  onAttachExistingSnip,
}) => {
  const [localSources, setLocalSources] = useState<UploadedEngineeringDoc[]>([]);
  const [selectedDocId, setSelectedDocId] = useState<string>('');
  const [pageNum, setPageNum] = useState(1);
  const [totalPages, setTotalPages] = useState(1);
  const [pdfReadySeq, setPdfReadySeq] = useState(0);
  const [isRendering, setIsRendering] = useState(false);
  const [renderError, setRenderError] = useState<string | null>(null);

  const [canvasDims, setCanvasDims] = useState<{ w: number; h: number }>({ w: 0, h: 0 });
  const [selection, setSelection] = useState<PixelRect | null>(null);
  const [dragStart, setDragStart] = useState<{ x: number; y: number } | null>(null);
  const [croppedPreviewUrl, setCroppedPreviewUrl] = useState<string>('');
  const [activeSnipId, setActiveSnipId] = useState<string | null>(null);
  const [activeTagSuffix, setActiveTagSuffix] = useState<string | undefined>(undefined);

  const [snipName, setSnipName] = useState('');
  const [snipCategory, setSnipCategory] = useState<DocCategory>('bha_bit');
  const [targetSlideChoice, setTargetSlideChoice] = useState<number | 'library'>(0);
  const [sessionSavedCount, setSessionSavedCount] = useState(0);
  const [savedNotice, setSavedNotice] = useState<string | null>(null);

  const wasOpenRef = useRef(false);
  const namePatchTimerRef = useRef<number | null>(null);
  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const pdfDocRef = useRef<pdfjsLib.PDFDocumentProxy | null>(null);
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const snippableDocs = useMemo(() => {
    const combined = [...documents, ...localSources];
    const seen = new Set<string>();
    return combined.filter((d) => {
      if (seen.has(d.id)) return false;
      seen.add(d.id);
      if (d.isSnip) return false;
      return (d.isPdf && Boolean(d.base64Data)) || (d.isImage && Boolean(d.previewUrl || d.base64Data));
    });
  }, [documents, localSources]);

  const activeDoc = useMemo(
    () => snippableDocs.find((d) => d.id === selectedDocId) || snippableDocs[0],
    [snippableDocs, selectedDocId]
  );

  // Merge persistent savedSnips + any snips already inside documents for the tray
  const allSavedSnips = useMemo(() => {
    const map = new Map<string, UploadedEngineeringDoc>();
    for (const s of savedSnips) {
      if (s.isImage) map.set(s.id, s);
    }
    for (const d of documents) {
      if (d.isSnip && d.isImage && !map.has(d.id)) {
        map.set(d.id, d);
      }
    }
    return Array.from(map.values());
  }, [savedSnips, documents]);

  const eligibleTargetSlides = useMemo(
    () =>
      slides
        .map((s, idx) => ({ slide: s, idx }))
        .filter(({ slide }) => slide.layout !== 'title' && slide.layout !== 'closing'),
    [slides]
  );

  // Initialize ONLY when modal transitions from closed -> open (prevents resetting page/doc after each multi-snip save)
  useEffect(() => {
    if (!isOpen) {
      wasOpenRef.current = false;
      return;
    }
    if (wasOpenRef.current) return;
    wasOpenRef.current = true;

    const preferred =
      (initialDocId && snippableDocs.find((d) => d.id === initialDocId)) || snippableDocs[0];
    setSelectedDocId(preferred?.id || '');
    setPageNum(1);
    setSelection(null);
    setCroppedPreviewUrl('');
    setActiveSnipId(null);
    setActiveTagSuffix(undefined);
    setRenderError(null);
    setSessionSavedCount(0);
    setSavedNotice(null);

    if (initialCategory) {
      setSnipCategory(initialCategory);
    } else if (preferred) {
      setSnipCategory(preferred.category);
    }

    if (initialSnipName) {
      setSnipName(initialSnipName);
    } else {
      setSnipName(buildDefaultSnipName(preferred, 1));
    }

    if (mode === 'studio') {
      const activeIsEligible = eligibleTargetSlides.some((e) => e.idx === activeSlideIndex);
      setTargetSlideChoice(
        activeIsEligible
          ? activeSlideIndex
          : eligibleTargetSlides[0]?.idx ?? 'library'
      );
    } else {
      setTargetSlideChoice('library');
    }
  }, [
    isOpen,
    initialDocId,
    initialCategory,
    initialSnipName,
    snippableDocs,
    mode,
    activeSlideIndex,
    eligibleTargetSlides,
  ]);

  const handleSelectSourceDoc = (doc: UploadedEngineeringDoc) => {
    setSelectedDocId(doc.id);
    setPageNum(1);
    setSelection(null);
    setCroppedPreviewUrl('');
    setActiveSnipId(null);
    setActiveTagSuffix(undefined);
    setRenderError(null);
    setSnipCategory(doc.category);
    setSnipName(buildDefaultSnipName(doc, 1));
  };

  // Load PDF document proxy when activeDoc changes
  useEffect(() => {
    if (!isOpen || !activeDoc) {
      pdfDocRef.current = null;
      return;
    }

    let cancelled = false;
    let loadingTask: pdfjsLib.PDFDocumentLoadingTask | null = null;
    setRenderError(null);

    async function loadSource() {
      if (!activeDoc) return;
      if (activeDoc.isPdf && activeDoc.base64Data) {
        setIsRendering(true);
        try {
          const bytes = decodeBase64ToBytes(activeDoc.base64Data);
          loadingTask = pdfjsLib.getDocument({ data: bytes });
          const pdf = await loadingTask.promise;
          if (cancelled) {
            void pdf.cleanup();
            return;
          }
          pdfDocRef.current = pdf;
          setTotalPages(pdf.numPages);
          setPageNum(1);
          setPdfReadySeq((n) => n + 1);
        } catch (err) {
          if (!cancelled) {
            setRenderError((err as Error).message || 'Could not parse PDF document.');
            setIsRendering(false);
          }
        }
      } else {
        pdfDocRef.current = null;
        setTotalPages(1);
        setPageNum(1);
        setPdfReadySeq((n) => n + 1);
      }
    }

    void loadSource();
    return () => {
      cancelled = true;
      if (loadingTask) {
        void loadingTask.destroy();
      }
      if (pdfDocRef.current) {
        void pdfDocRef.current.cleanup();
        pdfDocRef.current = null;
      }
    };
  }, [isOpen, activeDoc?.id]);

  // Render active page or image onto canvas
  useEffect(() => {
    if (!isOpen || !activeDoc) return;
    let cancelled = false;

    async function renderSurface() {
      const canvas = canvasRef.current;
      if (!canvas || !activeDoc) return;
      const ctx = canvas.getContext('2d');
      if (!ctx) return;

      setIsRendering(true);
      setRenderError(null);
      setSelection(null);
      setCroppedPreviewUrl('');
      setActiveSnipId(null);

      try {
        if (activeDoc.isPdf) {
          const pdf = pdfDocRef.current;
          if (!pdf) return;
          const clampedPage = Math.max(1, Math.min(pageNum, pdf.numPages));
          const page = await pdf.getPage(clampedPage);
          if (cancelled) return;

          const baseViewport = page.getViewport({ scale: 1 });
          const targetScale = Math.min(2.2, Math.max(1.3, 1800 / Math.max(baseViewport.width, 600)));
          const viewport = page.getViewport({ scale: targetScale });

          canvas.width = Math.round(viewport.width);
          canvas.height = Math.round(viewport.height);
          ctx.fillStyle = '#FFFFFF';
          ctx.fillRect(0, 0, canvas.width, canvas.height);

          await page.render({ canvasContext: ctx, viewport, canvas }).promise;
          if (!cancelled) {
            setCanvasDims({ w: canvas.width, h: canvas.height });
          }
        } else if (activeDoc.isImage) {
          const src =
            activeDoc.previewUrl ||
            (activeDoc.base64Data
              ? activeDoc.base64Data.startsWith('data:')
                ? activeDoc.base64Data
                : `data:${activeDoc.mimeType || 'image/png'};base64,${activeDoc.base64Data}`
              : '');
          if (!src) throw new Error('Image source has no preview data.');

          await new Promise<void>((resolve, reject) => {
            const img = new Image();
            img.onload = () => {
              if (cancelled) {
                resolve();
                return;
              }
              canvas.width = img.naturalWidth || 1200;
              canvas.height = img.naturalHeight || 800;
              ctx.fillStyle = '#FFFFFF';
              ctx.fillRect(0, 0, canvas.width, canvas.height);
              ctx.drawImage(img, 0, 0);
              setCanvasDims({ w: canvas.width, h: canvas.height });
              resolve();
            };
            img.onerror = () => reject(new Error('Failed to decode image file.'));
            img.src = src;
          });
        }
      } catch (err) {
        if (!cancelled) {
          setRenderError((err as Error).message || 'Could not render document page.');
        }
      } finally {
        if (!cancelled) {
          setIsRendering(false);
        }
      }
    }

    void renderSurface();
    return () => {
      cancelled = true;
    };
  }, [isOpen, activeDoc?.id, pageNum, pdfReadySeq]);

  const computeCroppedDataUrl = (rect: PixelRect): string => {
    const canvas = canvasRef.current;
    if (!canvas || rect.w < 10 || rect.h < 10) return '';

    const sx = Math.max(0, Math.min(canvas.width - 1, Math.round(rect.x)));
    const sy = Math.max(0, Math.min(canvas.height - 1, Math.round(rect.y)));
    const sw = Math.max(10, Math.min(canvas.width - sx, Math.round(rect.w)));
    const sh = Math.max(10, Math.min(canvas.height - sy, Math.round(rect.h)));

    const offscreen = document.createElement('canvas');
    offscreen.width = sw;
    offscreen.height = sh;
    const octx = offscreen.getContext('2d');
    if (!octx) return '';
    octx.fillStyle = '#FFFFFF';
    octx.fillRect(0, 0, sw, sh);
    octx.drawImage(canvas, sx, sy, sw, sh, 0, 0, sw, sh);
    return offscreen.toDataURL('image/png');
  };

  const getCanvasPoint = (e: React.PointerEvent<HTMLDivElement>): { x: number; y: number } | null => {
    const canvas = canvasRef.current;
    if (!canvas || canvas.width === 0 || canvas.height === 0) return null;
    const rect = canvas.getBoundingClientRect();
    if (rect.width === 0 || rect.height === 0) return null;
    const x = Math.max(0, Math.min(canvas.width, ((e.clientX - rect.left) / rect.width) * canvas.width));
    const y = Math.max(0, Math.min(canvas.height, ((e.clientY - rect.top) / rect.height) * canvas.height));
    return { x, y };
  };

  const createAndAutoSaveSnip = (croppedUrl: string) => {
    if (!croppedUrl || !activeDoc) return;
    const rawDesired = activeSnipId
      ? incrementSuggestedBase(snipName.trim() || buildDefaultSnipName(activeDoc, pageNum, activeTagSuffix))
      : snipName.trim() || buildDefaultSnipName(activeDoc, pageNum, activeTagSuffix);
    const desiredBase = rawDesired.replace(/\.png$/i, '');
    const finalName = ensureUniqueSnipFilename(desiredBase, allSavedSnips);
    const base64Data = croppedUrl.includes(',') ? croppedUrl.split(',')[1] : croppedUrl;

    const snipDoc: UploadedEngineeringDoc = {
      id: `snip-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      name: finalName,
      category: snipCategory,
      mimeType: 'image/png',
      size: Math.round((base64Data.length * 3) / 4),
      isImage: true,
      isPdf: false,
      base64Data,
      previewUrl: croppedUrl,
      isSnip: true,
      sourceDocName: activeDoc.name,
      sourcePage: activeDoc.isPdf ? pageNum : undefined,
    };

    const resolvedSlideIdx =
      mode === 'studio' && typeof targetSlideChoice === 'number'
        ? targetSlideChoice
        : undefined;

    onSaveSnip(snipDoc, resolvedSlideIdx);
    setActiveSnipId(snipDoc.id);
    setCroppedPreviewUrl(croppedUrl);
    setSelection(null);
    setSessionSavedCount((c) => c + 1);
    setSnipName(finalName.replace(/\.png$/i, ''));
    setSavedNotice(
      resolvedSlideIdx !== undefined
        ? `Auto-saved "${finalName}" & attached to Slide ${resolvedSlideIdx + 1}. Drag another region anytime.`
        : `Auto-saved "${finalName}" to Snip Library. Drag another region or switch pages.`
    );
  };

  const handlePointerDown = (e: React.PointerEvent<HTMLDivElement>) => {
    if (isRendering || !canvasDims.w) return;
    const pt = getCanvasPoint(e);
    if (!pt) return;
    e.currentTarget.setPointerCapture(e.pointerId);
    setDragStart(pt);
    setSelection({ x: pt.x, y: pt.y, w: 0, h: 0 });
    setSavedNotice(null);
  };

  const handlePointerMove = (e: React.PointerEvent<HTMLDivElement>) => {
    if (!dragStart) return;
    const pt = getCanvasPoint(e);
    if (!pt) return;
    const next: PixelRect = {
      x: Math.min(dragStart.x, pt.x),
      y: Math.min(dragStart.y, pt.y),
      w: Math.abs(pt.x - dragStart.x),
      h: Math.abs(pt.y - dragStart.y),
    };
    setSelection(next);
  };

  const handlePointerUp = (e: React.PointerEvent<HTMLDivElement>) => {
    if (!dragStart) return;
    const endPt = getCanvasPoint(e);
    const finalRect: PixelRect | null = endPt
      ? {
          x: Math.min(dragStart.x, endPt.x),
          y: Math.min(dragStart.y, endPt.y),
          w: Math.abs(endPt.x - dragStart.x),
          h: Math.abs(endPt.y - dragStart.y),
        }
      : selection;
    setDragStart(null);
    if (finalRect && finalRect.w >= 16 && finalRect.h >= 16) {
      const croppedUrl = computeCroppedDataUrl(finalRect);
      if (croppedUrl) {
        createAndAutoSaveSnip(croppedUrl);
        return;
      }
    }
    setSelection(null);
  };

  const handleSnipWholePage = () => {
    if (!canvasDims.w || !canvasDims.h) return;
    const fullRect: PixelRect = { x: 0, y: 0, w: canvasDims.w, h: canvasDims.h };
    const croppedUrl = computeCroppedDataUrl(fullRect);
    if (croppedUrl) {
      createAndAutoSaveSnip(croppedUrl);
    }
  };

  const handleUploadLocalFile = async (files: FileList | null) => {
    if (!files || files.length === 0) return;
    const file = files[0];
    const mime = file.type || '';
    const lower = file.name.toLowerCase();
    const isPdf = mime === 'application/pdf' || lower.endsWith('.pdf');
    const isImage =
      mime.startsWith('image/') ||
      lower.endsWith('.png') ||
      lower.endsWith('.jpg') ||
      lower.endsWith('.jpeg') ||
      lower.endsWith('.webp');

    if (!isPdf && !isImage) {
      setRenderError('Please choose a PDF or image file (PNG/JPG/WebP) to snip.');
      return;
    }

    const dataUrl = await new Promise<string>((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result || ''));
      reader.onerror = () => reject(new Error('Failed to read selected file.'));
      reader.readAsDataURL(file);
    });
    const base64Data = dataUrl.includes(',') ? dataUrl.split(',')[1] : dataUrl;
    const newDoc: UploadedEngineeringDoc = {
      id: `snip-src-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      name: file.name,
      category: snipCategory,
      mimeType: mime || (isPdf ? 'application/pdf' : 'image/png'),
      size: file.size,
      isImage,
      isPdf,
      base64Data,
      previewUrl: isImage ? dataUrl : undefined,
    };
    setLocalSources((prev) => [...prev, newDoc]);
    handleSelectSourceDoc(newDoc);
  };

  const handleRenameSnipChange = (nextVal: string) => {
    setSnipName(nextVal);
    if (!activeSnipId || !onUpdateSnip) return;
    if (namePatchTimerRef.current) {
      window.clearTimeout(namePatchTimerRef.current);
    }
    const targetId = activeSnipId;
    namePatchTimerRef.current = window.setTimeout(() => {
      if (nextVal.trim()) {
        onUpdateSnip(targetId, { name: nextVal.trim() });
      }
    }, 250);
  };

  const handleCategoryChange = (nextCat: DocCategory) => {
    setSnipCategory(nextCat);
    if (activeSnipId && onUpdateSnip) {
      onUpdateSnip(activeSnipId, { category: nextCat });
      setSavedNotice('Updated saved snip discipline.');
    }
  };

  const handleDiscardActiveSnip = () => {
    if (activeSnipId && onDeleteSnip) {
      onDeleteSnip(activeSnipId);
      setSessionSavedCount((c) => Math.max(0, c - 1));
      setSavedNotice('Removed last snip. Drag a new region when ready.');
    }
    setActiveSnipId(null);
    setCroppedPreviewUrl('');
    setSelection(null);
  };

  if (!isOpen) return null;

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/70 backdrop-blur-[1px] flex items-center justify-center p-4"
      role="dialog"
      aria-modal="true"
      aria-label="Engineering Document Snipper"
    >
      <div className="bg-white border border-slate-200 rounded-lg shadow-2xl w-full max-w-[1360px] h-[92vh] flex flex-col overflow-hidden">
        {/* Modal Header */}
        <div className="px-5 py-3 border-b border-slate-200 bg-slate-50 flex items-center justify-between gap-4 shrink-0">
          <div className="flex items-center gap-2.5 min-w-0">
            <Scissors className="w-4 h-4 text-blue-700 shrink-0" />
            <div className="min-w-0">
              <h2 className="text-sm font-bold text-slate-900 truncate">
                Snip Engineering Visuals (Multi-Snip Capture · Auto-Saved)
              </h2>
              <p className="text-xs text-slate-500 truncate">
                Capture one or more BHA diagrams, A4 plots, or analysis charts. Every snip is saved immediately as you create it.
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            {sessionSavedCount > 0 && (
              <span className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-emerald-800 bg-emerald-50 border border-emerald-200 rounded tabular-nums">
                <Check className="w-3 h-3" />
                {sessionSavedCount} {sessionSavedCount === 1 ? 'snip' : 'snips'} saved
              </span>
            )}
            <input
              ref={fileInputRef}
              type="file"
              accept=".pdf,.png,.jpg,.jpeg,.webp"
              className="hidden"
              onChange={(e) => {
                void handleUploadLocalFile(e.target.files);
                e.target.value = '';
              }}
            />
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded hover:bg-slate-50 cursor-pointer"
            >
              <Upload className="w-3.5 h-3.5" />
              <span>Load PDF / Image</span>
            </button>
            <button
              type="button"
              onClick={onClose}
              aria-label="Close snipper"
              className="p-1.5 text-slate-500 hover:text-slate-800 hover:bg-slate-200/70 rounded cursor-pointer"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        {/* Body */}
        <div className="flex-1 min-h-0 grid grid-cols-1 lg:grid-cols-12">
          {/* Left Source Picker + Canvas Viewport */}
          <div className="lg:col-span-8 flex flex-col min-h-0 border-r border-slate-200 bg-slate-100">
            {/* Source & Page Controls Bar */}
            <div className="px-4 py-2.5 bg-white border-b border-slate-200 flex flex-wrap items-center justify-between gap-3 shrink-0">
              <div className="flex items-center gap-2 min-w-0 flex-1">
                <span className="text-xs font-semibold text-slate-600 shrink-0">Source File:</span>
                {snippableDocs.length > 0 ? (
                  <select
                    aria-label="Select source document to snip"
                    value={activeDoc?.id || ''}
                    onChange={(e) => {
                      const found = snippableDocs.find((d) => d.id === e.target.value);
                      if (found) handleSelectSourceDoc(found);
                    }}
                    className="text-xs border border-slate-300 rounded px-2.5 py-1.5 bg-white text-slate-800 max-w-[320px] truncate focus:outline-none focus:border-blue-700"
                  >
                    {snippableDocs.map((d) => (
                      <option key={d.id} value={d.id}>
                        {d.isPdf ? '[PDF]' : '[IMG]'} {d.name}
                      </option>
                    ))}
                  </select>
                ) : (
                  <span className="text-xs text-slate-500">No PDF or image loaded yet</span>
                )}
              </div>

              <div className="flex items-center gap-2 shrink-0">
                {activeDoc?.isPdf && (
                  <div className="flex items-center gap-1 border border-slate-200 rounded px-1.5 py-0.5 bg-slate-50">
                    <button
                      type="button"
                      disabled={pageNum <= 1 || isRendering}
                      onClick={() => {
                        const next = Math.max(1, pageNum - 1);
                        setPageNum(next);
                        setActiveSnipId(null);
                        setSnipName(buildDefaultSnipName(activeDoc, next, activeTagSuffix));
                      }}
                      className="p-1 text-slate-600 hover:text-slate-900 disabled:opacity-40 cursor-pointer"
                      aria-label="Previous PDF page"
                    >
                      <ChevronLeft className="w-3.5 h-3.5" />
                    </button>
                    <span className="text-xs font-mono tabular-nums text-slate-700 px-1.5">
                      Page {pageNum} / {totalPages}
                    </span>
                    <button
                      type="button"
                      disabled={pageNum >= totalPages || isRendering}
                      onClick={() => {
                        const next = Math.min(totalPages, pageNum + 1);
                        setPageNum(next);
                        setActiveSnipId(null);
                        setSnipName(buildDefaultSnipName(activeDoc, next, activeTagSuffix));
                      }}
                      className="p-1 text-slate-600 hover:text-slate-900 disabled:opacity-40 cursor-pointer"
                      aria-label="Next PDF page"
                    >
                      <ChevronRight className="w-3.5 h-3.5" />
                    </button>
                  </div>
                )}

                <button
                  type="button"
                  disabled={!canvasDims.w || isRendering}
                  onClick={handleSnipWholePage}
                  className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded hover:bg-slate-50 disabled:opacity-40 cursor-pointer"
                >
                  <Maximize2 className="w-3.5 h-3.5" />
                  <span>Snip Full Page</span>
                </button>
              </div>
            </div>

            {/* Scrollable Interactive Canvas Area */}
            <div className="flex-1 min-h-0 overflow-auto p-5 flex items-start justify-center">
              {snippableDocs.length === 0 ? (
                <div className="my-auto bg-white border border-slate-200 rounded-md p-8 text-center max-w-md">
                  <div className="mx-auto w-10 h-10 rounded-md bg-slate-100 flex items-center justify-center mb-3">
                    <Crop className="w-5 h-5 text-slate-600" />
                  </div>
                  <h3 className="text-sm font-semibold text-slate-900">
                    Load a PDF Report or Image to Snip
                  </h3>
                  <p className="mt-1.5 text-xs text-slate-500">
                    {mode === 'studio'
                      ? 'Saved DWOP records store text & embedded images; load a source PDF/image here to capture multiple snips and embed them across slides.'
                      : 'Upload a PDF or image file first, then drag selection boxes over the BHAs, A4 plots, or engineering charts you want to save.'}
                  </p>
                  <button
                    type="button"
                    onClick={() => fileInputRef.current?.click()}
                    className="mt-4 inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded cursor-pointer"
                  >
                    <Upload className="w-3.5 h-3.5" />
                    <span>Select PDF or Image</span>
                  </button>
                </div>
              ) : renderError ? (
                <div className="my-auto p-4 bg-red-50 border border-red-200 rounded text-xs text-red-700 max-w-md">
                  {renderError}
                </div>
              ) : (
                <div
                  onPointerDown={handlePointerDown}
                  onPointerMove={handlePointerMove}
                  onPointerUp={handlePointerUp}
                  className="relative inline-block shadow-md border border-slate-300 bg-white select-none cursor-crosshair overflow-hidden"
                >
                  <canvas
                    ref={canvasRef}
                    className="block max-w-full max-h-[70vh] w-auto h-auto"
                  />

                  {isRendering && (
                    <div className="absolute inset-0 bg-white/80 flex items-center justify-center gap-2 text-xs font-medium text-slate-700">
                      <Loader2 className="w-4 h-4 animate-spin text-blue-700" />
                      <span>Rendering high-DPI page...</span>
                    </div>
                  )}

                  {selection && canvasDims.w > 0 && canvasDims.h > 0 && selection.w > 2 && selection.h > 2 && (
                    <div
                      style={{
                        left: `${(selection.x / canvasDims.w) * 100}%`,
                        top: `${(selection.y / canvasDims.h) * 100}%`,
                        width: `${(selection.w / canvasDims.w) * 100}%`,
                        height: `${(selection.h / canvasDims.h) * 100}%`,
                        boxShadow: '0 0 0 9999px rgba(15, 23, 42, 0.38)',
                      }}
                      className="absolute border-2 border-blue-600 pointer-events-none"
                    >
                      <div className="absolute -top-6 left-0 bg-blue-700 text-white text-[10px] font-mono tabular-nums px-1.5 py-0.5 rounded-xs whitespace-nowrap">
                        {Math.round(selection.w)} × {Math.round(selection.h)} px
                      </div>
                    </div>
                  )}
                </div>
              )}
            </div>
          </div>

          {/* Right Configuration, Cropped Preview & Persistent Saved Snips Tray */}
          <div className="lg:col-span-4 bg-white p-4 flex flex-col justify-between min-h-0 overflow-hidden gap-3">
            <div className="flex-1 min-h-0 overflow-y-auto pr-1 space-y-3.5">
              {savedNotice && (
                <div className="px-3 py-2 bg-emerald-50 border border-emerald-200 rounded text-xs text-emerald-900 flex items-start gap-2">
                  <Check className="w-3.5 h-3.5 text-emerald-700 shrink-0 mt-0.5" />
                  <span>{savedNotice}</span>
                </div>
              )}

              <div>
                <div className="flex items-center justify-between">
                  <h3 className="text-xs font-bold text-slate-900 uppercase tracking-wide">
                    {activeSnipId ? 'Last Auto-Saved Snip' : 'Snip Preview'}
                  </h3>
                  {activeSnipId && onDeleteSnip && (
                    <button
                      type="button"
                      onClick={handleDiscardActiveSnip}
                      className="inline-flex items-center gap-1 text-[11px] font-medium text-red-600 hover:text-red-800 cursor-pointer"
                    >
                      <RotateCcw className="w-3 h-3" />
                      <span>Discard & Redo</span>
                    </button>
                  )}
                </div>
                <div className="mt-1.5 h-36 border border-slate-200 rounded bg-slate-50 flex items-center justify-center p-2 overflow-hidden">
                  {croppedPreviewUrl ? (
                    <img
                      src={croppedPreviewUrl}
                      alt="Snip preview"
                      className="max-w-full max-h-full object-contain"
                    />
                  ) : (
                    <div className="text-center px-4">
                      <Crop className="w-5 h-5 text-slate-400 mx-auto mb-1" />
                      <p className="text-xs text-slate-500">
                        Click and drag across the document on the left — each snip saves automatically on release.
                      </p>
                    </div>
                  )}
                </div>
                {activeDoc && (
                  <div className="mt-1 flex items-center gap-1.5 text-[11px] text-slate-500">
                    {activeDoc.isPdf ? (
                      <FileText className="w-3.5 h-3.5 shrink-0" />
                    ) : (
                      <ImageIcon className="w-3.5 h-3.5 shrink-0" />
                    )}
                    <span className="truncate">
                      Source: {activeDoc.name}
                      {activeDoc.isPdf ? ` (Page ${pageNum})` : ''}
                    </span>
                  </div>
                )}
              </div>

              <div>
                <span className="block text-xs font-medium text-slate-700 mb-1">
                  Quick Engineering Tag
                </span>
                <div className="flex flex-wrap gap-1.5">
                  {SNIP_ROLE_PRESETS.map((preset) => (
                    <button
                      key={preset.label}
                      type="button"
                      onClick={() => {
                        setActiveTagSuffix(preset.suffix);
                        setSnipCategory(preset.category);
                        const suggested = buildDefaultSnipName(activeDoc, pageNum, preset.suffix);
                        const uniqueBase = ensureUniqueSnipFilename(suggested, allSavedSnips).replace(/\.png$/i, '');
                        setSnipName(uniqueBase);
                        if (activeSnipId && onUpdateSnip) {
                          onUpdateSnip(activeSnipId, {
                            name: uniqueBase,
                            category: preset.category,
                          });
                          setSavedNotice(`Updated snip tag to ${preset.label}.`);
                        }
                      }}
                      className={`px-2 py-1 text-[11px] font-medium rounded border transition-colors cursor-pointer ${
                        snipCategory === preset.category && snipName.includes(preset.suffix)
                          ? 'bg-blue-50 border-blue-600 text-blue-800'
                          : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-50'
                      }`}
                    >
                      {preset.label}
                    </button>
                  ))}
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-1 gap-2.5">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Snip Name
                  </label>
                  <input
                    type="text"
                    value={snipName}
                    onChange={(e) => handleRenameSnipChange(e.target.value)}
                    placeholder="e.g. 12_25_AutoTrak_BHA_Snip"
                    className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded focus:outline-none focus:border-blue-700"
                  />
                </div>

                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Engineering Discipline
                  </label>
                  <select
                    value={snipCategory}
                    onChange={(e) => handleCategoryChange(e.target.value as DocCategory)}
                    className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded bg-white focus:outline-none focus:border-blue-700"
                  >
                    {(Object.keys(DOC_CATEGORY_META) as DocCategory[]).map((cat) => (
                      <option key={cat} value={cat}>
                        {DOC_CATEGORY_META[cat].label}
                      </option>
                    ))}
                  </select>
                </div>

                {mode === 'studio' && eligibleTargetSlides.length > 0 && (
                  <div>
                    <label className="block text-xs font-medium text-slate-700 mb-1">
                      Assign Snip to Slide
                    </label>
                    <select
                      value={targetSlideChoice}
                      onChange={(e) => {
                        const val = e.target.value;
                        const nextChoice = val === 'library' ? 'library' : Number(val);
                        setTargetSlideChoice(nextChoice);
                        if (
                          typeof nextChoice === 'number' &&
                          activeSnipId &&
                          onAttachExistingSnip
                        ) {
                          const currentSnip = allSavedSnips.find((s) => s.id === activeSnipId);
                          if (currentSnip) {
                            onAttachExistingSnip(currentSnip, nextChoice);
                            setSavedNotice(
                              `Attached "${currentSnip.name}" to Slide ${nextChoice + 1}.`
                            );
                          }
                        }
                      }}
                      className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded bg-white focus:outline-none focus:border-blue-700"
                    >
                      {eligibleTargetSlides.map(({ slide, idx }) => (
                        <option key={slide.id} value={idx}>
                          Slide {idx + 1}: {slide.title}
                        </option>
                      ))}
                      <option value="library">Save to Snip Library Only (Attach Later)</option>
                    </select>
                  </div>
                )}
              </div>

              {/* Saved Snips Library Tray */}
              <div className="pt-2 border-t border-slate-200">
                <div className="flex items-center justify-between mb-1.5">
                  <span className="text-xs font-bold text-slate-900 uppercase tracking-wide">
                    Saved Snips
                  </span>
                  <span className="text-[11px] font-mono tabular-nums text-slate-500">
                    {allSavedSnips.length} stored
                  </span>
                </div>

                {allSavedSnips.length === 0 ? (
                  <p className="text-[11px] text-slate-400">
                    Snips you save appear here immediately and remain saved across sessions.
                  </p>
                ) : (
                  <div className="space-y-1.5 max-h-40 overflow-y-auto pr-0.5">
                    {allSavedSnips.map((s) => {
                      const imgSrc =
                        s.previewUrl ||
                        (s.base64Data
                          ? s.base64Data.startsWith('data:')
                            ? s.base64Data
                            : `data:${s.mimeType || 'image/png'};base64,${s.base64Data}`
                          : '');
                      const isActiveSnip = s.id === activeSnipId;
                      return (
                        <div
                          key={s.id}
                          onClick={() => {
                            setActiveSnipId(s.id);
                            setCroppedPreviewUrl(imgSrc);
                            setSnipName(s.name.replace(/\.png$/i, ''));
                            setSnipCategory(s.category);
                            setSavedNotice(null);
                          }}
                          className={`flex items-center gap-2 p-1.5 border rounded cursor-pointer transition-colors ${
                            isActiveSnip
                              ? 'border-blue-500 bg-blue-50/70'
                              : 'border-slate-200 bg-slate-50/70 hover:bg-slate-100/70'
                          }`}
                        >
                          <img
                            src={imgSrc}
                            alt={s.name}
                            className="w-11 h-8 object-contain bg-white border border-slate-200 rounded-xs shrink-0"
                          />
                          <div className="min-w-0 flex-1">
                            <div className="text-[11px] font-semibold text-slate-900 truncate">
                              {s.name}
                            </div>
                            <div className="text-[10px] text-slate-500 truncate">
                              {DOC_CATEGORY_META[s.category]?.shortLabel || s.category}
                              {s.sourcePage ? ` · p.${s.sourcePage}` : ''}
                            </div>
                          </div>
                          {mode === 'studio' &&
                            typeof targetSlideChoice === 'number' &&
                            onAttachExistingSnip && (
                              <button
                                type="button"
                                onClick={(e) => {
                                  e.stopPropagation();
                                  onAttachExistingSnip(s, targetSlideChoice);
                                  setSavedNotice(
                                    `Attached "${s.name}" to Slide ${targetSlideChoice + 1}.`
                                  );
                                }}
                                title={`Embed onto Slide ${targetSlideChoice + 1}`}
                                className="px-2 py-1 text-[10px] font-semibold text-blue-700 bg-white border border-blue-200 hover:bg-blue-50 rounded shrink-0 cursor-pointer"
                              >
                                Embed
                              </button>
                            )}
                          {onDeleteSnip && (
                            <button
                              type="button"
                              onClick={(e) => {
                                e.stopPropagation();
                                onDeleteSnip(s.id);
                                if (s.id === activeSnipId) {
                                  setActiveSnipId(null);
                                  setCroppedPreviewUrl('');
                                }
                              }}
                              aria-label={`Delete ${s.name}`}
                              className="p-1 text-slate-400 hover:text-red-600 shrink-0 cursor-pointer"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          )}
                        </div>
                      );
                    })}
                  </div>
                )}
              </div>
            </div>

            {/* Footer Action Buttons */}
            <div className="pt-3 border-t border-slate-200 flex items-center justify-between gap-2 shrink-0">
              <span className="text-[11px] text-slate-500">
                Drag another box anytime to capture more snips.
              </span>
              <button
                type="button"
                onClick={onClose}
                className="px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded cursor-pointer whitespace-nowrap"
              >
                {sessionSavedCount > 0 ? `Done (${sessionSavedCount} Saved)` : 'Done'}
              </button>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
