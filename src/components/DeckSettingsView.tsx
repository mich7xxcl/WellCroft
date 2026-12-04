import React, { useRef, useState } from 'react';
import { Trash2, Upload } from 'lucide-react';
import type {
  CompanyPptxTemplate,
  DeckTheme,
  DwopProjectSettings,
  TemplateLogoPosition,
} from '../types/dwop';

interface DeckSettingsViewProps {
  settings: DwopProjectSettings;
  onUpdateSettings: (partial: Partial<DwopProjectSettings>) => void;
  onUploadCompanyTemplate: (file: File) => Promise<void>;
  onClearCompanyTemplate: () => void;
}

const THEME_OPTIONS: {
  key: Exclude<DeckTheme, 'company_template'>;
  name: string;
  description: string;
  swatchPrimary: string;
  swatchAccent: string;
}[] = [
  {
    key: 'executive_navy',
    name: 'Executive Navy & Slate',
    description: 'High-contrast dark navy cover, crisp white technical slides, cobalt highlights.',
    swatchPrimary: '#0F172A',
    swatchAccent: '#1D4ED8',
  },
  {
    key: 'technical_blueprint',
    name: 'Technical Blueprint Light',
    description: 'Deep marine cyan header bar with ice-blue takeaway banners for engineering schematics.',
    swatchPrimary: '#0C4A6E',
    swatchAccent: '#0284C7',
  },
  {
    key: 'offshore_charcoal',
    name: 'Offshore Amber & Charcoal',
    description: 'Industrial charcoal cover with safety-amber engineering callouts and neutral grids.',
    swatchPrimary: '#18181B',
    swatchAccent: '#B45309',
  },
];

export const DeckSettingsView: React.FC<DeckSettingsViewProps> = ({
  settings,
  onUpdateSettings,
  onUploadCompanyTemplate,
  onClearCompanyTemplate,
}) => {
  const fileRef = useRef<HTMLInputElement | null>(null);
  const [isParsing, setIsParsing] = useState(false);
  const [parseError, setParseError] = useState<string | null>(null);

  const tpl = settings.companyTemplate;

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    setParseError(null);
    setIsParsing(true);
    try {
      await onUploadCompanyTemplate(file);
    } catch (err) {
      setParseError((err as Error).message || 'Could not parse PowerPoint template.');
    } finally {
      setIsParsing(false);
    }
  };

  const updateTemplate = (patch: Partial<CompanyPptxTemplate>) => {
    if (!tpl) return;
    onUpdateSettings({
      companyTemplate: { ...tpl, ...patch },
    });
  };

  return (
    <div className="max-w-[960px] mx-auto px-6 py-8 space-y-8">
      <div className="border-b border-slate-200 pb-5">
        <h1 className="text-2xl font-bold tracking-tight text-slate-900">
          Master Template & PowerPoint Settings
        </h1>
        <p className="mt-1 text-sm text-slate-600">
          Upload your Master Template (.pptx or .potx) to automatically apply corporate colors, fonts, logos, master backgrounds, and slide dimensions across Slide Studio and `.pptx` export.
        </p>
      </div>

      {/* Master Template Section */}
      <section className="bg-white border border-slate-200 rounded-md p-5 space-y-5">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div>
            <h2 className="text-sm font-semibold text-slate-900">
              01. Master Template (.pptx / .potx)
            </h2>
            <p className="mt-0.5 text-xs text-slate-500">
              Preserves native slide layouts, header/footer graphics, theme palette, heading/body fonts, and corporate logos across every slide.
            </p>
          </div>
          <div className="flex items-center gap-2 shrink-0">
            {tpl && (
              <button
                type="button"
                onClick={onClearCompanyTemplate}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-red-700 bg-red-50 hover:bg-red-100 rounded-md transition-colors cursor-pointer whitespace-nowrap"
              >
                <Trash2 className="w-3.5 h-3.5" />
                <span>Remove Master Template</span>
              </button>
            )}
            <button
              type="button"
              disabled={isParsing}
              onClick={() => fileRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors cursor-pointer whitespace-nowrap"
            >
              <Upload className="w-3.5 h-3.5" />
              <span>{isParsing ? 'Reading Template...' : tpl ? 'Replace Master Template' : 'Upload Master .pptx / .potx'}</span>
            </button>
          </div>
        </div>

        <input
          ref={fileRef}
          type="file"
          accept=".pptx,.potx"
          className="hidden"
          onChange={handleFileChange}
        />

        {parseError && (
          <div className="p-3 bg-red-50 border border-red-200 rounded text-xs text-red-700">
            {parseError}
          </div>
        )}

        {tpl ? (
          <div className="border-t border-slate-200 pt-4 space-y-5">
            <div className="flex flex-wrap items-center justify-between gap-4">
              <div>
                <div className="text-sm font-semibold text-slate-900">{tpl.fileName}</div>
                <div className="text-xs text-slate-500 mt-0.5 tabular-nums">
                  {tpl.slideWidthIn} × {tpl.slideHeightIn} in · Heading: {tpl.fonts.heading} · Body:{' '}
                  {tpl.fonts.body} · {tpl.extractedMedia.length} embedded media asset(s)
                </div>
                {tpl.rawTemplateBase64 && tpl.layoutZones?.headerClearY !== undefined && (
                  <div className="text-[11px] text-emerald-700 font-medium mt-1">
                    Master Template preservation active across all slides
                    {tpl.layoutZones.hasNativeHeaderBanner ? ' · Top header banner protected' : ''}
                    {tpl.layoutZones.hasNativeFooterBanner ? ' · Bottom footer bar protected' : ''}
                  </div>
                )}
              </div>

              <button
                type="button"
                onClick={() => onUpdateSettings({ theme: 'company_template' })}
                className={`px-3 py-1.5 text-xs font-semibold rounded-md border cursor-pointer ${
                  settings.theme === 'company_template'
                    ? 'bg-slate-900 text-white border-slate-900'
                    : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                }`}
              >
                {settings.theme === 'company_template'
                  ? 'Active Master Template'
                  : 'Activate Master Template'}
              </button>
            </div>

            {(!tpl.rawTemplateBase64 || tpl.layoutZones?.headerClearY === undefined) && (
              <div className="p-3 bg-amber-50 border border-amber-200 rounded text-xs text-amber-900 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                <span>
                  This saved Master Template was imported before full layout inheritance and header/footer safe zones were added. Re-upload your `.pptx` file once to keep the original Master Template 100% intact on every slide.
                </span>
                <button
                  type="button"
                  onClick={() => fileRef.current?.click()}
                  className="px-2.5 py-1 text-[11px] font-semibold bg-amber-700 hover:bg-amber-800 text-white rounded shrink-0 cursor-pointer"
                >
                  Re-Upload Master Template
                </button>
              </div>
            )}

            {/* Extracted Master & Layout Slide Backdrops Preview */}
            {(tpl.coverBackdropDataUrl || tpl.contentBackdropDataUrl) && (
              <div>
                <div className="text-xs font-medium text-slate-700 mb-2">
                  Extracted Slide Master & Layout Backdrops (Slides Render Directly On These)
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                  {tpl.coverBackdropDataUrl && (
                    <div className="border border-slate-200 rounded p-2 bg-slate-50">
                      <div className="aspect-video bg-white border border-slate-200 rounded overflow-hidden">
                        <img
                          src={tpl.coverBackdropDataUrl}
                          alt="Extracted Cover Slide Layout"
                          className="w-full h-full object-fill"
                        />
                      </div>
                      <div className="mt-1.5 text-[11px] font-medium text-slate-700">
                        Cover Layout Backdrop
                      </div>
                    </div>
                  )}
                  {tpl.sectionBackdropDataUrl && (
                    <div className="border border-slate-200 rounded p-2 bg-slate-50">
                      <div className="aspect-video bg-white border border-slate-200 rounded overflow-hidden">
                        <img
                          src={tpl.sectionBackdropDataUrl}
                          alt="Extracted Section Divider Layout"
                          className="w-full h-full object-fill"
                        />
                      </div>
                      <div className="mt-1.5 text-[11px] font-medium text-slate-700">
                        Section Divider Backdrop
                      </div>
                    </div>
                  )}
                  {tpl.contentBackdropDataUrl && (
                    <div className="border border-slate-200 rounded p-2 bg-slate-50">
                      <div className="aspect-video bg-white border border-slate-200 rounded overflow-hidden">
                        <img
                          src={tpl.contentBackdropDataUrl}
                          alt="Extracted Content Slide Layout"
                          className="w-full h-full object-fill"
                        />
                      </div>
                      <div className="mt-1.5 text-[11px] font-medium text-slate-700">
                        Content Slide Backdrop
                      </div>
                    </div>
                  )}
                </div>
              </div>
            )}

            {/* Extracted Color Swatches */}
            <div>
              <div className="text-xs font-medium text-slate-700 mb-2">
                Extracted Corporate Color Palette
              </div>
              <div className="grid grid-cols-3 sm:grid-cols-6 gap-2.5">
                {(
                  [
                    ['Cover Bg', tpl.colors.coverBg],
                    ['Header Bar', tpl.colors.headerBarBg],
                    ['Primary Text', tpl.colors.dk1],
                    ['Accent 1', tpl.colors.accent1],
                    ['Accent 2', tpl.colors.accent2],
                    ['Accent 3', tpl.colors.accent3],
                  ] as [string, string][]
                ).map(([label, hex]) => (
                  <div
                    key={label}
                    className="border border-slate-200 rounded p-2 flex items-center gap-2"
                  >
                    <span
                      className="w-5 h-5 rounded-sm border border-slate-200 shrink-0"
                      style={{ backgroundColor: `#${hex}` }}
                    />
                    <div className="min-w-0">
                      <div className="text-[10px] text-slate-500 truncate">{label}</div>
                      <div className="text-[11px] font-mono text-slate-800">#{hex}</div>
                    </div>
                  </div>
                ))}
              </div>
            </div>

            {/* Logo Placement & Extracted Media Picker */}
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1.5">
                  Company Logo Position on Slides
                </label>
                <select
                  value={tpl.logoPositionMode}
                  onChange={(e) =>
                    updateTemplate({
                      logoPositionMode: e.target.value as TemplateLogoPosition,
                    })
                  }
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-md bg-white focus:outline-none focus:border-blue-700"
                >
                  <option value="auto">Auto (Top-Right Header)</option>
                  <option value="top_right">Top-Right Header</option>
                  <option value="top_left">Top-Left Header</option>
                  <option value="bottom_right">Bottom-Right Footer</option>
                  <option value="none">Do Not Place Logo</option>
                </select>
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1.5">
                  Extracted Template Footer Text (Optional Override)
                </label>
                <input
                  type="text"
                  value={tpl.footerText || ''}
                  onChange={(e) => updateTemplate({ footerText: e.target.value })}
                  placeholder="Uses Footer Classification below if blank"
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-md focus:outline-none focus:border-blue-700"
                />
              </div>
            </div>

            {tpl.extractedMedia.length > 0 && (
              <div>
                <div className="text-xs font-medium text-slate-700 mb-2">
                  Extracted Template Images (Assign Logo or Background)
                </div>
                <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
                  {tpl.extractedMedia.map((media) => {
                    const isLogo = tpl.logoDataUrl === media.dataUrl;
                    const isCoverBg = tpl.coverBackgroundDataUrl === media.dataUrl;
                    return (
                      <div
                        key={media.path}
                        className="border border-slate-200 rounded p-2 bg-slate-50 flex flex-col justify-between gap-2"
                      >
                        <div className="h-16 bg-white border border-slate-100 rounded flex items-center justify-center overflow-hidden p-1">
                          <img
                            src={media.dataUrl}
                            alt={media.name}
                            referrerPolicy="no-referrer"
                            className="max-h-full max-w-full object-contain"
                          />
                        </div>
                        <div className="text-[10px] text-slate-500 truncate">
                          {media.name} ({media.widthPx}×{media.heightPx})
                        </div>
                        <div className="flex items-center gap-1.5">
                          <button
                            type="button"
                            onClick={() =>
                              updateTemplate({
                                logoDataUrl: isLogo ? undefined : media.dataUrl,
                              })
                            }
                            className={`flex-1 py-1 text-[10px] font-semibold rounded border cursor-pointer ${
                              isLogo
                                ? 'bg-blue-700 text-white border-blue-700'
                                : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                            }`}
                          >
                            {isLogo ? 'Logo Active' : 'Use as Logo'}
                          </button>
                          <button
                            type="button"
                            onClick={() =>
                              updateTemplate({
                                coverBackgroundDataUrl: isCoverBg ? undefined : media.dataUrl,
                                coverBackdropDataUrl: isCoverBg ? undefined : media.dataUrl,
                              })
                            }
                            className={`flex-1 py-1 text-[10px] font-semibold rounded border cursor-pointer ${
                              isCoverBg
                                ? 'bg-slate-900 text-white border-slate-900'
                                : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                            }`}
                          >
                            {isCoverBg ? 'Cover Bg' : 'Set Cover'}
                          </button>
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            )}
          </div>
        ) : (
          <div className="border border-dashed border-slate-300 rounded-md p-5 text-center text-xs text-slate-500">
            No Master Template uploaded yet. Upload your corporate `.pptx` or `.potx` file above, or choose one of the built-in engineering themes below.
          </div>
        )}
      </section>

      {/* Built-In Themes */}
      <section className="space-y-3">
        <h2 className="text-sm font-semibold text-slate-900">02. Built-In Engineering Themes</h2>
        <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
          {THEME_OPTIONS.map((opt) => {
            const selected = settings.theme === opt.key;
            return (
              <button
                key={opt.key}
                type="button"
                onClick={() => onUpdateSettings({ theme: opt.key })}
                className={`text-left p-4 rounded-md border transition-colors cursor-pointer ${
                  selected
                    ? 'bg-blue-50/50 border-blue-700'
                    : 'bg-white border-slate-200 hover:border-slate-300'
                }`}
              >
                <div className="flex items-center gap-2 mb-3">
                  <span
                    className="w-6 h-4 rounded-sm inline-block"
                    style={{ backgroundColor: opt.swatchPrimary }}
                  />
                  <span
                    className="w-6 h-4 rounded-sm inline-block"
                    style={{ backgroundColor: opt.swatchAccent }}
                  />
                </div>
                <div className="text-sm font-semibold text-slate-900">{opt.name}</div>
                <p className="mt-1 text-xs text-slate-600 leading-relaxed">
                  {opt.description}
                </p>
              </button>
            );
          })}
        </div>
      </section>

      <section className="bg-white border border-slate-200 rounded-md p-5 space-y-4">
        <h2 className="text-sm font-semibold text-slate-900">
          03. Slide Footer & Document Classification
        </h2>
        <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              Footer Classification Label
            </label>
            <input
              type="text"
              value={settings.footerClassification}
              onChange={(e) => onUpdateSettings({ footerClassification: e.target.value })}
              placeholder="Pre-Spud Technical DWOP"
              className="w-full px-3 py-2 text-sm border border-slate-300 rounded-md focus:outline-none focus:border-blue-700"
            />
          </div>
          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              Default Unit System (for New Synthesis)
            </label>
            <select
              value={settings.unitSystem}
              onChange={(e) =>
                onUpdateSettings({
                  unitSystem: e.target.value as DwopProjectSettings['unitSystem'],
                })
              }
              className="w-full px-3 py-2 text-sm border border-slate-300 rounded-md bg-white focus:outline-none focus:border-blue-700"
            >
              <option value="api_field">API Field (ft, ppg, psi, klbf, °/100ft)</option>
              <option value="si_metric">SI Metric (m, SG, bar, kN, °/30m)</option>
              <option value="mixed_offshore">Mixed Offshore (m, SG, psi, klbf, °/30m)</option>
            </select>
          </div>
        </div>
      </section>
    </div>
  );
};
