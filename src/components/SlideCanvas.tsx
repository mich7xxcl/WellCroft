import React from 'react';
import type {
  CompanyPptxTemplate,
  DeckTheme,
  DwopPresentation,
  DwopSlide,
  SlideChartData,
  SlideTable,
  UploadedEngineeringDoc,
} from '../types/dwop';

interface SlideCanvasProps {
  slide: DwopSlide;
  presentation: DwopPresentation;
  uploadedDocs: UploadedEngineeringDoc[];
  theme: DeckTheme;
  footerClassification: string;
  companyTemplate?: CompanyPptxTemplate | null;
}

interface ResolvedSlideColors {
  headerHex: string;
  titleBgHex: string;
  accentHex: string;
  accentSoftHex: string;
  tableHeadHex: string;
  chartLineColors: string[];
  headingFont?: string;
  bodyFont?: string;
}

const BUILTIN_PALETTES: Record<Exclude<DeckTheme, 'company_template'>, ResolvedSlideColors> = {
  executive_navy: {
    headerHex: '#0F172A',
    titleBgHex: '#0F172A',
    accentHex: '#1D4ED8',
    accentSoftHex: '#EFF6FF',
    tableHeadHex: '#0F172A',
    chartLineColors: ['#1D4ED8', '#0284C7', '#D97706', '#DC2626'],
  },
  technical_blueprint: {
    headerHex: '#0C4A6E',
    titleBgHex: '#082F49',
    accentHex: '#0284C7',
    accentSoftHex: '#E0F2FE',
    tableHeadHex: '#0C4A6E',
    chartLineColors: ['#0284C7', '#0F766E', '#D97706', '#DC2626'],
  },
  offshore_charcoal: {
    headerHex: '#18181B',
    titleBgHex: '#18181B',
    accentHex: '#B45309',
    accentSoftHex: '#FEF3C7',
    tableHeadHex: '#27272A',
    chartLineColors: ['#B45309', '#0369A1', '#16A34A', '#DC2626'],
  },
};

function SvgBhaSchematic({
  table,
  accentHex,
}: {
  table?: SlideTable;
  accentHex: string;
}) {
  const rows = table?.rows || [];
  // Component names are usually column 1
  const items = rows.slice(0, 14).map((r) => ({
    num: r[0] || '',
    name: r[1] || r[0] || 'BHA Sub',
  }));

  if (items.length === 0) {
    return (
      <div className="h-full bg-slate-50 border border-slate-200 rounded flex items-center justify-center p-4 text-xs text-slate-400">
        BHA Schematic
      </div>
    );
  }

  return (
    <div className="h-full bg-white border border-slate-200 rounded p-2.5 flex flex-col">
      <div className="text-[10px] font-bold text-slate-700 uppercase tracking-wide mb-1.5 text-center">
        BHA String Schematic
      </div>
      <div className="flex-1 min-h-0 flex flex-col justify-between gap-0.5 overflow-hidden">
        {items.map((item, idx) => {
          const lower = item.name.toLowerCase();
          const isBit = lower.includes('bit');
          const isStab = lower.includes('stab');
          const isRssOrMotor =
            lower.includes('autotrak') || lower.includes('motor') || lower.includes('rss');
          const isMwdLwd =
            lower.includes('ontrak') ||
            lower.includes('lithotrak') ||
            lower.includes('pulser') ||
            lower.includes('mwd') ||
            lower.includes('lwd');
          const isJar = lower.includes('jar');

          const barWidth = isBit
            ? 'w-10'
            : isStab
              ? 'w-9'
              : isRssOrMotor || isMwdLwd
                ? 'w-6'
                : isJar
                  ? 'w-5'
                  : 'w-3.5';

          const barColor = isBit
            ? '#D97706'
            : isStab
              ? '#0284C7'
              : isRssOrMotor
                ? accentHex
                : isMwdLwd
                  ? '#0F766E'
                  : isJar
                    ? '#1E293B'
                    : '#64748B';

          return (
            <div key={idx} className="flex items-center gap-2 min-h-0 flex-1">
              <div className="w-12 flex items-center justify-center shrink-0">
                <div
                  className={`${barWidth} h-3.5 rounded-[1px] border border-slate-700/40`}
                  style={{ backgroundColor: barColor }}
                />
              </div>
              <span className="text-[9px] text-slate-700 truncate font-medium">
                {item.num ? `${item.num}. ` : ''}
                {item.name}
              </span>
            </div>
          );
        })}
      </div>
    </div>
  );
}

function SvgEngineeringChart({
  chartData,
  colors,
}: {
  chartData: SlideChartData;
  colors: string[];
}) {
  const validSeries = chartData.series.filter((s) => s.points && s.points.length > 0);
  if (validSeries.length === 0) return null;

  const width = 560;
  const height = 270;
  const padL = 52;
  const padR = 18;
  const padT = 26;
  const padB = 40;
  const plotW = width - padL - padR;
  const plotH = height - padT - padB;

  const allY = validSeries.flatMap((s) => s.points.map((p) => Number(p.y)));
  const minY = Math.min(...allY);
  const maxY = Math.max(...allY);
  const spanY = maxY - minY || 1;
  const yFloor = minY - spanY * 0.08;
  const yCeil = maxY + spanY * 0.08;

  const xLabels = validSeries[0].points.map((p) => String(p.x));
  const maxPoints = Math.max(...validSeries.map((s) => s.points.length), 2);

  const getX = (idx: number) =>
    padL + (maxPoints <= 1 ? plotW / 2 : (idx / (maxPoints - 1)) * plotW);
  const getY = (val: number) =>
    padT + plotH - ((val - yFloor) / (yCeil - yFloor || 1)) * plotH;

  return (
    <div className="bg-white border border-slate-200 rounded p-3 flex flex-col h-full">
      <div className="text-xs font-semibold text-slate-900 mb-1">{chartData.title}</div>
      <div className="flex-1 min-h-0 flex items-center justify-center">
        <svg viewBox={`0 0 ${width} ${height}`} className="w-full h-full max-h-[260px]">
          {[0, 0.25, 0.5, 0.75, 1].map((t, i) => {
            const yPos = padT + t * plotH;
            const labelVal = yCeil - t * (yCeil - yFloor);
            return (
              <g key={i}>
                <line
                  x1={padL}
                  y1={yPos}
                  x2={padL + plotW}
                  y2={yPos}
                  stroke="#e2e8f0"
                  strokeWidth="1"
                />
                <text
                  x={padL - 6}
                  y={yPos + 3}
                  textAnchor="end"
                  className="fill-slate-500 text-[9px] font-mono"
                >
                  {labelVal.toFixed(1)}
                </text>
              </g>
            );
          })}

          <line x1={padL} y1={padT} x2={padL} y2={padT + plotH} stroke="#64748b" strokeWidth="1.2" />
          <line
            x1={padL}
            y1={padT + plotH}
            x2={padL + plotW}
            y2={padT + plotH}
            stroke="#64748b"
            strokeWidth="1.2"
          />

          {xLabels.map((lbl, idx) => (
            <text
              key={idx}
              x={getX(idx)}
              y={padT + plotH + 15}
              textAnchor="middle"
              className="fill-slate-600 text-[8.5px] font-mono"
            >
              {lbl.length > 10 ? lbl.slice(0, 10) : lbl}
            </text>
          ))}

          <text
            x={padL + plotW / 2}
            y={height - 6}
            textAnchor="middle"
            className="fill-slate-500 text-[9px] font-medium"
          >
            {chartData.xLabel}
          </text>

          <text
            x={14}
            y={padT + plotH / 2}
            textAnchor="middle"
            transform={`rotate(-90 14 ${padT + plotH / 2})`}
            className="fill-slate-500 text-[9px] font-medium"
          >
            {chartData.yLabel}
          </text>

          {validSeries.map((s, sIdx) => {
            const strokeColor = colors[sIdx % colors.length];
            const pathD = s.points
              .map((pt, pIdx) => `${pIdx === 0 ? 'M' : 'L'} ${getX(pIdx)} ${getY(Number(pt.y))}`)
              .join(' ');
            return (
              <g key={s.name}>
                <path d={pathD} fill="none" stroke={strokeColor} strokeWidth="2.2" />
                {s.points.map((pt, pIdx) => (
                  <circle
                    key={pIdx}
                    cx={getX(pIdx)}
                    cy={getY(Number(pt.y))}
                    r="3.2"
                    fill={strokeColor}
                  />
                ))}
              </g>
            );
          })}
        </svg>
      </div>
      <div className="mt-1.5 flex flex-wrap items-center gap-4 text-[11px] text-slate-600">
        {validSeries.map((s, idx) => (
          <div key={s.name} className="flex items-center gap-1.5">
            <span
              className="w-2.5 h-0.5 inline-block"
              style={{ backgroundColor: colors[idx % colors.length] }}
            />
            <span>{s.name}</span>
          </div>
        ))}
      </div>
    </div>
  );
}

export const SlideCanvas: React.FC<SlideCanvasProps> = ({
  slide,
  presentation,
  uploadedDocs,
  theme,
  footerClassification,
  companyTemplate,
}) => {
  const tpl = theme === 'company_template' && companyTemplate ? companyTemplate : null;
  const colors: ResolvedSlideColors = tpl
    ? {
        headerHex: `#${tpl.colors.headerBarBg}`,
        titleBgHex: `#${tpl.colors.coverBg}`,
        accentHex: `#${tpl.colors.accent1}`,
        accentSoftHex: `#${tpl.colors.lt2}`,
        tableHeadHex: `#${tpl.colors.headerBarBg}`,
        chartLineColors: [
          `#${tpl.colors.accent1}`,
          `#${tpl.colors.accent2}`,
          `#${tpl.colors.accent3}`,
          `#${tpl.colors.accent4}`,
        ],
        headingFont: tpl.fonts.heading,
        bodyFont: tpl.fonts.body,
      }
    : BUILTIN_PALETTES[theme === 'company_template' ? 'executive_navy' : theme] ||
      BUILTIN_PALETTES.executive_navy;

  const linkedDoc = slide.visualAssetId
    ? uploadedDocs.find((d) => d.id === slide.visualAssetId)
    : undefined;

  const showManualLogo = Boolean(
    tpl?.logoDataUrl &&
      tpl.logoPositionMode !== 'none' &&
      (tpl.logoPositionMode !== 'auto' || !tpl.layoutZones?.hasNativeMasterLogo)
  );
  const aspectStyle = tpl
    ? { aspectRatio: `${tpl.slideWidthIn} / ${tpl.slideHeightIn}` }
    : undefined;

  const coverBackdrop = tpl ? tpl.coverBackdropDataUrl || tpl.coverBackgroundDataUrl : undefined;
  const contentBackdrop = tpl ? tpl.contentBackdropDataUrl || tpl.contentBackgroundDataUrl : undefined;
  const sectionBackdrop = tpl ? tpl.sectionBackdropDataUrl || coverBackdrop : undefined;
  const closingBackdrop = tpl ? tpl.closingBackdropDataUrl || coverBackdrop : undefined;

  const isDarkCover = tpl?.layoutZones?.isDarkCover ?? true;
  const isDarkSection = tpl?.layoutZones?.isDarkSection ?? true;
  const hasHeaderBanner = Boolean(tpl?.layoutZones?.hasNativeHeaderBanner);
  const hasFooterBanner = Boolean(tpl?.layoutZones?.hasNativeFooterBanner);
  const headerClearY = tpl?.layoutZones?.headerClearY ?? 0;
  const footerClearY = tpl?.layoutZones?.footerClearY ?? 7.12;
  const headerSafePct = headerClearY > 0 ? (headerClearY / 7.5) * 100 : 0;
  const footerSafePct = hasFooterBanner ? Math.max(4.5, ((7.5 - footerClearY) / 7.5) * 100) : 4.5;

  // 1. COVER TITLE SLIDE
  if (slide.layout === 'title') {
    const metaFields: [string, string][] = [
      ['Operator', presentation.metadata.operator],
      ['Field / Block', presentation.metadata.fieldBlock],
      ['Rig', presentation.metadata.rigName],
      ['Well Type', presentation.metadata.wellType],
      ['Target TD (MD / TVD)', presentation.metadata.targetTD],
      ['Water Depth / Elev.', presentation.metadata.waterDepthOrElevation],
      ['Target Spud', presentation.metadata.spudDate],
      ['Unit System', presentation.metadata.unitSystem],
    ];

    const coverTitleColor = tpl
      ? `#${tpl.layoutZones?.coverTextColor || (isDarkCover ? 'FFFFFF' : tpl.colors.dk1)}`
      : '#FFFFFF';
    const coverSubColor = isDarkCover ? '#E2E8F0' : '#475569';
    const coverKickerColor = isDarkCover ? '#93C5FD' : colors.accentHex;
    const coverPaddingStyle =
      coverBackdrop && (hasHeaderBanner || hasFooterBanner || headerClearY > 0)
        ? {
            paddingTop: `${Math.max(5.5, headerSafePct + 2.2)}%`,
            paddingBottom: `${Math.max(5, footerSafePct + 1.8)}%`,
            paddingLeft: '5.5%',
            paddingRight: '5.5%',
          }
        : undefined;

    return (
      <div
        style={{
          ...aspectStyle,
          ...coverPaddingStyle,
          backgroundColor: coverBackdrop ? undefined : colors.titleBgHex,
          fontFamily: colors.bodyFont || undefined,
        }}
        className={`relative w-full aspect-video rounded-md border overflow-hidden flex flex-col justify-between shadow-sm ${
          coverPaddingStyle ? '' : 'p-8'
        } ${isDarkCover ? 'text-white border-slate-800' : 'text-slate-900 border-slate-300'}`}
      >
        {coverBackdrop && (
          <img
            src={coverBackdrop}
            alt="Company template cover"
            referrerPolicy="no-referrer"
            className="absolute inset-0 w-full h-full object-fill pointer-events-none"
          />
        )}

        {!tpl?.coverBackdropDataUrl && (
          <div
            className="absolute top-0 inset-x-0 h-1.5"
            style={{ backgroundColor: colors.accentHex }}
          />
        )}

        <div className="relative z-10 flex items-start justify-between gap-4">
          <div className="min-w-0">
            <div
              style={{ color: coverKickerColor }}
              className="text-[11px] font-semibold tracking-wider"
            >
              DRILLING WELL ON PAPER (DWOP) · PRE-SPUD TECHNICAL ALIGNMENT
            </div>
            <h2
              style={{
                fontFamily: colors.headingFont || undefined,
                color: coverTitleColor,
              }}
              className={`${headerSafePct > 10 ? 'mt-2 text-2xl' : 'mt-4 text-3xl'} font-bold tracking-tight leading-tight max-w-4xl`}
            >
              {presentation.wellTitle || slide.title}
            </h2>
            <p
              style={{ color: coverSubColor }}
              className={`${headerSafePct > 10 ? 'mt-1.5 text-sm' : 'mt-3 text-base'} max-w-3xl leading-relaxed`}
            >
              {presentation.subtitle || slide.keyTakeaway}
            </p>
          </div>

          {showManualLogo && !hasHeaderBanner && tpl?.logoDataUrl && (
            <img
              src={tpl.logoDataUrl}
              alt="Company logo"
              referrerPolicy="no-referrer"
              className="h-12 max-w-[160px] object-contain shrink-0"
            />
          )}
        </div>

        <div className={`relative z-10 grid grid-cols-4 gap-2.5 ${headerSafePct > 10 ? 'mt-3' : 'mt-6'}`}>
          {metaFields.map(([lbl, val]) => (
            <div
              key={lbl}
              className={`rounded px-3 py-2 border ${
                isDarkCover
                  ? 'bg-slate-950/65 border-white/20 text-slate-100'
                  : 'bg-white/95 border-slate-300/90 text-slate-900'
              }`}
            >
              <div className={`text-[10px] ${isDarkCover ? 'text-slate-300' : 'text-slate-500'}`}>
                {lbl}
              </div>
              <div className="mt-0.5 text-xs font-semibold truncate tabular-nums">
                {val || 'TBD'}
              </div>
            </div>
          ))}
        </div>

        {!hasFooterBanner && (
          <div
            className={`relative z-10 pt-3 border-t flex items-center justify-between text-[11px] ${
              isDarkCover
                ? 'border-white/20 text-slate-200'
                : 'border-slate-300/80 text-slate-600'
            }`}
          >
            <span>{tpl?.footerText || footerClassification || 'Pre-Spud Technical DWOP'}</span>
            <span className="tabular-nums">
              Slide {slide.slideNumber} of {presentation.slides.length}
            </span>
          </div>
        )}
      </div>
    );
  }

  // 2. SECTION DIVIDER SLIDE (e.g., 17 1/2" Motor-Run Section, 12 1/4" ATK-Run Section)
  if (slide.layout === 'section_divider') {
    const secTextColor = tpl
      ? `#${tpl.layoutZones?.sectionTextColor || (isDarkSection ? 'FFFFFF' : tpl.colors.dk1)}`
      : '#FFFFFF';
    const secSubColor = isDarkSection ? 'rgba(255,255,255,0.85)' : '#475569';
    const sectionPaddingStyle =
      sectionBackdrop && (hasHeaderBanner || hasFooterBanner || headerClearY > 0)
        ? {
            paddingTop: `${Math.max(6, headerSafePct + 2.5)}%`,
            paddingBottom: `${Math.max(6, footerSafePct + 2)}%`,
            paddingLeft: '6%',
            paddingRight: '6%',
          }
        : undefined;

    return (
      <div
        style={{
          ...aspectStyle,
          ...sectionPaddingStyle,
          backgroundColor: sectionBackdrop ? undefined : colors.accentHex,
          fontFamily: colors.headingFont || undefined,
          color: secTextColor,
        }}
        className={`relative w-full aspect-video rounded-md border border-slate-300 overflow-hidden flex flex-col justify-between shadow-sm ${
          sectionPaddingStyle ? '' : 'p-10'
        }`}
      >
        {sectionBackdrop && (
          <img
            src={sectionBackdrop}
            alt="Company template section background"
            referrerPolicy="no-referrer"
            className="absolute inset-0 w-full h-full object-fill pointer-events-none"
          />
        )}

        {!sectionBackdrop && (
          <div className="relative z-10 flex justify-end">
            <div className="w-28 h-1 bg-white/70 rotate-12" />
          </div>
        )}

        <div className="relative z-10 my-auto">
          <div
            style={{ color: isDarkSection ? 'rgba(255,255,255,0.8)' : colors.accentHex }}
            className="text-xs font-semibold uppercase tracking-widest mb-2"
          >
            {slide.sectionKicker}
          </div>
          <h2 className="text-4xl font-bold tracking-tight">{slide.title}</h2>
          {slide.keyTakeaway && (
            <p style={{ color: secSubColor }} className="mt-3 text-sm max-w-2xl">
              {slide.keyTakeaway}
            </p>
          )}
        </div>

        {!hasFooterBanner && (
          <div
            style={{ color: secSubColor }}
            className="relative z-10 flex items-center justify-between text-xs"
          >
            <span>
              {slide.slideNumber} · {tpl?.footerText || footerClassification || presentation.metadata.operator}
            </span>
            {showManualLogo && !hasHeaderBanner && tpl?.logoDataUrl && (
              <img
                src={tpl.logoDataUrl}
                alt="Company logo"
                referrerPolicy="no-referrer"
                className="h-8 max-w-[130px] object-contain"
              />
            )}
          </div>
        )}
      </div>
    );
  }

  // 3. CLOSING SLIDE
  if (slide.layout === 'closing') {
    const closeDark = tpl ? (tpl.layoutZones?.isDarkCover ?? true) : true;
    const hideClosingBadge = Boolean(
      closingBackdrop && (tpl?.layoutZones?.hasNativeMasterLogo || hasHeaderBanner)
    );
    const closingPaddingStyle =
      closingBackdrop && (hasHeaderBanner || hasFooterBanner || headerClearY > 0)
        ? {
            paddingTop: `${Math.max(6, headerSafePct + 2.5)}%`,
            paddingBottom: `${Math.max(6, footerSafePct + 2)}%`,
            paddingLeft: '6%',
            paddingRight: '6%',
          }
        : undefined;

    return (
      <div
        style={{
          ...aspectStyle,
          ...closingPaddingStyle,
          backgroundColor: closingBackdrop ? undefined : colors.titleBgHex,
          fontFamily: colors.headingFont || undefined,
        }}
        className={`relative w-full aspect-video rounded-md border border-slate-300 overflow-hidden flex flex-col items-center justify-center text-center shadow-sm ${
          closingPaddingStyle ? '' : 'p-10'
        } ${closeDark ? 'text-white' : 'text-slate-900'}`}
      >
        {closingBackdrop && (
          <img
            src={closingBackdrop}
            alt="Company template closing background"
            referrerPolicy="no-referrer"
            className="absolute inset-0 w-full h-full object-fill pointer-events-none"
          />
        )}

        {!hideClosingBadge && (
          <div
            className={`relative z-10 w-28 h-28 rounded-full border-4 flex items-center justify-center p-4 mb-5 ${
              closeDark ? 'border-white/25 bg-white/10' : 'border-slate-300 bg-white/80'
            }`}
          >
            {tpl?.logoDataUrl ? (
              <img
                src={tpl.logoDataUrl}
                alt="Company logo"
                referrerPolicy="no-referrer"
                className="max-w-full max-h-full object-contain"
              />
            ) : (
              <span className="text-sm font-bold tracking-tight">
                {presentation.metadata.operator || 'DWOP'}
              </span>
            )}
          </div>
        )}
        <h2 className="relative z-10 text-2xl font-bold">{slide.title}</h2>
        <p
          className={`relative z-10 mt-2 text-sm max-w-lg ${
            closeDark ? 'text-slate-200' : 'text-slate-600'
          }`}
        >
          {slide.keyTakeaway}
        </p>
        <div
          className={`relative z-10 mt-6 text-xs ${
            closeDark ? 'text-slate-300' : 'text-slate-500'
          }`}
        >
          {presentation.metadata.wellName} · {presentation.metadata.rigName}
        </div>
      </div>
    );
  }

  // 4. DOCUMENT CONTROL SLIDE
  if (slide.layout === 'doc_control') {
    const docPadStyle =
      contentBackdrop && (hasHeaderBanner || hasFooterBanner || headerClearY > 0)
        ? {
            paddingTop: `${Math.max(4.5, headerSafePct + 1.8)}%`,
            paddingBottom: `${Math.max(4.5, footerSafePct + 1.8)}%`,
          }
        : undefined;

    return (
      <div
        style={{
          ...aspectStyle,
          ...docPadStyle,
          fontFamily: colors.bodyFont || undefined,
        }}
        className="relative w-full aspect-video bg-white text-slate-900 rounded-md border border-slate-300 overflow-hidden flex flex-col justify-between shadow-sm"
      >
        {contentBackdrop && (
          <img
            src={contentBackdrop}
            alt="Company template document control background"
            referrerPolicy="no-referrer"
            className="absolute inset-0 w-full h-full object-fill pointer-events-none"
          />
        )}

        <div className={`relative z-10 ${docPadStyle ? 'px-7 pt-2' : 'p-7'} flex items-start justify-between`}>
          <div className="text-xs text-slate-700 space-y-1 font-mono bg-white/90 px-3 py-2 rounded border border-slate-200/80">
            {slide.metrics.slice(0, 3).map((m, i) => (
              <div key={i}>
                <span className="font-semibold text-slate-900">{m.label}: </span>
                <span>{m.value}</span>
              </div>
            ))}
          </div>
          {showManualLogo && !hasHeaderBanner && tpl?.logoDataUrl && (
            <img
              src={tpl.logoDataUrl}
              alt="Company logo"
              referrerPolicy="no-referrer"
              className="h-9 max-w-[140px] object-contain"
            />
          )}
        </div>

        <div className="relative z-10 px-10 py-3">
          <h2
            style={{ color: colors.headerHex, fontFamily: colors.headingFont || undefined }}
            className="text-3xl font-bold tracking-tight"
          >
            {slide.title}
          </h2>
          <p className="mt-2 text-sm text-slate-700 max-w-2xl">{slide.keyTakeaway}</p>
        </div>

        {contentBackdrop ? (
          <div className="relative z-10 mx-10 mb-2 bg-slate-50/90 border border-slate-200 rounded px-4 py-3 text-slate-700 text-[10px] leading-relaxed">
            {slide.bulletGroups[0]?.points.join(' ') ||
              `${tpl?.footerText || footerClassification || 'Technical DWOP Document'} — ${presentation.metadata.wellName}`}
          </div>
        ) : (
          <div
            style={{ backgroundColor: colors.headerHex }}
            className="relative z-10 px-10 py-5 text-slate-200 text-[10px] leading-relaxed"
          >
            {slide.bulletGroups[0]?.points.join(' ') ||
              `${tpl?.footerText || footerClassification || 'Technical DWOP Document'} — ${presentation.metadata.wellName}`}
          </div>
        )}
      </div>
    );
  }

  const hasImage = Boolean(linkedDoc?.isImage && linkedDoc?.previewUrl);
  const hasChart = Boolean(
    slide.chartData && slide.chartData.series?.some((s) => s.points.length > 0)
  );
  const hasTable = Boolean(slide.table && slide.table.headers.length > 0);
  const hasSecondaryTable = Boolean(
    slide.secondaryTable && slide.secondaryTable.headers.length > 0
  );
  const hasTertiaryTable = Boolean(
    slide.tertiaryTable && slide.tertiaryTable.headers.length > 0
  );
  const hasBullets = slide.bulletGroups && slide.bulletGroups.length > 0;

  // Compute padding/safe-zone offsets when using a composited company template backdrop
  const hasTemplateBackdrop = Boolean(tpl && contentBackdrop);
  const titleBox = tpl?.layoutZones?.titleBox;
  const contentBox = tpl?.layoutZones?.contentBox;

  const resolvedTitleYIn = Math.max(
    headerClearY > 0 ? headerClearY + 0.08 : 0.22,
    titleBox?.y ?? 0.36
  );
  const titleTopPct = hasTemplateBackdrop ? `${(resolvedTitleYIn / 7.5) * 100}%` : undefined;
  const sideLeftPct =
    hasTemplateBackdrop && contentBox ? `${(contentBox.x / 13.333) * 100}%` : '3.75%';
  const sideRightPct =
    hasTemplateBackdrop && contentBox
      ? `${((13.333 - (contentBox.x + contentBox.w)) / 13.333) * 100}%`
      : '3.75%';
  const maxContentBottomIn = hasFooterBanner
    ? Math.min(7.04, footerClearY - 0.06)
    : contentBox
      ? Math.min(7.04, contentBox.y + contentBox.h)
      : 7.0;
  const bottomSafePct =
    hasTemplateBackdrop
      ? `${Math.max(4.5, ((7.5 - maxContentBottomIn) / 7.5) * 100)}%`
      : '4.5%';

  const resolvedTitleColor = hasTemplateBackdrop
    ? `#${tpl?.layoutZones?.titleColor || tpl?.colors.dk1 || '0F172A'}`
    : '#0F172A';

  return (
    <div
      style={{
        ...aspectStyle,
        fontFamily: colors.bodyFont || undefined,
      }}
      className="relative w-full aspect-video bg-white text-slate-900 rounded-md border border-slate-300 overflow-hidden flex flex-col shadow-sm"
    >
      {hasTemplateBackdrop && contentBackdrop && (
        <img
          src={contentBackdrop}
          alt="Company template slide background"
          referrerPolicy="no-referrer"
          className="absolute inset-0 w-full h-full object-fill pointer-events-none"
        />
      )}

      {/* Top Slide Header Bar (built-in themes or templates without a composited master backdrop) */}
      {!hasTemplateBackdrop && (
        <div
          style={{ backgroundColor: colors.headerHex }}
          className="relative z-10 text-white px-5 py-2 flex items-center justify-between text-[11px] shrink-0"
        >
          <span className="font-semibold tracking-wide text-slate-100">
            {slide.sectionKicker}
          </span>
          <span className="text-slate-200 tabular-nums">
            {presentation.metadata.wellName} · {presentation.metadata.rigName}
          </span>
        </div>
      )}

      {/* Slide Title & Key Takeaway */}
      <div
        style={
          hasTemplateBackdrop
            ? {
                paddingTop: titleTopPct || '4.5%',
                paddingLeft: sideLeftPct,
                paddingRight: sideRightPct,
              }
            : undefined
        }
        className={`relative z-10 shrink-0 ${hasTemplateBackdrop ? 'pb-1.5' : 'px-5 pt-2.5 pb-1.5'}`}
      >
        {hasTemplateBackdrop && (
          <div className="flex items-center justify-between text-[10px] font-semibold tracking-wide mb-0.5">
            <span style={{ color: colors.accentHex }}>{slide.sectionKicker}</span>
            <span className="text-slate-500 tabular-nums">
              {presentation.metadata.wellName} · {presentation.metadata.rigName}
            </span>
          </div>
        )}

        <div className="flex items-center justify-between gap-4">
          {showManualLogo && tpl?.logoPositionMode === 'top_left' && tpl.logoDataUrl && (
            <img
              src={tpl.logoDataUrl}
              alt="Company logo"
              referrerPolicy="no-referrer"
              className="h-7 max-w-[120px] object-contain shrink-0"
            />
          )}
          <h2
            style={{
              fontFamily: colors.headingFont || undefined,
              color: resolvedTitleColor,
            }}
            className="text-lg font-bold tracking-tight leading-snug flex-1 min-w-0 truncate"
          >
            {slide.title}
          </h2>
          {showManualLogo &&
            (tpl?.logoPositionMode === 'auto' || tpl?.logoPositionMode === 'top_right') &&
            tpl?.logoDataUrl && (
              <img
                src={tpl.logoDataUrl}
                alt="Company logo"
                referrerPolicy="no-referrer"
                className="h-7 max-w-[120px] object-contain shrink-0"
              />
            )}
        </div>

        {slide.layout !== 'agenda' && (
          <div
            style={{ backgroundColor: colors.accentSoftHex }}
            className="mt-1 px-3 py-1 border border-slate-200/90 rounded text-xs font-medium text-slate-800"
          >
            {slide.keyTakeaway}
          </div>
        )}
      </div>

      {/* Metrics Strip */}
      {slide.metrics && slide.metrics.length > 0 && (
        <div
          style={
            hasTemplateBackdrop
              ? { paddingLeft: sideLeftPct, paddingRight: sideRightPct }
              : undefined
          }
          className={`relative z-10 pb-1.5 grid grid-cols-4 gap-2.5 shrink-0 ${
            hasTemplateBackdrop ? '' : 'px-5'
          }`}
        >
          {slide.metrics.slice(0, 4).map((m, idx) => {
            const statusText =
              m.status === 'critical'
                ? 'Critical'
                : m.status === 'caution'
                  ? 'Watch'
                  : m.status === 'nominal'
                    ? 'Nominal'
                    : null;
            const statusColor =
              m.status === 'critical'
                ? 'text-red-700'
                : m.status === 'caution'
                  ? 'text-amber-700'
                  : 'text-emerald-700';

            return (
              <div
                key={idx}
                className="bg-slate-50/95 border border-slate-200 rounded px-2.5 py-1"
              >
                <div className="flex items-center justify-between gap-1 text-[10px] text-slate-500">
                  <span className="truncate font-medium">{m.label}</span>
                  {statusText && (
                    <span className={`font-semibold shrink-0 ${statusColor}`}>
                      {statusText}
                    </span>
                  )}
                </div>
                <div className="mt-0.5 text-sm font-bold text-slate-900 font-mono tabular-nums truncate">
                  {m.value} {m.unit || ''}
                </div>
              </div>
            );
          })}
        </div>
      )}

      {/* Main Content Body */}
      <div
        style={
          hasTemplateBackdrop
            ? { paddingLeft: sideLeftPct, paddingRight: sideRightPct }
            : undefined
        }
        className={`relative z-10 pb-1.5 flex-1 min-h-0 overflow-hidden ${
          hasTemplateBackdrop ? '' : 'px-5'
        }`}
      >
        {slide.layout === 'agenda' ? (
          <div className="h-full flex flex-col justify-center px-6">
            <ul className="space-y-2.5 text-base font-semibold text-slate-800 list-disc pl-6">
              {(slide.bulletGroups.flatMap((g) => g.points) || []).slice(0, 10).map((pt, i) => (
                <li key={i} style={{ color: colors.headerHex }}>
                  {pt}
                </li>
              ))}
            </ul>
          </div>
        ) : slide.layout === 'approach_grid' &&
          slide.approachItems &&
          slide.approachItems.length > 0 ? (
          <div className="grid grid-cols-2 gap-2.5 h-full content-start overflow-y-auto pt-1">
            {slide.approachItems.slice(0, 10).map((item, idx) => (
              <div key={idx} className="grid grid-cols-12 rounded overflow-hidden border border-slate-200">
                <div
                  style={{ backgroundColor: colors.headerHex }}
                  className="col-span-4 text-white px-2.5 py-2 flex items-center justify-center text-center text-[11px] font-semibold"
                >
                  {item.category}
                </div>
                <div
                  style={{ backgroundColor: colors.accentSoftHex }}
                  className="col-span-8 px-3 py-2 flex items-center text-[11px] text-slate-800 font-medium"
                >
                  {item.detail}
                </div>
              </div>
            ))}
          </div>
        ) : slide.layout === 'mobilization_plan' &&
          slide.mobilizationSteps &&
          slide.mobilizationSteps.length > 0 ? (
          <div className="h-full flex flex-col justify-center gap-4">
            <div className="flex items-center justify-between gap-2">
              {slide.mobilizationSteps.slice(0, 5).map((st, idx, arr) => (
                <React.Fragment key={idx}>
                  <div
                    style={{ backgroundColor: colors.headerHex }}
                    className="flex-1 min-h-[110px] rounded-md text-white p-3 flex flex-col items-center justify-center text-center"
                  >
                    <div className="text-xs font-bold leading-snug">{st.step}</div>
                    {st.sublabel && (
                      <div className="mt-1 text-[10px] text-slate-300">{st.sublabel}</div>
                    )}
                  </div>
                  {idx < arr.length - 1 && (
                    <span className="text-lg font-bold text-slate-400 shrink-0">→</span>
                  )}
                </React.Fragment>
              ))}
            </div>
            {hasBullets && (
              <div className="bg-slate-50 border border-slate-200 rounded p-3 text-xs text-slate-700">
                <ul className="list-disc pl-4 space-y-1">
                  {slide.bulletGroups.flatMap((g) => g.points).slice(0, 4).map((pt, i) => (
                    <li key={i}>{pt}</li>
                  ))}
                </ul>
              </div>
            )}
          </div>
        ) : slide.layout === 'bha_run_plan' && hasTable && slide.table ? (
          <div className="grid grid-cols-12 gap-3 h-full">
            <div className="col-span-3 h-full min-h-0">
              {hasImage && linkedDoc?.previewUrl ? (
                <div className="h-full bg-white border border-slate-200 rounded p-1.5 flex items-center justify-center">
                  <img
                    src={linkedDoc.previewUrl}
                    alt={linkedDoc.name}
                    referrerPolicy="no-referrer"
                    className="max-w-full max-h-full object-contain"
                  />
                </div>
              ) : (
                <SvgBhaSchematic table={slide.table} accentHex={colors.accentHex} />
              )}
            </div>
            <div className="col-span-9 h-full overflow-y-auto">
              <SlideTableBlock table={slide.table} headBgHex={colors.tableHeadHex} maxRows={18} compact />
            </div>
          </div>
        ) : slide.layout === 'bha_params_offsets' ? (
          <div className="grid grid-cols-12 gap-2.5 h-full overflow-hidden">
            <div className="col-span-3 h-full min-h-0">
              {hasImage && linkedDoc?.previewUrl ? (
                <div className="h-full bg-white border border-slate-200 rounded p-1.5 flex items-center justify-center">
                  <img
                    src={linkedDoc.previewUrl}
                    alt={linkedDoc.name}
                    referrerPolicy="no-referrer"
                    className="max-w-full max-h-full object-contain"
                  />
                </div>
              ) : (
                <SvgBhaSchematic table={slide.table} accentHex={colors.accentHex} />
              )}
            </div>
            <div className="col-span-5 flex flex-col gap-2 overflow-y-auto">
              {hasTable && slide.table && (
                <SlideTableBlock table={slide.table} headBgHex={colors.tableHeadHex} maxRows={6} compact />
              )}
              {hasTertiaryTable && slide.tertiaryTable && (
                <SlideTableBlock
                  table={slide.tertiaryTable}
                  headBgHex={colors.tableHeadHex}
                  maxRows={12}
                  compact
                />
              )}
            </div>
            <div className="col-span-4 overflow-y-auto">
              {hasSecondaryTable && slide.secondaryTable && (
                <SlideTableBlock
                  table={slide.secondaryTable}
                  headBgHex={colors.tableHeadHex}
                  maxRows={12}
                  compact
                />
              )}
            </div>
          </div>
        ) : hasImage && linkedDoc?.previewUrl ? (
          <div className="grid grid-cols-12 gap-3 h-full">
            {hasBullets || hasTable ? (
              <>
                <div className="col-span-5 bg-slate-50/95 border border-slate-200 rounded p-3 overflow-y-auto space-y-2.5">
                  {hasTable && slide.table && (
                    <SlideTableBlock table={slide.table} headBgHex={colors.tableHeadHex} compact />
                  )}
                  {slide.bulletGroups.slice(0, 2).map((grp, idx) => (
                    <div key={idx}>
                      <h3 style={{ color: colors.accentHex }} className="text-xs font-bold">
                        {grp.heading}
                      </h3>
                      <ul className="mt-1 space-y-1 text-[11px] text-slate-700 list-disc pl-4">
                        {grp.points.slice(0, 5).map((pt, pIdx) => (
                          <li key={pIdx} className="leading-snug">
                            {pt}
                          </li>
                        ))}
                      </ul>
                    </div>
                  ))}
                </div>
                <div className="col-span-7 bg-white border border-slate-200 rounded p-2 flex flex-col min-h-0">
                  <div className="flex-1 min-h-0 flex items-center justify-center overflow-hidden">
                    <img
                      src={linkedDoc.previewUrl}
                      alt={slide.visualCaption || linkedDoc.name}
                      referrerPolicy="no-referrer"
                      className="max-w-full max-h-full object-contain"
                    />
                  </div>
                  <div className="mt-1 text-[10px] text-slate-500 text-center truncate">
                    {slide.visualCaption || linkedDoc.name}
                  </div>
                </div>
              </>
            ) : (
              <div className="col-span-12 bg-white border border-slate-200 rounded p-2 flex flex-col min-h-0">
                <div className="flex-1 min-h-0 flex items-center justify-center overflow-hidden">
                  <img
                    src={linkedDoc.previewUrl}
                    alt={slide.visualCaption || linkedDoc.name}
                    referrerPolicy="no-referrer"
                    className="max-w-full max-h-full object-contain"
                  />
                </div>
                <div className="mt-1 text-[10px] text-slate-500 text-center truncate">
                  {slide.visualCaption || linkedDoc.name}
                </div>
              </div>
            )}
          </div>
        ) : hasChart && slide.chartData ? (
          <div className="grid grid-cols-12 gap-3 h-full">
            <div className="col-span-6 h-full min-h-0">
              <SvgEngineeringChart
                chartData={slide.chartData}
                colors={colors.chartLineColors}
              />
            </div>
            <div className="col-span-6 h-full min-h-0 flex flex-col gap-2.5 overflow-y-auto">
              {hasTable && slide.table && (
                <SlideTableBlock table={slide.table} headBgHex={colors.tableHeadHex} />
              )}
              {hasBullets && (
                <div className="bg-slate-50/95 border border-slate-200 rounded p-3 space-y-2">
                  {slide.bulletGroups.slice(0, 2).map((grp, idx) => (
                    <div key={idx}>
                      <h3 style={{ color: colors.accentHex }} className="text-xs font-bold">
                        {grp.heading}
                      </h3>
                      <ul className="mt-1 space-y-1 text-[11px] text-slate-700 list-disc pl-4">
                        {grp.points.slice(0, 4).map((pt, pIdx) => (
                          <li key={pIdx}>{pt}</li>
                        ))}
                      </ul>
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>
        ) : hasTable && slide.table && hasSecondaryTable && slide.secondaryTable ? (
          <div className="grid grid-cols-12 gap-3 h-full overflow-y-auto">
            <div className="col-span-6">
              <SlideTableBlock table={slide.table} headBgHex={colors.tableHeadHex} maxRows={12} compact />
            </div>
            <div className="col-span-6 space-y-2.5">
              <SlideTableBlock table={slide.secondaryTable} headBgHex={colors.tableHeadHex} maxRows={10} compact />
              {hasBullets && (
                <div className="bg-slate-50/95 border border-slate-200 rounded p-2.5 space-y-1.5">
                  {slide.bulletGroups.slice(0, 1).map((grp, idx) => (
                    <div key={idx}>
                      <h3 style={{ color: colors.accentHex }} className="text-xs font-bold">
                        {grp.heading}
                      </h3>
                      <ul className="mt-1 space-y-0.5 text-[11px] text-slate-700 list-disc pl-4">
                        {grp.points.slice(0, 4).map((pt, pIdx) => (
                          <li key={pIdx}>{pt}</li>
                        ))}
                      </ul>
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>
        ) : hasTable && slide.table && hasBullets ? (
          <div className="flex flex-col gap-2.5 h-full overflow-y-auto">
            <SlideTableBlock table={slide.table} headBgHex={colors.tableHeadHex} maxRows={12} />
            <div className="grid grid-cols-2 gap-3">
              {slide.bulletGroups.slice(0, 2).map((grp, idx) => (
                <div
                  key={idx}
                  className="bg-slate-50/95 border border-slate-200 rounded p-2.5"
                >
                  <h3 style={{ color: colors.accentHex }} className="text-xs font-bold">
                    {grp.heading}
                  </h3>
                  <ul className="mt-1 space-y-0.5 text-[11px] text-slate-700 list-disc pl-4">
                    {grp.points.slice(0, 4).map((pt, pIdx) => (
                      <li key={pIdx}>{pt}</li>
                    ))}
                  </ul>
                </div>
              ))}
            </div>
          </div>
        ) : hasTable && slide.table ? (
          <div className="h-full overflow-y-auto">
            <SlideTableBlock
              table={slide.table}
              headBgHex={colors.tableHeadHex}
              maxRows={14}
              compact={slide.table.rows.length > 8}
            />
          </div>
        ) : (
          <div className="grid grid-cols-2 gap-3 h-full overflow-y-auto">
            {slide.bulletGroups.slice(0, 2).map((grp, idx) => (
              <div
                key={idx}
                className="bg-slate-50/95 border border-slate-200 rounded p-3.5"
              >
                <h3 style={{ color: colors.accentHex }} className="text-xs font-bold">
                  {grp.heading}
                </h3>
                <ul className="mt-1.5 space-y-1.5 text-[11.5px] text-slate-700 list-disc pl-4">
                  {grp.points.slice(0, 7).map((pt, pIdx) => (
                    <li key={pIdx} className="leading-snug">
                      {pt}
                    </li>
                  ))}
                </ul>
              </div>
            ))}
          </div>
        )}
      </div>

      {/* Footer */}
      <div
        style={
          hasTemplateBackdrop
            ? {
                paddingLeft: sideLeftPct,
                paddingRight: sideRightPct,
                paddingBottom: bottomSafePct,
              }
            : undefined
        }
        className={`relative z-10 flex items-center justify-between text-[10px] text-slate-500 shrink-0 ${
          hasTemplateBackdrop
            ? 'pt-1'
            : 'px-5 py-1.5 border-t border-slate-200'
        }`}
      >
        <span>
          {hasFooterBanner
            ? ''
            : tpl?.footerText ||
              `${presentation.metadata.operator} · ${footerClassification || 'Pre-Spud Technical DWOP'} · ${presentation.metadata.unitSystem}`}
        </span>
        <div className="flex items-center gap-3">
          <span className="font-semibold tabular-nums">
            Slide {slide.slideNumber} of {presentation.slides.length}
          </span>
          {showManualLogo && tpl?.logoPositionMode === 'bottom_right' && tpl.logoDataUrl && (
            <img
              src={tpl.logoDataUrl}
              alt="Company logo"
              referrerPolicy="no-referrer"
              className="h-4 max-w-[90px] object-contain"
            />
          )}
        </div>
      </div>
    </div>
  );
};

function SlideTableBlock({
  table,
  headBgHex,
  maxRows = 10,
  compact = false,
}: {
  table: SlideTable;
  headBgHex: string;
  maxRows?: number;
  compact?: boolean;
}) {
  return (
    <div>
      {table.title && (
        <div className="text-[11px] font-bold text-slate-800 mb-1">{table.title}</div>
      )}
      <div className="border border-slate-200 rounded overflow-hidden">
        <table
          className={`w-full text-left border-collapse ${compact ? 'text-[9.5px]' : 'text-[10.5px]'}`}
        >
          <thead>
            <tr style={{ backgroundColor: headBgHex }} className="text-white">
              {table.headers.map((h, idx) => (
                <th key={idx} className="py-1 px-1.5 font-semibold whitespace-nowrap">
                  {h}
                </th>
              ))}
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200">
            {table.rows.slice(0, maxRows).map((row, rIdx) => (
              <tr key={rIdx} className={rIdx % 2 === 1 ? 'bg-slate-50' : 'bg-white'}>
                {table.headers.map((_, cIdx) => {
                  const cell = row[cIdx] ?? '';
                  const upper = cell.trim().toUpperCase();
                  let cellClass = 'text-slate-700';

                  if (upper === 'FAIL' || upper === 'HIGH' || upper.includes('CRITICAL') || upper.includes('STOP')) {
                    cellClass = 'bg-red-50 text-red-700 font-bold text-center';
                  } else if (upper === 'WARN' || upper === 'MODERATE' || upper.includes('WATCH') || upper.includes('CAUTION')) {
                    cellClass = 'bg-amber-50 text-amber-700 font-bold text-center';
                  } else if (upper === 'PASS' || upper === 'LOW' || upper === 'NOMINAL') {
                    cellClass = 'bg-emerald-50 text-emerald-700 font-bold text-center';
                  }

                  return (
                    <td key={cIdx} className={`py-1 px-1.5 tabular-nums ${cellClass}`}>
                      {cell}
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}
