import JSZip from 'jszip';
import PptxGenJS from 'pptxgenjs';
import type {
  CompanyPptxTemplate,
  DeckTheme,
  DwopPresentation,
  DwopSlide,
  UploadedEngineeringDoc,
} from '../types/dwop';

interface ThemePalette {
  bg: string;
  titleBg: string;
  surface: string;
  border: string;
  primaryText: string;
  mutedText: string;
  accent: string;
  accentSoft: string;
  headerBar: string;
  tableHeaderBg: string;
  tableHeaderText: string;
  tableStripeBg: string;
  chartColors: string[];
  headingFont: string;
  bodyFont: string;
}

const BUILTIN_THEMES: Record<Exclude<DeckTheme, 'company_template'>, ThemePalette> = {
  executive_navy: {
    bg: 'FFFFFF',
    titleBg: '0F172A',
    surface: 'F8FAFC',
    border: 'CBD5E1',
    primaryText: '0F172A',
    mutedText: '475569',
    accent: '1D4ED8',
    accentSoft: 'EFF6FF',
    headerBar: '0F172A',
    tableHeaderBg: '0F172A',
    tableHeaderText: 'FFFFFF',
    tableStripeBg: 'F8FAFC',
    chartColors: ['1D4ED8', '0EA5E9', 'D97706', 'DC2626'],
    headingFont: 'Calibri',
    bodyFont: 'Calibri',
  },
  technical_blueprint: {
    bg: 'F8FAFC',
    titleBg: '0C4A6E',
    surface: 'FFFFFF',
    border: 'BAE6FD',
    primaryText: '0F172A',
    mutedText: '475569',
    accent: '0284C7',
    accentSoft: 'E0F2FE',
    headerBar: '0C4A6E',
    tableHeaderBg: '0C4A6E',
    tableHeaderText: 'FFFFFF',
    tableStripeBg: 'F0F9FF',
    chartColors: ['0284C7', '0F766E', 'D97706', 'DC2626'],
    headingFont: 'Calibri',
    bodyFont: 'Calibri',
  },
  offshore_charcoal: {
    bg: 'FFFFFF',
    titleBg: '18181B',
    surface: 'F4F4F5',
    border: 'D4D4D8',
    primaryText: '18181B',
    mutedText: '52525B',
    accent: 'B45309',
    accentSoft: 'FEF3C7',
    headerBar: '18181B',
    tableHeaderBg: '27272A',
    tableHeaderText: 'FFFFFF',
    tableStripeBg: 'F4F4F5',
    chartColors: ['B45309', '0369A1', '16A34A', 'DC2626'],
    headingFont: 'Calibri',
    bodyFont: 'Calibri',
  },
};

function buildPaletteFromCompanyTemplate(tpl: CompanyPptxTemplate): ThemePalette {
  return {
    bg: tpl.colors.contentBg || 'FFFFFF',
    titleBg: tpl.colors.coverBg || tpl.colors.dk1 || '0F172A',
    surface: tpl.colors.lt2 || 'F8FAFC',
    border: 'CBD5E1',
    primaryText: tpl.colors.dk1 || '0F172A',
    mutedText: '475569',
    accent: tpl.colors.accent1 || '1D4ED8',
    accentSoft: tpl.colors.lt2 || 'F1F5F9',
    headerBar: tpl.colors.headerBarBg || tpl.colors.dk1 || '0F172A',
    tableHeaderBg: tpl.colors.headerBarBg || tpl.colors.dk1 || '0F172A',
    tableHeaderText: 'FFFFFF',
    tableStripeBg: tpl.colors.lt2 || 'F8FAFC',
    chartColors: [
      tpl.colors.accent1 || '1D4ED8',
      tpl.colors.accent2 || '0284C7',
      tpl.colors.accent3 || 'D97706',
      tpl.colors.accent4 || 'DC2626',
    ],
    headingFont: tpl.fonts.heading || 'Calibri',
    bodyFont: tpl.fonts.body || 'Calibri',
  };
}

function statusColors(status?: 'nominal' | 'caution' | 'critical'): {
  fill: string;
  text: string;
  border: string;
} {
  if (status === 'critical') {
    return { fill: 'FEF2F2', text: 'B91C1C', border: 'FCA5A5' };
  }
  if (status === 'caution') {
    return { fill: 'FFFBEB', text: 'B45309', border: 'FCD34D' };
  }
  return { fill: 'F0FDF4', text: '15803D', border: 'BBF7D0' };
}

interface ScaleCtx {
  sx: number;
  sy: number;
  sf: number;
  slideW: number;
  slideH: number;
}

function addCompanyLogoToSlide(
  slide: PptxGenJS.Slide,
  tpl: CompanyPptxTemplate | null | undefined,
  isCover: boolean,
  sc: ScaleCtx
) {
  if (!tpl || !tpl.logoDataUrl || tpl.logoPositionMode === 'none') return;
  if (
    tpl.logoPositionMode === 'auto' &&
    (tpl.layoutZones?.hasNativeMasterLogo || tpl.layoutZones?.hasNativeHeaderBanner)
  ) {
    return;
  }

  const headerClearY = tpl.layoutZones?.headerClearY ?? 0;
  const footerClearY = tpl.layoutZones?.footerClearY ?? 7.12;
  const topY = headerClearY > 0 ? Math.min(2.0, headerClearY + 0.14) : 0.48;
  const bottomY = tpl.layoutZones?.hasNativeFooterBanner
    ? Math.max(4.5, footerClearY - 0.5)
    : 6.92;

  if (isCover) {
    slide.addImage({
      data: tpl.logoDataUrl,
      x: sc.slideW - 2.35 * sc.sx,
      y: topY * sc.sy,
      w: 1.55 * sc.sx,
      h: 0.65 * sc.sy,
      sizing: { type: 'contain', w: 1.55 * sc.sx, h: 0.65 * sc.sy },
    });
    return;
  }

  const mode = tpl.logoPositionMode;
  if (mode === 'top_left') {
    slide.addImage({
      data: tpl.logoDataUrl,
      x: 0.5 * sc.sx,
      y: topY * sc.sy,
      w: 1.35 * sc.sx,
      h: 0.48 * sc.sy,
      sizing: { type: 'contain', w: 1.35 * sc.sx, h: 0.48 * sc.sy },
    });
  } else if (mode === 'bottom_right') {
    slide.addImage({
      data: tpl.logoDataUrl,
      x: sc.slideW - 1.85 * sc.sx,
      y: bottomY * sc.sy,
      w: 1.35 * sc.sx,
      h: 0.42 * sc.sy,
      sizing: { type: 'contain', w: 1.35 * sc.sx, h: 0.42 * sc.sy },
    });
  } else {
    slide.addImage({
      data: tpl.logoDataUrl,
      x: sc.slideW - 1.95 * sc.sx,
      y: topY * sc.sy,
      w: 1.45 * sc.sx,
      h: 0.48 * sc.sy,
      sizing: { type: 'contain', w: 1.45 * sc.sx, h: 0.48 * sc.sy },
    });
  }
}

interface ContentChromeBounds {
  safeX: number;
  safeW: number;
  titleBottomY: number;
  contentBottomY: number;
}

function addSlideChrome(
  slide: PptxGenJS.Slide,
  dwopSlide: DwopSlide,
  presentation: DwopPresentation,
  palette: ThemePalette,
  footerClassification: string,
  tpl: CompanyPptxTemplate | null | undefined,
  sc: ScaleCtx,
  useNativeGraft: boolean
): ContentChromeBounds {
  const backdrop = tpl ? tpl.contentBackdropDataUrl || tpl.contentBackgroundDataUrl : undefined;
  const hasTemplateChrome = Boolean(tpl && (useNativeGraft || backdrop));

  if (!useNativeGraft) {
    if (backdrop) {
      slide.background = { data: backdrop };
    } else {
      slide.background = { color: palette.bg };
    }
  }

  const tb = tpl?.layoutZones?.titleBox;
  const cb = tpl?.layoutZones?.contentBox;
  const headerClearY = tpl?.layoutZones?.headerClearY ?? 0;
  const footerClearY = tpl?.layoutZones?.footerClearY ?? 7.12;
  const hasHeaderBanner = Boolean(tpl?.layoutZones?.hasNativeHeaderBanner);
  const hasFooterBanner = Boolean(tpl?.layoutZones?.hasNativeFooterBanner);

  const safeX = hasTemplateChrome && cb ? cb.x : 0.5;
  const safeW = hasTemplateChrome && cb ? cb.w : 12.33;
  const maxFooterClearBottom = hasFooterBanner ? footerClearY - 0.28 : 7.04;
  const contentBottomY = hasTemplateChrome
    ? Math.min(maxFooterClearBottom, cb ? cb.y + cb.h : maxFooterClearBottom)
    : 7.0;

  const minTitleBelowBanner = headerClearY > 0 ? headerClearY + 0.25 : 0.28;
  const baseTitleX = hasTemplateChrome && tb ? tb.x : 0.5;
  const baseTitleY = hasTemplateChrome
    ? Math.max(minTitleBelowBanner, tb?.y ?? minTitleBelowBanner)
    : 0.48;
  const baseTitleW = hasTemplateChrome && tb ? tb.w : 12.33;
  const baseTitleH = hasTemplateChrome
    ? headerClearY > 0.8
      ? 0.42
      : tb
        ? Math.min(0.56, tb.h)
        : 0.48
    : 0.48;

  if (!hasTemplateChrome) {
    // Built-in theme Top Header Bar
    slide.addShape('rect', {
      x: 0,
      y: 0,
      w: sc.slideW,
      h: 0.42 * sc.sy,
      fill: { color: palette.headerBar },
      line: { color: palette.headerBar, width: 0 },
    });

    slide.addText(dwopSlide.sectionKicker.toUpperCase(), {
      x: 0.5 * sc.sx,
      y: 0.06 * sc.sy,
      w: 6.5 * sc.sx,
      h: 0.3 * sc.sy,
      fontFace: palette.headingFont,
      fontSize: 10 * sc.sf,
      bold: true,
      color: 'E2E8F0',
      valign: 'middle',
    });

    slide.addText(`${presentation.metadata.wellName}  ·  ${presentation.metadata.rigName}`, {
      x: 7.2 * sc.sx,
      y: 0.06 * sc.sy,
      w: 5.63 * sc.sx,
      h: 0.3 * sc.sy,
      fontFace: palette.bodyFont,
      fontSize: 9.5 * sc.sf,
      color: 'CBD5E1',
      align: 'right',
      valign: 'middle',
    });
  } else {
    const kickerY = Math.max(headerClearY > 0 ? headerClearY + 0.04 : 0.08, baseTitleY - 0.21);
    slide.addText(dwopSlide.sectionKicker.toUpperCase(), {
      x: safeX * sc.sx,
      y: kickerY * sc.sy,
      w: (safeW * 0.55) * sc.sx,
      h: 0.19 * sc.sy,
      fontFace: palette.headingFont,
      fontSize: 8.5 * sc.sf,
      bold: true,
      color: palette.accent,
      valign: 'middle',
    });
    slide.addText(`${presentation.metadata.wellName}  ·  ${presentation.metadata.rigName}`, {
      x: (safeX + safeW * 0.55) * sc.sx,
      y: kickerY * sc.sy,
      w: (safeW * 0.45) * sc.sx,
      h: 0.19 * sc.sy,
      fontFace: palette.bodyFont,
      fontSize: 8.5 * sc.sf,
      color: palette.mutedText,
      align: 'right',
      valign: 'middle',
    });
  }

  const hasLogoTopLeft = Boolean(tpl?.logoDataUrl && tpl.logoPositionMode === 'top_left');
  const hasLogoTopRight = Boolean(
    tpl?.logoDataUrl &&
      ((tpl.logoPositionMode === 'auto' &&
        !tpl.layoutZones?.hasNativeMasterLogo &&
        !hasHeaderBanner) ||
        tpl.logoPositionMode === 'top_right')
  );

  const titleX = hasLogoTopLeft ? (baseTitleX + 1.5) * sc.sx : baseTitleX * sc.sx;
  const titleW = hasLogoTopLeft
    ? Math.max(6.0, baseTitleW - 1.5) * sc.sx
    : hasLogoTopRight
      ? Math.max(6.0, baseTitleW - 1.6) * sc.sx
      : baseTitleW * sc.sx;

  const titleColor = hasTemplateChrome
    ? tpl?.layoutZones?.titleColor || palette.primaryText
    : palette.primaryText;

  slide.addText(dwopSlide.title, {
    x: titleX,
    y: baseTitleY * sc.sy,
    w: titleW,
    h: baseTitleH * sc.sy,
    fontFace: palette.headingFont,
    fontSize: (headerClearY > 0.8 ? 18.5 : 20) * sc.sf,
    bold: true,
    color: titleColor,
    valign: 'middle',
  });

  addCompanyLogoToSlide(slide, tpl, false, sc);

  const takeawayY = baseTitleY + baseTitleH + 0.04;
  const takeawayH = headerClearY > 0.8 ? 0.36 : 0.42;
  let titleBottomY = takeawayY;

  if (dwopSlide.layout !== 'agenda') {
    slide.addShape('rect', {
      x: safeX * sc.sx,
      y: takeawayY * sc.sy,
      w: safeW * sc.sx,
      h: takeawayH * sc.sy,
      fill: { color: palette.accentSoft },
      line: { color: palette.border, width: 0.75 },
    });

    slide.addText(dwopSlide.keyTakeaway, {
      x: (safeX + 0.15) * sc.sx,
      y: (takeawayY + 0.02) * sc.sy,
      w: (safeW - 0.3) * sc.sx,
      h: (takeawayH - 0.04) * sc.sy,
      fontFace: palette.bodyFont,
      fontSize: 10 * sc.sf,
      bold: true,
      color: palette.primaryText,
      valign: 'middle',
    });
    titleBottomY = takeawayY + takeawayH + 0.04;
  } else {
    titleBottomY = baseTitleY + baseTitleH + 0.12;
  }

  // Footer
  if (!hasTemplateChrome) {
    slide.addShape('line', {
      x: safeX * sc.sx,
      y: 7.12 * sc.sy,
      w: safeW * sc.sx,
      h: 0,
      line: { color: palette.border, width: 0.75 },
    });
  }

  const footerY = hasFooterBanner ? Math.max(6.2, footerClearY - 0.25) : 7.16;

  if (!hasFooterBanner) {
    const footerLabel =
      tpl?.footerText ||
      `${presentation.metadata.operator}  ·  ${footerClassification || 'Pre-Spud Technical DWOP'}  ·  ${presentation.metadata.unitSystem}`;

    slide.addText(footerLabel, {
      x: safeX * sc.sx,
      y: footerY * sc.sy,
      w: (safeW - 2.4) * sc.sx,
      h: 0.24 * sc.sy,
      fontFace: palette.bodyFont,
      fontSize: 8.5 * sc.sf,
      color: palette.mutedText,
    });
  }

  const pageNumW = 1.73;
  const pageNumX =
    tpl?.logoDataUrl && tpl.logoPositionMode === 'bottom_right'
      ? safeX + safeW - pageNumW - 1.5
      : safeX + safeW - pageNumW;
  slide.addText(`Slide ${dwopSlide.slideNumber} of ${presentation.slides.length}`, {
    x: pageNumX * sc.sx,
    y: footerY * sc.sy,
    w: pageNumW * sc.sx,
    h: 0.22 * sc.sy,
    fontFace: palette.bodyFont,
    fontSize: 8 * sc.sf,
    bold: true,
    color: palette.mutedText,
    align: 'right',
  });

  return { safeX, safeW, titleBottomY, contentBottomY };
}

function addVectorBhaSchematic(
  slide: PptxGenJS.Slide,
  table: DwopSlide['table'],
  box: { x: number; y: number; w: number; h: number },
  palette: ThemePalette,
  sc: ScaleCtx
) {
  slide.addShape('rect', {
    x: box.x * sc.sx,
    y: box.y * sc.sy,
    w: box.w * sc.sx,
    h: box.h * sc.sy,
    fill: { color: 'FFFFFF' },
    line: { color: palette.border, width: 0.75 },
  });

  slide.addText('BHA STRING SCHEMATIC', {
    x: (box.x + 0.08) * sc.sx,
    y: (box.y + 0.08) * sc.sy,
    w: (box.w - 0.16) * sc.sx,
    h: 0.22 * sc.sy,
    fontFace: palette.headingFont,
    fontSize: 8.5 * sc.sf,
    bold: true,
    color: palette.mutedText,
    align: 'center',
  });

  const rows = (table?.rows || []).slice(0, 15);
  if (rows.length === 0) return;

  const availH = box.h - 0.4;
  const stepH = availH / rows.length;

  rows.forEach((r, idx) => {
    const label = `${r[0] ? r[0] + '. ' : ''}${r[1] || r[0] || ''}`;
    const lower = label.toLowerCase();
    const isBit = lower.includes('bit');
    const isStab = lower.includes('stab');
    const isRssMotor =
      lower.includes('autotrak') || lower.includes('motor') || lower.includes('rss');
    const isMwd =
      lower.includes('ontrak') ||
      lower.includes('lithotrak') ||
      lower.includes('pulser') ||
      lower.includes('mwd') ||
      lower.includes('lwd');

    const barW = isBit ? 0.56 : isStab ? 0.5 : isRssMotor || isMwd ? 0.36 : 0.22;
    const barColor = isBit
      ? 'D97706'
      : isStab
        ? '0284C7'
        : isRssMotor
          ? palette.accent
          : isMwd
            ? '0F766E'
            : '64748B';

    const rowY = box.y + 0.34 + idx * stepH;
    const shapeH = Math.min(stepH * 0.78, 0.26);

    slide.addShape('rect', {
      x: (box.x + 0.42 - barW / 2) * sc.sx,
      y: rowY * sc.sy,
      w: barW * sc.sx,
      h: shapeH * sc.sy,
      fill: { color: barColor },
      line: { color: '334155', width: 0.5 },
    });

    slide.addText(label, {
      x: (box.x + 0.78) * sc.sx,
      y: rowY * sc.sy,
      w: (box.w - 0.86) * sc.sx,
      h: shapeH * sc.sy,
      fontFace: palette.bodyFont,
      fontSize: 7.5 * sc.sf,
      color: palette.primaryText,
      valign: 'middle',
    });
  });
}

function addMetricStrip(
  slide: PptxGenJS.Slide,
  metrics: DwopSlide['metrics'],
  y: number,
  palette: ThemePalette,
  sc: ScaleCtx,
  safeX = 0.5,
  safeW = 12.33
) {
  if (!metrics || metrics.length === 0) return;
  const visible = metrics.slice(0, 4);
  const gap = 0.2 * sc.sx;
  const totalW = safeW * sc.sx;
  const cardW = (totalW - gap * (visible.length - 1)) / visible.length;

  visible.forEach((m, idx) => {
    const x = safeX * sc.sx + idx * (cardW + gap);
    const colStatus = statusColors(m.status);
    slide.addShape('rect', {
      x,
      y: y * sc.sy,
      w: cardW,
      h: 0.78 * sc.sy,
      fill: { color: palette.surface },
      line: { color: m.status ? colStatus.border : palette.border, width: 1 },
    });

    slide.addText(m.label, {
      x: x + 0.14 * sc.sx,
      y: (y + 0.06) * sc.sy,
      w: cardW - 0.28 * sc.sx,
      h: 0.22 * sc.sy,
      fontFace: palette.bodyFont,
      fontSize: 9 * sc.sf,
      bold: true,
      color: palette.mutedText,
    });

    const valueText = m.unit ? `${m.value} ${m.unit}` : m.value;
    slide.addText(valueText, {
      x: x + 0.14 * sc.sx,
      y: (y + 0.32) * sc.sy,
      w: cardW - 0.28 * sc.sx,
      h: 0.36 * sc.sy,
      fontFace: palette.headingFont,
      fontSize: 14.5 * sc.sf,
      bold: true,
      color: m.status && m.status !== 'nominal' ? colStatus.text : palette.primaryText,
    });
  });
}

function addBulletGroupsBox(
  slide: PptxGenJS.Slide,
  groups: DwopSlide['bulletGroups'],
  box: { x: number; y: number; w: number; h: number },
  palette: ThemePalette,
  sc: ScaleCtx
) {
  if (!groups || groups.length === 0) return;
  slide.addShape('rect', {
    x: box.x * sc.sx,
    y: box.y * sc.sy,
    w: box.w * sc.sx,
    h: box.h * sc.sy,
    fill: { color: palette.surface },
    line: { color: palette.border, width: 0.75 },
  });

  const textRuns: PptxGenJS.TextProps[] = [];
  groups.slice(0, 2).forEach((grp, gIdx) => {
    textRuns.push({
      text: grp.heading,
      options: {
        bold: true,
        fontSize: 11 * sc.sf,
        color: palette.accent,
        breakLine: true,
        paraSpaceBefore: gIdx === 0 ? 2 : 8,
        paraSpaceAfter: 3,
      },
    });
    grp.points.slice(0, 6).forEach((pt) => {
      textRuns.push({
        text: pt,
        options: {
          bullet: { indent: 12 },
          fontSize: 10 * sc.sf,
          color: palette.primaryText,
          breakLine: true,
          paraSpaceAfter: 3,
        },
      });
    });
  });

  slide.addText(textRuns, {
    x: (box.x + 0.16) * sc.sx,
    y: (box.y + 0.12) * sc.sy,
    w: (box.w - 0.32) * sc.sx,
    h: (box.h - 0.24) * sc.sy,
    fontFace: palette.bodyFont,
    valign: 'top',
  });
}

function addFormattedTable(
  slide: PptxGenJS.Slide,
  table: NonNullable<DwopSlide['table']>,
  box: { x: number; y: number; w: number; h: number },
  palette: ThemePalette,
  sc: ScaleCtx,
  maxRows = 14,
  compactFont = false
) {
  let startY = box.y;
  if (table.title) {
    slide.addText(table.title, {
      x: box.x * sc.sx,
      y: startY * sc.sy,
      w: box.w * sc.sx,
      h: 0.26 * sc.sy,
      fontFace: palette.headingFont,
      fontSize: 10.5 * sc.sf,
      bold: true,
      color: palette.primaryText,
    });
    startY += 0.28;
  }

  const colCount = Math.max(1, table.headers.length);
  const colW = Array.from({ length: colCount }, () => (box.w * sc.sx) / colCount);

  const fontSizeHeader = (compactFont ? 8.5 : 9.2) * sc.sf;
  const fontSizeCell = (compactFont ? 8 : 8.8) * sc.sf;

  const rows: PptxGenJS.TableRow[] = [];
  rows.push(
    table.headers.map((h) => ({
      text: h,
      options: {
        fill: { color: palette.tableHeaderBg },
        color: palette.tableHeaderText,
        bold: true,
        fontSize: fontSizeHeader,
        fontFace: palette.headingFont,
        valign: 'middle',
        margin: [3, 4, 3, 4],
      },
    }))
  );

  table.rows.slice(0, maxRows).forEach((row, rIdx) => {
    const defaultBg = rIdx % 2 === 1 ? palette.tableStripeBg : 'FFFFFF';
    const normalizedRow = Array.from({ length: colCount }, (_, cIdx) => row[cIdx] ?? '');
    rows.push(
      normalizedRow.map((cell) => {
        const upper = cell.trim().toUpperCase();
        let bg = defaultBg;
        let textColor = palette.primaryText;
        let isBold = false;
        let align: 'left' | 'center' = 'left';

        if (
          upper === 'FAIL' ||
          upper === 'HIGH' ||
          upper.includes('CRITICAL') ||
          upper.includes('STOP')
        ) {
          bg = 'FEE2E2';
          textColor = 'B91C1C';
          isBold = true;
          align = 'center';
        } else if (
          upper === 'WARN' ||
          upper === 'MODERATE' ||
          upper.includes('WATCH') ||
          upper.includes('CAUTION')
        ) {
          bg = 'FEF3C7';
          textColor = 'B45309';
          isBold = true;
          align = 'center';
        } else if (upper === 'PASS' || upper === 'LOW' || upper === 'NOMINAL') {
          bg = 'DCFCE7';
          textColor = '15803D';
          isBold = true;
          align = 'center';
        }

        return {
          text: cell,
          options: {
            fill: { color: bg },
            color: textColor,
            bold: isBold,
            fontSize: fontSizeCell,
            fontFace: palette.bodyFont,
            align,
            valign: 'middle',
            margin: [2, 4, 2, 4],
          },
        };
      })
    );
  });

  slide.addTable(rows, {
    x: box.x * sc.sx,
    y: startY * sc.sy,
    w: box.w * sc.sx,
    colW,
    border: { type: 'solid', color: palette.border, pt: 0.75 },
    autoPage: false,
  });
}

function addEmbeddedChart(
  slide: PptxGenJS.Slide,
  chartData: NonNullable<DwopSlide['chartData']>,
  box: { x: number; y: number; w: number; h: number },
  palette: ThemePalette,
  sc: ScaleCtx
) {
  if (!chartData.series || chartData.series.length === 0) return;

  const chartSeries = chartData.series
    .filter((s) => s.points && s.points.length > 0)
    .map((s) => ({
      name: s.name,
      labels: s.points.map((p) => String(p.x)),
      values: s.points.map((p) => Number(p.y)),
    }));

  if (chartSeries.length === 0) return;

  slide.addShape('rect', {
    x: box.x * sc.sx,
    y: box.y * sc.sy,
    w: box.w * sc.sx,
    h: box.h * sc.sy,
    fill: { color: 'FFFFFF' },
    line: { color: palette.border, width: 0.75 },
  });

  slide.addChart('line', chartSeries, {
    x: (box.x + 0.1) * sc.sx,
    y: (box.y + 0.1) * sc.sy,
    w: (box.w - 0.2) * sc.sx,
    h: (box.h - 0.2) * sc.sy,
    showTitle: true,
    title: chartData.title,
    titleFontFace: palette.headingFont,
    titleFontSize: 11 * sc.sf,
    titleColor: palette.primaryText,
    showLegend: true,
    legendPos: 'b',
    legendFontSize: 8.5 * sc.sf,
    catAxisTitle: chartData.xLabel,
    showCatAxisTitle: true,
    catAxisTitleFontSize: 9 * sc.sf,
    valAxisTitle: chartData.yLabel,
    showValAxisTitle: true,
    valAxisTitleFontSize: 9 * sc.sf,
    lineSize: 2.5,
    lineSmooth: false,
    lineDataSymbol: 'circle',
    lineDataSymbolSize: 6,
    chartColors: palette.chartColors,
  });
}

const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PML_NS = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const DML_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';

function xmlDirectChildren(el: Element, localName?: string): Element[] {
  const out: Element[] = [];
  for (let i = 0; i < el.children.length; i++) {
    const c = el.children[i];
    if (!localName || c.localName === localName) {
      out.push(c);
    }
  }
  return out;
}

function xmlFirstByLocalName(root: Document | Element, localName: string): Element | null {
  const list = root.getElementsByTagName('*');
  for (let i = 0; i < list.length; i++) {
    if (list[i].localName === localName) return list[i];
  }
  return null;
}

function rewriteSlideTargetPrefixes(target: string, prefixMap: { charts: Map<string, string>; media: Map<string, string>; embeddings: Map<string, string>; notes: Map<string, string> }): string {
  const clean = target.replace(/\\/g, '/');
  for (const [oldT, newT] of prefixMap.media.entries()) {
    if (clean === oldT || clean.endsWith('/' + oldT.split('/').pop())) return newT;
  }
  for (const [oldT, newT] of prefixMap.charts.entries()) {
    if (clean === oldT || clean.endsWith('/' + oldT.split('/').pop())) return newT;
  }
  for (const [oldT, newT] of prefixMap.embeddings.entries()) {
    if (clean === oldT || clean.endsWith('/' + oldT.split('/').pop())) return newT;
  }
  for (const [oldT, newT] of prefixMap.notes.entries()) {
    if (clean === oldT || clean.endsWith('/' + oldT.split('/').pop())) return newT;
  }
  return target;
}

function collectEmbeddedRelIds(node: Element, out: Set<string>) {
  for (let i = 0; i < node.attributes.length; i++) {
    const a = node.attributes[i];
    if ((a.localName === 'embed' || a.localName === 'link' || a.localName === 'id') && a.value) {
      out.add(a.value);
    }
  }
  for (let i = 0; i < node.children.length; i++) {
    collectEmbeddedRelIds(node.children[i], out);
  }
}

function remapNodeRelIdsAndShapeIds(node: Element, ridMap: Map<string, string>, idOffset: number) {
  for (let i = 0; i < node.attributes.length; i++) {
    const a = node.attributes[i];
    if ((a.localName === 'embed' || a.localName === 'link' || a.localName === 'id') && ridMap.has(a.value)) {
      a.value = ridMap.get(a.value)!;
    }
  }
  if (node.localName === 'cNvPr') {
    const curId = Number(node.getAttribute('id') || 0);
    node.setAttribute('id', String(curId + idOffset));
  }
  for (let i = 0; i < node.children.length; i++) {
    remapNodeRelIdsAndShapeIds(node.children[i], ridMap, idOffset);
  }
}

async function graftDwopSlidesIntoOriginalTemplate(
  tpl: CompanyPptxTemplate,
  genBuffer: ArrayBuffer,
  presentation: DwopPresentation
): Promise<Blob> {
  if (!tpl.rawTemplateBase64) {
    throw new Error('Original template archive not available.');
  }

  const origZip = await JSZip.loadAsync(tpl.rawTemplateBase64, { base64: true });
  const genZip = await JSZip.loadAsync(genBuffer);
  const parser = new DOMParser();
  const serializer = new XMLSerializer();

  const origPresFile = origZip.file('ppt/presentation.xml');
  const origPresRelsFile = origZip.file('ppt/_rels/presentation.xml.rels');
  const origCtFile = origZip.file('[Content_Types].xml');
  if (!origPresFile || !origPresRelsFile || !origCtFile) {
    throw new Error('Original PowerPoint archive is missing required presentation parts.');
  }

  const origPresDoc = parser.parseFromString(await origPresFile.async('string'), 'application/xml');
  const origPresRelsDoc = parser.parseFromString(
    await origPresRelsFile.async('string'),
    'application/xml'
  );
  const origCtDoc = parser.parseFromString(await origCtFile.async('string'), 'application/xml');

  const genCtFile = genZip.file('[Content_Types].xml');
  const genCtDoc = genCtFile
    ? parser.parseFromString(await genCtFile.async('string'), 'application/xml')
    : null;

  // Read original slide1 path for optional slide1-hosted non-placeholder branding extraction
  const origSldIds = Array.from(origPresDoc.getElementsByTagName('*')).filter(
    (el) => el.localName === 'sldId'
  );
  const origPresRelEls = Array.from(origPresRelsDoc.getElementsByTagName('*')).filter(
    (el) => el.localName === 'Relationship'
  );
  let firstOrigSlidePath: string | null = null;
  if (origSldIds.length > 0) {
    const rid =
      origSldIds[0].getAttribute('r:id') || origSldIds[0].getAttributeNS(REL_NS, 'id') || '';
    const rel = origPresRelEls.find((r) => r.getAttribute('Id') === rid);
    const target = rel?.getAttribute('Target') || '';
    if (target) {
      firstOrigSlidePath = target.startsWith('/') ? target.slice(1) : `ppt/${target.replace(/^\.\.\//, '')}`;
    }
  }
  if (!firstOrigSlidePath) {
    const candidates = Object.keys(origZip.files)
      .filter((p) => /^ppt\/slides\/slide\d+\.xml$/i.test(p))
      .sort((a, b) => Number(a.match(/\d+/)?.[0] || 0) - Number(b.match(/\d+/)?.[0] || 0));
    firstOrigSlidePath = candidates[0] || null;
  }

  // Extract native non-placeholder header/footer chrome from slide1 if template stores chrome on slide1.xml
  let slide1BgEl: Element | null = null;
  const slide1ChromeNodes: Element[] = [];
  const slide1ChromeRels: { id: string; type: string; target: string; targetMode?: string }[] = [];
  let forceCloneSlide1Chrome = Boolean(tpl.layoutSelection?.copySlide1ChromeToContent);
  let firstOrigSlideLayoutPath: string | null = null;

  if (firstOrigSlidePath && origZip.file(firstOrigSlidePath)) {
    const s1XmlStr = await origZip.file(firstOrigSlidePath)!.async('string');
    const s1Doc = parser.parseFromString(s1XmlStr, 'application/xml');
    const s1CSld = xmlFirstByLocalName(s1Doc, 'cSld');
    const s1SpTree = s1CSld ? xmlDirectChildren(s1CSld, 'spTree')[0] : null;
    const s1Name = firstOrigSlidePath.split('/').pop()!;
    const s1RelsFile = origZip.file(`ppt/slides/_rels/${s1Name}.rels`);
    const s1RelsMap = new Map<string, { type: string; target: string; targetMode?: string }>();
    if (s1RelsFile) {
      const s1RelsDoc = parser.parseFromString(await s1RelsFile.async('string'), 'application/xml');
      for (const rel of xmlDirectChildren(s1RelsDoc.documentElement, 'Relationship')) {
        const id = rel.getAttribute('Id') || '';
        const type = rel.getAttribute('Type') || '';
        const target = rel.getAttribute('Target') || '';
        const targetMode = rel.getAttribute('TargetMode') || undefined;
        if (id && target) {
          s1RelsMap.set(id, { type, target, targetMode });
          if (type.includes('slideLayout') && !firstOrigSlideLayoutPath) {
            firstOrigSlideLayoutPath = target.startsWith('/')
              ? target.slice(1)
              : `ppt/${target.replace(/^\.\.\//, '')}`;
          }
        }
      }
    }

    // Dynamic fallback: if slide1 carries graphical branding while contentLayout & its master have none, clone slide1 chrome onto every slide
    if (!forceCloneSlide1Chrome && s1SpTree) {
      const s1HasGraphic =
        s1XmlStr.includes('<p:pic') || s1XmlStr.includes('blipFill') || s1XmlStr.includes('custGeom');
      const checkContentLayout =
        tpl.layoutSelection?.contentLayoutPath || 'ppt/slideLayouts/slideLayout2.xml';
      const contentLayoutStr = (await origZip.file(checkContentLayout)?.async('string')) || '';
      const masterStr =
        (await origZip.file('ppt/slideMasters/slideMaster1.xml')?.async('string')) || '';
      const layoutOrMasterHasGraphic =
        contentLayoutStr.includes('<p:pic') ||
        contentLayoutStr.includes('blipFill') ||
        masterStr.includes('<p:pic') ||
        masterStr.includes('blipFill') ||
        masterStr.includes('custGeom');
      if (s1HasGraphic && !layoutOrMasterHasGraphic) {
        forceCloneSlide1Chrome = true;
      }
    }

    const s1SldSz = xmlFirstByLocalName(origPresDoc, 'sldSz');
    const cyEmu = Number(s1SldSz?.getAttribute('cy') || 6858000);
    const neededRIds = new Set<string>();

    const shouldCloneFromSlide1 = Boolean(
      forceCloneSlide1Chrome || !tpl.layoutSelection?.coverLayoutPath
    );

    if (shouldCloneFromSlide1 && s1CSld) {
      const bg = xmlDirectChildren(s1CSld, 'bg')[0];
      if (bg) {
        slide1BgEl = bg.cloneNode(true) as Element;
        collectEmbeddedRelIds(slide1BgEl, neededRIds);
      }
    }

    if (forceCloneSlide1Chrome && s1SpTree) {
      for (const child of xmlDirectChildren(s1SpTree)) {
        if (child.localName === 'nvGrpSpPr' || child.localName === 'grpSpPr') continue;
        // Skip placeholder boxes from slide1 sample
        if (xmlFirstByLocalName(child, 'ph')) continue;

        if (child.localName === 'sp') {
          const spPr = xmlDirectChildren(child, 'spPr')[0];
          const xfrm = spPr ? xmlDirectChildren(spPr, 'xfrm')[0] : null;
          const off = xfrm ? xmlDirectChildren(xfrm, 'off')[0] : null;
          const ext = xfrm ? xmlDirectChildren(xfrm, 'ext')[0] : null;
          const yEmu = Number(off?.getAttribute('y') || 0);
          const hEmu = Number(ext?.getAttribute('cy') || 0);
          const textLen = Array.from(child.getElementsByTagName('*'))
            .filter((el) => el.localName === 't')
            .map((t) => (t.textContent || '').trim())
            .join('').length;
          const isMiddleSampleText =
            textLen > 0 && yEmu > cyEmu * 0.18 && yEmu + hEmu < cyEmu * 0.88 && hEmu < cyEmu * 0.75;
          if (isMiddleSampleText) continue;
        }

        const cloned = child.cloneNode(true) as Element;
        collectEmbeddedRelIds(cloned, neededRIds);
        slide1ChromeNodes.push(cloned);
      }
    }

    const ridRemap = new Map<string, string>();
    let rCounter = 1;
    neededRIds.forEach((oldRid) => {
      const relInfo = s1RelsMap.get(oldRid);
      if (relInfo && !relInfo.type.includes('slideLayout') && !relInfo.type.includes('notesSlide')) {
        const newRid = `rIdOrigS1_${rCounter++}`;
        ridRemap.set(oldRid, newRid);
        slide1ChromeRels.push({
          id: newRid,
          type: relInfo.type,
          target: relInfo.target,
          targetMode: relInfo.targetMode,
        });
      }
    });

    if (slide1BgEl) remapNodeRelIdsAndShapeIds(slide1BgEl, ridRemap, 20000);
    slide1ChromeNodes.forEach((n, idx) => remapNodeRelIdsAndShapeIds(n, ridRemap, 20100 + idx * 100));
  }

  // Remove old sample slides and their rels from origZip
  for (const pathKey of Object.keys(origZip.files)) {
    if (
      /^ppt\/slides\/slide\d+\.xml$/i.test(pathKey) ||
      /^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/i.test(pathKey)
    ) {
      origZip.remove(pathKey);
    }
  }

  // Copy generated media, charts, embeddings, notesMasters (if needed), notesSlides with dwop_ prefix
  const prefixMap = {
    media: new Map<string, string>(),
    charts: new Map<string, string>(),
    embeddings: new Map<string, string>(),
    notes: new Map<string, string>(),
  };

  for (const genPath of Object.keys(genZip.files)) {
    if (genZip.files[genPath].dir) continue;
    if (genPath.startsWith('ppt/media/')) {
      const name = genPath.split('/').pop()!;
      const newPath = `ppt/media/dwop_${name}`;
      prefixMap.media.set(`../media/${name}`, `../media/dwop_${name}`);
      origZip.file(newPath, await genZip.files[genPath].async('uint8array'));
    } else if (genPath.startsWith('ppt/embeddings/')) {
      const name = genPath.split('/').pop()!;
      const newPath = `ppt/embeddings/dwop_${name}`;
      prefixMap.embeddings.set(`../embeddings/${name}`, `../embeddings/dwop_${name}`);
      origZip.file(newPath, await genZip.files[genPath].async('uint8array'));
    } else if (/^ppt\/charts\/chart\d+\.xml$/i.test(genPath)) {
      const name = genPath.split('/').pop()!;
      prefixMap.charts.set(`../charts/${name}`, `../charts/dwop_${name}`);
    } else if (/^ppt\/notesSlides\/notesSlide\d+\.xml$/i.test(genPath)) {
      const name = genPath.split('/').pop()!;
      prefixMap.notes.set(`../notesSlides/${name}`, `../notesSlides/dwop_${name}`);
    }
  }

  // Copy charts & chart rels with rewritten targets
  for (const genPath of Object.keys(genZip.files)) {
    if (genZip.files[genPath].dir) continue;
    if (/^ppt\/charts\/chart\d+\.xml$/i.test(genPath)) {
      const name = genPath.split('/').pop()!;
      origZip.file(`ppt/charts/dwop_${name}`, await genZip.files[genPath].async('uint8array'));
    } else if (/^ppt\/charts\/_rels\/chart\d+\.xml\.rels$/i.test(genPath)) {
      const name = genPath.split('/').pop()!;
      const relDoc = parser.parseFromString(await genZip.files[genPath].async('string'), 'application/xml');
      for (const rel of xmlDirectChildren(relDoc.documentElement, 'Relationship')) {
        const tgt = rel.getAttribute('Target') || '';
        rel.setAttribute('Target', rewriteSlideTargetPrefixes(tgt, prefixMap));
      }
      origZip.file(`ppt/charts/_rels/dwop_${name}`, serializer.serializeToString(relDoc));
    }
  }

  // Ensure a valid notesMaster exists if notesSlides exist
  const hasOrigNotesMaster = Object.keys(origZip.files).some((p) =>
    /^ppt\/notesMasters\/notesMaster\d+\.xml$/i.test(p)
  );
  const origNotesMasterPath =
    Object.keys(origZip.files).find((p) => /^ppt\/notesMasters\/notesMaster\d+\.xml$/i.test(p)) ||
    'ppt/notesMasters/notesMaster1.xml';

  if (!hasOrigNotesMaster) {
    const origThemes = Object.keys(origZip.files)
      .filter((p) => /^ppt\/theme\/theme\d+\.xml$/i.test(p))
      .sort();
    const firstOrigTheme = origThemes[0]?.split('/').pop() || 'theme1.xml';

    for (const genPath of Object.keys(genZip.files)) {
      if (genZip.files[genPath].dir) continue;
      if (genPath === 'ppt/notesMasters/_rels/notesMaster1.xml.rels') {
        const nmRelDoc = parser.parseFromString(
          await genZip.files[genPath].async('string'),
          'application/xml'
        );
        for (const rel of xmlDirectChildren(nmRelDoc.documentElement, 'Relationship')) {
          if ((rel.getAttribute('Type') || '').includes('theme')) {
            rel.setAttribute('Target', `../theme/${firstOrigTheme}`);
          }
        }
        origZip.file(genPath, serializer.serializeToString(nmRelDoc));
      } else if (genPath.startsWith('ppt/notesMasters/')) {
        origZip.file(genPath, await genZip.files[genPath].async('uint8array'));
      }
    }
  }

  // Copy notesSlides with rewritten targets
  for (const genPath of Object.keys(genZip.files)) {
    if (genZip.files[genPath].dir) continue;
    if (/^ppt\/notesSlides\/notesSlide\d+\.xml$/i.test(genPath)) {
      const name = genPath.split('/').pop()!;
      origZip.file(`ppt/notesSlides/dwop_${name}`, await genZip.files[genPath].async('uint8array'));
    } else if (/^ppt\/notesSlides\/_rels\/notesSlide\d+\.xml\.rels$/i.test(genPath)) {
      const name = genPath.split('/').pop()!;
      const relDoc = parser.parseFromString(await genZip.files[genPath].async('string'), 'application/xml');
      for (const rel of xmlDirectChildren(relDoc.documentElement, 'Relationship')) {
        const type = rel.getAttribute('Type') || '';
        if (type.includes('notesMaster')) {
          rel.setAttribute('Target', `../notesMasters/${origNotesMasterPath.split('/').pop()}`);
        }
      }
      origZip.file(`ppt/notesSlides/_rels/dwop_${name}`, serializer.serializeToString(relDoc));
    }
  }

  // Determine available layout files in origZip
  const origLayouts = Object.keys(origZip.files)
    .filter((p) => /^ppt\/slideLayouts\/slideLayout\d+\.xml$/i.test(p))
    .sort((a, b) => Number(a.match(/\d+/)?.[0] || 0) - Number(b.match(/\d+/)?.[0] || 0));
  const fallbackLayout = origLayouts[0] || 'ppt/slideLayouts/slideLayout1.xml';

  const pickLayoutPath = (dwopSlide: DwopSlide | undefined): string => {
    if (forceCloneSlide1Chrome && firstOrigSlideLayoutPath && origZip.file(firstOrigSlideLayoutPath)) {
      return firstOrigSlideLayoutPath;
    }
    const sel = tpl.layoutSelection;
    if (!dwopSlide || !sel) return fallbackLayout;
    if (dwopSlide.layout === 'title') {
      return sel.coverLayoutPath && origZip.file(sel.coverLayoutPath)
        ? sel.coverLayoutPath
        : fallbackLayout;
    }
    if (dwopSlide.layout === 'section_divider') {
      return sel.sectionLayoutPath && origZip.file(sel.sectionLayoutPath)
        ? sel.sectionLayoutPath
        : sel.contentLayoutPath && origZip.file(sel.contentLayoutPath)
          ? sel.contentLayoutPath
          : fallbackLayout;
    }
    if (dwopSlide.layout === 'closing') {
      return sel.closingLayoutPath && origZip.file(sel.closingLayoutPath)
        ? sel.closingLayoutPath
        : sel.coverLayoutPath && origZip.file(sel.coverLayoutPath)
          ? sel.coverLayoutPath
          : fallbackLayout;
    }
    return sel.contentLayoutPath && origZip.file(sel.contentLayoutPath)
      ? sel.contentLayoutPath
      : fallbackLayout;
  };

  // Discover generated slides in order
  const genSlidePaths = Object.keys(genZip.files)
    .filter((p) => /^ppt\/slides\/slide\d+\.xml$/i.test(p))
    .sort((a, b) => Number(a.match(/\d+/)?.[0] || 0) - Number(b.match(/\d+/)?.[0] || 0));

  // Clear old <p:sldId> entries in presentation.xml and slide rels in presentation.xml.rels
  let sldIdLst = xmlFirstByLocalName(origPresDoc, 'sldIdLst');
  if (!sldIdLst) {
    sldIdLst = origPresDoc.createElementNS(PML_NS, 'p:sldIdLst');
    origPresDoc.documentElement.appendChild(sldIdLst);
  }
  while (sldIdLst.firstChild) {
    sldIdLst.removeChild(sldIdLst.firstChild);
  }

  for (const rel of xmlDirectChildren(origPresRelsDoc.documentElement, 'Relationship')) {
    const type = rel.getAttribute('Type') || '';
    if (type.includes('/slide') && !type.includes('slideMaster') && !type.includes('slideLayout')) {
      origPresRelsDoc.documentElement.removeChild(rel);
    }
  }

  const graftedSlideCtPaths: string[] = [];

  for (let i = 0; i < genSlidePaths.length; i++) {
    const genPath = genSlidePaths[i];
    const slideName = genPath.split('/').pop()!;
    const outSlidePath = `ppt/slides/${slideName}`;
    const outRelsPath = `ppt/slides/_rels/${slideName}.rels`;
    graftedSlideCtPaths.push(`/${outSlidePath}`);

    const sDoc = parser.parseFromString(await genZip.files[genPath].async('string'), 'application/xml');
    const cSld = xmlFirstByLocalName(sDoc, 'cSld');
    const spTree = cSld ? xmlDirectChildren(cSld, 'spTree')[0] : null;

    if (cSld) {
      // Remove any solid/opaque background emitted by PptxGenJS so original layout/master shows cleanly
      const existingBg = xmlDirectChildren(cSld, 'bg')[0];
      if (existingBg) cSld.removeChild(existingBg);

      if (slide1BgEl && (forceCloneSlide1Chrome || i === 0)) {
        const importedBg = sDoc.importNode(slide1BgEl, true);
        cSld.insertBefore(importedBg, cSld.firstChild);
      }
    }

    if (spTree && slide1ChromeNodes.length > 0 && forceCloneSlide1Chrome) {
      // Insert cloned slide1 branding behind all DWOP text/tables/charts
      const firstShapeChild = xmlDirectChildren(spTree).find(
        (c) => c.localName !== 'nvGrpSpPr' && c.localName !== 'grpSpPr'
      );
      for (const chromeNode of slide1ChromeNodes) {
        const imported = sDoc.importNode(chromeNode, true);
        if (firstShapeChild) {
          spTree.insertBefore(imported, firstShapeChild);
        } else {
          spTree.appendChild(imported);
        }
      }
    }

    origZip.file(outSlidePath, serializer.serializeToString(sDoc));

    // Rewrite slide relationships to point to original template layout + dwop_-prefixed assets
    const genRelsFile = genZip.file(`ppt/slides/_rels/${slideName}.rels`);
    const relDoc = genRelsFile
      ? parser.parseFromString(await genRelsFile.async('string'), 'application/xml')
      : parser.parseFromString(
          `<Relationships xmlns="${PKG_REL_NS}"></Relationships>`,
          'application/xml'
        );

    const targetLayoutPath = pickLayoutPath(presentation.slides[i]);
    const relTargetLayout = `../slideLayouts/${targetLayoutPath.split('/').pop()}`;

    let hasLayoutRel = false;
    for (const rel of xmlDirectChildren(relDoc.documentElement, 'Relationship')) {
      const type = rel.getAttribute('Type') || '';
      const tgt = rel.getAttribute('Target') || '';
      if (type.includes('slideLayout')) {
        rel.setAttribute('Target', relTargetLayout);
        hasLayoutRel = true;
      } else {
        rel.setAttribute('Target', rewriteSlideTargetPrefixes(tgt, prefixMap));
      }
    }

    if (!hasLayoutRel) {
      const lRel = relDoc.createElementNS(PKG_REL_NS, 'Relationship');
      lRel.setAttribute('Id', 'rIdOrigLayout');
      lRel.setAttribute('Type', `${REL_NS}/slideLayout`);
      lRel.setAttribute('Target', relTargetLayout);
      relDoc.documentElement.appendChild(lRel);
    }

    if (
      slide1ChromeRels.length > 0 &&
      (forceCloneSlide1Chrome || (slide1BgEl && i === 0))
    ) {
      for (const cr of slide1ChromeRels) {
        const relEl = relDoc.createElementNS(PKG_REL_NS, 'Relationship');
        relEl.setAttribute('Id', cr.id);
        relEl.setAttribute('Type', cr.type);
        relEl.setAttribute('Target', cr.target);
        if (cr.targetMode) relEl.setAttribute('TargetMode', cr.targetMode);
        relDoc.documentElement.appendChild(relEl);
      }
    }

    origZip.file(outRelsPath, serializer.serializeToString(relDoc));

    // Register slide in presentation.xml + presentation.xml.rels
    const presRid = `rIdDwopSld${i + 1}`;
    const sldIdEl = origPresDoc.createElementNS(PML_NS, 'p:sldId');
    sldIdEl.setAttribute('id', String(256 + i));
    sldIdEl.setAttributeNS(REL_NS, 'r:id', presRid);
    sldIdLst.appendChild(sldIdEl);

    const pRel = origPresRelsDoc.createElementNS(PKG_REL_NS, 'Relationship');
    pRel.setAttribute('Id', presRid);
    pRel.setAttribute('Type', `${REL_NS}/slide`);
    pRel.setAttribute('Target', `slides/${slideName}`);
    origPresRelsDoc.documentElement.appendChild(pRel);
  }

  // Ensure presentation.xml also registers notesMasterIdLst if notesMaster was copied
  if (!hasOrigNotesMaster && origZip.file('ppt/notesMasters/notesMaster1.xml')) {
    const hasNotesMasterRel = xmlDirectChildren(origPresRelsDoc.documentElement, 'Relationship').some(
      (r) => (r.getAttribute('Type') || '').includes('notesMaster')
    );
    if (!hasNotesMasterRel) {
      const nmRel = origPresRelsDoc.createElementNS(PKG_REL_NS, 'Relationship');
      nmRel.setAttribute('Id', 'rIdDwopNotesMaster');
      nmRel.setAttribute('Type', `${REL_NS}/notesMaster`);
      nmRel.setAttribute('Target', 'notesMasters/notesMaster1.xml');
      origPresRelsDoc.documentElement.appendChild(nmRel);
    }
    let notesMasterIdLst = xmlFirstByLocalName(origPresDoc, 'notesMasterIdLst');
    if (!notesMasterIdLst) {
      notesMasterIdLst = origPresDoc.createElementNS(PML_NS, 'p:notesMasterIdLst');
      const nmId = origPresDoc.createElementNS(PML_NS, 'p:notesMasterId');
      nmId.setAttributeNS(REL_NS, 'r:id', 'rIdDwopNotesMaster');
      notesMasterIdLst.appendChild(nmId);
      const sldMasterIdLst = xmlFirstByLocalName(origPresDoc, 'sldMasterIdLst');
      if (sldMasterIdLst && sldMasterIdLst.nextSibling) {
        origPresDoc.documentElement.insertBefore(notesMasterIdLst, sldMasterIdLst.nextSibling);
      } else {
        origPresDoc.documentElement.insertBefore(notesMasterIdLst, sldIdLst);
      }
    }
  }

  // Update [Content_Types].xml
  const ctRoot = origCtDoc.documentElement;

  // Convert .potx main template content type to standard presentation main type
  for (const ov of xmlDirectChildren(ctRoot, 'Override')) {
    const pn = ov.getAttribute('PartName') || '';
    const ct = ov.getAttribute('ContentType') || '';
    if (ct.includes('presentationml.template.main+xml')) {
      ov.setAttribute(
        'ContentType',
        'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml'
      );
    }
    if (/^\/ppt\/slides\/slide\d+\.xml$/i.test(pn) || /^\/ppt\/notesSlides\/notesSlide\d+\.xml$/i.test(pn)) {
      ctRoot.removeChild(ov);
    }
  }

  // Merge missing <Default> extensions (png, xlsx, etc.) from genCtDoc
  if (genCtDoc) {
    const existingExts = new Set(
      xmlDirectChildren(ctRoot, 'Default').map((d) =>
        (d.getAttribute('Extension') || '').toLowerCase()
      )
    );
    for (const defEl of xmlDirectChildren(genCtDoc.documentElement, 'Default')) {
      const ext = (defEl.getAttribute('Extension') || '').toLowerCase();
      if (ext && !existingExts.has(ext)) {
        ctRoot.appendChild(origCtDoc.importNode(defEl, true));
        existingExts.add(ext);
      }
    }
  }

  // Add <Override> for grafted slides, charts, notesSlides, notesMasters
  const existingOverrides = new Set(
    xmlDirectChildren(ctRoot, 'Override').map((o) => o.getAttribute('PartName') || '')
  );

  const addOverrideIfMissing = (partName: string, contentType: string) => {
    if (existingOverrides.has(partName)) return;
    const ov = origCtDoc.createElementNS(CT_NS, 'Override');
    ov.setAttribute('PartName', partName);
    ov.setAttribute('ContentType', contentType);
    ctRoot.appendChild(ov);
    existingOverrides.add(partName);
  };

  for (const pn of graftedSlideCtPaths) {
    addOverrideIfMissing(
      pn,
      'application/vnd.openxmlformats-officedocument.presentationml.slide+xml'
    );
  }
  for (const p of Object.keys(origZip.files)) {
    if (/^ppt\/charts\/dwop_chart\d+\.xml$/i.test(p)) {
      addOverrideIfMissing(
        `/${p}`,
        'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'
      );
    } else if (/^ppt\/notesSlides\/dwop_notesSlide\d+\.xml$/i.test(p)) {
      addOverrideIfMissing(
        `/${p}`,
        'application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml'
      );
    } else if (/^ppt\/notesMasters\/notesMaster\d+\.xml$/i.test(p)) {
      addOverrideIfMissing(
        `/${p}`,
        'application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml'
      );
    }
  }

  origZip.file('ppt/presentation.xml', serializer.serializeToString(origPresDoc));
  origZip.file('ppt/_rels/presentation.xml.rels', serializer.serializeToString(origPresRelsDoc));
  origZip.file('[Content_Types].xml', serializer.serializeToString(origCtDoc));

  void DML_NS;

  return await origZip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  });
}

function downloadBlobFile(blob: Blob, fileName: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  window.setTimeout(() => URL.revokeObjectURL(url), 4000);
}

export async function exportDwopToPptx(
  presentation: DwopPresentation,
  uploadedDocs: UploadedEngineeringDoc[],
  themeKey: DeckTheme,
  footerClassification: string,
  companyTemplate?: CompanyPptxTemplate | null
): Promise<void> {
  const pptx = new PptxGenJS();

  const useCustom = themeKey === 'company_template' && Boolean(companyTemplate);
  const tpl = useCustom ? companyTemplate! : null;
  const useNativeGraft = Boolean(tpl?.rawTemplateBase64);

  const slideW = tpl?.slideWidthIn || 13.333;
  const slideH = tpl?.slideHeightIn || 7.5;
  const sc: ScaleCtx = {
    sx: slideW / 13.333,
    sy: slideH / 7.5,
    sf: Math.min(slideW / 13.333, slideH / 7.5, 1),
    slideW,
    slideH,
  };

  if (tpl) {
    pptx.defineLayout({ name: 'COMPANY_TEMPLATE', width: slideW, height: slideH });
    pptx.layout = 'COMPANY_TEMPLATE';
  } else {
    pptx.layout = 'LAYOUT_16x9';
  }

  pptx.author = presentation.metadata.operator || 'Drilling Engineering Team';
  pptx.company = presentation.metadata.operator || 'Well Engineering';
  pptx.subject = `DWOP Presentation — ${presentation.metadata.wellName}`;
  pptx.title = presentation.wellTitle;

  const palette = tpl
    ? buildPaletteFromCompanyTemplate(tpl)
    : BUILTIN_THEMES[themeKey === 'company_template' ? 'executive_navy' : themeKey] ||
      BUILTIN_THEMES.executive_navy;

  const assetMap = new Map<string, UploadedEngineeringDoc>();
  uploadedDocs.forEach((doc) => assetMap.set(doc.id, doc));

  const headerClearY = tpl?.layoutZones?.headerClearY ?? 0;
  const footerClearY = tpl?.layoutZones?.footerClearY ?? 7.12;
  const hasHeaderBanner = Boolean(tpl?.layoutZones?.hasNativeHeaderBanner);
  const hasFooterBanner = Boolean(tpl?.layoutZones?.hasNativeFooterBanner);

  for (const dwopSlide of presentation.slides) {
    const slide = pptx.addSlide();

    if (dwopSlide.speakerNotes) {
      slide.addNotes(dwopSlide.speakerNotes);
    }

    const coverBackdrop = tpl ? tpl.coverBackdropDataUrl || tpl.coverBackgroundDataUrl : undefined;
    const sectionBackdrop = tpl ? tpl.sectionBackdropDataUrl || coverBackdrop : undefined;
    const closingBackdrop = tpl ? tpl.closingBackdropDataUrl || coverBackdrop : undefined;
    const docControlBackdrop = tpl ? tpl.contentBackdropDataUrl || tpl.contentBackgroundDataUrl : undefined;
    const isDarkCover = tpl?.layoutZones?.isDarkCover ?? true;
    const isDarkSection = tpl?.layoutZones?.isDarkSection ?? true;
    const hasCoverChrome = Boolean(tpl && (useNativeGraft || coverBackdrop));

    // 1. COVER SLIDE
    if (dwopSlide.layout === 'title') {
      if (!useNativeGraft) {
        slide.background = coverBackdrop ? { data: coverBackdrop } : { color: palette.titleBg };
      }

      if (!hasCoverChrome) {
        slide.addShape('rect', {
          x: 0,
          y: 0,
          w: slideW,
          h: 0.14 * sc.sy,
          fill: { color: palette.accent },
          line: { color: palette.accent, width: 0 },
        });
      }

      addCompanyLogoToSlide(slide, tpl, true, sc);

      const coverKickerColor = isDarkCover ? '93C5FD' : palette.accent;
      const coverTitleColor =
        tpl?.layoutZones?.coverTextColor || (isDarkCover ? 'FFFFFF' : palette.primaryText);
      const coverSubColor = isDarkCover ? 'CBD5E1' : palette.mutedText;
      const cardFill = isDarkCover ? '1E293B' : 'F8FAFC';
      const cardLine = isDarkCover ? '334155' : 'CBD5E1';
      const cardLabelColor = isDarkCover ? '94A3B8' : '64748B';
      const cardValColor = isDarkCover ? 'F8FAFC' : palette.primaryText;

      const coverTopY = hasCoverChrome && headerClearY > 0 ? Math.max(0.75, headerClearY + 0.2) : 0.9;
      const coverBottomLimit =
        hasCoverChrome && hasFooterBanner ? Math.max(5.5, footerClearY - 0.14) : 6.72;
      const compactCover = coverBottomLimit - coverTopY < 5.0;

      slide.addText('DRILLING WELL ON PAPER (DWOP)  ·  PRE-SPUD TECHNICAL ALIGNMENT', {
        x: 0.8 * sc.sx,
        y: coverTopY * sc.sy,
        w: 11.73 * sc.sx,
        h: 0.3 * sc.sy,
        fontFace: palette.headingFont,
        fontSize: (compactCover ? 10 : 11) * sc.sf,
        bold: true,
        color: coverKickerColor,
      });

      const titleY = coverTopY + 0.36;
      const titleH = compactCover ? 0.95 : 1.15;
      slide.addText(presentation.wellTitle || dwopSlide.title, {
        x: 0.8 * sc.sx,
        y: titleY * sc.sy,
        w: 11.73 * sc.sx,
        h: titleH * sc.sy,
        fontFace: palette.headingFont,
        fontSize: (compactCover ? 28 : 34) * sc.sf,
        bold: true,
        color: coverTitleColor,
      });

      const subY = titleY + titleH + 0.08;
      const subH = compactCover ? 0.56 : 0.68;
      slide.addText(presentation.subtitle || dwopSlide.keyTakeaway, {
        x: 0.8 * sc.sx,
        y: subY * sc.sy,
        w: 11.73 * sc.sx,
        h: subH * sc.sy,
        fontFace: palette.bodyFont,
        fontSize: (compactCover ? 13 : 15) * sc.sf,
        color: coverSubColor,
      });

      const metaFields = [
        ['Operator', presentation.metadata.operator],
        ['Field / Block', presentation.metadata.fieldBlock],
        ['Rig', presentation.metadata.rigName],
        ['Well Type', presentation.metadata.wellType],
        ['Target TD (MD / TVD)', presentation.metadata.targetTD],
        ['Water Depth / Elev.', presentation.metadata.waterDepthOrElevation],
        ['Target Spud', presentation.metadata.spudDate],
        ['Unit System', presentation.metadata.unitSystem],
      ];

      const cols = 4;
      const boxW = 2.78 * sc.sx;
      const boxH = (compactCover ? 0.74 : 0.85) * sc.sy;
      const rowGap = compactCover ? 0.14 : 0.18;
      const gridStartY = Math.min(
        coverBottomLimit - (2 * (compactCover ? 0.74 : 0.85) + rowGap),
        Math.max(subY + subH + 0.25, 3.85)
      );

      metaFields.forEach(([lbl, val], idx) => {
        const col = idx % cols;
        const row = Math.floor(idx / cols);
        const x = 0.8 * sc.sx + col * (boxW + 0.2 * sc.sx);
        const y = gridStartY * sc.sy + row * (boxH + rowGap * sc.sy);

        slide.addShape('rect', {
          x,
          y,
          w: boxW,
          h: boxH,
          fill: { color: cardFill, transparency: hasCoverChrome ? 10 : 0 },
          line: { color: cardLine, width: 0.75 },
        });
        slide.addText(lbl, {
          x: x + 0.14 * sc.sx,
          y: y + 0.08 * sc.sy,
          w: boxW - 0.28 * sc.sx,
          h: 0.22 * sc.sy,
          fontFace: palette.bodyFont,
          fontSize: 8.5 * sc.sf,
          color: cardLabelColor,
        });
        slide.addText(val || 'TBD', {
          x: x + 0.14 * sc.sx,
          y: y + (compactCover ? 0.31 : 0.36) * sc.sy,
          w: boxW - 0.28 * sc.sx,
          h: 0.34 * sc.sy,
          fontFace: palette.headingFont,
          fontSize: (compactCover ? 11 : 12) * sc.sf,
          bold: true,
          color: cardValColor,
        });
      });

      if (!hasFooterBanner) {
        slide.addText(tpl?.footerText || footerClassification || 'Pre-Spud Technical DWOP', {
          x: 0.8 * sc.sx,
          y: 6.8 * sc.sy,
          w: 11.73 * sc.sx,
          h: 0.3 * sc.sy,
          fontFace: palette.bodyFont,
          fontSize: 9.5 * sc.sf,
          color: coverSubColor,
        });
      }
      continue;
    }

    // 2. SECTION DIVIDER SLIDE
    if (dwopSlide.layout === 'section_divider') {
      const hasSecChrome = Boolean(tpl && (useNativeGraft || sectionBackdrop));
      if (!useNativeGraft) {
        slide.background = sectionBackdrop ? { data: sectionBackdrop } : { color: palette.accent };
      }
      addCompanyLogoToSlide(slide, tpl, true, sc);

      const secKickerColor = isDarkSection ? 'DBEAFE' : palette.accent;
      const secTitleColor =
        tpl?.layoutZones?.sectionTextColor || (isDarkSection ? 'FFFFFF' : palette.primaryText);
      const secSubColor = isDarkSection ? 'EFF6FF' : palette.mutedText;

      const secTop = hasSecChrome && headerClearY > 0 ? Math.max(1.8, headerClearY + 0.75) : 2.3;

      slide.addText(dwopSlide.sectionKicker.toUpperCase(), {
        x: 0.8 * sc.sx,
        y: secTop * sc.sy,
        w: 10.5 * sc.sx,
        h: 0.35 * sc.sy,
        fontFace: palette.bodyFont,
        fontSize: 12 * sc.sf,
        bold: true,
        color: secKickerColor,
      });

      slide.addText(dwopSlide.title, {
        x: 0.8 * sc.sx,
        y: (secTop + 0.45) * sc.sy,
        w: 11.5 * sc.sx,
        h: 1.0 * sc.sy,
        fontFace: palette.headingFont,
        fontSize: 36 * sc.sf,
        bold: true,
        color: secTitleColor,
      });

      if (dwopSlide.keyTakeaway) {
        slide.addText(dwopSlide.keyTakeaway, {
          x: 0.8 * sc.sx,
          y: (secTop + 1.6) * sc.sy,
          w: 10.5 * sc.sx,
          h: 0.6 * sc.sy,
          fontFace: palette.bodyFont,
          fontSize: 14 * sc.sf,
          color: secSubColor,
        });
      }

      if (!hasFooterBanner) {
        slide.addText(
          `${dwopSlide.slideNumber}   ${tpl?.footerText || footerClassification || presentation.metadata.operator}`,
          {
            x: 0.8 * sc.sx,
            y: 6.8 * sc.sy,
            w: 10.5 * sc.sx,
            h: 0.3 * sc.sy,
            fontFace: palette.bodyFont,
            fontSize: 9 * sc.sf,
            color: secSubColor,
          }
        );
      }
      continue;
    }

    // 3. CLOSING SLIDE
    if (dwopSlide.layout === 'closing') {
      const hasCloseChrome = Boolean(tpl && (useNativeGraft || closingBackdrop));
      if (!useNativeGraft) {
        slide.background = closingBackdrop ? { data: closingBackdrop } : { color: palette.titleBg };
      }
      addCompanyLogoToSlide(slide, tpl, true, sc);

      const closeTitleColor = isDarkCover ? 'FFFFFF' : palette.primaryText;
      const closeSubColor = isDarkCover ? 'CBD5E1' : palette.mutedText;
      const closeMidY =
        hasCloseChrome && (headerClearY > 0 || hasFooterBanner)
          ? Math.max(2.3, ((headerClearY + (hasFooterBanner ? footerClearY : 7.0)) / 2) - 1.1)
          : 2.6;

      slide.addText(dwopSlide.title, {
        x: 1.2 * sc.sx,
        y: closeMidY * sc.sy,
        w: 10.93 * sc.sx,
        h: 0.9 * sc.sy,
        fontFace: palette.headingFont,
        fontSize: 30 * sc.sf,
        bold: true,
        color: closeTitleColor,
        align: 'center',
      });

      slide.addText(dwopSlide.keyTakeaway, {
        x: 1.8 * sc.sx,
        y: (closeMidY + 1.0) * sc.sy,
        w: 9.73 * sc.sx,
        h: 0.6 * sc.sy,
        fontFace: palette.bodyFont,
        fontSize: 14 * sc.sf,
        color: closeSubColor,
        align: 'center',
      });

      slide.addText(`${presentation.metadata.wellName}  ·  ${presentation.metadata.rigName}`, {
        x: 1.8 * sc.sx,
        y: (closeMidY + 1.9) * sc.sy,
        w: 9.73 * sc.sx,
        h: 0.4 * sc.sy,
        fontFace: palette.bodyFont,
        fontSize: 11 * sc.sf,
        color: closeSubColor,
        align: 'center',
      });
      continue;
    }

    // 4. DOCUMENT CONTROL SLIDE
    if (dwopSlide.layout === 'doc_control') {
      const hasDocChrome = Boolean(tpl && (useNativeGraft || docControlBackdrop));
      if (!useNativeGraft) {
        slide.background = docControlBackdrop ? { data: docControlBackdrop } : { color: 'FFFFFF' };
      }
      addCompanyLogoToSlide(slide, tpl, false, sc);

      const metaTop = hasDocChrome && headerClearY > 0 ? headerClearY + 0.22 : 0.5;
      const metaLines = dwopSlide.metrics
        .slice(0, 3)
        .map((m) => `${m.label}: ${m.value}`)
        .join('\n');
      if (metaLines) {
        slide.addText(metaLines, {
          x: 0.8 * sc.sx,
          y: metaTop * sc.sy,
          w: 6.0 * sc.sx,
          h: 0.9 * sc.sy,
          fontFace: palette.bodyFont,
          fontSize: 10.5 * sc.sf,
          color: palette.primaryText,
        });
      }

      const docTitleY = hasDocChrome ? Math.max(metaTop + 1.1, 2.5) : 2.3;
      slide.addText(dwopSlide.title, {
        x: 0.8 * sc.sx,
        y: docTitleY * sc.sy,
        w: 11.73 * sc.sx,
        h: 0.9 * sc.sy,
        fontFace: palette.headingFont,
        fontSize: 30 * sc.sf,
        bold: true,
        color: palette.headerBar,
      });

      slide.addText(dwopSlide.keyTakeaway, {
        x: 0.8 * sc.sx,
        y: (docTitleY + 0.95) * sc.sy,
        w: 10.5 * sc.sx,
        h: 0.6 * sc.sy,
        fontFace: palette.bodyFont,
        fontSize: 13 * sc.sf,
        color: palette.mutedText,
      });

      const notice =
        dwopSlide.bulletGroups[0]?.points.join(' ') ||
        tpl?.footerText ||
        footerClassification ||
        'Company Confidential — Pre-Spud Technical DWOP';

      if (hasDocChrome) {
        const cardY = Math.min((hasFooterBanner ? footerClearY : 6.9) - 1.35, docTitleY + 1.9);
        slide.addShape('rect', {
          x: 0.8 * sc.sx,
          y: cardY * sc.sy,
          w: 11.73 * sc.sx,
          h: 1.1 * sc.sy,
          fill: { color: palette.surface },
          line: { color: palette.border, width: 0.75 },
        });
        slide.addText(notice, {
          x: 1.0 * sc.sx,
          y: (cardY + 0.08) * sc.sy,
          w: 11.33 * sc.sx,
          h: 0.94 * sc.sy,
          fontFace: palette.bodyFont,
          fontSize: 9.5 * sc.sf,
          color: palette.primaryText,
          valign: 'middle',
        });
      } else {
        slide.addShape('rect', {
          x: 0,
          y: 5.55 * sc.sy,
          w: slideW,
          h: 1.95 * sc.sy,
          fill: { color: palette.headerBar },
          line: { color: palette.headerBar, width: 0 },
        });

        slide.addText(notice, {
          x: 1.0 * sc.sx,
          y: 5.85 * sc.sy,
          w: 11.33 * sc.sx,
          h: 1.3 * sc.sy,
          fontFace: palette.bodyFont,
          fontSize: 9.5 * sc.sf,
          color: 'E2E8F0',
          valign: 'middle',
        });
      }
      continue;
    }

    // Standard content slide chrome
    const chrome = addSlideChrome(
      slide,
      dwopSlide,
      presentation,
      palette,
      footerClassification,
      tpl,
      sc,
      useNativeGraft
    );

    const hasMetrics = dwopSlide.metrics && dwopSlide.metrics.length > 0;
    const contentTop = hasMetrics ? chrome.titleBottomY + 0.9 : chrome.titleBottomY + 0.08;
    const contentHeight = Math.max(3.2, chrome.contentBottomY - contentTop);
    const safeX = chrome.safeX;
    const safeW = chrome.safeW;
    const rw = safeW / 12.33;
    const bx = (x: number) => safeX + (x - 0.5) * rw;
    const bw = (w: number) => w * rw;

    if (hasMetrics) {
      addMetricStrip(slide, dwopSlide.metrics, chrome.titleBottomY + 0.06, palette, sc, safeX, safeW);
    }

    const linkedDoc = dwopSlide.visualAssetId ? assetMap.get(dwopSlide.visualAssetId) : undefined;
    const hasImage = Boolean(linkedDoc?.isImage && linkedDoc?.previewUrl);
    const hasChart = Boolean(
      dwopSlide.chartData &&
        dwopSlide.chartData.series &&
        dwopSlide.chartData.series.some((s) => s.points.length > 0)
    );
    const hasTable = Boolean(dwopSlide.table && dwopSlide.table.headers.length > 0);
    const hasSecondaryTable = Boolean(
      dwopSlide.secondaryTable && dwopSlide.secondaryTable.headers.length > 0
    );
    const hasTertiaryTable = Boolean(
      dwopSlide.tertiaryTable && dwopSlide.tertiaryTable.headers.length > 0
    );
    const hasBullets = dwopSlide.bulletGroups && dwopSlide.bulletGroups.length > 0;

    // 5. AGENDA LAYOUT
    if (dwopSlide.layout === 'agenda') {
      const pts = dwopSlide.bulletGroups.flatMap((g) => g.points).slice(0, 10);
      const runs: PptxGenJS.TextProps[] = pts.map((p) => ({
        text: p,
        options: {
          bullet: { indent: 16 },
          fontSize: 16 * sc.sf,
          bold: true,
          color: palette.headerBar,
          breakLine: true,
          paraSpaceAfter: 10,
        },
      }));
      slide.addText(runs, {
        x: (safeX + 0.35) * sc.sx,
        y: contentTop * sc.sy,
        w: (safeW - 0.7) * sc.sx,
        h: contentHeight * sc.sy,
        fontFace: palette.headingFont,
        valign: 'top',
      });
      continue;
    }

    // 6. APPROACH GRID LAYOUT (2-column 8-10 paired boxes)
    if (
      dwopSlide.layout === 'approach_grid' &&
      dwopSlide.approachItems &&
      dwopSlide.approachItems.length > 0
    ) {
      const items = dwopSlide.approachItems.slice(0, 10);
      const rowsPerCol = Math.ceil(items.length / 2);
      const rowH = Math.min(0.92, (contentHeight - 0.1 * (rowsPerCol - 1)) / rowsPerCol);

      items.forEach((item, idx) => {
        const col = idx < rowsPerCol ? 0 : 1;
        const r = idx < rowsPerCol ? idx : idx - rowsPerCol;
        const baseX = col === 0 ? bx(0.5) : bx(6.8);
        const catW = bw(2.0);
        const detW = bw(4.03);
        const baseY = contentTop + r * (rowH + 0.12);

        slide.addShape('rect', {
          x: baseX * sc.sx,
          y: baseY * sc.sy,
          w: catW * sc.sx,
          h: rowH * sc.sy,
          fill: { color: palette.headerBar },
          line: { color: palette.headerBar, width: 0 },
        });
        slide.addText(item.category, {
          x: (baseX + 0.08) * sc.sx,
          y: baseY * sc.sy,
          w: (catW - 0.16) * sc.sx,
          h: rowH * sc.sy,
          fontFace: palette.headingFont,
          fontSize: 10.5 * sc.sf,
          bold: true,
          color: 'FFFFFF',
          align: 'center',
          valign: 'middle',
        });

        slide.addShape('rect', {
          x: (baseX + catW) * sc.sx,
          y: baseY * sc.sy,
          w: detW * sc.sx,
          h: rowH * sc.sy,
          fill: { color: palette.accentSoft },
          line: { color: palette.border, width: 0.75 },
        });
        slide.addText(item.detail, {
          x: (baseX + catW + 0.15) * sc.sx,
          y: baseY * sc.sy,
          w: (detW - 0.28) * sc.sx,
          h: rowH * sc.sy,
          fontFace: palette.bodyFont,
          fontSize: 10.5 * sc.sf,
          color: palette.primaryText,
          valign: 'middle',
        });
      });
      continue;
    }

    // 7. MOBILIZATION PLAN FLOW DIAGRAM
    if (
      dwopSlide.layout === 'mobilization_plan' &&
      dwopSlide.mobilizationSteps &&
      dwopSlide.mobilizationSteps.length > 0
    ) {
      const steps = dwopSlide.mobilizationSteps.slice(0, 5);
      const gap = 0.45 * rw;
      const boxW = (safeW - gap * (steps.length - 1)) / steps.length;
      const boxY = contentTop + 0.35;
      const boxH = 1.75;

      steps.forEach((st, idx) => {
        const x = safeX + idx * (boxW + gap);
        slide.addShape('rect', {
          x: x * sc.sx,
          y: boxY * sc.sy,
          w: boxW * sc.sx,
          h: boxH * sc.sy,
          fill: { color: palette.headerBar },
          line: { color: palette.headerBar, width: 0 },
        });
        slide.addText(st.step, {
          x: (x + 0.1) * sc.sx,
          y: (boxY + 0.25) * sc.sy,
          w: (boxW - 0.2) * sc.sx,
          h: 0.85 * sc.sy,
          fontFace: palette.headingFont,
          fontSize: 11.5 * sc.sf,
          bold: true,
          color: 'FFFFFF',
          align: 'center',
          valign: 'middle',
        });
        if (st.sublabel) {
          slide.addText(st.sublabel, {
            x: (x + 0.1) * sc.sx,
            y: (boxY + 1.1) * sc.sy,
            w: (boxW - 0.2) * sc.sx,
            h: 0.5 * sc.sy,
            fontFace: palette.bodyFont,
            fontSize: 9.5 * sc.sf,
            color: 'CBD5E1',
            align: 'center',
            valign: 'top',
          });
        }
        if (idx < steps.length - 1) {
          slide.addText('→', {
            x: (x + boxW) * sc.sx,
            y: (boxY + 0.6) * sc.sy,
            w: gap * sc.sx,
            h: 0.5 * sc.sy,
            fontFace: palette.headingFont,
            fontSize: 18 * sc.sf,
            bold: true,
            color: palette.accent,
            align: 'center',
            valign: 'middle',
          });
        }
      });

      if (hasBullets) {
        addBulletGroupsBox(
          slide,
          dwopSlide.bulletGroups,
          { x: safeX, y: boxY + boxH + 0.3, w: safeW, h: Math.max(1.2, contentHeight - boxH - 0.65) },
          palette,
          sc
        );
      }
      continue;
    }

    // 8. BHA RUN PLAN SIMULATIONS (Schematic Left + Full DrillString Table Right)
    if (dwopSlide.layout === 'bha_run_plan' && hasTable && dwopSlide.table) {
      if (hasImage && linkedDoc?.previewUrl) {
        slide.addImage({
          data: linkedDoc.previewUrl,
          x: bx(0.5) * sc.sx,
          y: contentTop * sc.sy,
          w: bw(3.1) * sc.sx,
          h: contentHeight * sc.sy,
          sizing: { type: 'contain', w: bw(3.1) * sc.sx, h: contentHeight * sc.sy },
        });
      } else {
        addVectorBhaSchematic(
          slide,
          dwopSlide.table,
          { x: bx(0.5), y: contentTop, w: bw(3.1), h: contentHeight },
          palette,
          sc
        );
      }
      addFormattedTable(
        slide,
        dwopSlide.table,
        { x: bx(3.78), y: contentTop, w: bw(9.05), h: contentHeight },
        palette,
        sc,
        18,
        true
      );
      continue;
    }

    // 9. BHA STABILIZER + OPERATING PARAMETERS + SENSOR OFFSETS (Schematic + 3 Tables)
    if (dwopSlide.layout === 'bha_params_offsets') {
      if (hasImage && linkedDoc?.previewUrl) {
        slide.addImage({
          data: linkedDoc.previewUrl,
          x: bx(0.5) * sc.sx,
          y: contentTop * sc.sy,
          w: bw(2.8) * sc.sx,
          h: contentHeight * sc.sy,
          sizing: { type: 'contain', w: bw(2.8) * sc.sx, h: contentHeight * sc.sy },
        });
      } else {
        addVectorBhaSchematic(
          slide,
          dwopSlide.table,
          { x: bx(0.5), y: contentTop, w: bw(2.8), h: contentHeight },
          palette,
          sc
        );
      }

      if (hasTable && dwopSlide.table) {
        addFormattedTable(
          slide,
          dwopSlide.table,
          { x: bx(3.46), y: contentTop, w: bw(5.05), h: contentHeight * 0.42 },
          palette,
          sc,
          6,
          true
        );
      }
      if (hasTertiaryTable && dwopSlide.tertiaryTable) {
        addFormattedTable(
          slide,
          dwopSlide.tertiaryTable,
          { x: bx(3.46), y: contentTop + contentHeight * 0.45, w: bw(5.05), h: contentHeight * 0.55 },
          palette,
          sc,
          12,
          true
        );
      }
      if (hasSecondaryTable && dwopSlide.secondaryTable) {
        addFormattedTable(
          slide,
          dwopSlide.secondaryTable,
          { x: bx(8.68), y: contentTop, w: bw(4.15), h: contentHeight },
          palette,
          sc,
          12,
          true
        );
      }
      continue;
    }

    // 10. STANDARD VISUAL / CHART / TABLE / BULLET LAYOUTS
    if (hasImage && linkedDoc?.previewUrl) {
      if (hasBullets || hasTable) {
        if (hasTable && dwopSlide.table && hasBullets) {
          addFormattedTable(
            slide,
            dwopSlide.table,
            { x: bx(0.5), y: contentTop, w: bw(5.2), h: contentHeight * 0.52 },
            palette,
            sc,
            9,
            true
          );
          addBulletGroupsBox(
            slide,
            dwopSlide.bulletGroups,
            {
              x: bx(0.5),
              y: contentTop + contentHeight * 0.55,
              w: bw(5.2),
              h: contentHeight * 0.45,
            },
            palette,
            sc
          );
        } else if (hasTable && dwopSlide.table) {
          addFormattedTable(
            slide,
            dwopSlide.table,
            { x: bx(0.5), y: contentTop, w: bw(5.2), h: contentHeight },
            palette,
            sc,
            12,
            true
          );
        } else {
          addBulletGroupsBox(
            slide,
            dwopSlide.bulletGroups,
            { x: bx(0.5), y: contentTop, w: bw(5.2), h: contentHeight },
            palette,
            sc
          );
        }

        slide.addShape('rect', {
          x: bx(5.9) * sc.sx,
          y: contentTop * sc.sy,
          w: bw(6.93) * sc.sx,
          h: contentHeight * sc.sy,
          fill: { color: 'FFFFFF' },
          line: { color: palette.border, width: 0.75 },
        });

        slide.addImage({
          data: linkedDoc.previewUrl,
          x: bx(6.02) * sc.sx,
          y: (contentTop + 0.1) * sc.sy,
          w: bw(6.69) * sc.sx,
          h: (contentHeight - 0.45) * sc.sy,
          sizing: {
            type: 'contain',
            w: bw(6.69) * sc.sx,
            h: (contentHeight - 0.45) * sc.sy,
          },
        });

        slide.addText(dwopSlide.visualCaption || linkedDoc.name, {
          x: bx(6.02) * sc.sx,
          y: (contentTop + contentHeight - 0.32) * sc.sy,
          w: bw(6.69) * sc.sx,
          h: 0.25 * sc.sy,
          fontFace: palette.bodyFont,
          fontSize: 8.5 * sc.sf,
          italic: true,
          color: palette.mutedText,
          align: 'center',
        });
      } else {
        // Full-width A4 Plot / Spider Plot visual
        slide.addShape('rect', {
          x: safeX * sc.sx,
          y: contentTop * sc.sy,
          w: safeW * sc.sx,
          h: contentHeight * sc.sy,
          fill: { color: 'FFFFFF' },
          line: { color: palette.border, width: 0.75 },
        });

        slide.addImage({
          data: linkedDoc.previewUrl,
          x: (safeX + 0.15) * sc.sx,
          y: (contentTop + 0.08) * sc.sy,
          w: (safeW - 0.3) * sc.sx,
          h: (contentHeight - 0.42) * sc.sy,
          sizing: {
            type: 'contain',
            w: (safeW - 0.3) * sc.sx,
            h: (contentHeight - 0.42) * sc.sy,
          },
        });

        slide.addText(dwopSlide.visualCaption || linkedDoc.name, {
          x: (safeX + 0.15) * sc.sx,
          y: (contentTop + contentHeight - 0.3) * sc.sy,
          w: (safeW - 0.3) * sc.sx,
          h: 0.24 * sc.sy,
          fontFace: palette.bodyFont,
          fontSize: 8.5 * sc.sf,
          italic: true,
          color: palette.mutedText,
          align: 'center',
        });
      }
    } else if (hasChart && dwopSlide.chartData) {
      addEmbeddedChart(
        slide,
        dwopSlide.chartData,
        { x: bx(0.5), y: contentTop, w: bw(6.4), h: contentHeight },
        palette,
        sc
      );

      if (hasTable && dwopSlide.table && hasBullets) {
        addFormattedTable(
          slide,
          dwopSlide.table,
          { x: bx(7.1), y: contentTop, w: bw(5.73), h: contentHeight * 0.52 },
          palette,
          sc
        );
        addBulletGroupsBox(
          slide,
          dwopSlide.bulletGroups,
          { x: bx(7.1), y: contentTop + contentHeight * 0.55, w: bw(5.73), h: contentHeight * 0.45 },
          palette,
          sc
        );
      } else if (hasTable && dwopSlide.table) {
        addFormattedTable(
          slide,
          dwopSlide.table,
          { x: bx(7.1), y: contentTop, w: bw(5.73), h: contentHeight },
          palette,
          sc
        );
      } else {
        addBulletGroupsBox(
          slide,
          dwopSlide.bulletGroups,
          { x: bx(7.1), y: contentTop, w: bw(5.73), h: contentHeight },
          palette,
          sc
        );
      }
    } else if (hasTable && dwopSlide.table && hasSecondaryTable && dwopSlide.secondaryTable) {
      addFormattedTable(
        slide,
        dwopSlide.table,
        { x: bx(0.5), y: contentTop, w: bw(6.5), h: contentHeight },
        palette,
        sc,
        12,
        true
      );
      addFormattedTable(
        slide,
        dwopSlide.secondaryTable,
        { x: bx(7.2), y: contentTop, w: bw(5.63), h: contentHeight * 0.56 },
        palette,
        sc,
        10,
        true
      );
      if (hasBullets) {
        addBulletGroupsBox(
          slide,
          dwopSlide.bulletGroups,
          { x: bx(7.2), y: contentTop + contentHeight * 0.59, w: bw(5.63), h: contentHeight * 0.41 },
          palette,
          sc
        );
      }
    } else if (hasTable && dwopSlide.table && hasBullets) {
      const tableWide =
        dwopSlide.layout === 'bha_hydraulics' ||
        dwopSlide.layout === 'casing_schematic' ||
        dwopSlide.layout === 'executive_risks' ||
        dwopSlide.layout === 'section_risk_assessment' ||
        dwopSlide.layout === 'actions_raci' ||
        dwopSlide.layout === 'acr_clearance';

      if (tableWide) {
        const tableH = Math.min(contentHeight * 0.58, 2.75);
        addFormattedTable(
          slide,
          dwopSlide.table,
          { x: safeX, y: contentTop, w: safeW, h: tableH },
          palette,
          sc,
          12,
          true
        );
        addBulletGroupsBox(
          slide,
          dwopSlide.bulletGroups,
          { x: safeX, y: contentTop + tableH + 0.16, w: safeW, h: contentHeight - tableH - 0.16 },
          palette,
          sc
        );
      } else {
        addFormattedTable(
          slide,
          dwopSlide.table,
          { x: bx(0.5), y: contentTop, w: bw(7.1), h: contentHeight },
          palette,
          sc
        );
        addBulletGroupsBox(
          slide,
          dwopSlide.bulletGroups,
          { x: bx(7.8), y: contentTop, w: bw(5.03), h: contentHeight },
          palette,
          sc
        );
      }
    } else if (hasTable && dwopSlide.table) {
      addFormattedTable(
        slide,
        dwopSlide.table,
        { x: safeX, y: contentTop, w: safeW, h: contentHeight },
        palette,
        sc,
        15,
        dwopSlide.table.rows.length > 8
      );
    } else if (hasBullets) {
      if (dwopSlide.bulletGroups.length >= 2) {
        addBulletGroupsBox(
          slide,
          [dwopSlide.bulletGroups[0]],
          { x: bx(0.5), y: contentTop, w: bw(6.06), h: contentHeight },
          palette,
          sc
        );
        addBulletGroupsBox(
          slide,
          [dwopSlide.bulletGroups[1]],
          { x: bx(6.77), y: contentTop, w: bw(6.06), h: contentHeight },
          palette,
          sc
        );
      } else {
        addBulletGroupsBox(
          slide,
          dwopSlide.bulletGroups,
          { x: safeX, y: contentTop, w: safeW, h: contentHeight },
          palette,
          sc
        );
      }
    }
  }

  const safeWell = (presentation.metadata.wellName || 'Well_DWOP')
    .replace(/[^a-zA-Z0-9_-]+/g, '_')
    .replace(/^_+|_+$/g, '');
  const outFileName = `${safeWell}_DWOP_Presentation.pptx`;

  if (useNativeGraft && tpl) {
    try {
      const genBuffer = (await pptx.write({ outputType: 'arraybuffer' })) as ArrayBuffer;
      const graftedBlob = await graftDwopSlidesIntoOriginalTemplate(tpl, genBuffer, presentation);
      downloadBlobFile(graftedBlob, outFileName);
      return;
    } catch (graftErr) {
      console.warn('Native template grafting fallback to backdrop export:', graftErr);
      // Re-run cleanly with composited backdrop PNG if native OpenXML graft encounters an edge-case archive
      const fallbackTpl: CompanyPptxTemplate = { ...tpl, rawTemplateBase64: undefined };
      await exportDwopToPptx(
        presentation,
        uploadedDocs,
        themeKey,
        footerClassification,
        fallbackTpl
      );
      return;
    }
  }

  await pptx.writeFile({ fileName: outFileName });
}
