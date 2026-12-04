import JSZip from 'jszip';
import type {
  CompanyPptxTemplate,
  TemplateLayoutBox,
  TemplateLayoutZones,
  TemplateMediaAsset,
} from '../types/dwop';

const EMU_PER_INCH = 914400;

interface ParsedColor {
  hex: string;
  alpha: number; // 0..1
}

interface MediaWithImage extends TemplateMediaAsset {
  img?: HTMLImageElement;
}

interface GroupTransform {
  scaleX: number;
  scaleY: number;
  offsetX: number;
  offsetY: number;
}

interface PlaceholderRect {
  type: string;
  idx: string;
  box: TemplateLayoutBox;
}

function parseXml(xmlText: string): Document {
  const parser = new DOMParser();
  return parser.parseFromString(xmlText, 'application/xml');
}

function getElementsByLocalName(root: Document | Element, localName: string): Element[] {
  const all = root.getElementsByTagName('*');
  const matches: Element[] = [];
  for (let i = 0; i < all.length; i++) {
    if (all[i].localName === localName) {
      matches.push(all[i]);
    }
  }
  return matches;
}

function getDirectChildren(parent: Element, localName?: string): Element[] {
  const res: Element[] = [];
  for (let i = 0; i < parent.children.length; i++) {
    const child = parent.children[i];
    if (!localName || child.localName === localName) {
      res.push(child);
    }
  }
  return res;
}

function getFirstByLocalName(root: Document | Element, localName: string): Element | null {
  const all = root.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    if (all[i].localName === localName) {
      return all[i];
    }
  }
  return null;
}

function normalizeHex(hex: string | null | undefined, fallback: string): string {
  if (!hex) return fallback;
  const cleaned = hex.replace('#', '').trim().toUpperCase();
  if (/^[0-9A-F]{6}$/.test(cleaned)) return cleaned;
  return fallback;
}

function clamp01(v: number): number {
  return Math.max(0, Math.min(1, v));
}

function hexToRgb(hex: string): [number, number, number] {
  const clean = normalizeHex(hex, '0F172A');
  return [
    parseInt(clean.slice(0, 2), 16),
    parseInt(clean.slice(2, 4), 16),
    parseInt(clean.slice(4, 6), 16),
  ];
}

function rgbToHex(r: number, g: number, b: number): string {
  const toH = (n: number) =>
    Math.max(0, Math.min(255, Math.round(n)))
      .toString(16)
      .padStart(2, '0')
      .toUpperCase();
  return `${toH(r)}${toH(g)}${toH(b)}`;
}

function rgbToHsl(r: number, g: number, b: number): [number, number, number] {
  const rn = r / 255;
  const gn = g / 255;
  const bn = b / 255;
  const max = Math.max(rn, gn, bn);
  const min = Math.min(rn, gn, bn);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h = 0;
  if (max === rn) h = (gn - bn) / d + (gn < bn ? 6 : 0);
  else if (max === gn) h = (bn - rn) / d + 2;
  else h = (rn - gn) / d + 4;
  return [h / 6, s, l];
}

function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  if (s === 0) {
    const v = l * 255;
    return [v, v, v];
  }
  const hue2rgb = (p: number, q: number, t: number) => {
    let tt = t;
    if (tt < 0) tt += 1;
    if (tt > 1) tt -= 1;
    if (tt < 1 / 6) return p + (q - p) * 6 * tt;
    if (tt < 1 / 2) return q;
    if (tt < 2 / 3) return p + (q - p) * (2 / 3 - tt) * 6;
    return p;
  };
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  return [
    hue2rgb(p, q, h + 1 / 3) * 255,
    hue2rgb(p, q, h) * 255,
    hue2rgb(p, q, h - 1 / 3) * 255,
  ];
}

function applyColorModifiers(baseHex: string, colorEl: Element): ParsedColor {
  let [r, g, b] = hexToRgb(baseHex);
  let alpha = 1;

  for (const mod of getDirectChildren(colorEl)) {
    const val = Number(mod.getAttribute('val') || 0);
    const frac = val / 100000;
    switch (mod.localName) {
      case 'alpha':
        alpha = clamp01(frac);
        break;
      case 'tint':
        r = r + (255 - r) * frac;
        g = g + (255 - g) * frac;
        b = b + (255 - b) * frac;
        break;
      case 'shade':
        r = r * frac;
        g = g * frac;
        b = b * frac;
        break;
      case 'lumMod': {
        const [h, s, l] = rgbToHsl(r, g, b);
        [r, g, b] = hslToRgb(h, s, clamp01(l * frac));
        break;
      }
      case 'lumOff': {
        const [h, s, l] = rgbToHsl(r, g, b);
        [r, g, b] = hslToRgb(h, s, clamp01(l + frac));
        break;
      }
      case 'satMod': {
        const [h, s, l] = rgbToHsl(r, g, b);
        [r, g, b] = hslToRgb(h, clamp01(s * frac), l);
        break;
      }
      default:
        break;
    }
  }

  return { hex: rgbToHex(r, g, b), alpha };
}

function isLightColor(hex: string): boolean {
  const [r, g, b] = hexToRgb(hex);
  const luminance = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
  return luminance > 0.56;
}

function parseColorFromContainer(
  node: Element | null,
  schemeMap: Record<string, string>
): ParsedColor | null {
  if (!node) return null;

  const srgb = getFirstByLocalName(node, 'srgbClr');
  if (srgb) {
    const val = srgb.getAttribute('val');
    if (val) return applyColorModifiers(normalizeHex(val, '0F172A'), srgb);
  }

  const sys = getFirstByLocalName(node, 'sysClr');
  if (sys) {
    const last = sys.getAttribute('lastClr');
    if (last) return applyColorModifiers(normalizeHex(last, '0F172A'), sys);
  }

  const scheme = getFirstByLocalName(node, 'schemeClr');
  if (scheme) {
    const val = scheme.getAttribute('val') || '';
    if (schemeMap[val]) {
      return applyColorModifiers(schemeMap[val], scheme);
    }
  }

  const prst = getFirstByLocalName(node, 'prstClr');
  if (prst) {
    const val = (prst.getAttribute('val') || '').toLowerCase();
    const map: Record<string, string> = {
      white: 'FFFFFF',
      black: '000000',
      red: 'DC2626',
      blue: '1D4ED8',
      navy: '0F172A',
      gray: '64748B',
      grey: '64748B',
    };
    if (map[val]) return applyColorModifiers(map[val], prst);
  }

  return null;
}

function extractColorFromNode(
  node: Element | null,
  schemeMap: Record<string, string>
): string | null {
  return parseColorFromContainer(node, schemeMap)?.hex || null;
}

function parsedColorToCss(c: ParsedColor): string {
  const [r, g, b] = hexToRgb(c.hex);
  if (c.alpha >= 0.995) return `#${c.hex}`;
  return `rgba(${r}, ${g}, ${b}, ${c.alpha.toFixed(3)})`;
}

function resolveZipTarget(baseDir: string, target: string): string {
  const cleanTarget = target.replace(/\\/g, '/');
  if (cleanTarget.startsWith('/')) {
    return cleanTarget.slice(1);
  }
  const baseParts = baseDir.split('/').filter(Boolean);
  const targetParts = cleanTarget.split('/');
  for (const part of targetParts) {
    if (part === '..') {
      baseParts.pop();
    } else if (part !== '.' && part !== '') {
      baseParts.push(part);
    }
  }
  return baseParts.join('/');
}

async function parseRels(
  zip: JSZip,
  relsPath: string,
  baseDir: string
): Promise<Record<string, { target: string; type: string }>> {
  const file = zip.file(relsPath);
  if (!file) return {};
  const xml = await file.async('string');
  const doc = parseXml(xml);
  const rels = getElementsByLocalName(doc, 'Relationship');
  const map: Record<string, { target: string; type: string }> = {};
  for (const rel of rels) {
    const id = rel.getAttribute('Id');
    const target = rel.getAttribute('Target');
    const type = rel.getAttribute('Type') || '';
    if (id && target) {
      map[id] = {
        target: resolveZipTarget(baseDir, target),
        type,
      };
    }
  }
  return map;
}

function loadImage(dataUrl: string): Promise<{ img?: HTMLImageElement; widthPx: number; heightPx: number }> {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () =>
      resolve({ img, widthPx: img.naturalWidth || 0, heightPx: img.naturalHeight || 0 });
    img.onerror = () => resolve({ widthPx: 0, heightPx: 0 });
    img.src = dataUrl;
  });
}

function mimeFromMediaPath(mediaPath: string): string | null {
  const lower = mediaPath.toLowerCase();
  if (lower.endsWith('.png')) return 'image/png';
  if (lower.endsWith('.jpg') || lower.endsWith('.jpeg')) return 'image/jpeg';
  if (lower.endsWith('.gif')) return 'image/gif';
  if (lower.endsWith('.svg')) return 'image/svg+xml';
  if (lower.endsWith('.webp')) return 'image/webp';
  return null;
}

function getRelEmbedId(el: Element | null): string | null {
  if (!el) return null;
  return (
    el.getAttribute('r:embed') ||
    el.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed')
  );
}

function drawBlipToCanvas(
  ctx: CanvasRenderingContext2D,
  blipFill: Element,
  img: HTMLImageElement,
  dx: number,
  dy: number,
  dw: number,
  dh: number
) {
  const blip = getFirstByLocalName(blipFill, 'blip');
  const alphaFix = blip ? getFirstByLocalName(blip, 'alphaModFix') : null;
  const alphaAmt = alphaFix?.getAttribute('amt');
  const alpha = alphaAmt ? clamp01(Number(alphaAmt) / 100000) : 1;

  const srcRect = getDirectChildren(blipFill, 'srcRect')[0];
  const lFrac = srcRect ? Number(srcRect.getAttribute('l') || 0) / 100000 : 0;
  const tFrac = srcRect ? Number(srcRect.getAttribute('t') || 0) / 100000 : 0;
  const rFrac = srcRect ? Number(srcRect.getAttribute('r') || 0) / 100000 : 0;
  const bFrac = srcRect ? Number(srcRect.getAttribute('b') || 0) / 100000 : 0;

  const iw = img.naturalWidth || img.width || 1;
  const ih = img.naturalHeight || img.height || 1;

  const cropL = Math.max(0, lFrac);
  const cropT = Math.max(0, tFrac);
  const cropR = Math.max(0, rFrac);
  const cropB = Math.max(0, bFrac);

  const sx = Math.min(iw - 1, cropL * iw);
  const sy = Math.min(ih - 1, cropT * ih);
  const sw = Math.max(1, iw * Math.max(0.01, 1 - cropL - cropR));
  const sh = Math.max(1, ih * Math.max(0.01, 1 - cropT - cropB));

  // If srcRect had negative insets, shrink destination accordingly
  const negL = lFrac < 0 ? Math.abs(lFrac) * dw : 0;
  const negT = tFrac < 0 ? Math.abs(tFrac) * dh : 0;
  const negR = rFrac < 0 ? Math.abs(rFrac) * dw : 0;
  const negB = bFrac < 0 ? Math.abs(bFrac) * dh : 0;
  const targetX = dx + negL;
  const targetY = dy + negT;
  const targetW = Math.max(1, dw - negL - negR);
  const targetH = Math.max(1, dh - negT - negB);

  const stretchEl = getDirectChildren(blipFill, 'stretch')[0];
  const fillRect = stretchEl ? getDirectChildren(stretchEl, 'fillRect')[0] : null;
  const fL = fillRect ? Number(fillRect.getAttribute('l') || 0) / 100000 : 0;
  const fT = fillRect ? Number(fillRect.getAttribute('t') || 0) / 100000 : 0;
  const fR = fillRect ? Number(fillRect.getAttribute('r') || 0) / 100000 : 0;
  const fB = fillRect ? Number(fillRect.getAttribute('b') || 0) / 100000 : 0;

  const drawX = targetX + fL * targetW;
  const drawY = targetY + fT * targetH;
  const drawW = Math.max(1, targetW * (1 - fL - fR));
  const drawH = Math.max(1, targetH * (1 - fT - fB));

  ctx.save();
  ctx.globalAlpha *= alpha;
  const tileEl = getDirectChildren(blipFill, 'tile')[0];
  if (tileEl) {
    const tileSx = Number(tileEl.getAttribute('sx') || 100000) / 100000;
    const tileSy = Number(tileEl.getAttribute('sy') || 100000) / 100000;
    const tileW = Math.max(8, sw * Math.max(0.05, tileSx));
    const tileH = Math.max(8, sh * Math.max(0.05, tileSy));
    ctx.beginPath();
    ctx.rect(targetX, targetY, targetW, targetH);
    ctx.clip();
    for (let ty = targetY; ty < targetY + targetH; ty += tileH) {
      for (let tx = targetX; tx < targetX + targetW; tx += tileW) {
        ctx.drawImage(img, sx, sy, sw, sh, tx, ty, tileW, tileH);
      }
    }
  } else {
    if (fL !== 0 || fT !== 0 || fR !== 0 || fB !== 0) {
      ctx.beginPath();
      ctx.rect(targetX, targetY, targetW, targetH);
      ctx.clip();
    }
    ctx.drawImage(img, sx, sy, sw, sh, drawX, drawY, drawW, drawH);
  }
  ctx.restore();
}

function createFillStyle(
  ctx: CanvasRenderingContext2D,
  fillParent: Element | null,
  x: number,
  y: number,
  w: number,
  h: number,
  schemeMap: Record<string, string>,
  rels: Record<string, { target: string; type: string }>,
  mediaMap: Map<string, MediaWithImage>
): { fill: string | CanvasGradient | CanvasPattern | null; isExplicit: boolean; drewMedia: boolean } {
  if (!fillParent) return { fill: null, isExplicit: false, drewMedia: false };

  const noFill = getDirectChildren(fillParent, 'noFill')[0];
  if (noFill) return { fill: null, isExplicit: true, drewMedia: false };

  const solidFill = getDirectChildren(fillParent, 'solidFill')[0];
  if (solidFill) {
    const c = parseColorFromContainer(solidFill, schemeMap);
    if (c) return { fill: parsedColorToCss(c), isExplicit: true, drewMedia: false };
  }

  const gradFill = getDirectChildren(fillParent, 'gradFill')[0];
  if (gradFill) {
    const gsList = getFirstByLocalName(gradFill, 'gsLst');
    const stops = gsList ? getDirectChildren(gsList, 'gs') : [];
    const parsedStops = stops
      .map((gs) => {
        const pos = clamp01(Number(gs.getAttribute('pos') || 0) / 100000);
        const col = parseColorFromContainer(gs, schemeMap);
        return col ? { pos, css: parsedColorToCss(col) } : null;
      })
      .filter((s): s is { pos: number; css: string } => Boolean(s))
      .sort((a, b) => a.pos - b.pos);

    if (parsedStops.length >= 2) {
      const pathEl = getFirstByLocalName(gradFill, 'path');
      if (pathEl) {
        const cx = x + w / 2;
        const cy = y + h / 2;
        const grad = ctx.createRadialGradient(cx, cy, 0, cx, cy, Math.max(w, h) * 0.7);
        parsedStops.forEach((st) => grad.addColorStop(st.pos, st.css));
        return { fill: grad, isExplicit: true, drewMedia: false };
      }
      const lin = getFirstByLocalName(gradFill, 'lin');
      const angDeg = lin ? Number(lin.getAttribute('ang') || 0) / 60000 : 0;
      const rad = (angDeg * Math.PI) / 180;
      const cx = x + w / 2;
      const cy = y + h / 2;
      const len = Math.max(w, h) / 2;
      const dx = Math.cos(rad) * len;
      const dy = Math.sin(rad) * len;
      const grad = ctx.createLinearGradient(cx - dx, cy - dy, cx + dx, cy + dy);
      parsedStops.forEach((st) => grad.addColorStop(st.pos, st.css));
      return { fill: grad, isExplicit: true, drewMedia: false };
    }
    if (parsedStops.length === 1) {
      return { fill: parsedStops[0].css, isExplicit: true, drewMedia: false };
    }
  }

  const blipFill = getDirectChildren(fillParent, 'blipFill')[0];
  if (blipFill) {
    const blip = getFirstByLocalName(blipFill, 'blip');
    const rEmbed = getRelEmbedId(blip);
    if (rEmbed && rels[rEmbed]) {
      const asset = mediaMap.get(rels[rEmbed].target);
      if (asset?.img) {
        drawBlipToCanvas(ctx, blipFill, asset.img, x, y, w, h);
        return { fill: null, isExplicit: true, drewMedia: true };
      }
    }
  }

  return { fill: null, isExplicit: false, drewMedia: false };
}

function traceShapeGeometry(
  ctx: CanvasRenderingContext2D,
  spPr: Element,
  x: number,
  y: number,
  w: number,
  h: number
): boolean {
  const custGeom = getDirectChildren(spPr, 'custGeom')[0];
  if (custGeom) {
    const pathLst = getFirstByLocalName(custGeom, 'pathLst');
    const paths = pathLst ? getDirectChildren(pathLst, 'path') : [];
    if (paths.length > 0) {
      ctx.beginPath();
      let drewAny = false;
      for (const p of paths) {
        const pw = Number(p.getAttribute('w') || 0) || w || 1;
        const ph = Number(p.getAttribute('h') || 0) || h || 1;
        const sx = w / pw;
        const sy = h / ph;

        for (const cmd of getDirectChildren(p)) {
          if (cmd.localName === 'moveTo') {
            const pt = getFirstByLocalName(cmd, 'pt');
            if (pt) {
              const px = x + Number(pt.getAttribute('x') || 0) * sx;
              const py = y + Number(pt.getAttribute('y') || 0) * sy;
              ctx.moveTo(px, py);
              drewAny = true;
            }
          } else if (cmd.localName === 'lnTo') {
            const pt = getFirstByLocalName(cmd, 'pt');
            if (pt) {
              const px = x + Number(pt.getAttribute('x') || 0) * sx;
              const py = y + Number(pt.getAttribute('y') || 0) * sy;
              ctx.lineTo(px, py);
              drewAny = true;
            }
          } else if (cmd.localName === 'cubicBezTo') {
            const pts = getDirectChildren(cmd, 'pt');
            if (pts.length === 3) {
              ctx.bezierCurveTo(
                x + Number(pts[0].getAttribute('x') || 0) * sx,
                y + Number(pts[0].getAttribute('y') || 0) * sy,
                x + Number(pts[1].getAttribute('x') || 0) * sx,
                y + Number(pts[1].getAttribute('y') || 0) * sy,
                x + Number(pts[2].getAttribute('x') || 0) * sx,
                y + Number(pts[2].getAttribute('y') || 0) * sy
              );
              drewAny = true;
            }
          } else if (cmd.localName === 'quadBezTo') {
            const pts = getDirectChildren(cmd, 'pt');
            if (pts.length === 2) {
              ctx.quadraticCurveTo(
                x + Number(pts[0].getAttribute('x') || 0) * sx,
                y + Number(pts[0].getAttribute('y') || 0) * sy,
                x + Number(pts[1].getAttribute('x') || 0) * sx,
                y + Number(pts[1].getAttribute('y') || 0) * sy
              );
              drewAny = true;
            }
          } else if (cmd.localName === 'close') {
            ctx.closePath();
          }
        }
      }
      if (drewAny) return true;
    }
  }

  const prstGeom = getDirectChildren(spPr, 'prstGeom')[0];
  const prst = prstGeom?.getAttribute('prst') || 'rect';

  ctx.beginPath();
  if (prst === 'line' || prst === 'straightConnector1') {
    ctx.moveTo(x, y);
    ctx.lineTo(x + w, y + h);
    return true;
  }

  if (prst === 'ellipse') {
    ctx.ellipse(x + w / 2, y + h / 2, Math.abs(w / 2), Math.abs(h / 2), 0, 0, Math.PI * 2);
    return true;
  }

  if (prst === 'roundRect') {
    const r = Math.min(w, h) * 0.14;
    ctx.roundRect(x, y, w, h, r);
    return true;
  }

  if (prst === 'rtTriangle') {
    ctx.moveTo(x, y);
    ctx.lineTo(x, y + h);
    ctx.lineTo(x + w, y + h);
    ctx.closePath();
    return true;
  }

  if (prst === 'triangle') {
    ctx.moveTo(x + w / 2, y);
    ctx.lineTo(x + w, y + h);
    ctx.lineTo(x, y + h);
    ctx.closePath();
    return true;
  }

  if (prst === 'parallelogram') {
    const skew = w * 0.18;
    ctx.moveTo(x + skew, y);
    ctx.lineTo(x + w, y);
    ctx.lineTo(x + w - skew, y + h);
    ctx.lineTo(x, y + h);
    ctx.closePath();
    return true;
  }

  if (prst === 'trapezoid') {
    const inset = w * 0.14;
    ctx.moveTo(x + inset, y);
    ctx.lineTo(x + w - inset, y);
    ctx.lineTo(x + w, y + h);
    ctx.lineTo(x, y + h);
    ctx.closePath();
    return true;
  }

  if (prst === 'diamond') {
    ctx.moveTo(x + w / 2, y);
    ctx.lineTo(x + w, y + h / 2);
    ctx.lineTo(x + w / 2, y + h);
    ctx.lineTo(x, y + h / 2);
    ctx.closePath();
    return true;
  }

  if (prst === 'chevron' || prst === 'homePlate') {
    const tip = Math.min(w * 0.2, h * 0.5);
    ctx.moveTo(x, y);
    ctx.lineTo(x + w - tip, y);
    ctx.lineTo(x + w, y + h / 2);
    ctx.lineTo(x + w - tip, y + h);
    ctx.lineTo(x, y + h);
    if (prst === 'chevron') ctx.lineTo(x + tip, y + h / 2);
    ctx.closePath();
    return true;
  }

  ctx.rect(x, y, w, h);
  return true;
}

function readXfrmBox(
  xfrm: Element | null,
  gt: GroupTransform,
  pxPerIn: number
): {
  xPx: number;
  yPx: number;
  wPx: number;
  hPx: number;
  xIn: number;
  yIn: number;
  wIn: number;
  hIn: number;
  rotDeg: number;
  flipH: boolean;
  flipV: boolean;
} | null {
  if (!xfrm) return null;
  const off = getDirectChildren(xfrm, 'off')[0];
  const ext = getDirectChildren(xfrm, 'ext')[0];
  if (!off || !ext) return null;

  const rawX = Number(off.getAttribute('x') || 0);
  const rawY = Number(off.getAttribute('y') || 0);
  const rawW = Number(ext.getAttribute('cx') || 0);
  const rawH = Number(ext.getAttribute('cy') || 0);

  const emuX = gt.offsetX + rawX * gt.scaleX;
  const emuY = gt.offsetY + rawY * gt.scaleY;
  const emuW = rawW * gt.scaleX;
  const emuH = rawH * gt.scaleY;

  const xIn = emuX / EMU_PER_INCH;
  const yIn = emuY / EMU_PER_INCH;
  const wIn = emuW / EMU_PER_INCH;
  const hIn = emuH / EMU_PER_INCH;

  return {
    xPx: xIn * pxPerIn,
    yPx: yIn * pxPerIn,
    wPx: wIn * pxPerIn,
    hPx: hIn * pxPerIn,
    xIn,
    yIn,
    wIn,
    hIn,
    rotDeg: Number(xfrm.getAttribute('rot') || 0) / 60000,
    flipH: xfrm.getAttribute('flipH') === '1',
    flipV: xfrm.getAttribute('flipV') === '1',
  };
}

function renderStaticShapeText(
  ctx: CanvasRenderingContext2D,
  sp: Element,
  box: { xPx: number; yPx: number; wPx: number; hPx: number },
  pxPerIn: number,
  schemeMap: Record<string, string>,
  defaultFont: string
) {
  const txBody = getDirectChildren(sp, 'txBody')[0];
  if (!txBody) return;
  // Skip shapes that contain slide-number or datetime dynamic placeholders
  if (getElementsByLocalName(txBody, 'fld').length > 0) return;

  const paragraphs = getDirectChildren(txBody, 'p');
  const lines: { text: string; color: string; sizePx: number; bold: boolean; align: CanvasTextAlign }[] = [];

  for (const p of paragraphs) {
    const pPr = getDirectChildren(p, 'pPr')[0];
    const algn = pPr?.getAttribute('algn') || 'l';
    const align: CanvasTextAlign = algn === 'ctr' ? 'center' : algn === 'r' ? 'right' : 'left';
    const runs = getDirectChildren(p, 'r');
    if (runs.length === 0) continue;

    let combined = '';
    let color = '#0F172A';
    let sizePt = 10;
    let bold = false;

    for (const r of runs) {
      const t = getDirectChildren(r, 't')[0];
      if (t?.textContent) combined += t.textContent;
      const rPr = getDirectChildren(r, 'rPr')[0];
      if (rPr) {
        const sz = Number(rPr.getAttribute('sz') || 0);
        if (sz > 0) sizePt = sz / 100;
        if (rPr.getAttribute('b') === '1') bold = true;
        const solidFill = getDirectChildren(rPr, 'solidFill')[0];
        if (solidFill) {
          const c = parseColorFromContainer(solidFill, schemeMap);
          if (c) color = parsedColorToCss(c);
        }
      }
    }

    const trimmed = combined.trim();
    // Skip PowerPoint master helper hints
    if (!trimmed) continue;
    if (/click to (edit|add)/i.test(trimmed)) continue;
    lines.push({
      text: trimmed,
      color,
      sizePx: Math.max(10, (sizePt / 72) * pxPerIn),
      bold,
      align,
    });
  }

  if (lines.length === 0) return;

  ctx.save();
  ctx.beginPath();
  ctx.rect(box.xPx, box.yPx, box.wPx, box.hPx);
  ctx.clip();

  let curY = box.yPx + Math.max(4, (box.hPx - lines.length * lines[0].sizePx * 1.25) / 2);
  for (const ln of lines) {
    ctx.font = `${ln.bold ? 'bold ' : ''}${ln.sizePx.toFixed(1)}px "${defaultFont}", Calibri, Arial, sans-serif`;
    ctx.fillStyle = ln.color;
    ctx.textAlign = ln.align;
    ctx.textBaseline = 'top';
    const tx =
      ln.align === 'center'
        ? box.xPx + box.wPx / 2
        : ln.align === 'right'
          ? box.xPx + box.wPx - 6
          : box.xPx + 6;
    ctx.fillText(ln.text, tx, curY, Math.max(20, box.wPx - 12));
    curY += ln.sizePx * 1.25;
  }
  ctx.restore();
}

function sampleRegionLuminance(
  ctx: CanvasRenderingContext2D,
  w: number,
  h: number,
  xFrac: number,
  yFrac: number,
  wFrac: number,
  hFrac: number
): number {
  const sx = Math.max(0, Math.floor(w * xFrac));
  const sy = Math.max(0, Math.floor(h * yFrac));
  const sw = Math.max(1, Math.min(w - sx, Math.floor(w * wFrac)));
  const sh = Math.max(1, Math.min(h - sy, Math.floor(h * hFrac)));
  const data = ctx.getImageData(sx, sy, sw, sh).data;
  let totalLum = 0;
  let count = 0;
  // Step by 16 pixels for fast sampling
  for (let i = 0; i < data.length; i += 64) {
    const a = data[i + 3] / 255;
    // Composite over white canvas baseline
    const r = data[i] * a + 255 * (1 - a);
    const g = data[i + 1] * a + 255 * (1 - a);
    const b = data[i + 2] * a + 255 * (1 - a);
    totalLum += (0.299 * r + 0.587 * g + 0.114 * b) / 255;
    count++;
  }
  return count > 0 ? totalLum / count : 1;
}

function scanVisualChromeBands(
  ctx: CanvasRenderingContext2D,
  w: number,
  h: number,
  slideHeightIn: number
): {
  hasHeaderBanner: boolean;
  hasFooterBanner: boolean;
  headerClearIn: number;
  footerClearIn: number;
} {
  // Sample horizontal rows to detect non-uniform / non-background top header & bottom footer banners
  const data = ctx.getImageData(0, 0, w, h).data;
  const centerY = Math.floor(h * 0.5);
  const centerIdx = (centerY * w + Math.floor(w * 0.5)) * 4;
  const bgR = data[centerIdx];
  const bgG = data[centerIdx + 1];
  const bgB = data[centerIdx + 2];

  const rowDiffFrac = (y: number): number => {
    let diff = 0;
    let total = 0;
    const rowOff = y * w * 4;
    for (let x = 0; x < w; x += 16) {
      const idx = rowOff + x * 4;
      const delta =
        Math.abs(data[idx] - bgR) +
        Math.abs(data[idx + 1] - bgG) +
        Math.abs(data[idx + 2] - bgB);
      if (delta > 28) diff++;
      total++;
    }
    return total > 0 ? diff / total : 0;
  };

  // Top banner: find lowest row inside top 28% with visual header artwork (>4% non-bg pixels)
  let lastHeaderRow = -1;
  const maxHeaderRow = Math.floor(h * 0.28);
  let activeHeaderRows = 0;
  for (let y = 0; y < maxHeaderRow; y += 2) {
    if (rowDiffFrac(y) > 0.04) {
      lastHeaderRow = y;
      activeHeaderRows += 2;
    }
  }

  // Bottom footer: find highest row inside bottom 14% with visual footer artwork (>4% non-bg pixels)
  let firstFooterRow = h;
  const minFooterRow = Math.floor(h * 0.86);
  let activeFooterRows = 0;
  for (let y = h - 1; y >= minFooterRow; y -= 2) {
    if (rowDiffFrac(y) > 0.04) {
      firstFooterRow = y;
      activeFooterRows += 2;
    }
  }

  const hasHeaderBanner = activeHeaderRows >= 12 && lastHeaderRow > Math.floor(h * 0.035);
  const hasFooterBanner = activeFooterRows >= 8 && firstFooterRow < Math.floor(h * 0.985);

  const headerClearIn = hasHeaderBanner
    ? Number((((lastHeaderRow + 12) / h) * slideHeightIn).toFixed(3))
    : 0;
  const footerClearIn = hasFooterBanner
    ? Number((((firstFooterRow - 10) / h) * slideHeightIn).toFixed(3))
    : slideHeightIn;

  return { hasHeaderBanner, hasFooterBanner, headerClearIn, footerClearIn };
}

function arrayBufferToBase64(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  const chunks: string[] = [];
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const slice = bytes.subarray(i, i + chunkSize);
    chunks.push(String.fromCharCode(...slice));
  }
  return btoa(chunks.join(''));
}

function base64ToArrayBuffer(base64: string): ArrayBuffer {
  const bin = atob(base64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    bytes[i] = bin.charCodeAt(i);
  }
  return bytes.buffer;
}

export const CURRENT_TEMPLATE_PARSER_VERSION = 3;

export async function parseCompanyPptxTemplate(file: File): Promise<CompanyPptxTemplate> {
  const buffer = await file.arrayBuffer();
  return parseCompanyPptxTemplateFromBuffer(buffer, file.name);
}

export async function reparseCompanyPptxTemplate(
  existing: CompanyPptxTemplate
): Promise<CompanyPptxTemplate | null> {
  if (!existing.rawTemplateBase64) return null;
  const buffer = base64ToArrayBuffer(existing.rawTemplateBase64);
  const reparsed = await parseCompanyPptxTemplateFromBuffer(buffer, existing.fileName);
  return {
    ...reparsed,
    uploadedAt: existing.uploadedAt || reparsed.uploadedAt,
    logoPositionMode: existing.logoPositionMode || reparsed.logoPositionMode,
    footerText: existing.footerText ?? reparsed.footerText,
  };
}

export async function parseCompanyPptxTemplateFromBuffer(
  buffer: ArrayBuffer,
  templateFileName: string
): Promise<CompanyPptxTemplate> {
  const rawTemplateBase64 =
    buffer.byteLength <= 22 * 1024 * 1024 ? arrayBufferToBase64(buffer) : undefined;
  const zip = await JSZip.loadAsync(buffer);

  const presFile = zip.file('ppt/presentation.xml');
  if (!presFile) {
    throw new Error(
      'Invalid PowerPoint template: missing ppt/presentation.xml. Please upload a standard .pptx or .potx file.'
    );
  }

  // 1. Slide Dimensions
  const presXml = parseXml(await presFile.async('string'));
  const sldSz = getFirstByLocalName(presXml, 'sldSz');
  const cxEmu = Number(sldSz?.getAttribute('cx') || 12192000);
  const cyEmu = Number(sldSz?.getAttribute('cy') || 6858000);
  const slideWidthIn = Number((cxEmu / EMU_PER_INCH).toFixed(3)) || 13.333;
  const slideHeightIn = Number((cyEmu / EMU_PER_INCH).toFixed(3)) || 7.5;

  // 2. Theme Colors & Fonts
  const themePaths = Object.keys(zip.files)
    .filter((p) => p.startsWith('ppt/theme/theme') && p.endsWith('.xml'))
    .sort();
  const colors = {
    dk1: '0F172A',
    lt1: 'FFFFFF',
    dk2: '1E293B',
    lt2: 'F8FAFC',
    accent1: '1D4ED8',
    accent2: '0284C7',
    accent3: 'D97706',
    accent4: '0F766E',
  };
  const fonts = {
    heading: 'Calibri',
    body: 'Calibri',
  };

  if (themePaths.length > 0) {
    const themeDoc = parseXml(await zip.files[themePaths[0]].async('string'));
    const clrScheme = getFirstByLocalName(themeDoc, 'clrScheme');
    if (clrScheme) {
      const slotNames: (keyof typeof colors)[] = [
        'dk1',
        'lt1',
        'dk2',
        'lt2',
        'accent1',
        'accent2',
        'accent3',
        'accent4',
      ];
      for (const slot of slotNames) {
        const el = getFirstByLocalName(clrScheme, slot);
        const extracted = extractColorFromNode(el, {});
        if (extracted) {
          colors[slot] = extracted;
        }
      }
    }

    const fontScheme = getFirstByLocalName(themeDoc, 'fontScheme');
    if (fontScheme) {
      const major = getFirstByLocalName(fontScheme, 'majorFont');
      const minor = getFirstByLocalName(fontScheme, 'minorFont');
      const majorLatin = major ? getFirstByLocalName(major, 'latin')?.getAttribute('typeface') : null;
      const minorLatin = minor ? getFirstByLocalName(minor, 'latin')?.getAttribute('typeface') : null;
      if (majorLatin && !majorLatin.startsWith('+')) fonts.heading = majorLatin;
      if (minorLatin && !minorLatin.startsWith('+')) fonts.body = minorLatin;
    }
  }

  const schemeMap: Record<string, string> = {
    dk1: colors.dk1,
    lt1: colors.lt1,
    dk2: colors.dk2,
    lt2: colors.lt2,
    tx1: colors.dk1,
    bg1: colors.lt1,
    tx2: colors.dk2,
    bg2: colors.lt2,
    accent1: colors.accent1,
    accent2: colors.accent2,
    accent3: colors.accent3,
    accent4: colors.accent4,
    phClr: colors.accent1,
  };

  // Apply master clrMap remapping from first master (overridden per-layout below if multiple masters exist)
  const masterPaths = Object.keys(zip.files)
    .filter((p) => /^ppt\/slideMasters\/slideMaster\d+\.xml$/i.test(p))
    .sort((a, b) => Number(a.match(/\d+/)?.[0] || 0) - Number(b.match(/\d+/)?.[0] || 0));
  const defaultMasterPath = masterPaths[0] || 'ppt/slideMasters/slideMaster1.xml';
  const defaultMasterFile = zip.file(defaultMasterPath);
  const defaultMasterDoc = defaultMasterFile ? parseXml(await defaultMasterFile.async('string')) : null;
  if (defaultMasterDoc) {
    const clrMap = getFirstByLocalName(defaultMasterDoc, 'clrMap');
    if (clrMap) {
      for (const attr of ['bg1', 'tx1', 'bg2', 'tx2', 'accent1', 'accent2', 'accent3', 'accent4']) {
        const mapped = clrMap.getAttribute(attr);
        if (mapped && schemeMap[mapped]) {
          schemeMap[attr] = schemeMap[mapped];
        }
      }
    }
  }

  // 3. Extract & Preload all raster/SVG media in ppt/media/
  const mediaEntries = Object.keys(zip.files).filter((p) => p.startsWith('ppt/media/'));
  const mediaMap = new Map<string, MediaWithImage>();
  const extractedMedia: TemplateMediaAsset[] = [];

  for (const mediaPath of mediaEntries) {
    const mime = mimeFromMediaPath(mediaPath);
    if (!mime) continue;
    const base64 = await zip.files[mediaPath].async('base64');
    const dataUrl = `data:${mime};base64,${base64}`;
    const loaded = await loadImage(dataUrl);
    const asset: MediaWithImage = {
      path: mediaPath,
      name: mediaPath.split('/').pop() || mediaPath,
      dataUrl,
      widthPx: loaded.widthPx,
      heightPx: loaded.heightPx,
      img: loaded.img,
    };
    mediaMap.set(mediaPath, asset);
    extractedMedia.push({
      path: asset.path,
      name: asset.name,
      dataUrl: asset.dataUrl,
      widthPx: asset.widthPx,
      heightPx: asset.heightPx,
    });
  }

  // 4. Inspect SlideLayouts & ordered Slides to identify Cover, Section, Content, Closing sources
  const layoutPaths = Object.keys(zip.files)
    .filter((p) => /^ppt\/slideLayouts\/slideLayout\d+\.xml$/i.test(p))
    .sort((a, b) => {
      const na = Number(a.match(/\d+/)?.[0] || 0);
      const nb = Number(b.match(/\d+/)?.[0] || 0);
      return na - nb;
    });

  interface LayoutMeta {
    path: string;
    relsPath: string;
    masterPath: string;
    masterRelsPath: string;
    masterDoc: Document | null;
    doc: Document;
    name: string;
    type: string;
    phTypes: string[];
    showMasterSp: boolean;
    shapeCount: number;
  }

  const masterDocCache = new Map<string, Document | null>();
  async function loadMasterDoc(mp: string): Promise<Document | null> {
    if (masterDocCache.has(mp)) return masterDocCache.get(mp) || null;
    const mf = zip.file(mp);
    const d = mf ? parseXml(await mf.async('string')) : null;
    masterDocCache.set(mp, d);
    return d;
  }

  const layoutsMeta: LayoutMeta[] = [];
  for (const lp of layoutPaths) {
    const lf = zip.file(lp);
    if (!lf) continue;
    const doc = parseXml(await lf.async('string'));
    const rootEl = doc.documentElement;
    const cSld = getFirstByLocalName(doc, 'cSld');
    const name = (cSld?.getAttribute('name') || '').toLowerCase();
    const type = (rootEl?.getAttribute('type') || '').toLowerCase();
    const showMasterSp = rootEl?.getAttribute('showMasterSp') !== '0';
    const phEls = getElementsByLocalName(doc, 'ph');
    const phTypes = phEls.map((el) => (el.getAttribute('type') || 'body').toLowerCase());
    const spTree = getFirstByLocalName(doc, 'spTree');
    const shapeCount = spTree ? spTree.children.length : 0;
    const fileName = lp.split('/').pop()!;
    const relsPath = `ppt/slideLayouts/_rels/${fileName}.rels`;
    const layoutRels = await parseRels(zip, relsPath, 'ppt/slideLayouts');
    const masterRel = Object.values(layoutRels).find(
      (r) => r.type.includes('slideMaster') || r.target.includes('slideMaster')
    );
    const mPath = masterRel?.target || defaultMasterPath;
    const mName = mPath.split('/').pop() || 'slideMaster1.xml';
    const mRelsPath = `ppt/slideMasters/_rels/${mName}.rels`;
    const mDoc = await loadMasterDoc(mPath);

    layoutsMeta.push({
      path: lp,
      relsPath,
      masterPath: mPath,
      masterRelsPath: mRelsPath,
      masterDoc: mDoc,
      doc,
      name,
      type,
      phTypes,
      showMasterSp,
      shapeCount,
    });
  }

  // Discover ordered slides from presentation.xml
  const presRels = await parseRels(zip, 'ppt/_rels/presentation.xml.rels', 'ppt');
  const sldIds = getElementsByLocalName(presXml, 'sldId');
  const orderedSlidePaths: string[] = [];
  for (const sid of sldIds) {
    const rId =
      sid.getAttribute('r:id') ||
      sid.getAttributeNS(
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
        'id'
      );
    if (rId && presRels[rId]) {
      orderedSlidePaths.push(presRels[rId].target);
    }
  }

  if (orderedSlidePaths.length === 0) {
    const foundSlides = Object.keys(zip.files)
      .filter((p) => /^ppt\/slides\/slide\d+\.xml$/i.test(p))
      .sort((a, b) => Number(a.match(/\d+/)?.[0] || 0) - Number(b.match(/\d+/)?.[0] || 0));
    orderedSlidePaths.push(...foundSlides);
  }

  async function getSlideLayoutForSlide(slidePath: string): Promise<LayoutMeta | null> {
    const slideName = slidePath.split('/').pop()!;
    const rels = await parseRels(zip, `ppt/slides/_rels/${slideName}.rels`, 'ppt/slides');
    const layoutEntry = Object.values(rels).find(
      (r) => r.type.includes('slideLayout') || r.target.includes('slideLayout')
    );
    if (!layoutEntry) return null;
    return layoutsMeta.find((l) => l.path === layoutEntry.target) || null;
  }

  const slide1Path = orderedSlidePaths[0];
  const slide2Path = orderedSlidePaths[1];
  const lastSlidePath =
    orderedSlidePaths.length > 2 ? orderedSlidePaths[orderedSlidePaths.length - 1] : undefined;

  const slide1Layout = slide1Path ? await getSlideLayoutForSlide(slide1Path) : null;
  const slide2Layout = slide2Path ? await getSlideLayoutForSlide(slide2Path) : null;

  const coverLayout =
    layoutsMeta.find(
      (l) =>
        l.type === 'title' ||
        l.phTypes.includes('ctrtitle') ||
        /\b(cover|title slide|front)\b/i.test(l.name)
    ) ||
    slide1Layout ||
    layoutsMeta[0] ||
    null;

  const sectionLayout =
    layoutsMeta.find(
      (l) => l.type === 'sechead' || /\b(section|divider|chapter|break)\b/i.test(l.name)
    ) || null;

  const contentLayout =
    slide2Layout ||
    layoutsMeta.find(
      (l) =>
        l !== coverLayout &&
        (l.type === 'obj' ||
          /\b(title and content|content|blank|default|layout)\b/i.test(l.name) ||
          (l.phTypes.includes('title') && l.phTypes.includes('body')))
    ) ||
    layoutsMeta.find((l) => l !== coverLayout) ||
    layoutsMeta[0] ||
    null;

  const closingLayout =
    layoutsMeta.find((l) => /\b(closing|thank|end|back|contact)\b/i.test(l.name)) || null;

  // Metadata trackers during rendering
  let coverBg = colors.dk1;
  let contentBg = colors.lt1;
  let headerBarBg = colors.dk1;
  let coverBackgroundDataUrl: string | undefined;
  let contentBackgroundDataUrl: string | undefined;
  let logoDataUrl: string | undefined;
  let logoPlacement: { x: number; y: number; w: number; h: number } | undefined;
  let footerText: string | undefined;
  let hasNativeMasterLogo = false;

  const canvasW = 1920;
  const canvasH = Math.max(600, Math.round((canvasW * slideHeightIn) / slideWidthIn));
  const pxPerIn = canvasW / slideWidthIn;

  async function renderXmlOntoCanvas(
    ctx: CanvasRenderingContext2D,
    doc: Document,
    relsPath: string,
    baseDir: string,
    role: 'master' | 'cover' | 'section' | 'content' | 'closing',
    placeholdersOut: PlaceholderRect[],
    skipBodySampleText = false
  ): Promise<number> {
    const rels = await parseRels(zip, relsPath, baseDir);
    let chromeCount = 0;

    // 1. Background (<p:bg>)
    const cSld = getFirstByLocalName(doc, 'cSld');
    const bgEl = cSld ? getDirectChildren(cSld, 'bg')[0] : getFirstByLocalName(doc, 'bg');
    if (bgEl) {
      const bgPr = getDirectChildren(bgEl, 'bgPr')[0];
      const bgRef = getDirectChildren(bgEl, 'bgRef')[0];
      if (bgPr) {
        const { fill, drewMedia } = createFillStyle(
          ctx,
          bgPr,
          0,
          0,
          canvasW,
          canvasH,
          schemeMap,
          rels,
          mediaMap
        );
        if (fill) {
          ctx.fillStyle = fill;
          ctx.fillRect(0, 0, canvasW, canvasH);
          const solidHex = extractColorFromNode(getDirectChildren(bgPr, 'solidFill')[0], schemeMap);
          if (drewMedia || !solidHex || !isLightColor(solidHex)) {
            chromeCount++;
          }
        }
        if (drewMedia) chromeCount++;
        const solid = getDirectChildren(bgPr, 'solidFill')[0];
        const hex = extractColorFromNode(solid, schemeMap);
        if (hex) {
          if (role === 'cover') coverBg = hex;
          if (role === 'content' || role === 'master') contentBg = hex;
        }
        const blipFill = getDirectChildren(bgPr, 'blipFill')[0];
        const blip = blipFill ? getFirstByLocalName(blipFill, 'blip') : null;
        const rEmbed = getRelEmbedId(blip);
        if (rEmbed && rels[rEmbed]) {
          const asset = mediaMap.get(rels[rEmbed].target);
          if (asset) {
            if (role === 'cover' && !coverBackgroundDataUrl) coverBackgroundDataUrl = asset.dataUrl;
            if ((role === 'content' || role === 'master') && !contentBackgroundDataUrl) {
              contentBackgroundDataUrl = asset.dataUrl;
            }
          }
        }
      } else if (bgRef) {
        const hex = extractColorFromNode(bgRef, schemeMap);
        if (hex) {
          ctx.fillStyle = `#${hex}`;
          ctx.fillRect(0, 0, canvasW, canvasH);
          if (!isLightColor(hex)) {
            chromeCount++;
          }
          if (role === 'cover') coverBg = hex;
          if (role === 'content' || role === 'master') contentBg = hex;
        }
      }
    }

    // 2. Shape Tree (<p:spTree>)
    const spTree = cSld ? getDirectChildren(cSld, 'spTree')[0] : null;
    if (!spTree) return chromeCount;

    const renderNode = (node: Element, gt: GroupTransform) => {
      if (node.localName === 'grpSp') {
        const grpSpPr = getDirectChildren(node, 'grpSpPr')[0];
        const xfrm = grpSpPr ? getDirectChildren(grpSpPr, 'xfrm')[0] : null;
        if (xfrm) {
          const off = getDirectChildren(xfrm, 'off')[0];
          const ext = getDirectChildren(xfrm, 'ext')[0];
          const chOff = getDirectChildren(xfrm, 'chOff')[0];
          const chExt = getDirectChildren(xfrm, 'chExt')[0];
          const gx = Number(off?.getAttribute('x') || 0);
          const gy = Number(off?.getAttribute('y') || 0);
          const gw = Number(ext?.getAttribute('cx') || 1);
          const gh = Number(ext?.getAttribute('cy') || 1);
          const cx = Number(chOff?.getAttribute('x') || 0);
          const cy = Number(chOff?.getAttribute('y') || 0);
          const cw = Number(chExt?.getAttribute('cx') || gw) || 1;
          const ch = Number(chExt?.getAttribute('cy') || gh) || 1;

          const subSx = (gw / cw) * gt.scaleX;
          const subSy = (gh / ch) * gt.scaleY;
          const nextGt: GroupTransform = {
            scaleX: subSx,
            scaleY: subSy,
            offsetX: gt.offsetX + gx * gt.scaleX - cx * subSx,
            offsetY: gt.offsetY + gy * gt.scaleY - cy * subSy,
          };
          for (const child of getDirectChildren(node)) {
            if (child.localName !== 'nvGrpSpPr' && child.localName !== 'grpSpPr') {
              renderNode(child, nextGt);
            }
          }
          return;
        }
        for (const child of getDirectChildren(node)) {
          renderNode(child, gt);
        }
        return;
      }

      if (node.localName === 'pic') {
        const blipFill = getDirectChildren(node, 'blipFill')[0];
        const blip = blipFill ? getFirstByLocalName(blipFill, 'blip') : null;
        const rEmbed = getRelEmbedId(blip);
        if (!rEmbed || !rels[rEmbed] || !blipFill) return;
        const asset = mediaMap.get(rels[rEmbed].target);
        if (!asset?.img) return;

        const spPr = getDirectChildren(node, 'spPr')[0];
        const xfrm = spPr ? getDirectChildren(spPr, 'xfrm')[0] : null;
        const box = readXfrmBox(xfrm, gt, pxPerIn);
        if (!box || box.wPx <= 0 || box.hPx <= 0) return;

        ctx.save();
        const cx = box.xPx + box.wPx / 2;
        const cy = box.yPx + box.hPx / 2;
        ctx.translate(cx, cy);
        if (box.rotDeg) ctx.rotate((box.rotDeg * Math.PI) / 180);
        if (box.flipH || box.flipV) ctx.scale(box.flipH ? -1 : 1, box.flipV ? -1 : 1);
        drawBlipToCanvas(
          ctx,
          blipFill,
          asset.img,
          -box.wPx / 2,
          -box.hPx / 2,
          box.wPx,
          box.hPx
        );
        ctx.restore();
        chromeCount++;

        const isFullBleed =
          box.wIn >= slideWidthIn * 0.78 && box.hIn >= slideHeightIn * 0.78;
        if (isFullBleed) {
          if (role === 'cover' && !coverBackgroundDataUrl) {
            coverBackgroundDataUrl = asset.dataUrl;
          } else if ((role === 'content' || role === 'master') && !contentBackgroundDataUrl) {
            contentBackgroundDataUrl = asset.dataUrl;
          }
        } else if (box.wIn > 0.25 && box.hIn > 0.15 && box.wIn <= slideWidthIn * 0.45) {
          if (role === 'master' || role === 'content') {
            hasNativeMasterLogo = true;
          }
          if (!logoDataUrl) {
            logoDataUrl = asset.dataUrl;
            logoPlacement = {
              x: Number(box.xIn.toFixed(2)),
              y: Number(box.yIn.toFixed(2)),
              w: Number(box.wIn.toFixed(2)),
              h: Number(box.hIn.toFixed(2)),
            };
          }
        }
        return;
      }

      if (node.localName === 'sp' || node.localName === 'cxnSp') {
        const nvPr = getFirstByLocalName(node, 'nvPr');
        const ph = nvPr ? getDirectChildren(nvPr, 'ph')[0] : null;
        const spPr = getDirectChildren(node, 'spPr')[0];
        const xfrm = spPr ? getDirectChildren(spPr, 'xfrm')[0] : null;
        const box = readXfrmBox(xfrm, gt, pxPerIn);

        if (ph) {
          const phType = (ph.getAttribute('type') || 'body').toLowerCase();
          const phIdx = ph.getAttribute('idx') || '';
          if (box && box.wIn > 0.2 && box.hIn > 0.2) {
            placeholdersOut.push({
              type: phType,
              idx: phIdx,
              box: {
                x: Number(box.xIn.toFixed(3)),
                y: Number(box.yIn.toFixed(3)),
                w: Number(box.wIn.toFixed(3)),
                h: Number(box.hIn.toFixed(3)),
              },
            });
          }

          if (
            !footerText &&
            (role === 'master' || role === 'content') &&
            phType === 'ftr'
          ) {
            const combined = getElementsByLocalName(node, 't')
              .map((t) => t.textContent || '')
              .join('')
              .trim();
            if (combined && combined.length > 3 && combined.length < 120 && !/click to/i.test(combined)) {
              footerText = combined;
            }
          }
          // Do not paint placeholder prompt boxes onto the clean backdrop
          return;
        }

        if (!spPr || !box) return;

        // Track header bar hex & static footer text for metadata chips
        if (
          (role === 'master' || role === 'content') &&
          box.yIn <= 0.45 &&
          box.wIn >= slideWidthIn * 0.55 &&
          box.hIn >= 0.12 &&
          box.hIn <= 1.35
        ) {
          const solidFill = getDirectChildren(spPr, 'solidFill')[0];
          const barHex = extractColorFromNode(solidFill, schemeMap);
          if (barHex && !isLightColor(barHex)) {
            headerBarBg = barHex;
          }
        }

        if (
          !footerText &&
          (role === 'master' || role === 'content') &&
          box.yIn >= slideHeightIn * 0.85
        ) {
          const combined = getElementsByLocalName(node, 't')
            .map((t) => t.textContent || '')
            .join('')
            .trim();
          if (combined && combined.length > 3 && combined.length < 120) {
            footerText = combined;
          }
        }

        const isLine =
          node.localName === 'cxnSp' ||
          getDirectChildren(spPr, 'prstGeom')[0]?.getAttribute('prst') === 'line' ||
          getDirectChildren(spPr, 'prstGeom')[0]?.getAttribute('prst') === 'straightConnector1';

        const pStyle = getDirectChildren(node, 'style')[0];
        const fillRef = pStyle ? getDirectChildren(pStyle, 'fillRef')[0] : null;
        const lnRef = pStyle ? getDirectChildren(pStyle, 'lnRef')[0] : null;

        ctx.save();
        const cx = box.xPx + box.wPx / 2;
        const cy = box.yPx + box.hPx / 2;
        ctx.translate(cx, cy);
        if (box.rotDeg) ctx.rotate((box.rotDeg * Math.PI) / 180);
        if (box.flipH || box.flipV) ctx.scale(box.flipH ? -1 : 1, box.flipV ? -1 : 1);

        const localX = -box.wPx / 2;
        const localY = -box.hPx / 2;
        const hasPath = traceShapeGeometry(ctx, spPr, localX, localY, box.wPx, box.hPx);

        if (hasPath) {
          if (!isLine) {
            ctx.save();
            ctx.clip();
            const { fill, isExplicit, drewMedia } = createFillStyle(
              ctx,
              spPr,
              localX,
              localY,
              box.wPx,
              box.hPx,
              schemeMap,
              rels,
              mediaMap
            );
            if (drewMedia) chromeCount++;
            if (fill) {
              ctx.fillStyle = fill;
              ctx.fill();
              chromeCount++;
            } else if (!isExplicit && fillRef && Number(fillRef.getAttribute('idx') || 0) > 0) {
              const refColor = parseColorFromContainer(fillRef, schemeMap);
              if (refColor) {
                ctx.fillStyle = parsedColorToCss(refColor);
                ctx.fill();
                chromeCount++;
              }
            }
            ctx.restore();
          }

          traceShapeGeometry(ctx, spPr, localX, localY, box.wPx, box.hPx);
          const ln = getDirectChildren(spPr, 'ln')[0];
          if (ln && !getDirectChildren(ln, 'noFill')[0]) {
            const strokeColor = parseColorFromContainer(ln, schemeMap);
            const widthEmu = Number(ln.getAttribute('w') || 12700);
            const strokePx = Math.max(1, (widthEmu / EMU_PER_INCH) * pxPerIn);
            if (strokeColor) {
              ctx.strokeStyle = parsedColorToCss(strokeColor);
              ctx.lineWidth = strokePx;
              ctx.stroke();
              chromeCount++;
            }
          } else if (!ln && lnRef && Number(lnRef.getAttribute('idx') || 0) > 0) {
            const refLnColor = parseColorFromContainer(lnRef, schemeMap);
            if (refLnColor) {
              ctx.strokeStyle = parsedColorToCss(refLnColor);
              ctx.lineWidth = Math.max(1, pxPerIn / 72);
              ctx.stroke();
              chromeCount++;
            }
          }
        }
        ctx.restore();

        // Render static non-placeholder branding text (skip middle-of-slide sample copy when cloning chrome)
        const isMiddleBodyRegion = box.yIn > 1.35 && box.yIn < slideHeightIn - 0.9;
        if (!(skipBodySampleText && isMiddleBodyRegion)) {
          renderStaticShapeText(ctx, node, box, pxPerIn, schemeMap, fonts.body);
        }
      }
    };

    const identityGt: GroupTransform = { scaleX: 1, scaleY: 1, offsetX: 0, offsetY: 0 };
    for (const child of getDirectChildren(spTree)) {
      if (child.localName !== 'nvGrpSpPr' && child.localName !== 'grpSpPr') {
        renderNode(child, identityGt);
      }
    }
    return chromeCount;
  }

  async function buildRoleBackdrop(
    role: 'cover' | 'section' | 'content' | 'closing',
    layout: LayoutMeta | null,
    sampleSlidePath?: string,
    skipBodySampleText = false
  ): Promise<{
    dataUrl: string;
    placeholders: PlaceholderRect[];
    centerLuminance: number;
    titleLuminance: number;
    chromeCount: number;
    bands: {
      hasHeaderBanner: boolean;
      hasFooterBanner: boolean;
      headerClearIn: number;
      footerClearIn: number;
    };
  }> {
    const canvas = document.createElement('canvas');
    canvas.width = canvasW;
    canvas.height = canvasH;
    const ctx = canvas.getContext('2d')!;
    ctx.fillStyle = role === 'cover' ? `#${colors.dk1}` : `#${colors.lt1}`;
    ctx.fillRect(0, 0, canvasW, canvasH);

    const placeholders: PlaceholderRect[] = [];
    const includeMaster = layout ? layout.showMasterSp : true;
    let chromeCount = 0;

    const targetMasterDoc = layout ? layout.masterDoc : defaultMasterDoc;
    const targetMasterRels = layout
      ? layout.masterRelsPath
      : `ppt/slideMasters/_rels/${defaultMasterPath.split('/').pop()}.rels`;

    if (targetMasterDoc && includeMaster) {
      chromeCount += await renderXmlOntoCanvas(
        ctx,
        targetMasterDoc,
        targetMasterRels,
        'ppt/slideMasters',
        'master',
        placeholders
      );
    }

    if (layout) {
      chromeCount += await renderXmlOntoCanvas(
        ctx,
        layout.doc,
        layout.relsPath,
        'ppt/slideLayouts',
        role,
        placeholders
      );
    }

    if (sampleSlidePath) {
      const sf = zip.file(sampleSlidePath);
      if (sf) {
        const sDoc = parseXml(await sf.async('string'));
        const sName = sampleSlidePath.split('/').pop()!;
        chromeCount += await renderXmlOntoCanvas(
          ctx,
          sDoc,
          `ppt/slides/_rels/${sName}.rels`,
          'ppt/slides',
          role,
          placeholders,
          skipBodySampleText
        );
      }
    }

    const centerLuminance = sampleRegionLuminance(ctx, canvasW, canvasH, 0.2, 0.3, 0.6, 0.4);
    const titleLuminance = sampleRegionLuminance(ctx, canvasW, canvasH, 0.08, 0.04, 0.8, 0.14);
    const bands = scanVisualChromeBands(ctx, canvasW, canvasH, slideHeightIn);

    return {
      dataUrl: canvas.toDataURL('image/png'),
      placeholders,
      centerLuminance,
      titleLuminance,
      chromeCount,
      bands,
    };
  }

  let coverRes = await buildRoleBackdrop('cover', coverLayout, slide1Path);
  let contentRes = await buildRoleBackdrop('content', contentLayout, slide2Path);
  let copySlide1ChromeToContent = false;

  // Single-slide or slide1-hosted templates: if contentLayout rendered zero graphics while slide1/cover has branding, inherit slide1's header/footer chrome
  if (contentRes.chromeCount === 0 && coverRes.chromeCount > 0 && slide1Path) {
    contentRes = await buildRoleBackdrop('content', slide1Layout || coverLayout, slide1Path, true);
    copySlide1ChromeToContent = true;
  }

  const sectionRes = sectionLayout
    ? await buildRoleBackdrop('section', sectionLayout)
    : await buildRoleBackdrop(
        'section',
        copySlide1ChromeToContent ? slide1Layout || coverLayout : contentLayout,
        copySlide1ChromeToContent ? slide1Path : slide2Path,
        true
      );

  const closingRes = closingLayout
    ? await buildRoleBackdrop('closing', closingLayout, lastSlidePath)
    : copySlide1ChromeToContent
      ? contentRes
      : await buildRoleBackdrop('closing', coverLayout, slide1Path, true);

  // If cover background was actually light (e.g., white slide with top/bottom banner), keep coverBg aligned with luminance
  if (coverRes.centerLuminance > 0.65 && isLightColor(colors.lt1)) {
    coverBg = colors.lt1;
  }

  // Fallback logo detection from extractedMedia if not bound via <p:pic> coordinates
  if (!logoDataUrl && extractedMedia.length > 0) {
    const compact = extractedMedia.find(
      (m) => m.widthPx > 0 && m.widthPx < 900 && m.heightPx > 0 && m.heightPx < 450
    );
    if (compact) {
      logoDataUrl = compact.dataUrl;
    }
  }

  if (isLightColor(headerBarBg)) {
    headerBarBg = !isLightColor(colors.dk2)
      ? colors.dk2
      : !isLightColor(colors.accent1)
        ? colors.accent1
        : '0F172A';
  }
  if (isLightColor(coverBg) && coverRes.centerLuminance < 0.48) {
    coverBg = !isLightColor(colors.dk1) ? colors.dk1 : headerBarBg;
  }

  // Derive safe titleBox and contentBox from Content placeholders + visual banner/footer scans
  const toDesignInches = (b: TemplateLayoutBox): TemplateLayoutBox => ({
    x: Number(((b.x / slideWidthIn) * 13.333).toFixed(3)),
    y: Number(((b.y / slideHeightIn) * 7.5).toFixed(3)),
    w: Number(((b.w / slideWidthIn) * 13.333).toFixed(3)),
    h: Number(((b.h / slideHeightIn) * 7.5).toFixed(3)),
  });

  const rawTitlePh = contentRes.placeholders
    .slice()
    .reverse()
    .find((p) => p.type === 'title' || p.type === 'ctrtitle');
  const rawBodyPh = contentRes.placeholders
    .slice()
    .reverse()
    .find((p) => p.type === 'body' || p.type === 'obj');

  const headerClearDesignY = contentRes.bands.hasHeaderBanner
    ? (contentRes.bands.headerClearIn / slideHeightIn) * 7.5
    : 0;
  const footerClearDesignY = contentRes.bands.hasFooterBanner
    ? (contentRes.bands.footerClearIn / slideHeightIn) * 7.5
    : 7.12;

  let titleBox: TemplateLayoutBox = rawTitlePh
    ? toDesignInches(rawTitlePh.box)
    : { x: 0.5, y: 0.36, w: 12.33, h: 0.52 };

  const clampedTitleY = Math.max(
    headerClearDesignY > 0 ? headerClearDesignY + 0.08 : 0.18,
    titleBox.y
  );

  titleBox = {
    x: Math.max(0.35, Math.min(2.2, titleBox.x)),
    y: Number(Math.min(2.1, clampedTitleY).toFixed(3)),
    w: Math.max(8.5, Math.min(12.5, titleBox.w)),
    h: Math.max(0.4, Math.min(0.62, titleBox.h)),
  };

  let contentBox: TemplateLayoutBox = rawBodyPh
    ? toDesignInches(rawBodyPh.box)
    : {
        x: 0.5,
        y: Math.max(1.2, titleBox.y + titleBox.h + 0.25),
        w: 12.33,
        h: 5.0,
      };

  const minContentY = Math.max(1.15, titleBox.y + titleBox.h + 0.12);
  const clampedContentY = Math.max(minContentY, Math.min(2.45, contentBox.y));
  const maxContentBottom = Math.min(7.04, footerClearDesignY - 0.06);

  contentBox = {
    x: Math.max(0.35, Math.min(1.4, contentBox.x)),
    y: Number(clampedContentY.toFixed(3)),
    w: Math.max(10.6, Math.min(12.5, contentBox.w)),
    h: Number(Math.max(4.1, maxContentBottom - clampedContentY).toFixed(3)),
  };

  const isDarkCover = coverRes.centerLuminance < 0.48;
  const isDarkSection = sectionRes.centerLuminance < 0.48;
  const isDarkContent = contentRes.centerLuminance < 0.48;
  const isDarkTitleZone = contentRes.titleLuminance < 0.48 && !contentRes.bands.hasHeaderBanner;

  const layoutZones: TemplateLayoutZones = {
    titleBox,
    contentBox,
    coverTitleBox: coverRes.placeholders.find((p) => p.type === 'ctrtitle' || p.type === 'title')
      ?.box,
    titleColor: isDarkTitleZone ? 'FFFFFF' : isDarkContent ? 'FFFFFF' : colors.dk1,
    coverTextColor: isDarkCover ? 'FFFFFF' : colors.dk1,
    sectionTextColor: isDarkSection ? 'FFFFFF' : colors.dk1,
    isDarkCover,
    isDarkSection,
    isDarkContent,
    hasNativeMasterLogo: hasNativeMasterLogo || contentRes.bands.hasHeaderBanner,
    hasNativeHeaderBanner: contentRes.bands.hasHeaderBanner,
    hasNativeFooterBanner: contentRes.bands.hasFooterBanner,
    headerClearY: Number((headerClearDesignY || 0).toFixed(3)),
    footerClearY: Number(footerClearDesignY.toFixed(3)),
  };

  return {
    fileName: templateFileName,
    uploadedAt: new Date().toISOString(),
    parserVersion: CURRENT_TEMPLATE_PARSER_VERSION,
    slideWidthIn,
    slideHeightIn,
    colors: {
      ...colors,
      coverBg,
      contentBg,
      headerBarBg,
    },
    fonts,
    rawTemplateBase64,
    layoutSelection: {
      coverLayoutPath: coverLayout?.path,
      sectionLayoutPath: copySlide1ChromeToContent
        ? (slide1Layout || coverLayout)?.path
        : sectionLayout?.path,
      contentLayoutPath: copySlide1ChromeToContent
        ? (slide1Layout || coverLayout)?.path
        : contentLayout?.path,
      closingLayoutPath: copySlide1ChromeToContent
        ? (slide1Layout || coverLayout)?.path
        : closingLayout?.path,
      copySlide1ChromeToContent,
    },
    coverBackgroundDataUrl: coverBackgroundDataUrl || coverRes.dataUrl,
    contentBackgroundDataUrl: contentBackgroundDataUrl || contentRes.dataUrl,
    coverBackdropDataUrl: coverRes.dataUrl,
    sectionBackdropDataUrl: sectionRes.dataUrl,
    contentBackdropDataUrl: contentRes.dataUrl,
    closingBackdropDataUrl: closingRes.dataUrl,
    layoutZones,
    logoDataUrl,
    logoPlacement,
    logoPositionMode: 'auto',
    footerText,
    extractedMedia,
  };
}
