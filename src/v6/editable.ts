/**
 * True Native Editable PowerPoint (.pptx) exporter using pptxgenjs.
 *
 * Every template slide is emitted as genuine PowerPoint shapes, editable textboxes,
 * native tables, native bar charts, and embedded images — NO flat screenshot background
 * and NO transparent-text overlay hack. Only bespoke custom HTML/SVG slides (`s.custom`)
 * fall back to high-res rasterization when running in a browser DOM.
 */
import type { DeckTheme, SlideState } from './types';
import { DEFAULT_STYLE, fit, formatCoverNames, normalize, type CoverInfo, type DeckStyle, type SlideData } from './templates';
import { imageSource } from './illustrations';
import { baseCss, clippedSlideText, fontCss, H, rasterize, W } from './slides';

const SLIDE_W = 13.333;
const SLIDE_H = 7.5;
const MX = 0.65;
const CW = SLIDE_W - MX * 2;

const cleanHex = (c: string | undefined, fallback = '0F172A') => {
  const s = String(c || '').trim().replace(/^#/, '');
  return /^[0-9a-f]{6}$/i.test(s) ? s.toUpperCase() : fallback;
};

function mixHex(a: string, b: string, ratio: number) {
  const pa = cleanHex(a);
  const pb = cleanHex(b);
  const ch = (h: string, i: number) => parseInt(h.slice(i, i + 2), 16);
  const t = Math.max(0, Math.min(1, ratio));
  return [0, 2, 4]
    .map(i => Math.round(ch(pa, i) * (1 - t) + ch(pb, i) * t).toString(16).padStart(2, '0'))
    .join('')
    .toUpperCase();
}

function contrastInk(bgHex: string) {
  const h = cleanHex(bgHex, 'FFFFFF');
  const lum = [0, 2, 4]
    .map(i => parseInt(h.slice(i, i + 2), 16) / 255)
    .map(v => (v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4));
  return 0.2126 * lum[0] + 0.7152 * lum[1] + 0.0722 * lum[2] > 0.34 ? '0F172A' : 'FFFFFF';
}

const isSupportedImage = (src?: string): src is string =>
  !!src && /^data:image\/(jpeg|jpg|png|webp|gif);base64,/i.test(src);

async function prepareImage(src: string): Promise<string | null> {
  if (!isSupportedImage(src)) return null;
  if (!/^data:image\/webp/i.test(src)) return src;
  // Convert WebP to PNG when running in a browser (PowerPoint has uneven WebP support).
  if (typeof document === 'undefined' || typeof Image === 'undefined') return null;
  try {
    const im = new Image();
    await new Promise<void>((res, rej) => {
      im.onload = () => res();
      im.onerror = () => rej(new Error('image decode failed'));
      im.src = src;
    });
    const canvas = document.createElement('canvas');
    canvas.width = im.naturalWidth || 800;
    canvas.height = im.naturalHeight || 600;
    canvas.getContext('2d')!.drawImage(im, 0, 0);
    const out = canvas.toDataURL('image/png');
    canvas.width = canvas.height = 0;
    return out;
  } catch {
    return null;
  }
}

function dataUrlMimeSize(dataUrl: string): { w: number; h: number } | null {
  try {
    const b64 = dataUrl.split(',')[1] || '';
    const bin = atob(b64.slice(0, 64));
    if (dataUrl.startsWith('data:image/png') && bin.length >= 24) {
      const w = (bin.charCodeAt(16) << 24) | (bin.charCodeAt(17) << 16) | (bin.charCodeAt(18) << 8) | bin.charCodeAt(19);
      const h = (bin.charCodeAt(20) << 24) | (bin.charCodeAt(21) << 16) | (bin.charCodeAt(22) << 8) | bin.charCodeAt(23);
      if (w > 0 && h > 0) return { w, h };
    }
  } catch { /* fall back to default box fill */ }
  return null;
}

function fitInBox(src: string, bx: number, by: number, bw: number, bh: number) {
  const dim = dataUrlMimeSize(src);
  if (!dim) return { x: bx, y: by, w: bw, h: bh };
  const s = Math.min(bw / dim.w, bh / dim.h);
  const w = dim.w * s;
  const h = dim.h * s;
  return { x: bx + (bw - w) / 2, y: by + (bh - h) / 2, w, h };
}

type BuildCtx = {
  ppt: any;
  slide: any;
  d: SlideData;
  n: number;
  total: number;
  theme: DeckTheme;
  rtl: boolean;
  cover: CoverInfo;
  style: DeckStyle;
  bg: string;
  surface: string;
  text: string;
  muted: string;
  accent: string;
  accent2: string;
  border: string;
  hFont: string;
  bFont: string;
  align: 'left' | 'right';
  ts: number;
  bs: number;
};

const NO_LINE = { type: 'none' as const };

function addHeader(ctx: BuildCtx, center = false) {
  const { slide, d, accent, text, muted, hFont, bFont, rtl, ts, bs } = ctx;
  const align = center ? 'center' : ctx.align;
  const kx = center ? (SLIDE_W - 0.65) / 2 : rtl ? SLIDE_W - MX - 0.65 : MX;
  slide.addShape('roundRect', {
    x: kx, y: 0.42, w: 0.65, h: 0.08,
    fill: { color: accent }, line: NO_LINE, rectRadius: 0.04,
  });
  const titlePt = Math.max(20, Math.round(fit(d.title, 30, 34, 21, ts)));
  slide.addText(d.title || ' ', {
    x: MX, y: 0.56, w: CW, h: 0.68,
    fontFace: hFont, fontSize: titlePt, bold: true, color: text,
    align, valign: 'top', rtlMode: rtl, fit: 'shrink', margin: 0,
  });
  if (d.subtitle) {
    slide.addText(d.subtitle, {
      x: MX, y: 1.24, w: CW, h: 0.42,
      fontFace: bFont, fontSize: Math.max(12, Math.round(15 * bs)), color: muted,
      align, valign: 'top', rtlMode: rtl, fit: 'shrink', margin: 0,
    });
    return 1.82;
  }
  return 1.42;
}

function addFooter(ctx: BuildCtx, light = false) {
  const { slide, d, n, total, muted, bFont, rtl, style, surface, border } = ctx;
  const col = light ? 'FFFFFF' : muted;
  if (d.source) {
    slide.addText(d.source, {
      x: rtl ? MX + 1.2 : MX, y: SLIDE_H - 0.44, w: CW - 1.3, h: 0.28,
      fontFace: bFont, fontSize: 9.5, color: col,
      align: rtl ? 'right' : 'left', valign: 'middle', rtlMode: rtl, margin: 0,
      transparency: light ? 25 : 0,
    });
  }
  if (style.showNumbers) {
    const px = rtl ? MX : SLIDE_W - MX - 0.9;
    if (!light) {
      slide.addShape('roundRect', {
        x: px, y: SLIDE_H - 0.46, w: 0.9, h: 0.3,
        fill: { color: surface }, line: { color: border, width: 0.75 }, rectRadius: 0.15,
      });
    }
    slide.addText(`${n} / ${total}`, {
      x: px, y: SLIDE_H - 0.46, w: 0.9, h: 0.3,
      fontFace: bFont, fontSize: 10, bold: true, color: col,
      align: 'center', valign: 'middle', margin: 0,
    });
  }
}

function addCard(ctx: BuildCtx, x: number, y: number, w: number, h: number, opts: { fill?: string; barColor?: string; barSide?: 'start' | 'top' } = {}) {
  const { slide, surface, border, rtl } = ctx;
  slide.addShape('roundRect', {
    x, y, w, h,
    fill: { color: opts.fill || surface },
    line: { color: border, width: 0.75 },
    rectRadius: 0.14,
  });
  if (opts.barColor) {
    if (opts.barSide === 'top') {
      slide.addShape('roundRect', {
        x: x + 0.08, y, w: Math.max(0.2, w - 0.16), h: 0.07,
        fill: { color: opts.barColor }, line: NO_LINE, rectRadius: 0.03,
      });
    } else {
      const bx = rtl ? x + w - 0.08 : x;
      slide.addShape('rect', {
        x: bx, y: y + 0.1, w: 0.08, h: Math.max(0.2, h - 0.2),
        fill: { color: opts.barColor }, line: NO_LINE,
      });
    }
  }
}

function xPos(rtl: boolean, startX: number, w: number) {
  return rtl ? SLIDE_W - startX - w : startX;
}

async function buildNativeSlide(ctx: BuildCtx) {
  const { slide, d, n, total, bg, surface, text, muted, accent, accent2, hFont, bFont, rtl, cover, ts, bs } = ctx;
  const imgData = d.userImage ? await prepareImage(d.userImage) : null;
  const logoData = cover.logo ? await prepareImage(cover.logo) : null;
  const layout = d.layout;
  slide.background = { color: bg };

  if (layout === 'cover') {
    // Crisp top dual-tone accent ribbon (strictly inside slide bounds; no overflowing ovals!)
    slide.addShape('rect', { x: 0, y: 0, w: SLIDE_W * 0.65, h: 0.11, fill: { color: accent }, line: NO_LINE });
    slide.addShape('rect', { x: SLIDE_W * 0.65, y: 0, w: SLIDE_W * 0.35, h: 0.11, fill: { color: accent2 }, line: NO_LINE });
    const hasImg = !!imgData;
    // Subtle in-bounds geometric accent panel on the far edge when no cover photo is present
    if (!hasImg) {
      slide.addShape('rect', {
        x: rtl ? 0 : SLIDE_W - 0.36, y: 0.11, w: 0.36, h: SLIDE_H - 0.11,
        fill: { color: mixHex(bg, accent, 0.14) }, line: NO_LINE,
      });
    }
    const textW = hasImg ? 6.8 : 10.8;
    const tx = rtl ? (hasImg ? SLIDE_W - MX - textW : MX + 0.5) : MX + 0.2;
    let cy = 1.65;
    if (d.label) {
      slide.addShape('roundRect', {
        x: rtl ? tx + textW - 2.9 : tx, y: cy, w: 2.9, h: 0.42,
        fill: { color: mixHex(bg, accent, 0.16) }, line: { color: accent, width: 0.8 }, rectRadius: 0.21,
      });
      slide.addText(d.label.toUpperCase(), {
        x: rtl ? tx + textW - 2.9 : tx, y: cy, w: 2.9, h: 0.42,
        fontFace: bFont, fontSize: 10.5, bold: true, color: accent,
        align: 'center', valign: 'middle', rtlMode: rtl, fit: 'shrink', margin: 0,
      });
      cy += 0.68;
    }
    const titleSize = Math.max(28, Math.round(fit(d.title, 46, 30, 30, ts * (ctx.style.coverTitleScale || 1))));
    slide.addText(d.title || ' ', {
      x: tx, y: cy, w: textW, h: 2.1,
      fontFace: hFont, fontSize: titleSize, bold: true, color: text,
      align: ctx.align, valign: 'top', rtlMode: rtl, fit: 'shrink', margin: 0,
    });
    cy += 2.15;
    if (d.subtitle) {
      slide.addText(d.subtitle, {
        x: tx, y: cy, w: textW, h: 0.85,
        fontFace: bFont, fontSize: Math.max(14, Math.round(18 * bs)), color: muted,
        align: ctx.align, valign: 'top', rtlMode: rtl, fit: 'shrink', margin: 0,
      });
      cy += 1.0;
    }
    const parsedNames = formatCoverNames(cover.presenter, ctx.style.nameLayout || 'auto');
    const subMeta = [cover.institution, cover.date].filter(Boolean);
    if (parsedNames.names.length || subMeta.length) {
      const metaY = Math.min(cy, 5.1);
      const bx = rtl ? tx + textW - 0.06 : tx;
      const metaTextLines = parsedNames.names.length
        ? parsedNames.mode === 'inline'
          ? [parsedNames.names.join(' · ')]
          : parsedNames.mode === 'columns'
            ? parsedNames.names.reduce<string[]>((acc, nm, idx) => {
                const line = `${idx + 1}. ${nm}`;
                if (idx % 2 === 0) acc.push(line);
                else acc[acc.length - 1] += `     |     ${line}`;
                return acc;
              }, [])
            : parsedNames.names.map((nm, idx) => `${idx + 1}. ${nm}`)
        : [];
      const boxH = Math.min(2.05, Math.max(0.9, (metaTextLines.length + (subMeta.length ? 1 : 0)) * 0.34 + 0.16));
      slide.addShape('rect', { x: bx, y: metaY, w: 0.06, h: boxH, fill: { color: accent }, line: NO_LINE });
      const runs: any[] = metaTextLines.map((ln, idx) => ({
        text: ln,
        options: {
          fontSize: Math.max(11.5, Math.round(13.5 * (ctx.style.coverNameScale || 1))),
          bold: true,
          color: text,
          breakLine: idx < metaTextLines.length - 1 || subMeta.length > 0,
          paraSpaceAfter: 3,
        },
      }));
      if (subMeta.length) {
        runs.push({
          text: subMeta.join('  ·  '),
          options: { fontSize: Math.max(10.5, Math.round(12 * (ctx.style.coverNameScale || 1))), color: muted },
        });
      }
      slide.addText(runs, {
        x: rtl ? tx : tx + 0.22, y: metaY, w: textW - 0.25, h: boxH,
        fontFace: bFont, align: ctx.align, valign: 'top', rtlMode: rtl, fit: 'shrink', margin: 0,
      });
    }
    if (imgData) {
      const ix = rtl ? 0.55 : SLIDE_W - 5.15;
      addCard(ctx, ix, 0.72, 4.6, 6.06, { fill: 'FFFFFF' });
      const box = fitInBox(imgData, ix + 0.14, 0.86, 4.32, 5.78);
      slide.addImage({ data: imgData, ...box });
    }
    if (logoData) {
      slide.addImage({ data: logoData, x: rtl ? SLIDE_W - MX - 1.6 : MX, y: SLIDE_H - 0.98, w: 1.5, h: 0.65 });
    }
    return;
  }

  if (layout === 'section') {
    slide.background = { color: accent };
    const ink = contrastInk(accent);
    slide.addText(d.value || String(n).padStart(2, '0'), {
      x: MX, y: 1.45, w: CW, h: 1.9,
      fontFace: hFont, fontSize: 96, bold: true, color: ink, transparency: 72,
      align: ctx.align, valign: 'bottom', margin: 0,
    });
    slide.addText(d.title || ' ', {
      x: MX, y: 3.15, w: CW, h: 1.35,
      fontFace: hFont, fontSize: Math.max(28, Math.round(fit(d.title, 44, 28, 28, ts))), bold: true, color: ink,
      align: ctx.align, valign: 'top', rtlMode: rtl, fit: 'shrink', margin: 0,
    });
    if (d.subtitle) {
      slide.addText(d.subtitle, {
        x: MX, y: 4.55, w: CW - 1.5, h: 0.9,
        fontFace: bFont, fontSize: Math.max(14, Math.round(18 * bs)), color: ink, transparency: 12,
        align: ctx.align, valign: 'top', rtlMode: rtl, fit: 'shrink', margin: 0,
      });
    }
    addFooter(ctx, true);
    return;
  }

  if (layout === 'closing') {
    // Clean, balanced closing slide — strictly in-bounds accent bars & neatly formatted multi-student names.
    slide.addShape('rect', { x: 0, y: 0, w: SLIDE_W * 0.65, h: 0.1, fill: { color: accent }, line: NO_LINE });
    slide.addShape('rect', { x: SLIDE_W * 0.65, y: 0, w: SLIDE_W * 0.35, h: 0.1, fill: { color: accent2 }, line: NO_LINE });
    slide.addShape('roundRect', {
      x: (SLIDE_W - 0.85) / 2, y: 1.45, w: 0.85, h: 0.09,
      fill: { color: accent }, line: NO_LINE, rectRadius: 0.04,
    });
    slide.addText(d.title || 'Thank You', {
      x: MX, y: 1.72, w: CW, h: 1.25,
      fontFace: hFont, fontSize: Math.max(32, Math.round(fit(d.title, 54, 22, 34, ts))), bold: true, color: text,
      align: 'center', valign: 'middle', rtlMode: rtl, fit: 'shrink', margin: 0,
    });
    if (d.subtitle) {
      slide.addText(d.subtitle, {
        x: 1.6, y: 3.02, w: SLIDE_W - 3.2, h: 0.72,
        fontFace: bFont, fontSize: Math.max(14, Math.round(18 * bs)), color: muted,
        align: 'center', valign: 'top', rtlMode: rtl, fit: 'shrink', margin: 0,
      });
    }
    const parsedClosing = formatCoverNames(cover.presenter, ctx.style.nameLayout || 'auto');
    if (parsedClosing.names.length || cover.institution) {
      const nameLines = parsedClosing.names.length > 1
        ? parsedClosing.names.reduce<string[]>((acc, nm, idx) => {
            const entry = `${idx + 1}. ${nm}`;
            if (parsedClosing.mode === 'list') acc.push(entry);
            else if (idx % 2 === 0) acc.push(entry);
            else acc[acc.length - 1] += `     ·     ${entry}`;
            return acc;
          }, [])
        : parsedClosing.names;
      const cardH = Math.min(2.15, Math.max(0.85, (nameLines.length + (cover.institution ? 1 : 0)) * 0.34 + 0.32));
      const cardY = 3.92;
      slide.addShape('roundRect', {
        x: 2.0, y: cardY, w: SLIDE_W - 4.0, h: cardH,
        fill: { color: surface }, line: { color: ctx.border, width: 0.75 }, rectRadius: 0.16,
      });
      const runs: any[] = nameLines.map((ln, idx) => ({
        text: ln,
        options: {
          fontSize: 13.5, bold: true, color: text,
          breakLine: idx < nameLines.length - 1 || !!cover.institution,
          paraSpaceAfter: 4,
        },
      }));
      if (cover.institution) {
        runs.push({ text: cover.institution, options: { fontSize: 12.5, bold: true, color: accent } });
      }
      slide.addText(runs, {
        x: 2.3, y: cardY + 0.14, w: SLIDE_W - 4.6, h: cardH - 0.28,
        fontFace: bFont, align: 'center', valign: 'middle', rtlMode: rtl, fit: 'shrink', margin: 0,
      });
    }
    if (logoData) slide.addImage({ data: logoData, x: (SLIDE_W - 1.5) / 2, y: 6.18, w: 1.5, h: 0.62 });
    slide.addShape('rect', { x: 0, y: SLIDE_H - 0.08, w: SLIDE_W, h: 0.08, fill: { color: accent }, line: NO_LINE });
    addFooter(ctx);
    return;
  }

  if (layout === 'quote') {
    slide.addText('“', {
      x: MX, y: 1.15, w: CW, h: 1.2,
      fontFace: 'Georgia', fontSize: 110, bold: true, color: accent, align: 'center', margin: 0,
    });
    slide.addText(d.quote || d.title, {
      x: 1.5, y: 2.35, w: SLIDE_W - 3.0, h: 2.6,
      fontFace: hFont, fontSize: Math.max(20, Math.round(fit(d.quote || d.title, 30, 90, 20, ts))), bold: true, color: text,
      align: 'center', valign: 'middle', rtlMode: rtl, fit: 'shrink', margin: 0,
    });
    if (d.author) {
      slide.addText(`— ${d.author} —`, {
        x: 2.0, y: 5.15, w: SLIDE_W - 4.0, h: 0.5,
        fontFace: bFont, fontSize: 15, color: muted, align: 'center', valign: 'middle', rtlMode: rtl, margin: 0,
      });
    }
    addFooter(ctx);
    return;
  }

  if (layout === 'image_full' && imgData) {
    const box = fitInBox(imgData, 0, 0, SLIDE_W, SLIDE_H);
    slide.addImage({ data: imgData, ...box });
    slide.addShape('rect', {
      x: 0, y: 4.15, w: SLIDE_W, h: 3.35,
      fill: { color: '070D17', transparency: 26 }, line: NO_LINE,
    });
    slide.addShape('roundRect', {
      x: rtl ? SLIDE_W - MX - 0.7 : MX, y: 4.72, w: 0.7, h: 0.08,
      fill: { color: accent }, line: NO_LINE, rectRadius: 0.04,
    });
    slide.addText(d.title || ' ', {
      x: MX, y: 4.92, w: CW - 1.2, h: 1.0,
      fontFace: hFont, fontSize: Math.max(24, Math.round(fit(d.title, 38, 34, 24, ts))), bold: true, color: 'FFFFFF',
      align: ctx.align, valign: 'top', rtlMode: rtl, fit: 'shrink', margin: 0,
    });
    if (d.subtitle) {
      slide.addText(d.subtitle, {
        x: MX, y: 5.9, w: CW - 1.8, h: 0.75,
        fontFace: bFont, fontSize: 15, color: 'E2E8F0',
        align: ctx.align, valign: 'top', rtlMode: rtl, fit: 'shrink', margin: 0,
      });
    }
    addFooter(ctx, true);
    return;
  }

  // Standard content slides share header + footer
  const top = addHeader(ctx, layout === 'cycle');
  const bodyH = SLIDE_H - top - 0.72;

  if (layout === 'agenda') {
    const it = d.items.slice(0, 6);
    const cols = it.length > 4 ? 2 : 1;
    const rows = Math.ceil(it.length / cols);
    const gapX = 0.34, gapY = 0.2;
    const cw = (CW - gapX * (cols - 1)) / cols;
    const ch = Math.min(0.95, (bodyH - gapY * (rows - 1)) / rows);
    const startY = top + (bodyH - (rows * ch + (rows - 1) * gapY)) / 2;
    it.forEach((item, k) => {
      const col = k % cols, row = Math.floor(k / cols);
      const sx = xPos(rtl, MX + col * (cw + gapX), cw);
      const sy = startY + row * (ch + gapY);
      addCard(ctx, sx, sy, cw, ch);
      const nx = rtl ? sx + cw - 0.85 : sx + 0.16;
      slide.addText(String(k + 1).padStart(2, '0'), {
        x: nx, y: sy, w: 0.68, h: ch,
        fontFace: hFont, fontSize: 22, bold: true, color: accent, align: 'center', valign: 'middle', margin: 0,
      });
      const tx = rtl ? sx + 0.18 : sx + 0.92;
      slide.addText([
        { text: item.title, options: { fontSize: Math.round(16 * bs), bold: true, color: text, breakLine: !!item.text } },
        ...(item.text ? [{ text: item.text, options: { fontSize: Math.round(12 * bs), color: muted } }] : []),
      ], {
        x: tx, y: sy + 0.08, w: cw - 1.1, h: ch - 0.16,
        fontFace: bFont, align: ctx.align, valign: 'middle', rtlMode: rtl, fit: 'shrink', margin: 0,
      });
    });
    addFooter(ctx);
    return;
  }

  if (layout === 'cards' || (layout === 'image_points' && !imgData)) {
    const it = d.items.slice(0, 4);
    const variant = n % 3;
    if (variant === 2) {
      // Open borderless editorial columns with hairline vertical dividers & oversized numerals
      const cnt = Math.max(1, it.length);
      const cw = CW / cnt;
      const sy = top + 0.45;
      it.forEach((item, k) => {
        const sx = xPos(rtl, MX + k * cw, cw);
        const col = k % 2 ? accent2 : accent;
        if (k > 0) {
          const lx = rtl ? sx + cw : sx;
          slide.addShape('rect', { x: lx, y: sy + 0.1, w: 0.02, h: Math.min(3.5, bodyH - 0.9), fill: { color: ctx.border }, line: NO_LINE });
        }
        const padX = 0.26;
        slide.addText(String(k + 1).padStart(2, '0'), {
          x: sx + padX, y: sy, w: cw - padX * 2, h: 0.85,
          fontFace: hFont, fontSize: 38, bold: true, color: col, align: ctx.align, valign: 'middle', margin: 0,
        });
        slide.addShape('roundRect', {
          x: rtl ? sx + cw - padX - 0.55 : sx + padX, y: sy + 0.92, w: 0.55, h: 0.06,
          fill: { color: col }, line: NO_LINE, rectRadius: 0.03,
        });
        slide.addText(item.title, {
          x: sx + padX, y: sy + 1.15, w: cw - padX * 2, h: 0.72,
          fontFace: hFont, fontSize: Math.round(17.5 * bs), bold: true, color: text,
          align: ctx.align, valign: 'top', rtlMode: rtl, fit: 'shrink', margin: 0,
        });
        slide.addText(item.text, {
          x: sx + padX, y: sy + 1.92, w: cw - padX * 2, h: Math.max(1.2, bodyH - 2.3),
          fontFace: bFont, fontSize: Math.round(13.5 * bs), color: muted,
          align: ctx.align, valign: 'top', rtlMode: rtl, fit: 'shrink', margin: 0,
        });
      });
      addFooter(ctx);
      return;
    }
    const bento = variant === 1 && it.length === 4;
    const cols = bento ? 2 : Math.max(1, it.length);
    const rows = bento ? 2 : 1;
    const gap = 0.28;
    const cw = (CW - gap * (cols - 1)) / cols;
    const ch = bento ? Math.min(2.1, (bodyH - gap) / 2) : Math.min(3.8, bodyH - 0.25);
    const startY = top + (bodyH - (rows * ch + (rows - 1) * gap)) / 2;
    it.forEach((item, k) => {
      const col = k % cols, row = Math.floor(k / cols);
      const sx = xPos(rtl, MX + col * (cw + gap), cw);
      const sy = startY + row * (ch + gap);
      const bar = k % 2 === 0 ? accent : accent2;
      addCard(ctx, sx, sy, cw, ch, {
        fill: bento && (k === 0 || k === 3) ? mixHex(surface, bar, 0.1) : surface,
        barColor: bar,
        barSide: bento ? 'start' : 'top',
      });
      const pad = 0.28;
      const badgeX = rtl ? sx + cw - pad - 0.52 : sx + pad;
      slide.addShape('roundRect', {
        x: badgeX, y: sy + pad, w: 0.52, h: 0.52,
        fill: { color: mixHex(surface, bar, 0.18) }, line: { color: bar, width: 0.75 }, rectRadius: 0.12,
      });
      slide.addText(String(k + 1), {
        x: badgeX, y: sy + pad, w: 0.52, h: 0.52,
        fontFace: hFont, fontSize: 16, bold: true, color: bar, align: 'center', valign: 'middle', margin: 0,
      });
      if (bento) {
        const tx = rtl ? sx + pad : sx + pad + 0.7;
        slide.addText([
          { text: item.title, options: { fontSize: Math.round(16 * bs), bold: true, color: text, breakLine: !!item.text } },
          ...(item.text ? [{ text: item.text, options: { fontSize: Math.round(12.5 * bs), color: muted } }] : []),
        ], {
          x: tx, y: sy + 0.22, w: cw - pad * 2 - 0.7, h: ch - 0.44,
          fontFace: bFont, align: ctx.align, valign: 'middle', rtlMode: rtl, fit: 'shrink', margin: 0,
        });
      } else {
        slide.addText(item.title, {
          x: sx + pad, y: sy + pad + 0.72, w: cw - pad * 2, h: 0.65,
          fontFace: hFont, fontSize: Math.round(18 * bs), bold: true, color: text,
          align: ctx.align, valign: 'top', rtlMode: rtl, fit: 'shrink', margin: 0,
        });
        slide.addText(item.text, {
          x: sx + pad, y: sy + pad + 1.42, w: cw - pad * 2, h: ch - pad * 2 - 1.48,
          fontFace: bFont, fontSize: Math.round(13.5 * bs), color: muted,
          align: ctx.align, valign: 'top', rtlMode: rtl, fit: 'shrink', margin: 0,
        });
      }
    });
    addFooter(ctx);
    return;
  }

  if (layout === 'steps') {
    const it = d.items.slice(0, 5);
    const cnt = Math.max(1, it.length);
    const gap = 0.22;
    const cw = (CW - gap * (cnt - 1)) / cnt;
    const lineY = top + 0.72;
    slide.addShape('rect', {
      x: MX + cw / 2, y: lineY, w: Math.max(0.5, CW - cw), h: 0.05,
      fill: { color: accent, transparency: 55 }, line: NO_LINE,
    });
    it.forEach((item, k) => {
      const sx = xPos(rtl, MX + k * (cw + gap), cw);
      const circle = 0.76;
      const cx = sx + (cw - circle) / 2;
      const cColor = k % 2 === 0 ? accent : accent2;
      slide.addShape('ellipse', {
        x: cx, y: lineY - circle / 2 + 0.025, w: circle, h: circle,
        fill: { color: cColor }, line: { color: bg, width: 3 },
      });
      slide.addText(String(k + 1), {
        x: cx, y: lineY - circle / 2 + 0.025, w: circle, h: circle,
        fontFace: hFont, fontSize: 20, bold: true, color: contrastInk(cColor), align: 'center', valign: 'middle', margin: 0,
      });
      const cy = lineY + 0.62;
      const ch = Math.min(2.9, SLIDE_H - cy - 0.85);
      addCard(ctx, sx, cy, cw, ch, { barColor: cColor, barSide: 'top' });
      slide.addText([
        { text: item.title, options: { fontSize: Math.round(15.5 * bs), bold: true, color: text, breakLine: !!item.text } },
        ...(item.text ? [{ text: item.text, options: { fontSize: Math.round(12.5 * bs), color: muted } }] : []),
      ], {
        x: sx + 0.18, y: cy + 0.24, w: cw - 0.36, h: ch - 0.38,
        fontFace: bFont, align: 'center', valign: 'top', rtlMode: rtl, fit: 'shrink', margin: 0,
      });
    });
    addFooter(ctx);
    return;
  }

  if (layout === 'timeline') {
    const it = d.items.slice(0, 6);
    const cnt = Math.max(1, it.length);
    const gap = 0.18;
    const cw = (CW - gap * (cnt - 1)) / cnt;
    const railY = top + 1.3;
    slide.addShape('rect', {
      x: MX, y: railY, w: CW, h: 0.04,
      fill: { color: ctx.border }, line: NO_LINE,
    });
    it.forEach((item, k) => {
      const sx = xPos(rtl, MX + k * (cw + gap), cw);
      const pinColor = k % 2 === 0 ? accent : accent2;
      slide.addText(item.value || String(k + 1), {
        x: sx, y: railY - 0.68, w: cw, h: 0.5,
        fontFace: hFont, fontSize: Math.round(18 * ts), bold: true, color: pinColor,
        align: ctx.align, valign: 'bottom', rtlMode: rtl, fit: 'shrink', margin: 0,
      });
      slide.addShape('ellipse', {
        x: sx + (rtl ? cw - 0.26 : 0), y: railY - 0.11, w: 0.26, h: 0.26,
        fill: { color: bg }, line: { color: pinColor, width: 3.5 },
      });
      slide.addText([
        { text: item.title, options: { fontSize: Math.round(14.5 * bs), bold: true, color: text, breakLine: !!item.text } },
        ...(item.text ? [{ text: item.text, options: { fontSize: Math.round(11.8 * bs), color: muted } }] : []),
      ], {
        x: sx, y: railY + 0.3, w: cw, h: bodyH - 1.65,
        fontFace: bFont, align: ctx.align, valign: 'top', rtlMode: rtl, fit: 'shrink', margin: 0,
      });
    });
    addFooter(ctx);
    return;
  }

  if (layout === 'comparison') {
    const colW = (CW - 0.95) / 2;
    const ch = Math.min(4.2, bodyH - 0.18);
    const sy = top + (bodyH - ch) / 2;
    const drawSide = (side: { title: string; items: string[] }, idx: number) => {
      const sx = xPos(rtl, idx === 0 ? MX : MX + colW + 0.95, colW);
      const bar = idx === 0 ? accent : accent2;
      addCard(ctx, sx, sy, colW, ch);
      slide.addShape('rect', { x: sx, y: sy, w: colW, h: 0.72, fill: { color: bar }, line: NO_LINE });
      slide.addText(side.title || ' ', {
        x: sx + 0.24, y: sy, w: colW - 0.48, h: 0.72,
        fontFace: hFont, fontSize: Math.round(18 * ts), bold: true, color: contrastInk(bar),
        align: ctx.align, valign: 'middle', rtlMode: rtl, fit: 'shrink', margin: 0,
      });
      const bullets = side.items.slice(0, 5).map(t => ({
        text: t,
        options: { bullet: true, fontSize: Math.round(14.5 * bs), color: text, breakLine: true, paraSpaceAfter: 8 },
      }));
      slide.addText(bullets, {
        x: sx + 0.28, y: sy + 0.9, w: colW - 0.56, h: ch - 1.08,
        fontFace: bFont, align: ctx.align, valign: 'top', rtlMode: rtl, fit: 'shrink', margin: 0,
      });
    };
    drawSide(d.left, 0);
    drawSide(d.right, 1);
    slide.addShape('ellipse', {
      x: (SLIDE_W - 0.68) / 2, y: sy + (ch - 0.68) / 2, w: 0.68, h: 0.68,
      fill: { color: text }, line: { color: bg, width: 2 },
    });
    slide.addText('VS', {
      x: (SLIDE_W - 0.68) / 2, y: sy + (ch - 0.68) / 2, w: 0.68, h: 0.68,
      fontFace: hFont, fontSize: 13, bold: true, color: bg, align: 'center', valign: 'middle', margin: 0,
    });
    addFooter(ctx);
    return;
  }

  if (layout === 'table') {
    const rows = d.rows.slice(0, 7);
    const cols = Math.max(d.headers.length, ...rows.map(r => r.length), 1);
    const hdrInk = contrastInk(accent);
    const zebra = mixHex(surface, accent, 0.08);
    const tableRows: any[][] = [
      Array.from({ length: cols }, (_, i) => ({
        text: d.headers[i] || '',
        options: { fill: { color: accent }, color: hdrInk, bold: true, fontFace: hFont, fontSize: Math.round(13 * bs), align: ctx.align, valign: 'middle' },
      })),
      ...rows.map((r, ri) => Array.from({ length: cols }, (_, ci) => ({
        text: r[ci] || '',
        options: {
          fill: { color: ri % 2 === 1 ? zebra : surface },
          color: text,
          bold: ci === 0,
          fontFace: bFont,
          fontSize: Math.round(12 * bs),
          align: ctx.align,
          valign: 'middle',
        },
      }))),
    ];
    slide.addTable(tableRows, {
      x: MX, y: top + 0.16, w: CW,
      border: { pt: 0.75, color: ctx.border },
      margin: [0.09, 0.12, 0.09, 0.12],
      colW: Array(cols).fill(CW / cols),
      autoPage: false,
    });
    addFooter(ctx);
    return;
  }

  if (layout === 'stat') {
    const leftW = CW * 0.44;
    const lx = xPos(rtl, MX, leftW);
    slide.addText(d.value || '—', {
      x: lx, y: top + 0.65, w: leftW, h: 1.9,
      fontFace: hFont, fontSize: Math.max(48, Math.round(fit(d.value || '0', 84, 5, 48, ts))), bold: true, color: accent,
      align: ctx.align, valign: 'bottom', margin: 0,
    });
    slide.addText(d.label || '', {
      x: lx, y: top + 2.6, w: leftW, h: 1.3,
      fontFace: bFont, fontSize: Math.round(18 * bs), bold: true, color: text,
      align: ctx.align, valign: 'top', rtlMode: rtl, fit: 'shrink', margin: 0,
    });
    const rightW = CW * 0.51;
    const rx = xPos(rtl, MX + CW * 0.49, rightW);
    const it = d.items.slice(0, 3);
    const gap = 0.2;
    const ch = Math.min(1.25, (bodyH - gap * Math.max(0, it.length - 1)) / Math.max(1, it.length));
    const sy0 = top + (bodyH - (it.length * ch + Math.max(0, it.length - 1) * gap)) / 2;
    it.forEach((item, k) => {
      const sy = sy0 + k * (ch + gap);
      addCard(ctx, rx, sy, rightW, ch, { barColor: k % 2 ? accent2 : accent, barSide: 'start' });
      slide.addText([
        ...(item.title ? [{ text: item.title, options: { fontSize: Math.round(15 * bs), bold: true, color: text, breakLine: !!item.text } }] : []),
        ...(item.text ? [{ text: item.text, options: { fontSize: Math.round(12.5 * bs), color: muted } }] : []),
      ], {
        x: rx + 0.24, y: sy + 0.12, w: rightW - 0.48, h: ch - 0.24,
        fontFace: bFont, align: ctx.align, valign: 'middle', rtlMode: rtl, fit: 'shrink', margin: 0,
      });
    });
    addFooter(ctx);
    return;
  }

  if (layout === 'stats') {
    const it = d.items.slice(0, 4);
    const cnt = Math.max(1, it.length);
    const gap = 0.26;
    const cw = (CW - gap * (cnt - 1)) / cnt;
    const ch = Math.min(3.3, bodyH - 0.4);
    const sy = top + (bodyH - ch) / 2;
    it.forEach((item, k) => {
      const sx = xPos(rtl, MX + k * (cw + gap), cw);
      const col = k % 2 ? accent2 : accent;
      addCard(ctx, sx, sy, cw, ch, { barColor: col, barSide: 'top' });
      slide.addText(item.value || '—', {
        x: sx + 0.22, y: sy + 0.42, w: cw - 0.44, h: 1.0,
        fontFace: hFont, fontSize: Math.round(fit(item.value || '0', 44, 5, 26, ts)), bold: true, color: col,
        align: ctx.align, valign: 'middle', margin: 0,
      });
      slide.addText(item.title, {
        x: sx + 0.22, y: sy + 1.48, w: cw - 0.44, h: 0.65,
        fontFace: hFont, fontSize: Math.round(15.5 * bs), bold: true, color: text,
        align: ctx.align, valign: 'top', rtlMode: rtl, fit: 'shrink', margin: 0,
      });
      slide.addText(item.text, {
        x: sx + 0.22, y: sy + 2.12, w: cw - 0.44, h: ch - 2.28,
        fontFace: bFont, fontSize: Math.round(12.5 * bs), color: muted,
        align: ctx.align, valign: 'top', rtlMode: rtl, fit: 'shrink', margin: 0,
      });
    });
    addFooter(ctx);
    return;
  }

  if (layout === 'chart') {
    const it = d.items.slice(0, 7);
    const nums = it.map(i => parseFloat(String(i.value).replace(/[^\d.\-]/g, '')));
    const allValid = it.length >= 2 && nums.every(Number.isFinite) && nums.some(v => v !== 0);
    const chartW = d.label ? CW * 0.63 : CW;
    const cx = xPos(rtl, MX, chartW);
    if (allValid && ctx.ppt.ChartType?.bar) {
      slide.addChart(ctx.ppt.ChartType.bar, [{ name: d.title || 'Data', labels: it.map(i => i.title), values: nums }], {
        x: cx, y: top + 0.15, w: chartW, h: bodyH - 0.35,
        barDir: 'bar',
        chartColors: [accent, accent2],
        showLegend: false,
        showValue: true,
        dataLabelColor: text,
        dataLabelFontSize: 11,
        catAxisLabelColor: text,
        catAxisLabelFontSize: 11,
        valAxisLabelColor: muted,
        valAxisLabelFontSize: 10,
        catGridLine: { style: 'none' },
        valGridLine: { color: ctx.border, style: 'dash', pt: 0.5 },
        chartArea: { fill: { color: surface }, border: { color: ctx.border, pt: 0.75 } },
      });
    } else {
      const max = Math.max(1, ...nums.filter(Number.isFinite));
      const rowH = Math.min(0.62, bodyH / Math.max(1, it.length));
      it.forEach((item, k) => {
        const y = top + 0.25 + k * rowH;
        const v = Number.isFinite(nums[k]) ? nums[k] : 0;
        slide.addText(item.title, { x: cx, y, w: 2.2, h: rowH - 0.12, fontFace: bFont, fontSize: 12, bold: true, color: text, align: ctx.align, valign: 'middle', rtlMode: rtl, margin: 0 });
        slide.addShape('roundRect', { x: cx + 2.3, y: y + 0.1, w: Math.max(1, chartW - 3.3), h: rowH - 0.32, fill: { color: mixHex(surface, text, 0.08) }, rectRadius: 0.1 });
        slide.addShape('roundRect', { x: cx + 2.3, y: y + 0.1, w: Math.max(0.15, (chartW - 3.3) * Math.max(0.05, v / max)), h: rowH - 0.32, fill: { color: accent }, rectRadius: 0.1 });
        slide.addText(item.value, { x: cx + chartW - 0.9, y, w: 0.9, h: rowH - 0.12, fontFace: hFont, fontSize: 12, bold: true, color: accent, align: 'right', valign: 'middle', margin: 0 });
      });
    }
    if (d.label) {
      const ix = xPos(rtl, MX + CW * 0.66, CW * 0.34);
      const ih = Math.min(2.8, bodyH - 0.6);
      const iy = top + (bodyH - ih) / 2;
      addCard(ctx, ix, iy, CW * 0.34, ih, { barColor: accent2, barSide: 'top' });
      slide.addText([
        { text: rtl ? 'الخلاصة' : 'Key Insight', options: { fontSize: 12, bold: true, color: accent, breakLine: true } },
        { text: d.label, options: { fontSize: Math.round(14.5 * bs), color: text } },
      ], {
        x: ix + 0.28, y: iy + 0.3, w: CW * 0.34 - 0.56, h: ih - 0.52,
        fontFace: bFont, align: ctx.align, valign: 'middle', rtlMode: rtl, fit: 'shrink', margin: 0,
      });
    }
    addFooter(ctx);
    return;
  }

  if (layout === 'image_points' && imgData) {
    // Magazine editorial split: crisp framed image showcase + open typographic list with hairline dividers.
    const imgLeft = n % 2 === 1;
    const imgW = 4.9;
    const gap = 0.5;
    const ptW = CW - imgW - gap;
    const ix = imgLeft ? MX : SLIDE_W - MX - imgW;
    const px = imgLeft ? MX + imgW + gap : MX;
    slide.addShape('roundRect', {
      x: ix, y: top, w: imgW, h: bodyH,
      fill: { color: mixHex(bg, accent, 0.06) }, line: { color: ctx.border, width: 0.5 }, rectRadius: 0.16,
    });
    const box = fitInBox(imgData, ix + 0.16, top + 0.16, imgW - 0.32, bodyH - 0.32);
    slide.addImage({ data: imgData, ...box });
    const it = d.items.slice(0, 5);
    const ph = Math.min(1.08, bodyH / Math.max(1, it.length));
    const sy0 = top + (bodyH - it.length * ph) / 2;
    it.forEach((item, k) => {
      const sy = sy0 + k * ph;
      const dotCol = k % 2 ? accent2 : accent;
      const dx = rtl ? px + ptW - 0.42 : px;
      slide.addShape('ellipse', {
        x: dx, y: sy + (ph - 0.42) / 2, w: 0.42, h: 0.42,
        fill: { color: dotCol }, line: NO_LINE,
      });
      slide.addText(String(k + 1), {
        x: dx, y: sy + (ph - 0.42) / 2, w: 0.42, h: 0.42,
        fontFace: hFont, fontSize: 12.5, bold: true, color: contrastInk(dotCol), align: 'center', valign: 'middle', margin: 0,
      });
      const tx = rtl ? px : px + 0.58;
      slide.addText([
        { text: item.title, options: { fontSize: Math.round(15 * bs), bold: true, color: text, breakLine: !!item.text } },
        ...(item.text ? [{ text: item.text, options: { fontSize: Math.round(12.2 * bs), color: muted } }] : []),
      ], {
        x: tx, y: sy + 0.06, w: ptW - 0.58, h: ph - 0.14,
        fontFace: bFont, align: ctx.align, valign: 'middle', rtlMode: rtl, fit: 'shrink', margin: 0,
      });
      if (k < it.length - 1) {
        slide.addShape('rect', {
          x: px, y: sy + ph - 0.015, w: ptW, h: 0.015,
          fill: { color: ctx.border }, line: NO_LINE,
        });
      }
    });
    if (d.imageCredit) {
      const creditW = imgLeft ? imgW : Math.max(2.2, imgW - 1.15);
      const cleanCredit = ('Image: ' + d.imageCredit).slice(0, 62);
      slide.addText(cleanCredit, {
        x: ix, y: SLIDE_H - 0.44, w: creditW, h: 0.26,
        fontFace: bFont, fontSize: 7.5, color: muted, align: 'left', margin: 0,
      });
    }
    addFooter(ctx);
    return;
  }

  if (layout === 'cycle') {
    const it = d.items.slice(0, 6);
    const cnt = Math.max(3, it.length);
    const cx = SLIDE_W / 2;
    const cy = top + bodyH / 2;
    const rx = 3.55, ry = 1.8;
    slide.addShape('ellipse', {
      x: cx - rx, y: cy - ry, w: rx * 2, h: ry * 2,
      fill: { color: bg, transparency: 100 }, line: { color: accent, width: 2, dashType: 'dash', transparency: 40 },
    });
    slide.addShape('ellipse', {
      x: cx - 1.0, y: cy - 1.0, w: 2.0, h: 2.0,
      fill: { color: accent }, line: { color: bg, width: 3 },
    });
    slide.addText(d.label || d.title, {
      x: cx - 0.9, y: cy - 0.9, w: 1.8, h: 1.8,
      fontFace: hFont, fontSize: 13.5, bold: true, color: contrastInk(accent), align: 'center', valign: 'middle', rtlMode: rtl, fit: 'shrink', margin: 0,
    });
    it.forEach((item, k) => {
      const a = -Math.PI / 2 + (k * 2 * Math.PI) / cnt;
      const nx = cx + rx * Math.cos(a) - 1.15;
      const ny = cy + ry * Math.sin(a) - 0.44;
      addCard(ctx, nx, ny, 2.3, 0.88, { barColor: k % 2 ? accent2 : accent, barSide: 'top' });
      slide.addText(item.title, {
        x: nx + 0.14, y: ny + 0.12, w: 2.02, h: 0.64,
        fontFace: hFont, fontSize: 12.5, bold: true, color: text, align: 'center', valign: 'middle', rtlMode: rtl, fit: 'shrink', margin: 0,
      });
    });
    addFooter(ctx);
    return;
  }

  if (layout === 'hierarchy') {
    const it = d.items.slice(0, 5);
    const cnt = Math.max(1, it.length);
    const gap = 0.12;
    const bh = Math.min(0.84, (bodyH - gap * (cnt - 1)) / cnt);
    const sy0 = top + (bodyH - (cnt * bh + (cnt - 1) * gap)) / 2;
    it.forEach((item, k) => {
      const w = CW * (0.42 + (0.58 * (k + 1)) / cnt);
      const sx = (SLIDE_W - w) / 2;
      const sy = sy0 + k * (bh + gap);
      const fill = mixHex(accent, accent2, k / Math.max(1, cnt));
      slide.addShape('roundRect', { x: sx, y: sy, w, h: bh, fill: { color: fill }, line: NO_LINE, rectRadius: 0.12 });
      slide.addText([
        { text: item.title, options: { fontSize: Math.round(15.5 * bs), bold: true, color: contrastInk(fill), breakLine: !!item.text } },
        ...(item.text ? [{ text: item.text, options: { fontSize: Math.round(12 * bs), color: contrastInk(fill) } }] : []),
      ], {
        x: sx + 0.25, y: sy + 0.06, w: w - 0.5, h: bh - 0.12,
        fontFace: bFont, align: 'center', valign: 'middle', rtlMode: rtl, fit: 'shrink', margin: 0,
      });
    });
    addFooter(ctx);
    return;
  }

  // checklist (and default fallback)
  const it = d.items.slice(0, 6);
  const cols = it.length > 3 ? 2 : 1;
  const rows = Math.ceil(it.length / cols);
  const gapX = 0.3, gapY = 0.2;
  const cw = (CW - gapX * (cols - 1)) / cols;
  const ch = Math.min(1.15, (bodyH - gapY * Math.max(0, rows - 1)) / Math.max(1, rows));
  const startY = top + (bodyH - (rows * ch + (rows - 1) * gapY)) / 2;
  it.forEach((item, k) => {
    const col = k % cols, row = Math.floor(k / cols);
    const sx = xPos(rtl, MX + col * (cw + gapX), cw);
    const sy = startY + row * (ch + gapY);
    addCard(ctx, sx, sy, cw, ch);
    const ox = rtl ? sx + cw - 0.66 : sx + 0.22;
    slide.addShape('ellipse', { x: ox, y: sy + (ch - 0.44) / 2, w: 0.44, h: 0.44, fill: { color: accent }, line: NO_LINE });
    slide.addText('✓', { x: ox, y: sy + (ch - 0.44) / 2, w: 0.44, h: 0.44, fontFace: bFont, fontSize: 16, bold: true, color: contrastInk(accent), align: 'center', valign: 'middle', margin: 0 });
    const tx = rtl ? sx + 0.22 : sx + 0.8;
    slide.addText([
      { text: item.title, options: { fontSize: Math.round(15.5 * bs), bold: true, color: text, breakLine: !!item.text } },
      ...(item.text ? [{ text: item.text, options: { fontSize: Math.round(12.5 * bs), color: muted } }] : []),
    ], {
      x: tx, y: sy + 0.1, w: cw - 1.0, h: ch - 0.2,
      fontFace: bFont, align: ctx.align, valign: 'middle', rtlMode: rtl, fit: 'shrink', margin: 0,
    });
  });
  addFooter(ctx);
}

/**
 * Generates a fully editable native PowerPoint (.pptx) deck.
 * Bespoke custom HTML/SVG slides fall back to high-res rasterization in browser contexts.
 */
export async function editableDeck(
  title: string,
  slides: SlideState[],
  theme: DeckTheme,
  rtl: boolean,
  progress: (s: string) => void,
  opts?: { style?: DeckStyle; cover?: CoverInfo }
) {
  const { default: PptxGenJS } = await import('pptxgenjs');
  const ppt = new PptxGenJS();
  ppt.layout = 'LAYOUT_WIDE';
  ppt.title = title;
  ppt.company = '';
  ppt.author = opts?.cover?.presenter || '';
  const style: DeckStyle = { ...DEFAULT_STYLE, ...(opts?.style || {}) };
  const cover: CoverInfo = opts?.cover || { presenter: '', institution: '', date: '' };
  const done = slides.filter(s => s.status === 'done' && (s.data || s.html));
  const total = done.length;
  const bg = cleanHex(theme.bg, '0F172A');
  const surface = cleanHex(theme.surface, '1E293B');
  const text = cleanHex(theme.text, 'F8FAFC');
  const muted = cleanHex(theme.muted, '94A3B8');
  const accent = cleanHex(theme.accent, '0E7C86');
  const accent2 = cleanHex(theme.accent2, '3AAFA9');
  const border = mixHex(surface, text, 0.14);
  const hFont = rtl ? 'Cairo' : (theme.headingFont || 'Montserrat');
  const bFont = rtl ? 'Cairo' : (theme.bodyFont || 'Inter');

  for (let i = 0; i < done.length; i++) {
    const s = done[i];
    progress(`بجهّز شريحة أصلية قابلة للتعديل ${i + 1} من ${total}…`);
    const slide = ppt.addSlide();
    if (!s.custom && s.data) {
      const data = normalize(s.data);
      const ctx: BuildCtx = {
        ppt, slide, d: data, n: i + 1, total, theme, rtl, cover, style,
        bg, surface, text, muted, accent, accent2, border,
        hFont, bFont, align: rtl ? 'right' : 'left',
        ts: style.titleScale || 1, bs: style.bodyScale || 1,
      };
      await buildNativeSlide(ctx);
    } else if (typeof document !== 'undefined' && s.html) {
      // Custom SVG diagram slide: keep crisp visual fidelity
      const css = `${await fontCss(theme, true)}\n${baseCss(theme, rtl)}`;
      const clipped = await clippedSlideText(s.html, css, rtl).catch(() => []);
      if (clipped.length) throw new Error('راجع حجم النص في الشريحة ' + (i + 1));
      const png = await rasterize(s.html, css, W, H, 1.5, theme.bg, rtl ? 'rtl' : 'ltr', 'mia-root', 'image/png');
      slide.addImage({ data: png, x: 0, y: 0, w: SLIDE_W, h: SLIDE_H });
    } else {
      slide.background = { color: bg };
      slide.addText(s.plan.title || ' ', {
        x: MX, y: 2.5, w: CW, h: 1.5,
        fontFace: hFont, fontSize: 32, bold: true, color: text, align: 'center', rtlMode: rtl,
      });
    }
    const credit = s.visualReview === 'verified' && s.plan.art ? imageSource(s.plan.art.src) : s.data?.imageCredit || '';
    const notesText = [s.notes, credit].filter(Boolean).join('\n\n');
    if (notesText) slide.addNotes(notesText);
  }
  return (await ppt.write({ outputType: 'blob', compression: true })) as Blob;
}
