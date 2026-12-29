import JSZip from 'jszip';
import { slidePaths } from '../edit/office';
import { PDFDocument } from 'pdf-lib';

const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function parseXml(raw: string) {
  if (raw.length > 8_000_000 || /<!DOCTYPE/i.test(raw)) throw new Error('Invalid slide XML');
  const doc = new DOMParser().parseFromString(raw, 'application/xml');
  if (doc.querySelector('parsererror')) throw new Error('Malformed slide XML');
  return doc;
}

const firstTag = (el: Element | Document, name: string) => el.getElementsByTagNameNS('*', name)[0];
const directChildren = (el: Element, localName: string) =>
  Array.from(el.children).filter(child => child.localName === localName);

function hexFrom(el: Element | undefined, fallback: string): string {
  const srgb = el && firstTag(el, 'srgbClr')?.getAttribute('val');
  if (srgb && /^[0-9a-f]{6}$/i.test(srgb)) return '#' + srgb;
  return fallback;
}

function isDarkHex(hex: string): boolean {
  const h = hex.replace('#', '');
  if (!/^[0-9a-f]{6}$/i.test(h)) return false;
  const r = parseInt(h.slice(0, 2), 16);
  const g = parseInt(h.slice(2, 4), 16);
  const b = parseInt(h.slice(4, 6), 16);
  return (0.299 * r + 0.587 * g + 0.114 * b) < 130;
}

function roundRectPath(ctx: CanvasRenderingContext2D, x: number, y: number, w: number, h: number, r: number) {
  const rad = Math.min(r, w / 2, h / 2);
  ctx.beginPath();
  ctx.moveTo(x + rad, y);
  ctx.arcTo(x + w, y, x + w, y + h, rad);
  ctx.arcTo(x + w, y + h, x, y + h, rad);
  ctx.arcTo(x, y + h, x, y, rad);
  ctx.arcTo(x, y, x + w, y, rad);
  ctx.closePath();
}

function wrapLines(ctx: CanvasRenderingContext2D, text: string, maxWidth: number): string[] {
  const out: string[] = [];
  const words = text.split(/\s+/).filter(Boolean);
  if (!words.length) return [''];
  let line = '';
  for (const word of words) {
    const candidate = line ? `${line} ${word}` : word;
    if (line && ctx.measureText(candidate).width > maxWidth) {
      out.push(line);
      line = word;
    } else {
      line = candidate;
    }
  }
  if (line) out.push(line);
  return out;
}

async function drawImageRel(
  ctx: CanvasRenderingContext2D,
  zip: JSZip,
  rels: Document,
  embedId: string | null,
  x: number,
  y: number,
  w: number,
  h: number,
) {
  if (!embedId) return;
  const target = Array.from(rels.documentElement.children)
    .find(n => n.getAttribute('Id') === embedId)
    ?.getAttribute('Target');
  if (!target) return;
  const clean = target.startsWith('/') ? target.slice(1) : target.replace(/^(\.\.\/)+/, 'ppt/');
  if (!/\.(png|jpe?g|webp|gif)$/i.test(clean)) return;
  const entry = zip.file(clean);
  if (!entry) return;
  const blob = await entry.async('blob');
  if (blob.size > 16_000_000) return;
  const bitmap = await createImageBitmap(blob);
  try {
    ctx.drawImage(bitmap, x, y, w, h);
  } finally {
    bitmap.close();
  }
}

function drawTextBox(
  ctx: CanvasRenderingContext2D,
  node: Element,
  x: number,
  y: number,
  width: number,
  height: number,
  scale: number,
  defaultInk: string,
  padX = 8,
  padY = 6,
) {
  const txBody = firstTag(node, 'txBody');
  if (!txBody) return;
  const paragraphs = Array.from(txBody.getElementsByTagNameNS('*', 'p'));
  if (!paragraphs.length) return;
  const bodyPr = firstTag(txBody, 'bodyPr');
  const anchor = bodyPr?.getAttribute('anchor') || 't';
  const innerW = Math.max(20, width - padX * 2);
  const innerH = Math.max(16, height - padY * 2);

  type StyledPara = {
    text: string;
    sizePt: number;
    bold: boolean;
    color: string;
    rtl: boolean;
    align: 'left' | 'center' | 'right';
    bullet: boolean;
  };
  const parsed: StyledPara[] = paragraphs
    .map(p => {
      const pPr = firstTag(p, 'pPr');
      const rPr = firstTag(p, 'rPr') || firstTag(p, 'endParaRPr');
      const rawText = Array.from(p.getElementsByTagNameNS('*', 't'))
        .map(t => t.textContent || '')
        .join('')
        .trim();
      const bullet = !!(firstTag(p, 'buChar') || firstTag(p, 'buAutoNum')) && !firstTag(p, 'buNone');
      const rtl = pPr?.getAttribute('rtl') === '1' || /[\u0600-\u06FF]/.test(rawText);
      const algn = pPr?.getAttribute('algn');
      const align: StyledPara['align'] = algn === 'ctr' ? 'center' : algn === 'r' ? 'right' : algn === 'l' ? 'left' : rtl ? 'right' : 'left';
      const sz = Number(rPr?.getAttribute('sz'));
      const sizePt = Number.isFinite(sz) && sz > 0 ? sz / 100 : 18;
      const bold = rPr?.getAttribute('b') === '1';
      const fill = rPr && directChildren(rPr, 'solidFill')[0];
      const color = hexFrom(fill, defaultInk);
      return { text: bullet && rawText ? `• ${rawText}` : rawText, sizePt, bold, color, rtl, align, bullet };
    })
    .filter(p => p.text.length > 0);
  if (!parsed.length) return;

  // Convert pt to EMU (1pt = 12700 EMU) then to canvas pixels; auto-fit gently if overflowing.
  let shrink = 1;
  let totalH = 0;
  let laid: { para: StyledPara; lines: string[]; fontPx: number; lineH: number }[] = [];
  for (let attempt = 0; attempt < 12; attempt++) {
    laid = [];
    totalH = 0;
    for (const para of parsed) {
      const fontPx = Math.max(9, para.sizePt * 12700 * scale * shrink);
      const lineH = fontPx * 1.28;
      ctx.font = `${para.bold ? 'bold ' : ''}${fontPx.toFixed(1)}px Cairo, Arial, sans-serif`;
      const lines = wrapLines(ctx, para.text, innerW);
      laid.push({ para, lines, fontPx, lineH });
      totalH += lines.length * lineH + fontPx * 0.25;
    }
    if (totalH <= innerH * 1.04) break;
    shrink *= 0.88;
  }

  let cursorY = anchor === 'ctr' ? y + padY + Math.max(0, (innerH - totalH) / 2)
    : anchor === 'b' ? y + height - padY - totalH
    : y + padY;

  ctx.textBaseline = 'top';
  for (const item of laid) {
    ctx.font = `${item.para.bold ? 'bold ' : ''}${item.fontPx.toFixed(1)}px Cairo, Arial, sans-serif`;
    ctx.fillStyle = item.para.color;
    ctx.direction = item.para.rtl ? 'rtl' : 'ltr';
    ctx.textAlign = item.para.align;
    const drawX = item.para.align === 'center' ? x + width / 2
      : item.para.align === 'right' ? x + width - padX
      : x + padX;
    for (const line of item.lines) {
      if (cursorY > y + height + item.lineH) break;
      ctx.fillText(line, drawX, cursorY, innerW);
      cursorY += item.lineH;
    }
    cursorY += item.fontPx * 0.25;
  }
}

async function drawTable(
  ctx: CanvasRenderingContext2D,
  tbl: Element,
  x: number,
  y: number,
  width: number,
  height: number,
  scale: number,
) {
  const rows = directChildren(tbl, 'tr');
  if (!rows.length) return;
  const grid = firstTag(tbl, 'tblGrid');
  const colWidthsRaw = grid
    ? directChildren(grid, 'gridCol').map(c => Number(c.getAttribute('w')) || 1)
    : [];
  const colCount = Math.max(1, colWidthsRaw.length || directChildren(rows[0], 'tc').length);
  const colSum = (colWidthsRaw.length === colCount ? colWidthsRaw.reduce((a, b) => a + b, 0) : colCount) || colCount;
  const colWidths = Array.from({ length: colCount }, (_, i) =>
    ((colWidthsRaw[i] || 1) / colSum) * width);
  const rowHeightsRaw = rows.map(r => Number(r.getAttribute('h')) || 0);
  const rowSum = rowHeightsRaw.reduce((a, b) => a + b, 0);
  const rowHeights = rowSum > 0
    ? rowHeightsRaw.map(h => ((h || rowSum / rows.length) / rowSum) * height)
    : rows.map(() => height / rows.length);

  let ry = y;
  rows.forEach((row, ri) => {
    const rh = rowHeights[ri];
    let rx = x;
    directChildren(row, 'tc').slice(0, colCount).forEach((cell, ci) => {
      const cw = colWidths[ci];
      const tcPr = firstTag(cell, 'tcPr');
      const fill = tcPr && directChildren(tcPr, 'solidFill')[0];
      const bg = fill ? hexFrom(fill, ri === 0 ? '#0E7C86' : ri % 2 ? '#F8FAFC' : '#FFFFFF') : (ri === 0 ? '#0E7C86' : ri % 2 ? '#F8FAFC' : '#FFFFFF');
      ctx.fillStyle = bg;
      ctx.fillRect(rx, ry, cw, rh);
      ctx.strokeStyle = '#CBD5E1';
      ctx.lineWidth = Math.max(1, scale * 12700 * 0.75);
      ctx.strokeRect(rx, ry, cw, rh);
      const cellInk = isDarkHex(bg) ? '#FFFFFF' : '#1E293B';
      drawTextBox(ctx, cell, rx, ry, cw, rh, scale, cellInk, 10, 6);
      rx += cw;
    });
    ry += rh;
  });
}

async function renderNode(
  ctx: CanvasRenderingContext2D,
  node: Element,
  zip: JSZip,
  rels: Document,
  scale: number,
  slideDark: boolean,
  offsetX = 0,
  offsetY = 0,
) {
  const tag = node.localName;
  if (['nvGrpSpPr', 'grpSpPr', 'extLst'].includes(tag)) return;

  if (tag === 'grpSp') {
    const grpPr = firstTag(node, 'grpSpPr');
    const xf = grpPr && firstTag(grpPr, 'xfrm');
    const off = xf && firstTag(xf, 'off');
    const chOff = xf && firstTag(xf, 'chOff');
    const dx = offsetX + (Number(off?.getAttribute('x') || 0) - Number(chOff?.getAttribute('x') || 0)) * scale;
    const dy = offsetY + (Number(off?.getAttribute('y') || 0) - Number(chOff?.getAttribute('y') || 0)) * scale;
    for (const child of Array.from(node.children)) {
      await renderNode(ctx, child, zip, rels, scale, slideDark, dx, dy);
    }
    return;
  }

  const spPr = directChildren(node, 'spPr')[0];
  const xf = (tag === 'graphicFrame' ? firstTag(node, 'xfrm') : spPr && firstTag(spPr, 'xfrm'));
  if (!xf) return;
  const off = firstTag(xf, 'off');
  const ext = firstTag(xf, 'ext');
  if (!off || !ext) return;
  const x = offsetX + Number(off.getAttribute('x') || 0) * scale;
  const y = offsetY + Number(off.getAttribute('y') || 0) * scale;
  const w = Number(ext.getAttribute('cx') || 0) * scale;
  const h = Number(ext.getAttribute('cy') || 0) * scale;
  if (!(w > 0 && h > 0 && Number.isFinite(x + y + w + h))) return;

  if (tag === 'pic') {
    const blip = firstTag(node, 'blip');
    const id = blip?.getAttributeNS(REL_NS, 'embed') || null;
    try { await drawImageRel(ctx, zip, rels, id, x, y, w, h); } catch { /* skip unsupported image */ }
    return;
  }

  if (tag === 'graphicFrame') {
    const tbl = firstTag(node, 'tbl');
    if (tbl) await drawTable(ctx, tbl, x, y, w, h, scale);
    return;
  }

  if (tag !== 'sp') return;

  const fillEl = spPr && directChildren(spPr, 'solidFill')[0];
  const hasNoFill = spPr && !!directChildren(spPr, 'noFill').length;
  const fillColor = fillEl && !hasNoFill ? hexFrom(fillEl, '') : '';
  const lnEl = spPr && directChildren(spPr, 'ln')[0];
  const lnFill = lnEl && !directChildren(lnEl, 'noFill').length ? directChildren(lnEl, 'solidFill')[0] : undefined;
  const strokeColor = lnFill ? hexFrom(lnFill, '') : '';
  const geom = spPr && firstTag(spPr, 'prstGeom')?.getAttribute('prst');

  const trace = () => {
    if (geom === 'ellipse') {
      ctx.beginPath();
      ctx.ellipse(x + w / 2, y + h / 2, w / 2, h / 2, 0, 0, Math.PI * 2);
    } else if (geom === 'roundRect') {
      roundRectPath(ctx, x, y, w, h, Math.min(w, h) * 0.12);
    } else {
      ctx.beginPath();
      ctx.rect(x, y, w, h);
    }
  };
  if (fillColor) {
    trace();
    ctx.fillStyle = fillColor;
    ctx.fill();
  }
  if (strokeColor) {
    trace();
    ctx.strokeStyle = strokeColor;
    ctx.lineWidth = Math.max(1, (Number(lnEl?.getAttribute('w')) || 12700) * scale);
    ctx.stroke();
  }

  const textInk = fillColor ? (isDarkHex(fillColor) ? '#FFFFFF' : '#1E293B') : (slideDark ? '#FFFFFF' : '#1E293B');
  drawTextBox(ctx, node, x, y, w, h, scale, textInk);
}

async function renderSlideToCanvas(
  zip: JSZip,
  slidePath: string,
  slideW: number,
  slideH: number,
  maxDim: number,
): Promise<HTMLCanvasElement> {
  const scale = maxDim / Math.max(slideW, slideH);
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.round(slideW * scale));
  canvas.height = Math.max(1, Math.round(slideH * scale));
  const ctx = canvas.getContext('2d')!;
  const doc = parseXml(await zip.file(slidePath)!.async('string'));
  const relsPath = slidePath.replace('slides/', 'slides/_rels/') + '.rels';
  const relsRaw = await zip.file(relsPath)?.async('string');
  const rels = relsRaw ? parseXml(relsRaw) : new DOMParser().parseFromString('<Relationships/>', 'application/xml');

  const bg = firstTag(doc, 'bg');
  const bgFill = bg ? firstTag(bg, 'solidFill') : undefined;
  const bgHex = hexFrom(bgFill, '#FFFFFF');
  ctx.fillStyle = bgHex;
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  const bgBlip = bg ? firstTag(bg, 'blip') : undefined;
  if (bgBlip) {
    try { await drawImageRel(ctx, zip, rels, bgBlip.getAttributeNS(REL_NS, 'embed'), 0, 0, canvas.width, canvas.height); }
    catch { /* keep solid bg */ }
  }
  const dark = isDarkHex(bgHex);
  const tree = firstTag(doc, 'spTree');
  if (tree) {
    for (const child of Array.from(tree.children)) {
      try { await renderNode(ctx, child, zip, rels, scale, dark); }
      catch { /* skip decorative unsupported node so rest of slide still renders */ }
    }
  }
  return canvas;
}

/** Renders a single slide (0-based) of any PPTX file to an HTMLCanvasElement for live visual preview. */
export async function renderPptxSlideToCanvas(file: File, slideIndex: number, maxDim = 1400): Promise<HTMLCanvasElement> {
  await document.fonts?.load?.('700 18px Cairo', 'العربية English')?.catch?.(() => null);
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const paths = await slidePaths(zip);
  if (!paths.length || slideIndex < 0 || slideIndex >= paths.length) {
    throw new Error('الشريحة المطلوبة مش موجودة.');
  }
  const pres = parseXml(await zip.file('ppt/presentation.xml')!.async('string'));
  const dim = firstTag(pres, 'sldSz');
  const w = Number(dim?.getAttribute('cx')) || 12192000;
  const h = Number(dim?.getAttribute('cy')) || 6858000;
  return renderSlideToCanvas(zip, paths[slideIndex], w, h, maxDim);
}

/** Offline local PPTX -> PDF renderer supporting text, bullets, RTL/LTR, shapes, images, groups, and tables. */
export async function simpleDeck(file: File, signal: AbortSignal) {
  await document.fonts?.load?.('700 18px Cairo', 'العربية English')?.catch?.(() => null);
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const paths = await slidePaths(zip);
  if (!paths.length || paths.length > 300) return undefined;
  const pres = parseXml(await zip.file('ppt/presentation.xml')!.async('string'));
  const dim = firstTag(pres, 'sldSz');
  const w = Number(dim?.getAttribute('cx')) || 12192000;
  const h = Number(dim?.getAttribute('cy')) || 6858000;
  if (!(w > 0 && h > 0 && w / h >= 0.4 && w / h <= 3)) return undefined;

  const pdf = await PDFDocument.create();
  let total = 0;
  for (const path of paths) {
    signal.throwIfAborted();
    const canvas = await renderSlideToCanvas(zip, path, w, h, 1600);
    try {
      const jpg = await new Promise<Blob>((resolve, reject) =>
        canvas.toBlob(b => (b ? resolve(b) : reject(new Error('Image failed'))), 'image/jpeg', 0.92));
      if ((total += jpg.size) > 45_000_000) return undefined;
      const page = pdf.addPage([canvas.width / 2, canvas.height / 2]);
      page.drawImage(await pdf.embedJpg(await jpg.arrayBuffer()), { x: 0, y: 0, ...page.getSize() });
    } finally {
      canvas.width = canvas.height = 0;
    }
  }
  return new Blob([new Uint8Array(await pdf.save())], { type: 'application/pdf' });
}
