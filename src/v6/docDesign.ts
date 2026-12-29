/**
 * Premium PDF engine for research papers and lab reports.
 * Lays the document out on real A4 pages in the browser (measured with the actual
 * fonts), splits paragraphs across pages, keeps headings with their text, builds a
 * contents page with real page numbers, then rasterises each page at print quality.
 * Line spacing is tuned automatically so the page count matches what was requested.
 */
import { projectReferences, researchReview } from './researchReview';
import type { AcademicSection, Source } from '../../shared/model';
import { cited, ref } from '../../shared/model';
import { fontCss, findImage, rasterize } from './slides';
import { formatCoverNames, icon, type NameLayout } from './templates';
import type { V6Project } from './types';

export type DocTheme = 'white' | 'academic' | 'modern' | 'clinical' | 'elegant';
export type DocStyle = { theme: DocTheme; size: 'compact' | 'normal' | 'large' };
export const DEFAULT_DOC_STYLE: DocStyle = { theme: 'modern', size: 'normal' };

/** Formatting choices a student (or a professor's rules) can ask for in plain words. */
export type DocFormat = {
  numbering: 'padded' | 'decimal' | 'roman' | 'letters' | 'none';
  lineSpacing: 'auto' | '1.15' | '1.5' | '2';
  margins: 'narrow' | 'normal' | 'wide';
  pageNumber: 'end' | 'center' | 'start' | 'none';
  toc: boolean;
  abstract: boolean;
  referencesPage?: boolean;
  nameLayout?: NameLayout;
  header: string;
  /** Free design layer written by the AI from the student's words (sanitised CSS scoped to .mp). */
  css?: string;
};
export const DEFAULT_FORMAT: DocFormat = { numbering: 'padded', lineSpacing: 'auto', margins: 'normal', pageNumber: 'end', toc: true, abstract: true, header: '' };
const LH: Record<string, number> = { '1.15': 1.45, '1.5': 1.85, '2': 2.3 };
const MARGINS = { narrow: { top: 80, bottom: 76, side: 60 }, normal: { top: 96, bottom: 88, side: 80 }, wide: { top: 110, bottom: 100, side: 104 } };

const ROMAN = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X', 'XI', 'XII', 'XIII', 'XIV', 'XV'];
const AR_LETTERS = ['أ', 'ب', 'ج', 'د', 'هـ', 'و', 'ز', 'ح', 'ط', 'ي', 'ك', 'ل', 'م', 'ن', 'س'];
export function sectionLabel(n: number, f: DocFormat, rtl: boolean) {
  switch (f.numbering) {
    case 'none': return '';
    case 'decimal': return String(n);
    case 'roman': return ROMAN[n - 1] || String(n);
    case 'letters': return rtl ? AR_LETTERS[n - 1] || String(n) : String.fromCharCode(64 + n);
    default: return String(n).padStart(2, '0');
  }
}

/** Splits a paragraph into prose and bullet lists ("- " or "• " lines). */
export function parts(text: string): { list: boolean; lines: string[]; heading?: boolean }[] {
  const out: { list: boolean; lines: string[]; heading?: boolean }[] = [];
  for (const raw of text.split('\n')) {
    const line = raw.trim();
    if (!line) continue;
    if (/^#{2,4}\s+/.test(line)) {
      out.push({ list: false, heading: true, lines: [line.replace(/^#{2,4}\s+/, '')] });
      continue;
    }
    const isItem = /^([-•*]|\d+[.)])\s+/.test(line);
    const clean = isItem ? line.replace(/^([-•*]|\d+[.)])\s+/, '') : line;
    const last = out[out.length - 1];
    if (last && last.list === isItem && isItem) last.lines.push(clean);
    else if (last && !last.heading && !isItem && !last.list) last.lines.push(clean);
    else out.push({ list: isItem, lines: [clean] });
  }
  return out;
}

type T = { name: string; heading: string; body: string; ink: string; muted: string; accent: string; accent2: string; tint: string; cover: string; coverInk: string };
export const DOC_THEMES: Record<DocTheme, T> = {
  white: { name: 'أبيض نظيف', heading: 'Montserrat', body: 'Inter', ink: '#0F172A', muted: '#475569', accent: '#0E7C86', accent2: '#2563EB', tint: '#F8FAFC', cover: '#FFFFFF', coverInk: '#0F172A' },
  modern: { name: 'طبي عصري', heading: 'Montserrat', body: 'Inter', ink: '#13212F', muted: '#5B6B7C', accent: '#0E7C86', accent2: '#6D5DFC', tint: '#EEF7F7', cover: '#0B1B2B', coverInk: '#FFFFFF' },
  academic: { name: 'أكاديمي كلاسيكي', heading: 'Playfair Display', body: 'Lato', ink: '#1E1A17', muted: '#6B625A', accent: '#7A1F3D', accent2: '#B8902A', tint: '#FAF4EC', cover: '#24130F', coverInk: '#FFF8EE' },
  clinical: { name: 'هادي ونظيف', heading: 'Poppins', body: 'Open Sans', ink: '#0B1F3A', muted: '#5A6B85', accent: '#1D5FD0', accent2: '#0EA5A4', tint: '#EFF4FF', cover: '#F3F7FF', coverInk: '#0B1F3A' },
  elegant: { name: 'فخم', heading: 'Playfair Display', body: 'Inter', ink: '#151A16', muted: '#626B64', accent: '#1F6B47', accent2: '#B8902A', tint: '#F1F7F3', cover: '#102117', coverInk: '#FFFFFF' },
};

const PW = 794, PH = 1123;
let M = { top: 96, bottom: 88, side: 80 };
let CW = PW - 2 * M.side, CH = PH - M.top - M.bottom;
function setMargins(f: DocFormat) { M = MARGINS[f.margins] || MARGINS.normal; CW = PW - 2 * M.side; CH = PH - M.top - M.bottom; }
const SIZE = { compact: 13.6, normal: 14.6, large: 15.8 };

const esc = (s: unknown) => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]!));

type Section = AcademicSection & { keyPoint?: string };
type Params = { fs: number; lh: number; ps: number };

function themeOf(p: V6Project, st: DocStyle): T {
  const t = DOC_THEMES[st.theme];
  return p.ro?.language === 'Arabic' ? { ...t, heading: 'Cairo', body: 'Cairo' } : t;
}

function css(t: T, k: Params, rtl: boolean) {
  return `
.mp{width:${PW}px;height:${PH}px;position:relative;overflow:hidden;background:#fff;color:${t.ink};font-family:'${t.body}',${rtl ? "'Cairo'," : ''}system-ui,sans-serif;--a:${t.accent};--a2:${t.accent2};--tint:${t.tint};--muted:${t.muted};--h:'${t.heading}',${rtl ? "'Cairo'," : ''}Georgia,serif}
.mp *{box-sizing:border-box}
.mp .content{position:absolute;top:${M.top}px;left:${M.side}px;width:${CW}px;height:${CH}px;overflow:hidden}
.mp .hdr{position:absolute;top:40px;left:${M.side}px;right:${M.side}px;display:flex;justify-content:space-between;gap:24px;font-size:10.5px;font-weight:700;letter-spacing:.4px;color:var(--muted);padding-bottom:10px;border-bottom:1px solid #0000001a}
.mp .hdr span:first-child{max-width:470px;min-width:0;overflow-wrap:anywhere}
.mp .subhead{font-size:16px;color:var(--a);margin:12px 0 6px}
.mp .ftr{position:absolute;bottom:36px;left:${M.side}px;right:${M.side}px;display:flex;justify-content:space-between;align-items:center;font-size:10.5px;color:var(--muted);font-weight:600}
.mp .ftr .brand{display:flex;gap:7px;align-items:center}
.mp .ftr .brand b{background:var(--a);color:#fff;border-radius:5px;padding:1px 6px;font-family:var(--h);font-size:9.5px}
.mp .ftr .pg{font-weight:800;color:var(--a);font-size:12px}
.mp p{font-size:${k.fs}px;line-height:${k.lh};margin:0 0 ${k.ps}px;text-align:justify;${rtl ? '' : 'hyphens:auto;'}}
.mp p.split{text-align-last:justify}
.mp .sh{display:flex;align-items:baseline;gap:14px;margin:${Math.round(k.ps * 1.6)}px 0 ${Math.round(k.ps * 0.9)}px}
.mp .sh .n{font-family:var(--h);font-weight:800;font-size:30px;line-height:1;color:var(--a);min-width:34px}
.mp .sh h2{font-family:var(--h);font-weight:700;font-size:${Math.round(k.fs * 1.5)}px;line-height:1.25;margin:0;color:${t.ink}}
.mp .sh-wrap:first-child .sh{margin-top:0}
.mp .bar{height:3px;width:56px;border-radius:2px;background:linear-gradient(90deg,var(--a),var(--a2));margin:-4px 0 ${Math.round(k.ps * 1.1)}px ${rtl ? 'auto' : '48px'};${rtl ? 'margin-right:48px;' : ''}}
.mp .abs{background:var(--tint);border-radius:14px;padding:20px 24px;margin:0 0 ${k.ps * 2}px}
.mp .abs .lbl{font-family:var(--h);font-weight:800;font-size:13px;letter-spacing:2px;text-transform:uppercase;color:var(--a);margin-bottom:8px}
.mp .abs p{font-size:${(k.fs * 0.95).toFixed(1)}px;margin-bottom:8px}
.mp .kp{display:flex;gap:14px;align-items:flex-start;background:var(--tint);border-${rtl ? 'right' : 'left'}:4px solid var(--a);border-radius:12px;padding:14px 18px;margin:4px 0 ${Math.round(k.ps * 1.4)}px}
.mp .kp .lbl{font-family:var(--h);font-weight:800;font-size:11px;letter-spacing:1.6px;text-transform:uppercase;color:var(--a);margin-bottom:3px}
.mp .kp div div{font-size:${(k.fs * 0.97).toFixed(1)}px;line-height:1.5;font-weight:600}
.mp figure{margin:6px 0 ${Math.round(k.ps * 1.4)}px}
.mp figcaption{font-size:12px;color:var(--muted);margin-top:6px;font-weight:600}
.mp figcaption b{color:var(--a)}
.mp table{width:100%;border-collapse:separate;border-spacing:0;border-radius:10px;overflow:hidden;font-size:${(k.fs * 0.86).toFixed(1)}px;line-height:1.4;border:1px solid #00000014}
.mp th{background:var(--a);color:#fff;text-align:start;padding:9px 11px;font-weight:700;font-family:var(--h)}
.mp td{padding:8px 11px;border-top:1px solid #00000012;vertical-align:top}
.mp tr:nth-child(even) td{background:var(--tint)}
.mp .rh{font-family:var(--h);font-weight:700;font-size:${Math.round(k.fs * 1.5)}px;margin:0 0 16px;padding-bottom:10px;border-bottom:3px solid var(--a)}
.mp .ref{font-size:${(k.fs * 0.84).toFixed(1)}px;line-height:1.5;margin:0 0 8px;padding-${rtl ? 'right' : 'left'}:28px;text-indent:-28px;text-align:start;word-break:break-word}
.mp .ref b{color:var(--a);display:inline-block;min-width:28px;text-indent:0}
.mp ul.bl{margin:0 0 ${k.ps}px;padding-${rtl ? 'right' : 'left'}:22px;font-size:${k.fs}px;line-height:${k.lh}}
.mp ul.bl li{margin-bottom:4px}
.mp ul.bl li::marker{color:var(--a)}
.mp .ftr.c{justify-content:center;gap:28px}.mp .ftr.s{flex-direction:row-reverse}
`;
}

/* ───────── diagrams ───────── */

function diagram(d: NonNullable<AcademicSection['diagram']>, t: T) {
  const n = Math.max(1, d.nodes.length);
  const label = (s: string, max = 26) => esc(s.length > max ? s.slice(0, max - 1) + '…' : s);
  const wrap = (s: string, maxChars = 18, maxLines = 2): string[] => {
    const words = String(s || '').trim().split(/\s+/).filter(Boolean);
    const lines: string[] = [];
    let cur = '';
    for (const w of words) {
      if ((cur + ' ' + w).trim().length <= maxChars || !cur) cur = (cur + ' ' + w).trim();
      else { lines.push(cur); cur = w; if (lines.length === maxLines - 1) break; }
    }
    if (cur) lines.push(cur);
    if (lines.length > maxLines) lines.length = maxLines;
    const joined = words.join(' ');
    if (lines.join(' ').length < joined.length) {
      const last = lines[lines.length - 1];
      lines[lines.length - 1] = last.length > maxChars - 1 ? last.slice(0, maxChars - 2) + '…' : last + '…';
    }
    return lines;
  };
  const renderLines = (lines: string[], x: number, y: number, lh: number, attrs: string) =>
    lines.map((ln, idx) => `<text x="${x}" y="${y + idx * lh}" ${attrs}>${esc(ln)}</text>`).join('');

  if (d.kind === 'timeline') {
    const H = 198, pad = 56, trackY = 98, span = Math.max(100, CW - pad * 2);
    const step = n > 1 ? span / (n - 1) : 0;
    const nodes = d.nodes.map((x, i) => {
      const px = n > 1 ? pad + i * step : CW / 2;
      const above = i % 2 === 0;
      const stemY1 = above ? trackY - 16 : trackY + 16;
      const stemY2 = above ? trackY - 34 : trackY + 34;
      const lines = wrap(x, Math.max(14, Math.floor(CW / Math.max(2, n) / 6.5)), 2);
      const textY = above ? trackY - 56 - (lines.length - 1) * 14 : trackY + 52;
      const color = i % 2 ? t.accent2 : t.accent;
      return `<line x1="${px}" y1="${stemY1}" x2="${px}" y2="${stemY2}" stroke="${color}" stroke-width="2" opacity=".7"/>
<circle cx="${px}" cy="${trackY}" r="16" fill="#fff" stroke="${color}" stroke-width="3"/>
<text x="${px}" y="${trackY + 5}" text-anchor="middle" font-size="12" font-weight="800" fill="${color}">${i + 1}</text>
${renderLines(lines, px, textY, 15, `text-anchor="middle" font-size="11.5" font-weight="700" fill="${t.ink}"`)}`;
    }).join('');
    return `<svg width="${CW}" height="${H}" viewBox="0 0 ${CW} ${H}">
<defs><linearGradient id="tlGrad" x1="0" y1="0" x2="1" y2="0"><stop offset="0%" stop-color="${t.accent}"/><stop offset="100%" stop-color="${t.accent2}"/></linearGradient></defs>
<line x1="${pad}" y1="${trackY}" x2="${CW - pad}" y2="${trackY}" stroke="url(#tlGrad)" stroke-width="4" stroke-linecap="round"/>
${nodes}</svg>`;
  }

  if (d.kind === 'comparison') {
    const gap = 22, pw = (CW - gap) / 2;
    const splitItems = d.nodes.map(x => String(x || '').trim());
    const hasPrefix = splitItems.some(x => /^[^:]{2,26}:\s+.+/.test(x));
    let leftTitle = 'Key Aspect A', rightTitle = 'Key Aspect B';
    let left: string[] = [], right: string[] = [];
    if (hasPrefix) {
      const groups = new Map<string, string[]>();
      for (const item of splitItems) {
        const m = /^([^:]{2,26}):\s+(.+)$/.exec(item);
        const key = m ? m[1].trim() : 'General';
        const val = m ? m[2].trim() : item;
        if (!groups.has(key)) groups.set(key, []);
        groups.get(key)!.push(val);
      }
      const entries = [...groups.entries()];
      if (entries.length >= 2) {
        leftTitle = entries[0][0]; left = entries[0][1];
        rightTitle = entries[1][0]; right = entries.slice(1).flatMap(([k, vs], idx) => idx === 0 ? vs : vs.map(v => `${k}: ${v}`));
      }
    }
    if (!left.length || !right.length) {
      const half = Math.ceil(splitItems.length / 2);
      left = splitItems.slice(0, half);
      right = splitItems.slice(half);
    }
    const maxRows = Math.max(left.length, right.length, 1);
    const H = 64 + maxRows * 40 + 18;
    const col = (x: number, title: string, items: string[], color: string, bg: string) =>
      `<rect x="${x}" y="6" width="${pw}" height="${H - 12}" rx="12" fill="${bg}" stroke="#e2e8f0" stroke-width="1.2"/>
<rect x="${x}" y="6" width="${pw}" height="8" rx="4" fill="${color}"/>
<text x="${x + 18}" y="38" font-size="13.5" font-weight="800" fill="${color}">${label(title, 28)}</text>
<line x1="${x + 18}" y1="48" x2="${x + pw - 18}" y2="48" stroke="${color}" stroke-opacity=".2" stroke-width="1"/>
${items.map((it, idx) => {
  const yy = 72 + idx * 40;
  const lines = wrap(it, Math.floor((pw - 46) / 6.2), 2);
  return `<circle cx="${x + 22}" cy="${yy - 4}" r="3.5" fill="${color}"/>${renderLines(lines, x + 34, yy, 14, `font-size="11.5" font-weight="600" fill="${t.ink}"`)}`;
}).join('')}`;
    return `<svg width="${CW}" height="${H}" viewBox="0 0 ${CW} ${H}">${col(0, leftTitle, left, t.accent, t.tint)}${col(pw + gap, rightTitle, right, t.accent2, '#f8fafc')}</svg>`;
  }

  if (d.kind === 'cards') {
    const cols = n <= 2 ? 2 : n === 4 ? 2 : 3;
    const rows = Math.ceil(n / cols);
    const gap = 16, cw = (CW - gap * (cols - 1)) / cols, ch = 80;
    const H = rows * ch + (rows - 1) * 14 + 8;
    const cards = d.nodes.map((x, i) => {
      const r = Math.floor(i / cols), c = i % cols;
      const xx = c * (cw + gap), yy = r * (ch + 14) + 4;
      const color = i % 2 ? t.accent2 : t.accent;
      const lines = wrap(x, Math.floor((cw - 32) / 6.4), 2);
      return `<rect x="${xx}" y="${yy}" width="${cw}" height="${ch}" rx="11" fill="#fff" stroke="#e2e8f0" stroke-width="1.2"/>
<rect x="${xx}" y="${yy + 12}" width="4" height="${ch - 24}" rx="2" fill="${color}"/>
<rect x="${xx + 14}" y="${yy + 12}" width="26" height="18" rx="6" fill="${t.tint}"/>
<text x="${xx + 27}" y="${yy + 25}" text-anchor="middle" font-size="10.5" font-weight="800" fill="${color}">${String(i + 1).padStart(2, '0')}</text>
${renderLines(lines, xx + 14, yy + 48, 15, `font-size="11.8" font-weight="700" fill="${t.ink}"`)}`;
    }).join('');
    return `<svg width="${CW}" height="${H}" viewBox="0 0 ${CW} ${H}">${cards}</svg>`;
  }

  if (d.kind === 'cycle') {
    const W = CW, H = 290, cx = W / 2, cy = 145, rx = Math.min(225, CW * 0.36), ry = 104;
    const nodes = d.nodes.map((x, i) => {
      const a = -Math.PI / 2 + (i * 2 * Math.PI) / n;
      const px = cx + rx * Math.cos(a), py = cy + ry * Math.sin(a);
      const color = i % 2 ? t.accent2 : t.accent;
      const lines = wrap(x, 18, 2);
      return `<g>
<rect x="${px - 80}" y="${py - 24}" width="160" height="48" rx="24" fill="#fff" stroke="#e2e8f0" stroke-width="1.5"/>
<rect x="${px - 22}" y="${py - 24}" width="44" height="4" rx="2" fill="${color}"/>
${renderLines(lines, px, py + (lines.length === 1 ? 4 : -3), 13, `text-anchor="middle" font-size="11.5" font-weight="700" fill="${t.ink}"`)}</g>`;
    }).join('');
    return `<svg width="${W}" height="${H}" viewBox="0 0 ${W} ${H}"><ellipse cx="${cx}" cy="${cy}" rx="${rx}" ry="${ry}" fill="none" stroke="${t.accent}" stroke-width="2.2" stroke-dasharray="7 6" opacity=".55"/><circle cx="${cx}" cy="${cy}" r="42" fill="${t.tint}" stroke="${t.accent}" stroke-opacity=".2" stroke-width="2"/>${icon('refresh-cw', 30, t.accent).replace('<svg ', `<svg x="${cx - 15}" y="${cy - 15}" `)}${nodes}</svg>`;
  }

  if (d.kind === 'hierarchy') {
    const H = 48 * n + 10 * (n - 1);
    return `<svg width="${CW}" height="${H}" viewBox="0 0 ${CW} ${H}">${d.nodes.map((x, i) => {
      const w = CW * (0.46 + (0.54 * (i + 1)) / n), xx = (CW - w) / 2, y = i * 58;
      const color = i % 2 ? t.accent2 : t.accent;
      return `<rect x="${xx}" y="${y}" width="${w}" height="46" rx="23" fill="${color}" opacity="${(1 - i * 0.08).toFixed(2)}"/>
<circle cx="${xx + 24}" cy="${y + 23}" r="14" fill="#ffffff30"/>
<text x="${xx + 24}" y="${y + 27}" text-anchor="middle" font-size="10.5" font-weight="800" fill="#fff">L${i + 1}</text>
<text x="${CW / 2 + 8}" y="${y + 28}" text-anchor="middle" font-size="13" font-weight="700" fill="#fff">${label(x, 42)}</text>`;
    }).join('')}</svg>`;
  }

  // flow: modern numbered step pills with sleek chevrons
  const per = n > 4 ? Math.ceil(n / 2) : n;
  const rows = Math.ceil(n / per);
  const gap = 28, bw = (CW - gap * (per - 1)) / per, bh = 74, H = rows * bh + (rows - 1) * 28 + 10;
  let out = '';
  d.nodes.forEach((x, i) => {
    const r = Math.floor(i / per), c = i % per;
    const xx = c * (bw + gap), y = r * (bh + 28) + 6;
    const color = i % 2 ? t.accent2 : t.accent;
    const lines = wrap(x, Math.max(12, Math.floor(bw / 7.2)), 2);
    out += `<rect x="${xx}" y="${y}" width="${bw}" height="${bh}" rx="16" fill="${t.tint}" stroke="${color}" stroke-opacity=".28" stroke-width="1.4"/>
<circle cx="${xx + bw / 2}" cy="${y + 18}" r="12" fill="${color}"/>
<text x="${xx + bw / 2}" y="${y + 22}" text-anchor="middle" font-size="11" font-weight="800" fill="#fff">${i + 1}</text>
${renderLines(lines, xx + bw / 2, y + 46, 14, `text-anchor="middle" font-size="11.5" font-weight="700" fill="${t.ink}"`)}`;
    if (c < per - 1 && i < n - 1) {
      const mx = xx + bw + gap / 2, my = y + bh / 2;
      out += `<path d="M${mx - 5} ${my - 6} L${mx + 3} ${my} L${mx - 5} ${my + 6}" fill="none" stroke="${t.accent}" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/>`;
    }
  });
  return `<svg width="${CW}" height="${H}" viewBox="0 0 ${CW} ${H}">${out}</svg>`;
}

/* ───────── blocks ───────── */

type Block =
  | { kind: 'sec'; html: string; sec: number; newPage?: boolean }
  | { kind: 'p'; text: string }
  | { kind: 'html'; html: string; keep?: boolean }
  | { kind: 'ref'; html: string };

function blocks(p: V6Project, used: Source[], t: T, rtl: boolean, f: DocFormat): { list: Block[]; tocNames: string[] } {
  const style = p.ro?.citationStyle || 'APA';
  const sections = (p.sections || []).filter(Boolean) as Section[];
  const list: Block[] = [];
  const tocNames: string[] = [];
  let num = 0;
  sections.forEach((s, si) => {
    const isAbstract = si === 0 && /^(abstract|summary|الملخص|ملخص)/i.test(s.heading.trim());
    if (isAbstract && !f.abstract && !p.ro?.requiredHeadings?.includes(s.heading)) return;
    if (isAbstract) {
      list.push({ kind: 'html', html: `<div class="abs"><div class="lbl">${esc(s.heading)}</div>${s.paragraphs.map(x => `<p>${esc(cited(x.text, x.sourceIds, used, style))}</p>`).join('')}</div>` });
      return;
    }
    num++;
    tocNames.push(s.heading);
    list.push({ kind: 'sec', sec: tocNames.length - 1, html: `<div class="sh-wrap"><div class="sh">${sectionLabel(num, f, rtl) ? `<span class="n">${sectionLabel(num, f, rtl)}</span>` : ''}<h2>${esc(s.heading)}</h2></div><div class="bar"></div></div>` });
    s.paragraphs.forEach(x => {
      const ps = parts(x.text);
      const tail = cited('', x.sourceIds, used, style).trim();
      ps.forEach((part, k) => {
        const last = k === ps.length - 1;
        if (part.heading) list.push({ kind: 'html', html: `<h3 class="subhead">${esc(part.lines[0])}</h3>` });
        else if (part.list) list.push({ kind: 'html', html: `<ul class="bl">${part.lines.map((l, j) => `<li>${esc(l)}${last && j === part.lines.length - 1 && tail ? ' ' + esc(tail) : ''}</li>`).join('')}</ul>` });
        else list.push({ kind: 'p', text: part.lines.join(' ') + (last && tail ? ' ' + tail : '') });
      });
    });
    s.tables.forEach((tb, k) => list.push({ kind: 'html', html: `<figure><table><thead><tr>${tb.headers.map(h => `<th>${esc(h)}</th>`).join('')}</tr></thead><tbody>${tb.rows.map(r => `<tr>${r.map(c => `<td>${esc(c)}</td>`).join('')}</tr>`).join('')}</tbody></table><figcaption><b>${rtl ? 'جدول' : 'Table'} ${num}.${k + 1}</b> ${esc(cited(tb.title, tb.sourceIds, used, style))}</figcaption></figure>` }));
    if (s.diagram) list.push({ kind: 'html', html: `<figure>${diagram(s.diagram, t)}<figcaption><b>${rtl ? 'شكل' : 'Figure'} ${num}</b> ${esc(s.diagram.title)}</figcaption></figure>` });
    const fig = (s as any).figure as { data: string; caption: string; credit: string; width: number; height: number } | undefined;
    if (fig?.data && /^data:image\/(jpeg|png|webp);base64,/.test(fig.data)) {
      const h = Math.min(360, Math.round(CW * (fig.height / Math.max(1, fig.width))));
      list.push({ kind: 'html', html: `<figure style="text-align:center"><img src="${fig.data}" alt="" style="max-width:100%;height:${h}px;object-fit:contain;border-radius:10px;border:1px solid #00000012"><figcaption><b>${rtl ? 'صورة' : 'Figure'} ${num}.${s.diagram ? 2 : 1}</b> ${esc(fig.caption || '')}${fig.credit ? `<br><span style="font-weight:400;font-size:10.5px">${esc(fig.credit)}</span>` : ''}</figcaption></figure>` });
    }
    if (s.keyPoint?.trim()) list.push({ kind: 'html', html: `<div class="kp">${icon('lightbulb', 22, t.accent)}<div><div class="lbl">${rtl ? 'النقطة الأهم' : 'Key point'}</div><div>${esc(s.keyPoint)}</div></div></div>` });
  });
  const review = researchReview(p, used.length);
  if (review.length) list.push({ kind: 'html', html: `<div class="abs">${review.map(message => `<p>${esc(message)}</p>`).join('')}</div>` });
  if (used.length) {
    tocNames.push(rtl ? 'المراجع' : 'References');
    list.push({ kind: 'sec', sec: tocNames.length - 1, newPage: f.referencesPage, html: `<h2 class="rh">${rtl ? 'المراجع' : 'References'}</h2>` });
    const refs = used.map(s => ref(s, style));
    const ordered = style === 'Vancouver' ? refs.map((r, i) => ({ r, i })) : refs.map(r => ({ r, i: -1 })).sort((a, b) => a.r.localeCompare(b.r));
    ordered.forEach(({ r, i }) => list.push({ kind: 'ref', html: `<p class="ref">${i >= 0 ? `<b>${i + 1}.</b>` : ''}${esc(r)}</p>` }));
  }
  return { list, tocNames };
}

/* ───────── pagination ───────── */

function paginate(list: Block[], host: HTMLElement): { pages: string[]; secPage: number[] } {
  const flow = host.querySelector('.content') as HTMLElement;
  const pages: string[] = [];
  const secPage: number[] = [];
  const fits = () => flow.scrollHeight <= CH + 0.5;
  const newPage = () => { if (flow.innerHTML.trim()) pages.push(flow.innerHTML); flow.innerHTML = ''; };
  const add = (html: string) => { const t = document.createElement('template'); t.innerHTML = html; const el = t.content.firstElementChild as HTMLElement; flow.appendChild(el); return el; };

  for (let bi = 0; bi < list.length; bi++) {
    const b = list[bi];
    if (b.kind === 'sec') {
      if (b.newPage) newPage();
      // Keep a heading with at least ~4 lines of its text.
      const el = add(b.html);
      const probe = add(`<p>${'xxxxx '.repeat(Math.round(CW / 9))}</p>`); // ≈ 3 lines
      const ok = flow.scrollHeight <= CH + 0.5 || (flow.children.length <= 2);
      probe.remove();
      if (!ok || !fits()) { el.remove(); newPage(); add(b.html); }
      secPage[b.sec] = pages.length;
      continue;
    }
    if (b.kind === 'p') {
      let words = esc(b.text).split(/\s+/).filter(Boolean);
      while (words.length) {
        const el = add(`<p>${words.join(' ')}</p>`);
        if (fits()) { words = []; break; }
        // Binary search the largest prefix that fits on this page.
        let lo = 0, hi = words.length;
        while (lo < hi) { const mid = Math.ceil((lo + hi) / 2); el.innerHTML = words.slice(0, mid).join(' '); if (fits()) lo = mid; else hi = mid - 1; }
        if (lo < 6) { el.remove(); newPage(); continue; } // avoid orphan fragments
        el.innerHTML = words.slice(0, lo).join(' ');
        el.classList.add('split');
        words = words.slice(lo);
        if (words.length < 6) { el.innerHTML = words.length ? el.innerHTML : el.innerHTML; }
        newPage();
      }
      continue;
    }
    const el = add(b.html);
    if (!fits()) { el.remove(); newPage(); add(b.html); }
  }
  newPage();
  return { pages, secPage };
}

/* ───────── page chrome ───────── */

function chrome(inner: string, title: string, label: string, n: number, total: number, t: T, f: DocFormat, footerText: string) {
  const pg = f.pageNumber === 'none' ? '' : `<span class="pg" dir="ltr">${n} / ${total}</span>`;
  return `<div class="hdr"><span>${esc(f.header || title)}</span><span>${esc(label)}</span></div><div class="content" style="top:${M.top}px;left:${M.side}px;width:${CW}px;height:${CH}px">${inner}</div><div class="ftr ${f.pageNumber === 'center' ? 'c' : f.pageNumber === 'start' ? 's' : ''}"><span class="brand">${esc(footerText)}</span>${pg}</div>`;
}

function coverPage(p: V6Project, t: T, rtl: boolean, image: string | null) {
  const c = p.cover;
  const kind = rtl ? (p.ro?.assignment ? 'تكليف دراسي' : 'بحث أكاديمي') : (p.ro?.assignment ? 'Assignment' : 'Academic Research Paper');
  const L = rtl ? { student: 'إعداد', university: 'الجامعة', faculty: 'الكلية', course: 'المادة', professor: 'إشراف', date: 'التاريخ' } : { student: 'Prepared by', university: 'University', faculty: 'Faculty', course: 'Course', professor: 'Supervised by', date: 'Date' };
  const parsed = formatCoverNames(c.student, p.docFormat?.nameLayout || 'auto');
  const studentCell = c.student?.trim()
    ? parsed.names.length > 1 && parsed.mode !== 'inline'
      ? `<div class="full"><small>${L.student}</small><ol class="snames ${parsed.mode === 'columns' ? 'cols2' : 'list'}">${parsed.names.map((nm, i) => `<li><b>${i + 1}</b><span>${esc(nm)}</span></li>`).join('')}</ol></div>`
      : `<div><small>${L.student}</small><b>${esc(parsed.names.length > 1 ? parsed.names.join(' · ') : c.student)}</b></div>`
    : '';
  const info = [
    ...(studentCell ? [studentCell] : []),
    ...(['university', 'faculty', 'course', 'professor'] as const).filter(k => c[k]?.trim()).map(k => `<div><small>${L[k]}</small><b>${esc(c[k])}</b></div>`),
  ];
  info.push(`<div><small>${L.date}</small><b>${esc(c.date || new Date().toLocaleDateString(rtl ? 'ar-EG' : 'en-GB', { day: 'numeric', month: 'long', year: 'numeric' }))}</b></div>`);
  const dark = !['#FFFFFF', '#F3F7FF'].includes(t.cover.toUpperCase());
  const cs = p.coverStyle || { nameScale: 1, titleScale: 1 };
  const titleSize = Math.round(Math.max(30, Math.min(44, Math.round(44 * Math.sqrt(60 / Math.max(60, p.title.length))))) * cs.titleScale);
  return `<style>
.cv{position:absolute;inset:0;background:${t.cover};color:${t.coverInk}${!dark ? ';border-top:10px solid ' + t.accent : ''}}
.cv .top{position:absolute;top:0;left:0;right:0;height:490px;overflow:hidden}
.cv .top img{width:${PW}px;height:490px;object-fit:cover;display:block}
.cv .top .shade{position:absolute;inset:0;background:linear-gradient(180deg,${t.cover}00 30%,${t.cover} 100%)}
.cv .pattern{position:absolute;inset:0}
.cv .brand{position:absolute;top:40px;${rtl ? 'right' : 'left'}:${M.side}px;max-height:86px;max-width:240px;object-fit:contain;z-index:2;background:#fff;border-radius:10px;padding:6px}
.cv .brand b{background:${t.accent};color:#fff;border-radius:7px;padding:3px 9px;font-family:var(--h)}
.cv .main{position:absolute;left:${M.side}px;right:${M.side}px;top:430px}
.cv .kind{display:flex;align-items:center;gap:12px;font-weight:800;font-size:13px;letter-spacing:3px;text-transform:uppercase;color:${dark ? t.accent2 : t.accent}}
.cv .kind:before{content:'';width:40px;height:3px;background:currentColor;border-radius:2px}
.cv h1{font-family:var(--h);font-weight:800;font-size:${titleSize}px;line-height:1.15;margin:16px 0 0;letter-spacing:-.5px}
.cv .grid{position:absolute;left:${M.side}px;right:${M.side}px;bottom:68px;display:grid;grid-template-columns:1fr 1fr;gap:16px 36px;padding-top:24px;border-top:1px solid ${dark ? '#ffffff2e' : '#0000001f'}}
.cv .grid .full{grid-column:1 / -1}
.cv .grid small{display:block;font-size:${Math.round(11 * Math.min(1.4, cs.nameScale))}px;letter-spacing:1.4px;text-transform:uppercase;opacity:.7;margin-bottom:6px;font-weight:700}
.cv .grid b{font-size:${Math.round(15 * cs.nameScale)}px;font-weight:700;line-height:1.3}
.cv .snames{list-style:none;margin:0;padding:0;display:grid;gap:6px 24px}
.cv .snames.cols2{grid-template-columns:1fr 1fr}
.cv .snames.list{grid-template-columns:1fr}
.cv .snames li{display:flex;align-items:center;gap:9px;font-size:${Math.round(14.5 * cs.nameScale)}px;font-weight:700;line-height:1.25}
.cv .snames li b{width:22px;height:22px;border-radius:50%;display:grid;place-items:center;font-size:11px;font-weight:800;color:${dark ? t.cover : '#fff'};background:${dark ? t.accent2 : t.accent};flex:none}
</style><div class="cv"><div class="top">${image ? `<img src="${image}" alt=""><div class="shade"></div>` : `<svg class="pattern" width="${PW}" height="490" viewBox="0 0 ${PW} 490"><circle cx="${rtl ? 120 : 660}" cy="150" r="250" fill="${t.accent}" opacity="${dark ? '.22' : '.10'}"/><circle cx="${rtl ? 220 : 560}" cy="240" r="155" fill="none" stroke="${t.accent2}" stroke-width="2" opacity="${dark ? '.6' : '.35'}"/><circle cx="${rtl ? 220 : 560}" cy="240" r="205" fill="none" stroke="${t.coverInk}" stroke-width="1" stroke-dasharray="4 10" opacity="${dark ? '.35' : '.18'}"/>${icon('book-open', 112, t.coverInk).replace('<svg ', `<svg x="${rtl ? 164 : 504}" y="184" opacity="${dark ? '.85' : '.25'}" `)}</svg><div class="shade"></div>`}</div>
${p.logo && /^data:image\/(jpeg|png|webp);base64,/.test(p.logo) ? `<img class="brand" src="${p.logo}" alt="">` : ''}
<div class="main"><div class="kind">${kind}</div><h1>${esc(p.title)}</h1></div>
<div class="grid">${info.join('')}</div></div>`;
}

function tocPage(names: string[], secPage: number[], offset: number, rtl: boolean, fmt: DocFormat = DEFAULT_FORMAT) {
  return `<h2 class="rh">${rtl ? 'المحتويات' : 'Contents'}</h2><div style="display:flex;flex-direction:column;gap:4px">${names.map((n, i) => `<div style="display:flex;align-items:baseline;gap:12px;padding:11px 0;border-bottom:1px dashed #00000022"><span style="font-family:var(--h);font-weight:800;color:var(--a);min-width:30px;font-size:15px">${i < names.length - 1 || !/References|المراجع/.test(n) ? sectionLabel(i + 1, fmt, rtl) || '•' : '—'}</span><span style="flex:1;font-weight:600;font-size:15.5px">${esc(n)}</span><span style="font-weight:800;color:var(--a);font-size:15px">${(secPage[i] ?? 0) + offset}</span></div>`).join('')}</div>`;
}

/* ───────── public API ───────── */

async function ensureFonts(t: T) {
  const id = 'mia-doc-fonts';
  if (!document.getElementById(id)) { const s = document.createElement('style'); s.id = id; document.head.appendChild(s); }
  const el = document.getElementById(id)!;
  const add = await fontCss({ headingFont: t.heading, bodyFont: t.body } as any);
  if (!el.textContent!.includes(add.slice(0, 80))) el.textContent += add;
  await Promise.all([400, 700, 800].flatMap(w => [document.fonts.load(`${w} 16px "${t.heading}"`), document.fonts.load(`${w} 16px "${t.body}"`), document.fonts.load(`${w} 16px "Cairo"`)]).map(p => p.catch(() => null)));
}

export async function layoutDocument(p: V6Project, st: DocStyle, f: DocFormat = p.docFormat || DEFAULT_FORMAT) {
  setMargins(f);
  const t = themeOf(p, st);
  const rtl = p.ro?.language === 'Arabic';
  await ensureFonts(t);
  const sections = p.sections || [];
  const hideAbstract = !f.abstract && /^(abstract|summary|الملخص|ملخص)/i.test(sections[0]?.heading.trim() || '');
  const used = projectReferences(p, hideAbstract ? sections.slice(1) : sections);
  const { list, tocNames } = blocks(p, used, t, rtl, f);
  const host = document.createElement('div');
  host.style.cssText = 'position:fixed;left:-20000px;top:0;visibility:hidden;pointer-events:none';
  host.setAttribute('dir', rtl ? 'rtl' : 'ltr');
  document.body.appendChild(host);
  // Body pages the student asked for = total − cover − contents.
  const target = Math.max(1, (p.ro?.pages || 8) - 1 - (f.toc ? 1 : 0));
  const base = SIZE[st.size];
  let best: { pages: string[]; secPage: number[]; k: Params } | null = null;
  try {
    // Try comfortable settings first; tighten a little (never below readable sizes) only if needed.
    const fixed = LH[f.lineSpacing];
    const tries: Params[] = fixed ? [{ fs: base, lh: fixed, ps: Math.round(base * 0.75) }] : [
      ...[1.62, 1.72, 1.82, 1.94, 2.05].map(lh => ({ fs: base, lh, ps: Math.round(base * (lh - 0.5)) })),
      ...[1.54, 1.48].map(lh => ({ fs: base, lh, ps: Math.round(base * (lh - 0.62)) })),
      ...[1.5, 1.44].map(lh => ({ fs: +(base - 0.7).toFixed(1), lh, ps: Math.round(base * (lh - 0.66)) })),
    ];
    for (const k of tries) {
      host.innerHTML = `<style>${css(t, k, rtl)}
${f.css || ''}</style><div class="mp"><div class="content" style="top:${M.top}px;left:${M.side}px;width:${CW}px;height:${CH}px"></div></div>`;
      const r = paginate(list, host);
      const diff = Math.abs(r.pages.length - target);
      if (!best || diff < Math.abs(best.pages.length - target) || (diff === Math.abs(best.pages.length - target) && Math.abs(k.lh - 1.7) < Math.abs(best.k.lh - 1.7))) best = { ...r, k };
      if (r.pages.length === target) break;
    }
  } finally { host.remove(); }
  return { t, rtl, tocNames, f, ...best! };
}

async function composeDocumentPages(p: V6Project, st: DocStyle) {
  const L = await layoutDocument(p, st);
  const footerText = p.cover.university || p.cover.faculty || '';
  const front = L.f.toc ? 2 : 1;
  const total = L.pages.length + front;
  const label = L.rtl
    ? (p.ro?.assignment ? 'تكليف دراسي' : 'بحث أكاديمي')
    : (p.ro?.assignment ? 'Assignment' : 'Research Paper');
  // Only a picture the student picked. An automatic stock photo on an unrelated
  // topic (a gym shot on a wound-classification cover) reads as a mistake.
  const image = p.coverImage ?? null;
  const style = `${await fontCss({ headingFont: L.t.heading, bodyFont: L.t.body } as any, true)}\n${css(L.t, L.k, L.rtl)}\n${L.f.css || ''}`;
  const htmlPages = [
    coverPage(p, L.t, L.rtl, image),
    ...(L.f.toc ? [chrome(tocPage(L.tocNames, L.secPage, front + 1, L.rtl, L.f), p.title, label, 2, total, L.t, L.f, footerText)] : []),
    ...L.pages.map((inner, i) => chrome(inner, p.title, label, i + front + 1, total, L.t, L.f, footerText)),
  ];
  return { L, htmlPages, style };
}

export async function buildPremiumPdf(p: V6Project, st: DocStyle, onProgress: (text: string) => void) {
  onProgress('بصمم الصفحات…');
  const { L, htmlPages, style } = await composeDocumentPages(p, st);
  const { jsPDF } = await import('jspdf');
  const pdf = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });
  for (let i = 0; i < htmlPages.length; i++) {
    onProgress(`بجهز صفحة ${i + 1} من ${htmlPages.length}…`);
    const png = await rasterize(htmlPages[i], style, PW, PH, 1.75, '#ffffff', L.rtl ? 'rtl' : 'ltr', 'mp');
    if (i) pdf.addPage('a4', 'portrait');
    pdf.addImage(png, 'JPEG', 0, 0, 210, 297, undefined, 'FAST');
  }
  pdf.setProperties({ title: p.title, author: p.cover.student || '', creator: '' });
  return { blob: pdf.output('blob'), pages: htmlPages.length };
}

/** True vector, selectable, print-ready A4 PDF via a clean print iframe (preserves copy/search & Turnitin text). */
export async function printPremiumPdf(p: V6Project, st: DocStyle, onProgress: (text: string) => void) {
  onProgress('بجهّز نسخة PDF نصّية للطباعة والحفظ…');
  const { L, htmlPages, style } = await composeDocumentPages(p, st);
  const safeTitle = esc(p.title || 'Document');
  const pagesHtml = htmlPages.map(h => `<div class="print-page"><div class="mp" dir="${L.rtl ? 'rtl' : 'ltr'}">${h}</div></div>`).join('');
  const docHtml = `<!doctype html><html dir="${L.rtl ? 'rtl' : 'ltr'}"><head><meta charset="utf-8"><title>${safeTitle}</title><style>
@page { size: ${PW}px ${PH}px; margin: 0; }
html, body { margin: 0; padding: 0; background: #fff; }
* { -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; color-adjust: exact !important; }
.print-page { width: ${PW}px; height: ${PH}px; overflow: hidden; page-break-after: always; break-after: page; position: relative; background: #fff; }
.print-page:last-child { page-break-after: auto; break-after: auto; }
${style}
</style></head><body>${pagesHtml}</body></html>`;
  const frame = document.createElement('iframe');
  frame.setAttribute('aria-hidden', 'true');
  frame.style.cssText = 'position:fixed;right:0;bottom:0;width:0;height:0;border:0;opacity:0;pointer-events:none';
  document.body.appendChild(frame);
  const prevTitle = document.title;
  const cleanup = () => {
    document.title = prevTitle;
    frame.remove();
  };
  try {
    await new Promise<void>((resolve, reject) => {
      const timer = window.setTimeout(() => reject(new Error('تعذّر فتح معاينة الطباعة.')), 12000);
      frame.onload = () => { window.clearTimeout(timer); resolve(); };
      frame.srcdoc = docHtml;
    });
    const fdoc = frame.contentDocument!;
    await fdoc.fonts.ready;
    const imgs = [...fdoc.querySelectorAll('img')];
    await Promise.all(imgs.map(im => im.complete ? Promise.resolve() : new Promise<void>(r => { im.onload = () => r(); im.onerror = () => r(); })));
    document.title = (p.title || 'document').replace(/[\\/:*?"<>|]+/g, ' ').trim();
    const win = frame.contentWindow!;
    win.addEventListener('afterprint', () => setTimeout(cleanup, 300), { once: true });
    win.focus();
    win.print();
    // Safety cleanup if browser does not fire afterprint.
    window.setTimeout(cleanup, 60_000);
    return { pages: htmlPages.length };
  } catch (err) {
    cleanup();
    throw err;
  }
}

/** Page images for the in-app preview of the designed PDF. */
export async function previewPages(p: V6Project, st: DocStyle, max = 4) {
  const { L, htmlPages, style } = await composeDocumentPages(p, st);
  const subset = htmlPages.slice(0, Math.max(1, max));
  return { total: htmlPages.length, images: await Promise.all(subset.map(h => rasterize(h, style, PW, PH, 0.6, '#ffffff', L.rtl ? 'rtl' : 'ltr', 'mp'))) };
}

// Reuse the document layout primitives for student-supplied files.
export { coverPage, css as documentCss, chrome as pageFrame, paginate as paginateBlocks };
