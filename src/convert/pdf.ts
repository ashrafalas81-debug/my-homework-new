import type { PDFDocumentProxy } from 'pdfjs-dist';
import { conversionLimits } from './options';

export type ReadPdf = { document: PDFDocumentProxy; close: () => Promise<void> };
type Progress = (page: number) => void;

export async function openPdf(file: File, signal: AbortSignal, maxBytes: number = conversionLimits.pdf.bytes) {
  if (!/\.pdf$/i.test(file.name) || !file.size || file.size > maxBytes) {
    throw new Error(`اختار ملف PDF بحجم لحد ${maxBytes / 1024**2} ميجا.`);
  }
  const [pdfjs, worker] = await Promise.all([
    import('pdfjs-dist/legacy/build/pdf.mjs'),
    import('pdfjs-dist/legacy/build/pdf.worker.min.mjs?url'),
  ]);
  signal.throwIfAborted();
  pdfjs.GlobalWorkerOptions.workerSrc = worker.default;
  const data = new Uint8Array(await file.arrayBuffer());
  signal.throwIfAborted();
  const task = pdfjs.getDocument({ data });
  const abort = () => { void task.destroy().catch(() => {}); };
  signal.addEventListener('abort', abort, { once: true });
  try {
    return { document: await task.promise, close: () => task.destroy() } satisfies ReadPdf;
  } catch (error) {
    abort();
    signal.throwIfAborted();
    if ((error as Error).name === 'PasswordException') throw new Error('الملف محمي بكلمة سر. استخدم نسخة تقدر تفتحها مباشرة.');
    throw new Error('مقدرناش نفتح ملف الـPDF. اتأكد إنه سليم.');
  } finally {
    signal.removeEventListener('abort', abort);
  }
}

type ExtractedLine = { text: string; size: number; bold: boolean; rtl: boolean };

function cleanExtractedText(raw: string): string {
  return raw
    .replace(/\u00a0/g, ' ')
    .replace(/[\u200b-\u200d\ufeff]/g, '')
    .replace(/\s{2,}/g, ' ')
    .trim();
}

async function renderPageJpeg(
  page: Awaited<ReturnType<PDFDocumentProxy['getPage']>>,
  maxWidth: number,
  maxHeight: number,
  quality: number,
  signal: AbortSignal,
): Promise<{ bytes: Uint8Array; width: number; height: number } | null> {
  if (typeof document === 'undefined') return null;
  const base = page.getViewport({ scale: 1 });
  const scale = Math.min(maxWidth / base.width, maxHeight / base.height, 2);
  const viewport = page.getViewport({ scale });
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.ceil(viewport.width));
  canvas.height = Math.max(1, Math.ceil(viewport.height));
  const context = canvas.getContext('2d');
  if (!context) return null;
  const task = page.render({ canvas, canvasContext: context, viewport, background: 'white' });
  const abort = () => task.cancel();
  signal.addEventListener('abort', abort, { once: true });
  try {
    await task.promise;
    signal.throwIfAborted();
    const dataUrl = canvas.toDataURL('image/jpeg', quality);
    const b64 = dataUrl.split(',')[1] || '';
    const bin = atob(b64);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    return { bytes, width: canvas.width, height: canvas.height };
  } finally {
    signal.removeEventListener('abort', abort);
    canvas.width = canvas.height = 0;
  }
}

export async function pdfToWord(
  pdf: PDFDocumentProxy,
  pages: number[],
  signal: AbortSignal,
  progress: Progress,
  title = 'مستند محوّل من PDF',
) {
  const [{ Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, ImageRun, BorderStyle }, pdfjs] = await Promise.all([
    import('docx'),
    import('pdfjs-dist/legacy/build/pdf.mjs'),
  ]);
  const OPS = pdfjs.OPS;
  const empty: number[] = [];
  let imagePages = 0;
  let characters = 0;

  type PageData = {
    number: number;
    heading: string;
    lines: ExtractedLine[];
    snapshot: { bytes: Uint8Array; width: number; height: number } | null;
    medianSize: number;
  };
  const collected: PageData[] = [];

  for (const number of pages) {
    signal.throwIfAborted();
    progress(number);
    const page = await pdf.getPage(number);
    const lines: ExtractedLine[] = [];
    let hasGraphic = false;
    let snapshot: { bytes: Uint8Array; width: number; height: number } | null = null;
    try {
      const text = await page.getTextContent();
      let buf = '', lastY: number | undefined, maxSize = 0, anyBold = false;
      const pushLine = () => {
        const cleaned = cleanExtractedText(buf);
        if (cleaned) {
          lines.push({
            text: cleaned,
            size: maxSize || 11,
            bold: anyBold,
            rtl: /[\p{Script=Arabic}]/u.test(cleaned),
          });
        }
        buf = '';
        maxSize = 0;
        anyBold = false;
      };
      for (const item of text.items) {
        if (!('str' in item)) continue;
        const y = item.transform[5];
        const h = Math.abs(item.transform[3]) || Math.abs(item.height) || 11;
        const isBold = /bold|black|heavy|semibold|demi/i.test(item.fontName || '');
        if (buf && lastY !== undefined && Math.abs(y - lastY) > Math.max(h * 0.65, 3)) {
          pushLine();
        }
        const piece = item.str;
        buf += (buf && !/\s$/.test(buf) && !/^\s/.test(piece) ? ' ' : '') + piece;
        if (h > maxSize) maxSize = h;
        if (isBold) anyBold = true;
        lastY = y;
        if (item.hasEOL) pushLine();
      }
      pushLine();

      try {
        const ops = await page.getOperatorList();
        hasGraphic = ops.fnArray.some(
          fn => fn === OPS.paintImageXObject || fn === OPS.paintInlineImageXObject || fn === OPS.paintImageXObjectRepeat,
        );
      } catch {
        hasGraphic = false;
      }

      const pageChars = lines.reduce((sum, l) => sum + l.text.length, 0);
      if (!lines.length) empty.push(number);
      if (hasGraphic || pageChars < 60) {
        snapshot = await renderPageJpeg(page, 1050, 780, 0.82, signal);
        if (snapshot) imagePages++;
      }
    } finally {
      page.cleanup();
    }

    const sizes = lines.map(l => l.size).sort((a, b) => a - b);
    const medianSize = sizes.length ? sizes[Math.floor(sizes.length / 2)] : 11;
    const candidateHeading =
      lines.find(l => l.size >= medianSize * 1.18 && l.text.length >= 3 && l.text.length <= 110)?.text
      || lines.find(l => l.text.length >= 3 && l.text.length <= 95)?.text
      || `شريحة / صفحة ${number}`;

    collected.push({ number, heading: candidateHeading, lines, snapshot, medianSize });
  }

  signal.throwIfAborted();

  const children: InstanceType<typeof Paragraph>[] = [];
  const docTitleRtl = /[\p{Script=Arabic}]/u.test(title);
  const today = new Date().toLocaleDateString('ar-EG', { year: 'numeric', month: 'long', day: 'numeric' });

  // Cover & summary header
  children.push(
    new Paragraph({
      heading: HeadingLevel.TITLE,
      bidirectional: docTitleRtl,
      alignment: docTitleRtl ? AlignmentType.RIGHT : AlignmentType.LEFT,
      spacing: { before: 120, after: 120 },
      children: [new TextRun({ text: title, font: 'Cairo', bold: true, size: 44, color: '0F2C4C', rightToLeft: docTitleRtl })],
    }),
    new Paragraph({
      bidirectional: true,
      alignment: AlignmentType.RIGHT,
      spacing: { after: 220 },
      border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: '0E7C86' } },
      children: [
        new TextRun({
          text: `${pages.length} صفحة · ${imagePages > 0 ? `${imagePages} صفحة بالصور والرسومات · ` : ''}${today}`,
          font: 'Cairo',
          size: 21,
          color: '475569',
          rightToLeft: true,
        }),
      ],
    }),
  );

  // Table of contents (when multi-page)
  if (collected.length > 1) {
    children.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_1,
        bidirectional: true,
        alignment: AlignmentType.RIGHT,
        spacing: { before: 180, after: 120 },
        children: [new TextRun({ text: 'فهرس المحتويات', font: 'Cairo', bold: true, size: 30, color: '0E7C86', rightToLeft: true })],
      }),
    );
    for (const p of collected) {
      const headingRtl = /[\p{Script=Arabic}]/u.test(p.heading);
      children.push(
        new Paragraph({
          bidirectional: true,
          alignment: AlignmentType.RIGHT,
          spacing: { after: 55 },
          children: [
            new TextRun({ text: `صفحة ${p.number} — `, font: 'Cairo', bold: true, size: 21, color: '0E7C86', rightToLeft: true }),
            new TextRun({ text: p.heading.slice(0, 95), font: headingRtl ? 'Cairo' : 'Calibri', size: 21, color: '1E293B', rightToLeft: headingRtl }),
          ],
        }),
      );
    }
  }

  // Body pages
  for (const p of collected) {
    const titleRtl = /[\p{Script=Arabic}]/u.test(p.heading);
    children.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_1,
        bidirectional: true,
        alignment: AlignmentType.RIGHT,
        pageBreakBefore: true,
        spacing: { after: 120 },
        border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: 'CBD5E1' } },
        children: [
          new TextRun({ text: `صفحة ${p.number} · `, font: 'Cairo', bold: true, size: 26, color: '0E7C86', rightToLeft: true }),
          new TextRun({ text: p.heading.slice(0, 110), font: titleRtl ? 'Cairo' : 'Calibri', bold: true, size: 26, color: '0F2C4C', rightToLeft: titleRtl }),
        ],
      }),
    );

    if (p.snapshot) {
      const maxDocWidth = 580;
      const ratio = Math.min(1, maxDocWidth / p.snapshot.width);
      const w = Math.max(120, Math.round(p.snapshot.width * ratio));
      const h = Math.max(80, Math.round(p.snapshot.height * ratio));
      children.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 80, after: 60 },
          children: [
            new ImageRun({
              type: 'jpg',
              data: p.snapshot.bytes,
              transformation: { width: w, height: h },
            }),
          ],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          bidirectional: true,
          spacing: { after: 140 },
          children: [
            new TextRun({
              text: p.lines.length ? `الشكل التوضيحي / تصميم صفحة ${p.number}` : `صفحة ${p.number} (شريحة مصوّرة)`,
              font: 'Cairo',
              italics: true,
              size: 18,
              color: '64748B',
              rightToLeft: true,
            }),
          ],
        }),
      );
    }

    if (!p.lines.length && !p.snapshot) {
      children.push(
        new Paragraph({
          bidirectional: true,
          alignment: AlignmentType.RIGHT,
          children: [new TextRun({ text: 'لا يوجد محتوى قابل للاستخراج في هذه الصفحة.', font: 'Cairo', size: 22, color: '64748B', rightToLeft: true })],
        }),
      );
      continue;
    }

    for (const line of p.lines) {
      characters += line.text.length;
      if (characters > 450_000 || children.length > 14_000) {
        throw new Error('النص المستخرج كبير جدًا. اختار عدد صفحات أقل.');
      }
      const isHeading = line.size >= p.medianSize * 1.2 && line.text.length <= 130;
      const isSubHeading = !isHeading && (line.bold || line.size >= p.medianSize * 1.1) && line.text.length <= 120;
      const isBullet = /^[•●▪◦\-–—]\s+/.test(line.text);
      const displayText = isBullet ? line.text.replace(/^[•●▪◦\-–—]\s+/, '') : line.text;
      const font = line.rtl ? 'Cairo' : 'Calibri';
      children.push(
        new Paragraph({
          ...(isHeading ? { heading: HeadingLevel.HEADING_2 } : {}),
          ...(isBullet ? { bullet: { level: 0 } } : {}),
          bidirectional: line.rtl,
          alignment: line.rtl ? AlignmentType.RIGHT : AlignmentType.LEFT,
          spacing: { before: isHeading ? 160 : isSubHeading ? 100 : 0, after: isHeading ? 80 : 65, line: 285 },
          children: [
            new TextRun({
              text: displayText,
              font,
              bold: isHeading || isSubHeading,
              size: isHeading ? 28 : isSubHeading ? 24 : 22,
              color: isHeading ? '0F2C4C' : isSubHeading ? '0E7C86' : '1E293B',
              rightToLeft: line.rtl,
            }),
          ],
        }),
      );
    }
  }

  signal.throwIfAborted();
  const blob = await Packer.toBlob(new Document({ title, sections: [{ children }] }));
  return { blob, empty, imagePages };
}

export async function pdfToDeck(pdf: PDFDocumentProxy, pages: number[], title: string, signal: AbortSignal, progress: Progress) {
  const { default: PptxGenJS } = await import('pptxgenjs');
  const deck = new PptxGenJS();
  deck.layout = 'LAYOUT_WIDE';
  deck.title = title;
  const width = 13.333333;
  const height = 7.5;
  for (const number of pages) {
    signal.throwIfAborted();
    progress(number);
    const page = await pdf.getPage(number);
    const base = page.getViewport({ scale: 1 });
    const viewport = page.getViewport({ scale: Math.min(1600 / base.width, 1200 / base.height, 3) });
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.ceil(viewport.width));
    canvas.height = Math.max(1, Math.ceil(viewport.height));
    const context = canvas.getContext('2d');
    if (!context) throw new Error('المتصفح مقدرش يجهّز الصفحة كصورة.');
    const task = page.render({ canvas, canvasContext: context, viewport, background: 'white' });
    const abort = () => task.cancel();
    signal.addEventListener('abort', abort, { once: true });
    try {
      await task.promise;
      signal.throwIfAborted();
      const factor = Math.min(width / canvas.width, height / canvas.height);
      const w = canvas.width * factor, h = canvas.height * factor;
      const slide = deck.addSlide();
      slide.background = { color: 'FFFFFF' };
      slide.addImage({ data: canvas.toDataURL('image/jpeg', 0.93), x: (width - w) / 2, y: (height - h) / 2, w, h, altText: `PDF page ${number}` });
    } finally {
      signal.removeEventListener('abort', abort);
      canvas.width = canvas.height = 0;
      page.cleanup();
    }
  }
  signal.throwIfAborted();
  return await deck.write({ outputType: 'blob', compression: true }) as Blob;
}
