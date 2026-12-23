import {
  used,
  ref,
  cited,
  projectTheme,
  type Project,
} from '../shared/model';

export function plain(p: Project) {
  if (!p.doc) throw new Error('No document.');
  const sources = used(p);
  return [
    p.doc.title,
    ...p.doc.sections.flatMap((s) => [
      s.heading,
      ...s.paragraphs.map((x) =>
        cited(x.text, x.sourceIds, sources, p.settings.citationStyle)
      ),
      ...(s.diagram?.nodes?.length ? [`Figure: ${s.diagram.title} — ${s.diagram.nodes.join(' → ')}`] : []),
      ...s.tables.flatMap((t) => [
        cited(t.title, t.sourceIds, sources, p.settings.citationStyle),
        t.headers.join(' | '),
        ...t.rows.map((r) => r.join(' | ')),
      ]),
    ]),
    ...p.doc.limitations,
    ...sources.map((s) => ref(s, p.settings.citationStyle)),
  ].join('\n\n');
}

import { formatCoverNames, type NameLayout } from './v6/templates';

export async function word(
  p: Project,
  academic?: {
    accent: string;
    accent2?: string;
    tint?: string;
    coverBg?: string;
    coverInk?: string;
    logo?: string;
    toc?: boolean;
    numbering?: 'padded' | 'decimal' | 'roman' | 'letters' | 'none';
    nameLayout?: NameLayout;
    headerText?: string;
    label: string;
    line?: number;
    margin?: number;
    coverImage?: string | null;
    referencesPage?: boolean;
  }
) {
  if (!p.doc) throw new Error('No document.');
  const {
    Document,
    Packer,
    Paragraph,
    TextRun,
    HeadingLevel,
    Table,
    TableRow,
    TableCell,
    WidthType,
    PageBreak,
    Header,
    Footer,
    PageNumber,
    AlignmentType,
    BorderStyle,
    ImageRun,
  } = await import('docx');
  const source = used(p),
    rtl = /arab/i.test(p.doc.language),
    children: any[] = [];
  const accent = (academic?.accent || projectTheme(p).accent).replace(/^#/, '');
  const tint = (academic?.tint || 'EEF5F7').replace(/^#/, '');
  const coverBg = (academic?.coverBg || accent).replace(/^#/, '');
  const coverInk = (academic?.coverInk || 'FFFFFF').replace(/^#/, '');
  const bodyFont = academic ? (rtl ? 'Cairo' : 'Calibri') : 'Arial';
  const noBorder = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
  const noBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder };
  const roman = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X', 'XI', 'XII', 'XIII', 'XIV', 'XV'];
  const arLetters = ['أ', 'ب', 'ج', 'د', 'هـ', 'و', 'ز', 'ح', 'ط', 'ي', 'ك', 'ل', 'م', 'ن', 'س'];
  const fmtNum = (n: number) => {
    switch (academic?.numbering) {
      case 'none': return '';
      case 'decimal': return String(n);
      case 'roman': return roman[n - 1] || String(n);
      case 'letters': return rtl ? arLetters[n - 1] || String(n) : String.fromCharCode(64 + n);
      default: return String(n).padStart(2, '0');
    }
  };
  const dataUrlToBytes = (url: string) => {
    const m = /^data:image\/(jpeg|jpg|png);base64,([a-z0-9+/=]+)$/i.exec(url);
    if (!m) return null;
    const bin = atob(m[2]);
    const bytes = new Uint8Array(bin.length);
    for (let k = 0; k < bin.length; k++) bytes[k] = bin.charCodeAt(k);
    return { type: m[1].toLowerCase() === 'png' ? ('png' as const) : ('jpg' as const), data: bytes };
  };
  const names: Record<string, string> = rtl
    ? { student: 'إعداد', university: 'الجامعة', faculty: 'الكلية', department: 'القسم', course: 'المادة', professor: 'إشراف', year: 'السنة', date: 'التاريخ' }
    : { student: 'Prepared by', university: 'University', faculty: 'Faculty', department: 'Department', course: 'Course', professor: 'Instructor', year: 'Year', date: 'Date' };
  const paragraph = (text: string, heading?: any, center = false) =>
    new Paragraph({
      children: [new TextRun({
        text,
        font: bodyFont,
        rightToLeft: rtl,
        size: heading === HeadingLevel.TITLE ? 48 : heading === HeadingLevel.HEADING_1 ? 30 : heading === HeadingLevel.HEADING_2 ? 25 : 22,
        ...(academic && heading ? { bold: true, color: accent } : { color: '1E293B' }),
      })],
      heading,
      bidirectional: rtl,
      alignment: center ? AlignmentType.CENTER : undefined,
      spacing: { before: heading === HeadingLevel.HEADING_1 ? 260 : heading === HeadingLevel.HEADING_2 ? 160 : 0, after: heading ? 140 : 160, line: academic?.line || 320 },
      keepNext: !!heading,
      ...(academic && heading === HeadingLevel.HEADING_1 ? { border: { bottom: { style: BorderStyle.SINGLE, size: 12, space: 6, color: accent } } } : {}),
    });
  const calloutBox = (label: string, bodyLines: string[]) => new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: noBorder,
      bottom: noBorder,
      left: rtl ? noBorder : { style: BorderStyle.SINGLE, size: 24, color: accent },
      right: rtl ? { style: BorderStyle.SINGLE, size: 24, color: accent } : noBorder,
    },
    rows: [new TableRow({
      children: [new TableCell({
        shading: { fill: tint },
        margins: { top: 140, bottom: 140, left: 220, right: 220 },
        children: [
          new Paragraph({
            bidirectional: rtl,
            spacing: { after: 60 },
            children: [new TextRun({ text: label, font: bodyFont, bold: true, size: 20, color: accent, rightToLeft: rtl })],
          }),
          ...bodyLines.map(ln => new Paragraph({
            bidirectional: rtl,
            spacing: { after: 60, line: 280 },
            children: [new TextRun({ text: ln, font: bodyFont, size: 21, color: '1E293B', rightToLeft: rtl })],
          })),
        ],
      })],
    })],
  });

  if (p.cover.enabled) {
    if (academic) {
      // Executive cover banner
      const bannerChildren: any[] = [];
      const logoImg = academic.logo ? dataUrlToBytes(academic.logo) : null;
      if (logoImg) {
        bannerChildren.push(new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 140 },
          children: [new ImageRun({ type: logoImg.type, data: logoImg.data, transformation: { width: 92, height: 92 } })],
        }));
      }
      if (p.cover.university) {
        bannerChildren.push(new Paragraph({
          alignment: AlignmentType.CENTER,
          bidirectional: rtl,
          spacing: { after: 40 },
          children: [new TextRun({ text: p.cover.university, font: bodyFont, bold: true, size: 28, color: coverInk, rightToLeft: rtl })],
        }));
      }
      if (p.cover.faculty) {
        bannerChildren.push(new Paragraph({
          alignment: AlignmentType.CENTER,
          bidirectional: rtl,
          spacing: { after: 120 },
          children: [new TextRun({ text: p.cover.faculty, font: bodyFont, size: 22, color: coverInk, rightToLeft: rtl })],
        }));
      }
      bannerChildren.push(new Paragraph({
        alignment: AlignmentType.CENTER,
        bidirectional: rtl,
        spacing: { before: 80, after: 40 },
        children: [new TextRun({ text: academic.label.toUpperCase(), font: bodyFont, bold: true, size: 20, color: coverInk, rightToLeft: rtl })],
      }));
      const isLightCover = coverBg === 'F3F7FF' || coverBg === 'FFFFFF';
      children.push(new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        borders: {
          top: isLightCover ? { style: BorderStyle.SINGLE, size: 18, color: accent } : noBorder,
          left: noBorder,
          right: noBorder,
          bottom: { style: BorderStyle.SINGLE, size: isLightCover ? 12 : 24, color: accent },
        },
        rows: [new TableRow({
          children: [new TableCell({
            shading: { fill: coverBg },
            margins: { top: 420, bottom: 380, left: 320, right: 320 },
            children: bannerChildren,
          })],
        })],
      }));
      children.push(new Paragraph({ spacing: { before: 520, after: 200 }, children: [new TextRun({ text: '' })] }));
      children.push(new Paragraph({
        alignment: AlignmentType.CENTER,
        bidirectional: rtl,
        spacing: { after: 260, line: 360 },
        children: [new TextRun({ text: p.doc.title, font: bodyFont, bold: true, size: 52, color: isLightCover ? '0F172A' : accent, rightToLeft: rtl })],
      }));
      const coverImage = academic.coverImage?.match(/^data:image\/(jpeg|png|webp);base64,([a-z0-9+/=]+)$/i);
      if (coverImage && typeof createImageBitmap === 'function' && typeof document !== 'undefined') {
        const bitmap = await createImageBitmap(await (await fetch(academic.coverImage!)).blob());
        const canvas = document.createElement('canvas');
        try {
          const scale = Math.min(1, 480 / bitmap.width, 270 / bitmap.height);
          canvas.width = Math.max(1, Math.round(bitmap.width * scale));
          canvas.height = Math.max(1, Math.round(bitmap.height * scale));
          canvas.getContext('2d')!.drawImage(bitmap, 0, 0, canvas.width, canvas.height);
          const data = Uint8Array.from(atob(canvas.toDataURL('image/jpeg', 0.9).split(',')[1]), c => c.charCodeAt(0));
          children.push(new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 260 },
            children: [new ImageRun({ type: 'jpg', data, transformation: { width: canvas.width, height: canvas.height } })],
          }));
        } finally { bitmap.close(); }
      }
      // 2-column executive metadata card with organized multi-student names
      const entries = Object.entries(p.cover).filter(([k, v]) => v && k !== 'enabled' && k !== 'university' && k !== 'faculty');
      if (entries.length) {
        const rows: any[] = [];
        const studentEntry = entries.find(([k]) => k === 'student');
        const otherEntries = entries.filter(([k]) => k !== 'student');
        if (studentEntry) {
          const parsed = formatCoverNames(String(studentEntry[1]), academic.nameLayout || 'auto');
          const lines = parsed.names.length > 1 && parsed.mode !== 'inline'
            ? parsed.names.map((nm, idx) => `${idx + 1}. ${nm}`)
            : [String(studentEntry[1])];
          rows.push(new TableRow({
            children: [new TableCell({
              columnSpan: 2,
              shading: { fill: tint },
              margins: { top: 140, bottom: 140, left: 200, right: 200 },
              borders: noBorders,
              children: [
                new Paragraph({ bidirectional: rtl, spacing: { after: 40 }, children: [new TextRun({ text: (names.student || 'Prepared by').toUpperCase(), font: bodyFont, bold: true, size: 16, color: accent, rightToLeft: rtl })] }),
                ...lines.map(ln => new Paragraph({ bidirectional: rtl, spacing: { after: 30 }, children: [new TextRun({ text: ln, font: bodyFont, bold: true, size: 22, color: '1E293B', rightToLeft: rtl })] })),
              ],
            })],
          }));
        }
        for (let i = 0; i < otherEntries.length; i += 2) {
          const makeCell = (pair?: [string, any]) => new TableCell({
            width: { size: 50, type: WidthType.PERCENTAGE },
            shading: { fill: tint },
            margins: { top: 120, bottom: 120, left: 200, right: 200 },
            borders: noBorders,
            children: pair ? [
              new Paragraph({ bidirectional: rtl, spacing: { after: 20 }, children: [new TextRun({ text: (names[pair[0]] || pair[0]).toUpperCase(), font: bodyFont, bold: true, size: 16, color: accent, rightToLeft: rtl })] }),
              new Paragraph({ bidirectional: rtl, spacing: { after: 0 }, children: [new TextRun({ text: String(pair[1]), font: bodyFont, bold: true, size: 22, color: '1E293B', rightToLeft: rtl })] }),
            ] : [new Paragraph({ text: '' })],
          });
          rows.push(new TableRow({ children: [makeCell(otherEntries[i]), makeCell(otherEntries[i + 1])] }));
        }
        children.push(new Paragraph({ spacing: { before: 280 }, children: [] }));
        children.push(new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          borders: { top: { style: BorderStyle.SINGLE, size: 16, color: accent }, bottom: noBorder, left: noBorder, right: noBorder, insideHorizontal: noBorder, insideVertical: noBorder },
          rows,
        }));
      }
    } else {
      if (p.cover.university) children.push(paragraph(p.cover.university, HeadingLevel.HEADING_1, false));
      if (p.cover.faculty) children.push(paragraph(p.cover.faculty, undefined, false));
      children.push(paragraph(p.doc.title, HeadingLevel.TITLE, false));
      for (const [k, v] of Object.entries(p.cover))
        if (v && k !== 'enabled' && k !== 'university' && k !== 'faculty')
          children.push(paragraph((names[k] || k) + ': ' + v, undefined, false));
    }
    children.push(new Paragraph({ children: [new PageBreak()] }));
  }

  // Optional Table of Contents page for academic documents with >= 3 sections
  if (academic?.toc && p.doc.sections.length >= 3) {
    children.push(paragraph(rtl ? 'المحتويات' : 'Table of Contents', HeadingLevel.HEADING_1));
    let n = 0;
    for (const s of p.doc.sections) {
      if (/^(abstract|summary|الملخص|ملخص)/i.test(s.heading.trim())) continue;
      n++;
      const num = fmtNum(n);
      children.push(new Paragraph({
        bidirectional: rtl,
        spacing: { after: 100 },
        border: { bottom: { style: BorderStyle.DOTTED, size: 4, space: 4, color: 'CBD5E1' } },
        children: [
          ...(num ? [new TextRun({ text: num + '   ', font: bodyFont, bold: true, color: accent, size: 22, rightToLeft: rtl })] : []),
          new TextRun({ text: s.heading, font: bodyFont, bold: true, color: '1E293B', size: 22, rightToLeft: rtl }),
        ],
      }));
    }
    if (source.length) {
      children.push(new Paragraph({
        bidirectional: rtl,
        spacing: { before: 40, after: 100 },
        children: [new TextRun({ text: rtl ? '—   المراجع' : '—   References', font: bodyFont, bold: true, color: accent, size: 22, rightToLeft: rtl })],
      }));
    }
    children.push(new Paragraph({ children: [new PageBreak()] }));
  }

  if (!academic || !p.cover.enabled) children.push(paragraph(p.doc.title, HeadingLevel.TITLE));
  let secNum = 0;
  for (const s of p.doc.sections) {
    const isAbstract = secNum === 0 && /^(abstract|summary|الملخص|ملخص)/i.test(s.heading.trim());
    if (academic && isAbstract) {
      const absLines = s.paragraphs.map(x => cited(x.text, x.sourceIds, source, p.settings.citationStyle)).filter(Boolean);
      children.push(calloutBox(s.heading, absLines));
      children.push(new Paragraph({ spacing: { after: 200 }, children: [] }));
      continue;
    }
    secNum++;
    const numLabel = academic ? fmtNum(secNum) : '';
    children.push(paragraph(numLabel ? `${numLabel}  ${s.heading}` : s.heading, HeadingLevel.HEADING_1));
    s.paragraphs.forEach((x) =>
      cited(x.text, x.sourceIds, source, p.settings.citationStyle)
        .split('\n')
        .forEach(raw => {
          const t = raw.trim();
          if (!t) return;
          if (/^#{2,4}\s+/.test(t)) {
            children.push(paragraph(t.replace(/^#{2,4}\s+/, ''), HeadingLevel.HEADING_2));
          } else if (/^[-•*]\s+/.test(t)) {
            children.push(new Paragraph({
              bullet: { level: 0 },
              bidirectional: rtl,
              spacing: { after: 80, line: academic?.line || 300 },
              children: [new TextRun({ text: t.replace(/^[-•*]\s+/, ''), font: bodyFont, size: 22, color: '1E293B', rightToLeft: rtl })],
            }));
          } else {
            children.push(paragraph(t));
          }
        })
    );
    for (const t of s.tables) {
      children.push(paragraph(cited(t.title, t.sourceIds, source, p.settings.citationStyle), HeadingLevel.HEADING_2));
      children.push(
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows: [t.headers, ...t.rows].map(
            (row, i) =>
              new TableRow({
                tableHeader: i === 0,
                children: row.map(
                  (text) =>
                    new TableCell({
                      margins: { top: 80, bottom: 80, left: 120, right: 120 },
                      children: [i === 0 && academic
                        ? new Paragraph({ bidirectional: rtl, children: [new TextRun({ text, font: bodyFont, rightToLeft: rtl, bold: true, color: 'FFFFFF', size: 20 })] })
                        : paragraph(text)],
                      shading: i === 0 ? { fill: academic ? accent : 'E5F3F2' } : academic && i % 2 === 0 ? { fill: tint } : undefined,
                    })
                ),
              })
          ),
        })
      );
      children.push(new Paragraph({ spacing: { after: 120 }, children: [] }));
    }
    // Native, editable diagram: coloured boxes joined by arrows (flow/cycle) or parent + children (hierarchy).
    const dg = s.diagram;
    if (dg && dg.nodes?.length >= 2) {
      const box = (text: string, fill = accent) => new TableCell({
        shading: { fill },
        margins: { top: 100, bottom: 100, left: 100, right: 100 },
        children: [new Paragraph({ alignment: AlignmentType.CENTER, bidirectional: rtl, children: [new TextRun({ text, font: bodyFont, bold: true, color: 'FFFFFF', size: 18, rightToLeft: rtl })] })],
      });
      const arrowCell = (ch: string) => new TableCell({
        borders: noBorders,
        children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: ch, bold: true, size: 24, color: '6C757D' })] })],
      });
      const nodes = dg.nodes.slice(0, 7);
      if (dg.kind === 'hierarchy') {
        children.push(new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows: [
          new TableRow({ children: [box(nodes[0], '0B1E33')] }),
        ] }));
        children.push(new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows: [new TableRow({ children: nodes.slice(1).map(n => box(n)) })] }));
      } else {
        const cells: any[] = [];
        nodes.forEach((n, i) => { cells.push(box(n)); if (i < nodes.length - 1) cells.push(arrowCell(rtl ? '←' : '→')); });
        if (dg.kind === 'cycle') cells.push(arrowCell('↻'));
        children.push(new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows: [new TableRow({ children: cells })] }));
      }
      children.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 140 }, children: [new TextRun({ text: (rtl ? 'شكل: ' : 'Figure: ') + dg.title, font: bodyFont, italics: true, size: 18, color: '6C757D', rightToLeft: rtl })] }));
    }
    // The student's own pictures for this section.
    for (const im of p.docImages?.[s.id] || []) {
      const m = /^data:image\/(jpeg|png);base64,(.+)$/.exec(im.data);
      if (!m) continue;
      const bin = atob(m[2]); const bytes = new Uint8Array(bin.length);
      for (let k = 0; k < bin.length; k++) bytes[k] = bin.charCodeAt(k);
      const scale = Math.min(1, 520 / Math.max(1, im.width), 640 / Math.max(1, im.height));
      const wpx = Math.max(1, Math.round(im.width * scale)), hpx = Math.max(1, Math.round(im.height * scale));
      children.push(new Paragraph({ alignment: AlignmentType.CENTER, children: [new ImageRun({ type: m[1] === 'png' ? 'png' : 'jpg', data: bytes, transformation: { width: wpx, height: hpx } } as any)] }));
      children.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 140 }, children: [new TextRun({ text: (rtl ? 'شكل: ' : 'Figure: ') + im.caption, font: bodyFont, italics: true, size: 18, color: '6C757D', rightToLeft: rtl })] }));
    }
    // Key Point shaded callout box
    const kp = (s as any).keyPoint;
    if (academic && typeof kp === 'string' && kp.trim()) {
      children.push(calloutBox(rtl ? '💡 النقطة الأهم' : '💡 Key Point', [kp.trim()]));
      children.push(new Paragraph({ spacing: { after: 160 }, children: [] }));
    }
  }
  if (p.doc.limitations.length) {
    children.push(paragraph(rtl ? 'ملاحظات المراجعة' : 'Limitations / Review notes', HeadingLevel.HEADING_1));
    p.doc.limitations.forEach((s) => children.push(paragraph(s)));
  }
  if (source.length) {
    if (academic?.referencesPage) children.push(new Paragraph({ children: [new PageBreak()] }));
    children.push(paragraph(rtl ? 'المراجع' : 'References', HeadingLevel.HEADING_1));
    source.forEach((s, i) =>
      children.push(
        new Paragraph({
          bidirectional: false,
          indent: { left: 420, hanging: 420 },
          spacing: { after: 100, line: 280 },
          children: [new TextRun({
            text: (p.settings.citationStyle === 'Vancouver' ? i + 1 + '. ' : '') + ref(s, p.settings.citationStyle),
            font: bodyFont,
            size: 20,
            color: '1E293B',
          })],
        })
      )
    );
  }
  return Packer.toBlob(
    new Document({
      title: p.doc.title,
      creator: p.cover.student || 'Student',
      styles: {
        default: { document: { run: { font: bodyFont, size: 22 } } },
      },
      sections: [
        {
          properties: {
            titlePage: !!(academic && p.cover.enabled),
            page: { margin: { top: academic?.margin || 1134, bottom: academic?.margin || 1134, left: academic?.margin || 1134, right: academic?.margin || 1134 } },
          },
          ...(academic ? {
            headers: {
              default: new Header({
                children: [
                  new Paragraph({
                    bidirectional: rtl,
                    border: { bottom: { style: BorderStyle.SINGLE, size: 4, space: 4, color: 'CBD5E1' } },
                    children: [new TextRun({ text: (academic.headerText || p.doc.title).slice(0, 90), font: bodyFont, size: 17, color: '64748B', rightToLeft: rtl })],
                  }),
                ],
              }),
            },
          } : {}),
          footers: {
            default: new Footer({
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [new TextRun({ font: bodyFont, size: 18, color: '64748B', children: [PageNumber.CURRENT] })],
                }),
              ],
            }),
          },
          children,
        },
      ],
    })
  );
}

function base64(b: ArrayBuffer) {
  let s = '';
  for (const x of new Uint8Array(b)) s += String.fromCharCode(x);
  return btoa(s);
}

export async function pdf(p: Project) {
  const { buildPdf } = await import('./pdfDesign');
  const r = await buildPdf(p);
  return { blob: r.blob, pages: r.pages };
}

export function preparation(p: Project, kind: string): Project {
  const d = p.deck;
  if (!d) throw new Error('No presentation.');
  const sec = (heading: string, text: string, sourceIds: string[] = []) => ({
    id: crypto.randomUUID(),
    heading,
    paragraphs: [{ text, sourceIds }],
    tables: [],
    diagram: null,
  });
  return {
    ...p,
    doc: {
      title: d.title + ' — ' + kind,
      language: d.language,
      sections:
        kind === 'notes'
          ? d.slides.map((s, i) =>
              sec(i + 1 + '. ' + s.title, s.speakerNotes, s.sourceIds)
            )
          : kind === 'script'
          ? [sec('Presentation script', d.script)]
          : d.questions.map((q) => sec(q.question, q.answer, q.sourceIds)),
      limitations: d.limitations,
    },
  };
}
