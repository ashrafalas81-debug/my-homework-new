import { openDB } from 'idb';
import type { Format, Proposal } from '../../shared/fileEdit';
import { openPdf, type ReadPdf } from '../convert/pdf';
import { conversionLimits } from '../convert/options';
import { openOffice, type Office, type Unit } from './office';

export type DocumentData = {
  format: Format; file: File; units: Unit[]; office?: Office; pdf?: ReadPdf; loadedPages?: Set<number>;
};
export type Message = { user: boolean; text: string };
export type Session = { versions?: File[]; draft?: string; file: File; previous?: File; messages: Message[]; current: number };
export const storage = openDB('homework-file-editor', 1, {
  upgrade(db) { db.createObjectStore('workspace'); },
});

export async function ensurePdfPages(doc: DocumentData, pageNumbers: number[], signal?: AbortSignal): Promise<void> {
  if (!doc.pdf) return;
  if (!doc.loadedPages) doc.loadedPages = new Set();
  for (const num of pageNumbers) {
    if (num < 1 || num > doc.units.length || doc.loadedPages.has(num)) continue;
    signal?.throwIfAborted();
    const page = await doc.pdf.document.getPage(num);
    try {
      const content = await page.getTextContent();
      doc.units[num - 1] = [content.items.map(item => 'str' in item ? item.str : '').join(' ').trim()];
      doc.loadedPages.add(num);
    } finally {
      page.cleanup();
    }
  }
}

export async function readDocument(file: File, signal: AbortSignal, progress: (s: string) => void, initialPage = 1): Promise<DocumentData> {
  const format = file.name.split('.').pop()?.toLowerCase() as Format;
  if (!['pdf','docx','pptx','txt','md'].includes(format)) throw new Error('اختار PDF أو DOCX أو PPTX أو TXT أو MD.');
  const max = format === 'pdf' ? conversionLimits.pdf.bytes : conversionLimits.premium.bytes;
  if (!file.size || file.size > max) throw new Error('اختار ملف حجمه لحد '+max/1024**2+' ميجا.');
  if (format === 'pdf') {
    progress('بفتح ملف الـ PDF…');
    const pdf = await openPdf(file, signal);
    try {
      const total = pdf.document.numPages;
      if (total > 300) throw new Error('اختار ملف لحد ٣٠٠ صفحة.');
      const units: Unit[] = Array.from({ length: total }, () => ['']);
      const doc: DocumentData = { format, file, pdf, units, loadedPages: new Set() };
      const target = Math.min(Math.max(1, initialPage), total);
      progress(`بجهّز صفحة ${target} من ${total}…`);
      await ensurePdfPages(doc, [target], signal);
      return doc;
    } catch (error) {
      await pdf.close();
      throw error;
    }
  }
  const office = await openOffice(file, format, signal);
  if (!office.units.length || office.units.length > 300) throw new Error('اختار مستند فيه نص قابل للقراءة لحد ٤٨٠٠ فقرة.');
  return { format, file, office, units: office.units };
}

export function contextFor(doc: DocumentData, current: number) {
  const result: string[] = [];
  let remaining = 55000;
  const order = doc.units.map((_, i) => i).sort((a,b) => Number(b === current-1)-Number(a === current-1));
  for (const index of order) {
    const max = index === current-1 ? 18000 : Math.max(100, Math.floor(36000/doc.units.length));
    const body = doc.units[index].map((text,i) => '['+(index+1)+'/'+(i+1)+'] '+text).join('\n').slice(0,max);
    result.push(body.slice(0, remaining));
    remaining -= body.length+1;
    if (remaining <= 0) break;
  }
  return result.join('\n').slice(0,55000);
}

export function manualPlan(action: Proposal['action'], unit: number, paragraph: number, before = ''): Proposal {
  return { action, unit, paragraph, before, text: '', reply: 'راجع التعديل واضغط «تطبيق» لما تكون جاهز.' };
}
