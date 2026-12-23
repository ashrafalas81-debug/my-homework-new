import { describe, it, expect } from 'vitest';
import { makeTextBlocks, validateContent, pasteRanges, palettes } from '../src/convert/options';
import { textSlides, mergePdfs, extractPdfPages } from '../src/convert/generate';
import { outputs } from '../src/convert/formats';
import { PDFDocument } from 'pdf-lib';
import JSZip from 'jszip';

describe('paste to document',()=>{
  it('rejects over-limit content instead of silently truncating',()=>{
    expect(()=>validateContent(makeTextBlocks('word '.repeat(100000)))).not.toThrow();
    expect(()=>validateContent(makeTextBlocks('word '.repeat(100001)))).toThrow();
    expect(()=>validateContent(makeTextBlocks('a'.repeat(800001)))).toThrow();
  });
  it('preserves words across slide boundaries as editable text',async()=>{
    const input=Array.from({length:400},(_,i)=>'term'+i);
    const out=await textSlides(makeTextBlocks(input.join(' ')),'Lecture',new AbortController().signal);
    const zip=await JSZip.loadAsync(await out.blob.arrayBuffer());
    const pages=zip.file(/^ppt\/slides\/slide\d+\.xml$/).sort((a,b)=>a.name.localeCompare(b.name,'en',{numeric:true}));
    expect(pages.length).toBeGreaterThan(1);
    const xml=await Promise.all(pages.map(page=>page.async('string')));
    expect(xml.join(' ').match(/term\d+/g)).toEqual(input);
  });
  it('splits on word boundaries without discarding any pasted content',()=>{
    const text='أول كلمة  ثم سطر جديد\nوالنهاية';
    const parts=pasteRanges(text,2,100);
    expect(parts.map(r=>text.slice(r.start,r.end)).join('')).toBe(text);
    expect(parts.length).toBe(3);
  });
  it('packages a deck exceeding 200 slides with a manifest',async()=>{
    const out=await textSlides(makeTextBlocks('study anatomy and shoulder motion '.repeat(3600)),'Lecture',new AbortController().signal);
    const zip=await JSZip.loadAsync(await out.blob.arrayBuffer());
    expect(zip.file(/pptx$/)).toHaveLength(2);
    expect(zip.file('index.txt')).toBeTruthy();
  });
  it('supports pure-white and custom palettes in textSlides and image formats in outputs', async () => {
    expect(outputs.jpg).toEqual(['pdf', 'pptx']);
    expect(outputs.png).toEqual(['pdf', 'pptx']);
    expect(outputs.webp).toEqual(['pdf', 'pptx']);
    expect(palettes.white.bg).toBe('#FFFFFF');
    const out = await textSlides(makeTextBlocks('# Anatomy\nFemur and tibia articulate at the knee.'), 'Knee', new AbortController().signal, () => {}, 'white');
    expect(out.detail).toContain('أبيض صافي');
    const zip = await JSZip.loadAsync(await out.blob.arrayBuffer());
    const slide1 = await zip.file('ppt/slides/slide1.xml')!.async('string');
    expect(slide1).toContain('FFFFFF');
    expect(slide1).toContain('0E7C86');
  });
  it('merges multiple PDFs and extracts selected PDF pages locally via pdf-lib', async () => {
    const makePdf = async (pages: number, name: string) => {
      const d = await PDFDocument.create();
      for (let i = 0; i < pages; i++) d.addPage([400, 600]);
      const bytes = await d.save();
      return new File([new Uint8Array(bytes)], name, { type: 'application/pdf' });
    };
    const f1 = await makePdf(2, 'a.pdf');
    const f2 = await makePdf(3, 'b.pdf');
    const merged = await mergePdfs([f1, f2], 'combined', new AbortController().signal);
    const mergedDoc = await PDFDocument.load(await merged.blob.arrayBuffer());
    expect(mergedDoc.getPageCount()).toBe(5);

    const extracted = await extractPdfPages(new File([await merged.blob.arrayBuffer()], 'combined.pdf', { type: 'application/pdf' }), [2, 3, 4], 'combined', new AbortController().signal);
    const extractedDoc = await PDFDocument.load(await extracted.blob.arrayBuffer());
    expect(extractedDoc.getPageCount()).toBe(3);
  });
});
