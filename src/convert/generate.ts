import {bundle} from './volumes';
import {conversionLimits, palettes, type Palette} from './options';
import type {TextBlock} from './options';
import type {PDFDocumentProxy} from 'pdfjs-dist';

const hex = (c: string) => c.replace(/^#/, '').toUpperCase();

export async function textSlides(blocks:TextBlock[],title:string,signal:AbortSignal,progress:(s:string)=>void=()=>{},palette:Palette='white'){
  const {default:PowerPoint}=await import('pptxgenjs');
  const styleSet = palettes[palette] || palettes.white;
  const bg = hex(styleSet.bg);
  const accent = hex(styleSet.accent);
  const accent2 = hex(styleSet.accent2);
  const textCol = hex(styleSet.text);
  const mutedCol = hex(styleSet.muted);
  const tintCol = hex(styleSet.tint);

  const pages:{heading:string;lines:string[]}[]=[];
  let heading=title, lines:string[]=[];
  function flush(){
    if(lines.length)pages.push({heading,lines});
    lines=[];
  }
  for(const block of blocks){
    if(block.kind==='heading'&&block.text.length<=70){
      flush();
      heading=block.text;
      pages.push({heading,lines:[]});
      continue;
    }
    const words=((block.kind==='list'?'• ':'')+block.text).split(/\s+/);
    let line='';
    for(const word of words){
      if(word.length>65)throw Error('في كلمة أو رابط طويل جدًا. قسّمه لحد 65 حرف.');
      if(line.length+word.length>64){lines.push(line);line=''}
      line+=(line?' ':'')+word;
      if(lines.length===9)flush();
    }
    if(line)lines.push(line);
    if(lines.length===9)flush();
  }
  flush();
  const limit=conversionLimits.premium.slides;
  const parts=[];
  for(let start=0;start<pages.length;start+=limit){
    signal.throwIfAborted();
    const ppt=new PowerPoint();
    ppt.layout='LAYOUT_WIDE';
    const end=Math.min(start+limit,pages.length);
    progress('تجهيز الشرائح '+(start+1)+'–'+end+' من '+pages.length);
    for(let i=start;i<end;i++){
      const page=pages[i];
      signal.throwIfAborted();
      const slide=ppt.addSlide();
      slide.background={color:bg};
      // Clean dual-tone top accent ribbon (borderless)
      slide.addShape('rect',{x:0,y:0,w:8.6,h:0.09,fill:{color:accent},line:{type:'none'}});
      slide.addShape('rect',{x:8.6,y:0,w:4.733,h:0.09,fill:{color:accent2},line:{type:'none'}});
      const rtl=/\p{Script=Arabic}/u.test(page.heading+page.lines.join(''));
      const style={fontFace:rtl?'Cairo':'Calibri',align:rtl?'right' as const:'left' as const,rtlMode:rtl,margin:0,fit:'shrink' as const};
      if(!page.lines.length){
        // Section divider slide
        slide.addShape('roundRect',{x:rtl?11.8:0.75,y:2.35,w:0.78,h:0.09,fill:{color:accent},line:{type:'none'},rectRadius:0.04});
        slide.addText(page.heading,{...style,x:0.75,y:2.6,w:11.8,h:1.4,fontSize:38,bold:true,color:accent});
      }else{
        slide.addShape('roundRect',{x:0.75,y:0.36,w:11.83,h:0.95,fill:{color:tintCol},line:{type:'none'},rectRadius:0.12});
        slide.addText(page.heading,{...style,x:1.0,y:0.42,w:11.33,h:0.84,fontSize:26,bold:true,color:accent,valign:'middle'});
        page.lines.forEach((line,j)=>slide.addText(line,{...style,x:0.85,y:1.58+j*0.56,w:11.6,h:0.5,fontSize:20,color:textCol}));
      }
      slide.addText((i+1)+' / '+pages.length,{x:rtl?0.75:10.6,y:6.95,w:2.0,h:0.3,color:mutedCol,fontSize:11,align:rtl?'left':'right',fontFace:rtl?'Cairo':'Calibri'});
    }
    parts.push({blob:await ppt.write({outputType:'blob',compression:true}) as Blob,name:title+'.pptx',detail:'الشرائح '+(start+1)+'–'+end});
  }
  const output=await bundle(parts,title,signal);
  return {...output,detail:pages.length+' شريحة قابلة للتعديل · '+styleSet.label+(parts.length>1?' · '+output.detail:'')};
}

/** Decodes any JPG/PNG/WebP image file into a clean JPEG data URL + pixel dimensions. */
async function decodeImageFile(file: File, signal: AbortSignal): Promise<{ dataUrl: string; width: number; height: number }> {
  signal.throwIfAborted();
  const bitmap = await createImageBitmap(file);
  try {
    const scale = Math.min(1, 2000 / Math.max(bitmap.width, bitmap.height));
    const width = Math.max(1, Math.round(bitmap.width * scale));
    const height = Math.max(1, Math.round(bitmap.height * scale));
    const canvas = document.createElement('canvas');
    canvas.width = width;
    canvas.height = height;
    const ctx = canvas.getContext('2d');
    if (!ctx) throw new Error('المتصفح مقدرش يجهّز الصورة.');
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, width, height);
    ctx.drawImage(bitmap, 0, 0, width, height);
    const dataUrl = canvas.toDataURL('image/jpeg', 0.92);
    canvas.width = canvas.height = 0;
    return { dataUrl, width, height };
  } finally {
    bitmap.close();
  }
}

/** Converts 1–50 JPG/PNG/WebP images into one clean A4 PDF (auto portrait/landscape per image). */
export async function imagesToPdf(files: File[], title: string, signal: AbortSignal, progress: (s: string) => void = () => {}) {
  if (!files.length || files.length > conversionLimits.images.maxFiles) {
    throw new Error(`اختار من صورة واحدة لحد ${conversionLimits.images.maxFiles} صورة.`);
  }
  const { jsPDF } = await import('jspdf');
  let pdf: InstanceType<typeof jsPDF> | null = null;
  for (let i = 0; i < files.length; i++) {
    signal.throwIfAborted();
    progress(`بجهّز صورة ${i + 1} من ${files.length}…`);
    const { dataUrl, width, height } = await decodeImageFile(files[i], signal);
    const landscape = width > height * 1.15;
    const orientation = landscape ? 'landscape' : 'portrait';
    const pw = landscape ? 297 : 210;
    const ph = landscape ? 210 : 297;
    if (!pdf) pdf = new jsPDF({ orientation, unit: 'mm', format: 'a4', compress: true });
    else pdf.addPage('a4', orientation);
    const margin = 8;
    const maxW = pw - margin * 2;
    const maxH = ph - margin * 2;
    const ratio = Math.min(maxW / width, maxH / height);
    const dw = width * ratio;
    const dh = height * ratio;
    pdf.addImage(dataUrl, 'JPEG', (pw - dw) / 2, (ph - dh) / 2, dw, dh, undefined, 'FAST');
  }
  pdf!.setProperties({ title });
  return { blob: pdf!.output('blob'), name: title + '.pdf', detail: `${files.length} ${files.length === 1 ? 'صفحة' : 'صفحات'} من صورك` };
}

/** Converts 1–50 JPG/PNG/WebP images into a clean 16:9 PowerPoint (.pptx) with one image per slide. */
export async function imagesToDeck(files: File[], title: string, signal: AbortSignal, progress: (s: string) => void = () => {}) {
  if (!files.length || files.length > conversionLimits.images.maxFiles) {
    throw new Error(`اختار من صورة واحدة لحد ${conversionLimits.images.maxFiles} صورة.`);
  }
  const { default: PptxGenJS } = await import('pptxgenjs');
  const ppt = new PptxGenJS();
  ppt.layout = 'LAYOUT_WIDE';
  ppt.title = title;
  const sw = 13.333333, sh = 7.5, pad = 0.35;
  for (let i = 0; i < files.length; i++) {
    signal.throwIfAborted();
    progress(`بجهّز شريحة ${i + 1} من ${files.length}…`);
    const { dataUrl, width, height } = await decodeImageFile(files[i], signal);
    const slide = ppt.addSlide();
    slide.background = { color: 'FFFFFF' };
    const ratio = Math.min((sw - pad * 2) / width, (sh - pad * 2) / height);
    const dw = width * ratio;
    const dh = height * ratio;
    slide.addImage({ data: dataUrl, x: (sw - dw) / 2, y: (sh - dh) / 2, w: dw, h: dh });
  }
  const blob = await ppt.write({ outputType: 'blob', compression: true }) as Blob;
  return { blob, name: title + '.pptx', detail: `${files.length} شريحة من صورك` };
}

/** Merges 2–20 PDF files locally into a single PDF using pdf-lib ($0.00 cost). */
export async function mergePdfs(files: File[], title: string, signal: AbortSignal, progress: (s: string) => void = () => {}) {
  if (files.length < 2 || files.length > 20) throw new Error('اختار من ملفين لحد 20 ملف PDF للدمج.');
  const { PDFDocument } = await import('pdf-lib');
  const merged = await PDFDocument.create();
  let totalPages = 0;
  for (let i = 0; i < files.length; i++) {
    signal.throwIfAborted();
    progress(`بدمج ملف ${i + 1} من ${files.length}…`);
    let src: Awaited<ReturnType<typeof PDFDocument.load>>;
    try {
      src = await PDFDocument.load(await files[i].arrayBuffer());
    } catch {
      throw new Error(`مقدرناش نفتح الملف «${files[i].name}» (اتأكد إنه مش محمي بكلمة سر).`);
    }
    const indices = src.getPageIndices();
    const copied = await merged.copyPages(src, indices);
    for (const page of copied) merged.addPage(page);
    totalPages += indices.length;
    if (totalPages > 800) throw new Error('إجمالي الصفحات أكبر من 800 صفحة. ادمج على دفعتين.');
  }
  merged.setTitle(title);
  const bytes = await merged.save();
  return { blob: new Blob([new Uint8Array(bytes)], { type: 'application/pdf' }), name: title + '-merged.pdf', detail: `${files.length} ملفات · ${totalPages} صفحة مدمجة` };
}

/** Extracts selected 1-based pages from a PDF into a clean standalone PDF using pdf-lib ($0.00 cost). */
export async function extractPdfPages(file: File, pages: number[], title: string, signal: AbortSignal, progress: (s: string) => void = () => {}) {
  signal.throwIfAborted();
  progress(`بستخرج ${pages.length} صفحة…`);
  const { PDFDocument } = await import('pdf-lib');
  let src: Awaited<ReturnType<typeof PDFDocument.load>>;
  try {
    src = await PDFDocument.load(await file.arrayBuffer());
  } catch {
    throw new Error('مقدرناش نفتح ملف الـ PDF (اتأكد إنه مش محمي بكلمة سر).');
  }
  const out = await PDFDocument.create();
  const validIndices = pages.map(p => p - 1).filter(i => i >= 0 && i < src.getPageCount());
  if (!validIndices.length) throw new Error('اختار نطاق صفحات صحيح.');
  const copied = await out.copyPages(src, validIndices);
  for (const page of copied) out.addPage(page);
  out.setTitle(title);
  const bytes = await out.save();
  return { blob: new Blob([new Uint8Array(bytes)], { type: 'application/pdf' }), name: `${title}-${pages[0]}-${pages.at(-1)}.pdf`, detail: `تم استخراج ${validIndices.length} صفحة` };
}

export async function pageImages(pdf:PDFDocumentProxy,pages:number[],format:'png'|'jpg',name:string,signal:AbortSignal,progress:(page:number)=>void){
  const {default:Zip}=await import('jszip');
  const zip=new Zip();
  let total=0;
  for(const n of pages){
    signal.throwIfAborted();
    progress(n);
    const page=await pdf.getPage(n);
    const base=page.getViewport({scale:1});
    const viewport=page.getViewport({scale:2000/Math.max(base.width,base.height)});
    const canvas=document.createElement('canvas');
    canvas.width=Math.ceil(viewport.width);
    canvas.height=Math.ceil(viewport.height);
    try{
      await page.render({canvas,canvasContext:canvas.getContext('2d')!,viewport,background:'white'}).promise;
      const blob=await new Promise<Blob>((resolve,reject)=>canvas.toBlob(b=>b?resolve(b):reject(Error('تعذّر حفظ الصورة')),format==='png'?'image/png':'image/jpeg',.94));
      const file=name+'-'+String(n).padStart(3,'0')+'.'+format;
      if(pages.length===1)return {blob,name:file,detail:'صورة واحدة'};
      total+=blob.size;
      if(total>85*1024*1024)throw Error('الصور كبيرة. اختار نطاق أصغر أو JPG.');
      zip.file(file,blob);
    }finally{canvas.width=0;page.cleanup()}
  }
  return {blob:await zip.generateAsync({type:'blob'}),name:name+'-'+format+'.zip',detail:pages.length+' صور'};
}
