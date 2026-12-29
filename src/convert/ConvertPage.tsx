import { useMemo, useEffect, useRef, useState } from 'react';
import type { Conversion } from '../routes';
import { download } from '../files';
import { Steps } from '../ui/Steps';
import { pasteRanges, conversionLimits, palettes, type Palette } from './options';
import { convert, formats, outputs, type Format, type Output } from './formats';

const legacy: Record<Conversion, string> = {
  'premium-pdf': 'docx, txt, md', 'pdf-to-word': 'pdf',
  'pdf-to-powerpoint': 'pdf', 'powerpoint-to-file': 'pptx',
};
const formatSize = (bytes: number) =>
  bytes >= 1024 * 1024 ? `${(bytes / (1024 * 1024)).toFixed(1)} ميجا` : `${Math.max(1, Math.round(bytes / 1024))} ك.ب`;

export default function ConvertPage({ initial,tool, generate, go, onEdit }: {initial?:File; tool?: Conversion; generate: boolean; go: (path: string) => void; onEdit?: (file: File) => void }) {
  const [step, setStep] = useState(0);
  const [mode, setMode] = useState<'file' | 'text'>(generate?'text':'file');
  const [file, setFile] = useState<File | null>(initial||null);
  const [imageFiles, setImageFiles] = useState<File[]>([]);
  const [pdfFiles, setPdfFiles] = useState<File[]>([]);
  const [text, setText] = useState('');
  const [format, setFormat] = useState<Format>();
  const [palette, setPalette] = useState<Palette>('white');
  const [first, setFirst] = useState('1');
  const [last, setLast] = useState('');
  const [error, setError] = useState('');
  const [progress, setProgress] = useState('');
  const [result, setResult] = useState<Output>();
  const active = useRef<AbortController | null>(null);
  useEffect(() => () => active.current?.abort(), []);
  const isImages = mode === 'file' && imageFiles.length > 0;
  const isMultiPdf = mode === 'file' && pdfFiles.length >= 2;
  const ext = mode === 'text' ? 'txt' : isImages ? 'jpg' : isMultiPdf ? 'pdf-multi' : file?.name.split('.').pop()?.toLowerCase() || '';
  const words=useMemo(()=>text.trim().split(/\s+/).filter(Boolean).length,[text]);
  const [section,setSection]=useState<number>();
  const [totalPages,setTotalPages]=useState(0);
  useEffect(()=>{
    setTotalPages(0);
    if(ext!=='pdf'||!file)return;
    const job=new AbortController();
    void import('./pdf').then(async m=>{
      const pdf=await m.openPdf(file,job.signal);
      if(!job.signal.aborted)setTotalPages(pdf.document.numPages);
      await pdf.close();
    }).catch(()=>{});
    return ()=>job.abort();
  },[file,ext]);
  const oversized=words>conversionLimits.premium.words||text.length>conversionLimits.premium.characters;
  const ranges=useMemo(()=>oversized?pasteRanges(text):[],[oversized,text]);
  const range=section===undefined?undefined:ranges[section];
  const source=useMemo(()=>range?text.slice(range.start,range.end).trim():text,[range,text]);
  const invalid=oversized&&(!range||source.length>conversionLimits.premium.characters);
  const choosePart=oversized&&<div className="convert-list">
    <small>النص طويل. اختار جزء للتنزيل وارجع لاختيار الجزء التالي بعد حفظه.</small>
    {ranges.map((r,i)=><button type="button" key={i} className="convert-option" aria-pressed={section===i} onClick={()=>{setSection(i);setError('')}}>جزء {i+1} من {ranges.length}</button>)}
  </div>;
  const choices = outputs[ext] || [];
  async function run() {
    if (!format || active.current) return;
    const job = new AbortController();
    active.current = job;
    setError(''); setResult(undefined); setProgress('بجهّز الملف…'); setStep(2);
    try {
      const output = await convert({
        file: mode === 'file' ? file : null, files: isImages ? imageFiles : isMultiPdf ? pdfFiles : undefined, text:source, format, palette,
        first: Number(first), last: last ? Number(last) : undefined,
        signal: job.signal, progress: setProgress,
      });
      job.signal.throwIfAborted();
      if(mode==='text'&&range&&section!==undefined){
        output.name=String(section+1).padStart(3,'0')+'-'+output.name;
        output.detail+=' · الجزء '+(section+1)+' من '+ranges.length;
      }
      setResult(output);
    } catch (e) {
      setError(job.signal.aborted ? 'اتلغى التحويل.' : (e as Error).message);
      setStep(1);
    } finally {
      setProgress('');
      active.current = null;
    }
  }
  return <main className="convert-page guided-page" id="main-content">
    <nav className="convert-nav"><a href="/" onClick={e => { e.preventDefault(); go('/'); }}>الرئيسية</a></nav>
    <header className="convert-heading"><h1>{generate?'Generate File · إنشاء ملف':'حوّل وعدّل ملفاتك'}</h1></header>
    <section className="convert-panel guided-panel">
      {!generate && <Steps titles={['المحتوى', 'الصيغة', 'التنزيل']} current={step} />}
      {!generate && step > 0 && <p className="guided-summary"><bdi>{mode === 'text' ? 'نص مكتوب' : isImages ? `${imageFiles.length} ${imageFiles.length === 1 ? 'صورة' : 'صور'}` : isMultiPdf ? `${pdfFiles.length} ملفات PDF للدمج` : file?.name}</bdi> <button disabled={!!progress} onClick={() => { setStep(0); setError(''); }}>تعديل</button></p>}
      {generate && step!==2 && <>
        <h2>عايز الملف بأي صيغة؟</h2>
        <div className="convert-list">{choices.map(choice=><button type="button" className="convert-option" key={choice} aria-pressed={format===choice} onClick={()=>{setFormat(choice);setError('')}}>
          <strong>{choice==='word-text'?'Word':choice==='pptx'?'PowerPoint':'PDF'}</strong>
          <span>{choice==='pptx'?'شرائح قابلة للتعديل من النص بالترتيب، 200 شريحة لكل جزء':choice==='word-text'?'نص منسّق قابل للتعديل':formats[choice][1]}</span>
        </button>)}</div>
        {(format === 'pdf' || format === 'pptx') && <label>التصميم والألوان<select value={palette} onChange={e => setPalette(e.target.value as Palette)}>
          {Object.entries(palettes).map(([key, value]) => <option key={key} value={key}>{value.label}</option>)}
        </select></label>}
        {format && <>
          <label>الصق المحتوى<textarea rows={9} dir="auto" value={text} onChange={e=>{setText(e.target.value);setSection(undefined)}} /></label>
          <div style={{ display: 'grid', gap: 4, marginBlock: '6px 12px' }}>
            <small>{words} / 100000 كلمة · {text.length} / 800000 حرف</small>
            <small>Word حتى 100 ألف كلمة · PDF كل 200 صفحة · PowerPoint كل 200 شريحة. الأجزاء المتعددة بتتنزّل في ZIP مرتب.</small>
          </div>
          {choosePart}
          <button className="primary" style={{ marginTop: 6 }} disabled={invalid||!words} onClick={run}>إنشاء الملف</button>
        </>}
      </>}
      {!generate && step === 0 && <>
        <h2>ارفع الملف اللي معاك</h2>
        <div className="convert-switch">
          <button aria-pressed={mode === 'file'} onClick={() => { setMode('file'); setError(''); }}>ارفع ملف</button>
          <button aria-pressed={mode === 'text'} onClick={() => { setMode('text'); setError(''); }}>الصق نص</button>
        </div>
        {mode === 'file' ? <>
          <label className="upload-btn guided-upload">اختار ملف أو صور<input type="file" multiple accept=".pdf,.pptx,.docx,.txt,.md,.jpg,.jpeg,.png,.webp" onChange={e => {
            const input = e.currentTarget;
            const list = Array.from(input.files || []);
            try { input.value = ''; } catch {}
            if (!list.length) return;
            const allImages = list.every(f => /\.(jpe?g|png|webp)$/i.test(f.name));
            if (allImages) {
              const merged = [...imageFiles, ...list];
              const totalBytes = merged.reduce((s, f) => s + f.size, 0);
              if (merged.length > conversionLimits.images.maxFiles || totalBytes > conversionLimits.images.bytes) {
                setError(`اختار لحد ${conversionLimits.images.maxFiles} صورة بحجم إجمالي لحد ${conversionLimits.images.bytes / 1048576} ميجا.`);
                return;
              }
              setFile(null); setPdfFiles([]); setImageFiles(merged); setError('');
              return;
            }
            const allPdfs = list.every(f => /\.pdf$/i.test(f.name));
            if (allPdfs && (list.length >= 2 || pdfFiles.length > 0 || (file && /\.pdf$/i.test(file.name)))) {
              const base = pdfFiles.length ? pdfFiles : (file && /\.pdf$/i.test(file.name) ? [file] : []);
              const merged = [...base, ...list];
              const totalBytes = merged.reduce((s, f) => s + f.size, 0);
              if (merged.length > 20 || totalBytes > conversionLimits.pdf.bytes) {
                setError('لدمج PDF اختار لحد 20 ملف بحجم إجمالي لحد 60 ميجا.');
                return;
              }
              setFile(null); setImageFiles([]); setPdfFiles(merged); setError('');
              return;
            }
            const picked = list[0];
            const type = picked.name.split('.').pop()?.toLowerCase() || '';
            const supported = Object.hasOwn(outputs, type);
            const bytes = type === 'pdf' ? conversionLimits.pdf.bytes : conversionLimits.premium.bytes;
            const message = !supported ? 'الصيغ المتاحة PDF وPowerPoint وWord وTXT وMarkdown والصور JPG/PNG/WebP.' : (!picked.size || picked.size > bytes) ? 'اختار ملف فيه محتوى بحجم لحد ' + bytes / 1048576 + ' ميجا.' : '';
            setImageFiles([]); setPdfFiles([]); setFile(message ? null : picked); setFirst('1'); setLast(''); setError(message);
          }} /></label>
          <small>{isImages ? `تم اختيار ${imageFiles.length} ${imageFiles.length === 1 ? 'صورة' : 'صور'} (${formatSize(imageFiles.reduce((s, f) => s + f.size, 0))})` : isMultiPdf ? `تم اختيار ${pdfFiles.length} ملفات PDF للدمج بالترتيب (${formatSize(pdfFiles.reduce((s, f) => s + f.size, 0))})` : file ? <><bdi>{file.name}</bdi> · {formatSize(file.size)}{totalPages > 0 ? ` · ${totalPages} صفحة` : ''}</> : (tool ? 'النوع المقترح ' + legacy[tool] : 'PDF حتى 60 ميجا (ملف واحد أو عدة ملفات للدمج) · صور حتى 50 صورة · PPTX وDOCX وTXT وMD حتى 50 ميجا')}</small>
          {isImages && <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6, marginTop: 6 }}>
            {imageFiles.map((im, idx) => <span key={idx} className="file-chip">🖼️ {im.name.slice(0, 24)} <button type="button" onClick={() => setImageFiles(old => old.filter((_, j) => j !== idx))}>×</button></span>)}
          </div>}
          {isMultiPdf && <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6, marginTop: 6 }}>
            {pdfFiles.map((pf, idx) => <span key={idx} className="file-chip">📄 {idx + 1}. {pf.name.slice(0, 24)} <button type="button" onClick={() => setPdfFiles(old => { const next = old.filter((_, j) => j !== idx); if (next.length === 1) { setFile(next[0]); return []; } return next; })}>×</button></span>)}
          </div>}
        </> : <label>النص<textarea dir="auto" rows={7}  value={text} onChange={e => {setText(e.target.value);setSection(undefined)}} /></label>}
        {mode==='text'&&choosePart}
        <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', marginTop: 8 }}>
          <button className="primary" disabled={mode === 'file' ? (!file && !isImages && !isMultiPdf) : !text.trim()} onClick={() => {
            if(mode==='text'&&invalid){setError('الحد 100000 كلمة أو 800000 حرف.');return}
            setFormat(isMultiPdf ? 'pdf-merge' : undefined); setError(''); setStep(1);
          }}>{isMultiPdf ? '📑 دمج ملفات PDF' : '🔄 تحويل لصيغة تانية'}</button>
          {mode === 'file' && file && onEdit && (
            <button type="button" className="ghost" onClick={() => onEdit(file)}>✏️ تعديل نصي مع حفظ التصميم</button>
          )}
        </div>
      </>}
      {!generate && step === 1 && <>
        <h2>تحوّله لإيه؟</h2>
        {mode==='text'&&choosePart}
        {totalPages>0&&<p>{totalPages} صفحة{file ? ` · ${formatSize(file.size)}` : ''} · التحويل على دفعات تلقائية للملفات الكبيرة.</p>}
        {totalPages>500&&<div className="convert-list">
          <small>اختار نطاق للتنزيل، وبعد حفظه ارجع للنطاق التالي.</small>
          {Array.from({length:Math.ceil(totalPages/500)},(_,i)=>{
            const a=String(i*500+1),b=String(Math.min(totalPages,(i+1)*500));
            return <button className="convert-option" key={i} aria-pressed={first===a&&last===b} onClick={()=>{setFirst(a);setLast(b);setError('')}}>من {a} إلى {b}</button>
          })}
        </div>}
        <div className="convert-list">{choices.map(choice =>
          <button className="convert-option" key={choice} aria-pressed={format === choice} onClick={() => { setFormat(choice); setError(''); }}>
            <strong>{formats[choice][0]}</strong><span>{choice==='pptx'&&['txt','md'].includes(ext)?'شرائح نصية قابلة للتعديل بألوان من اختيارك':isImages&&choice==='pdf'?'دمج الصور في ملف PDF واحد بجودة عالية':formats[choice][1]}</span>
          </button>
        )}</div>
        {(format === 'pdf' && !isImages || (format === 'pptx' && ['txt', 'md'].includes(ext))) && <label>التصميم والألوان<select value={palette} onChange={e => setPalette(e.target.value as Palette)}>
          {Object.entries(palettes).map(([key, value]) => <option key={key} value={key}>{value.label}</option>)}
        </select></label>}
        {(ext === 'pdf' || (ext==='pptx' && (format==='png'||format==='jpg'))) && format && !['pdf-rotate', 'pdf-number'].includes(format) && <details className="cover-box" open={format === 'pdf-extract' || format === 'pdf-remove'}>
          <summary>{format === 'pdf-remove' ? 'اختار الصفحات اللي عايز تحذفها' : 'اختيار صفحات محددة'}</summary>
          <p>الحد {ext==='pptx'?'٣٠٠ شريحة محليًا للعروض البسيطة':'٥٠٠ صفحة في المرة مع تقسيم تلقائي'}.</p>
          <div className="convert-fields">
            <label>من صفحة<input type="number" min={1} value={first} onChange={e => setFirst(e.target.value)} /></label>
            <label>إلى صفحة<input type="number" min={1} value={last} onChange={e => setLast(e.target.value)} /></label>
          </div>
        </details>}
        <button className="primary" disabled={!format||(mode==="text"&&invalid)||(totalPages>500&& !last && Number(first)<=totalPages-500)} onClick={() => void run()}>حوّل الملف</button>
      </>}
      {step === 2 && (result ? <>
        <h2>الملف جاهز</h2>
        <p><bdi>{result.name}</bdi> · {result.detail} · {formatSize(result.blob.size)}</p>
        <button className="primary" onClick={() => download(result.blob, result.name)}>نزّل الملف</button>
        {onEdit && /\.(pdf|docx|pptx|txt|md)$/i.test(result.name) && format !== 'word-image' && !(format === 'pptx' && ext === 'pdf') && (
          <button className="ghost" onClick={() => onEdit(new File([result.blob], result.name, { type: result.blob.type }))}>✏️ عدّل الناتج نصيًا</button>
        )}
        <button className="ghost" onClick={() => { setError(''); setStep(1); }}>{range||totalPages>500?'اختار الجزء التالي أو صيغة تانية':'اختار صيغة تانية'}</button>
      </> : <div className="convert-progress"><p role="status">{progress}</p><button className="ghost" onClick={() => active.current?.abort()}>إلغاء</button></div>)}
      {error && <p className="convert-error" role="alert">{error}</p>}
    </section>
  </main>;
}
