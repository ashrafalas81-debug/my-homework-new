import { useState } from 'react';
import { HOMEWORK_LIMITS } from '../../shared/v6Limits';
import { download, extract } from '../files';
import { readFile } from './readFile';
import { Steps } from '../ui/Steps';
import { api } from '../store';

type ReviewItem = {
  requirement: string;
  status: 'met' | 'partial' | 'missing' | 'uncertain';
  evidence: string;
  location: string;
  suggestion: string;
};
const labels = { met: 'متحقق', partial: 'متحقق جزئيًا', missing: 'غير موجود في النص', uncertain: 'تعذّر التحقق' };

export function AssignmentReview({ onEdit }: { onEdit?: (file: File, request: string) => void }) {
  const [step, setStep] = useState(0);
  const [mode, setMode] = useState<'file' | 'text'>();
  const [names, setNames] = useState({ instructions: '', draft: '' });
  const [draftFile, setDraftFile] = useState<File>();
  const [partialBrief, setPartialBrief] = useState(false);
  const [instructions, setInstructions] = useState('');
  const [draft, setDraft] = useState('');
  const [result, setResult] = useState<ReviewItem[] | null>(null);
  const [warnings, setWarnings] = useState<string[]>([]);
  const [busy, setBusy] = useState('');
  const [error, setError] = useState('');
  const [copied, setCopied] = useState(false);

  async function load(file: File, field: 'instructions' | 'draft') {
    setNames(previous => ({ ...previous, [field]: '' }));
    if (field === 'draft') { setDraft(''); setDraftFile(undefined); setWarnings([]); }
    else { setInstructions(''); setPartialBrief(false); }
    setBusy(field === 'instructions' && file.type.startsWith('image/') ? 'بقرا صورة تعليمات الدكتور بالذكاء الاصطناعي…' : 'بقرا الملف…');
    setError(''); setResult(null);
    try {
      if (field === 'instructions') {
        const read = await readFile(file, setBusy);
        if (read.text.length > 6500) throw new Error('النص أطول من حد المراجعة (6500 حرف). عدّل النص تحت واختصره.');
        setNames(previous => ({ ...previous, instructions: file.name }));
        setInstructions(read.text);
        setPartialBrief(read.warnings.length > 0);
        if (read.warnings.length) setError('راجع النص المقروء من التعليمات وعدّل أي سطر ناقص.');
        return;
      }
      const input = await extract(file, 'instructions', false, setBusy, new AbortController().signal, HOMEWORK_LIMITS.pdfPages);
      const clipped = input.text.length > 32000;
      const text = clipped ? input.text.slice(0, 32000) : input.text;
      setNames(previous => ({ ...previous, draft: file.name }));
      setDraftFile(file);
      setDraft(text);
      setWarnings(clipped ? [...input.warnings, `الملف طويل (${input.text.length.toLocaleString('en')} حرف) — هيتم مراجعة أول 32,000 حرف.`] : input.warnings);
    } catch (e) {
      setError((e as Error)?.message || 'مقدرناش نقرا الملف كامل. لو هو سكانر أو ملف طويل، الصق النص المطلوب للمراجعة.');
    } finally { setBusy(''); }
  }

  async function review() {
    if (busy || instructions.trim().length < 3 || draft.trim().length < 10) return;
    setBusy('براجع شروط الدكتور…'); setResult(null); setError(''); setCopied(false);
    try {
      const checked = await api('v6/assignment/review', { instructions: instructions.trim(), draft: draft.trim(), incomplete: warnings.length > 0 || partialBrief });
      setResult(checked.items); setStep(2);
    } catch (e) { setError((e as Error).message); }
    finally { setBusy(''); }
  }

  const reportText = () => (result || []).map((item, i) => [
    `${i + 1}. ${item.requirement} — [${labels[item.status]}]`,
    ...(item.evidence ? [`   الدليل: ${item.evidence}${item.location ? ` (${item.location})` : ''}`] : []),
    ...(item.suggestion ? [`   الاقتراح: ${item.suggestion}`] : []),
  ].join('\n')).join('\n\n');

  const copyReport = async () => {
    try {
      await navigator.clipboard.writeText(reportText());
      setCopied(true);
      setTimeout(() => setCopied(false), 2200);
    } catch {
      setError('مقدرتش أنسخ تلقائيًا. نزّل التقرير Word.');
    }
  };

  const downloadReportDocx = async () => {
    if (!result) return;
    const { Document, Packer, Paragraph, TextRun, HeadingLevel } = await import('docx');
    const children = [
      new Paragraph({ heading: HeadingLevel.HEADING_1, bidirectional: true, children: [new TextRun({ text: 'تقرير مراجعة التسليم قبل الإرسال', font: 'Cairo', bold: true, size: 30, color: '0E7C86', rightToLeft: true })] }),
      new Paragraph({ bidirectional: true, spacing: { after: 180 }, children: [new TextRun({ text: `الملف: ${names.draft || 'مسودة'}`, font: 'Cairo', size: 22, rightToLeft: true })] }),
      ...result.flatMap((item, i) => [
        new Paragraph({ bidirectional: true, spacing: { before: 140, after: 40 }, children: [new TextRun({ text: `${i + 1}. ${item.requirement} — (${labels[item.status]})`, font: 'Cairo', bold: true, size: 23, color: item.status === 'met' ? '15803D' : item.status === 'partial' ? 'B45309' : 'B91C1C', rightToLeft: true })] }),
        ...(item.evidence ? [new Paragraph({ bidirectional: true, spacing: { after: 30 }, children: [new TextRun({ text: `الدليل: ${item.evidence}${item.location ? ` · ${item.location}` : ''}`, font: 'Cairo', size: 20, color: '475569', rightToLeft: true })] })] : []),
        ...(item.suggestion ? [new Paragraph({ bidirectional: true, spacing: { after: 80 }, children: [new TextRun({ text: `المطلوب إضافته: ${item.suggestion}`, font: 'Cairo', size: 21, rightToLeft: true })] })] : []),
      ]),
    ];
    const blob = await Packer.toBlob(new Document({ sections: [{ children }] }));
    download(blob, 'review-report.docx');
  };

  const openInEditor = () => {
    if (!onEdit || !draftFile || !result) return;
    const gaps = result.filter(item => item.status !== 'met');
    const request = gaps.length
      ? 'كمّل النواقص دي حسب تقرير المراجعة:\n' + gaps.map((item, i) => `${i + 1}) ${item.requirement}: ${item.suggestion || 'أضف المطلوب'}`).join('\n')
      : 'راجع النص النهائي واقترح تحسينات لغوية بسيطة.';
    onEdit(draftFile, request.slice(0, 3800));
  };

  function picker(field: 'instructions' | 'draft', label: string) {
    return <label className="upload-btn guided-upload">{label}<input type="file" accept={field === 'draft' ? '.pdf,.docx,.pptx,.txt' : '.pdf,.docx,.txt,.png,.jpg,.jpeg,.webp'} onChange={e => {
      const input = e.currentTarget;
      const file = input.files?.[0];
      try { input.value = ''; } catch {}
      if (file) void load(file, field);
    }} /></label>;
  }

  return <section className="convert-panel guided-panel">
    <Steps titles={['التعليمات', 'شغلك', 'النتيجة']} current={step} />
    {step > 0 && <p className="guided-summary"><bdi>{names.instructions || 'تعليمات مكتوبة'}</bdi> <button type="button" disabled={!!busy} onClick={() => setStep(0)}>تعديل</button></p>}
    <fieldset disabled={!!busy}>
      {step === 0 && <>
        <legend>تعليمات الدكتور</legend>
        <div className="convert-switch">
          <button type="button" aria-pressed={mode === 'file'} onClick={() => { setMode('file'); setError(''); }}>ارفع ملف أو صورة</button>
          <button type="button" aria-pressed={mode === 'text'} onClick={() => { setMode('text'); setError(''); }}>اكتب التعليمات</button>
        </div>
        {mode === 'file' && <>
          {picker('instructions', 'اختار ملف التعليمات أو سكرين شوت (PDF / Word / TXT / صورة)')}
          {names.instructions && <p dir="auto">✅ {names.instructions}</p>}
          {instructions && <label>راجع النص المقروء وعدّله لو محتاج<textarea rows={4} maxLength={6500} dir="auto" value={instructions} onChange={e => setInstructions(e.target.value)} /></label>}
        </>}
        {mode === 'text' && <label>تعليمات الدكتور<textarea rows={4} maxLength={6500} dir="auto" value={instructions} onChange={e => {
          setInstructions(e.target.value); setPartialBrief(false); setNames(old => ({ ...old, instructions: '' }));
        }} /></label>}
        <button type="button" className="primary" disabled={instructions.trim().length < 3 || !mode} onClick={() => setStep(1)}>التالي</button>
      </>}
      {step === 1 && <>
        <legend>ارفع الشغل اللي عملته</legend>
        {picker('draft', 'اختار ملف شغلك')}
        {names.draft && (
          <p className="guided-summary" style={{ justifyContent: 'flex-start', gap: 6 }}>
            <span>✅</span>
            <bdi>{names.draft}</bdi>
            {draftFile && <small style={{ opacity: 0.72 }}>· {(draftFile.size >= 1024 * 1024 ? `${(draftFile.size / (1024 * 1024)).toFixed(1)} ميجا` : `${Math.max(1, Math.round(draftFile.size / 1024))} ك.ب`)} · {draft.length.toLocaleString('en')} حرف</small>}
          </p>
        )}
        <button type="button" className="primary" disabled={draft.trim().length < 10} onClick={() => void review()}>قارن الشغل بالتعليمات</button>
      </>}
    </fieldset>
    {warnings.length > 0 && step > 0 && <p className="convert-note">{warnings.join(' · ')}</p>}
    {busy && <p role="status">{busy}</p>}
    {error && <p className="convert-error" role="alert">{error}</p>}
    {step === 2 && result && <>
      <p className="guided-summary"><bdi>{names.draft}</bdi> <button type="button" onClick={() => setStep(1)}>تغيير الملف</button></p>
      {result.length > 0 && (
        <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', marginBlock: '8px 12px' }}>
          {onEdit && draftFile && result.some(item => item.status !== 'met') && (
            <button type="button" className="primary" onClick={openInEditor}>✏️ افتح الملف في المحرر لتعديل النواقص</button>
          )}
          <button type="button" className="ghost" onClick={() => void copyReport()}>{copied ? '✅ تم النسخ' : '📋 نسخ التقرير'}</button>
          <button type="button" className="ghost" onClick={() => void downloadReportDocx()}>📘 تنزيل التقرير Word (.docx)</button>
        </div>
      )}
      <h2>نتيجة المقارنة</h2>
      {result.length ? <ol className="review-results">{result.map((item, i) => <li key={i}>
        <strong dir="auto">{item.requirement}</strong><span className={'review-status ' + item.status}>{labels[item.status]}</span>
        {item.evidence && <blockquote dir="auto">{item.evidence}{item.location && <small> · {item.location}</small>}</blockquote>}
        {item.suggestion && <p dir="auto">{item.suggestion}</p>}
      </li>)}</ol> : <p>اكتب كل شرط من شروط الدكتور في سطر وجرب تاني.</p>}
    </>}
  </section>;
}
