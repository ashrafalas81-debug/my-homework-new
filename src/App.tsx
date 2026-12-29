import Agent,{type Seed} from './Agent';
import Extras from './Extras';
import { CloudBackup } from './v6/CloudBackup';
import { BriefAudio } from './v6/BriefAudio';
import { Steps } from './ui/Steps';
import { HOMEWORK_LIMITS } from '../shared/v6Limits';
import { lazy, Suspense, useCallback, useEffect, useLayoutEffect, useRef, useState, type MouseEvent } from 'react';
import type { AcademicSection } from '../shared/model';
import { cited } from '../shared/model';
import { download, filename } from './files';
import { api } from './store';
import { deleteProject, listProjects, saveProject } from './v6/db';
import { researchPdf, researchWord } from './v6/docExport';
import { applyStyle, handleMessage, redraw, referenceList, researchImageQuery, runDeck, runResearch, themeOf, wordsIn, type Ctx } from './v6/engine';
import { DEFAULT_STYLE, FONT_PAIRS, PALETTES, blankSlide, type SlideData } from './v6/templates';
import { projectReferences, researchReview } from './v6/researchReview';
import { readFile, toJpeg, type ReadResult } from './v6/readFile';
import { exportFile, FILE_LABELS } from './v6/exportFile';
import { ImagePicker, type PickedImage } from './v6/ImagePicker';
import { curatedVisuals, planetNames, planetPortrait } from './v6/curatedVisuals';
import { AssignmentReview } from './v6/AssignmentReview';
import { visualPlan } from './v6/visualPlan';
import { DEFAULT_DOC_STYLE, DEFAULT_FORMAT, DOC_THEMES, parts, sectionLabel, type DocFormat, type DocStyle, type DocTheme } from './v6/docDesign';
import { loadProfile, saveProfile } from './v6/profile';
import { exportDeckPdf, exportPptx, slideDocument, W, H } from './v6/slides';
import type { DeckOptions, Figure, Kind, Msg, ResearchOptions, ResearchOutputFormat, V6Project } from './v6/types';

import { readView, viewPath, type View } from './routes';

const FileEditor = lazy(() => import('./edit/FileEditor'));
const ConvertPage = lazy(() => import('./convert/ConvertPage'));

function follow(event: MouseEvent<HTMLAnchorElement>, action: () => void) {
  if (event.button !== 0 || event.metaKey || event.ctrlKey || event.shiftKey || event.altKey) return;
  event.preventDefault();
  action();
}

const uid = () => crypto.randomUUID();
const now = () => new Date().toISOString();

/* ═════════════════════════ Project store ═════════════════════════ */

function useProjects() {
  const ref = useRef(new Map<string, V6Project>());
  const [, setTick] = useState(0);
  const [saveError, setSaveError] = useState('');
  const [loaded, setLoaded] = useState(false);
  const dirty = useRef(new Set<string>());
  const timer = useRef(0);
  const rerender = useCallback(() => setTick(t => t + 1), []);
  useEffect(() => {
    navigator.storage?.persist?.().catch(() => {});
    listProjects().then(list => {
      list.forEach(p => {
        if (p.status === 'working') {
          p.status = 'error'; p.progress = '';
          p.messages = [...p.messages, { id: uid(), role: 'assistant', content: 'الشغل وقف لما الصفحة اتقفلت. اللي اتعمل قبل كده محفوظ — دوس "كمّل" وأنا أكمّل من مكان ما وقفت.', at: now(), tone: 'error', files: ['resume'] }];
        }
        if (!ref.current.has(p.id)) ref.current.set(p.id, p);
      });
      rerender();
    }).catch(() => setSaveError('المتصفح ده مش سامح بحفظ الملفات (ممكن تكون في وضع التصفح الخفي).')).finally(() => setLoaded(true));
  }, [rerender]);
  /** Writes every changed project now. */
  const flush = useCallback(() => {
    clearTimeout(timer.current); timer.current = 0;
    const ids = [...dirty.current]; dirty.current.clear();
    for (const id of ids) {
      const p = ref.current.get(id);
      if (p) saveProject(p).then(() => setSaveError('')).catch(e => {
        dirty.current.add(id);
        setSaveError(/quota/i.test(String((e as Error)?.name || e)) ? 'مساحة التخزين على الجهاز مليانة — امسح مشاريع قديمة عشان الجديد يتحفظ.' : 'مقدرتش أحفظ آخر تعديل على الجهاز. نزّل ملفاتك احتياطي.');
      });
    }
  }, []);
  // Throttled (not debounced): a long run that updates constantly still gets saved every second.
  const persist = useCallback((id: string) => {
    dirty.current.add(id);
    if (!timer.current) timer.current = window.setTimeout(flush, 1000);
  }, [flush]);
  useEffect(() => {
    const hide = () => { if (document.visibilityState === 'hidden') flush(); };
    document.addEventListener('visibilitychange', hide);
    window.addEventListener('pagehide', flush);
    return () => { document.removeEventListener('visibilitychange', hide); window.removeEventListener('pagehide', flush); };
  }, [flush]);
  const update = useCallback((id: string, fn: (p: V6Project) => void) => {
    const p = ref.current.get(id);
    if (!p) return;
    const before = p.messages.length + '|' + p.status;
    fn(p);
    p.updatedAt = now();
    ref.current.set(id, { ...p });
    // A new chat message or status change is a milestone: save it right away. Progress ticks are throttled.
    if (before !== p.messages.length + '|' + p.status) { dirty.current.add(id); flush(); } else persist(id);
    rerender();
  }, [persist, flush, rerender]);
  const add = useCallback((p: V6Project) => { ref.current.set(p.id, p); dirty.current.add(p.id); flush(); rerender(); }, [flush, rerender]);
  const remove = useCallback((id: string) => { ref.current.delete(id); dirty.current.delete(id); deleteProject(id).catch(() => {}); rerender(); }, [rerender]);
  return { map: ref.current, update, add, remove, saveError, loaded };
}

/* ═════════════════════════ App ═════════════════════════ */

export default function App() {
  const store = useProjects();
  const [seed,setSeed]=useState<Seed|File|{file:File;request:string}>();
  const [deckOrigin, setDeckOrigin] = useState<string>();
  const [view, setLocation] = useState(() => readView(window.location.pathname));
  const go = useCallback((path: string) => {
    if (location.pathname !== path) history.pushState(null, '', path);
    setLocation(readView(path));
    window.scrollTo(0, 0);
  }, []);
  useEffect(()=>{if(view.name==='home')setSeed(undefined)},[view.name])
  const setView = useCallback((next: View) => go(viewPath(next)), [go]);
  useEffect(() => {
    const pop = () => setLocation(readView(location.pathname));
    window.addEventListener('popstate', pop);
    return () => window.removeEventListener('popstate', pop);
  }, []);
  useEffect(() => {
    const name = view.name === 'form' ? PATHS.find(path => path.kind === view.kind)?.title
      : view.name === 'edit' ? 'عدّل ملفك' : view.name === 'generate' ? 'إنشاء ملف'
      : view.name === 'convert' ? 'تحويل الملفات' : view.name === 'review' ? 'راجع شغلي' : view.name === 'files' ? 'ملفاتي' : undefined;
    document.title = name ? `${name} | Homework Studio` : 'My Homework Studio';
  }, [view]);
  const jobs = useRef(new Map<string, AbortController>());

  const ctxFor = useCallback((id: string, signal: AbortSignal): Ctx => ({
    get: () => store.map.get(id)!,
    update: fn => store.update(id, fn),
    say: (content, tone, files) => store.update(id, p => { p.messages = [...p.messages, { id: uid(), role: 'assistant', content, at: now(), tone, ...(files?.length ? { files } : {}) }]; }),
    progress: text => store.update(id, p => { p.progress = text; }),
    signal,
  }), [store]);

  const run = useCallback(async (id: string, job: (ctx: Ctx) => Promise<void>) => {
    if (jobs.current.has(id)) return;
    const ac = new AbortController();
    jobs.current.set(id, ac);
    const ctx = ctxFor(id, ac.signal);
    store.update(id, p => { p.status = 'working'; });
    try { await job(ctx); store.update(id, p => { if (p.status !== 'error') p.lastError = ''; }); }
    catch (e) {
      if ((e as Error).name === 'AbortError') ctx.say('اتوقف بناءً على طلبك. اكتب "كمّل" لو عاوز تكمّل.', 'error');
      else ctx.say((e as Error).message || 'حصلت مشكلة. جرّب تاني.', 'error');
      store.update(id, p => { p.status = 'error'; p.progress = ''; p.lastError = (e as Error).message; });
    } finally {
      jobs.current.delete(id);
      store.update(id, p => { if (p.status === 'working') p.status = 'ready'; p.progress = ''; });
    }
  }, [ctxFor, store]);

  const start = (p: V6Project) => {
    store.add(p);
    setView({ name: 'project', id: p.id });
    run(p.id, p.kind === 'deck' ? runDeck : runResearch);
  };

  const launchDeckFromResearch = (src: V6Project, mode: 'premium' | 'standard' = 'premium') => {
    const sections = (src.sections || []).filter(Boolean) as AcademicSection[];
    if (!sections.length) {
      setDeckOrigin(src.id);
      setView({ name: 'form', kind: 'deck' });
      return;
    }
    const content = sections.map(s => `## ${s.heading}\n` + [
      ...s.paragraphs.map(x => x.text + (x.sourceIds.length ? ' [' + x.sourceIds.join(', ') + ']' : '')),
      ...s.tables.map(t => [t.title, t.headers.join(' | '), ...t.rows.map(row => row.join(' | '))].join('\n')),
    ].join('\n')).join('\n\n').slice(0, HOMEWORK_LIMITS.deckContent);
    const carriedImages = [
      ...sections.flatMap(s => (s as any).figure?.data ? [{ title: ((s as any).figure.caption || s.heading).slice(0, 90), src: (s as any).figure.data, credit: (s as any).figure.credit || '' }] : []),
      ...(src.studentFigures || []).filter(f => f?.data).map(f => ({ title: (f.caption || src.title).slice(0, 90), src: f.data, credit: f.credit || '' })),
    ].filter((im, idx, arr) => arr.findIndex(x => x.src === im.src) === idx).slice(0, HOMEWORK_LIMITS.deckImages);
    const docTheme = src.docStyle?.theme || 'modern';
    const deckStyleMap: Record<string, DeckOptions['style']> = {
      white: 'white', clinical: 'clinical', academic: 'academic', elegant: 'emerald', modern: 'modern',
    };
    const slides = src.ro?.deckSlides || Math.min(HOMEWORK_LIMITS.deckSlides, Math.max(10, Math.round((src.ro?.pages || 8) * 1.4)));
    const p = newProject('deck', src.title);
    p.dk = {
      topic: src.title,
      content,
      slides,
      language: src.ro?.language || 'English',
      style: deckStyleMap[docTheme] || 'modern',
      imagery: 'mixed',
      notes: true,
      audience: 'Physical therapy and medical students',
      withSources: false,
      premium: mode === 'premium',
      hybrid: mode === 'standard',
      webImages: mode === 'premium',
      ...(carriedImages.length ? { images: carriedImages } : {}),
    };
    p.sources = src.sources || [];
    p.coverInfo = {
      presenter: src.cover.student || '',
      institution: [src.cover.university, src.cover.faculty, src.cover.professor].filter(Boolean).join(' · '),
      date: src.cover.date || new Date().toLocaleDateString((src.ro?.language === 'Arabic') ? 'ar-EG' : 'en-GB', { month: 'long', year: 'numeric' }),
      ...(src.logo ? { logo: src.logo } : {}),
    };
    if (src.logo) p.logo = src.logo;
    p.style = { ...DEFAULT_STYLE };
    p.messages = [{ id: uid(), role: 'user', at: now(), content: `عرض PowerPoint (${mode === 'premium' ? 'بريميوم بالصور' : 'عادي وسريع'}) من بحث: **${src.title}** · ${slides} شريحة` }];
    start(p);
  };

  const project = view.name === 'project' ? store.map.get(view.id) : undefined;

  return (
    <div className="app" dir="rtl">
      <div hidden={view.name!=='home'}><Agent advanced={s=>{setSeed(s);setDeckOrigin(undefined);go(s instanceof File?'/convert':s.kind==='deck'?'/powerpoint':'/research')}} go={path=>{setDeckOrigin(undefined);go(path)}} projects={store.map} stop={id=>jobs.current.get(id)?.abort()} change={(id,t)=>{
store.update(id,p=>{p.messages=[...p.messages,{id:uid(),role:'user',content:t,at:now()}]})
void run(id,async ctx=>{await handleMessage(ctx,t,null,[])})
}} start={p=>{store.add(p);void run(p.id,p.kind==='deck'?runDeck:runResearch)}} create={newProject}/></div>
      {view.name === 'files' && <SavedFiles projects={[...store.map.values()].sort((a, b) => b.updatedAt.localeCompare(a.updatedAt))} go={go} remove={store.remove} saveError={store.saveError} restore={list => list.forEach(p => {
        const existing = store.map.get(p.id);
        if (!existing) store.add(p);
        else if (JSON.stringify(existing) !== JSON.stringify(p)) store.add({ ...p, id: uid() });
      })} />}
      {view.name === 'edit' && <Suspense fallback={<main className="convert-page">بفتح المحرر…</main>}><FileEditor seed={seed instanceof File ? { file: seed, request: '' } : seed && 'file' in seed ? seed : undefined} onConvert={f => { setSeed(f); go('/convert'); }} back={() => go('/')} /></Suspense>}
      {view.name === 'review' && <main className="convert-page review-page">
        <nav className="convert-nav"><a href="/" onClick={event => follow(event, () => go('/'))}>الرئيسية</a></nav>
        <header className="convert-heading"><h1>راجع شغلي قبل التسليم</h1><p>قارن المسودة بتعليمات الدكتور واعرف إيه اللي ناقص.</p></header>
        <AssignmentReview onEdit={(file, request) => { setSeed({ file, request }); go('/edit'); }} />
      </main>}
      {(view.name === 'convert' || view.name === 'generate') && <Suspense fallback={<main className="convert-page" role="status">بفتح أداة التحويل…</main>}><ConvertPage initial={seed instanceof File?seed:undefined} tool={view.name === 'convert' ? view.tool : undefined} generate={view.name === 'generate'} go={go} onEdit={f => { setSeed(f); go('/edit'); }} /></Suspense>}
      {(view.name === 'missing' || (view.name === 'project' && !project)) && <main className="convert-page">
        {view.name === 'project' && !store.loaded ? <p role="status">بفتح المشروع…</p> : <>
          <h1>{view.name === 'project' ? 'المشروع مش موجود على الجهاز ده' : 'الصفحة مش موجودة'}</h1>
          <a href="/" onClick={event => follow(event, () => go('/'))}>ارجع للرئيسية</a>
        </>}
      </main>}
      {view.name === 'form' && (view.kind === 'deck'
        ? <DeckForm initial={seed&&!(seed instanceof File)&&!('file' in seed)&&seed.kind==="deck"?seed:undefined} originId={deckOrigin} back={() => deckOrigin ? setView({ name: 'project', id: deckOrigin }) : setView({ name: 'home' })} research={[...store.map.values()].filter(p => p.kind !== 'deck' && p.sections?.some(Boolean))} start={start} />
        : <ResearchForm initial={seed&&!(seed instanceof File)&&!('file' in seed)&&seed.kind==='research'?seed:undefined} key="research" back={() => go('/')} start={start} />)}
      {project && <Workspace key={project.id} p={project} back={() => setView({ name: 'home' })}
        busy={project.status === 'working'}
        stop={() => jobs.current.get(project.id)?.abort()}
        send={(text, selected, attachments) => {
          store.update(project.id, p => { p.messages = [...p.messages, { id: uid(), role: 'user', content: text, at: now(), ...(attachments.length ? { attachments: attachments.map(a => a.name) } : {}) }]; });
          run(project.id, async ctx => {
            try { await handleMessage(ctx, text, selected, attachments); }
            catch (error) {
              if (ctx.signal.aborted || project.kind === 'deck') throw error;
              const reason = (error as Error).message;
              ctx.update(q => { q.lastError = reason; q.status = 'error'; });
              ctx.say('التعديل ما اكتملش. المسودة السابقة موجودة. ' + reason, 'error');
            }
          });
        }}
        act={job => run(project.id, job)}
        toDeck={mode => launchDeckFromResearch(project, mode)}
        openDeckForm={() => { setDeckOrigin(project.id); setView({ name: 'form', kind: 'deck' }); }} />}
    </div>
  );
}

/* ═════════════════════════ Home ═════════════════════════ */

const PATHS: { kind: Kind; icon: string; title: string; desc: string; tags: string[] }[] = [
  { kind: 'research', icon: '📚', title: 'بحث علمي أو Assignment', desc: 'بحث كامل بمراجع حقيقية متأكد منها من PubMed، بعدد الصفحات اللي تحدده.', tags: ['مراجع موثّقة', 'APA · Vancouver · Harvard', 'PDF + Word + PPTX'] },
  { kind: 'deck', icon: '🎞️', title: 'عرض PowerPoint', desc: 'عرض متصمم شريحة شريحة برسومات وأيقونات وصور طبية حقيقية.', tags: ['تصميم احترافي', 'ملاحظات المتحدث', 'PPTX + PDF'] },
];

const KIND_LABEL: Record<string, string> = { deck: 'عرض PowerPoint', research: 'بحث' };
function when(iso: string) {
  const d = new Date(iso), days = Math.floor((Date.now() - d.getTime()) / 864e5);
  if (days < 1) return 'النهارده ' + d.toLocaleTimeString('ar-EG', { hour: 'numeric', minute: '2-digit' });
  if (days < 2) return 'امبارح';
  return d.toLocaleDateString('ar-EG', { day: 'numeric', month: 'short' });
}
function backup(projects: V6Project[]) {
  const blob = new Blob([JSON.stringify({ app: 'homework-studio', version: 6, projects })], { type: 'application/json' });
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = `my-homework-backup-${new Date().toISOString().slice(0, 10)}.json`; a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 5000);
}
async function readBackup(f: File): Promise<V6Project[]> {
  const j = JSON.parse(await f.text());
  const list = Array.isArray(j?.projects) ? j.projects : [];
  const ok = list.filter((p: any) => p && typeof p.id === 'string' && ['research', 'deck'].includes(p.kind) && Array.isArray(p.messages) && typeof p.title === 'string');
  if (!ok.length) throw new Error('الملف ده مش نسخة احتياطية من الأداة.');
  return ok.map((p: V6Project) => ({ ...p, status: p.status === 'working' ? 'error' : p.status, progress: '' }));
}

function SavedFiles({ projects, go, remove, saveError, restore }: {
  projects: V6Project[]; go: (route: string) => void; remove: (id: string) => void; saveError: string; restore: (list: V6Project[]) => void;
}) {
  return (<main className="convert-page studio-saved" id="main-content">
    <nav className="convert-nav"><a href="/" onClick={event => follow(event, () => go('/'))}>الرئيسية</a></nav>
    <header className="convert-heading"><h1>ملفاتي</h1><p>المشاريع المحفوظة على الجهاز ده.</p></header>
    {!projects.length && <p className="convert-panel">لسه مفيش مشاريع محفوظة.</p>}
      {saveError && <p className="save-warn">⚠️ {saveError}</p>}
      {projects.length > 0 && (
        <section className="recent">
          <h2>ملفاتي <small>محفوظة على الجهاز ده</small></h2>
          {projects.map(p => (
            <div key={p.id} className="recent-item">
              <a href={viewPath({ name: 'project', id: p.id })} onClick={event => follow(event, () => go(viewPath({ name: 'project', id: p.id })))}>
                <span>{p.kind === 'deck' ? '🎞️' : '📚'}</span>
                <span className="r-title"><bdi dir="auto">{p.title}</bdi><small>{KIND_LABEL[p.kind]} · {when(p.updatedAt)}</small></span>
                <span className={'pill ' + p.status}>{p.status === 'ready' ? 'جاهز' : p.status === 'working' ? 'شغال' : 'محتاج يكمل'}</span>
              </a>
              <button className="icon-btn" aria-label="حذف" onClick={() => { if (confirm('تمسح المشروع ده نهائيًا؟')) remove(p.id); }}>🗑</button>
            </div>
          ))}
        </section>
      )}
      <CloudBackup projects={projects} restore={restore} />
      <section className="backup">
        {projects.length > 0 && typeof navigator.canShare === 'function' && <button onClick={async () => {
          const file = new File([JSON.stringify({ app: 'homework-studio', version: 6, projects })], 'Homework-backup.json', { type: 'application/json' });
          if (!navigator.canShare({ files: [file] })) return backup(projects);
          try { await navigator.share({ files: [file] }); }
          catch (error) { if ((error as Error).name !== 'AbortError') backup(projects); }
        }}>شارك نسخة من ملفاتي أو احفظها على Drive</button>}
        {projects.length > 0 && <button onClick={() => backup(projects)}>💾 نزّل نسخة احتياطية من ملفاتي</button>}
        <label>📂 رجّع نسخة احتياطية<input type="file" accept="application/json,.json" hidden onChange={async e => {
          const f = e.target.files?.[0]; e.target.value = '';
          if (!f) return;
          try { const list = await readBackup(f); restore(list); toast(`رجعت ${list.length} ملف ✅`); } catch (err) { alert((err as Error).message || 'الملف ده مش سليم.'); }
        }} /></label>
        <small>الملفات بتتحفظ على الموبايل ده بس. لو هتغيّر الموبايل أو تمسح بيانات المتصفح، نزّل نسخة احتياطية الأول.</small>
      </section>
      <footer className="foot">Medical Intelligence Academy</footer>
    </main>
  );
}

/* ═════════════════════════ Form controls ═════════════════════════ */

function Chips<T extends string | number>({ value, options, onChange }: { value: T; options: [T, string, string?][]; onChange: (v: T) => void }) {
  return <div className="chips">{options.map(([v, label, hint]) => <button type="button" key={String(v)} className={v === value ? 'on' : ''} onClick={() => onChange(v)}>{label}{hint && <small>{hint}</small>}</button>)}</div>;
}
function Multi({ value, options, onChange }: { value: string[]; options: [string, string][]; onChange: (v: string[]) => void }) {
  return <div className="chips">{options.map(([v, label]) => <button type="button" key={v} className={value.includes(v) ? 'on' : ''} onClick={() => onChange(value.includes(v) ? value.filter(x => x !== v) : [...value, v])}>{value.includes(v) ? '✓ ' : ''}{label}</button>)}</div>;
}
function Field({ label, hint, children }: { label: string; hint?: string; children: React.ReactNode }) {
  return <div className="field"><label>{label}{hint && <small>{hint}</small>}</label>{children}</div>;
}
function Stepper({ value, min, max, onChange, unit }: { value: number; min: number; max: number; onChange: (n: number) => void; unit: string }) {
  return (
    <div className="stepper">
      <button type="button" aria-label="تقليل" onClick={() => onChange(Math.max(min, value - 1))}>−</button>
      <div className="stepper-val">
        <input
          type="number"
          inputMode="numeric"
          min={min}
          max={max}
          value={value}
          aria-label={unit}
          onChange={e => {
            const v = Math.round(Number(e.target.value));
            if (Number.isFinite(v)) onChange(Math.max(min, Math.min(max, v)));
          }}
        />
        <small>{unit}</small>
      </div>
      <button type="button" aria-label="زيادة" onClick={() => onChange(Math.min(max, value + 1))}>+</button>
    </div>
  );
}

function useUpload() {
  const [state, setState] = useState<(ReadResult & { id: string; busy: string; size?: number })[]>([]);
  const [error, setError] = useState('');
  const controllers = useRef(new Map<string, AbortController>());
  useEffect(() => () => controllers.current.forEach(controller => controller.abort()), []);
  const add = async (files: FileList | null) => {
    if (!files?.length || controllers.current.size) return;
    setError('');
    if (state.length + files.length > HOMEWORK_LIMITS.attachments) {
      setError(`مسموح بـ ${HOMEWORK_LIMITS.attachments} ملفات للمشروع. اختار الملفات المرتبطة بالمطلوب.`);
      return;
    }
    const batch = Array.from(files, file => {
      const id = uid();
      const controller = new AbortController();
      controllers.current.set(id, controller);
      return { file, id, controller };
    });
    setState(s => [...s, ...batch.map(({ file, id }) => ({ id, name: file.name, size: file.size, text: '', warnings: [], busy: 'بقرا الملف…' }))]);
    for (const { file, id, controller } of batch) {
      try {
        const result = await readFile(file, busy => setState(s => s.map(x => x.id === id ? { ...x, busy } : x)), controller.signal);
        setState(s => s.map(x => x.id === id ? { ...result, id, size: file.size, busy: '' } : x));
      } catch (e) {
        if (!controller.signal.aborted) {
          setState(s => s.filter(x => x.id !== id));
          setError('مقدرتش أقرا ' + file.name + ': ' + (e as Error).message);
        }
      } finally {
        controllers.current.delete(id);
      }
    }
  };
  const remove = (id: string) => {
    controllers.current.get(id)?.abort();
    setError('');
    setState(s => s.filter(x => x.id !== id));
  };
  return { files: state, add, remove, error, clearError: () => setError(''), text: state.map(x => `--- ${x.name} ---\n${x.text}`).join('\n\n'), busy: state.some(x => x.busy) };
}

function fmtSize(bytes?: number) {
  if (!bytes) return '';
  return bytes >= 1024 * 1024 ? `${(bytes / (1024 * 1024)).toFixed(1)} ميجا` : `${Math.max(1, Math.round(bytes / 1024))} ك.ب`;
}

function Upload({ u, label }: { u: ReturnType<typeof useUpload>; label: string }) {
  return (
    <div className="upload">
      <label className="upload-btn">📎 {label}<input type="file" multiple disabled={u.busy} accept=".pdf,.docx,.pptx,.txt,.md,.jpg,.jpeg,.png,.webp" onChange={e => { u.add(e.target.files); e.target.value = ''; }} /></label>
      {u.files.map(f => <span key={f.id} className="file-chip">{f.busy ? '⏳ ' : '📄 '}<bdi>{f.name}</bdi>{f.size ? <small> · {fmtSize(f.size)}</small> : null}{f.busy && <small> {f.busy}</small>}<button type="button" onClick={() => u.remove(f.id)}>×</button></span>)}
      {u.error && <p className="convert-error" role="alert" style={{ marginTop: 6 }}>{u.error}</p>}
      {u.files.flatMap(f => f.warnings.map((warning, i) => <p key={f.id + i} role="status">{f.name} — {warning}</p>))}
    </div>
  );
}

function confirmFileWarnings(files: ReadResult[]) {
  const warnings = files.flatMap(file => file.warnings.map(warning => `${file.name} — ${warning}`));
  return !warnings.length || confirm(warnings.join('\n') + '\n\nتكمل بالنص اللي اتقرا؟');
}

function FormShell({ title, icon, back, children, submit, disabled, cta }: { title: string; icon: string; back: () => void; children: React.ReactNode; submit: () => void; disabled: boolean; cta: string }) {
  return (
    <main className="form-page">
      <header className="bar"><button className="back" onClick={back}>→ رجوع</button><h1>{icon} {title}</h1></header>
      <form onSubmit={e => { e.preventDefault(); if (!disabled) submit(); }}>
        {children}
        <div className="submit-bar guided-submit"><button className="primary big" disabled={disabled}>{cta}</button></div>
      </form>
    </main>
  );
}

const blankCover = { student: '', university: '', faculty: '', course: '', professor: '', date: '' };

function newProject(kind: Kind, title: string): V6Project {
  return { id: uid(), kind, title, createdAt: now(), updatedAt: now(), status: 'working', progress: 'ببدأ…', messages: [], sources: [], cover: { ...blankCover } };
}

/* ═════════════════════════ Research / Lab form ═════════════════════════ */

const RESEARCH_OUTPUT_OPTIONS: { id: ResearchOutputFormat; label: string; hint: string }[] = [
  { id: 'premium_pdf', label: '✨ PDF بريميوم', hint: 'تصميم كامل + صور + رسومات' },
  { id: 'classic_pdf', label: '📄 PDF عادي', hint: 'نص خفيف ومباشر' },
  { id: 'word', label: '📘 Word بريميوم', hint: 'غلاف + فهرس + صور + صناديق' },
  { id: 'word_plain', label: '📝 Word عادي', hint: 'ملف Word بسيط للتعديل السريع' },
  { id: 'pptx_premium', label: '🎞️ PowerPoint بريميوم', hint: 'شرائح بصور وملاحظات متحدث' },
  { id: 'pptx_standard', label: '📊 PowerPoint عادي', hint: 'شرائح سريعة واقتصادية' },
];

function ResearchForm({ initial, back, start }: {initial?:Seed; back: () => void; start: (p: V6Project) => void }) {
  const [o, setO] = useState<ResearchOptions>({
    path: 'research', topic: initial?.title||'', sourceMode: 'scientific', pages: initial?.n||8, language: initial?.lang||'English', level: 'Undergraduate (years 3–5)',
    citationStyle: 'APA', minRefs: 10, recentYears: 10, extras: ['abstract', 'tables', 'diagrams'], instructions: initial?.notes||'',
    outputs: ['premium_pdf', 'word'],
    webImages: true,
    deckSlides: Math.min(HOMEWORK_LIMITS.deckSlides, Math.max(10, (initial?.n || 8) + 4)),
  });
  const [intake, setIntake] = useState<string[]>([]);
  const [message, setMessage] = useState('');
  const [briefReply, setBriefReply] = useState<{ summary: string; question: string }>();
  const [briefError, setBriefError] = useState('');
  const [briefBusy, setBriefBusy] = useState(false);
  const [step, setStep] = useState(0);
  const [docTheme, setDocTheme] = useState<DocTheme>('modern');
  const [photos, setPhotos] = useState<Figure[]>([]);
  const [photoBusy, setPhotoBusy] = useState(false);
  const [photoError, setPhotoError] = useState('');
  const [aiSlots, setAiSlots] = useState<{ query: string; label: string; placement: string }[]>([]);
  const [slotsBusy, setSlotsBusy] = useState(false);
  const [slotsFor, setSlotsFor] = useState('');
  const [gallery, setGallery] = useState<string | false>(false);
  const [gallerySlotTitle, setGallerySlotTitle] = useState('');
  async function addPhotos(files: File[], taggedCaption?: string) {
    if (!files.length) return;
    if (photos.length + files.length > 8 || files.some(file => !/^image\/(jpeg|png|webp)$/.test(file.type) || file.size > 1_500_000)) {
      setPhotoError('اختار لحد ٨ صور JPG أو PNG أو WebP، كل صورة لحد ١٫٥ ميجا.');
      return;
    }
    setPhotoBusy(true); setPhotoError('');
    try {
      const added = await Promise.all(files.map(async file => {
        const image = await createImageBitmap(file);
        const canvas = document.createElement('canvas');
        try {
          const scale = Math.min(1, 1400 / Math.max(image.width, image.height));
          canvas.width = Math.max(1, Math.round(image.width * scale));
          canvas.height = Math.max(1, Math.round(image.height * scale));
          const context = canvas.getContext('2d')!;
          context.fillStyle = '#fff';
          context.fillRect(0, 0, canvas.width, canvas.height);
          context.drawImage(image, 0, 0, canvas.width, canvas.height);
          return { data: canvas.toDataURL('image/jpeg', 0.88), caption: (taggedCaption || file.name.replace(/\.[^.]+$/, '')).slice(0, 150), credit: '', width: canvas.width, height: canvas.height };
        } finally { image.close(); }
      }));
      setPhotos(old => [...old, ...added]);
    } catch { setPhotoError('في صورة مقدرناش نفتحها. جرّب ملف صورة تاني.'); }
    finally { setPhotoBusy(false); }
  }
  const [cover, setCover] = useState(() => {
    const prof = loadProfile();
    return { ...blankCover, student: prof.student, university: prof.university, faculty: prof.faculty, course: prof.course, professor: prof.professor };
  });
  const [logo, setLogo] = useState<string | undefined>(() => loadProfile().logo);
  const [rememberProfile, setRememberProfile] = useState(true);
  const [coverImage, setCoverImage] = useState<string>();
  const [coverBusy, setCoverBusy] = useState(false);
  const [audioBusy, setAudioBusy] = useState(false);
  const [conversation, setConversation] = useState<Msg[]>([]);
  const [reviewed, setReviewed] = useState<string>();
  const [headings, setHeadings] = useState('');
  const u = useUpload();
  const set = <K extends keyof ResearchOptions>(k: K, v: ResearchOptions[K]) => setO(x => ({ ...x, [k]: v }));
  const extracted = u.files.map(file => file.text).filter(Boolean).join('\n\n');
  const sourceKey = u.files.map(file => file.id + ':' + file.text).join('\n');
  const hasReview = extracted.trim().length > 0;
  const [review, setReview] = useState<{ key: string; text: string }>();
  const brief = review?.key === sourceKey ? review.text : extracted;
  const outputs: ResearchOutputFormat[] = o.outputs?.length ? o.outputs : ['premium_pdf', 'word'];
  const wantsDeck = outputs.includes('pptx_premium') || outputs.includes('pptx_standard');
  const toggleOutput = (id: ResearchOutputFormat) => {
    setO(prev => {
      const cur = prev.outputs?.length ? prev.outputs : ['premium_pdf', 'word'] as ResearchOutputFormat[];
      const has = cur.includes(id);
      if (has && cur.length === 1) return prev; // Keep at least one selected output.
      return { ...prev, outputs: has ? cur.filter(x => x !== id) : [...cur, id] };
    });
  };
  const fetchSlots = async () => {
    const topic = o.topic.trim();
    if (topic.length < 3) return;
    setSlotsBusy(true);
    try {
      const r = await api('v6/deck/image-suggestions', {
        topic: topic.slice(0, 350),
        content: [o.instructions, brief, headings].filter(Boolean).join('\n').slice(0, 6000),
        language: o.language,
      }, AbortSignal.timeout(20000));
      setAiSlots(r.suggestions || []);
      setSlotsFor(topic);
    } catch { /* non-blocking: student can still use direct Google links or upload */ }
    finally { setSlotsBusy(false); }
  };
  useEffect(() => {
    if (step === 1 && o.topic.trim().length >= 3 && slotsFor !== o.topic.trim() && !slotsBusy) {
      void fetchSlots();
    }
  }, [step, o.topic]);
  const requestBrief = async (initial = false) => {
    const request = message.trim();
    if ((!initial && !request) || request.length > 4000 || intake.length >= 8 || briefBusy || u.busy) return;
    const next = initial ? ['لخّص المطلوب من الإعدادات وتعليمات الدكتور، واقترح ترتيب البحث قبل التنفيذ.'] : [...intake, request];
    const document = [o.instructions, brief].filter(Boolean).join('\n\n');
    if (document.length > HOMEWORK_LIMITS.instructions) { setBriefError('التعليمات أطول من الحد المتاح. اختار الأجزاء المطلوبة.'); return; }
    setBriefBusy(true); setBriefError('');
    try {
      const { instructions: _instructions, ...settings } = o;
      const result = await api('v6/research/brief', { messages: next, document, settings }, AbortSignal.timeout(25_000));
      setIntake(next); setMessage('');
      setBriefReply(result);
      setConversation(old => [...old, ...(!initial ? [{ id: uid(), role: 'user' as const, at: now(), content: request }] : []),
        { id: uid(), role: 'assistant', at: now(), content: [result.summary, result.question].filter(Boolean).join('\n\n') }]);
      if (!initial) setO(old => ({
        ...old, pages: result.pages ?? old.pages,
        language: result.language ?? old.language, assignment: result.assignment ?? old.assignment,
        citationStyle: result.citationStyle ?? old.citationStyle, sourceMode: result.sourceMode ?? old.sourceMode,
        conclusionPoints: result.conclusionPoints ?? old.conclusionPoints,
      }));
      if (result.requiredHeadings.length && (!initial || !headings.trim())) setHeadings(result.requiredHeadings.join('\n'));
    } catch (error) {
      setBriefError((error as Error).name === 'TimeoutError' ? 'مراجعة الشات أخدت وقت أطول من المتوقع. تقدر تنفّذ البحث مباشرة أو تعيد المحاولة.' : (error as Error).message);
    }
    finally { setBriefBusy(false); }
  };

  const submit = () => {
    const instructions = [o.instructions, brief, ...intake.slice(1)].filter(Boolean).join('\n\n');
    const requiredHeadings = headings.split(/\r?\n/).map(line => line.trim()).filter(Boolean);
    if (requiredHeadings.length > HOMEWORK_LIMITS.researchSections || requiredHeadings.some(line => line.length > 200) || new Set(requiredHeadings).size !== requiredHeadings.length) {
      alert(`اكتب لحد ${HOMEWORK_LIMITS.researchSections} عنوان مختلف، كل عنوان في سطر وبحد أقصى ٢٠٠ حرف.`);
      return;
    }
    if (instructions.length > HOMEWORK_LIMITS.instructions) {
      alert(`اختار الأجزاء المطلوبة بس. الحد ${HOMEWORK_LIMITS.instructions.toLocaleString('en')} حرف للتعليمات والمرفقات.`);
      return;
    }
    if (!confirmFileWarnings(u.files)) return;
    const p = newProject('research', o.topic);
    p.ro = { ...o, outputs, instructions, ...(requiredHeadings.length ? { requiredHeadings } : {}) };
    p.cover = cover;
    if (logo) p.logo = logo;
    if (rememberProfile && (cover.student || cover.university || cover.faculty || cover.professor || logo)) {
      saveProfile({ student: cover.student, university: cover.university, faculty: cover.faculty, course: cover.course, professor: cover.professor, logo });
    }
    p.coverImage = coverImage ?? null; p.docFormat = { ...DEFAULT_FORMAT, referencesPage: true };
    p.docStyle = { ...DEFAULT_DOC_STYLE, theme: docTheme };
    if (photos.length) p.studentFigures = photos;
    const outLabels = outputs.map(id => RESEARCH_OUTPUT_OPTIONS.find(x => x.id === id)?.label || id).join(' + ');
    p.messages = [{ id: uid(), role: 'user', at: now(), content: `بحث: **${o.topic}**\n${o.pages} صفحة · ${o.language === 'Arabic' ? 'عربي' : 'English'} · ${o.sourceMode === 'none' ? 'بدون مراجع' : `${o.citationStyle} · ${o.minRefs}+ مرجع`}\nالصيغ: ${outLabels}` }];
    p.messages.push(...conversation);
    start(p);
  };
  const baseTopicQuery = researchImageQuery(o.topic, '');
  return (<>
    <FormShell title="بحث أو Assignment" icon="📚" back={step > 0 ? () => setStep(step - 1) : back}
      submit={() => {
        if (step === 0) { setStep(1); }
        else if (step === 1) {
          setStep(2); setConversation([]); setBriefReply(undefined); setBriefError('');
          void requestBrief(true);
        } else {
          submit();
        }
      }}
      disabled={(step === 2 && !!message.trim()) || o.topic.trim().length < 3 || u.busy || briefBusy || photoBusy || coverBusy || audioBusy || (step === 0 && hasReview && reviewed !== sourceKey) || (step === 2 && !briefReply && !briefError)}
      cta={step === 0 ? 'التالي: الإعدادات والصيغ والصور' : step === 1 ? 'التالي: راجع ونفّذ' : 'نفّذ الآن'}>
      <Steps titles={['المطلوب والتعليمات', 'الإعدادات والصور', 'المراجعة والتنفيذ']} current={step} />
      {step > 0 && <p className="guided-summary"><bdi>{o.topic}</bdi> <button type="button" onClick={() => setStep(0)}>تعديل</button></p>}

      {step === 0 && <>
        <Field label="عنوان البحث أو الـ Assignment" hint="اكتب العنوان اللي هيظهر على الغلاف (وهنجيبلك صور طبية مطابقة ليه)">
          <textarea rows={2} value={o.topic} onChange={e => set('topic', e.target.value)} placeholder="مثال: Myofascial Trigger Point: Pathophysiology and Physiotherapy Management" autoFocus />
        </Field>
        <Field label="نوع التسليم">
          <Chips value={o.assignment ? 'assignment' : 'research'} onChange={v => setO(prev => ({ ...prev, assignment: v === 'assignment', extras: v === 'assignment' ? prev.extras.filter(extra => extra !== 'abstract') : prev.extras }))} options={[[ 'research', 'بحث علمي' ], [ 'assignment', 'Assignment' ]]} />
        </Field>
        <Field label="تعليمات الدكتور (اختياري)" hint="ارفع ملف/صورة التعليمات، أو سجّل فويس، أو اكتبها هنا.">
          <Upload u={u} label="ارفع ملف أو صورة التعليمات" />
          <textarea rows={3} value={o.instructions} onChange={e => set('instructions', e.target.value)} placeholder="أي شروط أو محاور مطلوبة من الدكتور…" />
          <BriefAudio onBusy={setAudioBusy} onText={value => setO(old => ({ ...old, instructions: [old.instructions, value].filter(Boolean).join('\n\n') }))} />
        </Field>
        {hasReview && <Field label="النص المقروء من ملف التعليمات" hint="راجع النص وعدّل أي جزء اتقرا غلط قبل ما نكمّل.">
          <textarea rows={6} dir="auto" value={brief} onChange={event => { setReview({ key: sourceKey, text: event.target.value }); setReviewed(undefined); }} />
          <label className="toggle"><input type="checkbox" checked={reviewed === sourceKey} onChange={event => setReviewed(event.target.checked ? sourceKey : undefined)} /> راجعت النص وهو المطلوب للتسليم</label>
        </Field>}
        <details className="cover-box" style={{ marginTop: 6 }}>
          <summary>🩺 قوالب طبية جاهزة (اختياري: Case Study · SOAP Note · Seminar)</summary>
          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', marginTop: 8 }}>
            <button type="button" className="ghost" style={{ padding: '6px 10px', fontSize: 13 }} onClick={() => {
              setO(prev => ({ ...prev, assignment: true, pages: 6, instructions: 'Write a structured clinical Case Study: patient history, subjective/objective examination, clinical reasoning, differential diagnosis, evidence-based rehabilitation plan, and outcome measures.' }));
              setHeadings('Patient Profile & Chief Complaint\nClinical Examination & Findings\nClinical Reasoning & Diagnosis\nEvidence-Based Intervention Plan\nOutcome Measures & Prognosis');
            }}>🩺 Case Study إكلينيكي</button>
            <button type="button" className="ghost" style={{ padding: '6px 10px', fontSize: 13 }} onClick={() => {
              setO(prev => ({ ...prev, assignment: true, pages: 4, instructions: 'Format as a professional Physiotherapy SOAP Note (Subjective, Objective, Assessment, Plan) with SMART goals and progression criteria.' }));
              setHeadings('Subjective (S)\nObjective (O)\nAssessment (A)\nPlan & SMART Goals (P)');
            }}>📋 SOAP Note علاج طبيعي</button>
            <button type="button" className="ghost" style={{ padding: '6px 10px', fontSize: 13 }} onClick={() => {
              setO(prev => ({ ...prev, assignment: false, pages: 12, extras: ['abstract', 'tables', 'diagrams'], instructions: 'Comprehensive academic seminar review with latest clinical guidelines, tables comparing protocols, and clear take-home recommendations.' }));
              setHeadings('');
            }}>🎓 Seminar أكاديمي</button>
          </div>
        </details>
      </>}

      {step === 1 && <>
        <Field label="عايز تستلم شغلك بأي صيغة؟ (تقدر تختار أكتر من واحدة)" hint="كل الأدوات مدمجة هنا: PDF، Word، وPowerPoint مباشرة من نفس البحث">
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(175px, 1fr))', gap: 8 }}>
            {RESEARCH_OUTPUT_OPTIONS.map(opt => {
              const on = outputs.includes(opt.id);
              return (
                <button key={opt.id} type="button" onClick={() => toggleOutput(opt.id)}
                  className={'style-card' + (on ? ' on' : '')}
                  style={{ textAlign: 'start', padding: '10px 12px', gap: 2, borderColor: on ? 'var(--brand)' : undefined, background: on ? '#ecf8f6' : undefined }}>
                  <strong style={{ fontSize: 13.5 }}>{on ? '✓ ' : ''}{opt.label}</strong>
                  <small style={{ opacity: 0.78, fontSize: 11.5 }}>{opt.hint}</small>
                </button>
              );
            })}
          </div>
          {wantsDeck && <div style={{ marginTop: 10 }}>
            <Field label="عدد شرائح الـ PowerPoint" hint="هيتبني من نفس محتوى ومراجع وصور البحث">
              <Stepper value={o.deckSlides || 14} min={5} max={HOMEWORK_LIMITS.deckSlides} onChange={v => set('deckSlides', v)} unit="شريحة" />
            </Field>
          </div>}
        </Field>

        <div className="row2">
          <Field label="عدد الصفحات" hint="شامل الغلاف والفهرس والمراجع (حتى 100 صفحة)"><Stepper value={o.pages} min={3} max={HOMEWORK_LIMITS.researchPages} onChange={v => set('pages', v)} unit="صفحة" /></Field>
          <Field label="اللغة"><Chips value={o.language} onChange={v => set('language', v)} options={[['English', 'English'], ['Arabic', 'العربية']]} /></Field>
        </div>

        <Field label="تصميم ولون البحث">
          <div className="doc-themes">{(Object.keys(DOC_THEMES) as DocTheme[]).map(k => {
            const t = DOC_THEMES[k];
            return <button type="button" key={k} className={docTheme === k ? 'on' : ''} onClick={() => setDocTheme(k)}>
              <span className="mini" style={{ background: t.cover, border: t.cover === '#FFFFFF' ? '1px solid #cbd5e1' : undefined }}><i style={{ background: t.accent }} /><em style={{ fontFamily: t.heading, color: t.coverInk }}>Aa</em></span>{t.name}</button>;
          })}</div>
        </Field>

        <details className="cover-box" style={{ marginBlock: 8 }}>
          <summary>🎓 بيانات صفحة الغلاف ولوجو الكلية ({cover.student || cover.university ? 'محفوظة جاهزة ✓' : 'اختياري'})</summary>
          <div className="grid2" style={{ marginTop: 10 }}>
            {([['student', 'اسم الطالب أو أسماء الجروب (بينهم فاصلة)'], ['university', 'الجامعة'], ['faculty', 'الكلية'], ['course', 'المادة'], ['professor', 'اسم الدكتور']] as const).map(([k, l]) =>
              <input key={k} placeholder={l} value={cover[k]} onChange={e => setCover(c => ({ ...c, [k]: e.target.value }))} />)}
          </div>
          <div style={{ marginTop: 8 }}>
            <LogoInput value={logo} onChange={setLogo} />
            <label className="toggle small" style={{ justifyContent: 'flex-start', textAlign: 'start' }}><input type="checkbox" checked={rememberProfile} onChange={e => setRememberProfile(e.target.checked)} /> 💾 احفظ بياناتي ولوجو الكلية لكل بحث وعرض جاي</label>
          </div>
        </details>

        <details className="cover-box" style={{ marginBlock: 8 }}>
          <summary>⚙️ إعدادات أكاديمية متقدمة (المستوى · المراجع · العناوين الإلزامية)</summary>
          <div style={{ display: 'grid', gap: 12, marginTop: 10 }}>
            <Field label="المستوى الدراسي">
              <Chips value={o.level} onChange={v => set('level', v)} options={[['Undergraduate (years 1–2)', 'سنة أولى/تانية'], ['Undergraduate (years 3–5)', 'سنين متقدمة'], ['Internship / postgraduate', 'امتياز / دراسات عليا']]} />
            </Field>

            <Field label="نوع المصادر">
              <Chips value={o.sourceMode} onChange={v => set('sourceMode', v)} options={[['scientific', 'علمية محكّمة', 'PubMed · Europe PMC'], ['general', 'بحث عام', 'OpenAlex'], ['none', 'بدون مراجع', 'معرفة أساسية']]} />
            </Field>
            {o.sourceMode !== 'none' && <>
              <Field label="نظام المراجع"><Chips value={o.citationStyle} onChange={v => set('citationStyle', v)} options={[['APA', 'APA 7', '(Smith, 2024)'], ['Vancouver', 'Vancouver', '[1] بالترتيب'], ['Harvard', 'Harvard', 'Harvard style']]} /></Field>
              <div className="row2">
                <Field label="أقل عدد مراجع"><Chips value={o.minRefs} onChange={v => set('minRefs', v)} options={[[5, '5'], [10, '10'], [15, '15'], [20, '20']]} /></Field>
                <Field label="حداثة المراجع"><Chips value={o.recentYears} onChange={v => set('recentYears', v)} options={[[5, 'آخر 5 سنين'], [10, 'آخر 10'], [0, 'أي وقت']]} /></Field>
              </div>
            </>}

            <Field label="إضافات داخل البحث">
              <Multi value={o.extras} onChange={v => set('extras', v)} options={[['abstract', 'Abstract'], ['tables', 'جداول'], ['diagrams', 'رسومات توضيحية متنوعة']]} />
            </Field>

            <div className="row2">
              <Field label="العناوين الإلزامية (اختياري)" hint="سطر لكل عنوان بالترتيب المطلوب">
                <textarea rows={2} dir="auto" value={headings} onChange={event => setHeadings(event.target.value)} placeholder="سيبها فاضية لو عايزني أقترحها" />
              </Field>
              <Field label="عدد نقاط الخاتمة" hint="٠ = تلقائي">
                <Stepper value={o.conclusionPoints || 0} min={0} max={8} onChange={v => set('conclusionPoints', v)} unit="نقطة" />
              </Field>
            </div>
          </div>
        </details>

        <Field label="صور البحث والغلاف (ذكية ومرتبطة بعنوان البحث)" hint="الذكاء الاصطناعي بيحط صور طبية تلقائياً، وكمان بيرشّحلك عناوين تفتحها على Google Images أو المكتبة وترفعها فوراً.">
          <label className="toggle" style={{ justifyContent: 'flex-start', textAlign: 'start' }}><input type="checkbox" checked={o.webImages !== false} onChange={e => set('webImages', e.target.checked)} /> ✨ أضف صور طبية موثّقة تلقائياً جوه البحث (NIH Open-i + Wikimedia)</label>
          <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', marginBlock: 8 }}>
            <label className="upload-btn guided-upload">📤 ارفع صور البحث (حتى 8)<input type="file" accept="image/jpeg,image/png,image/webp" multiple disabled={photoBusy} onChange={e => {
              void addPhotos(Array.from(e.currentTarget.files || [])); e.currentTarget.value = '';
            }} /></label>
            <label className="ghost" style={{ padding: '7px 12px', fontSize: 13, cursor: 'pointer' }}>🖼️ صورة الغلاف (اختياري)<input type="file" hidden accept="image/jpeg,image/png,image/webp" disabled={coverBusy} onChange={async e => {
              const file = e.currentTarget.files?.[0]; e.currentTarget.value = ''; if (!file) return;
              setCoverBusy(true); setPhotoError('');
              try {
                if (file.size > 5_000_000) throw new Error('اختار صورة للغلاف بحجم لحد ٥ ميجا.');
                setCoverImage(await toJpeg(file));
              } catch (err) { setPhotoError((err as Error).message); }
              finally { setCoverBusy(false); }
            }} /></label>
            <a className="ghost" dir="ltr" style={{ padding: '7px 12px', fontSize: 13, textDecoration: 'none' }} target="_blank" rel="noopener noreferrer" href={`https://www.google.com/search?udm=2&q=${encodeURIComponent(baseTopicQuery + ' anatomy diagram')}`}>🌐 Google Images: {baseTopicQuery}</a>
            <button type="button" className="ghost" style={{ padding: '7px 12px', fontSize: 13 }} disabled={slotsBusy} onClick={() => void fetchSlots()}>{slotsBusy ? '⏳ برشّح عناوين الصور…' : '✨ جدّد ترشيحات الصور'}</button>
          </div>
          {aiSlots.length > 0 && (
            <div style={{ display: 'grid', gap: 8, marginBottom: 10 }}>
              {aiSlots.map((slot, idx) => {
                const matched = photos.find(item => item.caption.toLowerCase() === slot.query.toLowerCase());
                return (
                  <div key={idx} className="style-card" style={{ textAlign: 'start', gap: 6, padding: '10px 12px' }}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
                      <strong>{idx + 1}. {slot.label}</strong>
                      <small style={{ color: 'var(--brand)', fontWeight: 700 }}>{slot.placement}</small>
                    </div>
                    <div dir="ltr" style={{ fontSize: 12.5, opacity: 0.78, fontFamily: 'monospace' }}>🔍 {slot.query}</div>
                    <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', marginTop: 2 }}>
                      <a className="ghost" style={{ padding: '5px 10px', fontSize: 12.5, textDecoration: 'none' }} target="_blank" rel="noopener noreferrer" href={`https://www.google.com/search?udm=2&q=${encodeURIComponent(slot.query)}`}>🌐 افتح Google Images</a>
                      <button type="button" className="ghost" style={{ padding: '5px 10px', fontSize: 12.5 }} onClick={() => { setGallerySlotTitle(slot.query); setGallery(slot.query); }}>📚 اختار من المكتبة</button>
                      <label className="upload-btn" style={{ padding: '5px 10px', fontSize: 12.5, margin: 0 }}>📤 ارفع الصورة هنا<input type="file" accept="image/jpeg,image/png,image/webp" disabled={photoBusy}
                        onChange={e => { const list = Array.from(e.currentTarget.files || []); if (list.length) void addPhotos([list[0]], slot.query); e.currentTarget.value = ''; }} /></label>
                      {matched && <span style={{ fontSize: 12, color: 'var(--brand)', fontWeight: 700, alignSelf: 'center' }}>✅ تم الربط</span>}
                    </div>
                  </div>
                );
              })}
            </div>
          )}
          {photoError && <p role="alert">{photoError}</p>}
          {coverImage && <div className="style-card" style={{ marginBottom: 8 }}><small>صورة الغلاف:</small><img className="guided-photo" src={coverImage} alt="معاينة الغلاف" /><button type="button" className="ghost" onClick={() => setCoverImage(undefined)}>إزالة صورة الغلاف</button></div>}
          {photos.length > 0 && <div className="grid2">{photos.map((photo, i) => <div className="style-card" key={i}>
            <img className="guided-photo" src={photo.data} alt={photo.caption} />
            <input aria-label="وصف الصورة" maxLength={150} value={photo.caption} onChange={e => setPhotos(old => old.map((item, index) => index === i ? { ...item, caption: e.target.value } : item))} />
            <button type="button" className="ghost" onClick={() => setPhotos(old => old.filter((_, index) => index !== i))}>إزالة الصورة</button>
          </div>)}</div>}
        </Field>
      </>}

      {step === 2 && <>
        <h2>راجع الخطة قبل ما أنفّذ</h2>
        <div className="style-card" style={{ textAlign: 'start', gap: 6, padding: '12px 14px', marginBottom: 10 }}>
          <strong dir="auto">{o.topic}</strong>
          <small>{o.pages} صفحة · {o.language === 'Arabic' ? 'العربية' : 'English'} · {o.sourceMode === 'none' ? 'بدون مراجع' : `${o.citationStyle} (${o.minRefs}+ مرجع)`} · {photos.length} صورة مرفوعة{o.webImages !== false ? ' + صور تلقائية من NIH/Wikimedia' : ''}</small>
          <small>الصيغ المطلوبة: {outputs.map(id => RESEARCH_OUTPUT_OPTIONS.find(x => x.id === id)?.label || id).join(' · ')}</small>
        </div>
        {conversation.map(item => <p key={item.id} className={item.role === 'assistant' ? 'guided-summary' : 'cover-box'} dir="auto" style={{ whiteSpace: 'pre-wrap' }}>{item.content}</p>)}
        {briefBusy && <p role="status">براجع العنوان والتعليمات والإعدادات…</p>}
        {briefError && <p role="alert">{briefError}</p>}
        {!briefReply && !briefBusy && <button type="button" className="ghost" onClick={() => void requestBrief(true)}>أعد مراجعة المطلوب</button>}
        {(briefReply || briefError) && <>
          <label>عايز تعدّل حاجة قبل البدء؟<textarea rows={2} value={message} maxLength={4000} onChange={e => setMessage(e.target.value)} placeholder="مثال: زوّد محور عن العلاج الطبيعي أو خليها 10 صفحات" /></label>
          <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
            <button type="button" className="ghost" disabled={!message.trim() || briefBusy || intake.length >= 8} onClick={() => void requestBrief()}>ابعت التعديل للشات</button>
            <button type="button" className="ghost" onClick={() => setStep(1)}>ارجع للإعدادات والصور</button>
          </div>
          {briefError && message.trim() && <button type="button" className="ghost" onClick={() => {
            setO(old => ({ ...old, instructions: [old.instructions, message.trim()].filter(Boolean).join('\n\n') }));
            setConversation(old => [...old, { id: uid(), role: 'user', at: now(), content: message.trim() }]);
            setMessage(''); setStep(1);
          }}>احفظ التعديل وراجع الإعدادات يدويًا</button>}
        </>}
      </>}
    </FormShell>
    {gallery && <ImagePicker topic={o.topic} title={gallerySlotTitle ? `صورة لـ: ${gallerySlotTitle}` : 'صور البحث (NIH + Wikimedia)'} query={String(gallery).slice(0, 110)} allowNone={false}
      close={() => { setGallery(false); setGallerySlotTitle(''); }} onPick={image => {
        if (!image) return;
        if (photos.length >= 8) { setPhotoError('الحد ٨ صور للبحث.'); return; }
        setPhotos(old => [...old, { data: image.data, caption: (gallerySlotTitle || image.title || 'صورة طبية').slice(0, 150), credit: image.credit, width: image.width, height: image.height }]);
      }} />}
  </>);
}

/* ═════════════════════════ Deck form ═════════════════════════ */

const STYLES: { v: DeckOptions['style']; name: string; colors: string[] }[] = [
  { v: 'white', name: 'أبيض صافي', colors: ['#FFFFFF', '#0E7C86', '#2563EB'] },
  { v: 'clinical', name: 'طبي فاتح', colors: ['#F7FAFC', '#0E7C86', '#3AAFA9'] },
  { v: 'modern', name: 'أزرق تعليمي', colors: ['#141D41', '#77EBD5', '#FDCE87'] },
  { v: 'emerald', name: 'زمردي فخم', colors: ['#071A17', '#2DD4BF', '#F59E0B'] },
  { v: 'slate', name: 'رمادي تنفيذي', colors: ['#0F172A', '#38BDF8', '#818CF8'] },
  { v: 'bold', name: 'أسود وأصفر', colors: ['#111111', '#FFD23F', '#FFED94'] },
];

function DeckForm({ initial,back, start, research, originId }: {initial?:Seed; originId?: string; back: () => void; start: (p: V6Project) => void; research: V6Project[] }) {
  const [step, setStep] = useState(0);
  const [src, setSrc] = useState<'topic' | 'file' | 'text' | 'research'>(initial ? (initial.notes.length>40?'text':'topic') : research.length ? 'research' : 'topic');
  const [rid, setRid] = useState(research.find(r => r.id === originId)?.id || research[0]?.id || '');
  const [text, setText] = useState(initial?.notes||'');
  const [o, setO] = useState<DeckOptions>({ topic: initial?.title||'', content: '', slides: initial?.n||12, language: initial?.lang||research.find(r => r.id === originId)?.ro?.language || 'English', style: 'modern', imagery: 'mixed', notes: true, audience: 'Physical therapy and medical students', withSources: true, premium: true, hybrid: false, webImages: true });
  const origin = research.find(r => r.id === originId);
  const savedProf = loadProfile();
  const [who, setWho] = useState({ presenter: origin?.cover.student || savedProf.student || '', institution: origin?.cover.university || [savedProf.university, savedProf.faculty].filter(Boolean).join(' — ') || '' });
  const [logo, setLogo] = useState<string | undefined>(() => origin?.logo || savedProf.logo);
  const [rememberProfile, setRememberProfile] = useState(true);
  const u = useUpload();
  const set = <K extends keyof DeckOptions>(k: K, v: DeckOptions[K]) => setO(x => ({ ...x, [k]: v }));
  const fromResearch = research.find(r => r.id === rid);
  const [uploaded, setUploaded] = useState<{ title: string; src: string; credit?: string }[]>([]);
  const [checked, setChecked] = useState<Record<string, boolean>>({});
  const [imageError, setImageError] = useState('');
  const [gallery, setGallery] = useState<string | false>(false);
  const [gallerySlotTitle, setGallerySlotTitle] = useState('');
  const [imageBusy, setImageBusy] = useState(false);
  const [aiSlots, setAiSlots] = useState<{ query: string; label: string; placement: string }[]>([]);
  const [slotsBusy, setSlotsBusy] = useState(false);
  const [slotsFor, setSlotsFor] = useState('');
  const query = o.topic || fromResearch?.title || text.slice(0, 240);
  const fetchSlots = async () => {
    const contentText = src === 'research' && fromResearch
      ? (fromResearch.sections || []).filter(Boolean).map(s => s!.heading).join('\n')
      : src === 'file' ? u.text.slice(0, 6000) : src === 'text' ? text.slice(0, 6000) : '';
    if (!query.trim() && !contentText.trim()) return;
    setSlotsBusy(true);
    try {
      const r = await api('v6/deck/image-suggestions', { topic: query.slice(0, 350), content: contentText, slides: o.slides, language: o.language }, AbortSignal.timeout(20000));
      setAiSlots(r.suggestions || []);
      setSlotsFor(query);
    } catch { /* non-blocking: student can still upload or search manually */ }
    finally { setSlotsBusy(false); }
  };
  useEffect(() => {
    if (step === 1 && query.trim().length > 2 && slotsFor !== query && !slotsBusy) {
      void fetchSlots();
    }
  }, [step, query]);
  const suggested = [
    ...curatedVisuals(query),
    ...planetNames.filter(name => new RegExp('\\b' + name + '\\b', 'i').test(query) || /solar system|النظام الشمسي/i.test(query))
      .flatMap(name => planetPortrait(name + ': Planet Portrait') || []),
  ].map(({ title, full, credit }) => ({ title, src: full, credit }));
  const loadImages = async (files: File[], taggedTitle?: string) => {
    setImageError('');
    if (files.length + uploaded.length > HOMEWORK_LIMITS.deckImages || files.some(f => !/^image\/(jpeg|png|webp)$/.test(f.type) || f.size > 1_500_000)) {
      setImageError(`الحد ${HOMEWORK_LIMITS.deckImages} صور JPG أو PNG أو WebP، لحد ١٫٥ ميجا للصورة.`);
      return;
    }
    setImageBusy(true);
    try {
      const images = await Promise.all(files.map(async f => {
        const src = await new Promise<string>((resolve, reject) => {
          const reader = new FileReader();
          reader.onload = () => resolve(String(reader.result));
          reader.onerror = reject;
          reader.readAsDataURL(f);
        });
        const image = new Image();
        image.src = src;
        await image.decode();
        return { title: (taggedTitle || f.name.replace(/\.[^.]+$/, '') || 'صورة مرفوعة').slice(0, 90), src };
      }));
      setUploaded(old => [...old, ...images.filter(item => !old.some(existing => existing.src === item.src))]);
      // Auto-select uploaded photos so the agent immediately uses them across matching slides.
      setChecked(old => {
        const next = { ...old };
        for (const item of images) next[item.src] = true;
        return next;
      });
    } catch { setImageError('في صورة مقدرناش نفتحها. جرّب ملف صورة سليم.'); }
    finally { setImageBusy(false); }
  };
  const chosenImages = [...uploaded, ...suggested].filter(image => checked[image.src]);

  const ready = src === 'research' ? !!fromResearch : src === 'file' ? u.files.length > 0 && !u.busy : src === 'text' ? text.trim().length > 40 : o.topic.trim().length > 2;
  const submit = () => {
    if (chosenImages.length > HOMEWORK_LIMITS.deckImages) { setImageError(`اختار ${HOMEWORK_LIMITS.deckImages} صور بحد أقصى.`); return; }
    if (chosenImages.some(image => !image.title.trim())) { setImageError('اكتب وصف لكل صورة اخترتها.'); return; }
    let content = '', topic = o.topic, sources = [] as V6Project['sources'];
    if (src === 'research' && fromResearch) {
      topic = fromResearch.title;
      content = (fromResearch.sections || []).filter(Boolean).map(s => `## ${s!.heading}\n` + [...s!.paragraphs.map(x => x.text + (x.sourceIds.length ? ' [' + x.sourceIds.join(', ') + ']' : '')), ...s!.tables.map(t => [t.title, t.headers.join(' | '), ...t.rows.map(row => row.join(' | '))].join('\n'))].join('\n')).join('\n\n');
      sources = fromResearch.sources;
    } else if (src === 'file') content = u.text;
    else if (src === 'text') content = text;
    if (content.length > HOMEWORK_LIMITS.deckContent) {
      content = content.slice(0, HOMEWORK_LIMITS.deckContent);
    }
    if (src === 'file' && !confirmFileWarnings(u.files)) return;
    if (!topic.trim()) topic = (content.split('\n').find(l => l.trim().length > 3) || 'Presentation').replace(/^[-#\s]+/, '').slice(0, 120);
    const p = newProject('deck', topic);
    p.dk = { ...o, topic, content, images: chosenImages.length ? chosenImages : undefined, withSources: src === 'topic' && o.withSources, webImages: o.webImages !== false };
    p.sources = sources;
    p.coverInfo = { presenter: who.presenter, institution: who.institution, date: new Date().toLocaleDateString(o.language === 'Arabic' ? 'ar-EG' : 'en-GB', { month: 'long', year: 'numeric' }), ...(logo ? { logo } : {}) };
    if (logo) p.logo = logo;
    if (rememberProfile && (who.presenter || who.institution || logo)) {
      saveProfile({ student: who.presenter, university: who.institution, logo });
    }
    p.style = { ...DEFAULT_STYLE };
    p.messages = [{ id: uid(), role: 'user', at: now(), content: `عرض: **${topic}**\n${o.slides} شريحة · ${STYLES.find(s => s.v === o.style)!.name} · ${o.language === 'Arabic' ? 'عربي' : 'English'}` }];
    start(p);
  };
  return (<>
    <FormShell title="عرض PowerPoint" icon="🎞️" back={step > 0 ? () => setStep(step - 1) : back} submit={step === 2 ? submit : () => setStep(step + 1)} disabled={!ready || imageBusy} cta={step < 2 ? "التالي" : "صمّم العرض"}>
      <Steps titles={['المحتوى', 'التصميم والصور', 'المراجعة']} current={step} />
      {step === 0 && <>
      <Field label="العرض هيتعمل من إيه؟">
        <Chips value={src} onChange={setSrc} options={[...(research.length ? [['research', 'من بحث عملته'] as ['research', string]] : []), ['topic', 'موضوع جديد'], ['file', 'ارفع ملف'], ['text', 'الصق نص']]} />
      </Field>
      {src === 'research' && <Field label="اختار البحث"><select value={rid} onChange={e => setRid(e.target.value)}>{research.map(r => <option key={r.id} value={r.id}>{r.title}</option>)}</select></Field>}
      {src === 'topic' && <>
        <Field label="موضوع العرض"><textarea rows={2} value={o.topic} onChange={e => set('topic', e.target.value)} placeholder="مثال: Anterior cruciate ligament injury" autoFocus /></Field>
        <label className="toggle"><input type="checkbox" checked={o.withSources} onChange={e => set('withSources', e.target.checked)} /> ابنيه على مراجع علمية حقيقية (PubMed)</label>
      </>}
      {src === 'file' && <Field label="ارفع المحاضرة أو البحث" hint={`PDF (حتى ${HOMEWORK_LIMITS.pdfPages} صفحة) · Word · PowerPoint · صورة`}>
        <Upload u={u} label="اختار ملف" />
        {u.text.length > HOMEWORK_LIMITS.deckContent && (
          <p className="convert-note" style={{ marginTop: 6 }}>
            ملحوظة: المحاضرة طويلة ({u.text.length.toLocaleString('en')} حرف) — هنبني العرض من أهم أول {HOMEWORK_LIMITS.deckContent.toLocaleString('en')} حرف تلقائيًا.
          </p>
        )}
      </Field>}
      {src === 'text' && <Field label="الصق المحتوى"><textarea rows={6} value={text} onChange={e => setText(e.target.value)} placeholder="الصق هنا النص اللي عاوز تعمله عرض…" /></Field>}
      {src !== 'topic' && <Field label="عنوان العرض (اختياري)"><input value={o.topic} onChange={e => set('topic', e.target.value)} placeholder="لو سبته فاضي هختاره أنا" /></Field>}
      <div className="row2">
        <Field label="عدد الشرايح"><Stepper value={o.slides} min={5} max={HOMEWORK_LIMITS.deckSlides} onChange={v => set('slides', v)} unit="شريحة" /></Field>
        <Field label="اللغة"><Chips value={o.language} onChange={v => set('language', v)} options={[['English', 'English'], ['Arabic', 'العربية']]} /></Field>
      </div>
      </>}
      {step === 1 && <>
      <Field label="جودة العرض">
        <Chips
          value={o.hybrid ? 'fast' : 'premium'}
          onChange={v => setO(x => ({ ...x, premium: v === 'premium', hybrid: v === 'fast', webImages: true }))}
          options={[
            ['premium', 'بريميوم', 'صور طبية مرخّصة (NIH + Wikimedia) + جداول + رسوم بيانية + تصاميم أصلية'],
            ['fast', 'سريع واقتصادي', 'أقل تكلفة وأسرع وقت'],
          ]}
        />
      </Field>
      <Field label="ستايل التصميم">
        <div className="styles">{STYLES.map(s => (
          <button type="button" key={s.v} className={'style-card' + (o.style === s.v ? ' on' : '')} onClick={() => set('style', s.v)}>
            <span className="swatch" style={{ background: s.colors[0] }}><i style={{ background: s.colors[1] }} /><i style={{ background: s.colors[2] }} /><b style={{ color: s.colors[1] }}>Aa</b></span>
            {s.name}
          </button>))}</div>
      </Field>
      <Field label="نوع الصور والرسومات">
        <Chips value={o.imagery} onChange={v => set('imagery', v)} options={[['mixed', 'مزيج ذكي'], ['photos', 'صور طبية حقيقية'], ['diagrams', 'Diagrams ورسومات'], ['illustrations', 'أيقونات ورسوم']]} />
      </Field>
      <Field label="الجمهور"><Chips value={o.audience} onChange={v => set('audience', v)} options={[['Physical therapy and medical students', 'طلبة'], ['Professors and examination committee', 'دكاترة / لجنة'], ['Patients and general public', 'مرضى / عامة']]} /></Field>
      <Field label="صور العرض الذكية (اختياري)" hint={`الذكاء الاصطناعي بيرشّحلك عناوين دقيقة للصور عشان تختارها من مكتبات NIH و Wikimedia أو ترفعها بنفسك — وأي صورة تختارها بتتوزع تلقائيًا على الشريحة المطابقة لها.`}>
        <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', marginBottom: 10 }}>
          <label className="upload-btn guided-upload">📤 ارفع صور العرض<input type="file" accept="image/jpeg,image/png,image/webp" multiple disabled={imageBusy}
            onChange={e => { void loadImages(Array.from(e.target.files || [])); e.target.value = ''; }} /></label>
          <button type="button" className="ghost" onClick={() => { setGallerySlotTitle(''); setGallery(query.slice(0, 110)); }}>🔍 بحث في مكتبات NIH و Wikimedia</button>
          <button type="button" className="ghost" disabled={slotsBusy} onClick={() => void fetchSlots()}>{slotsBusy ? '⏳ بقترح عناوين الصور…' : '✨ جدّد اقتراحات الصور'}</button>
        </div>
        {aiSlots.length > 0 && (
          <div style={{ display: 'grid', gap: 8, marginBottom: 12 }}>
            {aiSlots.map((slot, idx) => {
              const matched = uploaded.find(item => item.title.toLowerCase() === slot.query.toLowerCase());
              return (
                <div key={idx} className="style-card" style={{ textAlign: 'start', gap: 6, padding: '10px 12px' }}>
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
                    <strong>{idx + 1}. {slot.label}</strong>
                    <small style={{ color: 'var(--brand)', fontWeight: 700 }}>{slot.placement}</small>
                  </div>
                  <div dir="ltr" style={{ fontSize: 12.5, opacity: 0.78, fontFamily: 'monospace' }}>🔍 {slot.query}</div>
                  <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', marginTop: 4 }}>
                    <button type="button" className="ghost" style={{ padding: '5px 10px', fontSize: 12.5 }} onClick={() => { setGallerySlotTitle(slot.query); setGallery(slot.query); }}>📚 اختار من المكتبة</button>
                    <label className="upload-btn" style={{ padding: '5px 10px', fontSize: 12.5, margin: 0 }}>📤 ارفع صورة هنا<input type="file" accept="image/jpeg,image/png,image/webp" disabled={imageBusy}
                      onChange={e => { const list = Array.from(e.target.files || []); if (list.length) void loadImages([list[0]], slot.query); e.target.value = ''; }} /></label>
                    <a className="ghost" style={{ padding: '5px 10px', fontSize: 12.5, textDecoration: 'none' }} target="_blank" rel="noreferrer" href={`https://www.google.com/search?tbm=isch&q=${encodeURIComponent(slot.query)}`}>🌐 بحث Google</a>
                    {matched && <span style={{ fontSize: 12, color: 'var(--brand)', fontWeight: 700, alignSelf: 'center' }}>✅ تم الربط</span>}
                  </div>
                </div>
              );
            })}
          </div>
        )}
        {chosenImages.length > 0 && <p className="guided-summary">✅ تم اختيار {chosenImages.length} صورة — هتتوزع تلقائيًا على الشرائح المطابقة لها بدقة.</p>}
        {imageError && <p role="alert">{imageError}</p>}
        <div className="grid2">{[...uploaded, ...suggested].map(image => (
          <div className="style-card" key={image.src}>
            <img src={image.src} alt={image.title} style={{ width: '100%', height: 100, objectFit: 'contain' }} />
            {image.credit ? <span>{image.title}</span> :
              <input value={image.title} maxLength={90} aria-label="وصف الصورة"
                onChange={e => setUploaded(old => old.map(item => item.src === image.src ? { ...item, title: e.target.value } : item))} />}
            <label className="toggle"><input type="checkbox" checked={!!checked[image.src]}
              onChange={e => setChecked(old => ({ ...old, [image.src]: e.target.checked }))} /> استخدم الصورة</label>
          </div>
        ))}</div>
      </Field>
      </>}
      {step === 2 && <>
      <h2>راجع العرض قبل التنفيذ</h2>
      <p className="guided-summary">{o.slides} شريحة · {STYLES.find(style => style.v === o.style)?.name} · {chosenImages.length} صورة <button type="button" onClick={() => setStep(1)}>تعديل</button></p>
      <label className="toggle"><input type="checkbox" checked={o.notes} onChange={e => set('notes', e.target.checked)} /> أضف ملاحظات المتحدث</label>
      <details className="cover-box">
        <summary>بيانات الغلاف ولوجو الكلية (اختياري)</summary>
        <div className="grid2">
          <input placeholder="اسم المقدّم أو أسماء الجروب (بينهم فاصلة)" value={who.presenter} onChange={e => setWho(w => ({ ...w, presenter: e.target.value }))} />
          <input placeholder="الجامعة / الكلية" value={who.institution} onChange={e => setWho(w => ({ ...w, institution: e.target.value }))} />
        </div>
        <div style={{ marginTop: 8 }}>
          <LogoInput value={logo} onChange={setLogo} />
          <label className="toggle small"><input type="checkbox" checked={rememberProfile} onChange={e => setRememberProfile(e.target.checked)} /> 💾 احفظ بياناتي ولوجو الكلية لكل عرض جاي</label>
        </div>
      </details>
      </>}
    </FormShell>
    {gallery && <ImagePicker title={gallerySlotTitle ? `صورة لـ: ${gallerySlotTitle}` : 'صور العرض (NIH + Wikimedia)'} query={String(gallery).slice(0, 110)} allowNone={false} reverseEnabled={false}
      close={() => { setGallery(false); setGallerySlotTitle(''); }} onPick={image => {
        if (!image) return;
        if (uploaded.length >= HOMEWORK_LIMITS.deckImages) { setImageError(`الحد ${HOMEWORK_LIMITS.deckImages} صور مرفوعة أو مختارة من المكتبة.`); return; }
        const label = (gallerySlotTitle || image.title || 'صورة من المكتبة').slice(0, 90);
        setUploaded(old => old.some(item => item.src === image.data) ? old : [...old, { title: label, src: image.data, credit: image.credit }]);
        setChecked(old => ({ ...old, [image.data]: true }));
      }} />}
  </>);
}

/* ═════════════════════════ Workspace ═════════════════════════ */

function Workspace({ p, back, send, busy, stop, toDeck, openDeckForm, act }: { p: V6Project; back: () => void; send: (t: string, selected: number | null, attachments: ReadResult[]) => void; busy: boolean; stop: () => void; toDeck: (mode: 'premium' | 'standard') => void; openDeckForm: () => void; act: (job: (ctx: Ctx) => Promise<void>) => void }) {
  const [tab, setTab] = useState<'file' | 'chat'>(() => p.kind === 'research' && p.status === 'working' ? 'chat' : 'file');
  const [sheet, setSheet] = useState<'' | 'style' | 'text' | 'image' | 'defense'>('');
  useEffect(() => {
    const on = (e: Event) => { setSelected((e as CustomEvent).detail); setSheet('image'); };
    window.addEventListener('mia-pick-image', on);
    return () => window.removeEventListener('mia-pick-image', on);
  }, []);
  const sendRef = useRef(send); sendRef.current = send;
  const busyRef = useRef(busy); busyRef.current = busy;
  useEffect(() => {
    const on = (e: Event) => { if (!busyRef.current) sendRef.current(String((e as CustomEvent).detail), null, []); };
    window.addEventListener('mia-send', on);
    return () => window.removeEventListener('mia-send', on);
  }, []);
  const toDeckRef = useRef(toDeck); toDeckRef.current = toDeck;
  useEffect(() => {
    const on = (e: Event) => {
      const mode = (e as CustomEvent)?.detail?.mode === 'standard' ? 'standard' : 'premium';
      toDeckRef.current(mode);
    };
    window.addEventListener('mia-to-deck', on);
    return () => window.removeEventListener('mia-to-deck', on);
  }, []);
  const [selected, setSelected] = useState<number | null>(null);
  const [unread, setUnread] = useState(0);
  const lastCount = useRef(p.messages.length);
  useEffect(() => {
    if (p.messages.length > lastCount.current && tab === 'file') setUnread(u => u + p.messages.length - lastCount.current);
    lastCount.current = p.messages.length;
  }, [p.messages.length, tab]);
  const deck = p.kind === 'deck';
  const submit = (t: string, att: ReadResult[]) => { send(t, selected, att); setTab('chat'); setUnread(0); };
  return (
    <div className="ws">
      <header className="ws-bar">
        <button className="back" onClick={back} aria-label="رجوع">→</button>
        <div className="ws-title"><strong>{p.title}</strong><small>{deck ? `${p.slides?.length || p.dk?.slides} شريحة` : `${p.ro?.pages} صفحة · ${p.ro?.language === 'Arabic' ? 'عربي' : 'English'}`}</small></div>
        <Extras p={p} act={act} busy={busy} />
        <Downloads p={p} busy={busy} toDeck={toDeck} />
      </header>
      <nav className="tabs">
        <button className={tab === 'file' ? 'on' : ''} onClick={() => setTab('file')}>{deck ? '🎞️ الشرايح' : '📄 البحث'}</button>
        <button className={tab === 'chat' ? 'on' : ''} onClick={() => { setTab('chat'); setUnread(0); }}>💬 المحادثة{unread > 0 && <span className="badge">{unread}</span>}</button>
      </nav>
      {p.kind === 'research' && tab === 'file' && (p.ro?.instructions || p.ro?.requiredHeadings?.length) && (
        <details className="cover-box">
          <summary>تعليمات الدكتور المعتمدة</summary>
          {p.ro?.instructions && <p dir="auto" style={{ whiteSpace: 'pre-wrap' }}>{p.ro.instructions}</p>}
          {!!p.ro?.requiredHeadings?.length && <ol>{p.ro.requiredHeadings.map(title => <li key={title} dir="auto">{title}</li>)}</ol>}
        </details>
      )}
      {p.status === 'error' && tab === 'file' && (
        <div className="err-banner">
          <span>⚠️ {p.lastError || 'الشغل وقف قبل ما يخلص.'}</span>
          <button onClick={() => window.dispatchEvent(new CustomEvent('mia-send', { detail: 'كمّل' }))}>▶️ كمّل</button>
        </div>
      )}
      {deck && p.slides && p.status !== 'working' && tab === 'file' && (
        <div className="toolbar">
          <button onClick={() => setSheet('style')}>🎨 التنسيق</button>
          <button disabled={selected === null} onClick={() => setSheet('text')}>✏️ تعديل النص{selected !== null ? ` (${selected + 1})` : ''}</button>
          <button onClick={() => { if (selected === null) setSelected(0); setSheet('image'); }}>🖼️ راجع الصور{selected !== null ? ` (${selected + 1})` : ''}</button>
          {p.status === 'ready' && <button onClick={() => setSheet('defense')}>🎤 ملف المناقشة</button>}
        </div>
      )}
      {deck && p.status === 'ready' && tab === 'file' && !!p.slides?.some(slide => slide.visualReview === 'needs-image') && (
        <div className="err-banner"><span>شرائح محتاجة صورة مطابقة</span>
          {p.slides.flatMap((slide, i) => slide.visualReview === 'needs-image' ? [<button key={i} onClick={() => { setSelected(i); setSheet('image'); }}>{i + 1}</button>] : [])}
        </div>
      )}
      {!deck && p.sections?.some(Boolean) && p.status !== 'working' && tab === 'file' && (
        <div className="toolbar">
          <button onClick={() => setSheet('style')}>🎨 شكل الـ PDF</button>
          <button disabled={selected === null} onClick={() => setSheet('text')}>✏️ تعديل النص{selected !== null ? ` (${selected + 1})` : ''}</button>
          <button disabled={selected === null} onClick={() => setSheet('image')}>🖼️ صورة{selected !== null ? ` (${selected + 1})` : ''}</button>
          {p.status === 'ready' && <button onClick={() => setSheet('defense')}>🎤 ملف المناقشة</button>}
        </div>
      )}
      {sheet === 'defense' && <DefenseSheet p={p} close={() => setSheet('')} />}
      {!deck && sheet === 'style' && <DocStyleSheet p={p} close={() => setSheet('')} act={act} />}
      {!deck && sheet === 'text' && selected !== null && p.sections?.[selected] && <DocTextSheet p={p} i={selected} close={() => setSheet('')} act={act} />}
      {deck && sheet === 'style' && <StyleSheet p={p} close={() => setSheet('')} act={act} />}
      {sheet === 'image' && selected !== null && (deck ? p.slides?.[selected] : p.sections?.[selected]) && (
        <ImagePicker
          topic={p.title}
          title={deck ? `صورة للشريحة ${selected + 1}` : `صورة للجزء ${selected + 1}`}
          query={deck ? visualPlan(p.slides![selected].plan).query : researchImageQuery(p.title, p.sections![selected]!.heading)}
          recommendation={deck ? visualPlan(p.slides![selected].plan).hint : undefined}
          autoSearch={!deck || visualPlan(p.slides![selected].plan).mode === 'image'}
          close={() => setSheet('')}
          onPick={img => act(ctx => applyStyle(ctx, q => setImage(q, selected, img), img ? 'إضافة صورة' : 'شيل الصورة'))} />
      )}
      {deck && sheet === 'text' && selected !== null && p.slides?.[selected] && <TextSheet p={p} i={selected} close={() => setSheet('')} act={act} />}
      {busy && p.progress && <div className="progress"><span className="spinner" />{p.progress}<button onClick={stop}>إيقاف</button></div>}
      <div className={'ws-body tab-' + tab}>
        <section className="pane file-pane">
          {deck ? <DeckPreview p={p} selected={selected} select={setSelected} /> : <DocPreview p={p} selected={selected} select={setSelected} />}
          {!deck && p.status === 'ready' && <button className="ghost wide" onClick={() => { setTab('chat'); setUnread(0); }}>ارجع للشات لتعديل البحث أو شرحه</button>}
          {!deck && p.status === 'ready' && <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(190px, 1fr))', gap: 8, marginTop: 8 }}>
            <button className="primary" onClick={() => toDeck('premium')}>🎞️ ولّد PowerPoint بريميوم (بصور)</button>
            <button className="ghost" onClick={() => toDeck('standard')}>📊 ولّد PowerPoint عادي (سريع)</button>
            <button className="ghost" onClick={openDeckForm}>⚙️ تخصيص العرض قبل البدء</button>
          </div>}
        </section>
        <section className="pane chat-pane"><Chat p={p} />{!deck && p.status === 'ready' && <button className="ghost wide" onClick={() => setTab('file')}>افتح معاينة البحث والمخرجات</button>}</section>
      </div>
      <Composer busy={busy} deck={deck} selected={selected} clear={() => setSelected(null)} submit={submit} />
    </div>
  );
}

/* ─────────── Downloads ─────────── */

function Downloads({ p, busy, toDeck }: { p: V6Project; busy: boolean; toDeck?: (mode: 'premium' | 'standard') => void }) {
  const [work, setWork] = useState('');
  const [open, setOpen] = useState(false);
  const box = useRef<HTMLDivElement>(null);
  useEffect(() => {
    if (!open) return;
    const onDoc = (e: globalThis.MouseEvent) => { if (!box.current?.contains(e.target as Node)) setOpen(false); };
    const onKey = (e: KeyboardEvent) => { if (e.key === 'Escape') setOpen(false); };
    document.addEventListener('mousedown', onDoc);
    document.addEventListener('keydown', onKey);
    return () => { document.removeEventListener('mousedown', onDoc); document.removeEventListener('keydown', onKey); };
  }, [open]);
  const deck = p.kind === 'deck';
  const ready = deck ? p.slides?.some(s => s.status === 'done') : p.sections?.some(Boolean);
  const picked = p.ro?.outputs || [];
  const star = (id: ResearchOutputFormat) => picked.includes(id) ? ' ★' : '';
  const act = async (kind: string) => {
    setOpen(false);
    if (kind === 'make_deck_premium' || kind === 'make_deck_standard') {
      toDeck?.(kind === 'make_deck_standard' ? 'standard' : 'premium');
      return;
    }
    const map: Record<string, string> = { premium: 'premium_pdf', pdf: deck ? 'deck_pdf' : 'classic_pdf', word: 'word', word_plain: 'word_plain', pptx: 'pptx' };
    try { const msg = await exportFile(p, map[kind] || kind, setWork); setWork(''); toast(msg); } catch (e) { setWork(''); alert((e as Error).message); }
  };
  if (!ready) return <span className="dl-wait">{busy ? '⏳' : ''}</span>;
  return (
    <div className="dl" ref={box}>
      <button className="primary" disabled={busy || !!work} onClick={() => setOpen(o => !o)}>{work || (p.status === 'error' ? '⬇ تحميل المسودة' : '⬇ تحميل')}</button>
      {open && <div className="dl-menu" onClick={e => e.stopPropagation()}>
        {deck ? <><button onClick={() => act('editable')}>🎞️ PowerPoint قابل للتعديل<small>عناصر وجداول ورسومات أصلية (Native)</small></button><button onClick={() => act('pptx')}>🖼️ PowerPoint (مطابق 100%)</button><button onClick={() => act('pdf')}>📕 PDF</button></>
          : <>
            <button onClick={() => act('premium')}>✨ PDF بريميوم{star('premium_pdf')}<small>تصميم كامل بالصور والرسومات</small></button>
            <button onClick={() => act('print_pdf')}>🖨️ PDF نصّي للطباعة / Turnitin<small>نفس التصميم وقابل للنسخ</small></button>
            <button onClick={() => act('pdf')}>📄 PDF عادي{star('classic_pdf')}<small>نص خفيف مباشر</small></button>
            <button onClick={() => act('word')}>📘 Word بريميوم (.docx){star('word')}<small>غلاف وفهرس وصور وتعديل كامل</small></button>
            <button onClick={() => act('word_plain')}>📝 Word عادي (.docx){star('word_plain')}<small>نص أكاديمي بسيط للتعديل السريع</small></button>
            <button onClick={() => act('make_deck_premium')}>🎞️ PowerPoint بريميوم (بصور){star('pptx_premium')}<small>ولّد عرض احترافي من البحث ده</small></button>
            <button onClick={() => act('make_deck_standard')}>📊 PowerPoint عادي (سريع){star('pptx_standard')}<small>عرض مبسّط وسريع من البحث ده</small></button>
          </>}
      </div>}
    </div>
  );
}

function toast(text: string) {
  const el = document.createElement('div');
  el.className = 'toast'; el.textContent = '✅ ' + text;
  document.body.append(el);
  setTimeout(() => el.classList.add('out'), 2600);
  setTimeout(() => el.remove(), 3200);
}

/* ─────────── Document preview ─────────── */

function Diagram({ d }: { d: NonNullable<AcademicSection['diagram']> }) {
  const n = d.nodes.length;
  const kindLabel: Record<string, string> = { flow: 'مسار', cycle: 'دورة', hierarchy: 'تدرّج', timeline: 'مراحل زمنية', comparison: 'مقارنة', cards: 'محاور' };
  const arrow = ['flow', 'timeline'].includes(d.kind);
  return (
    <figure className="diagram">
      <figcaption>{d.title} <small style={{ opacity: 0.65 }}>({kindLabel[d.kind] || d.kind})</small></figcaption>
      <div className={'dg dg-' + d.kind}>{d.nodes.map((x, i) => <span key={i}><b>{d.kind === 'timeline' || d.kind === 'cards' ? `${i + 1}. ` : ''}{x}</b>{arrow && i < n - 1 && <i>←</i>}</span>)}</div>
    </figure>
  );
}

function DocPreview({ p, selected, select }: { p: V6Project; selected: number | null; select: (n: number | null) => void }) {
  const style = p.ro?.citationStyle || 'APA';
  // Computed every render: sections are updated in place, so a memo would go stale.
  const used = projectReferences(p);
  const review = p.status === 'ready' ? researchReview(p, used.length) : [];
  const totalWords = (p.sections || []).reduce((n, s) => n + wordsIn(s), 0);
  if (!p.outline) return <div className="paper"><Skeleton lines={10} /></div>;
  const rtl = p.ro?.language === 'Arabic';
  return (
    <article className="paper" dir={rtl ? 'rtl' : 'ltr'}>
      <div className="paper-cover"><small>Academic Research Paper</small><h1>{p.title}</h1>{p.cover.student && <p>{p.cover.student}</p>}</div>
      <div className="stats-line" dir="rtl">{totalWords.toLocaleString('en')} كلمة · {used.length} مرجع مستخدم · {p.outline.length} أجزاء</div>
      {review.map(message => <p key={message} role="status">{message}</p>)}
      {p.outline.map((o, i) => {
        const s = p.sections?.[i];
        return (
          <section key={i} className={'doc-sec' + (selected === i ? ' sel' : '') + (s ? '' : ' pending')} onClick={() => select(selected === i ? null : i)}>
            <h2>{(() => { const n = (p.sections || []).slice(0, i + 1).filter((x, j) => !(j === 0 && x && /^(abstract|summary|الملخص|ملخص)/i.test(x.heading))).length; const lab = sectionLabel(n, p.docFormat || DEFAULT_FORMAT, rtl); return lab && !(i === 0 && /^(abstract|summary|الملخص|ملخص)/i.test(s?.heading || o.heading)) ? <span className="num">{lab}</span> : null; })()}{s?.heading || o.heading}</h2>
            {!s ? (p.status === 'working' ? <Skeleton lines={5} /> : <p className="doc-missing">الجزء ده ما اكتملش. اكتب «كمّل» في الشات وأنا أعمله تاني.</p>) : <>
              {s.paragraphs.map((x, k) => {
                const ps = parts(x.text);
                const tail = cited('', x.sourceIds, used, style).trim();
                return <div key={k}>{ps.map((part, j) => {
                  const t = j === ps.length - 1 && tail ? ' ' + tail : '';
                  return part.heading ? <h3 key={j}>{part.lines[0]}</h3> : part.list ? <ul key={j} className="bl">{part.lines.map((l, m) => <li key={m}>{l}{m === part.lines.length - 1 ? t : ''}</li>)}</ul> : <p key={j}>{part.lines.join(' ')}{t}</p>;
                })}</div>;
              })}
              {s.tables.map((t, k) => (
                <div className="tbl" key={k}><b>{cited(t.title, t.sourceIds, used, style)}</b><table><thead><tr>{t.headers.map((h, j) => <th key={j}>{h}</th>)}</tr></thead><tbody>{t.rows.map((r, j) => <tr key={j}>{r.map((c, m) => <td key={m}>{c}</td>)}</tr>)}</tbody></table></div>
              ))}
              {s.diagram && <Diagram d={s.diagram} />}
              {(s as any).figure?.data && <figure className="doc-fig"><img src={(s as any).figure.data} alt="" /><figcaption>{(s as any).figure.caption}{(s as any).figure.credit && <small>{(s as any).figure.credit}</small>}</figcaption></figure>}
              {(s as any).keyPoint && <div className="kp-box"><b>💡 {rtl ? 'النقطة الأهم' : 'Key point'}</b>{(s as any).keyPoint}</div>}
            </>}
            {selected === i && <div className="sel-hint" dir="rtl">✏️ اكتب تحت اللي عاوز تغيّره في الجزء ده</div>}
          </section>
        );
      })}
      {used.length > 0 && <section className="refs"><h2>{rtl ? 'المراجع' : 'References'}</h2><ol className={style === 'Vancouver' ? '' : 'plain'}>{(style === 'Vancouver' ? referenceList({ ...p, sources: used }) : referenceList(p).sort()).map((r, i) => <li key={i}>{r}</li>)}</ol></section>}
    </article>
  );
}

function Skeleton({ lines }: { lines: number }) {
  return <div className="skeleton">{Array.from({ length: lines }, (_, i) => <span key={i} style={{ width: `${70 + ((i * 37) % 30)}%` }} />)}</div>;
}

/* ─────────── Deck preview ─────────── */

function SlideFrame({ html, theme, rtl }: { html: string; theme: NonNullable<V6Project['theme']>; rtl: boolean }) {
  const box = useRef<HTMLDivElement>(null);
  const [scale, setScale] = useState(0.25);
  const [doc, setDoc] = useState('');
  useEffect(() => { let live = true; slideDocument(html, theme, rtl).then(d => live && setDoc(d)); return () => { live = false; }; }, [html, theme, rtl]);
  useLayoutEffect(() => {
    const el = box.current!;
    const ro = new ResizeObserver(() => setScale(el.clientWidth / W));
    ro.observe(el);
    return () => ro.disconnect();
  }, []);
  return (
    <div className="frame" ref={box} style={{ height: H * scale }}>
      {doc && <iframe title="slide" sandbox="allow-same-origin" srcDoc={doc} style={{ width: W, height: H, transform: `scale(${scale})` }} tabIndex={-1} />}
    </div>
  );
}

function DeckPreview({ p, selected, select }: { p: V6Project; selected: number | null; select: (n: number | null) => void }) {
  const [big, setBig] = useState<number | null>(null);
  if (!p.slides) return <div className="deck-grid">{Array.from({ length: p.dk?.slides || 8 }, (_, i) => <div key={i} className="slide-card"><div className="frame ph" /></div>)}</div>;
  const rtl = p.dk?.language === 'Arabic';
  return (
    <>
      <div className="deck-grid">
        {p.slides.map((s, i) => (
          <div key={i} className={'slide-card' + (selected === i ? ' sel' : '')}>
            <button className="slide-hit" onClick={() => select(selected === i ? null : i)} onDoubleClick={() => s.status === 'done' && setBig(i)}>
              {s.status === 'done' && s.html ? <SlideFrame html={s.html} theme={themeOf(p)} rtl={rtl} /> : <div className={'frame ph ' + s.status}>{s.status === 'error' ? '⚠️ لسه' : <span className="shimmer" />}</div>}
            </button>
            <div className="slide-meta">
              <span className="n">{i + 1}</span><span className="t">{s.plan.title}</span>
              {s.status === 'done' && <button className="icon-btn" aria-label="تكبير" onClick={() => setBig(i)}>⤢</button>}
            </div>
          </div>
        ))}
      </div>
      {big !== null && p.slides[big] && (
        <div className="viewer" onClick={() => setBig(null)}>
          <div className="viewer-inner" onClick={e => e.stopPropagation()}>
            <SlideFrame html={p.slides[big].html} theme={themeOf(p)} rtl={rtl} />
            <div className="viewer-bar">
              <button disabled={big === 0} onClick={() => setBig(big - 1)}>→ السابقة</button>
              <span dir="ltr">{big + 1} / {p.slides.length}</span>
              <button disabled={big === p.slides.length - 1} onClick={() => setBig(big + 1)}>التالية ←</button>
            </div>
            {p.slides[big].notes && <div className="notes" dir={rtl ? 'rtl' : 'ltr'}><b>🎤 ملاحظات المتحدث</b><p>{p.slides[big].notes}</p></div>}
            <div className="viewer-actions"><button className="primary" onClick={() => { select(big); setBig(null); }}>✏️ عدّل الشريحة دي</button><button onClick={() => setBig(null)}>إغلاق</button></div>
          </div>
        </div>
      )}
    </>
  );
}

function LogoInput({ value, onChange }: { value?: string; onChange: (v: string | undefined) => void }) {
  const [busy, setBusy] = useState(false);
  return (
    <div className="logo-in">
      {value ? <img src={value} alt="" /> : <span className="hint">مفيش لوجو. ملفات الطالب مفيهاش أي اسم أو لوجو للأداة.</span>}
      <label className="ghost">{busy ? '⏳' : value ? 'غيّر اللوجو' : '+ ارفع لوجو'}<input type="file" accept="image/*" onChange={async e => {
        const f = e.target.files?.[0]; e.target.value = ''; if (!f) return;
        setBusy(true);
        try { const { toJpeg } = await import('./v6/readFile'); onChange(await toJpeg(f, 600, 0.9)); } catch (err) { alert((err as Error).message); }
        setBusy(false);
      }} /></label>
      {value && <button className="ghost" onClick={() => onChange(undefined)}>🗑 شيل</button>}
    </div>
  );
}

/** Puts a chosen picture on a slide or a research section (or removes it). */
function setImage(q: V6Project, i: number, img: PickedImage | null) {
  if (q.kind === 'deck') {
    const s = q.slides![i];
    if (!s.data && img) s.data = { ...blankSlide('image_full'), title: s.plan.title, subtitle: s.plan.keyMessage };
    if (!s.data) return;
    if (!img) { s.data = { ...s.data, userImage: undefined, imageCredit: undefined, imageQuery: '', hideImage: true }; return; }
    const keep = ['image_points', 'image_full', 'cover'].includes(s.data.layout);
    s.data = { ...s.data, userImage: img.data, imageCredit: img.credit, hideImage: false, layout: keep ? s.data.layout : s.data.items.length >= 2 ? 'image_points' : 'image_full' };
    s.custom = false;
    s.plan.layout = s.data.layout;
  } else {
    const sec = q.sections![i] as any;
    if (!sec) return;
    if (!img) { delete sec.figure; return; }
    sec.figure = { data: img.data, credit: img.credit, width: img.width, height: img.height, caption: sec.figure?.caption || sec.heading };
  }
}

/* ─────────── Free, instant editing (no AI) ─────────── */

function Sheet({ title, close, children }: { title: string; close: () => void; children: React.ReactNode }) {
  return (
    <div className="sheet-bg" onClick={close}>
      <div className="sheet" onClick={e => e.stopPropagation()} dir="rtl">
        <div className="sheet-hd"><b>{title}</b><button className="icon-btn" onClick={close} aria-label="إغلاق">✕</button></div>
        <div className="sheet-body">{children}</div>
      </div>
    </div>
  );
}

function StyleSheet({ p, close, act }: { p: V6Project; close: () => void; act: (job: (ctx: Ctx) => Promise<void>) => void }) {
  const st = p.style || DEFAULT_STYLE;
  const cover = p.slides?.[0]?.data;
  const [ts, setTs] = useState(st.titleScale);
  const [bs, setBs] = useState(st.bodyScale);
  const [cv, setCv] = useState({ title: cover?.title || p.title, subtitle: cover?.subtitle || '', presenter: p.coverInfo?.presenter || '', institution: p.coverInfo?.institution || '', date: p.coverInfo?.date || '' });
  const apply = (fn: (q: V6Project) => void, label: string) => act(ctx => applyStyle(ctx, fn, label));
  const setStyle = (patch: Partial<typeof st>, label = 'تنسيق') => apply(q => { q.style = { ...(q.style || DEFAULT_STYLE), ...patch }; }, label);
  const custom = (p.slides || []).filter(s => s.custom).length;
  const base = themeOf({ ...p, style: { ...st, palette: '' } });
  return (
    <Sheet title="🎨 تنسيق العرض" close={close}>
      <p className="hint">التغييرات دي فورية ومجانية، ومفيش ذكاء اصطناعي. وتقدر ترجع أي تغيير بكلمة "تراجع".</p>
      <h4>الألوان</h4>
      <div className="pal">
        <button className={!st.palette ? 'on' : ''} onClick={() => setStyle({ palette: '' })}><span style={{ background: base.bg }}><i style={{ background: base.accent }} /><i style={{ background: base.accent2 }} /></span>الأصلي</button>
        {PALETTES.map(x => <button key={x.id} className={st.palette === x.id ? 'on' : ''} onClick={() => setStyle({ palette: x.id })}><span style={{ background: x.theme.bg }}><i style={{ background: x.theme.accent }} /><i style={{ background: x.theme.accent2 }} /></span>{x.name}</button>)}
      </div>
      <h4>الخط</h4>
      <div className="chips">{FONT_PAIRS.map(f => <button key={f.id} className={st.headingFont === f.heading && st.bodyFont === f.body ? 'on' : ''} style={{ fontFamily: f.heading }} onClick={() => setStyle({ headingFont: f.heading, bodyFont: f.body })}>{f.name}</button>)}</div>
      <h4>حجم العناوين <small>{Math.round(ts * 100)}%</small></h4>
      <input type="range" min={0.8} max={1.5} step={0.05} value={ts} onChange={e => setTs(+e.target.value)} onPointerUp={() => setStyle({ titleScale: ts }, 'حجم العناوين')} onKeyUp={() => setStyle({ titleScale: ts }, 'حجم العناوين')} />
      <h4>حجم النص <small>{Math.round(bs * 100)}%</small></h4>
      <input type="range" min={0.8} max={1.5} step={0.05} value={bs} onChange={e => setBs(+e.target.value)} onPointerUp={() => setStyle({ bodyScale: bs }, 'حجم النص')} onKeyUp={() => setStyle({ bodyScale: bs }, 'حجم النص')} />
      <label className="toggle small"><input type="checkbox" checked={st.showNumbers} onChange={e => setStyle({ showNumbers: e.target.checked })} /> أرقام الشرايح</label>
      <h4>الغلاف</h4>
      <div className="grid2">
        <input value={cv.title} placeholder="عنوان العرض" onChange={e => setCv(x => ({ ...x, title: e.target.value }))} />
        <input value={cv.subtitle} placeholder="العنوان الفرعي" onChange={e => setCv(x => ({ ...x, subtitle: e.target.value }))} />
        <input value={cv.presenter} placeholder="اسم المقدّم" onChange={e => setCv(x => ({ ...x, presenter: e.target.value }))} />
        <input value={cv.institution} placeholder="الجامعة / الكلية" onChange={e => setCv(x => ({ ...x, institution: e.target.value }))} />
        <input value={cv.date} placeholder="التاريخ" onChange={e => setCv(x => ({ ...x, date: e.target.value }))} />
      </div>
      <h4>🏛️ لوجو الجامعة (اختياري)</h4>
      <LogoInput value={p.coverInfo?.logo} onChange={v => apply(q => { q.coverInfo = { ...(q.coverInfo || { presenter: '', institution: '', date: '' }), logo: v }; }, 'اللوجو')} />
      <h4>حجم الأسماء في الغلاف</h4>
      <Chips value={st.coverNameScale || 1} onChange={v => setStyle({ coverNameScale: v }, 'حجم الأسماء')} options={[[1, 'عادي'], [1.3, 'كبير'], [1.6, 'كبير جدًا']]} />
      <button className="primary wide-btn" onClick={() => apply(q => {
        q.title = cv.title || q.title;
        q.coverInfo = { presenter: cv.presenter, institution: cv.institution, date: cv.date };
        const c0 = q.slides?.[0];
        if (c0?.data) c0.data = { ...c0.data, title: cv.title || c0.data.title, subtitle: cv.subtitle };
      }, 'الغلاف')}>حفظ الغلاف</button>
      {custom > 0 && <p className="hint">ملحوظة: فيه {custom} شريحة Premium مصممة خصيصًا. دي بتاخد الألوان والخط الجديد، لكن حجم الخط والنص فيها بيتعدّل من الشات.</p>}
    </Sheet>
  );
}

function TextSheet({ p, i, close, act }: { p: V6Project; i: number; close: () => void; act: (job: (ctx: Ctx) => Promise<void>) => void }) {
  const s = p.slides![i];
  const [d, setD] = useState<SlideData | undefined>(s.data ? structuredClone(s.data) : undefined);
  const [notes, setNotes] = useState(s.notes);
  if (!d || s.custom) return (
    <Sheet title={`✏️ الشريحة ${i + 1}`} close={close}>
      <p className="hint">الشريحة دي مصممة خصيصًا (Premium)، فالتعديل فيها بيتم من الشات. اكتب مثلًا: "كبّر العنوان في الشريحة {i + 1}" أو "غيّر الرسمة".</p>
      <button className="primary wide-btn" onClick={close}>تمام</button>
    </Sheet>
  );
  const up = (patch: Partial<SlideData>) => setD(x => ({ ...x!, ...patch }));
  const upItem = (k: number, patch: Partial<SlideData['items'][number]>) => setD(x => ({ ...x!, items: x!.items.map((it, j) => (j === k ? { ...it, ...patch } : it)) }));
  const L = d.layout;
  const usesItems = !['cover', 'section', 'comparison', 'table', 'quote', 'image_full', 'closing'].includes(L);
  const usesValue = ['stats', 'chart', 'timeline'].includes(L);
  return (
    <Sheet title={`✏️ نص الشريحة ${i + 1}`} close={close}>
      <label className="lbl">العنوان</label>
      <textarea rows={2} dir="auto" value={d.title} onChange={e => up({ title: e.target.value })} />
      {['cover', 'section', 'cards', 'image_full', 'closing', 'agenda'].includes(L) && <><label className="lbl">العنوان الفرعي</label><textarea rows={2} dir="auto" value={d.subtitle} onChange={e => up({ subtitle: e.target.value })} /></>}
      {L === 'stat' && <><label className="lbl">الرقم الكبير</label><input dir="auto" value={d.value} onChange={e => up({ value: e.target.value })} /></>}
      {['stat', 'chart', 'cycle', 'cover'].includes(L) && <><label className="lbl">{L === 'chart' ? 'الخلاصة' : L === 'cycle' ? 'النص في النص' : L === 'cover' ? 'السطر الصغير فوق العنوان' : 'شرح الرقم'}</label><input dir="auto" value={d.label} onChange={e => up({ label: e.target.value })} /></>}
      {L === 'quote' && <><label className="lbl">الاقتباس</label><textarea rows={3} dir="auto" value={d.quote} onChange={e => up({ quote: e.target.value })} /><label className="lbl">القائل</label><input dir="auto" value={d.author} onChange={e => up({ author: e.target.value })} /></>}
      {usesItems && d.items.map((it, k) => (
        <div className="item-ed" key={k}>
          <div className="item-hd"><b>{k + 1}</b><button className="icon-btn" onClick={() => setD(x => ({ ...x!, items: x!.items.filter((_, j) => j !== k) }))} aria-label="حذف">🗑</button></div>
          <input dir="auto" placeholder="العنوان" value={it.title} onChange={e => upItem(k, { title: e.target.value })} />
          {L !== 'chart' && <textarea rows={2} dir="auto" placeholder="الشرح" value={it.text} onChange={e => upItem(k, { text: e.target.value })} />}
          {usesValue && <input dir="auto" placeholder="الرقم / القيمة" value={it.value} onChange={e => upItem(k, { value: e.target.value })} />}
        </div>
      ))}
      {usesItems && d.items.length < 6 && <button className="ghost wide" onClick={() => setD(x => ({ ...x!, items: [...x!.items, { icon: 'sparkles', title: '', text: '', value: '' }] }))}>+ إضافة عنصر</button>}
      {L === 'comparison' && (['left', 'right'] as const).map(side => (
        <div className="item-ed" key={side}>
          <input dir="auto" value={d[side].title} onChange={e => up({ [side]: { ...d[side], title: e.target.value } } as any)} />
          <textarea rows={4} dir="auto" value={d[side].items.join('\n')} onChange={e => up({ [side]: { ...d[side], items: e.target.value.split('\n') } } as any)} />
          <small className="hint">كل سطر = نقطة</small>
        </div>
      ))}
      {L === 'table' && <>
        <label className="lbl">الجدول (كل سطر صف، والأعمدة بينها |)</label>
        <textarea rows={6} dir="auto" value={[d.headers.join(' | '), ...d.rows.map(r => r.join(' | '))].join('\n')} onChange={e => { const lines = e.target.value.split('\n'); up({ headers: (lines[0] || '').split('|').map(x => x.trim()), rows: lines.slice(1).map(l => l.split('|').map(x => x.trim())) }); }} />
      </>}
      {d.userImage && <div className="item-ed"><img src={d.userImage} alt="" style={{ maxHeight: 120, objectFit: 'contain' }} /><button className="ghost" onClick={() => up({ userImage: undefined })}>🗑 شيل الصورة دي</button></div>}
      <label className="lbl">المصدر أسفل الشريحة</label>
      <input dir="auto" value={d.source} onChange={e => up({ source: e.target.value })} />
      {p.dk?.notes && <><label className="lbl">🎤 ملاحظات المتحدث</label><textarea rows={4} dir="auto" value={notes} onChange={e => setNotes(e.target.value)} /></>}
      <button className="primary wide-btn" onClick={() => { act(ctx => applyStyle(ctx, q => { q.slides![i].data = { ...d, items: d.items.filter(x => x.title || x.text || x.value), left: { ...d.left, items: d.left.items.filter(Boolean) }, right: { ...d.right, items: d.right.items.filter(Boolean) } }; q.slides![i].notes = notes; }, 'تعديل نص الشريحة ' + (i + 1))); close(); }}>حفظ ✓</button>
    </Sheet>
  );
}

function DocStyleSheet({ p, close, act }: { p: V6Project; close: () => void; act: (job: (ctx: Ctx) => Promise<void>) => void }) {
  const [st, setSt] = useState<DocStyle>(p.docStyle || DEFAULT_DOC_STYLE);
  const [fm, setFm] = useState<DocFormat>({ ...DEFAULT_FORMAT, ...(p.docFormat || {}) });
  const [cs, setCs] = useState(p.ro?.citationStyle || 'APA');
  const set = <K extends keyof DocFormat>(k: K, v: DocFormat[K]) => setFm(x => ({ ...x, [k]: v }));
  const [cov, setCov] = useState({ title: p.title, ...p.cover });
  const [cs2, setCs2] = useState(p.coverStyle || { nameScale: 1, titleScale: 1 });
  const [logo, setLogo] = useState<string | undefined>(p.logo);

  const [prev, setPrev] = useState<{ images: string[]; total: number } | null>(null);
  const [busy, setBusy] = useState(true);
  useEffect(() => {
    let live = true;
    setBusy(true);
    import('./v6/docDesign').then(m => m.previewPages({ ...p, logo, title: cov.title || p.title, cover: { ...p.cover, ...cov }, coverStyle: cs2, docFormat: fm, ro: p.ro ? { ...p.ro, citationStyle: cs } : p.ro }, st, 3)).then(r => { if (live) { setPrev(r); setBusy(false); } }).catch(() => live && setBusy(false));
    return () => { live = false; };
  }, [st, fm, cs, cov, cs2, logo, p.updatedAt]);
  const save = () => { act(ctx => applyStyle(ctx, q => { q.docStyle = st; q.docFormat = fm; if (q.ro) q.ro = { ...q.ro, citationStyle: cs }; const { title, ...c } = cov; q.title = title || q.title; q.cover = { ...q.cover, ...c }; q.coverStyle = cs2; q.logo = logo; }, 'شكل الـ PDF')); close(); };
  return (
    <Sheet title="🎨 شكل الـ PDF" close={close}>
      <h4>الستايل</h4>
      <div className="doc-themes">{(Object.keys(DOC_THEMES) as DocTheme[]).map(k => {
        const t = DOC_THEMES[k];
        return <button key={k} className={st.theme === k ? 'on' : ''} onClick={() => setSt(x => ({ ...x, theme: k }))}>
          <span className="mini" style={{ background: t.cover }}><i style={{ background: t.accent }} /><em style={{ fontFamily: t.heading, color: t.coverInk }}>Aa</em></span>{t.name}</button>;
      })}</div>
      <h4>حجم الخط</h4>
      <Chips value={st.size} onChange={v => setSt(x => ({ ...x, size: v }))} options={[['compact', 'صغير'], ['normal', 'عادي'], ['large', 'كبير']]} />
      <h4>الغلاف</h4>
      <div className="grid2">
        <input dir="auto" value={cov.title} placeholder="عنوان البحث" onChange={e => setCov(x => ({ ...x, title: e.target.value }))} />
        {([['student', 'اسم الطالب'], ['university', 'الجامعة'], ['faculty', 'الكلية'], ['course', 'المادة'], ['professor', 'اسم الدكتور'], ['date', 'التاريخ']] as const).map(([k, l]) =>
          <input key={k} dir="auto" placeholder={l} value={(cov as any)[k] || ''} onChange={e => setCov(x => ({ ...x, [k]: e.target.value }))} />)}
      </div>
      <h4>🏛️ لوجو الجامعة (اختياري)</h4>
      <LogoInput value={logo} onChange={setLogo} />
      <h4>حجم الأسماء في الغلاف</h4>
      <Chips value={cs2.nameScale} onChange={v => setCs2(x => ({ ...x, nameScale: v }))} options={[[1, 'عادي'], [1.3, 'كبير'], [1.6, 'كبير جدًا']]} />
      <h4>حجم عنوان الغلاف</h4>
      <Chips value={cs2.titleScale} onChange={v => setCs2(x => ({ ...x, titleScale: v }))} options={[[0.85, 'أصغر'], [1, 'عادي'], [1.15, 'كبير'], [1.3, 'كبير جدًا']]} />
      <h4>ترقيم العناوين</h4>
      <Chips value={fm.numbering} onChange={v => set('numbering', v)} options={[['padded', '01'], ['decimal', '1'], ['roman', 'I'], ['letters', p.ro?.language === 'Arabic' ? 'أ' : 'A'], ['none', 'من غير']]} />
      <h4>المسافة بين السطور</h4>
      <Chips value={fm.lineSpacing} onChange={v => set('lineSpacing', v)} options={[['auto', 'تلقائي', 'يظبط عدد الصفحات'], ['1.15', 'مفرد'], ['1.5', '1.5'], ['2', 'دبل']]} />
      {fm.lineSpacing !== 'auto' && <p className="hint">⚠️ مع المسافة الثابتة، عدد الصفحات ممكن يختلف عن {p.ro?.pages}.</p>}
      <h4>الهوامش</h4>
      <Chips value={fm.margins} onChange={v => set('margins', v)} options={[['narrow', 'ضيقة'], ['normal', 'عادية'], ['wide', 'واسعة']]} />
      <h4>رقم الصفحة</h4>
      <Chips value={fm.pageNumber} onChange={v => set('pageNumber', v)} options={[['end', 'في الطرف'], ['center', 'في النص'], ['start', 'الطرف التاني'], ['none', 'من غير']]} />
      <h4>نظام المراجع</h4>
      <Chips value={cs} onChange={v => setCs(v)} options={[['APA', 'APA 7', 'اسم المؤلف والسنة جنب الفقرة، مثل (Smith, 2024).'], ['Vancouver', 'Vancouver', 'رقم جنب الفقرة، مثل [1]، بنفس ترتيب ظهور المراجع.'], ['Harvard', 'Harvard', 'اسم المؤلف والسنة جنب الفقرة، وقائمة مراجع بصيغة Harvard.']]} />
      <label className="toggle small"><input type="checkbox" checked={fm.toc} onChange={e => set('toc', e.target.checked)} /> صفحة الفهرس</label>
      <label className="toggle small"><input type="checkbox" checked={fm.abstract} onChange={e => set('abstract', e.target.checked)} /> الـ Abstract (لو موجود)</label>
      <h4>نص الهيدر أعلى الصفحات</h4>
      <input dir="auto" value={fm.header} placeholder="لو فاضي هيبقى عنوان البحث" onChange={e => set('header', e.target.value)} />
      <p className="hint">{fm.lineSpacing === 'auto' ? `المسافات بتتظبط لوحدها عشان عدد الصفحات يفضل ${p.ro?.pages} على قد ما الكلام يسمح. ` : ''}التنسيق بيظهر في PDF Premium. ونظام المراجع بيتغيّر في كل الملفات. وتقدر تطلب أي حاجة من دول من الشات كمان.</p>
      <h4>معاينة {prev && <small>{prev.total} صفحة</small>}</h4>
      <div className="doc-prev">{busy && !prev ? <div className="skeleton"><span /><span /><span /></div> : prev?.images.map((src, i) => <img key={i} src={src} alt={'صفحة ' + (i + 1)} style={{ opacity: busy ? 0.5 : 1 }} />)}</div>
      <button className="primary wide-btn" onClick={save}>اعتمد الشكل ده ✓</button>
    </Sheet>
  );
}

function DefenseSheet({ p, close }: { p: V6Project; close: () => void }) {
  const [scriptLang, setScriptLang] = useState<'Arabic' | 'English'>('Arabic');
  const [busy, setBusy] = useState(false);
  const [err, setErr] = useState('');
  const [kit, setKit] = useState<{ script: { section: string; spoken: string }[]; questions: { question: string; answer: string; tip: string }[] }>();
  const buildContent = () => {
    if (p.kind === 'deck') {
      return (p.slides || []).filter(s => s.status === 'done').map((s, idx) =>
        `Slide ${idx + 1}: ${s.data?.title || s.plan.title}\n${s.data?.subtitle || s.plan.keyMessage || ''}\n${(s.data?.items || []).map(x => `${x.title}: ${x.text}`).join('; ')}\nNotes: ${s.notes || ''}`
      ).join('\n\n').slice(0, 22000);
    }
    return (p.sections || []).filter(Boolean).map(s =>
      `## ${s!.heading}\n${s!.paragraphs.map(x => x.text).join('\n')}`
    ).join('\n\n').slice(0, 22000);
  };
  const generate = async () => {
    setBusy(true); setErr('');
    try {
      const res = await api('v6/defense-kit', {
        kind: p.kind,
        title: p.title,
        language: p.ro?.language || p.dk?.language || 'English',
        scriptLanguage: scriptLang,
        content: buildContent(),
        references: p.sources.slice(0, 20).map(s => `${s.title} (${s.year || ''})`.slice(0, 240)),
      }, AbortSignal.timeout(45000));
      setKit(res);
    } catch (e) { setErr((e as Error).message || 'تعذّر تجهيز ملف المناقشة. جرّب تاني.'); }
    finally { setBusy(false); }
  };
  const exportDocx = async () => {
    if (!kit) return;
    const { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType } = await import('docx');
    const rtl = scriptLang === 'Arabic';
    const font = rtl ? 'Cairo' : 'Calibri';
    const children: any[] = [
      new Paragraph({ alignment: AlignmentType.CENTER, bidirectional: rtl, spacing: { after: 180 }, children: [new TextRun({ text: (rtl ? 'ملف المناقشة وسكريبت العرض: ' : 'Viva Defense & Script: ') + p.title, font, bold: true, size: 32, color: '0E7C86', rightToLeft: rtl })] }),
      new Paragraph({ heading: HeadingLevel.HEADING_1, bidirectional: rtl, spacing: { before: 200, after: 120 }, children: [new TextRun({ text: rtl ? '1. سكريبت التقديم (الكلام قدام الدكتور)' : '1. Speaking Script', font, bold: true, size: 28, color: '0F172A', rightToLeft: rtl })] }),
      ...kit.script.flatMap((seg, i) => [
        new Paragraph({ heading: HeadingLevel.HEADING_2, bidirectional: rtl, spacing: { before: 140, after: 60 }, children: [new TextRun({ text: `${i + 1}. ${seg.section}`, font, bold: true, size: 24, color: '0E7C86', rightToLeft: rtl })] }),
        new Paragraph({ bidirectional: rtl, spacing: { after: 120 }, children: [new TextRun({ text: seg.spoken, font, size: 22, rightToLeft: rtl })] }),
      ]),
      new Paragraph({ heading: HeadingLevel.HEADING_1, bidirectional: rtl, spacing: { before: 260, after: 120 }, children: [new TextRun({ text: rtl ? '2. أسئلة المناقشة المتوقعة والإجابات النموذجية' : '2. Expected Viva Questions & Model Answers', font, bold: true, size: 28, color: '0F172A', rightToLeft: rtl })] }),
      ...kit.questions.flatMap((q, i) => [
        new Paragraph({ bidirectional: rtl, spacing: { before: 140, after: 40 }, children: [new TextRun({ text: `س${i + 1}: ${q.question}`, font, bold: true, size: 23, color: '0F172A', rightToLeft: rtl })] }),
        new Paragraph({ bidirectional: rtl, spacing: { after: 40 }, children: [new TextRun({ text: (rtl ? 'الإجابة: ' : 'Answer: ') + q.answer, font, size: 21, rightToLeft: rtl })] }),
        ...(q.tip ? [new Paragraph({ bidirectional: rtl, spacing: { after: 100 }, children: [new TextRun({ text: '💡 ' + q.tip, font, italics: true, size: 20, color: '0E7C86', rightToLeft: rtl })] })] : []),
      ]),
    ];
    const blob = await Packer.toBlob(new Document({ sections: [{ children }] }));
    download(blob, filename(p.title + '-viva-defense') + '.docx');
    toast('نزل ملف المناقشة والسكريبت Word (.docx)');
  };
  return (
    <Sheet title="🎤 ملف المناقشة وسكريبت العرض" close={close}>
      <p className="hint">جهّز كلام التقديم قدام الدكتور + 10 أسئلة مناقشة متوقعة بإجاباتها النموذجية من مراجع شغلك نفسه.</p>
      <Field label="لغة السكريبت">
        <Chips value={scriptLang} onChange={setScriptLang} options={[['Arabic', 'عربي مصري مبسّط'], ['English', 'Academic English']]} />
      </Field>
      <button className="primary wide-btn" disabled={busy} onClick={() => void generate()}>
        {busy ? '⏳ بجهّز السكريبت وأسئلة المناقشة…' : kit ? '🔄 جدّد ملف المناقشة' : '✨ جهّز ملف المناقشة والسكريبت'}
      </button>
      {err && <p className="ed-error" role="alert">{err}</p>}
      {kit && <>
        <button className="ghost wide" style={{ marginTop: 8 }} onClick={() => void exportDocx()}>📘 نزّل ملف المناقشة Word (.docx)</button>
        <h4>🗣️ سكريبت التقديم ({kit.script.length} أجزاء)</h4>
        {kit.script.map((s, i) => (
          <div className="item-ed" key={i} dir="auto">
            <b>{i + 1}. {s.section}</b>
            <p style={{ margin: '6px 0 0', lineHeight: 1.55 }}>{s.spoken}</p>
          </div>
        ))}
        <h4>❓ أسئلة المناقشة المتوقعة ({kit.questions.length} أسئلة)</h4>
        {kit.questions.map((q, i) => (
          <div className="item-ed" key={i} dir="auto">
            <b>س{i + 1}: {q.question}</b>
            <p style={{ margin: '6px 0 4px', lineHeight: 1.5 }}>{q.answer}</p>
            {q.tip && <small style={{ color: 'var(--brand)', fontWeight: 700 }}>💡 {q.tip}</small>}
          </div>
        ))}
      </>}
    </Sheet>
  );
}

function DocTextSheet({ p, i, close, act }: { p: V6Project; i: number; close: () => void; act: (job: (ctx: Ctx) => Promise<void>) => void }) {
  const s0 = p.sections![i]! as AcademicSection & { keyPoint?: string };
  const [s, setS] = useState(() => structuredClone(s0));
  const upP = (k: number, text: string) => setS(x => ({ ...x, paragraphs: x.paragraphs.map((q, j) => (j === k ? { ...q, text } : q)) }));
  const words = s.paragraphs.reduce((n, x) => n + x.text.split(/\s+/).filter(Boolean).length, 0);
  return (
    <Sheet title={`✏️ نص الجزء ${i + 1}`} close={close}>
      <label className="lbl">العنوان</label>
      <input dir="auto" value={s.heading} onChange={e => setS(x => ({ ...x, heading: e.target.value }))} />
      {s.paragraphs.map((x, k) => (
        <div className="item-ed" key={k}>
          <div className="item-hd"><b>فقرة {k + 1}{x.sourceIds.length ? <small className="hint"> · {x.sourceIds.length} مرجع محفوظ</small> : null}</b><button className="icon-btn" aria-label="حذف" onClick={() => setS(y => ({ ...y, paragraphs: y.paragraphs.filter((_, j) => j !== k) }))}>🗑</button></div>
          <textarea rows={6} dir="auto" value={x.text} onChange={e => upP(k, e.target.value)} />
        </div>
      ))}
      <button className="ghost wide" onClick={() => setS(y => ({ ...y, paragraphs: [...y.paragraphs, { text: '', sourceIds: [] }] }))}>+ فقرة جديدة</button>
      {(s as any).figure && <><label className="lbl">🖼️ تعليق الصورة</label><input dir="auto" value={(s as any).figure.caption} onChange={e => setS(x => ({ ...x, figure: { ...(x as any).figure, caption: e.target.value } } as any))} /></>}
      <label className="lbl">💡 النقطة الأهم (بتظهر في صندوق ملوّن)</label>
      <textarea rows={2} dir="auto" value={s.keyPoint || ''} onChange={e => setS(x => ({ ...x, keyPoint: e.target.value }))} />
      <p className="hint">{words} كلمة في الجزء ده. المراجع جوه كل فقرة بتفضل زي ما هي.</p>
      <button className="primary wide-btn" onClick={() => { act(ctx => applyStyle(ctx, q => { q.sections![i] = { ...s, paragraphs: s.paragraphs.filter(x => x.text.trim()) }; if (q.outline?.[i]) q.outline[i].heading = s.heading; }, 'تعديل نص الجزء ' + (i + 1))); close(); }}>حفظ ✓</button>
    </Sheet>
  );
}

/* ─────────── Chat ─────────── */

function md(text: string) {
  const lines = text.split('\n');
  return lines.map((l, i) => {
    const bullet = /^\s*[-•]\s+/.test(l);
    const parts = l.replace(/^\s*[-•]\s+/, '').split(/(\*\*[^*]+\*\*)/g).map((x, k) => x.startsWith('**') ? <b key={k}>{x.slice(2, -2)}</b> : x);
    return bullet ? <li key={i}>{parts}</li> : l.trim() ? <p key={i}>{parts}</p> : <br key={i} />;
  });
}

function Typewriter({ text, animate: initial }: { text: string; animate: boolean }) {
  const [animate] = useState(initial);
  const [n, setN] = useState(initial ? 0 : text.length);
  useEffect(() => {
    if (!animate) { setN(text.length); return; }
    const step = Math.max(2, Math.ceil(text.length / 70));
    const t = setInterval(() => setN(x => { if (x >= text.length) { clearInterval(t); return x; } return x + step; }), 16);
    return () => clearInterval(t);
  }, [text, animate]);
  return <>{md(text.slice(0, n))}{n < text.length && <span className="caret" />}</>;
}

function Chat({ p }: { p: V6Project }) {
  const end = useRef<HTMLDivElement>(null);
  const [seen] = useState(() => new Set(p.messages.map(m => m.id)));
  useEffect(() => { end.current?.scrollIntoView({ behavior: 'smooth', block: 'end' }); const t = setTimeout(() => p.messages.forEach(m => seen.add(m.id)), 1500); return () => clearTimeout(t); }, [p.messages.length, p.progress]);
  const visible = p.messages;
  return (
    <div className="chat">
      {visible.map(m => {
        const fresh = !seen.has(m.id);
        return <div key={m.id} className={`msg ${m.role} ${m.tone || ''}`}>{m.role === 'assistant' && <span className="avatar">M</span>}<div className="bubble">{m.attachments?.length ? <div className="att-line">{m.attachments.map(a => <span key={a}>📎 {a}</span>)}</div> : null}<Typewriter text={m.content} animate={fresh && m.role === 'assistant'} />{m.files?.length ? <FileButtons p={p} files={m.files} /> : null}</div></div>;
      })}
      {p.status === 'working' && p.progress && <div className="msg assistant thinking"><span className="avatar">M</span><div className="bubble"><span className="dots"><i /><i /><i /></span>{p.progress}</div></div>}
      <div ref={end} />
    </div>
  );
}

function FileButtons({ p, files }: { p: V6Project; files: string[] }) {
  const [work, setWork] = useState('');
  return (
    <div className="file-btns">
      {files.map(f => f === 'resume'
        ? <button key={f} onClick={() => window.dispatchEvent(new CustomEvent('mia-send', { detail: 'كمّل' }))}>▶️ كمّل الشغل</button>
        : f === 'make_deck_premium' || f === 'make_deck_standard'
        ? <button key={f} onClick={() => window.dispatchEvent(new CustomEvent('mia-to-deck', { detail: { mode: f === 'make_deck_standard' ? 'standard' : 'premium' } }))}>{FILE_LABELS[f]}</button>
        : f.startsWith('pick_image:')
        ? <button key={f} onClick={() => window.dispatchEvent(new CustomEvent('mia-pick-image', { detail: Number(f.split(':')[1]) }))}>🖼️ اختار الصورة ({Number(f.split(':')[1]) + 1})</button>
        : <button key={f} disabled={!!work} onClick={async () => { try { toast(await exportFile(p, f, setWork)); } catch (e) { alert((e as Error).message); } setWork(''); }}>{FILE_LABELS[f] || f} ⬇</button>)}
      {work && <small>{work}</small>}
    </div>
  );
}

/* ─────────── Composer ─────────── */

function Composer({ busy, deck, selected, clear, submit }: { busy: boolean; deck: boolean; selected: number | null; clear: () => void; submit: (t: string, att: ReadResult[]) => void }) {
  const [text, setText] = useState('');
  const [att, setAtt] = useState<(ReadResult & { busy?: string; key: string })[]>([]);
  const reading = att.some(a => a.busy);
  const attach = async (list: FileList | null) => {
    if (!list?.length || reading) return;
    if (att.length + list.length > HOMEWORK_LIMITS.attachments) {
      alert(`مسموح بـ${HOMEWORK_LIMITS.attachments} ملفات في الرسالة الواحدة.`);
      return;
    }
    for (const f of Array.from(list)) {
      const key = uid();
      setAtt(a => [...a, { key, name: f.name, text: '', warnings: [], busy: 'بقرا…' }]);
      try {
        const r: ReadResult = !deck && /^image\/(jpeg|png|webp)$/.test(f.type)
          ? { name: f.name, text: '', image: await toJpeg(f), warnings: [] }
          : await readFile(f, msg => setAtt(a => a.map(x => x.key === key ? { ...x, busy: msg } : x)));
        setAtt(a => a.map(x => x.key === key ? { ...r, key } : x));
      } catch (e) {
        setAtt(a => a.filter(x => x.key !== key));
        alert('مقدرتش أقرا ' + f.name + ': ' + (e as Error).message);
      }
    }
  };
  const ta = useRef<HTMLTextAreaElement>(null);
  const touch = typeof matchMedia !== 'undefined' && matchMedia('(pointer: coarse)').matches;
  useLayoutEffect(() => {
    const el = ta.current!;
    el.style.height = 'auto';
    el.style.height = Math.min(el.scrollHeight, 168) + 'px';
  }, [text]);
  useEffect(() => { if (selected !== null && !touch) ta.current?.focus(); }, [selected, touch]);
  const go = () => {
    const t = text.trim() || (att.length ? (att.some(a => a.image) ? 'بص على الصورة دي' : 'استخدم الملف ده') : '');
    if (!t || busy || reading) return;
    if (t.length > 4000) { alert('ارفع النص الطويل في ملف واكتب طلبك في ٤٠٠٠ حرف أو أقل.'); return; }
    if (att.some(file => file.text.length > HOMEWORK_LIMITS.chatAttachment)) {
      alert(`فيه مرفق أطول من ${HOMEWORK_LIMITS.chatAttachment.toLocaleString('en')} حرف. ابعت الجزء اللي عايز تعدّله.`);
      return;
    }
    if (att.filter(file => file.image).length > HOMEWORK_LIMITS.attachments) {
      alert(`ابعت لحد ${HOMEWORK_LIMITS.attachments} صور في الرسالة الواحدة.`);
      return;
    }
    if (!confirmFileWarnings(att)) return;
    submit(t, att.map(({ busy: _b, key: _k, ...r }) => r)); setText(''); setAtt([]);
  };
  const suggestions = deck
    ? ['خلي الأسماء بشكل منظم تحت بعض', 'خلي الخلفية لونها بيضاء', 'حوّل الشريحة 3 لجدول', 'انقل الشريحة 5 لمكان 2', 'اعمل رسمة مخصصة في الشريحة 4']
    : ['اعملي باور بوينت بريميوم بصور', 'خلي الأسماء بشكل منظم تحت بعض', 'خلي الخلفية لونها بيضاء', 'زوّد أمثلة إكلينيكية', 'زوّد مراجع أحدث'];
  return (
    <div className="composer">
      {selected !== null && <div className="target">✏️ هتعدّل: {deck ? 'الشريحة' : 'الجزء'} {selected + 1}<button onClick={clear}>×</button></div>}
      {!text && !busy && <div className="sugg">{suggestions.map(s => <button key={s} onClick={() => { setText(s); ta.current?.focus(); }}>{s}</button>)}</div>}
      {att.length > 0 && <div className="att-row">{att.map(a => (
        <span key={a.key} className="att-chip">{a.image ? <img src={a.image} alt="" /> : <b>📄</b>}<span className="att-name">{a.name}{a.busy && <small> {a.busy}</small>}</span><button onClick={() => setAtt(x => x.filter(y => y.key !== a.key))} aria-label="إزالة">×</button></span>
      ))}</div>}
      <div className="input-row">
        <label className="clip" aria-label="إرفاق ملف أو صورة">📎<input type="file" multiple accept="image/*,.pdf,.docx,.pptx,.txt,.md" onChange={e => { attach(e.target.files); e.target.value = ''; }} /></label>
        <textarea ref={ta} rows={1} value={text} dir="auto" placeholder={busy ? 'استنى ثواني، بخلّص الشغل…' : 'اكتب تعديل، أو ابعت ملف أو سكرين شوت 📎'}
          onChange={e => setText(e.target.value)}
          onKeyDown={e => { if (e.key === 'Enter' && !e.shiftKey && !touch && !e.nativeEvent.isComposing) { e.preventDefault(); go(); } }} />
        <button className="send" disabled={(!text.trim() && !att.length) || busy || reading} onClick={go} aria-label="إرسال">↑</button>
      </div>
      {!touch && <div className="kbd-hint">Enter للإرسال · Shift + Enter لسطر جديد</div>}
    </div>
  );
}
