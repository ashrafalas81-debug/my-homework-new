import { useEffect, useState } from 'react';
import { api } from '../store';
import { toJpeg } from './readFile';
import { curatedVisuals } from './curatedVisuals';

export type PickedImage = { data: string; credit: string; width: number; height: number; title?: string };

type Item = { thumb: string; full: string; title: string; credit: string; license: string; source: string; page: string };

/** Loads any image URL (data/svg/png) into a JPEG data URL with its size. */
async function normalise(url: string): Promise<PickedImage & { credit: '' }> {
  const img = new Image();
  img.crossOrigin = 'anonymous';
  await new Promise<void>((res, rej) => { img.onload = () => res(); img.onerror = () => rej(new Error('مقدرتش أفتح الصورة.')); img.src = url; });
  const w = img.naturalWidth || 800, h = img.naturalHeight || 600;
  const canvas = document.createElement('canvas');
  const k = Math.min(1, 1600 / Math.max(w, h));
  canvas.width = Math.round(w * k); canvas.height = Math.round(h * k);
  const ctx = canvas.getContext('2d')!;
  ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, canvas.width, canvas.height);
  ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
  return { data: await toJpeg(canvas), credit: '', width: canvas.width, height: canvas.height };
}

/**
 * Student-controlled image choice: search licensed libraries (NIH Open-i + Wikimedia Commons),
 * jump straight to Google Images using the topic-anchored query, upload their own picture, or choose no image.
 */
export function ImagePicker({ query, topic, title, onPick, close, allowNone = true, recommendation, autoSearch = true }: { query: string; topic?: string; title: string; onPick: (img: PickedImage | null) => void; close: () => void; allowNone?: boolean; recommendation?: string; autoSearch?: boolean; reverseEnabled?: boolean }) {
  const [q, setQ] = useState(query);
  const [items, setItems] = useState<Item[] | null>(null);
  const [busy, setBusy] = useState('');
  const [err, setErr] = useState('');
  const search = async (text: string) => {
    if (text.trim().length < 2) return;
    setItems(null); setErr(''); setBusy('بدوّر في مكتبات NIH و Wikimedia…');
    const local = curatedVisuals(text);
    if (local.length) setItems(local);
    try { const r = await api('v6/images/search', { query: text.trim().slice(0, 110) }); setItems([...local, ...(r.results || [])]); if (!local.length && !r.results?.length) setErr('ملقيتش صور مناسبة في المكتبة. جرّب الروابط المباشرة لـ Google Images فوق وحمّل الصورة ثم ارفعها هنا.'); }
    catch (e) { setErr((e as Error).message); setItems(local); }
    setBusy('');
  };
  useEffect(() => { if (autoSearch && query.trim().length >= 2) search(query); else setItems([]); }, []);
  const choose = async (it: Item) => {
    setBusy('بنزّل الصورة…');
    try {
      const url = it.full.startsWith('/medical-visuals/') ? it.full : (await api('v6/images/fetch', { url: it.full })).data;
      const img = await normalise(url);
      onPick({ ...img, credit: it.credit, title: it.title });
      close();
    } catch (e) { setErr((e as Error).message); }
    setBusy('');
  };
  const upload = async (f: File | undefined) => {
    if (!f) return;
    setBusy('بجهز صورتك…');
    const url = URL.createObjectURL(f);
    try { const img = await normalise(url); onPick({ ...img, title: f.name.replace(/\.[^.]+$/, '') }); close(); }
    catch (e) { setErr((e as Error).message); }
    finally { URL.revokeObjectURL(url); }
    setBusy('');
  };
  const cleanTopic = (topic || '').split(/[:—–]/)[0].trim().slice(0, 60);
  const googleLinks = [...new Set([
    q.trim(),
    ...(cleanTopic ? [`${cleanTopic} anatomy diagram`, `${cleanTopic} clinical illustration`] : []),
  ].filter(Boolean))].slice(0, 3);

  return (
    <div className="sheet-bg" onClick={close}>
      <div className="sheet picker" onClick={e => e.stopPropagation()} dir="rtl">
        <div className="sheet-hd"><b>🖼️ {title}</b><button className="icon-btn" onClick={close} aria-label="إغلاق">✕</button></div>
        <div className="sheet-body">
          {recommendation && <p className="hint"><strong>الموصى به</strong><br />{recommendation}</p>}
          <form className="pick-search" onSubmit={e => { e.preventDefault(); search(q); }}>
            <input dir="auto" value={q} onChange={e => setQ(e.target.value)} placeholder="ابحث بالإنجليزي: trigger point anatomy" />
            <button className="primary">بحث</button>
          </form>
          <div style={{ display: 'grid', gap: 6, marginBlock: 8, padding: '10px 12px', borderRadius: 12, background: '#f1f8f7', border: '1px solid #d5e8e5' }}>
            <small style={{ fontWeight: 700, color: '#0e6b65' }}>🌐 بحث مباشر في Google Images (حمّل الصورة وارفعها فوراً):</small>
            <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
              {googleLinks.map(term => (
                <a key={term} className="ghost" dir="ltr" style={{ padding: '5px 10px', fontSize: 12.5, textDecoration: 'none' }}
                  href={'https://www.google.com/search?udm=2&q=' + encodeURIComponent(term)} target="_blank" rel="noopener noreferrer">
                  Google: {term}
                </a>
              ))}
            </div>
          </div>
          <div className="pick-actions">
            <label className="ghost">📷 ارفع صورة من جهازك<input type="file" accept="image/*" onChange={e => upload(e.target.files?.[0])} /></label>
            {allowNone && <button className="ghost" onClick={() => { onPick(null); close(); }}>🚫 من غير صورة</button>}
          </div>
          {busy && <p className="hint">⏳ {busy}</p>}
          {err && <p className="hint">{err}</p>}
          {!items && <div className="pick-grid">{Array.from({ length: 6 }, (_, i) => <span key={i} className="pick-ph" />)}</div>}
          {items && items.length > 0 && <div className="pick-grid">{items.map((it, i) => (
            <div key={i}><button className="pick-item" onClick={() => choose(it)} disabled={!!busy} title={it.credit}>
              <img src={/^https:\/\/(upload|thumb)\.wikimedia\.org\//i.test(it.thumb) ? '/api/image-thumb?url=' + encodeURIComponent(it.thumb) : it.thumb} alt={it.title} loading="lazy" onError={e => { const card = e.currentTarget.closest('div') as HTMLElement | null; if (card) card.style.display = 'none'; }} />
              <small>{it.source} · {it.license}</small>
            </button>{/^https:\/\//i.test(it.page) && <a href={it.page} target="_blank" rel="noopener noreferrer">المصدر والترخيص</a>}</div>
          ))}</div>}
          <p className="hint">صور المكتبة مرخّصة من NIH Open-i وWikimedia Commons ويتحط مصدرها تلقائيًا تحت الصورة.</p>
        </div>
      </div>
    </div>
  );
}
