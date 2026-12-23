import { describe, expect, it, vi } from 'vitest';
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { app } from '../server/app';
import { mockSources } from '../server/mock';
import { word } from '../src/export';
import { editableDeck } from '../src/v6/editable';
import { LAYOUTS, blankSlide, PALETTES, formatCoverNames, renderTemplate, DEFAULT_STYLE } from '../src/v6/templates';
import { DOC_THEMES, coverPage } from '../src/v6/docDesign';
import { HOMEWORK_LIMITS } from '../shared/v6Limits';
import { applyBrief } from '../src/agent/Project';
import { begin } from '../shared/intake';
import { defaults, project as blankProject } from '../shared/model';
import type { SlideState, V6Project } from '../src/v6/types';

const env = { ALLOW_LOCAL_MODE: 'true', MIA_MOCK_AI: 'true' } as any;
const call = (path: string, body: any) =>
  app.fetch(
    new Request('http://x/api/v6/' + path, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify(body),
    }),
    env
  );

describe('Pillar 1 — Research full-text & Premium Word', () => {
  it('passes open-access fullText excerpts into /research/section', async () => {
    const mock = await import('../server/mock');
    const spy = vi.spyOn(mock, 'mockAI').mockReturnValueOnce({
      id: 's1',
      heading: 'Results',
      paragraphs: [{ text: 'Exercise improved pain scores by 32%.', sourceIds: ['pmid:40000000'] }],
      tables: [],
      diagram: null,
      keyPoint: 'Progressive loading yielded 32% pain reduction.',
    });
    try {
      const src = mockSources(1).map(s => ({ ...s, fullText: 'Results: n=120 RCT showed 32% pain reduction at 12 weeks.' }));
      const ro = {
        path: 'research', topic: 'Rotator cuff', sourceMode: 'scientific', pages: 8,
        language: 'English', level: 'UG', citationStyle: 'APA', minRefs: 5, recentYears: 10,
        extras: ['tables'], instructions: '',
      };
      const res = await call('research/section', {
        options: ro, title: 'Rotator cuff', outline: ['Results'],
        section: { heading: 'Results', focus: 'Findings', words: 200 },
        index: 0, sourceIds: src.map(s => s.id), sources: src,
      });
      expect(res.status).toBe(200);
      const passed = JSON.parse(spy.mock.calls[0][2]);
      expect(passed.SOURCES[0].fullText).toContain('n=120 RCT');
    } finally {
      spy.mockRestore();
    }
  });

  it('builds a premium Word (.docx) with cover banner, TOC, Abstract, Key Point, and bullets', async () => {
    const src = mockSources(2);
    const p = blankProject('research');
    p.title = 'Shoulder Rehabilitation';
    p.settings = { ...defaults, language: 'English', citationStyle: 'APA' };
    p.sources = src;
    p.selected = src.map(s => s.id);
    p.cover = {
      enabled: true, student: 'Omar Ali', university: 'Cairo University',
      faculty: 'Physical Therapy', department: 'Ortho', course: 'MSK 301',
      professor: 'Dr. Hany', year: '2026', date: '2026-12-20',
    };
    p.doc = {
      title: 'Shoulder Rehabilitation',
      language: 'English',
      limitations: [],
      sections: [
        { id: 's0', heading: 'Abstract', paragraphs: [{ text: 'Concise study overview.', sourceIds: [src[0].id] }], tables: [], diagram: null },
        { id: 's1', heading: 'Introduction', paragraphs: [{ text: 'Intro paragraph.\n- First bullet point\n- Second bullet point', sourceIds: [src[0].id] }], tables: [], diagram: null, keyPoint: 'Load management is first-line.' } as any,
        { id: 's2', heading: 'Methods', paragraphs: [{ text: 'Assessment methods.', sourceIds: [src[1].id] }], tables: [], diagram: null },
        { id: 's3', heading: 'Conclusion', paragraphs: [{ text: 'Final synthesis.', sourceIds: [src[1].id] }], tables: [], diagram: null },
      ],
    };
    const blob = await word(p, {
      accent: '0E7C86',
      tint: 'EEF7F7',
      coverBg: '0B1B2B',
      coverInk: 'FFFFFF',
      toc: true,
      numbering: 'padded',
      headerText: 'Shoulder Rehabilitation',
      label: 'Research Paper',
      referencesPage: true,
    });
    expect(blob.size).toBeGreaterThan(3000);
    const zip = await JSZip.loadAsync(await blob.arrayBuffer());
    const docXml = await zip.file('word/document.xml')!.async('string');
    expect(docXml).toContain('Cairo University');
    expect(docXml).toContain('Table of Contents');
    expect(docXml).toContain('Load management is first-line.');
    expect(docXml).toContain('First bullet point');
    expect(docXml).toContain('w:numPr'); // genuine Word bullet list
    expect(docXml).toContain('01  Introduction');
    expect(zip.file('word/header1.xml')).toBeTruthy();
  });

  it('removes hardcoded model names from server/v6.ts', () => {
    const src = readFileSync('server/v6.ts', 'utf8');
    expect(src).not.toContain('openai/gpt-4.1-mini');
    expect(src).not.toContain('google/gemini-2.5-flash-lite');
  });
});

describe('Pillar 2 — PowerPoint Premium, Native Editable PPTX & Chat Control', () => {
  it('defaults deck briefs to premium quality, full writer, and auto web images', () => {
    const b = begin('deck', 'اعمل عرض عن القلب 10 شرائح');
    expect(b.quality).toBe('premium');
    expect(b.webImages).toBe(true);
    const proj: V6Project = {
      id: 'd1', kind: 'deck', title: 'Heart', createdAt: '', updatedAt: '',
      status: 'working', progress: '', messages: [], sources: [],
      cover: { student: '', university: '', faculty: '', course: '', professor: '', date: '' },
    };
    const premiumProj = applyBrief({ ...proj }, b);
    expect(premiumProj.dk?.premium).toBe(true);
    expect(premiumProj.dk?.hybrid).toBe(false);
    expect(premiumProj.dk?.webImages).toBe(true);
    const fastProj = applyBrief({ ...proj }, { ...b, quality: 'fast' });
    expect(fastProj.dk?.premium).toBe(false);
    expect(fastProj.dk?.hybrid).toBe(true);
  });

  it('exports all 18 layouts as genuine native editable PPTX (text, table, chart, notes)', async () => {
    const slides: SlideState[] = LAYOUTS.map((layout, idx) => ({
      plan: { title: `Slide ${idx + 1} ${layout}`, layout, keyMessage: 'Key message', content: 'Content', custom: false },
      data: {
        ...blankSlide(layout),
        title: `Native Title ${layout}`,
        subtitle: 'Subtitle text',
        value: '78%',
        label: 'Key takeaway insight',
        quote: 'Evidence guides every decision.',
        author: 'Dr. Smith',
        source: 'Source: Smith 2024',
        headers: ['Test', 'Sensitivity', 'Specificity'],
        rows: [['Painful arc', '0.53', '0.76'], ['Belly press', '0.40', '0.98']],
        left: { title: 'Group A', items: ['Point A1', 'Point A2'] },
        right: { title: 'Group B', items: ['Point B1', 'Point B2'] },
        items: [
          { icon: 'activity', title: 'Alpha', text: 'First detail', value: '45' },
          { icon: 'target', title: 'Beta', text: 'Second detail', value: '72' },
          { icon: 'layers', title: 'Gamma', text: 'Third detail', value: '60' },
          { icon: 'lightbulb', title: 'Delta', text: 'Fourth detail', value: '88' },
        ],
      },
      html: '',
      notes: `Speaker note for ${layout}`,
      status: 'done',
    }));
    const theme = { ...PALETTES[1].theme, headingFont: 'Montserrat', bodyFont: 'Inter' };
    const blob = await editableDeck('Native Test Deck', slides, theme, false, () => {}, {
      cover: { presenter: 'Dr. Omar', institution: 'Cairo Univ', date: '2026' },
    });
    expect(blob.size).toBeGreaterThan(10000);
    const zip = await JSZip.loadAsync(await blob.arrayBuffer());
    const slideFiles = Object.keys(zip.files).filter(k => /^ppt\/slides\/slide\d+\.xml$/.test(k));
    expect(slideFiles).toHaveLength(LAYOUTS.length);
    const slideXmls = await Promise.all(slideFiles.map(k => zip.file(k)!.async('string')));
    const combined = slideXmls.join('\n');
    expect(combined).toContain('<a:t>Native Title cards</a:t>');
    expect(combined).toContain('<a:tbl>'); // genuine native PowerPoint table
    expect(Object.keys(zip.files).some(k => /^ppt\/charts\/chart\d+\.xml$/.test(k))).toBe(true); // genuine native chart
    expect(Object.keys(zip.files).some(k => /^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(k))).toBe(true); // speaker notes
  });

  it('routes chat reorder and design_slide actions properly', async () => {
    const r1: any = await (await call('edit/understand', {
      message: 'انقل الشريحة 5 لمكان 2',
      kind: 'deck',
      items: ['1', '2', '3', '4', '5'],
      history: [],
      selected: null,
    })).json();
    expect(r1.action).toBe('reorder');
    expect(r1.targets).toEqual([5, 2]);

    const r2: any = await (await call('edit/understand', {
      message: 'اعمل رسمة مخصصة في الشريحة 3',
      kind: 'deck',
      items: ['1', '2', '3', '4'],
      history: [],
      selected: null,
    })).json();
    expect(r2.action).toBe('design_slide');
    expect(r2.targets).toEqual([3]);
  });
});

describe('Round 2 — Scale Limits, White Themes, Organized Cover Names & Open Layouts', () => {
  it('supports up to 80 slides, 100 research pages, 36 sections, and 15 deck images', () => {
    expect(HOMEWORK_LIMITS.deckSlides).toBe(80);
    expect(HOMEWORK_LIMITS.researchPages).toBe(100);
    expect(HOMEWORK_LIMITS.researchSections).toBe(36);
    expect(HOMEWORK_LIMITS.deckImages).toBe(15);
    const bDeck = begin('deck', 'عرض شامل 80 شريحة');
    expect(bDeck.n).toBe(80);
    const bRes = begin('research', 'بحث مطوّل 100 صفحة');
    expect(bRes.n).toBe(100);
  });

  it('formats multi-student cover names cleanly across list, columns, and inline modes', () => {
    const five = 'Omar Ali, Sara Hassan, Karim Nabil, Mona Samir, Youssef Adel';
    expect(formatCoverNames(five, 'auto').mode).toBe('columns');
    expect(formatCoverNames(five, 'auto').names).toHaveLength(5);
    expect(formatCoverNames(five, 'list').mode).toBe('list');
    expect(formatCoverNames('Omar Ali, Sara Hassan', 'auto').mode).toBe('list');
    expect(formatCoverNames('Omar Ali', 'auto').mode).toBe('inline');

    const html = renderTemplate(
      { ...blankSlide('cover'), title: 'Knee OA Rehab' },
      1, 50,
      { ...DEFAULT_STYLE, palette: 'pure-white', nameLayout: 'list' },
      false,
      { presenter: five, institution: 'Cairo University', date: '2026' }
    );
    expect(html).toContain('class="names list"');
    expect(html).toContain('Youssef Adel');
  });

  it('rotates cards across 3 distinct visual archetypes and renders editorial image_points', () => {
    const cardData = {
      ...blankSlide('cards'),
      title: 'Key Mechanisms',
      items: [
        { icon: 'activity', title: 'A', text: 'First', value: '' },
        { icon: 'target', title: 'B', text: 'Second', value: '' },
        { icon: 'layers', title: 'C', text: 'Third', value: '' },
        { icon: 'lightbulb', title: 'D', text: 'Fourth', value: '' },
      ],
    };
    const v0 = renderTemplate(cardData, 3, 50, DEFAULT_STYLE, false, { presenter: '', institution: '', date: '' });
    const v1 = renderTemplate(cardData, 4, 50, DEFAULT_STYLE, false, { presenter: '', institution: '', date: '' });
    const v2 = renderTemplate(cardData, 5, 50, DEFAULT_STYLE, false, { presenter: '', institution: '', date: '' });
    expect(v0).toContain('cd-pillar');
    expect(v1).toContain('cd-bento');
    expect(v2).toContain('cd-open');

    const ip = renderTemplate(
      { ...cardData, layout: 'image_points', imageQuery: 'knee joint anatomy' },
      6, 50, DEFAULT_STYLE, false, { presenter: '', institution: '', date: '' }
    );
    expect(ip).toContain('num-dot');
    expect(ip).not.toContain('<li class="card">');
  });

  it('exposes pure-white palette and white doc theme, and maps chat cover/background requests', async () => {
    expect(PALETTES[0].id).toBe('pure-white');
    expect(PALETTES[0].theme.bg).toBe('#FFFFFF');
    expect(DOC_THEMES.white.cover).toBe('#FFFFFF');

    const docCover = coverPage(
      {
        id: 'r1', kind: 'research', title: 'Knee OA', createdAt: '', updatedAt: '',
        status: 'ready', progress: '', messages: [], sources: [],
        cover: { student: 'Ali, Mona, Karim, Sara, Omar', university: 'Cairo Univ', faculty: 'PT', course: 'MSK', professor: 'Dr. Hany', date: '2026' },
        docFormat: { numbering: 'padded', lineSpacing: 'auto', margins: 'normal', pageNumber: 'end', toc: true, abstract: true, header: '', nameLayout: 'list' },
      },
      DOC_THEMES.white, false, null
    );
    expect(docCover).toContain('background:#FFFFFF');
    expect(docCover).toContain('class="snames list"');

    const covRes: any = await (await call('cover/edit', {
      kind: 'deck',
      instruction: 'خلي الأسماء بشكل منظم تحت بعض وخلي الخلفية لونها بيضاء',
      current: { title: 'Test', student: 'A, B, C' },
    })).json();
    expect(covRes.nameLayout).toBe('list');
    expect(covRes.coverBg).toBe('white');

    const fmtRes: any = await (await call('doc/format', {
      instruction: 'خلي الخلفية بيضاء',
      current: {},
    })).json();
    expect(fmtRes.theme).toBe('white');

    const stRes: any = await (await call('deck/style', {
      instruction: 'خلي الخلفية بيضاء',
      current: {},
    })).json();
    expect(stRes.palette).toBe('pure-white');
  });

  it('exports native PPTX with organized cover names and white palette cleanly', async () => {
    const slides: SlideState[] = [
      {
        plan: { title: 'Cover', layout: 'cover', keyMessage: '', content: '', custom: false },
        data: { ...blankSlide('cover'), title: 'Knee Osteoarthritis Rehab', subtitle: 'Evidence Summary', label: 'Physiotherapy' },
        html: '', notes: '', status: 'done',
      },
      {
        plan: { title: 'Mechanisms', layout: 'cards', keyMessage: '', content: '', custom: false },
        data: {
          ...blankSlide('cards'), title: 'Core Mechanisms',
          items: [
            { icon: 'activity', title: 'Cartilage Loss', text: 'Matrix degradation', value: '' },
            { icon: 'target', title: 'Inflammation', text: 'Synovial cytokines', value: '' },
            { icon: 'layers', title: 'Biomechanics', text: 'Joint overload', value: '' },
          ],
        },
        html: '', notes: '', status: 'done',
      },
    ];
    const theme = { ...PALETTES[0].theme, headingFont: 'Montserrat', bodyFont: 'Inter' };
    const blob = await editableDeck('White Deck', slides, theme, false, () => {}, {
      style: { ...DEFAULT_STYLE, palette: 'pure-white', nameLayout: 'list' },
      cover: { presenter: 'Omar Ali, Sara Hassan, Karim Nabil, Mona Samir, Youssef Adel', institution: 'Cairo University', date: '2026' },
    });
    const zip = await JSZip.loadAsync(await blob.arrayBuffer());
    const slide1 = await zip.file('ppt/slides/slide1.xml')!.async('string');
    expect(slide1).toContain('1. Omar Ali');
    expect(slide1).toContain('5. Youssef Adel');
  });

  it('rejects non-English Wikimedia diagrams (e.g. Turkish tr) and suggests image queries via /deck/image-suggestions', async () => {
    const { pickCandidates } = await import('../server/images');
    const fakeJson = {
      query: {
        pages: {
          '1': {
            title: 'File:Knee diagram tr.svg',
            imageinfo: [{ thumburl: 'https://upload.wikimedia.org/a.png', width: 800, height: 800, thumbwidth: 800, thumbheight: 800, mime: 'image/png', extmetadata: { LicenseShortName: { value: 'CC BY 3.0' }, ImageDescription: { value: 'Knee anatomy diagram' } } }],
          },
          '2': {
            title: 'File:Sagittal Knee Joint Anatomy.png',
            imageinfo: [{ thumburl: 'https://upload.wikimedia.org/b.png', width: 800, height: 800, thumbwidth: 800, thumbheight: 800, mime: 'image/png', extmetadata: { LicenseShortName: { value: 'Public domain' }, ImageDescription: { value: 'Knee joint anatomy diagram' } } }],
          },
        },
      },
    };
    const picked = pickCandidates(fakeJson, 'knee anatomy');
    expect(picked.map(x => x.title)).toEqual(['Sagittal Knee Joint Anatomy.png']);

    const sugRes = await call('deck/image-suggestions', { topic: 'Knee Osteoarthritis Rehabilitation', slides: 20, language: 'English' });
    expect(sugRes.status).toBe(200);
    const sug: any = await sugRes.json();
    expect(sug.suggestions.length).toBeGreaterThanOrEqual(4);
    expect(sug.suggestions[0].query).toBeTruthy();
    expect(sug.suggestions[0].placement).toBeTruthy();

    const defRes = await call('defense-kit', {
      kind: 'deck',
      title: 'Knee Osteoarthritis Rehabilitation',
      language: 'English',
      scriptLanguage: 'Arabic',
      content: 'Slide 1: Knee OA biomechanics and progressive quadriceps loading improve pain and function.',
    });
    expect(defRes.status).toBe(200);
    const def: any = await defRes.json();
    expect(def.script.length).toBeGreaterThanOrEqual(2);
    expect(def.questions.length).toBeGreaterThanOrEqual(5);
  });
});
