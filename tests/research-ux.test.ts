import { describe, expect, it } from 'vitest';
import { Section } from '../shared/model';
import { EditPlan } from '../server/v6';
import { researchImageQuery } from '../src/v6/engine';
import { FILE_LABELS, filesFor } from '../src/v6/exportFile';
import { app } from '../server/app';

describe('research UX upgrades', () => {
  it('anchors section image queries to the research topic first', () => {
    const q1 = researchImageQuery('Trigger Point: Pathophysiology and Physiotherapy Management', 'Introduction of Anatomy and Physiology');
    expect(q1.toLowerCase()).toContain('trigger point');
    expect(q1.toLowerCase()).not.toMatch(/^introduction/);

    const q2 = researchImageQuery('Myofascial Trigger Point', 'Referred Pain Patterns and Clinical Examination');
    expect(q2.toLowerCase()).toContain('trigger point');
    expect(q2.length).toBeLessThanOrEqual(65);
  });

  it('supports all 6 varied PDF diagram kinds in Section schema', () => {
    for (const kind of ['flow', 'cycle', 'hierarchy', 'timeline', 'comparison', 'cards'] as const) {
      const parsed = Section.parse({
        id: 's1',
        heading: 'Test',
        paragraphs: [{ text: 'Body text', sourceIds: [] }],
        tables: [],
        diagram: { kind, title: 'Sample', nodes: ['A', 'B', 'C'] },
      });
      expect(parsed.diagram?.kind).toBe(kind);
    }
  });

  it('supports make_deck action in EditPlan schema', () => {
    const parsed = EditPlan.parse({
      action: 'make_deck',
      targets: [],
      instruction: 'premium',
      files: [],
      reply: 'تمام، هجهّزلك عرض PowerPoint بريميوم من البحث ده.',
    });
    expect(parsed.action).toBe('make_deck');
  });

  it('exposes plain Word and PowerPoint outputs for research projects', () => {
    expect(FILE_LABELS.word_plain).toContain('Word');
    expect(FILE_LABELS.make_deck_premium).toContain('PowerPoint');
    expect(FILE_LABELS.make_deck_standard).toContain('PowerPoint');
    const researchFiles = filesFor({ kind: 'research' } as any);
    expect(researchFiles).toContain('premium_pdf');
    expect(researchFiles).toContain('classic_pdf');
    expect(researchFiles).toContain('word');
    expect(researchFiles).toContain('word_plain');
    expect(researchFiles).toContain('make_deck_premium');
    expect(researchFiles).toContain('make_deck_standard');
  });

  it('accepts outputs, webImages, and deckSlides on /api/v6/research/plan', async () => {
    const res = await app.request(
      '/api/v6/research/plan',
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          path: 'research',
          topic: 'Trigger Point Management',
          sourceMode: 'scientific',
          pages: 5,
          language: 'English',
          level: 'Undergraduate (years 3–5)',
          citationStyle: 'APA',
          minRefs: 5,
          recentYears: 10,
          extras: ['abstract', 'tables', 'diagrams'],
          instructions: '',
          outputs: ['premium_pdf', 'word', 'word_plain', 'pptx_premium'],
          webImages: true,
          deckSlides: 12,
        }),
      },
      { ALLOW_LOCAL_MODE: 'true', MIA_MOCK_AI: 'true' } as any,
    );
    expect(res.ok).toBe(true);
    const data = await res.json();
    expect(Array.isArray(data.sections)).toBe(true);
  });

  it('accepts all 7 research output files on /api/v6/edit/understand', async () => {
    const res = await app.request(
      '/api/v6/edit/understand',
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          batch: true,
          message: 'اعملي من البحث ده PowerPoint بريميوم بصور',
          kind: 'research',
          items: ['Introduction', 'Pathophysiology', 'Conclusion'],
          history: [],
          selected: null,
          files: filesFor({ kind: 'research' } as any),
        }),
      },
      { ALLOW_LOCAL_MODE: 'true', MIA_MOCK_AI: 'true' } as any,
    );
    expect(res.status).toBe(200);
  });

  it('completely removes lab-report route and local routing', async () => {
    const { readView } = await import('../src/routes');
    const { local } = await import('../shared/agent');
    expect(readView('/lab-report')).toEqual({ name: 'missing' });
    expect(local('تقرير معمل')).not.toBe('lab');
  });

  it('rejects disallowed hosts on /api/image-thumb to prevent SSRF', async () => {
    const res = await app.request('/api/image-thumb?url=' + encodeURIComponent('https://evil.example.com/x.png'), {}, { ALLOW_LOCAL_MODE: 'true' } as any);
    expect(res.status).toBe(403);
  });

  it('requires both words on 2-word image queries so Trigger Pond does not match Trigger Point', async () => {
    const { pickCandidates } = await import('../server/images');
    const hits = pickCandidates({
      query: {
        pages: {
          1: {
            title: 'File:The_Trigger_Pond_pub.jpg',
            imageinfo: [{ thumburl: 'https://upload.wikimedia.org/a.jpg', mime: 'image/jpeg', width: 800, height: 600, extmetadata: { LicenseShortName: { value: 'CC BY 4.0' }, ImageDescription: { value: 'A pub photo' } } }],
          },
          2: {
            title: 'File:Trigger_Point_Complex.png',
            imageinfo: [{ thumburl: 'https://upload.wikimedia.org/b.png', mime: 'image/png', width: 800, height: 600, extmetadata: { LicenseShortName: { value: 'CC BY-SA 3.0' }, ImageDescription: { value: 'Myofascial trigger point anatomy diagram' } } }],
          },
        },
      },
    }, 'Trigger Point');
    expect(hits.map(h => h.title)).toEqual(['Trigger_Point_Complex.png']);
  });

  it('exposes rotate, number, and remove operations on PDF converter outputs', async () => {
    const { outputs } = await import('../src/convert/formats');
    expect(outputs.pdf).toContain('pdf-rotate');
    expect(outputs.pdf).toContain('pdf-number');
    expect(outputs.pdf).toContain('pdf-remove');
  });
});
