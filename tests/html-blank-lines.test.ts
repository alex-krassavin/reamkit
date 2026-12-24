/**
 * A last line without words in HTML: blanks alone, or nothing after a break. The page has a
 * line there as high as the paragraph's mark, and a browser leaves none (CSS 2.1 §9.4.2).
 */
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import { Ream } from '@/core/converter/ream';

/** The last paragraph of a file in HTML: its own looks, and what is in it. */
async function paragraphOf(bytes: Uint8Array): Promise<{ looks: string; html: string }> {
  const page = new TextDecoder().decode(await Ream.parse(bytes).convert('html'));
  const [, looks = '', html = ''] = [...page.matchAll(/<p(?: style="([^"]*)")?>(.*?)<\/p>/gsu)].at(
    -1,
  )!;
  return { looks, html };
}

const size = (halfPoints: number): string => `<w:rPr><w:sz w:val="${halfPoints}"/></w:rPr>`;
const run = (halfPoints: number, inner: string): string => `<w:r>${size(halfPoints)}${inner}</w:r>`;
const blanks = (n: number): string => `<w:t xml:space="preserve">${' '.repeat(n)}</w:t>`;
const inWord = (mark: number, runs: string): ReturnType<typeof paragraphOf> =>
  paragraphOf(buildDocxFromBody(`<w:p><w:pPr>${size(mark)}</w:pPr>${runs}</w:p>`));

const onSlide = (inner: string): ReturnType<typeof paragraphOf> =>
  paragraphOf(
    buildPptx([
      '<p:sp><p:nvSpPr><p:cNvPr id="2" name="B"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
        `<p:txBody><a:bodyPr/><a:p>${inner}</a:p></p:txBody></p:sp>`,
    ]),
  );
const words = (sz: number, text: string): string =>
  `<a:r><a:rPr lang="en-US" sz="${sz}"/><a:t>${text}</a:t></a:r>`;

describe('a paragraph of blanks alone in HTML', () => {
  it('has a line of its mark in a Word document, whatever the size of the blanks', async () => {
    const { looks, html } = await inWord(16, run(40, blanks(3)));
    expect(looks).toContain('font-size:8pt');
    expect(looks).toContain('white-space:pre-wrap');
    // The blanks stay, for a line drawn under them, and leave the height to the mark.
    expect(html).toMatch(/font-size:20pt;line-height:0"> {3}</u);
  });

  it('has a line of its tallest blank on a slide', async () => {
    const { looks } = await onSlide(
      `${words(1800, '  ')}${words(3200, ' ')}<a:endParaRPr lang="en-US" sz="1200"/>`,
    );
    expect(looks).toContain('font-size:32pt');
    expect(looks).toContain('white-space:pre-wrap');
  });

  it('is left as it was where something stands on the line', async () => {
    expect((await inWord(16, run(40, '<w:t>a b </w:t>'))).looks).not.toContain('pre-wrap');
    expect((await inWord(16, run(40, '<w:t>\u00a0</w:t>'))).looks).not.toContain('pre-wrap');
    for (const nothing of ['', run(40, '<w:t></w:t>')]) {
      const { looks, html } = await inWord(16, nothing);
      expect(looks).not.toContain('pre-wrap');
      expect(html).toBe('&nbsp;');
    }
  });
});

describe('a break at the end of a paragraph in HTML', () => {
  it("leaves a line of the paragraph's mark after it", async () => {
    const { looks, html } = await inWord(16, run(40, '<w:t>x</w:t><w:br/>'));
    expect(looks).toContain('font-size:20pt');
    expect(html).toMatch(/x<br\/><\/span><span style="display:block;[^"]*">&nbsp;<\/span>$/u);
    expect(/display:block;[^"]*font-size:([^;]*)/u.exec(html)![1]).toBe('8pt');
  });

  it('leaves it on a slide too, and keeps the blanks after the break on it', async () => {
    const { html } = await onSlide(
      `${words(1000, 'x')}<a:br><a:rPr lang="en-US" sz="1000"/></a:br>${words(2800, '  ')}`,
    );
    expect(html).toMatch(/<span style="display:block;white-space:pre-wrap;[^"]*font-size:28pt/u);
    expect(html).toMatch(/> {2}<\/span><\/span>$/u);
  });

  it('is as high as the break where nothing stands before it', async () => {
    const { looks, html } = await inWord(36, run(4, '<w:br/>'));
    expect(looks).toContain('font-size:2pt');
    expect(html).toContain('font-size:18pt');
  });

  it('leaves none where a word follows', async () => {
    expect((await inWord(16, run(40, '<w:br/><w:t>x</w:t>'))).html).not.toContain('display:block');
  });
});
