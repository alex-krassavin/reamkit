/**
 * Letters shown in capitals (§17.3.2.5 `w:caps`, §17.3.2.33 `w:smallCaps`, §21.1.2.3.9
 * `@cap`) in HTML: the text stays as the file has it, and small capitals are as large as on
 * the page.
 */
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import { Ream } from '@/core/converter/ream';

/** The words of a file in HTML, with the tags in them and the looks of their own. */
async function wordsOf(bytes: Uint8Array): Promise<{ looks: string; html: string }> {
  const html = new TextDecoder().decode(await Ream.parse(bytes).convert('html'));
  const [, looks, words] = /<span style="([^"]*)">([AM].*?)<\/p>/su.exec(html)!;
  return { looks: looks!, html: words!.replace(/<\/span>(?:<\/sup>)?$/u, '') };
}

const inWord = (rPr: string, text = 'Ab c'): Promise<{ looks: string; html: string }> =>
  wordsOf(
    buildDocxFromBody(
      `<w:p><w:r><w:rPr><w:sz w:val="22"/>${rPr}</w:rPr><w:t>${text}</w:t></w:r></w:p>`,
    ),
  );

const onSlide = (cap: string): Promise<{ looks: string; html: string }> =>
  wordsOf(
    buildPptx([
      '<p:sp><p:nvSpPr><p:cNvPr id="2" name="B"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
        `<p:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-US" sz="1800" cap="${cap}"/><a:t>Ab c</a:t></a:r></a:p></p:txBody></p:sp>`,
    ]),
  );

describe('capitals in HTML', () => {
  it('are shown and not written: the text stays as it is stored', async () => {
    for (const { looks, html } of [await inWord('<w:caps/>'), await onSlide('all')]) {
      expect(looks).toContain('text-transform:uppercase');
      expect(html).toBe('Ab c');
    }
    expect((await inWord('')).looks).not.toContain('text-transform');
    // Capitals go before small ones, as on the page.
    expect((await inWord('<w:caps/><w:smallCaps/>')).html).toBe('Ab c');
  });

  it('are small in the size Word has for them, its spaces too', async () => {
    // Four fifths of 11 pt, to the nearest half point.
    const { looks, html } = await inWord('<w:smallCaps/>');
    expect(looks).toContain('font-size:11pt');
    expect(looks).not.toContain('text-transform');
    expect(html).toBe('A<span style="font-size:9pt;text-transform:uppercase">b c</span>');
    const small = (text: string): string =>
      `<span style="font-size:9pt;text-transform:uppercase">${text}</span>`;
    expect((await inWord('<w:smallCaps/>', 'A 1B')).html).toBe(`A${small(' ')}1B`);
    // Word has no capital for "ß".
    expect((await inWord('<w:smallCaps/>', 'Maß')).html).toBe(
      `M${small('a')}<span style="font-size:9pt">ß</span>`,
    );
  });

  it('are small on a slide by four fifths, its spaces not', async () => {
    const small = (text: string): string =>
      `<span style="font-size:14.4pt;text-transform:uppercase">${text}</span>`;
    expect((await onSlide('small')).html).toBe(`A${small('b')} ${small('c')}`);
  });

  it('are smaller still where they are raised', async () => {
    const plain = await inWord('<w:vertAlign w:val="superscript"/>');
    const both = await inWord('<w:smallCaps/><w:vertAlign w:val="superscript"/>');
    const sizeIn = (css: string): number => Number(/font-size:([\d.]+)pt/u.exec(css)![1]);
    expect(sizeIn(both.looks)).toBe(sizeIn(plain.looks));
    expect(sizeIn(both.html)).toBeCloseTo((sizeIn(plain.looks) * 9) / 11, 1);
  });
});
