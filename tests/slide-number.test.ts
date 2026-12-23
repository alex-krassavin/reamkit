import { describe, expect, it } from 'vitest';

import { buildPptx } from './fixtures/build-pptx';
import type { BuildPptxOptions } from './fixtures/build-pptx';
import type { BodyElement } from '@/core/document-model';
import { Ream } from '@/core/converter/ream';

// §21.1.2.2.4 `a:fld type="slidenum"` — in a text box of a master the file has "‹#›"
// for it, and every slide shows that box with its own number.

const field = (saved: string): string =>
  `<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-US"/>${saved}</a:fld>`;
const box = (runs: string): string =>
  '<p:sp><p:nvSpPr><p:cNvPr id="4" name="N"/><p:cNvSpPr txBox="1"/><p:nvPr userDrawn="1"/></p:nvSpPr>' +
  '<p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="914400" cy="457200"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
  `<p:txBody><a:bodyPr/><a:lstStyle/><a:p>${runs}</a:p></p:txBody></p:sp>`;
const page = box(`<a:r><a:t>Page </a:t></a:r>${field('<a:t>‹#›</a:t>')}`);

const wordsOf = (el: BodyElement): ReadonlyArray<string> => {
  if (el.kind !== 'shape' || !el.shape.text) return [];
  const runs = el.shape.text.content.flatMap((p) =>
    p.kind === 'paragraph' ? p.paragraph.runs : [],
  );
  return [runs.map((run) => run.text).join('')];
};
const words = (slides: ReadonlyArray<string>, options: BuildPptxOptions): ReadonlyArray<string> =>
  Ream.parse(buildPptx(slides, options)).flow.body.flatMap(wordsOf);

describe('the number of a slide in a text box', () => {
  it.each([
    ['its master', { masterSpTree: page }],
    ['its layout', { layoutSpTree: page }],
  ])('of %s', (_where, layoutMaster) => {
    expect(words(['', '', ''], { layoutMaster })).toEqual(['Page 1', 'Page 2', 'Page 3']);
  });

  it('counts from the first number the deck states, and the hidden slides with the rest', () => {
    const options = { layoutMaster: { masterSpTree: page }, hiddenSlides: [false, true, false] };
    expect(words(['', '', ''], options)).toEqual(['Page 1', 'Page 3']);
    expect(words(['', '', ''], { ...options, firstSlideNum: 0 })).toEqual(['Page 0', 'Page 2']);
  });

  it('is the slide’s own where its saved text is an older one, or none', () => {
    expect(words(['', box(field('<a:t>7</a:t>')) + box(field(''))], {})).toEqual(['2', '2']);
  });

  it('leaves every other field the text it was saved with', () => {
    const date = box('<a:fld id="{1}" type="datetime1"><a:rPr/><a:t>5/1/2020</a:t></a:fld>');
    expect(words([''], { layoutMaster: { masterSpTree: date } })).toEqual(['5/1/2020']);
  });
});
