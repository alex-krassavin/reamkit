import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { PNG, p, picture } from './fixtures/wrapped-text';
import type { FloatAnchor } from '@/core/document-model';

import { OpcPackage } from '@/core/opc';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

const UP = [
  [10800, 0],
  [21600, 21600],
  [0, 21600],
] as const;

describe('the outline of a tight wrap in a .docx (§20.4.2.16 wrapPolygon)', () => {
  const floatOf = (body: string): FloatAnchor | undefined => {
    const { doc } = readDocx(buildDocxFromBody(body, { images: { rIdP: PNG } }));
    const image = doc.body.find((el) => el.kind === 'image');
    const back = readDocx(writeDocx(doc).bytes).doc.body.find((el) => el.kind === 'image');
    const [read, again] = [image, back].map((el) =>
      el?.kind === 'image' ? el.image.float : undefined,
    );
    expect(again?.wrap).toBe(read?.wrap);
    if (read?.wrapPolygon) expect(again?.wrapPolygon).toEqual(read.wrapPolygon);
    return read;
  };

  it('is read and written back', () => {
    const closed = [...UP, UP[0]];
    expect(floatOf(p(picture({ wrap: 'Tight', outline: UP })))).toMatchObject({
      wrap: 'tight',
      wrapPolygon: closed,
    });
    expect(floatOf(p(picture({ wrap: 'Through', outline: UP })))?.wrap).toBe('through');
    expect(floatOf(p(picture()))?.wrapPolygon).toBeUndefined();
    // Two points make none.
    const [first, second] = UP;
    const two = p(picture({ wrap: 'Tight', outline: [first, second] })).replace(
      '<wp:lineTo x="10800" y="0"/></wp:wrapPolygon>',
      '</wp:wrapPolygon>',
    );
    expect(floatOf(two)).toMatchObject({ wrap: 'tight' });
    expect(floatOf(two)?.wrapPolygon).toBeUndefined();
  });

  it('is written as the drawing’s box where none is stated, for the schema asks for one', () => {
    const bare = p(picture({ wrap: 'Tight' })).replace(/<wp:wrapPolygon.*<\/wp:wrapPolygon>/u, '');
    const { doc } = readDocx(buildDocxFromBody(bare, { images: { rIdP: PNG } }));
    const xml = new TextDecoder().decode(
      OpcPackage.open(writeDocx(doc).bytes).getPart('word/document.xml'),
    );
    expect(xml).toContain(
      '<wp:wrapTight wrapText="bothSides"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/>',
    );
  });
});
