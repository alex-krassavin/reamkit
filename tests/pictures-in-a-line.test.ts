import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { ResourceStore } from '@/core/ir';
import { OpcPackage } from '@/core/opc';
import { defaultColorResolver } from '@/core/drawingml/colors';
import { parseDocument } from '@/word';

const V = 'xmlns:v="urn:schemas-microsoft-com:vml"';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';

/** An embedded object's preview, `widthPt` wide so that a test can tell which it is. */
const object = (widthPt: number, style = ''): string =>
  `<w:object ${V}><v:shape style="${style}width:${String(widthPt)}pt;height:9pt">` +
  '<v:imagedata r:id="rId20"/></v:shape></w:object>';

/** An inline DrawingML picture, `widthPt` wide. */
const picture = (widthPt: number): string =>
  `<w:drawing><wp:inline xmlns:wp="${WP}"><wp:extent cx="${String(widthPt * 12700)}" cy="127000"/>` +
  `<wp:docPr id="1" name="P"/><a:graphic xmlns:a="${A}"><a:graphicData uri="${PIC}">` +
  `<pic:pic xmlns:pic="${PIC}"><pic:blipFill><a:blip r:embed="rId20"/></pic:blipFill><pic:spPr/>` +
  '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>';

/** What a body reads as: a paragraph's runs, each its text or its picture's width; or a block's. */
function read(body: string): Array<unknown> {
  const id = new ResourceStore().put(new Uint8Array([1, 2, 3]));
  const { data } = OpcPackage.open(buildDocxFromBody(body)).getMainDocument();
  return parseDocument(data, { resolveColor: defaultColorResolver, resolveImage: () => id }).map(
    (el) => {
      if (el.kind === 'paragraph')
        return el.paragraph.runs.map((r) => r.inlineImage?.width ?? r.text);
      return el.kind === 'image' ? `block ${String(el.image.width)}` : el.kind;
    },
  );
}

describe('pictures that share a line', () => {
  it('keeps every object of a paragraph that holds nothing else', () => {
    const runs = [10, 11, 12].map((w) => `<w:r>${object(w)}</w:r>`).join('');
    expect(read(`<w:p>${runs}</w:p>`)).toEqual([[10, 11, 12]]);
  });

  it('keeps an object beside a drawing', () => {
    expect(read(`<w:p><w:r>${object(10)}</w:r><w:r>${picture(20)}</w:r></w:p>`)).toEqual([
      [10, 20],
    ]);
  });

  it('hangs a positioned one off the paragraph and leaves the other in the line', () => {
    // The run the positioned one stood in stays, empty.
    const placed = object(10, 'position:absolute;margin-left:5pt;');
    expect(read(`<w:p><w:r>${placed}</w:r><w:r>${object(11)}</w:r></w:p>`)).toEqual([
      'block 10',
      ['', 11],
    ]);
  });

  it('still reads one alone in its paragraph as a block', () => {
    expect(read(`<w:p><w:r>${object(10)}</w:r></w:p>`)).toEqual(['block 10']);
  });

  it('keeps the words and the second picture of one run, in their order', () => {
    const run = (one: string, two: string): string =>
      `<w:p><w:r><w:t>before</w:t>${one}<w:t>after</w:t>${two}</w:r></w:p>`;
    expect(read(run(picture(10), picture(11)))).toEqual([['before', 10, 'after', 11]]);
    expect(read(run(object(10), object(11)))).toEqual([['before', 10, 'after', 11]]);
  });
});
