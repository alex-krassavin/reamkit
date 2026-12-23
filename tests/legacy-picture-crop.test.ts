// The part of a picture its frame shows, as VML and a .doc state it. Neither was read:
// the whole picture was pressed into the frame, the arms on the first page of 53379.doc
// among them.

import { describe, expect, it } from 'vitest';

import { buildDoc, buildFopt, buildPicf } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import type { DocShapeProp } from './fixtures/build-doc';
import type { BodyElement, ImageCrop } from '@/core/document-model';
import { Ream } from '@/core/converter/ream';
import { readDoc } from '@/word/doc/doc-reader';
import { readDocx } from '@/word/docx-reader';

const PNG = buildTinyPng(4, 4, [255, 0, 0, 255]);

/** The crop of the first picture among what a document holds, in a line or not. */
const cropOf = (body: ReadonlyArray<BodyElement>): ImageCrop | undefined => {
  for (const el of body) {
    if (el.kind === 'image') return el.image.crop;
    const run = el.kind === 'paragraph' && el.paragraph.runs.find((r) => r.inlineImage);
    if (run) return run.inlineImage?.crop;
  }
  throw new Error('no picture');
};

describe('a cropped picture in VML', () => {
  const docx = (crop: string, before = '', style = ''): Uint8Array =>
    buildDocxFromBody(
      `<w:p>${before}<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml">` +
        `<v:shape style="${style}width:72pt;height:54pt"><v:imagedata r:id="rId20" ${crop}/>` +
        '</v:shape></w:pict></w:r></w:p>',
      { images: { rId20: { contentType: 'image/png', bytes: PNG, extension: 'png' } } },
    );
  const cut = 'cropleft="16384f" croptop="8192f"';
  const part = { left: 0.25, top: 0.125, right: 0, bottom: 0 };

  it('is cut alone in its paragraph, in a line of text and where it floats', () => {
    expect(cropOf(readDocx(docx(cut)).doc.body)).toEqual(part);
    expect(cropOf(readDocx(docx(cut, '<w:r><w:t>before</w:t></w:r>')).doc.body)).toEqual(part);
    const placed = readDocx(docx(cut, '', 'position:absolute;margin-left:9pt;')).doc.body;
    expect(cropOf(placed)).toEqual(part);
  });

  it('may state its edges as fractions or in per cent, and past the picture', () => {
    const { body } = readDocx(docx('cropright=".5" cropbottom="-25%"')).doc;
    expect(cropOf(body)).toEqual({ left: 0, top: 0, right: 0.5, bottom: -0.25 });
  });

  it('is whole where nothing is cut off, or all of it', () => {
    expect(cropOf(readDocx(docx('cropleft="0"')).doc.body)).toBeUndefined();
    expect(cropOf(readDocx(docx('cropleft="65536f"')).doc.body)).toBeUndefined();
  });
});

describe('a cropped picture in a .doc', () => {
  const crop: ReadonlyArray<DocShapeProp> = [
    [0x0101, -0x4000], // cropFromBottom, past the picture
    [0x0102, 0x4000], // cropFromLeft
    [0x0103, 0x2000], // cropFromRight
  ];
  const part = { left: 0.25, top: 0, right: 0.125, bottom: -0.25 };
  const pib: DocShapeProp = [0x0104, 1];

  /** A picture in a line: a PICF of an OfficeArtSpContainer and the picture. */
  const inLine = (props: ReadonlyArray<DocShapeProp>): Uint8Array => {
    const fsp = [0x02, 0x4b, 0x0a, 0xf0, 8, 0, 0, 0, 1, 4, 0, 0, 0, 0x0a, 0, 0];
    fsp[0] = ((75 << 4) & 0xff) | 2; // msosptPictureFrame
    fsp[1] = 75 >> 4;
    const shape = Uint8Array.from([...fsp, ...buildFopt(props)]);
    const head = Uint8Array.from([
      0x0f,
      0,
      0x04,
      0xf0,
      shape.length & 0xff,
      shape.length >> 8,
      0,
      0,
    ]);
    return buildDoc([{ text: '\u0001\r', compressed: true }], {
      formatRuns: [{ length: 1, picOffset: 0 }, { length: 1 }],
      data: buildPicf(Uint8Array.from([...head, ...shape, ...PNG]), 1440, 1440),
    });
  };

  it('is cut in a line, its frame the size the file states', () => {
    const { body } = readDoc(inLine(crop)).doc;
    expect(cropOf(body)).toEqual(part);
    expect(body[0]).toMatchObject({ image: { width: 72, height: 72 } });
    expect(cropOf(readDoc(inLine([])).doc.body)).toBeUndefined();
  });

  it('is cut where it floats', () => {
    const doc = buildDoc([{ text: '\b\r', compressed: false }], {
      shapes: [{ cp: 0, rectTwips: [0, 0, 1440, 1440], type: 75, props: [...crop, pib] }],
      pictures: [PNG],
    });
    expect(cropOf(readDoc(doc).doc.body)).toEqual(part);
  });

  it('is cut in a group, and leaves the rest of its frame free there', () => {
    const members = [{ anchor: [0, 0, 500, 1000], type: 75, props: [...crop, pib] }] as const;
    const doc = buildDoc([{ text: '\b\r', compressed: false }], {
      shapes: [
        {
          cp: 0,
          rectTwips: [0, 0, 1440, 1440],
          type: 0,
          group: { box: [0, 0, 1000, 1000], members },
        },
      ],
      pictures: [PNG],
    });
    const [group] = readDoc(doc).doc.body;
    expect(group?.kind === 'shape' && group.shape.children?.[0]?.shape.fill).toMatchObject({
      kind: 'picture',
      imageCrop: { left: 0.25, top: 0, right: 0.125, bottom: 0 },
      imageFillRect: { left: 0, top: 0, right: 0, bottom: 0.2 },
    });
  });

  it('is cut in the HTML of it', async () => {
    const html = new TextDecoder().decode(
      await Ream.parse(inLine([[0x0102, 0x8000]])).convert('html'),
    );
    expect(html).toContain('width:144pt;height:72pt;margin:0pt 0 0 -72pt');
  });
});
