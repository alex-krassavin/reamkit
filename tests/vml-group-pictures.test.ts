// §14.1.2.7 `v:group` — a picture among the shapes of a group: a `v:shape` with a
// `v:imagedata`. The group was drawn without it, and nothing told of it.

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import type { ShapeBlock } from '@/core/document-model';
import { Ream } from '@/core/converter/ream';

const PNG = buildTinyPng(4, 4, [200, 60, 60, 255]);
const group = (members: string): ShapeBlock => {
  const { body } = Ream.parse(
    buildDocxFromBody(
      '<w:p><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml">' +
        '<v:group style="width:200pt;height:100pt" coordorigin="0,0" coordsize="2000,1000">' +
        `${members}</v:group></w:pict></w:r></w:p>`,
      { images: { rId20: { contentType: 'image/png', bytes: PNG, extension: 'png' } } },
    ),
  ).flow;
  const [first] = body;
  if (first?.kind !== 'shape') throw new Error('no group');
  return first.shape;
};
const picture = (attributes = '', shape = ''): string =>
  '<v:shape type="#_x0000_t75" style="position:absolute;left:1000;top:500;width:500;height:250"' +
  `${shape}><v:imagedata r:id="rId20"${attributes}/></v:shape>`;

describe('a picture in a VML group', () => {
  it('stands where the group has it, a frame filled with it', () => {
    const [member, ...rest] = group(picture()).children!;
    expect(rest).toEqual([]);
    expect(member).toMatchObject({
      xPt: 100,
      yPt: 50,
      shape: { width: 50, height: 25, geometry: { preset: 'rect' }, fill: { kind: 'picture' } },
    });
    expect(member!.shape.line).toBeUndefined();
  });

  it('is in the colours and shows the part its file states', () => {
    const [member] = group(
      picture(' grayscale="t" gain="0.5" cropleft="0.25" cropbottom="-0.25"'),
    ).children!;
    expect(member!.shape.fill).toMatchObject({
      duotone: { shadowHex: '000000', highlightHex: 'FFFFFF' },
      wash: { gain: 0.5, black: 0 },
      imageCrop: { left: 0.25, top: 0, right: 0, bottom: 0 },
      imageFillRect: { left: 0, top: 0, right: 0, bottom: 0.2 },
    });
  });

  it('is found in a group within the group', () => {
    const inner =
      '<v:group style="position:absolute;left:1000;top:0;width:1000;height:1000"' +
      ` coordsize="2000,2000">${picture()}</v:group>`;
    const [nested] = group(inner).children!;
    expect(nested!.shape.children![0]).toMatchObject({
      xPt: 50,
      yPt: 25,
      shape: { width: 25, height: 12.5, fill: { kind: 'picture' } },
    });
  });

  it('leaves the other members as they were, and one with no picture held is none', () => {
    const box = '<v:rect style="position:absolute;left:0;top:0;width:500;height:500"/>';
    const { children } = group(box + picture().replace('rId20', 'rId99'));
    expect(children!.map((c) => c.shape.fill.kind)).toEqual(['solid']);
  });
});

describe('a VML shape filled with a picture', () => {
  it('has it over its box, or repeated', () => {
    const filled = (type: string): ShapeBlock['fill'] =>
      group(
        '<v:rect style="position:absolute;left:0;top:0;width:500;height:500">' +
          `<v:fill r:id="rId20" type="${type}"/></v:rect>`,
      ).children![0]!.shape.fill;
    expect(filled('frame')).toMatchObject({ kind: 'picture' });
    expect(filled('frame').tiled).toBeUndefined();
    expect(filled('tile')).toMatchObject({ kind: 'picture', tiled: true });
  });
});
