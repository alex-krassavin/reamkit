import { describe, expect, it } from 'vitest';

import { PNG } from './fixtures/wrapped-text';
import { buildDocxFromBody } from './fixtures/build-docx';

import type { BodyElement, ShapeBlock } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import { Ream } from '@/core/converter/ream';

// §14.1.2.19 — Word writes a `v:shapetype` once in a part, in the picture that uses
// it first; the pictures after it only name it.
const NS =
  'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"';
const FRAME = `<v:shapetype id="_x0000_t75" o:spt="75" filled="f" stroked="f"/>`;
const pict = (inner: string): string => `<w:p><w:r><w:pict ${NS}>${inner}</w:pict></w:r></w:p>`;
/** A shape of a type the picture does not declare. */
const named = (type: string, attrs = ''): string =>
  `<v:shape type="#${type}" style="width:80pt;height:60pt" ${attrs}/>`;
/** A canvas as Word 2003 writes it: a group whose ground is a picture frame. */
const CANVAS =
  '<v:group editas="canvas" style="width:120pt;height:90pt" coordsize="1200,900">' +
  '<v:shape type="#_x0000_t75" style="position:absolute;width:1200;height:900" o:preferrelative="f"/>' +
  '<v:shape type="#_x0000_t202" style="position:absolute;left:100;top:100;width:500;height:300"/></v:group>';
const declares = pict(`${FRAME}${named('_x0000_t75')}`);

const flowOf = (body: string, parts: Record<string, string> = {}): FlowDoc =>
  Ream.parse(
    buildDocxFromBody(
      `${body}<w:sectPr>${parts['headerXml'] ? '<w:headerReference w:type="default" r:id="rId10"/>' : ''}</w:sectPr>`,
      parts,
    ),
  ).flow;
/** What each shape is drawn with: its line and its fill, a group's members in its stead. */
const looks = (body: ReadonlyArray<BodyElement>): Array<string> => {
  const parts = (shape: ShapeBlock): Array<ShapeBlock> =>
    shape.children ? shape.children.flatMap((c) => parts(c.shape)) : [shape];
  return body
    .flatMap((el) => (el.kind === 'shape' ? parts(el.shape) : []))
    .map(({ line, fill }) => `${line ? 'line' : 'no line'}, ${fill.kind}`);
};

const fills = (body: ReadonlyArray<BodyElement> = []): Array<string | undefined> =>
  body.flatMap((el) =>
    el.kind === 'shape' && el.shape.fill.kind === 'solid' ? [el.shape.fill.colorHex] : [],
  );

describe('a VML shape type declared by another picture of the part', () => {
  // WordWithAttachments.docx had a black frame round its canvas.
  it('gives a drawing canvas neither line nor fill, before the canvas or after', () => {
    // The ground draws nothing and is no member of the group.
    const canvas = ['line, solid'];
    expect(looks(flowOf(declares + pict(CANVAS)).body)).toEqual(['no line, none', ...canvas]);
    expect(looks(flowOf(pict(CANVAS) + declares).body)).toEqual([...canvas, 'no line, none']);
  });

  it('gives a shape its colours, its values and its line, unless it has its own', () => {
    const type =
      '<v:shapetype id="own" o:spt="13" adj="5400" fillcolor="#ff0000" strokecolor="#00ff00" strokeweight="3pt"/>';
    const first = pict(`${type}${named('own')}`);
    const [declared, later, stated] = flowOf(
      first + pict(named('own')) + pict(named('own', 'fillcolor="#0000ff" stroked="f"')),
    ).body.flatMap((el) => (el.kind === 'shape' ? [el.shape] : []));
    expect(later).toEqual(declared);
    expect(later?.line).toMatchObject({ colorHex: '00FF00', width: 3 });
    expect(stated?.fill).toEqual({ kind: 'solid', colorHex: '0000FF' });
    expect(stated?.line).toBeUndefined();
    // A picture that declares the type again is drawn by what it says itself.
    const again = type.replace('#ff0000', '#ffff00');
    expect(fills(flowOf(first + pict(`${again}${named('own')}`)).body)).toEqual([
      'FF0000',
      'FFFF00',
    ]);
  });

  it('holds for a shape that floats, one in a group and a picture', () => {
    const first = pict(`<v:shapetype id="own" o:spt="13" fillcolor="#ff0000"/>${named('own')}`);
    const floats = named('own').replace('height:60pt', 'height:60pt;position:absolute');
    expect(fills(flowOf(first + pict(floats)).body)).toEqual(['FF0000', 'FF0000']);
    const group = `<v:group style="width:80pt;height:60pt" coordsize="80,60">${named('own').replaceAll('pt', '')}</v:group>`;
    const [, second] = flowOf(first + pict(group)).body.filter((el) => el.kind === 'shape');
    expect(second?.shape.children?.[0]?.shape.fill).toEqual({ kind: 'solid', colorHex: 'FF0000' });
    // A picture has a frame only where it, or its type, says so.
    const photo = pict(named('own').replace('/>', '><v:imagedata r:id="rIdP"/></v:shape>'));
    const framed = (stroked: string): boolean => {
      const type = `<v:shapetype id="own" o:spt="75" ${stroked}/>${named('own')}`;
      const { body } = Ream.parse(
        buildDocxFromBody(`${pict(type)}${photo}<w:sectPr/>`, { images: { rIdP: PNG } }),
      ).flow;
      const picture = body.find((el) => el.kind === 'image');
      expect(picture).toBeDefined();
      return picture?.image.outline !== undefined;
    };
    expect([framed('stroked="t"'), framed('stroked="f"'), framed('')]).toEqual([
      true,
      false,
      false,
    ]);
  });

  it('holds in a header and in a note, each part by its own', () => {
    const own = named('own');
    const type = (fill: string): string =>
      `<v:shapetype id="own" o:spt="13" stroked="f" fillcolor="${fill}"/>`;
    const part = (fill: string): string => pict(type(fill) + own) + pict(own);
    const flow = flowOf(part('#ff0000'), {
      headerXml: part('#00ff00'),
      footnotesXml: `<w:footnote w:id="2">${part('#0000ff')}</w:footnote><w:footnote w:id="3">${pict(own)}</w:footnote>`,
    });
    expect(fills(flow.body)).toEqual(['FF0000', 'FF0000']);
    expect(fills([...flow.headersFooters!.values()][0])).toEqual(['00FF00', '00FF00']);
    expect(fills(flow.footnotes!.get('2'))).toEqual(['0000FF', '0000FF']);
    expect(fills(flow.footnotes!.get('3'))).toEqual(['0000FF']);
  });
});

describe('a picture frame no part declares', () => {
  it('has neither line nor fill, unless it states one', () => {
    expect(looks(flowOf(pict(named('_x0000_t75'))).body)).toEqual(['no line, none']);
    const stated = named('_x0000_t75', 'stroked="t" filled="t" fillcolor="#ff0000"');
    expect(looks(flowOf(pict(stated)).body)).toEqual(['line, solid']);
    // Another type is a box with a line and white in it.
    expect(looks(flowOf(pict(named('_x0000_t202'))).body)).toEqual(['line, solid']);
  });

  it('keeps its room in a line of text, and none where it floats', async () => {
    const line = (style = ''): string =>
      `<w:p><w:r><w:t>a</w:t></w:r><w:r><w:pict ${NS}><v:shape type="#_x0000_t75" style="width:80pt;height:60pt${style}"/></w:pict></w:r></w:p>`;
    const drawings = (body: string): Array<string> =>
      flowOf(body).body.flatMap((el) => (el.kind === 'shape' ? looks([el]) : []));
    expect(drawings(line())).toEqual(['no line, none']);
    expect(drawings(line(';position:absolute'))).toEqual([]);
    const doc = Ream.parse(buildDocxFromBody(`${line()}<w:sectPr/>`));
    expect((await doc.convertWithReport('md')).losses).toEqual([]);
    // A text box without line or fill loses its shape there, as it did.
    const box = `<v:shape type="#_x0000_t75" style="width:80pt;height:60pt"><v:textbox><w:txbxContent><w:p><w:r><w:t>b</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape>`;
    const words = Ream.parse(buildDocxFromBody(`${pict(box)}<w:sectPr/>`));
    const report = await words.convertWithReport('md');
    expect(report.losses.map((loss) => loss.feature)).toEqual(['shapes']);
  });
});
