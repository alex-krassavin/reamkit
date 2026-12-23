import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import { gradientWay } from './fixtures/gradient-way';
import type { StandingBox } from './fixtures/gradient-way';
import type { ShapeGradient } from '@/core/vector';
import { Ream } from '@/core/converter/ream';
import { drawnGradient } from '@/core/drawingml/office-shade';
import { OpcPackage } from '@/core/opc';
import { readPptx } from '@/pptx/pptx-reader';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

const STOPS = [
  { offset: 0, colorHex: '202020' },
  { offset: 1, colorHex: 'E0E0E0' },
];
const WIDE: StandingBox = { width: 110, height: 50 };
const TALL: StandingBox = { width: 50, height: 110 };

const linear = (angle: number, over: Partial<ShapeGradient> = {}): ShapeGradient => ({
  kind: 'linear',
  angle,
  stops: STOPS,
  ...over,
});

/** Within what a print is read to: half a degree and a hundredth of the way. */
function expectWay(
  gradient: ShapeGradient,
  box: StandingBox,
  printed: ReadonlyArray<number>,
): void {
  const { degrees, corners } = gradientWay(gradient, box);
  const [way, ...at] = printed;
  expect(Math.abs(((degrees - way! + 540) % 360) - 180)).toBeLessThan(0.5);
  at.forEach((v, i) => {
    expect(Math.abs(corners[i]! - v)).toBeLessThan(0.025);
  });
}

// §20.1.8.41 `a:lin` and §20.1.8.33 `@rotWithShape`, read off the 80 boxes of
// our probe grd18 in the prints of Word and Excel for Mac, which agree: the way
// a gradient runs on the page, and how far along it each corner of its box is.
describe('the way a slanted gradient runs', () => {
  it('goes by the proportions of its box where it is scaled', () => {
    const scaled = { scaled: true } as const;
    expectWay(linear(30, scaled), WIDE, [51.8, 0, 0.63, 0.99, 0.36]);
    expectWay(linear(45, scaled), WIDE, [65.6, 0, 0.49, 0.99, 0.49]);
    expectWay(linear(60, scaled), WIDE, [75.3, 0, 0.36, 0.99, 0.63]);
    expectWay(linear(135, scaled), WIDE, [114.4, 0.5, 0, 0.5, 1]);
    expectWay(linear(225, scaled), WIDE, [245.6, 1, 0.5, 0, 0.5]);
    expectWay(linear(350, scaled), WIDE, [338.7, 0.15, 0.99, 0.84, 0]);
    expectWay(linear(30, scaled), TALL, [14.7, 0, 0.63, 0.99, 0.36]);
    expectWay(linear(45, scaled), TALL, [24.4, 0, 0.49, 0.99, 0.49]);
    expectWay(linear(80, scaled), TALL, [68.8, 0, 0.14, 0.99, 0.84]);
    expectWay(linear(30, scaled), { width: 100, height: 100 }, [30, 0, 0.63, 0.99, 0.36]);
    expectWay(linear(30, scaled), { width: 100, height: 25 }, [66.6, 0, 0.62, 0.99, 0.35]);
  });

  it('is the angle on the page where it is not', () => {
    expectWay(linear(30), WIDE, [30, 0, 0.78, 0.99, 0.2]);
    expectWay(linear(45), WIDE, [45, 0, 0.68, 0.99, 0.31]);
    expectWay(linear(120), WIDE, [120, 0.55, 0, 0.44, 0.99]);
    expectWay(linear(60), TALL, [60, 0, 0.2, 0.99, 0.78]);
  });

  it('turns and mirrors with its shape', () => {
    const g = linear(45, { scaled: true });
    expectWay(g, { ...WIDE, rotationDeg: 30 }, [95.6, 0, 0.5, 0.99, 0.5]);
    expectWay(g, { ...WIDE, rotationDeg: 90 }, [155.5, 0, 0.49, 0.99, 0.49]);
    expectWay(g, { ...WIDE, flipH: true }, [114.5, 0.5, 0, 0.5, 0.99]);
    expectWay(g, { ...WIDE, flipV: true }, [294.5, 0.5, 0.99, 0.5, 0]);
    expectWay(g, { ...WIDE, rotationDeg: 30, flipH: true }, [144.4, 0.49, 0, 0.49, 0.99]);
  });

  it('is laid in the upright box round a turned shape where it is held to the page', () => {
    const g = linear(45, { scaled: true, heldToPage: true });
    // The corners are the shape's own, turned with it.
    expectWay(g, { ...WIDE, rotationDeg: 30 }, [50.8, 0.1, 0.77, 0.88, 0.21]);
    expectWay(g, { ...WIDE, rotationDeg: 90 }, [24.4, 0.49, 0.99, 0.49, 0]);
    expectWay(
      linear(30, { scaled: true, heldToPage: true }),
      { ...TALL, rotationDeg: 30 },
      [25.3, 0.35, 0.7, 0.64, 0.28],
    );
    const level = linear(45, { heldToPage: true });
    expectWay(level, { ...WIDE, rotationDeg: 30 }, [45, 0.11, 0.8, 0.88, 0.2]);
    for (const flip of [{ flipH: true }, { flipV: true }]) {
      expect(gradientWay(g, { ...WIDE, ...flip }).degrees).toBe(65.6);
      expect(gradientWay(level, { ...WIDE, ...flip, rotationDeg: 30 }).degrees).toBe(45);
    }
  });

  it('is unscaled for LibreOffice, whatever the file says', () => {
    const g = linear(45, { scaled: true });
    expect(gradientWay(drawnGradient(g), WIDE).degrees).toBe(65.6);
    expect(gradientWay(drawnGradient(g, true), WIDE).degrees).toBe(45);
  });
});

const shapeRun = (fill: string, xfrm = ''): string =>
  '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
  '<wp:extent cx="1397000" cy="635000"/><wp:docPr id="1" name="s"/>' +
  '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  `<wps:spPr><a:xfrm${xfrm}><a:off x="0" y="0"/><a:ext cx="1397000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill}</wps:spPr>` +
  '<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
const fillXml = (lin: string, attrs = ''): string =>
  `<a:gradFill${attrs}><a:gsLst><a:gs pos="0"><a:srgbClr val="202020"/></a:gs><a:gs pos="100000"><a:srgbClr val="E0E0E0"/></a:gs></a:gsLst>${lin}</a:gradFill>`;
const docx = (fill: string, xfrm = ''): Uint8Array =>
  buildDocxFromBody(`<w:p>${shapeRun(fill, xfrm)}</w:p>`);
const gradientIn = (bytes: Uint8Array): ShapeGradient | undefined => {
  for (const b of readDocx(bytes).doc.body) if (b.kind === 'shape') return b.shape.fill.gradient;
  return undefined;
};

describe('what a file says of a slanted gradient', () => {
  it('is read, and left out means unscaled and turning', () => {
    const lin = (more: string): string => fillXml(`<a:lin ang="2700000"${more}/>`);
    expect(gradientIn(docx(lin(' scaled="1"')))).toMatchObject({ angle: 45, scaled: true });
    for (const plain of ['', ' scaled="0"', ' scaled="false"']) {
      expect(gradientIn(docx(lin(plain)))).not.toHaveProperty('scaled');
    }
    const held = (said: string): ShapeGradient | undefined =>
      gradientIn(docx(fillXml('<a:lin ang="0"/>', ` rotWithShape="${said}"`)));
    expect(held('0')).toMatchObject({ heldToPage: true });
    expect(held('1')).not.toHaveProperty('heldToPage');
    expect(gradientIn(docx(lin('')))).not.toHaveProperty('heldToPage');
  });

  it('is written into a .docx as it was read', () => {
    const copied = (fill: string): string => {
      const { bytes } = writeDocx(readDocx(docx(fill)).doc);
      const xml = new TextDecoder().decode(OpcPackage.open(bytes).getPart('word/document.xml'));
      return /<a:gradFill[^>]*>/u.exec(xml)![0] + /<a:lin[^>]*>/u.exec(xml)![0];
    };
    expect(copied(fillXml('<a:lin ang="2700000" scaled="1"/>'))).toBe(
      '<a:gradFill><a:lin ang="2700000" scaled="1"/>',
    );
    expect(copied(fillXml('<a:lin ang="2700000"/>', ' rotWithShape="0"'))).toBe(
      '<a:gradFill rotWithShape="0"><a:lin ang="2700000" scaled="0"/>',
    );
  });

  it('is said the other way round in VML, whose angle is scaled unless it says so', () => {
    const vml = (more: string): ShapeGradient | undefined =>
      gradientIn(
        buildDocxFromBody(
          '<w:p><w:r><w:pict><v:rect xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" ' +
            'fillcolor="red" style="position:absolute;width:100pt;height:80pt">' +
            `<v:fill color2="blue" angle="45" focus="100%" type="gradient">${more}</v:fill></v:rect></w:pict></w:r></w:p>`,
        ),
      );
    // As Word printed grd15's: the colours' lines along the box's diagonal.
    expectWay(vml('')!, { width: 100, height: 80 }, [51.3, 0, 0.5, 1, 0.5]);
    // fdo65295.docx says the same shape twice: scaled="0", and this.
    const level = vml('<o:fill v:ext="view" type="gradientUnscaled"/>')!;
    expect(gradientWay(level, { width: 100, height: 80 }).degrees).toBe(45);
  });

  it('is read on a slide too', () => {
    const box = (lin: string): string =>
      '<p:sp><p:nvSpPr><p:cNvPr id="2" name="s"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1397000" cy="635000"/></a:xfrm>' +
      `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fillXml(lin)}</p:spPr></p:sp>`;
    const { doc } = readPptx(buildPptx([box('<a:lin ang="2700000" scaled="1"/>')]));
    const fills = doc.body.flatMap((b) => (b.kind === 'shape' ? [b.shape.fill.gradient] : []));
    expect(fills.find((g) => g !== undefined)).toMatchObject({ angle: 45, scaled: true });
  });
});

describe('a slanted gradient in each output', () => {
  const fonts = {
    regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  };
  const FILL = fillXml('<a:lin ang="2700000" scaled="1"/>');
  /** The line of the gradient, in the shape's own frame, y up. */
  const lineOf = async (to: 'pdf' | 'svg' | 'html', bytes: Uint8Array): Promise<Array<number>> => {
    const out = new TextDecoder('latin1').decode(
      await Ream.parse(bytes).convert(to, { fonts, layoutProfile: 'word' }),
    );
    const said =
      to === 'pdf'
        ? /\/ShadingType 2[\s\S]*?\/Coords \[([^\]]*)\]/u.exec(out)![1]!.split(' ')
        : [
            .../<linearGradient[^>]* x1="([^"]*)" y1="([^"]*)" x2="([^"]*)" y2="([^"]*)"/u
              .exec(out)!
              .slice(1),
          ];
    return said.map(Number);
  };

  it('runs along the same line in a PDF, an SVG and HTML', async () => {
    // From the top left corner's colour line to the bottom right one's, square
    // to the box's other diagonal: 110 × 50 at 65.6°.
    const line = [36.2, 66.4, 73.8, -16.4];
    for (const xfrm of ['', ' rot="1800000"']) {
      for (const to of ['pdf', 'svg', 'html'] as const) {
        const got = await lineOf(to, docx(FILL, xfrm));
        expect([to, ...got.map((v) => Math.round(v * 10) / 10)]).toEqual([to, ...line]);
      }
    }
  });

  it('is laid in the same upright box in each, where it is held to the page', async () => {
    const held = docx(fillXml('<a:lin ang="0"/>', ' rotWithShape="0"'), ' rot="5400000"');
    // Turned a quarter, the box's own foot is at the left of the page.
    for (const to of ['pdf', 'svg', 'html'] as const) {
      const got = await lineOf(to, held);
      [55, 0, 55, 50].forEach((v, i) => {
        expect(Math.abs(got[i]! - v)).toBeLessThan(0.02);
      });
    }
  });
});
