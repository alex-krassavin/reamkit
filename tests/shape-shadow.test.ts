import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildPptx } from './fixtures/build-pptx';
import { softShadow } from './fixtures/read-shadow';
import type { ShapeShadow } from '@/core/document-model';
import type { VectorPath, VectorShape } from '@/core/vector';
import { Ream } from '@/core/converter/ream';
import { castShadow, shadowParts } from '@/core/drawingml/shape-shadow';
import { presetPaths, rectPath } from '@/core/drawingml/preset-geometry';

// §20.1.8.45 `a:outerShdw`, by the prints of Excel for Mac of our probes shd1
// and shd2: what of a shape casts a shadow, how dark, and where it falls.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const BLACK: ShapeShadow = { dxPt: 0, dyPt: 60, blurPt: 0, colorHex: '000000', alpha: 0.5 };
const RED = { colorHex: 'FF0000', widthPt: 4 };
const AT: VectorShape['transform'] = [1, 0, 0, 1, 10, 20];
const NO_TURN = {};

/** The shadows of a box of 100 by 50 points at 10, 20. */
const shadowsOf = (
  look: Partial<VectorShape>,
  isFilled: boolean,
  shadow: ShapeShadow = BLACK,
): Array<VectorShape> => {
  const shape: VectorShape = { paths: [rectPath(100, 50)], transform: AT, ...look };
  return shadowParts({ ...shape, shadow: castShadow(shadow, shape, NO_TURN) }, isFilled);
};

describe('what casts a shadow', () => {
  it('is the line alone where nothing is filled, and nothing where there is neither', () => {
    const [line, ...more] = shadowsOf({ stroke: RED }, false);
    expect(more).toEqual([]);
    expect(line!.shadow).toMatchObject({ fillAlpha: 0, line: RED });
    expect(shadowsOf({}, false)).toEqual([]);
    expect(shadowsOf({ stroke: { ...RED, alpha: 0 } }, false)).toEqual([]);
  });

  it('is the fill and the line round it as one, each as faint as itself', () => {
    const [both, ...more] = shadowsOf({ stroke: RED }, true);
    expect(more).toEqual([]);
    expect(both!.shadow!.fillAlpha).toBeUndefined();
    expect(both!.shadow!.line).toEqual(RED);
    const faint = shadowsOf({ fillAlpha: 0.5, stroke: { ...RED, alpha: 0.25 } }, true);
    expect(faint[0]!.shadow).toMatchObject({ fillAlpha: 0.5, line: { alpha: 0.25 } });
    // A fill nothing of which can be seen casts none.
    expect(shadowsOf({ fillAlpha: 0 }, true)).toEqual([]);
  });

  it('is as faint as the stops of a gradient, where they fade', () => {
    const stops = [
      { offset: 0, colorHex: 'FF0000', alpha: 1 },
      { offset: 1, colorHex: 'FF0000', alpha: 0 },
    ];
    const fading = { kind: 'linear' as const, angleDeg: 0, stops };
    expect(shadowsOf({ fillGradient: fading }, true)[0]!.shadow!.fillFade).toEqual(fading);
    const solid = { ...fading, stops: stops.map((stop) => ({ ...stop, alpha: 1 })) };
    expect(shadowsOf({ fillGradient: solid }, true)[0]!.shadow!.fillFade).toBeUndefined();
  });

  it('is all the faces of a preset as one, and the line of a callout beside its body', () => {
    const shape = (name: string): Partial<VectorShape> => ({
      paths: presetPaths(name, 100, 50, new Map())!,
      stroke: RED,
    });
    expect(shadowsOf(shape('cube'), true)).toHaveLength(1);
    expect(shadowsOf(shape('smileyFace'), true)).toHaveLength(1);
    const callout = shadowsOf(shape('borderCallout1'), true);
    expect(callout.map(({ shadow }) => shadow!.fillAlpha)).toEqual([undefined, 0]);
  });
});

describe('where a shadow falls', () => {
  /** The corners of a shadow on the page, to a tenth of a point. */
  const corners = ({ paths, transform, shadow }: VectorShape): Array<[number, number]> => {
    const [a, b, c, d, e, f] = transform;
    return paths[0]!.segments.flatMap((seg: VectorPath['segments'][number]) =>
      seg.op === 'close' || seg.op === 'cubic'
        ? []
        : [
            [
              Math.round((a * seg.x + c * seg.y + e + shadow!.dxPt) * 10) / 10 + 0,
              Math.round((b * seg.x + d * seg.y + f + shadow!.dyPt) * 10) / 10 + 0,
            ] as [number, number],
          ],
    );
  };
  const spanOf = (shadow: ShapeShadow, look: Partial<VectorShape> = {}): Array<number> => {
    const at = corners(shadowsOf(look, true, shadow)[0]!);
    const [xs, ys] = [at.map(([x]) => x), at.map(([, y]) => y)];
    return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
  };

  it('is scaled about the point `algn` names, half the line counted in', () => {
    const half = { scaleX: 0.5, scaleY: 0.5, skewXDeg: 0, skewYDeg: 0 };
    const scaled = (align: string): ShapeShadow =>
      ({ ...BLACK, dyPt: 0, warp: { ...half, align } }) as ShapeShadow;
    expect(spanOf(scaled('tl'))).toEqual([10, 20, 60, 45]);
    expect(spanOf(scaled('br'))).toEqual([60, 45, 110, 70]);
    expect(spanOf(scaled('b'))).toEqual([35, 45, 85, 70]);
    // The middle both ways: `ctr` ends in an r, and is no right-hand side.
    expect(spanOf(scaled('ctr'))).toEqual([35, 32.5, 85, 57.5]);
    // The line stands 2 pt out of the box, and so does the point that stays.
    expect(spanOf(scaled('tl'), { stroke: RED })).toEqual([9, 19, 59, 44]);
  });

  it('turns with the shape unless the file says it does not', () => {
    const turn = { rotation60k: 90 * 60000 };
    const shape = { paths: [rectPath(100, 50)], transform: AT };
    const held = castShadow(BLACK, shape, turn);
    expect([held.dxPt, held.dyPt]).toEqual([0, 60]);
    const turned = castShadow({ ...BLACK, turnsWithShape: true }, shape, turn);
    expect(turned.dxPt).toBeCloseTo(-60, 6);
    expect(turned.dyPt).toBeCloseTo(0, 6);
    const mirrored = castShadow({ ...BLACK, dxPt: 5, turnsWithShape: true }, shape, {
      flipH: true,
    });
    expect([mirrored.dxPt, mirrored.dyPt]).toEqual([-5, 60]);
  });
});

const solid = (hex: string, alpha = 1): string =>
  `<a:solidFill><a:srgbClr val="${hex}"><a:alpha val="${alpha * 100000}"/></a:srgbClr></a:solidFill>`;
const cast = (blurPt: number, more = ''): string =>
  `<a:effectLst><a:outerShdw blurRad="${blurPt * 12700}" dist="762000" dir="5400000" rotWithShape="0"${more}>` +
  '<a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:outerShdw></a:effectLst>';
/** A shape of 100 by 50 points at 20, 20 of the slide. */
const shape = (props: string, preset = 'rect'): string =>
  '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
  '<p:spPr><a:xfrm><a:off x="254000" y="254000"/><a:ext cx="1270000" cy="635000"/></a:xfrm>' +
  `<a:prstGeom prst="${preset}"><a:avLst/></a:prstGeom>${props}</p:spPr></p:sp>`;
const pen = (more = ''): string => `<a:ln w="50800">${solid('FF0000')}${more}</a:ln>`;
const convert = (shapes: string, to: 'pdf' | 'svg' | 'html'): Promise<Uint8Array> =>
  Ream.parse(buildPptx([shapes])).convert(to, { fonts: FONTS });
const latin = (pdf: Uint8Array): string => Buffer.from(pdf).toString('latin1');
const markup = async (shapes: string, to: 'svg' | 'html'): Promise<string> =>
  new TextDecoder().decode(await convert(shapes, to));

describe('a shadow in a PDF', () => {
  it('is a line under an unfilled shape', async () => {
    const pdf = latin(await convert(shape(`<a:noFill/>${pen()}${cast(0)}`), 'pdf'));
    const drawn = /\/GSa\d+ gs\n([\s\S]*?)\nQ/.exec(pdf)![1]!;
    expect(drawn).toMatch(/^4 w$/m);
    expect(drawn).toMatch(/ RG$/m);
    expect(drawn).toMatch(/^S$/m);
    expect(drawn).not.toMatch(/^[fB]\*?$/m);
    expect(pdf).toContain('/ca 0.5');
  });

  it('is no darker where the line lies over the fill', async () => {
    const pdf = latin(await convert(shape(`${solid('0000FF')}${pen()}${cast(0)}`), 'pdf'));
    expect(pdf).toMatch(/\/Subtype \/Form[^\n]*\/Group <<\/S \/Transparency>>/);
    expect(pdf).toMatch(/\/GSa\d+ gs\n\/Shd0 Do/);
  });

  it('has the soft edge Word gives it, as a picture let through by its greys', async () => {
    const pdf = await convert(
      shape(`${solid('0000FF')}<a:ln><a:noFill/></a:ln>${cast(10)}`),
      'pdf',
    );
    const { columns, rows, values, x, width } = softShadow(pdf);
    const middle = [...values.slice(Math.floor(rows / 2) * columns).slice(0, columns)];
    expect(Math.max(...middle)).toBe(128);
    // Its edge is a Gaussian of 0.338 of the 10 pt: the box begins where half of
    // the dark is reached, and a sixth of it (one sigma less) 3.38 pt before.
    const at = (share: number): number => {
      const i = middle.findIndex((v) => v >= share * 128);
      const [before, after] = [middle[i - 1]!, middle[i]!];
      return x + ((i - 0.5 + (share * 128 - before) / (after - before)) * width) / columns;
    };
    expect(at(0.5)).toBeCloseTo(20, 0);
    expect(Math.abs(at(0.5) - at(0.1587) - 3.38)).toBeLessThan(0.15);
  });
});

describe('a shadow in an SVG and on a page of HTML', () => {
  it('is a line under an unfilled shape, and softened as in the PDF', async () => {
    const deck = shape(`<a:noFill/>${pen('<a:prstDash val="dash"/>')}${cast(10)}`);
    for (const to of ['svg', 'html'] as const) {
      const out = await markup(deck, to);
      const shadow = /<g opacity="0.5" filter="url\(#([^)]+)\)">(.*?)<\/g>/.exec(out);
      expect(shadow, to).not.toBeNull();
      expect(shadow![2]).toMatch(/fill="none" stroke="#[0-9A-F]{6}" stroke-width="4"/);
      expect(shadow![2]).toContain('stroke-dasharray=');
      expect(out).toContain(`<filter id="${shadow![1]!}"`);
      expect(out).toMatch(/<feGaussianBlur stdDeviation="3\.38"\/>/);
    }
  });

  it('names what it defines once in a document', async () => {
    const stops =
      '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs>' +
      '<a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>';
    const out = await markup(shape(stops + cast(10)) + shape(stops + cast(10)), 'html');
    const ids = [...out.matchAll(/ id="([^"]+)"/g)].map((m) => m[1]!);
    expect(ids.length).toBeGreaterThanOrEqual(4);
    expect(new Set(ids).size).toBe(ids.length);
  });
});

describe('the shadow of a shape with neither a fill nor a line', () => {
  const words = (props: string): Uint8Array =>
    buildPptx([
      shape(props).replace(
        '</p:sp>',
        '<p:txBody><a:bodyPr/><a:p><a:r><a:t>Hx</a:t></a:r></a:p></p:txBody></p:sp>',
      ),
    ]);
  const lossesOf = async (deck: Uint8Array): Promise<Array<string>> =>
    (await Ream.parse(deck).convertWithReport('pdf', { fonts: FONTS })).losses.map((l) => l.detail);

  it('is that of its words, and is said to be left out', async () => {
    const left = 'the shadow the words of a shape cast that has no fill and no line';
    expect(await lossesOf(words(`<a:noFill/>${cast(0)}`))).toEqual([left]);
    expect(await lossesOf(words(`<a:noFill/>${pen()}${cast(0)}`))).toEqual([]);
    expect(await lossesOf(words(`${solid('0000FF')}${cast(0)}`))).toEqual([]);
    expect(await lossesOf(buildPptx([shape(`<a:noFill/>${cast(0)}`)]))).toEqual([]);
  });
});
