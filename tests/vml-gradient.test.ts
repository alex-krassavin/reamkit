import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { gradientWay } from './fixtures/gradient-way';
import type { FlowDoc } from '@/core/ir/flow';
import type { ShapeGradient } from '@/core/vector';
import { drawnGradient } from '@/core/drawingml/office-shade';
import { OpcPackage } from '@/core/opc';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

// §14.1.2.5 `v:fill` — a gradient in VML, as Word for Mac prints it: probes
// grd15 and grd15b, 163 boxes of it. `office-shade.test.ts` has the rule itself.
describe('a gradient fill in VML', () => {
  const VML =
    'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"';

  /** The gradient of a shape, red but where its attributes say another colour. */
  function statedOf(fill: string, attrs = 'fillcolor="red"', style = '', tag = 'rect') {
    const flow = readDocx(
      buildDocxFromBody(
        `<w:p><w:r><w:pict><v:${tag} ${VML} ${attrs} ` +
          `style="position:absolute;width:100pt;height:80pt;${style}"><v:fill ${fill}</v:${tag}></w:pict></w:r></w:p>`,
      ),
    ).doc;
    for (const b of flow.body) if (b.kind === 'shape') return b.shape.fill.gradient;
    return undefined;
  }
  /** The same as it is drawn, the curve between two colours in pieces. */
  function gradientOf(...of: Parameters<typeof statedOf>): ShapeGradient | undefined {
    const stated = statedOf(...of);
    return stated && drawnGradient(stated);
  }
  const at = (g: ShapeGradient | undefined, offset: number): string | undefined =>
    g?.stops.find((s) => Math.abs(s.offset - offset) < 1e-4)?.colorHex;
  const ends = (g: ShapeGradient | undefined): string => `${at(g, 0)} ${at(g, 0.5)} ${at(g, 1)}`;

  it('begins with its second colour unless its focus says otherwise', () => {
    const plain = gradientOf('color2="blue" type="gradient"/>');
    expect(plain?.angle).toBe(90);
    // Halfway each channel stands at BC, not at 80.
    expect(ends(plain)).toBe('0000FF BC00BC FF0000');
    expect(ends(gradientOf('color2="blue" focus="100%" type="gradient"/>'))).toBe(
      'FF0000 BC00BC 0000FF',
    );
    expect(ends(gradientOf('color2="blue" focus="50%" type="gradient"/>'))).toBe(
      'FF0000 0000FF FF0000',
    );
  });

  it('runs a list of colours evenly, and back under a negative angle', () => {
    const list = 'colors="0 red;.5 lime;1 blue" focus="100%" type="gradient"/>';
    const down = gradientOf(`color2="blue" ${list}`);
    expect(down?.stops.map((s) => s.colorHex)).toEqual(['FF0000', '00FF00', '0000FF']);
    // fdo78300.docx: -90 runs to the left, and its colours change round.
    const across = gradientOf(`color2="blue" angle="-90" ${list}`);
    expect(across?.angle).toBe(180);
    expect(across?.stops.map((s) => s.colorHex)).toEqual(['0000FF', '00FF00', 'FF0000']);
  });

  it('makes its second colour of the first', () => {
    const second = (color2: string): string | undefined =>
      at(gradientOf(`${color2} focus="100%" type="gradient"/>`, 'fillcolor="#804020"'), 1);
    // fdo80997.docx's two.
    expect(second('color2="fill darken(118)"')).toBe('3B1E0F');
    expect(second('color2="fill lighten(51)"')).toBe('E6D9D2');
    expect(second('color2="fill add(64)"')).toBe('C08060');
    // Word takes the colour as it is where it does not follow the change.
    expect(second('color2="fill blackwhite(128)"')).toBe('804020');
    // …and white where none is named.
    expect(second('color2="none"')).toBe('FFFFFF');
    expect(second('')).toBe('FFFFFF');
  });

  it('stays with the page under a turned shape, unless it turns with it', () => {
    const fill = 'color2="blue" focus="100%" type="gradient"';
    const box = { width: 100, height: 80 };
    const way = (more: string, style: string, stands: object): number =>
      gradientWay(gradientOf(`${fill}${more}/>`, 'fillcolor="red"', style), { ...box, ...stands })
        .degrees;
    // Down the page, and to the left of it once turned a quarter with its shape.
    expect(way('', 'rotation:90', { rotationDeg: 90 })).toBe(90);
    expect(way(' rotate="t"', 'rotation:90', { rotationDeg: 90 })).toBe(180);
    expect(way('', 'flip:y', { flipV: true })).toBe(90);
    expect(way(' rotate="t"', 'flip:y', { flipV: true })).toBe(270);
  });

  it('sweeps out of the point it names, in ellipses where its shape is round', () => {
    const fill = 'color2="blue" focus="100%" type="gradientRadial"';
    expect(gradientOf(`${fill} angle="-135"/>`)).toMatchObject({
      kind: 'radial',
      sweep: 'rect',
      center: { x: 0, y: 0 },
    });
    // fdo78957.docx: the point is the middle of the box it states.
    const point = gradientOf(`${fill} focusposition="13107f,.5" focussize="-13107f"/>`);
    expect(point?.center?.x).toBeCloseTo(0.1, 4);
    expect(point?.center?.y).toBe(0.5);
    const middle = `${fill} focusposition=".5,.5"`;
    expect(gradientOf(`${middle}/>`, 'fillcolor="red"', '', 'oval')?.sweep).toBe('oval');
    const centred = `${middle}><o:fill v:ext="view" type="gradientCenter"/></v:fill>`;
    expect(gradientOf(centred, 'fillcolor="red"', '', 'oval')?.sweep).toBe('rect');
  });

  it('is written for a page’s background as Word reads it back', () => {
    const plain = readDocx(buildDocxFromBody('<w:p/>')).doc;
    const written = (gradient: ShapeGradient): { xml: string; back?: ShapeGradient } => {
      const flow = {
        ...plain,
        pageBackgroundColorHex: 'FFFFFF',
        pageBackgroundFill: { kind: 'gradient', gradient },
      } as unknown as FlowDoc;
      const { bytes } = writeDocx(flow);
      const xml = new TextDecoder().decode(OpcPackage.open(bytes).getPart('word/document.xml'));
      const back = readDocx(bytes).doc.pageBackgroundFill?.gradient;
      return { xml: /<v:fill[^>]*>/u.exec(xml)![0], ...(back ? { back } : {}) };
    };
    // Two colours, mixed as Office mixes them: named alone, from the first to
    // the last, which a fill that states no focus would turn round.
    const mixed = statedOf('color2="blue" angle="90" focus="100%" type="gradient"/>')!;
    expect(written(mixed)).toEqual({
      xml: '<v:fill color2="#0000FF" angle="90" focus="100%" type="gradient"/>',
      back: mixed,
    });
    const folded = statedOf('color2="blue" focus="50%" type="gradient"/>')!;
    expect(written(folded)).toEqual({
      xml: '<v:fill color2="#0000FF" focus="50%" type="gradient"/>',
      back: folded,
    });
    // Any other is a list, and its angle never negative.
    const stops = [
      { offset: 0, colorHex: 'FF0000' },
      { offset: 1, colorHex: '0000FF' },
    ];
    expect(written({ kind: 'linear', angle: 180, stops })).toEqual({
      xml: '<v:fill color2="#0000FF" angle="270" colors="0f #FF0000;65536f #0000FF" focus="100%" type="gradient"/>',
      back: { kind: 'linear', angle: 180, scaled: true, heldToPage: true, stops },
    });
    // A slanted one is scaled to the page in VML unless it says it is not.
    const slanted = { kind: 'linear', angle: 45, stops } as const;
    expect(written(slanted).back).toEqual({ ...slanted, heldToPage: true });
    expect(written({ ...slanted, scaled: true }).back).toMatchObject({ angle: 45, scaled: true });
    const { xml, back } = written({
      kind: 'radial',
      sweep: 'rect',
      center: { x: 1, y: 0.25 },
      stops,
    });
    expect(xml).toContain('focusposition="65536f,16384f"');
    expect(back).toEqual({ kind: 'radial', sweep: 'rect', center: { x: 1, y: 0.25 }, stops });
  });
});
