import { readFileSync } from 'node:fs';

import { unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildPptx } from './fixtures/build-pptx';
import type { TextLineItem } from '@/layout/page-doc';
import { FontRegistry } from '@/core/font';
import { Ream } from '@/core/converter/ream';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §20.1.5.5 `a:camera` in an `a:bodyPr` — a shape's words turned by the camera that
// looks at them. By the thumbnails PowerPoint left in tdf128206.pptx, tdf128212.pptx
// and tdf128213.pptx, and by LibreOffice's pages of those and of 24 decks made of
// tdf128212.pptx with other angles, anchors and insets.

const FONTS = { regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')) };
const EMU = 12700;
const camera = (rot: string, prst = 'orthographicFront'): string =>
  `<a:scene3d><a:camera prst="${prst}"><a:rot ${rot}/></a:camera><a:lightRig rig="threePt" dir="t"/></a:scene3d>`;
const turnedBy = (degrees: number): string => camera(`lat="0" lon="0" rev="${degrees * 60000}"`);
const slide = (
  scene: string,
  body = 'wrap="none"',
  xfrm = '',
  words = 'Turned words',
): Uint8Array =>
  buildPptx([
    '<p:sp><p:nvSpPr><p:cNvPr id="5" name="B"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>' +
      `<a:xfrm ${xfrm}><a:off x="${100 * EMU}" y="${150 * EMU}"/><a:ext cx="${120 * EMU}" cy="${200 * EMU}"/></a:xfrm>` +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
      `<p:txBody><a:bodyPr ${body}>${scene}</a:bodyPr><a:lstStyle/>` +
      `<a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>${words}</a:t></a:r></a:p></p:txBody></p:sp>`,
  ]);

const linesOf = async (file: Uint8Array): Promise<ReadonlyArray<TextLineItem>> => {
  const { flow } = Ream.parse(file);
  const registry = FontRegistry.fromBytes(FONTS);
  const { pages } = await layoutStyledDocument(flow.body, { ...flow, registry });
  return pages[0]!.commands.filter(
    (item): item is TextLineItem => item.type === 'line' && item.line.contentWidthPt > 0,
  );
};
/** The angle the lines are set at, anticlockwise, and the middle of the line that joins their ends. */
const setAt = async (
  file: Uint8Array,
): Promise<{ readonly deg: number; readonly x: number; readonly y: number }> => {
  const lines = await linesOf(file);
  const deg = lines[0]!.rotationDeg ?? 0;
  const rad = (deg * Math.PI) / 180;
  // How far the letters' own middle stands over the baseline is left to the test.
  const ends = lines.flatMap(({ originX, baselineY, line }) => [
    [originX, baselineY],
    [
      originX + line.contentWidthPt * Math.cos(rad),
      baselineY - line.contentWidthPt * Math.sin(rad),
    ],
  ]);
  const mid = (axis: 0 | 1): number =>
    ends.reduce((sum, end) => sum + end[axis]!, 0) / Math.max(1, ends.length);
  return { deg: ((deg % 360) + 360) % 360, x: mid(0), y: mid(1) };
};
/** Where the middle of the words' baseline goes when they turn about the middle of a line's box. */
const about = (
  level: { readonly x: number; readonly y: number },
  overBaseline: number,
  deg: number,
): { readonly x: number; readonly y: number } => {
  const rad = (deg * Math.PI) / 180;
  return {
    x: level.x + overBaseline * Math.sin(rad),
    y: level.y - overBaseline + overBaseline * Math.cos(rad),
  };
};
const lossesOf = (file: Uint8Array): ReadonlyArray<string> =>
  Ream.parse(file).losses.map((loss) => loss.detail);

describe('words a camera turns', () => {
  // Turned a half, a line's baseline goes over its middle as far as it stood under it.
  const overBaselineOf = async (body: string): Promise<number> => {
    const level = await setAt(slide('', body));
    const half = await setAt(slide(turnedBy(180), body));
    expect(half.deg).toBe(180);
    expect(half.x).toBeCloseTo(level.x, 6);
    return (level.y - half.y) / 2;
  };

  it('turn about the middle of their own line, wherever it is anchored', async () => {
    for (const anchor of ['t', 'ctr', 'b']) {
      const body = `wrap="none" anchor="${anchor}"`;
      const level = await setAt(slide('', body));
      const over = await overBaselineOf(body);
      // The middle of a line of 18 pt stands some 5 to 7 pt over its baseline.
      expect(over).toBeGreaterThan(4);
      expect(over).toBeLessThan(8);
      for (const deg of [30, 90, 270]) {
        const at = await setAt(slide(turnedBy(deg), body));
        const place = about(level, over, deg);
        expect(at.deg).toBeCloseTo(deg, 6);
        expect(at.x).toBeCloseTo(place.x, 6);
        expect(at.y).toBeCloseTo(place.y, 6);
      }
    }
  });

  it('turn as one block where they wrap, and on top of the turn of their shape', async () => {
    const words = 'Turned words on lines of their own';
    const level = await linesOf(slide('', 'wrap="square"', '', words));
    expect(level.length).toBeGreaterThan(1);
    const turned = await linesOf(slide(turnedBy(90), 'wrap="square"', '', words));
    expect(turned.map((line) => line.rotationDeg)).toEqual(turned.map(() => -270));
    const step = level[1]!.baselineY - level[0]!.baselineY;
    expect(turned[1]!.originX - turned[0]!.originX).toBeCloseTo(step, 6);

    const shape = await setAt(slide('', 'wrap="none"', 'rot="2700000"'));
    const both = await setAt(slide(turnedBy(45), 'wrap="none"', 'rot="2700000"'));
    expect([shape.deg, both.deg]).toEqual([315, 0]);
    expect(Math.hypot(both.x - shape.x, both.y - shape.y)).toBeLessThan(8);
  });

  it('are a loss only where it looks at them from the side', () => {
    const told = 'the 3-D camera of a shape’s words';
    expect(lossesOf(slide(turnedBy(90)))).not.toContain(told);
    expect(lossesOf(slide(camera('lat="0" lon="1200000" rev="5400000"')))).toContain(told);
    expect(lossesOf(slide(camera('lat="0" lon="0" rev="5400000"', 'isometricTopUp')))).toContain(
      told,
    );
  });

  it('are written so into a .docx', async () => {
    const docx = await Ream.parse(slide(turnedBy(90))).convert('docx', { fonts: FONTS });
    const xml = new TextDecoder().decode(unzipSync(docx)['word/document.xml']);
    expect(xml).toContain('<a:rot lat="0" lon="0" rev="5400000"/></a:camera>');
  });
});

describe('insets wider than their shape', () => {
  // tdf128206.pptx: 212.6 pt on the right of an arrow whose words have 114.8.
  it('leave the words the middle between them', async () => {
    const body = (right: number): string => `wrap="none" lIns="0" rIns="${right * EMU}"`;
    const [level] = await linesOf(slide('', body(120)));
    const [crossed] = await linesOf(slide('', body(220)));
    expect(level!.originX).toBeCloseTo(100, 6);
    expect(crossed!.originX).toBeCloseTo(50, 6);
  });
});
