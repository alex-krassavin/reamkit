/**
 * Where the baseline of a slide's line is. PowerPoint makes a line 1.2 times its size in every
 * face, and parts it over and under the baseline as the face's Windows cell is parted (the
 * thumbnails and the pictures of slides PowerPoint left in files).
 */
import { describe, expect, it } from 'vitest';

import { buildPpt } from './fixtures/build-ppt';
import { buildPptx } from './fixtures/build-pptx';
import type { FlowDoc } from '@/core/ir/flow';
import type { TextLineItem } from '@/layout/page-doc';
import { FontRegistry, buildTrueType } from '@/core/font';
import { slideBaseline } from '@/core/fonts/slide-face-lines';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { lineBand } from '@/layout/page-doc';

/** A face whose Windows cell is 900 over the baseline and 300 under it. */
const REGISTRY = FontRegistry.fromBytes({
  regular: buildTrueType({
    family: 'Even',
    bold: false,
    italic: false,
    postScriptName: 'Even',
    glyphs: [
      { codePoints: [0x20, 0x2022], outline: [], advance: 600 },
      {
        codePoints: Array.from({ length: 26 }, (_, i) => 0x61 + i),
        outline: [
          { op: 'move', x: 0.1, y: 0 },
          { op: 'line', x: 0.5, y: 0 },
          { op: 'line', x: 0.5, y: 0.7 },
          { op: 'close' },
        ],
        advance: 600,
      },
    ],
    kerning: [],
    ascent: 900,
    descent: -300,
    fsType: 0,
  }),
});

/** The lines of a deck's first slide, from the top. */
const linesOf = (flow: FlowDoc): ReadonlyArray<TextLineItem> =>
  layoutStyledDocument(flow.body, { ...flowRenderOptions(flow), registry: REGISTRY })
    .pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line')
    .filter((c) => c.line.tokens.some((t) => t.kind === 'text' && t.text.trim() !== ''));

/** The words of a line. */
const textOf = ({ line }: TextLineItem): string =>
  line.tokens.map((t) => (t.kind === 'text' ? t.text : '')).join('');

const run = (text: string, face?: string, size = 20, more = ''): string =>
  `<a:r><a:rPr lang="en" sz="${size * 100}"${more}>${face ? `<a:latin typeface="${face}"/>` : ''}</a:rPr><a:t>${text}</a:t></a:r>`;
const para = (inside: string, pPr = ''): string => `<a:p>${pPr}${inside}</a:p>`;
/** A box 72 pt down the slide and 200 high with insets of 10, its paragraphs in it. */
const box = (paragraphs: string, bodyPr = ''): FlowDoc =>
  Ream.parse(
    buildPptx([
      '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
        '<p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5080000" cy="2540000"/></a:xfrm>' +
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody>' +
        `<a:bodyPr wrap="square" tIns="127000" bIns="127000"${bodyPr}/>${paragraphs}</p:txBody></p:sp>`,
    ]),
  ).flow;
/** How far under the top of the box's text each line has its baseline. */
const downs = (flow: FlowDoc): ReadonlyArray<number> =>
  linesOf(flow)
    .map((l) => l.baselineY - 82)
    .filter((down) => down > 0);

const CALIBRI = (1.2 * 1950) / (1950 + 550);
const ARIAL = (1.2 * 1854) / (1854 + 434);

describe('the baseline of a slide’s line', () => {
  it.each([
    ['Calibri', CALIBRI],
    ['Arial', ARIAL],
    ['Times New Roman', (1.2 * 1825) / (1825 + 443)],
    ['Consolas', (1.2 * 1884) / (1884 + 514)],
    ['MS PGothic', (1.2 * 1760) / (1760 + 288)],
  ])('is where %s has it, in the size of the words', (face, share) => {
    for (const size of [20, 40]) {
      expect(downs(box(para(run('one', face, size))))[0]).toBeCloseTo(size * share, 1);
    }
  });

  it('is where the face in hand has it, for a family that is not known', () => {
    expect(downs(box(para(run('one', 'Nobody Has This'))))[0]).toBeCloseTo(20 * 1.2 * 0.75, 6);
  });

  it('leaves the lines 1.2 times their size apart', () => {
    const [first, second, third] = downs(
      box(para(run('one', 'Arial')) + para(run('two', 'Arial')) + para(run('three', 'Calibri'))),
    );
    expect(second! - first!).toBeCloseTo(24, 6);
    expect(third! - second!).toBeCloseTo(24 - 20 * (ARIAL - CALIBRI), 1);
  });

  it('is as low as the highest words on the line need', () => {
    const mixed = para(run('one ', 'Calibri') + run('two', 'Arial'));
    expect(downs(box(mixed))[0]).toBeCloseTo(20 * ARIAL, 1);
    const sizes = para(run('one ', 'Arial', 10) + run('two', 'Calibri', 30));
    expect(downs(box(sizes))[0]).toBeCloseTo(30 * CALIBRI, 1);
  });

  it('does not go by a bullet', () => {
    const bullet =
      '<a:pPr marL="342900" indent="-342900"><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>';
    expect(downs(box(para(run('one', 'Calibri'), bullet)))[0]).toBeCloseTo(20 * CALIBRI, 1);
  });

  it('stands as far over the foot of a box whose words are at the foot', () => {
    const [last] = downs(box(para(run('one', 'Arial')), ' anchor="b"'));
    expect(180 - last!).toBeCloseTo(20 * (1.2 - ARIAL), 1);
    const [middle] = downs(box(para(run('one', 'Arial')), ' anchor="ctr"'));
    expect(middle).toBeCloseTo(90 - 12 + 20 * ARIAL, 1);
  });

  it('is there in a .ppt too', () => {
    const anchor = { x: 0, y: 0, w: 2000, h: 1000 };
    const charRuns = [{ length: 4, sizePt: 18, fontRef: 0 }];
    const deck = buildPpt([{ boxes: [{ anchor, text: 'one', charRuns }] }], { fonts: ['Calibri'] });
    const { flow } = Ream.parse(deck);
    const { line } = linesOf(flow).find((l) => textOf(l) === 'one')!;
    expect(line.faceDescentPt! / line.maxFontSizePt).toBeCloseTo(1.2 * 0.22, 6);
  });

  it.each([
    // Of 24 points Calibri has 5.28 under the baseline.
    ['200 %', '<a:spcPct val="200000"/>', 48, 12],
    ['110 %', '<a:spcPct val="110000"/>', 26.4, 6.6],
    ['100 %', '<a:spcPct val="100000"/>', 24, 5.28],
    ['90 %', '<a:spcPct val="90000"/>', 21.6, 5.28],
    ['70 %', '<a:spcPct val="70000"/>', 16.8, 4.2],
    ['30 pt', '<a:spcPts val="3000"/>', 30, 7.5],
    ['22 pt', '<a:spcPts val="2200"/>', 22, 5.5],
    ['15 pt', '<a:spcPts val="1500"/>', 15, 3.75],
  ])('is where a line spaced at %s has it, the first one too', (_, spacing, pitch, under) => {
    const one = para(run('one', 'Calibri'), `<a:pPr><a:lnSpc>${spacing}</a:lnSpc></a:pPr>`);
    const [first, second] = downs(box(one + one));
    expect(first).toBeCloseTo(pitch - under, 1);
    expect(second! - first!).toBeCloseTo(pitch, 6);
    const [last] = downs(box(one, ' anchor="b"'));
    expect(180 - last!).toBeCloseTo(under, 1);
  });

  it('has a highlight and a link as high as the line round it', () => {
    const line = linesOf(box(para(run('one', 'Arial')))).at(-1);
    const { above, below } = lineBand(line!.line);
    expect(above + below).toBeCloseTo(24, 6);
    expect(above).toBeCloseTo(20 * ARIAL, 1);
  });
});

describe('slideBaseline', () => {
  it('knows a family by its name in any case', () => {
    expect(slideBaseline({ family: ' CALIBRI ' }, 10)).toBeCloseTo(9.36, 6);
    expect(slideBaseline({ family: 'calibri', bold: true }, 10)).toBeCloseTo(9.36, 1);
  });

  it('goes by the face in hand for another, and else by five sixths', () => {
    const drawn = { ascent: 900, descent: 300 };
    expect(slideBaseline({ family: 'Nobody Has This', drawn }, 10)).toBeCloseTo(9, 6);
    expect(slideBaseline({ family: 'Calibri', drawn }, 10)).toBeCloseTo(9.36, 6);
    expect(slideBaseline({}, 10)).toBeCloseTo(10, 6);
  });

  it('leaves a quarter under a line spaced out, and under one cut to that', () => {
    const calibri = { family: 'Calibri' };
    expect(slideBaseline(calibri, 10, 18)).toBeCloseTo(13.5, 6);
    expect(slideBaseline(calibri, 10, 12)).toBeCloseTo(9.36, 6);
    expect(slideBaseline(calibri, 10, 10.8)).toBeCloseTo(10.8 - 2.64, 6);
    expect(slideBaseline(calibri, 10, 6)).toBeCloseTo(4.5, 6);
    expect(slideBaseline(calibri, 10, 10.8, true)).toBeCloseTo(8.1, 6);
    expect(slideBaseline(calibri, 10, 12, true)).toBeCloseTo(9, 6);
  });
});
