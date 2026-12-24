// A turned shape in HTML: §20.1.7.6 `a:xfrm @rot`, `@flipV`. It had the room of its upright box,
// and lay over what stood beside it or past the page's left edge; its words stood upright in it.

import { describe, expect, it } from 'vitest';

import { buildPptx } from './fixtures/build-pptx';
import { buildXlsx } from './fixtures/build-xlsx';
import { Ream } from '@/core/converter/ream';

/** 144 points across and 72 down. */
const EXT = 'cx="1828800" cy="914400"';
const SIZE = 'width:144pt;height:72pt';
const place = (attrs: string): string =>
  `<a:xfrm ${attrs}><a:off x="0" y="0"/><a:ext ${EXT}/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="00AA00"/></a:solidFill>';
const words = (bodyPr = ''): string =>
  `<p:txBody><a:bodyPr lIns="127000" tIns="254000" rIns="381000" bIns="0" ${bodyPr}` +
  '<a:p><a:r><a:rPr lang="en-US" sz="1200"/><a:t>Nature</a:t></a:r></a:p></p:txBody>';

const htmlOf = async (file: Uint8Array): Promise<string> =>
  new TextDecoder().decode(await Ream.parse(file).convert('html'));
const onSlide = (attrs: string, text = ''): Promise<string> =>
  htmlOf(
    buildPptx([
      `<p:sp><p:nvSpPr><p:cNvPr id="3" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${place(attrs)}</p:spPr>${text}</p:sp>`,
    ]),
  );
const onSheet = (attrs: string, text = ''): Promise<string> =>
  htmlOf(
    buildXlsx({
      rows: [['x']],
      sheetShape: {
        rawAnchorXml:
          `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext ${EXT}/>` +
          '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="3" name="S"/><xdr:cNvSpPr/></xdr:nvSpPr>' +
          `<xdr:spPr>${place(attrs)}</xdr:spPr>${text.replaceAll('p:txBody', 'xdr:txBody')}</xdr:sp>` +
          '<xdr:clientData/></xdr:absoluteAnchor>',
      },
    }),
  );
const turn = (deg: number): string => `rot="${String(deg * 60000)}"`;

/** The room a shape has, and where its upright box begins in it, or nothing. */
const room = (html: string): string | undefined =>
  /<figure><div style="(?:display:inline-block;)?position:relative;(width:[\d.]+pt;height:[\d.]+pt)"><div style="position:absolute;(left:[^"]*)">/
    .exec(html)
    ?.slice(1)
    .join(' > ');
/** The look of the box a shape's words stand in. */
const wordsBox = (html: string): string =>
  /<div style="position:absolute;(left:[^"]*?);display:flex[^"]*">/.exec(html)?.[1] ?? '';

describe('a turned shape in HTML', () => {
  it('has the room it reaches over, its upright box in the middle of it', async () => {
    expect(room(await onSlide(turn(90)))).toBe(
      `width:72pt;height:144pt > left:-36pt;top:36pt;${SIZE}`,
    );
    expect(room(await onSlide(turn(30), words('/>')))).toBe(
      `width:160.71pt;height:134.35pt > left:8.35pt;top:31.18pt;${SIZE}`,
    );
    expect(room(await onSlide(turn(45)))).toBe(
      `width:152.74pt;height:152.74pt > left:4.37pt;top:40.37pt;${SIZE}`,
    );
  });

  it('has the room of its upright box where that is what it reaches over', async () => {
    for (const attrs of ['', turn(180), 'flipH="1"', 'flipV="1"']) {
      expect(room(await onSlide(attrs))).toBeUndefined();
      expect(room(await onSlide(attrs, words('/>')))).toBeUndefined();
    }
  });

  it('is turned in its place on a sheet', async () => {
    const html = await onSheet(turn(90));
    expect(html).toContain('class="drawing"');
    expect(html).toContain('<path');
    expect(room(html)).toBeUndefined();
  });
});

describe('the words of a turned shape that stays as large as it is', () => {
  // 10 pt from the left, 20 from the top, 30 from the right.
  const LEVEL = 'left:10pt;right:30pt;top:20pt;bottom:0pt';
  const look = async (attrs: string, bodyPr = '/>'): Promise<string> =>
    wordsBox(await onSheet(attrs, words(bodyPr)));
  /** Turned about the middle of the shape, 72 and 36 points in. */
  const turned = (deg: number): string =>
    `${LEVEL};transform:rotate(${String(deg)}deg);transform-origin:62pt 16pt`;

  it('turn with it, and by half where it is flipped top to bottom', async () => {
    expect(await look('')).toBe(LEVEL);
    expect(await look(turn(30))).toBe(turned(30));
    expect(await look('flipH="1"')).toBe(LEVEL);
    expect(await look('flipV="1"')).toBe(turned(180));
    // The anchor of a sheet holds a quarter-turned shape as it lies: upright it is 72 by 144.
    expect(await look(`flipV="1" ${turn(270)}`)).toBe(
      `${LEVEL};transform:rotate(90deg);transform-origin:26pt 52pt`,
    );
  });

  it('turn by the turn of their own, and back by it', async () => {
    expect(await look('', 'rot="5400000"/>')).toBe(turned(90));
    // On a slide too, where the room is the shape's and not theirs.
    expect(wordsBox(await onSlide('', words('rot="5400000"/>')))).toBe(turned(90));
    expect(wordsBox(await onSlide(turn(30), words('/>')))).toBe(turned(30));
    expect(await look('flipV="1"', 'rot="10800000"/>')).toBe(LEVEL);
  });

  it('stay level where they are to, in the box as it is once turned', async () => {
    expect(await look(turn(30), 'upright="1"/>')).toBe(LEVEL);
    // A quarter: 144 points across and 72 down, each inset on the next side round.
    expect(await look(turn(90), 'upright="1"/>')).toBe(
      'left:-36pt;right:-16pt;top:46pt;bottom:66pt',
    );
    expect(await look(turn(180), 'upright="1"/>')).toBe('left:30pt;right:10pt;top:0pt;bottom:20pt');
  });

  it('run down, or up, where their lines do', async () => {
    const sideways = 'writing-mode:vertical-rl;text-orientation:sideways';
    expect(await look('', 'vert="vert"/>')).toBe(`${LEVEL};${sideways}`);
    // On its head, each inset is on the side across, so that it is on its own once turned.
    expect(await look('', 'vert="vert270"/>')).toBe(
      `left:30pt;right:10pt;top:0pt;bottom:20pt;transform:rotate(180deg);transform-origin:42pt 36pt;${sideways}`,
    );
    expect(await look('', 'vert="eaVert"/>')).toBe(
      `${LEVEL};writing-mode:vertical-rl;text-orientation:mixed`,
    );
    expect(await look(turn(90), 'vert="vert270"/>')).toContain('transform:rotate(270deg)');
  });

  it('are turned about their own middle by a camera that looks straight at them', async () => {
    const camera =
      '><a:scene3d><a:camera prst="orthographicFront"><a:rot lat="0" lon="0" rev="5400000"/></a:camera>' +
      '<a:lightRig rig="threePt" dir="t"/></a:scene3d></a:bodyPr>';
    expect(await onSlide('', words(camera))).toMatch(
      /<div style="transform:rotate\((?:90|270|-90)deg\)">\s*<p/u,
    );
  });
});

describe('a turned box that makes room for its words', () => {
  interface Look {
    readonly box: string;
    readonly drawing: string;
    readonly words: string;
  }
  const look = async (attrs: string, bodyPr = '/>'): Promise<Look> => {
    const html = await onSlide(attrs, words(bodyPr));
    const [, box, drawing, held] =
      /<figure><div style="position:relative;display:grid;([^"]*)"><div style="position:absolute;([^"]*)">[^]*?<\/svg>(?:<\/div>)+<div style="position:relative;([^"]*?);display:flex/u.exec(
        html,
      )!;
    return { box: box!, drawing: drawing!, words: held! };
  };
  const LEVEL = 'width:144pt;min-height:72pt;max-width:100%';
  const SIDEWAYS = 'writing-mode:vertical-rl;text-orientation:sideways';
  const HALF = 'transform:rotate(180deg)';

  it('grows down the page where they are level or on their head', async () => {
    expect(await look('')).toEqual({
      box: LEVEL,
      drawing: 'left:0;top:0',
      words: 'min-width:0;padding:20pt 30pt 0pt 10pt',
    });
    // The first line at the foot of the page's box, and the drawing with it.
    for (const attrs of [turn(180), 'flipV="1"']) {
      expect(await look(attrs)).toEqual({
        box: LEVEL,
        drawing: 'left:0;bottom:0;display:flex',
        words: `min-width:0;padding:20pt 30pt 0pt 10pt;${HALF}`,
      });
    }
  });

  it('grows across it where they run down or up, as high as the shape reaches', async () => {
    const box = 'width:max-content;min-width:72pt;height:144pt';
    const held = 'box-sizing:border-box;height:144pt';
    expect(await look(turn(90))).toEqual({
      box,
      drawing: 'top:0;right:0',
      words: `${held};padding:10pt 20pt 30pt 0pt;${SIDEWAYS}`,
    });
    expect(await look(turn(270))).toEqual({
      box,
      drawing: 'left:0;top:0',
      words: `${held};padding:10pt 20pt 30pt 0pt;${SIDEWAYS};${HALF}`,
    });
    const upright = await look('', 'vert="vert"/>');
    expect(upright.box).toBe('width:max-content;min-width:144pt;height:72pt');
    expect(upright.words).toBe(
      `box-sizing:border-box;height:72pt;padding:20pt 30pt 0pt 10pt;${SIDEWAYS}`,
    );
  });

  it('has them level where their turns make up for the shape’s', async () => {
    const box = 'width:72pt;min-height:144pt;max-width:100%';
    const up = await look(turn(90), 'vert="vert270"/>');
    expect(up).toEqual({
      box,
      drawing: 'left:0;top:0',
      words: 'min-width:0;padding:10pt 20pt 30pt 0pt',
    });
    expect(await look(turn(90), 'upright="1"/>')).toEqual(up);
  });

  it('has its drawing where the anchor holds it', async () => {
    const drawing = async (attrs: string, anchor: string): Promise<string> =>
      (await look(attrs, `anchor="${anchor}"/>`)).drawing;
    expect(await drawing(turn(90), 'b')).toBe('left:0;top:0');
    expect(await drawing(turn(180), 'b')).toBe('left:0;top:0');
    expect(await drawing(turn(270), 'b')).toBe('top:0;right:0');
    expect(await drawing(turn(270), 'ctr')).toBe(
      'left:0;right:0;top:0;display:flex;justify-content:center',
    );
  });

  it('has the room of the turned shape, whose drawing stands turned in it', async () => {
    expect(await onSlide(turn(90), words('/>'))).toContain(
      'width:72pt;height:144pt"><div style="position:absolute;left:-36pt;top:36pt;',
    );
  });
});

describe('words that do not wrap, in HTML', () => {
  const NONE = 'wrap="none"/>';
  const said = (pPr: string, bodyPr = NONE): string =>
    words(bodyPr).replace('<a:p>', `<a:p>${pPr}`);
  /** The box of the words and the one round them. */
  const boxOf = (html: string): string =>
    /<div style="[^"]*display:flex;flex-direction[^>]*>\s*(?:<div[^>]*>)?/u.exec(html)![0];
  const run = (side: string): string =>
    `<div style="align-self:${side};inline-size:max-content;min-inline-size:100%;white-space:nowrap">`;

  it('run out of a box on a sheet on the side they are not set against', async () => {
    const at = async (pPr: string): Promise<string> => boxOf(await onSheet('', said(pPr)));
    expect(await at('')).toContain(run('flex-start'));
    expect(await at('<a:pPr algn="ctr"/>')).toContain(run('center'));
    expect(await at('<a:pPr algn="r"/>')).toContain(run('flex-end'));
    // The end of a line that is read from the right is on the left.
    expect(await at('<a:pPr rtl="1" algn="r"/>')).toContain(run('flex-end'));
    expect(await at('<a:pPr rtl="1" algn="l"/>')).toContain(run('flex-start'));
  });

  /** The box, its drawing and its words. */
  const looksOf = async (attrs: string, pPr = '', bodyPr = NONE): Promise<Array<string>> =>
    [
      .../<figure><div style="([^"]*)"><div style="([^"]*)">[^]*?<\/svg>(?:<\/div>)+<div style="([^"]*?);display:flex/u.exec(
        await onSlide(attrs, said(pPr, bodyPr)),
      )!,
    ].slice(1);

  it('make the box as long as they are where it follows the one before', async () => {
    const [box, , held] = await looksOf('');
    expect(box).toBe(
      'position:relative;display:grid;width:max-content;' +
        'min-width:min(144pt,100%);min-height:72pt;max-width:100%',
    );
    expect(held).toBe('position:relative;min-width:0;padding:20pt 30pt 0pt 10pt');
    // Running down, they make it higher.
    const [tall, , down] = await looksOf(turn(90));
    expect(tall).toBe(
      'position:relative;display:grid;width:max-content;min-width:72pt;min-height:144pt',
    );
    expect(down).toContain('box-sizing:border-box;min-height:144pt;');
    expect(down).toContain('white-space:nowrap');
  });

  it('leave a box of blanks alone as it is', async () => {
    const blank = said('').replace(/<a:t>[^<]*/u, '<a:t> ');
    const html = await onSlide('', blank);
    expect(html).toContain('display:grid;width:144pt;min-height:72pt;max-width:100%');
  });

  it('have the drawing at the side they are set against', async () => {
    const at = async (attrs: string, pPr: string, bodyPr = NONE): Promise<string> =>
      (await looksOf(attrs, pPr, bodyPr))[1]!.replace(
        'position:absolute;inset:0;display:flex;',
        '',
      );
    const place = (across: string, down: string): string =>
      `justify-content:${across};align-items:${down}`;
    const [left, right] = ['', '<a:pPr algn="r"/>'];
    const middle = '<a:pPr algn="ctr"/>';
    expect(await at('', left)).toBe(place('flex-start', 'flex-start'));
    expect(await at('', right)).toBe(place('flex-end', 'flex-start'));
    expect(await at('', '<a:pPr rtl="1" algn="l"/>')).toBe(place('flex-start', 'flex-start'));
    expect(await at('', middle, `anchor="b" ${NONE}`)).toBe(place('center', 'flex-end'));
    expect(await at('', left, `anchor="ctr" ${NONE}`)).toBe(place('flex-start', 'center'));
    // Their lines begin at the top, then on the right, then at the foot of the page's box.
    expect(await at(turn(90), left)).toBe(place('flex-end', 'flex-start'));
    expect(await at(turn(180), left)).toBe(place('flex-end', 'flex-end'));
    expect(await at(turn(270), left)).toBe(place('flex-start', 'flex-end'));
    expect(await at(turn(270), right)).toBe(place('flex-start', 'flex-start'));
  });

  it('are in no columns', async () => {
    const three = 'numCol="3"/>';
    expect(await onSlide('', said('', `wrap="none" ${three}`))).not.toContain('column-count');
    expect(await onSlide('', said('', three))).toContain('column-count:3');
  });

  it('are broken into lines where they do wrap', async () => {
    const wrapped = await onSlide('', said('', '/>'));
    expect(wrapped).not.toContain('max-content');
  });
});
