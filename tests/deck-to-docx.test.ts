import { describe, expect, it } from 'vitest';
import { strFromU8, unzipSync } from 'fflate';

import { buildTinyPng } from './fixtures/build-png';
import { buildPpt } from './fixtures/build-ppt';
import { buildPptx } from './fixtures/build-pptx';

import { pt } from '@/core/ir';
import { Ream } from '@/index';
import { writeDocx } from '@/word/docx-writer';

// §21.1.2.1.1 — the drawing engine sets a slide's words by rules of its own. A
// deck written as a Word document states them so that Word sets them in place.

const EMU = 12700;
const paragraph = (text: string, before = 0, after = 0): string =>
  `<a:p><a:pPr><a:spcBef><a:spcPts val="${String(before * 100)}"/></a:spcBef>` +
  `<a:spcAft><a:spcPts val="${String(after * 100)}"/></a:spcAft></a:pPr>` +
  `<a:r><a:rPr lang="en-US" sz="1800"/><a:t>${text}</a:t></a:r></a:p>`;
const box = (paragraphs: string, line = '', body = ''): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${72 * EMU}" y="${72 * EMU}"/><a:ext cx="${300 * EMU}" cy="${200 * EMU}"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${line}</p:spPr>` +
  `<p:txBody><a:bodyPr${body}/>${paragraphs}</p:txBody></p:sp>`;
const table = (cells: ReadonlyArray<string>, margins = ''): string =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
  `<p:xfrm><a:off x="${36 * EMU}" y="${126 * EMU}"/><a:ext cx="${400 * EMU}" cy="${60 * EMU}"/></p:xfrm>` +
  `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>` +
  `<a:tblGrid>${cells.map(() => `<a:gridCol w="${200 * EMU}"/>`).join('')}</a:tblGrid><a:tr h="${30 * EMU}">` +
  cells
    .map((text) => `<a:tc><a:txBody><a:bodyPr/>${text}</a:txBody><a:tcPr${margins}/></a:tc>`)
    .join('') +
  `</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;

/** A box's own colour, which shows how wide it is. */
const filled = '<a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill>';
const writtenFrom = async (deck: Uint8Array): Promise<string> =>
  strFromU8(unzipSync(await Ream.parse(deck).convert('docx'))['word/document.xml']!);
const documentOf = (...slides: ReadonlyArray<string>): Promise<string> =>
  writtenFrom(buildPptx(slides));
/** A slide with a square picture among its parts, as `rId9`. */
const withDot = (slide: string): Uint8Array =>
  buildPptx([slide], {
    media: { 'ppt/media/dot.png': buildTinyPng(10, 10, [0, 0, 0, 255]) },
    slideRels: [
      '<Relationship Id="rId9" Target="../media/dot.png" ' +
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"/>',
    ],
  });
/** The first line height a document states, and its rule. */
const lineOf = (xml: string): string => {
  const [, height, rule] = /w:line="(\d+)" w:lineRule="(\w+)"/u.exec(xml) ?? [];
  return `${height ?? '-'} ${rule ?? '-'}`;
};
/** The spaces before and after the paragraphs that hold words, in points. */
const spacesOf = (xml: string): string =>
  [...xml.matchAll(/<w:p>(?:(?!<\/?w:p>).)*?<w:t xml:space="preserve">[a-z]+<\/w:t>/gu)]
    .map(([p]) => {
      const at = (name: string): number =>
        Number(new RegExp(` w:${name}="(\\d+)"`, 'u').exec(p)?.[1] ?? 0) / 20;
      return `${String(at('before'))}/${String(at('after'))}`;
    })
    .join(' ');

describe('a deck written as a Word document', () => {
  it('states the spaces of a box as Word adds them, without the outer ones', async () => {
    const three = paragraph('one', 10, 6) + paragraph('two', 8, 0) + paragraph('three', 5, 12);
    // 6 after and 8 before are 14 on a slide and would be 8 in Word.
    expect(spacesOf(await documentOf(box(three)))).toBe('0/14 0/0 5/0');
  });

  it('states a line as the multiple of its face’s own that comes to PowerPoint’s', async () => {
    const run = (face: string, size: number, more = ''): string =>
      `<a:r><a:rPr lang="en-US" sz="${size * 100}"${more}><a:latin typeface="${face}"/></a:rPr><a:t>word</a:t></a:r>`;
    const line = async (runs: string, pPr = ''): Promise<string> =>
      lineOf(await documentOf(box(`<a:p><a:pPr>${pPr}</a:pPr>${runs}</a:p>`)));
    // 1.2 of the size: of Arial's 2355 of 2048, and of Lucida Sans Unicode's 3147.
    expect(await line(run('Arial', 18))).toBe('250 auto');
    expect(await line(run('Lucida Sans Unicode', 18))).toBe('187 auto');
    const pct = (value: number): string => `<a:lnSpc><a:spcPct val="${value * 1000}"/></a:lnSpc>`;
    expect(await line(run('Arial', 18), pct(90))).toBe('225 auto');
    // The larger text sets the line, whose face's it is then a multiple of.
    expect(await line(run('Lucida Sans Unicode', 10) + run('Arial', 40))).toBe('250 auto');
    expect(await line(run('Arial', 40) + run('LUCIDA SANS UNICODE', 10))).toBe('250 auto');
    // A face with a gap above its ascent: Candara's 1484, 452 and 564.
    expect(await line(run('Candara', 18))).toBe('236 auto');
    // A line of no words, by the size and the face of its mark.
    const blank =
      '<a:endParaRPr sz="1800"><a:latin typeface="Lucida Sans Unicode"/></a:endParaRPr>';
    expect(await line(blank)).toBe('187 auto');
    // A cut Word sets at another line than its family's.
    expect(await line(run('Helvetica Neue', 18))).not.toBe(
      await line(run('Helvetica Neue', 18, ' b="1"')),
    );
    // Points stay points; a face Word has none of keeps the slide's share.
    const points = '<a:lnSpc><a:spcPts val="2000"/></a:lnSpc>';
    expect(await line(run('Arial', 18), points)).toBe('400 exact');
    expect(await line(run('No Such Face', 18), pct(90))).toBe('216 auto');
  });

  it('states the line of a cell and of an old deck so too', async () => {
    const words = `<a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>word</a:t></a:r></a:p>`;
    expect(lineOf(await documentOf(table([words])))).toBe('250 auto');
    const anchor = { x: 0, y: 0, w: 2000, h: 1000 };
    const charRuns = [{ length: 5, sizePt: 18, fontRef: 0 }];
    const old = buildPpt([{ boxes: [{ anchor, text: 'word', charRuns }] }], { fonts: ['Arial'] });
    expect(lineOf(await writtenFrom(old))).toBe('250 auto');
  });

  it('leaves the lines of a sheet’s text as they are stated', async () => {
    const words = `<a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>word</a:t></a:r></a:p>`;
    const { flow } = Ream.parse(buildPptx([box(words)]));
    const line = (from: Partial<typeof flow>): string =>
      lineOf(strFromU8(unzipSync(writeDocx({ ...flow, ...from }).bytes)['word/document.xml']!));
    expect(line({})).toBe('250 auto');
    expect(line({ typesetBy: 'excel' })).toBe('- -');
  });

  it('takes what a bullet adds to its line in Word out of the space above it', async () => {
    const item = (bullet: string, before = 12): string =>
      `<a:p><a:pPr marL="342900" indent="-342900"><a:spcBef><a:spcPts val="${before * 100}"/></a:spcBef>` +
      `${bullet}</a:pPr><a:r><a:rPr sz="2000"><a:latin typeface="Arial"/></a:rPr><a:t>word</a:t></a:r></a:p>`;
    // The space between the two paragraphs, in twips, whichever has it.
    const space = async (bullet: string, before?: number): Promise<number> => {
      const xml = await writtenFrom(withDot(box(item(bullet) + item(bullet, before))));
      expect(lineOf(xml)).toBe('250 auto');
      const [first = '', second = ''] = xml.match(/<w:pPr>(?:(?!<w:pPr>).)*?>word</gsu) ?? [];
      const stated = (side: string, of: string): number =>
        Number(new RegExp(`w:${side}="([^"]*)"`, 'u').exec(of)?.[1] ?? 0);
      return stated('after', first) + stated('before', second);
    };
    const arial = '<a:buFont typeface="Arial"/>';
    expect(await space(`${arial}<a:buChar char="•"/>`)).toBe(240);
    // Word draws a ➤, which Arial lacks, in Segoe UI Symbol, whose line is 2724 of 2048 and
    // not 2355: 1.044 times 0.18 of 20 points more.
    expect(await space(`${arial}<a:buChar char="➤"/>`)).toBe(165);
    // A ▪ Arial has, and it stands on Arial's line.
    expect(await space(`${arial}<a:buChar char="▪"/>`)).toBe(240);
    // One half as large again: half of the 1.2 of 20 points.
    expect(await space(`<a:buSzPct val="150000"/>${arial}<a:buChar char="•"/>`)).toBe(0);
    expect(await space(`<a:buSzPct val="150000"/>${arial}<a:buChar char="•"/>`, 20)).toBe(160);
    // A picture is 0.7 of the size high, and only what of it stands above the words counts:
    // 28 points less the 18.76 of Arial's.
    const picture = '<a:buBlip><a:blip r:embed="rId9"/></a:buBlip>';
    expect(await space(picture)).toBe(240);
    expect(await space(`<a:buSzPct val="200000"/>${picture}`)).toBe(55);
  });

  it('sets a picture that fills its indent right before its words', async () => {
    // 20 points at 0.7 is 14 wide, in an indent of 27 and of 13.
    const between = async (indent: number): Promise<string> => {
      const words =
        `<a:p><a:pPr marL="${indent * EMU}" indent="${-indent * EMU}"><a:buBlip><a:blip r:embed="rId9"/></a:buBlip>` +
        `</a:pPr><a:r><a:rPr sz="2000"/><a:t>word</a:t></a:r></a:p>`;
      const xml = await writtenFrom(withDot(box(words)));
      return xml.slice(xml.indexOf('</w:drawing>'), xml.indexOf('word<'));
    };
    expect(await between(27)).toContain('<w:tab/>');
    expect(await between(13)).not.toContain('<w:tab/>');
  });

  it('keeps the direction in which Word stands East Asian letters upright', async () => {
    const direction = async (vert: string): Promise<string | undefined> => {
      const words = '<a:p><a:r><a:t>縦書き</a:t></a:r></a:p>';
      const xml = await documentOf(box(words, '', ` vert="${vert}"`));
      return / vert="([^"]*)"/u.exec(xml)?.[1];
    };
    expect(await direction('eaVert')).toBe('eaVert');
    expect(await direction('mongolianVert')).toBe('eaVert');
    expect(await direction('vert')).toBe('vert');
    expect(await direction('vert270')).toBe('vert270');
    expect(await direction('horz')).toBeUndefined();
    const cell = async (vert: string): Promise<string | undefined> => {
      const words = '<a:p><a:r><a:t>縦書き</a:t></a:r></a:p>';
      const xml = await documentOf(table([words], ` vert="${vert}"`));
      return /<w:textDirection w:val="([^"]*)"/u.exec(xml)?.[1];
    };
    expect(await cell('eaVert')).toBe('tbRlV');
    expect(await cell('vert')).toBe('tbRl');
    expect(await cell('vert270')).toBe('btLr');
  });

  it('sets a character wider than its indent right before its words', async () => {
    // Word's tab would go on to the next stop, half an inch away.
    const between = async (
      char: string,
      indent: number,
      face = 'Arial',
      b = '',
    ): Promise<string> => {
      const words =
        `<a:p><a:pPr marL="${40 * EMU}" indent="${-indent * EMU}"><a:buFont typeface="${face}"/>` +
        `<a:buChar char="${char}"/></a:pPr><a:r><a:rPr sz="2000"${b}/><a:t>word</a:t></a:r></a:p>`;
      const xml = await documentOf(box(words));
      return xml.slice(xml.indexOf(char), xml.indexOf('word<')).replace(/<(?!w:tab)[^>]*>/gu, '');
    };
    // At 20 points • is 7 wide and in Calibri 9.96, ▪ 7.1, ● 12.1, ➥ 18.6, W in Times New Roman 18.9 and bold 20.
    expect(await between('•', 8)).toBe('•<w:tab/>');
    expect(await between('•', 6)).toBe('•');
    expect(await between('•', 10, 'Calibri')).toBe('•<w:tab/>');
    expect(await between('•', 9, 'Calibri')).toBe('•');
    expect(await between('▪', 8)).toBe('▪<w:tab/>');
    expect(await between('▪', 7)).toBe('▪');
    expect(await between('●', 13)).toBe('●<w:tab/>');
    expect(await between('●', 12)).toBe('●');
    expect(await between('➥', 19)).toBe('➥<w:tab/>');
    expect(await between('➥', 18)).toBe('➥');
    expect(await between('W', 19.5, 'Times New Roman')).toBe('W<w:tab/>');
    expect(await between('W', 19.5, 'Times New Roman', ' b="1"')).toBe('W');
    // How wide a letter of another script is, is not known, and it keeps its tab.
    expect(await between('字', 13)).toBe('字<w:tab/>');
  });

  it('sets a bullet with no indent right before its words', async () => {
    const bullet = async (indent: string): Promise<string> => {
      const words = `<a:p><a:pPr${indent}><a:buChar char="•"/></a:pPr><a:r><a:t>word</a:t></a:r></a:p>`;
      const xml = await documentOf(box(words));
      return xml.slice(xml.indexOf('•'), xml.indexOf('word<')).replace(/<(?!w:tab)[^>]*>/gu, '');
    };
    expect(await bullet(' marL="0" indent="0"')).toBe('•');
    expect(await bullet(' marL="342900" indent="-342900"')).toBe('•<w:tab/>');
  });

  it('lets words that surely fit their box wrap in it, for Word narrows a box that does not', async () => {
    interface Case {
      readonly body?: string;
      readonly size?: number;
      readonly para?: string;
      readonly bullet?: string;
      readonly run?: string;
      readonly latin?: string;
      readonly geometry?: string;
    }
    const slide = (words: string, given: Case = {}): Uint8Array => {
      const {
        body = '',
        size = 40,
        para = '',
        bullet = '',
        run = '',
        latin = '',
        geometry = 'rect',
      } = given;
      const properties = `<a:rPr sz="${size * 100}"${run}>${latin}</a:rPr>`;
      const runs = words
        .split('|')
        .map((line) => `<a:r>${properties}<a:t>${line}</a:t></a:r>`)
        .join(`<a:br>${properties}</a:br>`);
      return withDot(
        box(
          `<a:p><a:pPr algn="ctr"${para}>${bullet}</a:pPr>${runs}</a:p>`,
          filled,
          ` wrap="none"${body.includes('lIns') ? '' : ' lIns="0"'} rIns="0"${body}`,
        ).replace('prst="rect"', `prst="${geometry}"`),
      );
    };
    const wraps = async (words: string, given?: Case): Promise<boolean> =>
      !(await writtenFrom(slide(words, given))).includes('wrap="none"');
    /** The largest size at which the words wrap. */
    const upTo = async (words: string, given: Case = {}): Promise<number> => {
      let size = 100;
      while (size > 0 && !(await wraps(words, { ...given, size }))) size--;
      return size;
    };
    const face = (name: string, more = ''): Case => ({
      run: more,
      latin: `<a:latin typeface="${name}"/>`,
    });
    const arial = face('Arial');
    // The box is 300 points wide, and Arial's "a title of" 3.502 of its size: with a
    // fiftieth more, 83 points fit.
    expect(await upTo('a title of', arial)).toBe(83);
    expect(await upTo('a title of', face('Arial', ' b="1"'))).toBe(76);
    expect(await upTo('a title of', face('Arial', ' cap="all"'))).toBe(55);
    expect(await upTo('a title of', face('Arial', ' cap="small"'))).toBe(55);
    expect(await upTo('a title of', face('Arial', ' spc="1000"'))).toBe(55);
    expect(await upTo('a title of', face('Times New Roman'))).toBe(88);
    expect(await upTo('a title of', face('Courier New'))).toBe(49);
    // Of no other face the widths are known: a quarter more than Arial's, or 0.62 a letter.
    expect(await upTo('a title of', face('Verdana'))).toBe(68);
    expect(await upTo('a title of', face('Verdana', ' b="1"'))).toBe(62);
    expect(await upTo('a title of', face('Consolas'))).toBe(48);
    expect(await upTo('漢字', arial)).toBe(100);
    expect(await upTo('漢字漢字', arial)).toBe(62);
    expect(await upTo('a title of|a', arial)).toBe(83);
    expect(await upTo('a|a title of', arial)).toBe(83);
    // Sides that take 30 points from the words, and an ellipse, 0.7071 of whose width they have.
    expect(await upTo('a title of', { ...arial, body: ' lIns="381000"' })).toBe(75);
    expect(await upTo('a title of', { ...arial, para: ' marL="381000"' })).toBe(75);
    expect(await upTo('a title of', { ...arial, para: ' marR="381000"' })).toBe(75);
    expect(await upTo('a title of', { ...arial, para: ' indent="381000"' })).toBe(75);
    expect(await upTo('a title of', { ...arial, geometry: 'ellipse' })).toBe(59);
    const small = { ...arial, size: 20 };
    const [dot, picture] = [
      '<a:buChar char="•"/>',
      '<a:buBlip><a:blip r:embed="rId9"/></a:buBlip>',
    ];
    expect(await wraps('a title', { ...small, bullet: dot })).toBe(true);
    expect(await wraps('a title', { ...small, bullet: picture })).toBe(false);
    expect(await wraps('a\tb', small)).toBe(false);
    expect(await wraps('a title', { ...small, body: ' vert="vert"' })).toBe(false);
    expect(await wraps('a title', { ...small, body: ' anchorCtr="1"' })).toBe(false);
    // Word's own box keeps it: there it says how wide the box is.
    const { markersStand: _unset, ...flow } = Ream.parse(slide('a title')).flow;
    const { bytes } = writeDocx({ ...flow, typesetBy: 'word' });
    expect(strFromU8(unzipSync(bytes)['word/document.xml']!)).toContain('wrap="none"');
  });

  it('gives words that do not wrap the room they need, where a slide sets them', async () => {
    // The box is 300 points wide and stands 72 from the left; "mm" has 1.666 of its size, with a
    // fiftieth more 339.86 points at 200.
    const words = (align = 'ctr', size = 200, text = 'mm'): string =>
      `<a:p><a:pPr algn="${align}"/><a:r><a:rPr sz="${size * 100}"><a:latin typeface="Arial"/></a:rPr>` +
      `<a:t>${text}</a:t></a:r></a:p>`;
    const written = async (
      paragraphs: string,
      { sides = [0, 0], shape = '', prst = 'rect', turn = '' } = {},
    ): Promise<string> => {
      const [left, right] = sides.map((side) => Math.round(side * EMU));
      const xml = await documentOf(
        box(paragraphs, shape, ` wrap="none" lIns="${left}" rIns="${right}"`)
          .replace('prst="rect"', `prst="${prst}"`)
          .replace('<a:xfrm>', `<a:xfrm${turn}>`),
      );
      const at = (from: RegExp): string => (Number(from.exec(xml)?.[1]) / EMU).toFixed(1);
      const place = `${at(/<wp:positionH[^>]*><wp:posOffset>(-?\d+)/u)}+${at(/<wp:extent cx="(\d+)"/u)}`;
      const ins = `${at(/ lIns="(\d+)"/u)}/${at(/ rIns="(\d+)"/u)}`;
      return `${place} ${ins}${xml.includes('wrap="none"') ? ' unwrapped' : ''}`;
    };
    // An invisible box is as wide as they need, on both sides or on the one they run out to.
    expect(await written(words())).toBe('52.1+339.9 0.0/0.0');
    expect(await written(words('r'))).toBe('32.1+339.9 0.0/0.0');
    expect(await written(words('ctr', 200) + words('ctr', 10))).toBe('52.1+339.9 0.0/0.0');
    // One that starts at the left has its left side where the slide has it.
    expect(await written(words('l'))).toBe('72.0+300.0 0.0/0.0 unwrapped');
    expect(await written(words('ctr') + words('r'))).toBe('72.0+300.0 0.0/0.0 unwrapped');
    // Of lines set right to left the middle is known, the side is not.
    const rtl = (line: string): string => line.replace('<a:pPr', '<a:pPr rtl="1"');
    expect(await written(rtl(words()))).toBe('52.1+339.9 0.0/0.0');
    expect(await written(rtl(words('r')))).toBe('72.0+300.0 0.0/0.0 unwrapped');
    // The insets give way first, in a box that shows itself too.
    expect(await written(words('ctr', 170), { sides: [20, 20] })).toBe('72.0+300.0 5.6/5.6');
    expect(await written(words('ctr', 170), { sides: [20, 20], shape: filled })).toBe(
      '72.0+300.0 5.6/5.6',
    );
    expect(await written(words('l', 170), { sides: [10, 20] })).toBe('72.0+300.0 10.0/1.1');
    expect(await written(words('r', 170), { sides: [20, 10] })).toBe('72.0+300.0 1.1/10.0');
    // Not further than the outline reaches, from whose inner edge Word counts them.
    const outline = (width: number): string =>
      `<a:ln w="${width * EMU}"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>`;
    expect(await written(words('ctr', 170), { sides: [20, 20], shape: outline(10) })).toBe(
      '72.0+300.0 0.6/0.6',
    );
    expect(await written(words('ctr', 170), { sides: [20, 20], shape: outline(12) })).toBe(
      '72.0+300.0 14.0/14.0 unwrapped',
    );
    expect(await written(words('ctr', 170), { shape: outline(12) })).toBe(
      '72.0+300.0 0.0/0.0 unwrapped',
    );
    // What shows the box, or turns it, keeps its size.
    const kept = '72.0+300.0 0.0/0.0 unwrapped';
    const shadow =
      '<a:effectLst><a:outerShdw blurRad="0" dist="50800"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>';
    expect(await written(words(), { shape: filled })).toBe(kept);
    expect(await written(words(), { shape: outline(1) })).toBe(kept);
    expect(await written(words(), { shape: `<a:noFill/>${shadow}` })).toBe(kept);
    expect(await written(words(), { turn: ' rot="600000"' })).toMatch(/ unwrapped$/u);
    expect(await written(words(), { prst: 'ellipse' })).toBe(kept);
    // A member of a group gives way with its insets, and keeps its size.
    const member = (size: number): string => {
      const alone = box(words('ctr', size), '', ' wrap="none" lIns="254000" rIns="254000"');
      const { flow } = Ream.parse(buildPptx([alone]));
      const { shape } = flow.body.find((block) => block.kind === 'shape')!;
      const { float: _float, ...inner } = shape;
      const { text: _text, ...group } = inner;
      const children = [{ shape: inner, xPt: pt(10), yPt: pt(20) }];
      const body = [{ kind: 'shape' as const, shape: { ...group, children } }];
      const { bytes } = writeDocx({ ...flow, body });
      const xml = strFromU8(unzipSync(bytes)['word/document.xml']!);
      const [place] = /<a:off x="[1-9]\d*" y="\d+"\/><a:ext cx="\d+"/u.exec(xml)!;
      expect(place).toBe(`<a:off x="${10 * EMU}" y="${20 * EMU}"/><a:ext cx="${300 * EMU}"`);
      return / lIns="\d+"/u.exec(xml)![0] + (xml.includes('wrap="none"') ? ' unwrapped' : '');
    };
    expect(member(170)).toBe(' lIns="70584"');
    expect(member(200)).toBe(' lIns="254000" unwrapped');
    // Word draws nothing wider than 22 inches.
    expect(await written(words('ctr', 900))).toBe('-542.7+1529.4 0.0/0.0');
    expect(await written(words('ctr', 960))).toBe(kept);
    // Without words there is nothing to keep in one line.
    const none = '<a:p><a:endParaRPr sz="1800"/></a:p>';
    expect(await written(none, { sides: [200, 200], shape: filled })).toBe(
      '72.0+300.0 200.0/200.0',
    );
  });

  it('keeps the outer spaces of a table’s cell, and adds up the inner ones', async () => {
    const cell = paragraph('one', 10, 6) + paragraph('two', 8, 12);
    expect(spacesOf(await documentOf(table([cell])))).toBe('10/14 0/12');
  });

  it('counts a box’s insets from inside its outline, as Word does', async () => {
    const insets = async (line: string, body = ''): Promise<ReadonlyArray<number>> => {
      const xml = await documentOf(box(paragraph('one'), line, body));
      const pr = /<wps:bodyPr[^>]*>/u.exec(xml)![0];
      return ['l', 't', 'r', 'b'].map((side) => {
        const emu = new RegExp(` ${side}Ins="(\\d+)"`, 'u').exec(pr)?.[1] ?? NaN;
        return Math.round((Number(emu) / EMU) * 1000) / 1000;
      });
    };
    const ruled = (width: string): string =>
      `<a:ln${width}><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>`;
    expect(await insets(ruled(` w="${4 * EMU}"`))).toEqual([5.2, 1.6, 5.2, 0]);
    expect(await insets(ruled(''), ` lIns="${EMU}" tIns="0" rIns="${EMU}" bIns="0"`)).toEqual([
      0.625, 0, 0.625, 0,
    ]);
    // No outline, nothing to count.
    const none = '<a:ln w="50800"><a:noFill/></a:ln>';
    expect(await insets(none)).toEqual([NaN, 3.6, NaN, 0]);
    // Word cuts a box's text at its insets and a slide does not: of those down the
    // box the copy keeps what gives the text its place.
    const tall = ` tIns="${10 * EMU}" bIns="${4 * EMU}"`;
    expect(await insets(none, tall)).toEqual([NaN, 10, NaN, 0]);
    expect(await insets(none, `${tall} anchor="b"`)).toEqual([NaN, 0, NaN, 4]);
    expect(await insets(none, `${tall} anchor="ctr"`)).toEqual([NaN, 6, NaN, 0]);
    expect(await insets(none, `${tall} vert="vert"`)).toEqual([NaN, 10, NaN, 4]);
  });

  it('keeps a table that ends its slide on that slide’s page', async () => {
    const xml = await documentOf(table([paragraph('one')]), box(paragraph('next')));
    // Word hangs it off the paragraph after it: not the one that opens the next page.
    const after = xml.slice(xml.indexOf('</w:tbl>') + '</w:tbl>'.length);
    expect(after).toMatch(
      /^<w:p><w:pPr><w:spacing [^>]*w:line="20" w:lineRule="exact"\/><\/w:pPr><\/w:p><w:p><w:pPr><w:pageBreakBefore\/>/u,
    );
  });

  it('keeps the widths of a table’s columns, whatever their words', async () => {
    const xml = await documentOf(table([paragraph('one'), paragraph('two')]));
    expect(xml).toContain('<w:tblLayout w:type="fixed"/>');
    expect(xml).toContain('<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>');
  });

  it('stands a table at its place by its first cell’s text, as Word does', async () => {
    const xml = await documentOf(table([paragraph('one')], ` marL="${10 * EMU}"`));
    // 36 and 10 points across, 126 down, and the twip Word takes off.
    expect(xml).toContain('w:tblpX="921" w:tblpY="2521"');
  });

  it('hangs a table that something follows on its slide off that', async () => {
    const xml = await documentOf(table([paragraph('one')]) + box(paragraph('two')), box(''));
    expect(xml.slice(xml.indexOf('</w:tbl>'))).toMatch(/^<\/w:tbl><w:p><w:r><w:drawing>/u);
  });

  it('gives a table’s rules the room Word takes for them, out of its rows', async () => {
    const rule = (side: string, width: number): string =>
      `<a:ln${side} w="${width * EMU}"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln${side}>`;
    const cell = (rules: string, attrs = '', tc = ''): string =>
      `<a:tc${tc}><a:txBody><a:bodyPr/>${paragraph('one')}</a:txBody><a:tcPr${attrs}>${rules}</a:tcPr></a:tc>`;
    const written = async (...rows: ReadonlyArray<string>): Promise<ReadonlyArray<string>> => {
      const slide = table([paragraph('one')]).replace(
        /<a:tr .*<\/a:tr>/u,
        rows.map((cells) => `<a:tr h="${30 * EMU}">${cells}</a:tr>`).join(''),
      );
      const xml = await documentOf(slide);
      const all = (from: RegExp): string => [...xml.matchAll(from)].map((m) => m[1]).join(' ');
      return [
        all(/w:tblpY="(\d+)"/gu),
        all(/<w:trHeight w:val="(\d+)"/gu),
        all(/<w:top w:w="(\d+)"/gu),
        all(/<w:bottom w:w="(\d+)"/gu),
      ];
    };
    expect(await written(cell(''), cell(''))).toEqual(['2521', '456 456', '72 72', '72 72']);
    // Rules of 4, 2 and 6 points: half of each off the rows it lies between, off the margins of
    // 3.6 there, and off the table's place.
    expect(await written(cell(rule('T', 4) + rule('B', 2)), cell(rule('B', 6)))).toEqual([
      '2481',
      '456 456',
      '32 52',
      '52 12',
    ]);
    // The widest of a row counts, whichever cell has it and whichever side of the edge.
    const two = await written(cell(rule('B', 1)) + cell(''), cell('') + cell(rule('T', 3)));
    expect(two.slice(0, 2)).toEqual(['2521', '456 456']);
    // One margin gives what the other has too little of; neither is less than none.
    const rules = rule('T', 4) + rule('B', 2);
    expect(await written(cell(rules, ' marT="0"'))).toEqual(['2481', '528', '0', '12']);
    expect(await written(cell(rules, ' marB="0"'))).toEqual(['2481', '528', '12', '0']);
    expect((await written(cell(rules, ' marT="0" marB="0"'))).slice(1)).toEqual(['540', '0', '0']);
    // A rule that is not drawn is none, and a row is no less than nothing high.
    const undrawn = rule('T', 8).replace(/<a:solidFill>.*<\/a:solidFill>/u, '<a:noFill/>');
    expect((await written(cell(undrawn)))[1]).toBe('456');
    expect((await written(cell(rule('T', 80))))[1]).toBe('0');
    // There is no rule inside a cell merged down.
    const merged = await written(
      cell(rule('B', 4), '', ' rowSpan="2"'),
      cell(rule('T', 4), '', ' vMerge="1"'),
    );
    expect(merged[1]).toBe('456 600');
  });

  it('gives the words of a line the place in it a slide gives them', async () => {
    // Arial's 20 points: a slide's line is 24, and has 19.45 of it over the baseline. Word has
    // 18.76 there however much the paragraph spaces its lines out, and so much less if in.
    const para = (percent: number, text = 'one', size = 20, face = 'Arial'): string =>
      `<a:p><a:pPr><a:lnSpc><a:spcPct val="${percent * 1000}"/></a:lnSpc></a:pPr><a:r><a:rPr sz="${size * 100}">` +
      `<a:latin typeface="${face}"/></a:rPr><a:t>${text}</a:t></a:r></a:p>`;
    const spaces = async (paragraphs: string, body = ''): Promise<ReadonlyArray<number>> => {
      const xml = await documentOf(box(paragraphs, '', body));
      const inside = xml.slice(xml.indexOf('<w:txbxContent>'), xml.indexOf('</w:txbxContent>'));
      return [...inside.matchAll(/<w:spacing ([^>]*)>/gu)].flatMap(([, s = '']) =>
        ['before', 'after'].map((k) =>
          Number(new RegExp(`w:${k}="(-?\\d+)"`, 'u').exec(s)?.[1] ?? 0),
        ),
      );
    };
    expect(await spaces(para(100))).toEqual([14, 0]);
    // 150% of 24 has three quarters over the baseline, 27. Under 100% Word scales the line
    // whole, and its words are no higher than the slide's.
    expect(await spaces(para(150))).toEqual([165, 0]);
    expect(await spaces(para(90))).toEqual([0, 0]);
    expect(await spaces(para(70, 'one', 28, 'Calibri'))).toEqual([0, 0]);
    // The lines after it stand as far apart as they did.
    expect(await spaces(para(150) + para(150, 'two'))).toEqual([165, 0, 0, 0]);
    expect(await spaces(para(100) + para(150, 'two'))).toEqual([14, 151, 0, 0]);
    // Word can't set two paragraphs closer than their lines.
    expect(await spaces(para(150) + para(100, 'two'))).toEqual([165, 0, 0, 0]);
    // One that ends at the foot of its box, or is centred in it, would stand higher by it.
    const insets = async (anchor: string): Promise<string | undefined> => {
      const xml = await documentOf(box(para(150, 'one', 5), '', ` anchor="${anchor}"`));
      return /tIns="\d+"[^>]*bIns="\d+"/u.exec(xml)?.[0];
    };
    expect(await insets('b')).toBe('tIns="0" bIns="19557"');
    expect(await insets('ctr')).toBe('tIns="26163" bIns="0"');
  });

  it('gives an invisible box the height its lines need, for Word cuts them at its foot', async () => {
    // 300 by 200 points at 72 and 72. "mm" of 100 points takes a line of 120 for itself.
    // Over the first go the 3.4 points Word has Arial's words higher in it by.
    const words = (text: string, pPr = '', rPr = ''): string =>
      `<a:p>${pPr}<a:r><a:rPr sz="10000"${rPr}><a:latin typeface="Arial"/></a:rPr><a:t>${text}</a:t></a:r></a:p>`;
    const written = async (
      paragraphs: string,
      { body = '', shape = '', turn = '', prst = 'rect', bent = '' } = {},
    ): Promise<string> => {
      const xml = await documentOf(
        box(paragraphs, shape, body)
          .replace('prst="rect"', `prst="${prst}"`)
          .replace('<a:bodyPr/>', `<a:bodyPr>${bent}</a:bodyPr>`)
          .replace('<a:xfrm>', `<a:xfrm${turn}>`),
      );
      const at = (from: RegExp): string => (Number(from.exec(xml)?.[1]) / EMU).toFixed(1);
      return `${at(/<wp:positionV[^>]*><wp:posOffset>(-?\d+)/u)}+${at(/<wp:extent cx="\d+" cy="(\d+)"/u)}`;
    };
    expect(await written(words('mm'))).toBe('72.0+200.0');
    // To the side the lines run out to, or to both.
    expect(await written(words('mm mm'))).toBe('72.0+247.0');
    expect(await written(words('mm mm'), { body: ' anchor="b"' })).toBe('28.4+243.6');
    expect(await written(words('mm mm'), { body: ' anchor="ctr"' })).toBe('48.6+246.9');
    // Past the head of the page as well.
    expect(await written(words('mm mm mm'), { body: ' anchor="b"' })).toBe('-91.6+363.6');
    // Lines that end where the text says, words longer than a line, and two paragraphs.
    const again = '<a:r><a:rPr sz="10000"><a:latin typeface="Arial"/></a:rPr><a:t>m';
    expect(await written(words(`m</a:t></a:r><a:br/>${again}`))).toBe('72.0+247.0');
    expect(
      await written(words('i').replace('i<', `i</a:t></a:r><a:br/>${again.slice(0, -1)}i<`)),
    ).toBe('72.0+247.0');
    expect(await written(words('mmmmm'))).toBe('72.0+247.0');
    expect(await written(words('m') + words('m'))).toBe('72.0+247.0');
    // "m m" stands on one line, but not beside an indent or in capitals.
    expect(await written(words('m m'))).toBe('72.0+200.0');
    const indent = (left: number, first: number, bullet = ''): string =>
      `<a:pPr marL="${left * EMU}" indent="${first * EMU}">${bullet}</a:pPr>`;
    expect(await written(words('m m', indent(90, 0)))).toBe('72.0+247.0');
    expect(await written(words('m m', indent(0, 90)))).toBe('72.0+247.0');
    // A tab may be an inch, four of them more than the box.
    const tabbed = words('i\ti\ti\ti\ti').replaceAll('10000', '4000');
    expect(await written(tabbed.repeat(3))).toBe('72.0+293.0');
    expect(await written(words('iiiiiiiiiiii'))).toBe('72.0+200.0');
    expect(await written(words('iiiiiiiiiiii', '', ' cap="all"'))).toBe('72.0+247.0');
    // A bullet hangs in the indent.
    const bullet = '<a:buChar char="•"/>';
    expect(await written(words('m m', indent(60, -60, bullet)))).toBe('72.0+200.0');
    // A line ends after a hyphen, and after any letter of a script that has no spaces.
    expect(await written(words('m-mm-m'))).toBe('72.0+367.0');
    expect(await written(words('字字字字字字字'))).toBe('72.0+487.0');
    // Lines of an exact height, and the spaces between paragraphs.
    const exact = '<a:pPr><a:lnSpc><a:spcPts val="10000"/></a:lnSpc></a:pPr>';
    expect(await written(words('mm mm', exact))).toBe('72.0+203.6');
    const spaced = (before: number, after: number): string =>
      `<a:pPr><a:spcBef><a:spcPts val="${before * 100}"/></a:spcBef><a:spcAft><a:spcPts val="${after * 100}"/></a:spcAft></a:pPr>`;
    expect(await written(words('m', spaced(9, 6)) + words('m', spaced(8, 7)))).toBe('72.0+261.0');
    expect(await written(words('m') + words('m', spaced(8, 0)))).toBe('72.0+255.0');
    // An outline that is not drawn shows nothing.
    expect(await written(words('mm mm'), { shape: '<a:ln><a:noFill/></a:ln>' })).toBe('72.0+247.0');
    // Higher than Word lets a drawing be, it stays as it is.
    expect(await written(words('m').repeat(14))).toBe('72.0+200.0');
    expect(await written(words('mm mm'), { body: ' wrap="none"' })).toBe('72.0+200.0');
    // A box that shows itself, is turned or bent, or that Word makes as high as its words.
    for (const other of [
      { shape: filled },
      { shape: '<a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>' },
      { turn: ' rot="600000"' },
      { prst: 'ellipse' },
      { body: ' vert="vert"' },
      { bent: '<a:prstTxWarp prst="textWave1"><a:avLst/></a:prstTxWarp>' },
    ]) {
      expect(await written(words('mm mm'), other)).toBe('72.0+200.0');
    }
  });

  it('states a row’s height less its cells’ margins, for Word adds them to it', async () => {
    const cell = (margins = '', tc = ''): string =>
      `<a:tc${tc}><a:txBody><a:bodyPr/>${paragraph('one')}</a:txBody><a:tcPr${margins}/></a:tc>`;
    const margins = (top: number, bottom: number): string =>
      ` marT="${top * EMU}" marB="${bottom * EMU}"`;
    const heights = async (...rows: ReadonlyArray<string>): Promise<string> => {
      const slide = table([paragraph('one')]).replace(
        /<a:tr .*<\/a:tr>/u,
        rows.map((cells) => `<a:tr h="${30 * EMU}">${cells}</a:tr>`).join(''),
      );
      const xml = await documentOf(slide);
      return [...xml.matchAll(/<w:trHeight w:val="(\d+)"/gu)].map((m) => m[1]).join(' ');
    };
    // The margins a cell has where it states none are 3.6 above and below.
    expect(await heights(cell(), cell(margins(0, 0)))).toBe('456 600');
    // The widest of the row's cells on either side, and never less than nothing.
    expect(await heights(cell(margins(5, 0)) + cell(margins(1, 9)))).toBe('320');
    expect(await heights(cell(margins(20, 20)))).toBe('0');
    // Not those of a cell merged into the one above.
    const merged = cell(margins(9, 9), ' vMerge="1"') + cell(margins(1, 1));
    expect(await heights(cell('', ' rowSpan="2"') + cell(), merged)).toBe('456 560');
  });
});
