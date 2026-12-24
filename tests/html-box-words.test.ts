import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPptx } from './fixtures/build-pptx';
import { buildXlsx } from './fixtures/build-xlsx';
import { Ream } from '@/core/converter/ream';

const htmlOf = async (bytes: Uint8Array): Promise<string> =>
  new TextDecoder().decode(await Ream.parse(bytes).convert('html'));

/** The looks of a box, of what holds its drawing and of what holds its words. */
async function boxOf(bytes: Uint8Array): Promise<{ box: string; drawing: string; words: string }> {
  const html = await htmlOf(bytes);
  const figure = html.slice(0, html.indexOf('>words<')).split('<figure').at(-1)!;
  const [box, drawing, words] = [...figure.matchAll(/<div style="([^"]*)"/gu)].map((m) => m[1]!);
  return { box: box!, drawing: drawing!, words: words! };
}

const EMU = 12700;
const place = `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${200 * EMU}" cy="${50 * EMU}"/></a:xfrm>`;
const rect = `${place}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`;
const words = '<a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>words</a:t></a:r></a:p>';

const slide = (bodyPr = ''): Uint8Array =>
  buildPptx([
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
      `<p:spPr>${rect}</p:spPr><p:txBody><a:bodyPr lIns="12700" tIns="25400" rIns="38100" bIns="50800"${bodyPr}/>${words}</p:txBody></p:sp>`,
  ]);

const sheet = (bodyPr = ''): Uint8Array =>
  buildXlsx({
    sheets: [{ name: 'Sheet1', rows: [['a']] }],
    sheetShape: {
      rawShapeXml:
        '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="Box"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>' +
        `<xdr:spPr>${rect}</xdr:spPr><xdr:txBody><a:bodyPr${bodyPr}/>${words}</xdr:txBody></xdr:sp>`,
    },
  });

interface WordBox {
  readonly attrs?: string;
  readonly fit?: string;
  readonly shape?: string;
  readonly content?: string;
}

const wordBox = ({
  attrs = '',
  fit = '<a:noAutofit/>',
  shape = rect,
  content,
}: WordBox = {}): Uint8Array =>
  buildDocxFromBody(
    '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
      `<wp:extent cx="${200 * EMU}" cy="${50 * EMU}"/><wp:docPr id="1" name="b"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
      '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      `<wps:cNvSpPr txBox="1"/><wps:spPr>${shape}</wps:spPr><wps:txbx><w:txbxContent>${content ?? line('words')}</w:txbxContent></wps:txbx>` +
      `<wps:bodyPr${attrs}>${fit}</wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`,
  );

/** A paragraph of 10 pt letters on lines of 12 pt, this much space after it. */
const line = (text = '', afterPt = 0): string =>
  `<w:p><w:pPr><w:spacing w:after="${afterPt * 20}" w:line="240" w:lineRule="exact"/></w:pPr>` +
  `${text && `<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>${text}</w:t></w:r>`}</w:p>`;

describe('words that do not fit their box in HTML', () => {
  it('make a box on a slide higher, the insets kept (§21.1.2.1.1)', async () => {
    const { box, words: held } = await boxOf(slide());
    expect(box).toBe('position:relative;display:grid;width:200pt;min-height:50pt;max-width:100%');
    expect(held).toMatch(/^position:relative;min-width:0;padding:2pt 3pt 4pt 1pt;/u);
    expect(held).not.toContain('overflow');
  });

  it('run past its drawing where the page has them, by the anchor', async () => {
    const drawingAt = async (anchor: string): Promise<string> =>
      (await boxOf(slide(` anchor="${anchor}"`))).drawing;
    expect(await drawingAt('t')).toBe('position:absolute;left:0;top:0');
    expect(await drawingAt('ctr')).toBe(
      'position:absolute;left:0;top:0;bottom:0;display:flex;align-items:center',
    );
    expect(await drawingAt('b')).toBe('position:absolute;left:0;bottom:0;display:flex');
  });

  it('run past a box on a sheet, which stays in its place, but for one that cuts them', async () => {
    const { box, words: held } = await boxOf(sheet());
    expect(box).toMatch(/^position:relative;width:[\d.]+pt;height:[\d.]+pt;/u);
    expect(held).not.toContain('overflow');
    expect((await boxOf(sheet(' vertOverflow="clip"'))).words).toMatch(/;overflow:hidden$/u);
  });
});

describe('the frame of a Word text box in HTML', () => {
  const STRETCHED = 'preserveAspectRatio="none" style="display:block;width:100%;height:100%"';

  it('is as high as the words where the box follows them (§20.1.10.28)', async () => {
    const { box, drawing, words: held } = await boxOf(wordBox({ fit: '<a:spAutoFit/>' }));
    expect(box).toBe('position:relative;display:grid;width:200pt;max-width:100%');
    expect(drawing).toBe('position:absolute;inset:0');
    expect(held).toContain('padding:3.6pt 7.2pt 3.6pt 7.2pt');
    expect(await htmlOf(wordBox({ fit: '<a:spAutoFit/>' }))).toContain(STRETCHED);
  });

  it('is higher in any other box only where they do not fit without the room below', async () => {
    const roomOf = async (content: string): Promise<string | undefined> =>
      /<div style="flex:1 0 0;max-height:([\d.]+)pt;overflow:hidden">/u.exec(
        await htmlOf(wordBox({ content })),
      )?.[1];
    const { box, drawing, words: held } = await boxOf(wordBox());
    expect(box).toContain(';min-height:50pt;');
    expect(drawing).toBe('position:absolute;inset:0');
    expect(held).toContain('padding:3.6pt 7.2pt 0pt 7.2pt');
    // The inset, then the space after the last words, then the empty lines and theirs.
    expect(await roomOf(line('words'))).toBe('3.6');
    expect(await roomOf(line('words', 10))).toBe('13.6');
    expect(await roomOf(line('words', 10) + line('', 5) + line())).toBe('42.6');
    expect(await roomOf(line('', 5) + line('words'))).toBe('3.6');
  });

  it('has a line as wide however high it is', async () => {
    const dashed = '<a:ln w="25400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>';
    const html = await htmlOf(
      wordBox({ shape: `${rect}${dashed}<a:prstDash val="dash"/></a:ln>` }),
    );
    expect(html).toMatch(
      / stroke="#FF0000" stroke-width="2pt" vector-effect="non-scaling-stroke" stroke-dasharray="[\d.]+pt [\d.]+pt"/u,
    );
  });

  it('is as wide as the lines that run down in it', async () => {
    expect(await boxOf(wordBox({ attrs: ' vert="vert"' }))).toMatchObject({
      box: 'position:relative;display:grid;width:max-content;min-width:200pt;height:50pt',
      drawing: 'position:absolute;inset:0',
    });
  });

  it('is as wide as words that do not wrap, and no wider than the page', async () => {
    const attrs = ' wrap="none"';
    const { box, drawing, words: held } = await boxOf(wordBox({ attrs }));
    expect(box).toBe(
      'position:relative;display:grid;width:max-content;min-height:50pt;max-width:100%',
    );
    expect(drawing).toBe('position:absolute;inset:0');
    expect(held).not.toContain('nowrap');
    expect((await boxOf(wordBox({ attrs, fit: '<a:spAutoFit/>' }))).box).toBe(
      'position:relative;display:grid;width:max-content;max-width:100%',
    );
    expect((await boxOf(wordBox({ attrs: `${attrs} vert="vert"` }))).box).toBe(
      'position:relative;display:grid;width:max-content;min-width:200pt',
    );
  });

  it('has its words on their head where it is flipped, what gives way after them', async () => {
    const shape = rect.replace('<a:xfrm>', '<a:xfrm flipV="1">');
    const { drawing, words: held } = await boxOf(wordBox({ shape }));
    expect(drawing).toBe('position:absolute;inset:0');
    expect(held).toContain('padding:3.6pt 7.2pt 0pt 7.2pt;transform:rotate(180deg)');
  });

  it('stays as it is drawn where it is turned', async () => {
    const shape = rect.replace('<a:xfrm>', '<a:xfrm rot="2700000">');
    const html = await htmlOf(wordBox({ shape, fit: '<a:spAutoFit/>' }));
    expect(html).toContain('position:relative;width:200pt;height:50pt;');
    expect(html).not.toContain('preserveAspectRatio');
  });
});
