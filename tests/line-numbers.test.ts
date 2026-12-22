// §17.6.8 — a section with w:lnNumType numbers its lines in the margin, each
// number in the face of the line's first word. Its digits may appear nowhere
// else in the document, so the subset has to carry them in that face: it asked
// for them only in the document's default font, and a line set in any other
// face drew its number as glyphs the font object lacks — tdf131594.docx, whose
// lines are all SimSun, lost every number.
//
// Word sets them otherwise (measured in Word for Mac): in the run its "line
// number" character style gives over the default paragraph style and the
// document defaults, whatever the line is set in — so under 'word' a Courier
// 24 line carries its number in Normal's face and size.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { FamilyKey } from '@/core/fonts';
import { convertDocxToPdfSync } from '@/core/converter';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const font = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(`tests/fixtures/fonts/${name}.ttf`));

// A face of its own per family, so a number drawn in the wrong subset shows.
const REGISTRIES = new Map<FamilyKey, FontRegistry>([
  ['arimo', FontRegistry.fromBytes({ regular: font('Arimo-Regular') })],
  ['cousine', FontRegistry.fromBytes({ regular: font('Roboto-Regular') })],
]);

/** The text of a one-page PDF of a numbered section whose one line is in `face`. */
async function numberedText(face: string): Promise<string> {
  const docx = buildDocxFromBody(
    `<w:p><w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/></w:rPr>` +
      '<w:t>test</w:t></w:r></w:p>' +
      '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>' +
      '<w:lnNumType w:countBy="1" w:restart="newPage"/></w:sectPr>',
  );
  const pdf = convertDocxToPdfSync(docx, {
    fonts: { regular: font('Arimo-Regular') },
    registriesByFamily: REGISTRIES,
  });
  return new TextDecoder().decode(await Ream.parse(pdf).convert('md'));
}

describe('line numbers', () => {
  it('carry their digits in the face of the line they number', async () => {
    expect(await numberedText('Arial')).toBe('1 test\n');
    expect(await numberedText('Courier New')).toBe('1 test\n');
  });
});

const SECTION =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>' +
  '<w:lnNumType w:countBy="1" w:restart="continuous"/></w:sectPr>';

const styles = (defaults: string, normal: string, own = ''): string =>
  `<w:docDefaults><w:rPrDefault><w:rPr>${defaults}</w:rPr></w:rPrDefault></w:docDefaults>` +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>' +
  `<w:rPr>${normal}</w:rPr></w:style>` +
  '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont">' +
  '<w:name w:val="Default Paragraph Font"/></w:style>' +
  (own
    ? '<w:style w:type="character" w:styleId="LnNum"><w:name w:val="line number"/>' +
      `<w:basedOn w:val="DefaultParagraphFont"/><w:rPr>${own}</w:rPr></w:style>`
    : '');

const fonts = (face: string): string => `<w:rFonts w:ascii="${face}" w:hAnsi="${face}"/>`;

/** The face and size the number of a section's one line is set in, under `profile`. */
function numberSetIn(
  stylesXml: string,
  lineRPr: string,
  profile: 'word' | 'ream',
): { face: string; sizePt: number; rightPt: number } {
  const docx = buildDocxFromBody(
    `<w:p><w:r><w:rPr>${lineRPr}</w:rPr><w:t>test</w:t></w:r></w:p>${SECTION}`,
    { stylesXml },
  );
  const flow = Ream.parse(docx).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes({ regular: font('Arimo-Regular') }),
    registriesByFamily: REGISTRIES,
    ...flowRenderOptions(flow),
    layoutProfile: profile,
  });
  for (const c of laid.pages[0]!.commands) {
    if (c.type !== 'line') continue;
    const t = c.line.tokens[0];
    if (t?.kind === 'text' && t.text === '1') {
      const digits = t;
      return {
        face: digits.font.parsed.postScriptName,
        sizePt: digits.fontSizePt,
        rightPt: c.originX + digits.widthPt,
      };
    }
  }
  throw new Error('no line number');
}

// MS-OI29500 2.1.215: `w:start` is how many numbers are passed over.
describe('which lines are numbered', () => {
  const printed = (attrs: string): Array<string> => {
    const lines = '<w:p><w:r><w:t>text</w:t></w:r></w:p>'.repeat(7);
    const docx = buildDocxFromBody(
      `${lines}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:lnNumType${attrs}/></w:sectPr>`,
    );
    const flow = Ream.parse(docx).flow;
    const laid = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes({ regular: font('Arimo-Regular') }),
      registriesByFamily: REGISTRIES,
      ...flowRenderOptions(flow),
    });
    let line = 0;
    const out: Array<string> = [];
    for (const c of laid.pages[0]!.commands) {
      if (c.type !== 'line') continue;
      const t = c.line.tokens[0];
      if (t?.kind !== 'text') continue;
      if (t.text === 'text') line++;
      else out.push(`${t.text}@${String(line)}`);
    }
    return out;
  };

  it('are those whose number the count divides, from one past the start', () => {
    const at = (attrs: string): string => printed(attrs).join(' ').replace(/@\d+/gu, '');
    expect(at(' w:countBy="1"')).toBe('1 2 3 4 5 6 7');
    expect(at(' w:countBy="1" w:start="3"')).toBe('4 5 6 7 8 9 10');
    // fdo66543.docx in LibreOffice: 3 beside the second line, 6 beside the fifth.
    expect(at(' w:countBy="3" w:start="1"')).toBe('3 6');
    expect(at(' w:countBy="5" w:start="3"')).toBe('5 10');
  });

  it('are none where the count is by 0 or not stated (tdf131594.docx)', () => {
    expect(printed(' w:countBy="0" w:distance="360"')).toEqual([]);
    expect(printed(' w:distance="360"')).toEqual([]);
  });
});

// Word for Mac's PDF of our probe pgb.
describe('line numbers from one section to the next', () => {
  const sect = (lnNumType: string, columns = ''): string =>
    `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>${lnNumType}${columns}</w:sectPr>`;
  const text = (n: number): string => '<w:p><w:r><w:t>text</w:t></w:r></w:p>'.repeat(n);
  /** What stands in the margin of each page: a number, and where it ends. */
  const numbers = (first: string, last: string): Array<Array<readonly [string, number]>> => {
    const docx = buildDocxFromBody(
      `${text(4)}<w:p><w:pPr>${first}</w:pPr><w:r><w:t>text</w:t></w:r></w:p>${text(3)}${last}`,
    );
    const { flow } = Ream.parse(docx);
    const laid = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes({ regular: font('Arimo-Regular') }),
      registriesByFamily: REGISTRIES,
      ...flowRenderOptions(flow),
      layoutProfile: 'word',
    });
    return laid.pages.map((page) =>
      page.commands.flatMap((c) => {
        const t = c.type === 'line' ? c.line.tokens[0] : undefined;
        if (c.type !== 'line' || t?.kind !== 'text' || t.text === 'text') return [];
        return [[t.text, Math.round((c.originX + t.widthPt) * 10) / 10] as const];
      }),
    );
  };
  const by1 = (rest = ''): string => `<w:lnNumType w:countBy="1"${rest}/>`;

  it('go on over a new page where the next one does not count anew, whatever its start', () => {
    const [, second] = numbers(sect(by1()), sect(by1(' w:start="20" w:restart="continuous"')));
    expect(second!.map(([n]) => n)).toEqual(['6', '7', '8']);
    const [, anew] = numbers(sect(by1()), sect(by1(' w:restart="newSection"')));
    expect(anew!.map(([n]) => n)).toEqual(['1', '2', '3']);
  });

  it('stand 9pt from the text of a section of several columns, not 18', () => {
    const [first, second] = numbers(
      sect(by1()),
      sect(by1(' w:restart="continuous"'), '<w:cols w:num="2" w:space="720"/>'),
    );
    expect(first![0]).toEqual(['1', 72 - 18]);
    expect(second![0]).toEqual(['6', 72 - 9]);
    const [, stated] = numbers(
      sect(by1()),
      sect(by1(' w:distance="200"'), '<w:cols w:num="2" w:space="720"/>'),
    );
    expect(stated![0]).toEqual(['1', 72 - 10]);
  });
});

describe("line numbers under 'word'", () => {
  it('are set in the default paragraph style, not in the line they number', () => {
    const sheet = styles(
      `${fonts('Courier New')}<w:sz w:val="22"/>`,
      `${fonts('Arial')}<w:sz w:val="28"/>`,
    );
    const courier24 = `${fonts('Courier New')}<w:sz w:val="48"/>`;
    expect(numberSetIn(sheet, courier24, 'word')).toEqual({
      face: 'Arimo-Regular',
      sizePt: 14,
      rightPt: 72 - 18,
    });
    // …which the other profile still takes the face and size of.
    const ream = numberSetIn(sheet, courier24, 'ream');
    expect([ream.face, ream.sizePt]).toEqual(['Roboto-Regular', 24]);
  });

  it('are set in the "line number" style where the document has one', () => {
    const sheet = styles(
      `${fonts('Arial')}<w:sz w:val="22"/>`,
      `${fonts('Arial')}<w:sz w:val="28"/>`,
      `${fonts('Courier New')}<w:sz w:val="16"/>`,
    );
    const got = numberSetIn(sheet, `${fonts('Arial')}<w:sz w:val="16"/>`, 'word');
    expect([got.face, got.sizePt]).toEqual(['Roboto-Regular', 8]);
  });

  it('fall to the document defaults where the default paragraph style names nothing', () => {
    const sheet = styles(`${fonts('Courier New')}<w:sz w:val="22"/>`, '');
    const got = numberSetIn(sheet, `${fonts('Arial')}<w:sz w:val="48"/>`, 'word');
    expect([got.face, got.sizePt]).toEqual(['Roboto-Regular', 11]);
  });
});
