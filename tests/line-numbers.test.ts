// §17.6.8 — a section with w:lnNumType numbers its lines in the margin, each in
// the document's own run for them, or, where the reader has none, in the face of
// the line's first word. Its digits may appear nowhere
// else in the document, so the subset has to carry them in that face: it asked
// for them only in the document's default font, and a line set in any other
// face drew its number as glyphs the font object lacks — tdf131594.docx, whose
// lines are all SimSun, lost every number.
//
// Word sets them otherwise (measured in Word for Mac): in the run its "line
// number" character style gives over the default paragraph style and the
// document defaults, whatever the line is set in — so a Courier 24 line carries
// its number in Normal's face and size. LibreOffice leaves the line out too.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDoc6 } from './fixtures/build-doc6';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { FlowDoc } from '@/core/ir/flow';
import type { SectionProperties } from '@/core/document-model';
import type { FamilyKey } from '@/core/fonts';
import { convertDocxToPdfSync } from '@/core/converter';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { OpcPackage } from '@/core/opc';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDoc } from '@/word/doc/doc-reader';
import { writeDocx } from '@/word/docx-writer';

const font = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(`tests/fixtures/fonts/${name}.ttf`));

// A face of its own per family, so a number drawn in the wrong subset shows.
const REGISTRIES = new Map<FamilyKey, FontRegistry>([
  ['arimo', FontRegistry.fromBytes({ regular: font('Arimo-Regular') })],
  ['cousine', FontRegistry.fromBytes({ regular: font('Roboto-Regular') })],
]);

/** The text of a one-page PDF of a numbered section whose one line is in `face`. */
const numberedText = (face: string): Promise<string> =>
  textOfNumbered(
    `<w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/></w:rPr><w:t>test</w:t></w:r>`,
  );

/** …and of one whose one paragraph holds these runs. */
async function textOfNumbered(runs: string): Promise<string> {
  const docx = buildDocxFromBody(
    `<w:p>${runs}</w:p>` +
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
  it('carry their digits whatever face the line they number is in', async () => {
    expect(await numberedText('Arial')).toBe('1 test\n');
    expect(await numberedText('Courier New')).toBe('1 test\n');
  });

  it('carry them where the document has no text of its own', async () => {
    expect(await textOfNumbered('')).toBe('1\n');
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

// Measured in Word for Mac and in LibreOffice (our probe lns, 24 cases).
describe('what counts as a line', () => {
  const T = '<w:r><w:t>text</w:t></w:r>';
  const SUP = '<w:suppressLineNumbers/>';
  const line = (inner = T, pPr = ''): string => `<w:p><w:pPr>${pPr}</w:pPr>${inner}</w:p>`;
  const PICTURE =
    '<w:r><w:pict><v:rect style="width:60pt;height:30pt" fillcolor="red" stroked="f"/></w:pict></w:r>';
  const flowOf = (body: string): FlowDoc =>
    Ream.parse(
      buildDocxFromBody(`${line()}${body}${line()}${SECTION}`, {
        stylesXml:
          '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
          `<w:style w:type="paragraph" w:styleId="S"><w:name w:val="S"/><w:basedOn w:val="Normal"/><w:pPr>${SUP}</w:pPr></w:style>`,
      }),
    ).flow;
  /** The baselines a number stands on, with it, and those of the text. */
  const lines = (flow: FlowDoc): Array<string> => {
    const laid = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes({ regular: font('Arimo-Regular') }),
      registriesByFamily: REGISTRIES,
      ...flowRenderOptions(flow),
      layoutProfile: 'word',
    });
    const said = new Map<number, Array<string>>();
    for (const c of laid.pages[0]!.commands) {
      const t = c.type === 'line' ? c.line.tokens[0] : undefined;
      if (c.type !== 'line' || t?.kind !== 'text' || t.text.trim() === '') continue;
      said.set(c.baselineY, [...(said.get(c.baselineY) ?? []), t.text]);
    }
    return [...said].sort(([a], [b]) => a - b).map(([, words]) => words.sort().join(' '));
  };

  it('is an empty one and one of a drawing alone, with their numbers', () => {
    expect(lines(flowOf(line('')))).toEqual(['1 text', '2', '3 text']);
    expect(lines(flowOf(line(PICTURE)))).toEqual(['1 text', '2', '3 text']);
  });

  it('is none of a paragraph that says so, nor of its style (§17.3.1.35)', () => {
    const none = ['1 text', 'text', '2 text'];
    expect(lines(flowOf(line(T, SUP)))).toEqual(none);
    expect(lines(flowOf(line(T, '<w:pStyle w:val="S"/>')))).toEqual(none);
    const but = '<w:pStyle w:val="S"/><w:suppressLineNumbers w:val="0"/>';
    expect(lines(flowOf(line(T, but)))).toEqual(['1 text', '2 text', '3 text']);
    expect(lines(flowOf(line('', SUP)))).toEqual(['1 text', '2 text']);
  });

  it('is written to a .docx again', () => {
    const flow = flowOf(line(T, SUP));
    const xml = new TextDecoder().decode(
      OpcPackage.open(writeDocx(flow).bytes).getPart('word/document.xml'),
    );
    expect(xml.match(/<w:suppressLineNumbers\/>/gu)).toHaveLength(1);
    expect(lines(Ream.parse(writeDocx(flow).bytes).flow)).toEqual(lines(flow));
  });
});

// [MS-DOC] sprmSNLnnMod, sprmSLnnMin, sprmSDxaLnn, sprmSLnc and sprmPFNoLineNumb.
describe('the line numbers of a .doc', () => {
  const word = (sprm: number, v: number): Array<number> => [sprm & 255, sprm >> 8, v & 255, v >> 8];
  const sectionOf = (...sprms: Array<number>): SectionProperties | undefined =>
    readDoc(
      buildDoc([{ text: 'a\rb\r', compressed: false }], {
        sections: [{ length: 4, sprms: Uint8Array.from(sprms) }],
        paraRuns: [{ length: 2 }, { length: 2, noLineNumbers: true }],
        styles: [
          { istd: 0, kind: 'paragraph', chars: { sizeHalfPts: 28 } },
          { istd: 1, sti: 40, kind: 'character', chars: { bold: true } },
        ],
      }),
    ).doc.section;

  it('are read from its section, in its "line number" style over Normal', () => {
    const lnc = (v: number): Array<number> => [0x13, 0x30, v];
    const by3 = word(0x5015, 3);
    expect(sectionOf(...by3)?.lineNumbering).toEqual({
      countBy: 3,
      start: 1,
      restart: 'newPage',
      runProperties: expect.objectContaining({ fontSizePt: 14, bold: true }) as unknown,
    });
    const stated = sectionOf(...by3, ...word(0x501b, 4), ...word(0x9016, 400), ...lnc(1));
    expect(stated?.lineNumbering).toMatchObject({
      start: 5,
      distancePt: 20,
      restart: 'newSection',
    });
    expect(sectionOf(...by3, ...lnc(2))?.lineNumbering?.restart).toBe('continuous');
    // A distance past the largest page is none.
    expect(sectionOf(...by3, ...word(0x9016, 40000))?.lineNumbering?.distancePt).toBeUndefined();
    // Every none lines is none, and so is what is not stated.
    expect(sectionOf(...word(0x5015, 0), ...lnc(2))?.lineNumbering).toBeUndefined();
    expect(sectionOf()?.lineNumbering).toBeUndefined();
  });

  it('pass over a paragraph that says so', () => {
    const doc = readDoc(
      buildDoc([{ text: 'a\rb\r', compressed: false }], {
        paraRuns: [
          { length: 2, noLineNumbers: false },
          { length: 2, noLineNumbers: true },
        ],
      }),
    ).doc;
    const said = doc.body.map(
      (el) => el.kind === 'paragraph' && el.paragraph.properties.suppressLineNumbers,
    );
    expect(said).toEqual([false, true]);
  });
});

describe('the line numbers of a Word 95 .doc', () => {
  it('are in the size of its Normal', () => {
    const { doc } = readDoc(
      buildDoc6({
        text: 'a\r',
        styles: [{ istd: 0, name: 'Normal', sgc: 1, chpx: [99, 28, 0] }],
        sections: [{ length: 2, grpprl: [154, 2, 0] }],
      }),
    );
    expect(doc.section?.lineNumbering).toMatchObject({
      countBy: 2,
      runProperties: { fontSizePt: 14 },
    });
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

describe('the run line numbers are set in', () => {
  it('is the default paragraph style, not the line they number', () => {
    const sheet = styles(
      `${fonts('Courier New')}<w:sz w:val="22"/>`,
      `${fonts('Arial')}<w:sz w:val="28"/>`,
    );
    const courier24 = `${fonts('Courier New')}<w:sz w:val="48"/>`;
    const expected = { face: 'Arimo-Regular', sizePt: 14, rightPt: 72 - 18 };
    expect(numberSetIn(sheet, courier24, 'word')).toEqual(expected);
    expect(numberSetIn(sheet, courier24, 'ream')).toEqual(expected);
  });

  it('is the "line number" style where the document has one', () => {
    const sheet = styles(
      `${fonts('Arial')}<w:sz w:val="22"/>`,
      `${fonts('Arial')}<w:sz w:val="28"/>`,
      `${fonts('Courier New')}<w:sz w:val="16"/>`,
    );
    const got = numberSetIn(sheet, `${fonts('Arial')}<w:sz w:val="16"/>`, 'word');
    expect([got.face, got.sizePt]).toEqual(['Roboto-Regular', 8]);
  });

  it('falls to the document defaults where the default paragraph style names nothing', () => {
    const sheet = styles(`${fonts('Courier New')}<w:sz w:val="22"/>`, '');
    const got = numberSetIn(sheet, `${fonts('Arial')}<w:sz w:val="48"/>`, 'word');
    expect([got.face, got.sizePt]).toEqual(['Roboto-Regular', 11]);
  });
});
