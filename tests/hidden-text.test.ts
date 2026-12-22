// ECMA-376 §17.3.2.41 `w:vanish` — hidden text is left out of what is printed.
// As Word for Mac prints our probes va, vb, vc and vd in compatibility modes 14
// and 15 (22.12), and LibreOffice 26.8 the same files; and as Word prints vf
// and hsb, of style separators and the breaks of sections.
import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDoc, buildPicf } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import type { DocFormatRun } from './fixtures/build-doc';
import type { BuildDocxOptions } from './fixtures/build-docx';
import type { LayoutProfile } from '@/layout/styled-layout';
import { flowAsTypeset, flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { withoutHiddenText } from '@/core/style-cascade';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDoc } from '@/word/doc/doc-reader';
import { readDocx } from '@/word/docx-reader';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};
const V = '<w:vanish/>';
const PNG = buildTinyPng(2, 2, [255, 0, 0, 255]);

const r = (text: string, rPr = ''): string =>
  `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const hid = (text = 'HID'): string => r(text, V);
/** A paragraph: its runs, its properties, and its mark's. */
const p = (runs: string, pPr = '', mark = ''): string =>
  `<w:p><w:pPr>${pPr}${mark ? `<w:rPr>${mark}</w:rPr>` : ''}</w:pPr>${runs}</w:p>`;
const gone = (text = 'HID', pPr = ''): string => p(hid(text), pPr, V);
const item = (num = 1): string =>
  `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${String(num)}"/></w:numPr>`;
const cell = (content: string, tcPr = ''): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${tcPr}</w:tcPr>${content}</w:tc>`;
const row = (cells: string, trPr = ''): string => `<w:tr><w:trPr>${trPr}</w:trPr>${cells}</w:tr>`;
const table = (...rows: ReadonlyArray<string>): string =>
  '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>' +
  `<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows.join('')}</w:tbl>`;
const footnoteRef = (id: number, rPr = ''): string =>
  `<w:r><w:rPr>${rPr}<w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${String(id)}"/></w:r>`;

const STYLES =
  '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Roboto" w:hAnsi="Roboto"/><w:sz w:val="20"/></w:rPr></w:rPrDefault>' +
  '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="280" w:lineRule="exact"/></w:pPr></w:pPrDefault></w:docDefaults>' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  `<w:style w:type="character" w:styleId="Hid"><w:name w:val="Hid"/><w:rPr>${V}</w:rPr></w:style>` +
  `<w:style w:type="paragraph" w:styleId="HidP"><w:name w:val="HidP"/><w:rPr>${V}</w:rPr></w:style>` +
  '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>';
const level = (rPr = ''): string =>
  '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>' +
  `<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}</w:lvl>`;
const NUMBERING =
  `<w:abstractNum w:abstractNumId="1">${level()}</w:abstractNum>` +
  `<w:abstractNum w:abstractNumId="2">${level(V)}</w:abstractNum>` +
  '<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>';
const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr>';

interface Options extends BuildDocxOptions {
  readonly mode?: 14 | 15;
  readonly layoutProfile?: LayoutProfile;
}

function docx(body: string, { mode = 15, ...options }: Options = {}): Uint8Array {
  return buildDocxFromBody(body + (body.includes('<w:sectPr') ? '' : SECT), {
    stylesXml: STYLES,
    numberingXml: NUMBERING,
    settingsXml: `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${String(mode)}"/></w:compat>`,
    ...options,
  });
}

/**
 * What is printed: each line's text, with where it begins in points from the
 * margin and which line of 14 pt it is from the page's top, a page after `|`.
 */
function printed(body: string, { layoutProfile = 'word', ...options }: Options = {}): string {
  const flow = flowAsTypeset(readDocx(docx(body, options)).doc, layoutProfile);
  const { pages } = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    layoutProfile,
  });
  return pages
    .map((page) =>
      page.commands
        .flatMap((c) => {
          if (c.type === 'image') return ['<pic>'];
          if (c.type !== 'line') return [];
          const text = c.line.tokens.map((t) => (t.kind === 'text' ? t.text : ' ')).join('');
          const shown = text
            .replace(/[\u200b\u2060]/gu, '')
            .replace(/^(\d+\.) */u, '$1 ')
            .trim();
          if (shown === '') return [];
          return [`${shown}@${String(Math.round((c.baselineY - 82) / 14))}`];
        })
        .join(' '),
    )
    .join(' | ');
}

const inLibreOffice = { layoutProfile: 'libreoffice' } as const;

describe('hidden text (§17.3.2.41 w:vanish)', () => {
  it('leaves hidden runs out, with their tabs, breaks and page breaks', () => {
    expect(printed(p(r('aa') + hid() + r('bb')))).toBe('aabb@0');
    const breaks = `<w:r><w:rPr>${V}</w:rPr><w:tab/><w:br/><w:br w:type="page"/></w:r>`;
    expect(printed(p(r('aa') + breaks + r('bb')))).toBe('aabb@0');
    expect(printed(p(r('aa') + r('on', '<w:vanish w:val="0"/>') + r('bb')))).toBe('aaonbb@0');
  });

  it('leaves a paragraph of nothing else out, its spacing and its page break with it', () => {
    const spaced = '<w:pageBreakBefore/><w:spacing w:before="560" w:after="560"/>';
    expect(printed(p(r('one')) + gone('HID', spaced) + p(r('two')))).toBe('one@0 two@1');
    // …and an empty one whose mark is hidden; the last of the document too.
    expect(printed(p(r('one')) + p('', '', V) + p(r('two')) + gone())).toBe('one@0 two@1');
  });

  it('leaves the line of a paragraph whose mark shows', () => {
    expect(printed(p(r('one')) + p(hid()) + p(r('two')))).toBe('one@0 two@2');
  });

  it('runs a paragraph whose mark is hidden on into the next', () => {
    const three = p(r('one'), '', V) + p(r('two'), '', V) + p(r('three')) + p(r('four'));
    expect(printed(three)).toBe('onetwothree@0 four@1');
    // Not into a table, whose first row it stands above.
    expect(printed(p(r('one'), '', V) + table(row(cell(p(r('a'))) + cell(p(r('b'))))))).toBe(
      'one@0 a@1 b@1',
    );
  });

  it('sets the joined paragraph as the last, with the first one’s space before', () => {
    const first = '<w:spacing w:before="280" w:after="1120"/>';
    const last = '<w:spacing w:before="1120" w:after="280"/>';
    const body = p(r('one'), first, V) + p(r('two'), last) + p(r('three'));
    expect(printed(body)).toBe('onetwo@1 three@3');
    // LibreOffice: as the first.
    expect(printed(body, inLibreOffice)).toBe('onetwo@1 three@6');
  });

  it('begins the first line at the first one’s indent up to mode 14 alone', () => {
    const paragraphs =
      p(r('one'), '<w:ind w:left="1440"/>', V) + p(r('two'), '<w:ind w:left="720"/>');
    const startOf = (mode: 14 | 15): number => {
      const flow = flowAsTypeset(readDocx(docx(paragraphs, { mode })).doc, 'word');
      const joined = flow.body[0]!;
      if (joined.kind !== 'paragraph') throw new Error('no paragraph');
      const { indentLeft = 0, indentFirstLine = 0 } = joined.paragraph.properties;
      return indentLeft + indentFirstLine;
    };
    expect([startOf(14), startOf(15)]).toEqual([72, 36]);
  });

  it('does not run on into a paragraph that begins a page', () => {
    for (const mode of [14, 15] as const) {
      expect(printed(p(r('one'), '', V) + p(r('two'), '<w:pageBreakBefore/>'), { mode })).toBe(
        'one@0 | two@0',
      );
    }
  });

  it('counts a hidden list item, and leaves its number out', () => {
    const list = p(r('one'), item()) + gone('HID', item()) + p(r('three'), item());
    expect(printed(list)).toBe('1. one@0 3. three@1');
    // The number of a paragraph joined with the next is the first one's…
    const joined = p(r('one'), item()) + p(r('two'), item(), V) + p(r('three'), item());
    expect(printed(joined)).toBe('1. one@0 2. twothree@1');
    // …which mode 15 prints only where the last is a list's too.
    const into = p(r('one'), item()) + p(r('two'), item(), V) + p(r('three'));
    expect(printed(into)).toBe('1. one@0 twothree@1');
    expect(printed(into, { mode: 14 })).toBe('1. one@0 2. twothree@1');
    // One with no number shows none, whatever the next has.
    const none = p(r('one'), item()) + p(r('two'), '', V) + p(r('three'), item());
    expect(printed(none)).toBe('1. one@0 twothree@1');
  });

  it('takes a number’s own being hidden from its level, not from the mark', () => {
    expect(printed(p(r('one'), item(2)))).toBe('one@0');
    expect(printed(p(r('one'), item(2)), inLibreOffice)).toBe('1. one@0');
    expect(printed(p(r('one'), item(), V) + p(r('two'), item()))).toBe('1. onetwo@0');
  });

  it('hides text by its styles, a run’s and its paragraph’s undoing each other', () => {
    const hidP = '<w:pStyle w:val="HidP"/>';
    expect(printed(p(r('aa') + r('HID', '<w:rStyle w:val="Hid"/>') + r('bb')))).toBe('aabb@0');
    expect(printed(p(r('HID'), hidP) + p(r('two')))).toBe('two@0');
    expect(printed(p(r('back', '<w:rStyle w:val="Hid"/>') + r('HID'), hidP) + p(r('two')))).toBe(
      'backtwo@0',
    );
  });

  it('prints what only a web page hides, and what is only a separator’s', () => {
    expect(printed(p(r('aa') + r('WEB', '<w:webHidden/>') + r('bb')))).toBe('aaWEBbb@0');
    expect(printed(p(r('one'), '', '<w:specVanish/>') + p(r('two')))).toBe('one@0 two@1');
    expect(printed(p(r('one'), '', '<w:specVanish/>') + p(r('two')), inLibreOffice)).toBe(
      'onetwo@0',
    );
  });

  it('leaves hidden text out of headers and text boxes', () => {
    const box = `<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" type="#_x0000_t202" style="position:absolute;margin-left:200pt;margin-top:0;width:150pt;height:60pt"><v:textbox><w:txbxContent>${gone()}${p(r('i') + hid() + r('n'))}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
    const sect = SECT.replace(
      '<w:sectPr>',
      '<w:sectPr><w:headerReference w:type="default" r:id="rId10"/>',
    );
    const text = printed(p(r('one') + box) + sect, {
      headerXml: p(r('hd')) + gone() + p(r('ed') + hid()),
    });
    expect(text).toContain('hd@');
    expect(text).toContain('ed@');
    expect(text).toContain('in@');
    expect(text).not.toContain('HID');
  });
});

describe('a section’s break under a hidden mark (§17.6.17)', () => {
  const sect = (type: string, cols = 1): string =>
    SECT.replace('<w:sectPr>', `<w:sectPr><w:type w:val="${type}"/>`).replace(
      '</w:sectPr>',
      `<w:cols w:num="${String(cols)}" w:space="720"/></w:sectPr>`,
    );
  const after = p(r('two')) + sect('nextPage');

  it('is none in Word: the text runs on, on the first section’s pages', () => {
    for (const mode of [14, 15] as const) {
      expect(printed(p(r('one'), sect('nextPage'), V) + after, { mode })).toBe('onetwo@0');
      expect(printed(p(r('one')) + p(hid(), sect('nextPage'), V) + after, { mode })).toBe(
        'one@0 two@1',
      );
      expect(
        printed(p(r('one'), sect('nextPage'), V) + table(row(cell(p(r('a'))))) + after, { mode }),
      ).toBe('one@0 a@1 two@2');
    }
    const { doc } = readDocx(docx(p(r('one'), sect('nextPage', 2), V) + after));
    const flow = flowAsTypeset(doc, 'word');
    expect(flow.sections.map((s) => [s.endIndex, s.properties.columns?.count])).toEqual([[1, 2]]);
  });

  it('holds where its paragraph is empty, or its mark shows, and under LibreOffice', () => {
    for (const body of [
      p(r('one')) + p('', sect('nextPage'), V) + after,
      p(r('one')) + p(hid(), sect('nextPage')) + after,
    ]) {
      expect(printed(body)).toBe('one@0 | two@0');
    }
    expect(printed(p(r('one'), sect('nextPage'), V) + after, inLibreOffice)).toBe('one@0 | two@0');
  });

  it('keeps the line of hidden text it stands under in mode 15, not in mode 14', () => {
    const body = p(r('one')) + p(hid(), sect('continuous')) + p(r('two')) + sect('continuous');
    expect(printed(body)).toBe('one@0 two@2');
    expect(printed(body, { mode: 14 })).toBe('one@0 two@1');
  });
});

describe('hidden table rows (§17.4.20 w:hidden)', () => {
  const HIDDEN = '<w:hidden/>';
  const around = (middle: string): string =>
    table(
      row(cell(p(r('a1'))) + cell(p(r('b1')))),
      middle,
      row(cell(p(r('a3'))) + cell(p(r('b3')))),
    );
  const hiddenCells = cell(gone()) + cell(gone());

  it('leaves a row out that says so and holds nothing but hidden text', () => {
    expect(printed(around(row(hiddenCells, HIDDEN)))).toBe('a1@0 b1@0 a3@1 b3@1');
    const tall = `<w:trHeight w:val="800"/>${HIDDEN}`;
    expect(printed(around(row(hiddenCells, tall)))).toBe('a1@0 b1@0 a3@1 b3@1');
    expect(printed(p(r('one')) + table(row(hiddenCells, HIDDEN)) + p(r('two')))).toBe(
      'one@0 two@1',
    );
  });

  it('prints one of the two alone: the row empty, or its text', () => {
    expect(printed(around(row(hiddenCells)))).toBe('a1@0 b1@0 a3@2 b3@2');
    expect(printed(around(row(cell(p(hid())) + cell(p(hid())), HIDDEN)))).toBe(
      'a1@0 b1@0 a3@2 b3@2',
    );
    expect(printed(around(row(cell(p(r('a2'))) + cell(gone()), HIDDEN)))).toBe(
      'a1@0 b1@0 a2@1 a3@2 b3@2',
    );
  });

  it('goes by the text alone under LibreOffice, but for a row stated a height', () => {
    expect(printed(around(row(hiddenCells)), inLibreOffice)).toBe('a1@0 b1@0 a3@1 b3@1');
    const tall = '<w:trHeight w:val="840"/>';
    expect(printed(around(row(hiddenCells, tall)), inLibreOffice)).toBe('a1@0 b1@0 a3@4 b3@4');
  });

  it('hands a merge a left-out row began, or ended, to the rows that are left', () => {
    const merge = (val: string): string => `<w:vMerge w:val="${val}"/>`;
    const { doc } = readDocx(
      docx(
        table(
          row(cell(gone(), merge('restart')) + cell(gone()), HIDDEN),
          row(cell(p(r('a2')), merge('continue')) + cell(p(r('b2')))),
          row(cell(p('', '', V), merge('continue')) + cell(p(r('b3')))),
        ),
      ),
    );
    const shown = withoutHiddenText(doc.body).body[0];
    if (shown?.kind !== 'table') throw new Error('no table');
    expect(shown.table.rows.map((t) => t.cells[0]?.properties.merge)).toEqual(['start', 'end']);
  });
});

describe('hidden note references', () => {
  const note = (id: number, content: string): string =>
    `<w:footnote w:id="${String(id)}">${p(`<w:r><w:footnoteRef/></w:r>${content}`)}</w:footnote>`;
  const footnotesXml = note(1, r(' n1')) + note(2, r(' n2'));
  const refs = p(r('one') + footnoteRef(1, V) + r(' two') + footnoteRef(2));

  it('count, and Word prints their notes all the same', () => {
    const text = printed(refs, { footnotesXml });
    expect(text).toMatch(/^one two2@0 .*1 n1@\d+ .*2 n2@/u);
  });

  it('take their notes away under LibreOffice', () => {
    const text = printed(refs, { footnotesXml, ...inLibreOffice });
    expect(text).toContain('one two2@0');
    expect(text).toContain('2 n2@');
    expect(text).not.toContain('n1');
  });

  it('print their note where their whole paragraph is hidden', () => {
    const text = printed(p(hid() + footnoteRef(1, V), '', V) + p(r('two')), { footnotesXml });
    expect(text).toMatch(/^two@0 .*1 n1@/u);
  });
});

describe('hidden drawings', () => {
  const blip =
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip r:embed="rId50"/></pic:blipFill></pic:pic></a:graphicData></a:graphic>';
  const wp = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"';
  const inline = `<w:drawing><wp:inline ${wp}><wp:extent cx="635000" cy="635000"/>${blip}</wp:inline></w:drawing>`;
  const anchor = `<w:drawing><wp:anchor ${wp} behindDoc="0"><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="635000" cy="635000"/><wp:wrapNone/>${blip}</wp:anchor></w:drawing>`;
  const held = (drawing: string, rPr = V): string => `<w:r><w:rPr>${rPr}</w:rPr>${drawing}</w:r>`;
  const images = { rId50: { contentType: 'image/png', extension: 'png', bytes: PNG } };

  it('are not drawn, and a line stays where the mark shows', () => {
    for (const drawing of [inline, anchor]) {
      expect(printed(p(r('aa') + held(drawing) + r('bb')), { images })).toBe('aabb@0');
      expect(printed(p(held(drawing)) + p(r('two')), { images })).toBe('two@1');
      expect(printed(p(held(drawing), '', V) + p(r('two')), { images })).toBe('two@0');
      // …hidden by the run's style, too.
      const styled = held(drawing, '<w:rStyle w:val="Hid"/>');
      expect(printed(p(r('aa') + styled), { images })).toBe('aa@0');
    }
  });

  it('and one that shows, alone under a hidden mark, stands in the next paragraph’s line', () => {
    // As LibreOffice prints it; Word’s own is not measured.
    const { doc } = readDocx(docx(p(held(inline, ''), '', V) + p(r('two')), { images }));
    const { body } = flowAsTypeset(doc, 'word');
    const joined = body[0];
    if (joined?.kind !== 'paragraph') throw new Error('no paragraph');
    expect(joined.paragraph.runs.map((run) => run.text || Boolean(run.inlineImage))).toEqual([
      true,
      'two',
    ]);
  });

  it('are drawn under LibreOffice, but in a paragraph that goes', () => {
    const options = { images, ...inLibreOffice };
    expect(printed(p(r('aa') + held(anchor)), options)).toContain('<pic>');
    expect(printed(p(held(anchor), '', V) + p(r('two')), options)).toBe('two@0');
  });
});

describe('a style separator (§17.3.2.36 w:specVanish)', () => {
  const heading = p(r('Head'), '<w:pStyle w:val="Heading1"/>', `${V}<w:specVanish/>`);
  const body = heading + p(r(' and text')) + p(r('three'));

  it('runs the heading in with the text, and the outline keeps it', () => {
    expect(printed(body)).toBe('Head and text@0 three@1');
    const flow = flowAsTypeset(readDocx(docx(body)).doc, 'word');
    const joined = flow.body[0];
    if (joined?.kind !== 'paragraph') throw new Error('no paragraph');
    expect(joined.paragraph.runInHeading).toEqual({ title: 'Head', level: 1 });
    expect(joined.paragraph.properties.outlineLevel).toBeUndefined();
  });

  it('sets the line as the heading in mode 15, but for the space after it', () => {
    const joined = (mode: 14 | 15): string => {
      const flow = flowAsTypeset(
        readDocx(
          docx(
            p(
              r('Head'),
              '<w:spacing w:after="240"/><w:ind w:left="1440"/><w:jc w:val="center"/>',
              `${V}<w:specVanish/>`,
            ) +
              p(
                r(' and text'),
                `${item()}<w:spacing w:before="480" w:after="120"/><w:ind w:left="720"/><w:jc w:val="right"/>`,
              ),
            { mode },
          ),
        ).doc,
        'word',
      );
      const el = flow.body[0];
      if (el?.kind !== 'paragraph') throw new Error('no paragraph');
      const { alignment, indentLeft, spacingBefore, spacingAfter } = el.paragraph.properties;
      const text = el.paragraph.runs.map((run) => run.text).join('');
      return [text, alignment, indentLeft, spacingBefore ?? 0, spacingAfter].join(' ');
    };
    expect(joined(15)).toBe('Head and text center 72 0 6');
    // Up to mode 14 each line is its own paragraph's: the second line's here.
    expect(joined(14)).toBe('Head and text right 36 0 6');
  });

  it('stays a heading of its own where there are no pages', async () => {
    const doc = Ream.parse(docx(body));
    const markdown = new TextDecoder().decode(await doc.convert('md'));
    expect(markdown).toContain('# Head\n');
    expect(markdown).toContain('and text');
  });
});

describe('hidden text in what else is written', () => {
  const body =
    p(r('aa') + hid() + r('bb')) +
    gone() +
    p(r('one') + r('\u20077', '<w:webHidden/>')) +
    p(r('two'), '', V) +
    p(r('three')) +
    table(row(cell(gone()) + cell(gone()), '<w:hidden/>'), row(cell(p(r('c'))) + cell(p(r('d')))));

  it('is in no Markdown and no HTML, nor is what a web page hides', async () => {
    const doc = Ream.parse(docx(body));
    for (const target of ['md', 'html'] as const) {
      const text = new TextDecoder()
        .decode(await doc.convert(target))
        .replace(/<\/?span[^>]*>/gu, '');
      expect(text).toContain('aabb');
      expect(text).toContain('twothree');
      expect(text).not.toContain('HID');
      expect(text).not.toContain('\u20077');
    }
  });

  it('stays in a .docx, hidden: its runs, marks and rows', async () => {
    const written = await Ream.parse(docx(body)).convert('docx');
    const again = readDocx(written).doc;
    const [first, second] = again.body;
    if (first?.kind !== 'paragraph' || second?.kind !== 'paragraph') throw new Error('no text');
    expect(first.paragraph.runs.map((run) => [run.text, run.properties.hidden])).toEqual([
      ['aa', undefined],
      ['HID', true],
      ['bb', undefined],
    ]);
    expect(second.paragraph.properties.runProperties?.hidden).toBe(true);
    const rows = again.body.flatMap((el) => (el.kind === 'table' ? el.table.rows : []));
    expect(rows.map((t) => t.properties.hidden)).toEqual([true, undefined]);
  });
});

describe('hidden text in a .doc (sprmCFVanish)', () => {
  const print = (
    text: string,
    formatRuns: ReadonlyArray<DocFormatRun>,
    more: NonNullable<Parameters<typeof buildDoc>[1]> = {},
  ): string => {
    const { doc } = readDoc(buildDoc([{ text, compressed: false }], { formatRuns, ...more }));
    const { pages } = layoutStyledDocument(flowAsTypeset(doc, 'word').body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(flowAsTypeset(doc, 'word')),
      layoutProfile: 'word',
    });
    return pages
      .flatMap((page) => page.commands)
      .flatMap((c) => {
        if (c.type === 'image') return ['<pic>'];
        if (c.type !== 'line') return [];
        const shown = { image: '<pic>' } as Partial<Record<string, string>>;
        return [
          c.line.tokens.map((t) => (t.kind === 'text' ? t.text : (shown[t.kind] ?? ' '))).join(''),
        ];
      })
      .join('|');
  };

  it('is left out: runs, marks and whole paragraphs, by a style too', () => {
    expect(
      print('aaHIDbb\rHID\rone\rtwo\r', [
        { length: 2 },
        { length: 3, vanish: true },
        { length: 3 },
        { length: 4, vanish: true },
        { length: 3 },
        { length: 1, vanish: true },
        { length: 4 },
      ]),
    ).toBe('aabb|onetwo');
    // 0x81 — the other way from what the style says.
    const styles = [
      { istd: 0, kind: 'paragraph' as const },
      { istd: 1, kind: 'paragraph' as const, base: 0, chars: { vanish: true } },
    ];
    const paraRuns = [{ length: 8, istd: 1 }, { length: 4 }];
    const runs = [{ length: 3 }, { length: 4, vanish: 0x81 }, { length: 5 }];
    expect(print('HIDback\rtwo\r', runs, { styles, paraRuns })).toBe('backtwo');
  });

  it('is a table row whose own mark is hidden with its text', () => {
    const line = { inTable: true, cellEdgesTwips: [0, 2000, 4000] } as const;
    const rows = 'a1\x07b1\x07\x07HID\x07HID\x07\x07a3\x07b3\x07\x07';
    const paraRuns = [
      { length: 6, inTable: true },
      { length: 1, rowEnd: true, ...line },
      { length: 8, inTable: true },
      { length: 1, rowEnd: true, ...line },
      { length: 6, inTable: true },
      { length: 1, rowEnd: true, ...line },
      { length: 4 },
    ];
    const runs = [{ length: 7 }, { length: 9, vanish: true }, { length: 11 }];
    const text = `${rows}end\r`;
    expect(print(text, runs, { paraRuns })).toBe('a1|b1|a3|b3|end');
    const { doc } = readDoc(
      buildDoc([{ text, compressed: false }], { formatRuns: runs, paraRuns }),
    );
    const table1 = doc.body.find((el) => el.kind === 'table');
    expect(table1?.table.rows.map((t) => t.properties.hidden)).toEqual([
      undefined,
      true,
      undefined,
    ]);
  });

  it('is a picture whose character is hidden', () => {
    const data = buildPicf(PNG, 1440, 720);
    const picture = (vanish: boolean): string =>
      print('aa\x01\r', [{ length: 2 }, { length: 1, picOffset: 0, vanish }, { length: 1 }], {
        data,
      });
    expect(picture(false)).toBe('aa<pic>');
    expect(picture(true)).toBe('aa');
  });

  it('is printed where only a web page hides it', () => {
    const runs = [{ length: 2 }, { length: 1, webHidden: true }, { length: 1 }];
    expect(print('aa7\r', runs)).toBe('aa7');
  });
});
