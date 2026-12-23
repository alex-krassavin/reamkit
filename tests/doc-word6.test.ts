// Word 6.0 / Word 95 `.doc` — the binary format before Word 97, read the way a
// Word 97 file is. 52117.doc and 57843.doc (Apache POI's test files, Word 6.0)
// are what the reader was checked against, beside LibreOffice's reading of
// them; these build files laid out the same way, one feature each.

import { describe, expect, it } from 'vitest';

import { buildDoc6 } from './fixtures/build-doc6';
import type { BodyElement } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';

import { flowAsTypeset } from '@/core/converter/project';
import { readDoc } from '@/word/doc/doc-reader';

const CR = '\r';
const CM = '\x07'; // a table cell mark

// Word 6 sprms: one byte each, the operand after it.
const C_BOLD = 85;
const C_ITALIC = 86;
const C_FTC = 93;
const C_LID = 97;
const C_HPS = 99;
const C_CHS = 73;
const P_JC = 5;
const P_DXA_LEFT = 17;
const P_DXA_LEFT1 = 19;
const P_DYA_BEFORE = 21;
const P_CHG_TABS_PAPX = 15;
const P_IN_TABLE = 24;
const P_TTP = 25;
const T_DEF_TABLE = 190;
const T_DEF_TABLE_SHD = 191;
const S_BKC = 142;
const S_GRPF_IHDT = 153;
const S_XA_PAGE = 164;
const S_YA_PAGE = 165;
const S_DXA_LEFT = 166;
const S_DYA_TOP = 168;

const u16 = (v: number): Array<number> => [v & 0xff, (v >> 8) & 0xff];

function paragraphTexts(doc: FlowDoc): Array<string> {
  return doc.body
    .filter((el) => el.kind === 'paragraph')
    .map((el) => el.paragraph.runs.map((r) => r.text).join(''));
}

function paragraphs(doc: FlowDoc) {
  return doc.body.filter((el) => el.kind === 'paragraph');
}

function cellText(content: ReadonlyArray<BodyElement>): string {
  return content
    .flatMap((el) => (el.kind === 'paragraph' ? el.paragraph.runs.map((r) => r.text) : []))
    .join('');
}

// "Привет" in Windows-1251, "日本" in Shift-JIS.
const PRIVET = [0xcf, 0xf0, 0xe8, 0xe2, 0xe5, 0xf2];
const NIHON = [0x93, 0xfa, 0x96, 0x7b];
const bytes = (s: string): Array<number> => Array.from(s, (c) => c.charCodeAt(0));

describe('doc reader: Word 6.0 / Word 95 files', () => {
  it('reads each run in the code page of its font', () => {
    // 52117.doc: its Cyrillic words in a font of charset 204, between Latin
    // ones in a font of charset 0, whose 0x92 is Windows-1252's quote.
    const text = [...bytes('Say '), ...PRIVET, ...bytes(' it\x92s'), 0x0d];
    const doc = readDoc(
      buildDoc6({
        text,
        fonts: [
          { name: 'Times New Roman', chs: 0 },
          { name: 'Times New Roman Cyr', chs: 204 },
        ],
        runs: [
          { length: 4, grpprl: [C_FTC, ...u16(0)] },
          { length: 6, grpprl: [C_FTC, ...u16(1)] },
          { length: 6, grpprl: [C_FTC, ...u16(0)] },
        ],
      }),
    );
    expect(paragraphTexts(doc.doc)).toEqual(['Say Привет it’s']);
    const runs = paragraphs(doc.doc)[0]!.paragraph.runs;
    // Word 6's one font is the font of every script.
    expect(runs[1]?.properties.fontFamily).toEqual({
      ascii: 'Times New Roman Cyr',
      eastAsia: 'Times New Roman Cyr',
      hAnsi: 'Times New Roman Cyr',
    });
    expect(doc.losses[0]).toMatchObject({ severity: 'degraded', feature: 'text' });
    expect(doc.losses[0]?.detail).toContain('Word 6.0/95');
  });

  it("reads the font table's family, charset and alternate name, which set a font Word lacks under 'word'", () => {
    const doc = readDoc(
      buildDoc6({
        text: [...bytes('one two'), 0x0d],
        fonts: [
          { name: 'Kelvane', chs: 0, ff: 2, alt: 'Georgia' },
          { name: 'Zentrum', chs: 204 },
        ],
        runs: [
          { length: 4, grpprl: [C_FTC, ...u16(0)] },
          { length: 4, grpprl: [C_FTC, ...u16(1)] },
        ],
      }),
    ).doc;
    expect(doc.fontTable).toEqual(
      new Map([
        ['kelvane', { altName: 'Georgia', family: 'swiss', charset: '00' }],
        ['zentrum', { family: 'roman', charset: 'CC' }],
      ]),
    );
    const typeset = paragraphs(flowAsTypeset(doc, 'word'))[0]!.paragraph.runs;
    expect(typeset.map((r) => r.properties.fontFamily?.ascii)).toEqual(['Georgia', 'Cambria']);
  });

  it('takes the code page from the language where the font names none, and from sprmCChs over the font', () => {
    const text = [...PRIVET, 0x20, 0xe1, 0xe5, 0xf4, 0x0d, ...NIHON, 0x0d];
    const doc = readDoc(
      buildDoc6({
        text,
        fonts: [{ name: 'Arial', chs: 1 }], // DEFAULT_CHARSET: the language says
        runs: [
          { length: 6, grpprl: [C_LID, ...u16(0x0419)] }, // Russian
          { length: 1 },
          { length: 4, grpprl: [C_LID, ...u16(0x0408)] }, // Greek: "αετ"
          { length: 5, grpprl: [C_CHS, 1, 128, 0] }, // Shift-JIS, two bytes a character
        ],
      }),
    );
    expect(paragraphTexts(doc.doc)).toEqual(['Привет αετ', '日本']);
  });

  it('reads the formatting of runs, paragraphs and styles from one-byte sprms', () => {
    const doc = readDoc(
      buildDoc6({
        text: `Title${CR}Body text${CR}`,
        fonts: [
          { name: 'Times New Roman', chs: 0 },
          { name: 'Arial', chs: 0 },
        ],
        styleFont: 0,
        styles: [
          { istd: 0, name: 'Normal', sgc: 1, sti: 0, chpx: [C_HPS, ...u16(20)] },
          {
            istd: 1,
            name: 'heading 1',
            sgc: 1,
            sti: 1,
            base: 0,
            papx: [P_DYA_BEFORE, ...u16(240)],
            chpx: [C_BOLD, 1, C_FTC, ...u16(1), C_HPS, ...u16(28)],
          },
        ],
        paras: [
          { length: 6, istd: 1, grpprl: [P_JC, 1] },
          {
            length: 10,
            grpprl: [
              P_DXA_LEFT,
              ...u16(720),
              P_DXA_LEFT1,
              ...u16(-360 & 0xffff),
              // One left stop added at 2880 twips: cDel 0, cAdd 1, its place, its TBD.
              P_CHG_TABS_PAPX,
              5,
              0,
              1,
              ...u16(2880),
              0,
            ],
          },
        ],
        runs: [{ length: 6 }, { length: 4, grpprl: [C_ITALIC, 1] }, { length: 6 }],
      }),
    ).doc;
    const [title, body] = paragraphs(doc);
    expect(title!.paragraph.properties).toMatchObject({ alignment: 'center', spacingBefore: 12 });
    expect(title!.paragraph.runs[0]?.properties).toMatchObject({
      bold: true,
      fontFamily: { ascii: 'Arial' },
      fontSizePt: 14,
    });
    expect(body!.paragraph.properties).toMatchObject({ indentLeft: 36, indentFirstLine: -18 });
    expect(body!.paragraph.properties.tabs).toEqual([{ positionPt: 144, alignment: 'left' }]);
    expect(body!.paragraph.runs.map((r) => [r.text, r.properties.italic ?? false])).toEqual([
      ['Body', true],
      [' text', false],
    ]);
    expect(body!.paragraph.runs[1]?.properties).toMatchObject({
      fontFamily: { ascii: 'Times New Roman' },
      fontSizePt: 10,
    });
  });

  it('reads the sections from their Sepxs, and the Dop’s tab interval', () => {
    const doc = readDoc(
      buildDoc6({
        text: `One\x0cTwo${CR}`, // a section mark ends the first section's last paragraph
        sections: [
          {
            length: 4,
            grpprl: [S_XA_PAGE, ...u16(11906), S_YA_PAGE, ...u16(16838), S_DXA_LEFT, ...u16(1417)],
          },
          { length: 4, grpprl: [S_BKC, 2, S_DYA_TOP, ...u16(1080)] },
        ],
        dop: { dxaTab: 708 },
      }),
    ).doc;
    expect(paragraphTexts(doc)).toEqual(['One', 'Two']);
    expect(Math.round(doc.section!.pageSize!.width)).toBe(595);
    expect(Math.round(doc.section!.pageSize!.height)).toBe(842);
    expect(doc.section!.margins!.left).toBeCloseTo(70.85);
    expect(doc.sections).toHaveLength(2);
    expect(doc.defaultTabStopPt).toBeCloseTo(35.4);
    // Its Dop has no place for the setting: the spaces add up, as in LibreOffice.
    expect(doc.doNotUseHTMLParagraphAutoSpacing).toBe(true);
  });

  it('reads the header stories its sections say they have, the rest as the section before’s', () => {
    // The Plcfhdd holds only the stories the Dop's and the sections'
    // grpfIhdt name: here the first section's odd header and odd footer
    // (bits 0x02 and 0x08), and the second section's first-page header (0x10).
    const main = `A\x0cB${CR}`;
    const stories = `Head${CR}${CR}Foot${CR}${CR}Cover${CR}${CR}`;
    const doc = readDoc(
      buildDoc6({
        text: main + stories,
        ccpText: main.length,
        headerCps: [0, 6, 12, 19],
        sections: [
          { length: 2, grpprl: [S_GRPF_IHDT, 0x0a] },
          { length: 2, grpprl: [S_GRPF_IHDT, 0x10, 143, 1] }, // sprmSFTitlePage
        ],
        dop: { grpfIhdt: 0 },
      }),
    ).doc;
    expect(paragraphTexts(doc)).toEqual(['A', 'B']);
    const [first, second] = doc.sections.map((sec) => sec.properties);
    const text = (id: string | undefined): string =>
      id ? cellText(doc.headersFooters!.get(id)!) : '';
    expect(first!.headers.map((h) => [h.type, text(h.relationshipId)])).toEqual([
      ['default', 'Head'],
    ]);
    expect(first!.footers.map((f) => [f.type, text(f.relationshipId)])).toEqual([
      ['default', 'Foot'],
    ]);
    expect(second!.headers.map((h) => [h.type, text(h.relationshipId)])).toEqual([
      ['default', 'Head'],
      ['first', 'Cover'],
    ]);
  });

  it('reads a table whose TCs are Word 6’s, with their borders and shading', () => {
    // A single red border of ¾ pt over cell A (dxpLineWidth 1, brcType 1,
    // ico 6), and cell B shaded yellow (icoBack 7, ipat clear).
    const brc = 1 | (1 << 3) | (6 << 6);
    const def = [2, ...u16(0), ...u16(1440), ...u16(2880)];
    const tcs = [...u16(0), ...u16(brc), 0, 0, 0, 0, 0, 0, ...u16(0), 0, 0, 0, 0, 0, 0, 0, 0];
    const doc = readDoc(
      buildDoc6({
        text: `A${CM}B${CM}After${CR}`,
        paras: [
          { length: 2, grpprl: [P_IN_TABLE, 1] },
          {
            length: 2,
            grpprl: [
              P_IN_TABLE,
              1,
              P_TTP,
              1,
              T_DEF_TABLE,
              ...u16(def.length + tcs.length + 1),
              ...def,
              ...tcs,
              T_DEF_TABLE_SHD,
              4,
              ...u16(0),
              ...u16(7 << 5),
            ],
          },
          { length: 6 },
        ],
      }),
    ).doc;
    expect(doc.body.map((el) => el.kind)).toEqual(['table', 'paragraph']);
    const t = doc.body.find((el) => el.kind === 'table')!.table;
    expect(t.grid).toEqual([72, 72]);
    expect(t.rows[0]!.cells.map((c) => cellText(c.content))).toEqual(['A', 'B']);
    expect(t.rows[0]!.cells[0]!.properties.borders?.top).toEqual({
      style: 'single',
      width: 0.75,
      colorHex: 'FF0000',
    });
    expect(t.rows[0]!.cells[0]!.properties.shading).toBeUndefined();
    expect(t.rows[0]!.cells[1]!.properties.shading).toEqual({ colorHex: 'FFFF00' });
  });

  it('reads a fast-saved file’s text through its pieces', () => {
    const doc = readDoc(
      buildDoc6({
        text: `First${CR}Second${CR}`,
        pieces: [6, 7], // written to the file in reverse order
        runs: [{ length: 6 }, { length: 7, grpprl: [C_BOLD, 1] }],
      }),
    ).doc;
    expect(paragraphTexts(doc)).toEqual(['First', 'Second']);
    expect(paragraphs(doc)[1]!.paragraph.runs[0]?.properties.bold).toBe(true);
  });

  it('finds the FKP pages from the FIB when the bin tables name none', () => {
    // A Word 6 bin table may name fewer pages than cpnBte counts: the pages
    // are then the FIB's pnFirst and those after it.
    const doc = readDoc(
      buildDoc6({
        text: `Bold${CR}`,
        runs: [{ length: 5, grpprl: [C_BOLD, 1] }],
        paras: [{ length: 5, grpprl: [P_JC, 2] }],
        emptyBinTables: true,
      }),
    ).doc;
    const [p] = paragraphs(doc);
    expect(p!.paragraph.properties.alignment).toBe('right');
    expect(p!.paragraph.runs[0]?.properties.bold).toBe(true);
  });
});
