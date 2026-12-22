import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { buildDoc } from './fixtures/build-doc';
import { buildDocxFromBody } from './fixtures/build-docx';
import { buildPpt } from './fixtures/build-ppt';
import { buildPptx } from './fixtures/build-pptx';
import { buildXls, fontRec, labelSstRec, rec, xfRec } from './fixtures/build-xls';
import { buildXlsx } from './fixtures/build-xlsx';
import type { FlowDoc } from '@/core/ir/flow';
import type { TextLineItem } from '@/layout/page-doc';
import type { LayoutProfile } from '@/layout/styled-layout';
import { reverseByCodePoint } from '@/core/bidi';
import { bidiClass } from '@/core/bidi/char-types';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { lineVisualOrder } from '@/layout/line-paint';

// A paragraph's direction. WordprocessingML states it: a paragraph without
// `w:bidi` (§17.3.1.6), or a .doc paragraph without sprmPFBiDi, runs left to
// right, flush left, whatever letters it starts with; Word and LibreOffice set
// a Hebrew paragraph without it at the left margin (probes bidi1, dirdoc1).
// Ream guessed right to left from the first strong letter in every format. A
// flow that states no direction keeps that guess (UAX #9 P2, P3), and finds
// the right first strong character: RLM is R, and a byte order mark or a word
// joiner is no letter at all.

const here = dirname(fileURLToPath(import.meta.url));
// Arimo has the Hebrew letters.
const registry = FontRegistry.fromBytes({
  regular: new Uint8Array(readFileSync(resolve(here, 'fixtures/fonts/Arimo-Regular.ttf'))),
});
const PROFILES: ReadonlyArray<LayoutProfile> = ['word', 'ream', 'libreoffice'];
const HEBREW = 'אב גד הו';

/** Each line's left and right ends, in page order. */
function lineEnds(flow: FlowDoc, profile: LayoutProfile): Array<{ left: number; right: number }> {
  const laid = layoutStyledDocument(flow.body, {
    registry,
    ...flowRenderOptions(flow),
    layoutProfile: profile,
  });
  return laid.pages
    .flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
    .map((c) => ({
      left: c.originX,
      right: c.originX + c.line.tokens.reduce((w, t) => w + t.widthPt, 0),
    }));
}

const para = (text: string, pPr = ''): string =>
  `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

describe('a .docx paragraph states its direction', () => {
  const flow = Ream.parse(
    buildDocxFromBody(
      para('abc') + para(HEBREW) + para(HEBREW, '<w:bidi/>') + para(`${HEBREW} abc`),
    ),
  ).flow;

  for (const profile of PROFILES) {
    it(`runs left to right, flush left, without w:bidi, under '${profile}'`, () => {
      const [latin, hebrew, bidi, mixed] = lineEnds(flow, profile);
      expect(hebrew!.left).toBeCloseTo(latin!.left, 3);
      expect(mixed!.left).toBeCloseTo(latin!.left, 3);
      // With it, the paragraph stands at the right margin.
      expect(bidi!.left).toBeGreaterThan(latin!.left + 100);
    });
  }
});

describe('a .doc paragraph states its direction', () => {
  // A Latin paragraph for the margin, then Hebrew ones; sprmPFBiDi, sprmPJc80
  // and sprmPJc as Word for Mac writes them (dirdoc1-w.doc): the start of a
  // right-to-left paragraph is the right side of the page, sprmPJc80 2 and no
  // sprmPJc; its end is sprmPJc80 0 and sprmPJc 2.
  const text = `abc\r${HEBREW}\r${HEBREW}\r${HEBREW}\r${HEBREW}\r`;
  const n = HEBREW.length + 1;
  const flowOf = (): FlowDoc =>
    Ream.parse(
      buildDoc([{ text, compressed: false }], {
        paraRuns: [
          { length: 4 },
          { length: n },
          { length: n, jc: 2, bidi: true },
          { length: n, jc: 0, bidi: true, jcLogical: 2 },
          { length: n, jc: 1, bidi: true, jcLogical: 1 },
        ],
      }),
    ).flow;

  for (const profile of PROFILES) {
    it(`runs left to right without sprmPFBiDi, and from its start with it, under '${profile}'`, () => {
      const [latin, plain, start, end, centre] = lineEnds(flowOf(), profile);
      expect(plain!.left).toBeCloseTo(latin!.left, 3);
      expect(start!.left).toBeGreaterThan(latin!.left + 100);
      expect(end!.left).toBeCloseTo(latin!.left, 3);
      expect(centre!.left).toBeGreaterThan(latin!.left + 50);
      expect(centre!.left).toBeLessThan(start!.left - 50);
    });
  }

  it('reads the paragraph right to left', () => {
    const bidi = flowOf().body.flatMap((b) =>
      b.kind === 'paragraph' ? [b.paragraph.properties.bidi === true] : [],
    );
    expect(bidi).toEqual([false, false, true, true, true]);
  });
});

describe('a flow that states no direction', () => {
  // The same document, its paragraphs' direction left unstated: neither the
  // flow nor a paragraph says it (the .docx reader writes `bidi: false` out).
  const unstated = (body: string): FlowDoc => {
    const { directionStated: _stated, ...flow } = Ream.parse(buildDocxFromBody(body)).flow;
    return {
      ...flow,
      body: flow.body.map((b) => {
        if (b.kind !== 'paragraph') return b;
        const { bidi: _bidi, ...properties } = b.paragraph.properties;
        return { ...b, paragraph: { ...b.paragraph, properties } };
      }),
    };
  };

  for (const profile of PROFILES) {
    it(`takes its first strong character's direction under '${profile}'`, () => {
      const [latin, hebrew, mixed, rlm, bom, joiner] = lineEnds(
        unstated(
          para('abc') +
            para(HEBREW) +
            para(`abc ${HEBREW}`) +
            // RLM is a right-to-left mark…
            para('\u200fabc') +
            // …a byte order mark and a word joiner no letters.
            para('\ufeffabc') +
            para(`\u2060${HEBREW}`),
        ),
        profile,
      );
      expect(hebrew!.left).toBeGreaterThan(latin!.left + 100);
      expect(mixed!.left).toBeCloseTo(latin!.left, 3);
      expect(rlm!.left).toBeGreaterThan(latin!.left + 100);
      expect(bom!.left).toBeCloseTo(latin!.left, 3);
      expect(joiner!.left).toBeGreaterThan(latin!.left + 100);
    });
  }
});

describe('the bidi classes of the invisible marks', () => {
  it('has RLM right to left and LRM left to right', () => {
    expect(bidiClass(0x200f)).toBe('R');
    expect(bidiClass(0x200e)).toBe('L');
  });

  it('has the byte order mark, the word joiner and the invisible operators boundary neutral', () => {
    for (const cp of [0xfeff, 0x2060, 0x2061, 0x2062, 0x2063, 0x2064]) {
      expect(bidiClass(cp), cp.toString(16)).toBe('BN');
    }
  });
});

/**
 * Each line that draws a letter: what it draws left to right without spaces,
 * and the side it stands at — 'left' at the leftmost line's start, 'right' at
 * the rightmost line's end.
 */
function drawnLines(
  flow: FlowDoc,
  profile: LayoutProfile,
): Array<{ drawn: string; side: 'left' | 'right' | 'between' }> {
  const laid = layoutStyledDocument(flow.body, {
    registry,
    ...flowRenderOptions(flow),
    layoutProfile: profile,
  });
  const lines = laid.pages
    .flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
    .map((c) => ({
      left: c.originX,
      right: c.originX + c.line.tokens.reduce((w, t) => w + t.widthPt, 0),
      drawn: lineVisualOrder(c.line)
        .map((i) => c.line.tokens[i]!)
        .map((t) =>
          t.kind !== 'text' ? '' : t.bidiLevel % 2 === 1 ? reverseByCodePoint(t.text) : t.text,
        )
        .join('')
        // A slide's empty anchor paragraph holds a zero-width space.
        .replace(/[\s\u{200b}]/gu, ''),
    }))
    .filter((l) => l.drawn !== '');
  const left = Math.min(...lines.map((l) => l.left));
  const right = Math.max(...lines.map((l) => l.right));
  return lines.map((l) => ({
    drawn: l.drawn,
    side:
      Math.abs(l.left - left) < 0.5
        ? 'left'
        : Math.abs(l.right - right) < 0.5
          ? 'right'
          : 'between',
  }));
}

// "Shalom abc" and "abc shalom", and how each reading order draws them.
const SHALOM = 'שלום';
const HEB = `${SHALOM} abc`;
const LAT = `abc ${SHALOM}`;
const SHALOM_DRAWN = reverseByCodePoint(SHALOM);
const HEB_RTL = `abc${SHALOM_DRAWN}`;
const HEB_LTR = `${SHALOM_DRAWN}abc`;
const LAT_LTR = `abc${SHALOM_DRAWN}`;
const LAT_RTL = `${SHALOM_DRAWN}abc`;

describe('a .xlsx cell states its direction (§18.8.1 readingOrder)', () => {
  // Probe rd1 in Excel: readingOrder 1 sets the text left to right and 2 right
  // to left, whatever letter comes first; 0 or none takes the first strong
  // letter's. A General cell keeps its first strong letter's side under any
  // reading order: Hebrew-first text read left to right still stands right.
  const XFS = [
    '',
    '<alignment readingOrder="0"/>',
    '<alignment readingOrder="1"/>',
    '<alignment readingOrder="2"/>',
    '<alignment horizontal="left" readingOrder="2"/>',
    '<alignment horizontal="right" readingOrder="1"/>',
  ];
  const cells: ReadonlyArray<readonly [string, number]> = [
    [HEB, 0],
    [HEB, 1],
    [HEB, 2],
    [HEB, 3],
    [LAT, 0],
    [LAT, 1],
    [LAT, 2],
    [LAT, 3],
    [LAT, 4],
    [HEB, 5],
  ];
  const xlsx = buildXlsx({
    rows: cells.map(([value, styleIndex]) => [{ value, styleIndex }]),
    columns: [{ min: 1, max: 1, widthChars: 40 }],
    stylesXml:
      '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill>' +
      '<fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border/></borders>' +
      `<cellXfs count="${XFS.length}">` +
      XFS.map(
        (a) =>
          `<xf numFmtId="0" fontId="0" fillId="0" borderId="0"${a ? ` applyAlignment="1">${a}</xf>` : '/>'}`,
      ).join('') +
      '</cellXfs>',
  });

  for (const profile of PROFILES) {
    it(`sets each cell in its stated direction, at its first letter's side, under '${profile}'`, () => {
      expect(drawnLines(Ream.parse(xlsx).flow, profile)).toEqual([
        { drawn: HEB_RTL, side: 'right' },
        { drawn: HEB_RTL, side: 'right' },
        { drawn: HEB_LTR, side: 'right' },
        { drawn: HEB_RTL, side: 'right' },
        { drawn: LAT_LTR, side: 'left' },
        { drawn: LAT_LTR, side: 'left' },
        { drawn: LAT_LTR, side: 'left' },
        { drawn: LAT_RTL, side: 'left' },
        { drawn: LAT_RTL, side: 'left' },
        { drawn: HEB_LTR, side: 'right' },
      ]);
    });
  }
});

describe('a .xls cell states its direction (XF iReadOrder)', () => {
  // [MS-XLS] 2.4.353: the top two bits of the XF's indent byte, 0 context,
  // 1 left to right, 2 right to left: the same three readings as .xlsx.
  const colInfo = new Uint8Array(12);
  new DataView(colInfo.buffer).setUint16(4, 40 * 256, true); // column A, 40 characters
  const cells: ReadonlyArray<readonly [string, number]> = [
    [HEB, 0],
    [HEB, 1],
    [HEB, 2],
    [LAT, 0],
    [LAT, 1],
    [LAT, 2],
    [HEB, 3],
  ];
  const xls = buildXls({
    sst: [HEB, LAT],
    styleRecords: [
      fontRec({ name: 'Arial' }),
      xfRec({}),
      xfRec({ readOrder: 1 }),
      xfRec({ readOrder: 2 }),
      xfRec({ readOrder: 1, halign: 3 }),
    ],
    sheets: [
      {
        name: 'Sheet1',
        records: [
          rec(0x007d, colInfo),
          ...cells.map(([text, xf], row) => labelSstRec(row, 0, text === HEB ? 0 : 1, xf)),
        ],
      },
    ],
  });

  for (const profile of PROFILES) {
    it(`sets each cell in its stated direction under '${profile}'`, () => {
      expect(drawnLines(Ream.parse(xls).flow, profile)).toEqual([
        { drawn: HEB_RTL, side: 'right' },
        { drawn: HEB_LTR, side: 'right' },
        { drawn: HEB_RTL, side: 'right' },
        { drawn: LAT_LTR, side: 'left' },
        { drawn: LAT_LTR, side: 'left' },
        { drawn: LAT_RTL, side: 'left' },
        { drawn: HEB_LTR, side: 'right' },
      ]);
    });
  }
});

/** A slide holding one 6-inch text box with these paragraphs and `a:pPr` attributes. */
const deckSlide = (paragraphs: ReadonlyArray<readonly [string, string]>): string =>
  '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
  '<p:spPr><a:xfrm><a:off x="914400" y="457200"/><a:ext cx="5486400" cy="3657600"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
  '<p:txBody><a:bodyPr wrap="square" anchor="t"/><a:lstStyle/>' +
  paragraphs
    .map(
      ([text, attrs]) =>
        `<a:p><a:pPr${attrs}/><a:r><a:rPr lang="he-IL" sz="2000"/><a:t>${text}</a:t></a:r></a:p>`,
    )
    .join('') +
  '</p:txBody></p:sp>';

describe('a .pptx paragraph states its direction (§21.1.2.2.7 rtl)', () => {
  // Probe rd2 in PowerPoint: a paragraph without rtl="1" runs left to right
  // whatever letter it starts with, since PowerPoint never guesses. `algn`
  // names a side of the box, not the start of the line: an rtl paragraph set
  // "l" stands at the left, and one that names no side at the right.
  const pptx = buildPptx([
    deckSlide([
      [HEB, ''],
      [HEB, ' rtl="0"'],
      [HEB, ' rtl="1"'],
      [LAT, ' rtl="1"'],
      [LAT, ' algn="l" rtl="1"'],
      [LAT, ' algn="r" rtl="1"'],
      [LAT, ' algn="r"'],
      [HEB, ' algn="l"'],
    ]),
  ]);
  // A level states it for the paragraphs that do not: here the deck's default
  // text style, under which every text box is written.
  const inherited = buildPptx(
    [
      deckSlide([
        [LAT, ''],
        [HEB, ' rtl="0"'],
      ]),
    ],
    { layoutMaster: {}, defaultTextStyle: '<a:lvl1pPr rtl="1"/>' },
  );

  for (const profile of PROFILES) {
    it(`sets each paragraph in its stated direction under '${profile}'`, () => {
      expect(drawnLines(Ream.parse(pptx).flow, profile)).toEqual([
        { drawn: HEB_LTR, side: 'left' },
        { drawn: HEB_LTR, side: 'left' },
        { drawn: HEB_RTL, side: 'right' },
        { drawn: LAT_RTL, side: 'right' },
        { drawn: LAT_RTL, side: 'left' },
        { drawn: LAT_RTL, side: 'right' },
        { drawn: LAT_LTR, side: 'right' },
        { drawn: HEB_LTR, side: 'left' },
      ]);
      expect(drawnLines(Ream.parse(inherited).flow, profile)).toEqual([
        { drawn: LAT_RTL, side: 'right' },
        { drawn: HEB_LTR, side: 'left' },
      ]);
    });
  }
});

describe("a right-to-left .pptx paragraph's marL", () => {
  // The bidi probes in PowerPoint (rd3): an rtl paragraph counts its marL and
  // indent from the box's right edge, so tdf134862's 36 pt marL on a line set
  // right keeps it 36 pt in from the right, where LibreOffice draws it too. A
  // left-to-right paragraph counts them from the left.
  const box = (paragraphs: string): string =>
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="914400" y="457200"/><a:ext cx="5486400" cy="3657600"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
    `<p:txBody><a:bodyPr wrap="square" anchor="t"/><a:lstStyle/>${paragraphs}</p:txBody></p:sp>`;
  const slidePara = (pPr: string, text: string): string =>
    `<a:p><a:pPr${pPr}/><a:r><a:rPr lang="he-IL" sz="2000"/><a:t>${text}</a:t></a:r></a:p>`;

  for (const profile of PROFILES) {
    it(`sets it as the right indent under '${profile}'`, () => {
      const flow = Ream.parse(
        buildPptx([
          box(
            slidePara(' marL="457200" indent="0" algn="r" rtl="1"', HEB) +
              slidePara(' algn="r" rtl="1"', HEB) +
              slidePara(' marL="457200" indent="0" algn="l"', LAT) +
              slidePara(' algn="l"', LAT),
          ),
        ]),
      ).flow;
      const lines = layoutStyledDocument(flow.body, {
        registry,
        ...flowRenderOptions(flow),
        layoutProfile: profile,
      })
        .pages.flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
        // A slide's empty anchor paragraph holds a zero-width space.
        .filter((c) =>
          c.line.tokens.some(
            (t) => t.kind === 'text' && t.text.replace(/[\s\u{200b}]/gu, '') !== '',
          ),
        )
        .map((c) => ({
          left: c.originX,
          right: c.originX + c.line.tokens.reduce((w, t) => w + t.widthPt, 0),
        }));
      expect(lines).toHaveLength(4);
      // The box's inner right edge is 504 − 7.2 pt; its inner left 72 + 7.2.
      expect(lines[1]!.right).toBeCloseTo(496.8, 1);
      expect(lines[0]!.right).toBeCloseTo(496.8 - 36, 1);
      expect(lines[3]!.left).toBeCloseTo(79.2, 1);
      expect(lines[2]!.left).toBeCloseTo(79.2 + 36, 1);
    });
  }

  // marR stands in from the paragraph's END: PowerPoint keeps a line set
  // right 36 pt in from the right and centres one on what is left of the box
  // (probe i8o); in an rtl paragraph it stands in from the left, and a line
  // set right still reaches the right edge (rd3).
  for (const profile of PROFILES) {
    it(`sets marR at the paragraph's end under '${profile}'`, () => {
      const flow = Ream.parse(
        buildPptx([
          box(
            slidePara(' marR="457200" algn="r"', LAT) +
              slidePara(' marR="457200" algn="ctr"', LAT) +
              slidePara(' marR="457200" algn="l" rtl="1"', HEB) +
              slidePara(' marR="457200" algn="r" rtl="1"', HEB),
          ),
        ]),
      ).flow;
      const lines = layoutStyledDocument(flow.body, {
        registry,
        ...flowRenderOptions(flow),
        layoutProfile: profile,
      })
        .pages.flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
        .filter((c) =>
          c.line.tokens.some(
            (t) => t.kind === 'text' && t.text.replace(/[\s\u{200b}]/gu, '') !== '',
          ),
        )
        .map((c) => ({
          left: c.originX,
          right: c.originX + c.line.tokens.reduce((w, t) => w + t.widthPt, 0),
        }));
      expect(lines).toHaveLength(4);
      expect(lines[0]!.right).toBeCloseTo(496.8 - 36, 1);
      expect((lines[1]!.left + lines[1]!.right) / 2).toBeCloseTo((79.2 + 496.8 - 36) / 2, 1);
      expect(lines[2]!.left).toBeCloseTo(79.2 + 36, 1);
      expect(lines[3]!.right).toBeCloseTo(496.8, 1);
    });
  }
});

describe('a .ppt paragraph states its direction (§2.9.20 textDirection)', () => {
  // The binary deck's paragraph format holds the same direction: 1 right to
  // left, 0 or none left to right; its alignment names a side of the box.
  const n = HEB.length + 1;
  const ppt = buildPpt([
    {
      text: [HEB, HEB, HEB, LAT, LAT, LAT].join('\r'),
      paraRuns: [
        { length: n },
        { length: n, textDirection: 0 },
        { length: n, textDirection: 1 },
        { length: n, textDirection: 1 },
        { length: n, textDirection: 1, align: 0 },
        { length: n - 1, textDirection: 1, align: 2 },
      ],
    },
  ]);
  // A master level states it for the paragraphs that do not.
  const inherited = buildPpt(
    [
      {
        text: [LAT, HEB].join('\r'),
        paraRuns: [{ length: n }, { length: n - 1, textDirection: 0 }],
      },
    ],
    { deckTextStyles: [{ textType: 4, sizesPt: [18], textDirections: [1] }] },
  );

  for (const profile of PROFILES) {
    it(`sets each paragraph in its stated direction under '${profile}'`, () => {
      expect(drawnLines(Ream.parse(ppt).flow, profile)).toEqual([
        { drawn: HEB_LTR, side: 'left' },
        { drawn: HEB_LTR, side: 'left' },
        { drawn: HEB_RTL, side: 'right' },
        { drawn: LAT_RTL, side: 'right' },
        { drawn: LAT_RTL, side: 'left' },
        { drawn: LAT_RTL, side: 'right' },
      ]);
      expect(drawnLines(Ream.parse(inherited).flow, profile)).toEqual([
        { drawn: LAT_RTL, side: 'right' },
        { drawn: HEB_LTR, side: 'left' },
      ]);
    });
  }
});
