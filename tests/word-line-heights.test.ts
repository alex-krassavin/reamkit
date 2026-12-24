// ECMA-376 Part 1 §17.3.1.33 — a line of a Word document stands as tall as
// Word sets it: the line of the faces on it, not a flat 1.2× of the size. Every
// expectation below was measured in Word for Mac, averaged over 10–20 lines
// (Word reports positions in steps of 0.05pt or coarser): the figure in each
// comment is Word's, the one tested is the rule's.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildDoc } from './fixtures/build-doc';
import { buildTinyPng } from './fixtures/build-png';
import type { TextLineItem } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { FontRegistry, parseTtf } from '@/core/font';
import { flowRenderOptions } from '@/core/converter/project';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDoc } from '@/word/doc/doc-reader';
import { readDocx } from '@/word/docx-reader';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

/** A face's line at a size, from its ascent, gap and descent in 2048ths. */
const line = (sizePt: number, ascent: number, gap: number, descent: number): number =>
  (sizePt * (ascent + gap + descent)) / 2048;

const CALIBRI_11 = line(11, 1950, 0, 550);

/**
 * An East Asian face's line in Word: 1.3 times its hhea ascent and descent, the
 * gap left out, half the extra above and half below, each half in whole units
 * of the face — as ascent, gap and descent in 2048ths.
 */
const eastAsian = (
  ascent: number,
  descent: number,
  unitsPerEm: number,
): [number, number, number] => {
  const half = Math.round((3 * (ascent + descent)) / 20);
  const k = 2048 / unitsPerEm;
  return [(ascent + half) * k, 0, (descent + half) * k];
};
const MS = eastAsian(220, 36, 256);
const MEIRYO = eastAsian(2171, 901, 2048);
const MALGUN = eastAsian(2229, 495, 2048);
const MEIRYO_11 = line(11, ...MEIRYO);

const rPr = (font: string, sizePt = 11): string =>
  `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}"/><w:sz w:val="${sizePt * 2}"/></w:rPr>`;
const run = (font: string, text: string, sizePt = 11): string =>
  `<w:r>${rPr(font, sizePt)}<w:t xml:space="preserve">${text}</w:t></w:r>`;

/** A paragraph single-spaced (or at `line` 240ths) with nothing after it. */
const para = (content: string, pPr = '', spacing = 240): string =>
  `<w:p><w:pPr>${pPr}<w:spacing w:after="0" w:line="${spacing}" w:lineRule="auto"/></w:pPr>${content}</w:p>`;

const SECTION =
  '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>';

/** A square of 60pt, in line. */
const PICTURE =
  '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="762000" cy="762000"/>' +
  '<wp:docPr id="1" name="P"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="P"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/>' +
  '<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="762000" cy="762000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>';

function lines(docx: Uint8Array): ReadonlyArray<TextLineItem> {
  const flow = Ream.parse(docx).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
  return laid.pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line');
}

/** How far apart the baselines of the second and third lines stand. */
function lineHeight(docx: Uint8Array): number {
  const [, second, third] = lines(docx);
  return third!.baselineY - second!.baselineY;
}

/** Three paragraphs of the same content. */
const three = (content: string, pPr = '', spacing = 240): Uint8Array =>
  buildDocxFromBody(
    [0, 1, 2].map((i) => para(content.replace('#', String(i)), pPr, spacing)).join('') + SECTION,
  );

describe('a line of text (§17.3.1.33)', () => {
  it('stands on the line Word sets its family at, whatever face draws it', () => {
    // Word: 13.44 for 11pt Calibri, 12.90 for Cambria, 13.80 for 12pt Times
    // New Roman — none of them the 1.2× of the size, and the test's only face
    // is Roboto.
    expect(lineHeight(three(run('Calibri', 'line #')))).toBeCloseTo(CALIBRI_11, 3);
    expect(lineHeight(three(run('Cambria', 'line #')))).toBeCloseTo(line(11, 1946, 0, 455), 3);
    expect(lineHeight(three(run('Times New Roman', 'line #', 12)))).toBeCloseTo(
      line(12, 1825, 87, 443),
      3,
    );
  });

  it('stands small sizes on that line too, unrounded', () => {
    // Word, fitted over 39 lines: 6.8987 for 6pt Times New Roman, 11.4979 for
    // 10pt, 11.4979 for 10pt Arial — the line to the hundredth, at every size
    // from 6 to 20pt. Word's positions scatter ±0.4pt about it, so one step
    // reads 11.10 or 11.85 at 10pt and 6.35 or 7.10 at 6pt.
    expect(lineHeight(three(run('Times New Roman', 'line #', 6)))).toBeCloseTo(
      line(6, 1825, 87, 443),
      3,
    );
    expect(lineHeight(three(run('Times New Roman', 'line #', 10)))).toBeCloseTo(
      line(10, 1825, 87, 443),
      3,
    );
    expect(lineHeight(three(run('Arial', 'line #', 10)))).toBeCloseTo(line(10, 1854, 67, 434), 3);
  });

  it('leaves the paragraph mark out of it, however much larger the mark', () => {
    // Word: 6pt Times New Roman lines stand 6.90 apart under a 6pt mark and a
    // 20pt one alike, every position the same; 12pt lines 13.80 under marks of
    // 6 to 20pt, Arial marks too — compatibilityMode 15, 14 and none.
    const under = (mark: string, sizePt: number, markPt: number): Uint8Array =>
      buildDocxFromBody(
        [0, 1, 2]
          .map(
            (i) =>
              `<w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/>${rPr(mark, markPt)}</w:pPr>` +
              `${run('Times New Roman', `line ${String(i)}`, sizePt)}</w:p>`,
          )
          .join('') + SECTION,
      );
    expect(lineHeight(under('Times New Roman', 6, 20))).toBeCloseTo(line(6, 1825, 87, 443), 3);
    expect(lineHeight(under('Arial', 6, 20))).toBeCloseTo(line(6, 1825, 87, 443), 3);
    expect(lineHeight(under('Times New Roman', 12, 20))).toBeCloseTo(line(12, 1825, 87, 443), 3);
  });

  it('stands a family Word’s line is not known for on the line of the face that draws it', () => {
    const roboto = parseTtf(FONTS.regular);
    const own = (11 * (roboto.ascender - roboto.descender + roboto.lineGap)) / roboto.unitsPerEm;
    expect(lineHeight(three(run('Nobody Sans', 'line #')))).toBeCloseTo(own, 3);
  });

  it('looks East Asian text up by the family the run gives for it, not the Latin one', () => {
    // §17.3.2.26: Word sets Han in the run's eastAsia font, and Latin in its
    // ascii one — Han under a Meiryo eastAsia font stands 21.44 apart at 11pt,
    // Latin in the same run 13.42, Calibri's line.
    const mixed = (text: string): string =>
      '<w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Meiryo"/>' +
      `<w:sz w:val="22"/></w:rPr><w:t>${text}</w:t></w:r>`;
    expect(lineHeight(three(mixed('中文#')))).toBeCloseTo(MEIRYO_11, 3);
    expect(lineHeight(three(mixed('line #')))).toBeCloseTo(CALIBRI_11, 3);
  });

  it('looks the text of India up by the hAnsi family, and by the cs one in a complex-script run', () => {
    // §17.3.2.26: Word sets Devanagari in the run's hAnsi font, and in its cs
    // font only where the run is complex script (§17.3.2.7 w:cs, or w:rtl) —
    // measured by the width of ten letters in faces of different widths.
    const roboto = parseTtf(FONTS.regular);
    const own = (11 * (roboto.ascender - roboto.descender + roboto.lineGap)) / roboto.unitsPerEm;
    const hindi = (flag: string): string =>
      '<w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Nobody Devanagari"/>' +
      `<w:sz w:val="22"/><w:szCs w:val="22"/>${flag}</w:rPr><w:t>हिन्दी#</w:t></w:r>`;
    expect(lineHeight(three(hindi('')))).toBeCloseTo(CALIBRI_11, 3);
    expect(lineHeight(three(hindi('<w:cs/>')))).toBeCloseTo(own, 3);
    expect(lineHeight(three(hindi('<w:rtl/>')))).toBeCloseTo(own, 3);
    expect(own).not.toBeCloseTo(CALIBRI_11, 1);
  });

  it('looks Arabic up by the ascii family, and by the cs one in a complex-script run', () => {
    // §17.3.2.26: in a run neither w:rtl nor w:cs, Word sets Arabic and Hebrew
    // in the run's ascii font — ten letters took Courier New's width beside a
    // cs font of Arial or Georgia named outright.
    const roboto = parseTtf(FONTS.regular);
    const own = (11 * (roboto.ascender - roboto.descender + roboto.lineGap)) / roboto.unitsPerEm;
    const arabic = (flag: string): string =>
      '<w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Nobody Sans" w:cs="Nobody Naskh"/>' +
      `<w:sz w:val="22"/><w:szCs w:val="22"/>${flag}</w:rPr><w:t>بسم#</w:t></w:r>`;
    expect(lineHeight(three(arabic('')))).toBeCloseTo(CALIBRI_11, 3);
    expect(lineHeight(three(arabic('<w:rtl/>')))).toBeCloseTo(own, 3);
    expect(lineHeight(three(arabic('<w:cs/>')))).toBeCloseTo(own, 3);
  });

  it('takes the tallest ascent and the deepest descent of the faces on it, each apart', () => {
    // Word: 14.36 for Verdana beside Courier New — Verdana's ascent over
    // Courier's descent, where either face alone stands 13.4.
    expect(lineHeight(three(run('Verdana', 'line #') + run('Courier New', ' cour')))).toBeCloseTo(
      line(11, 2059, 0, 615),
      3,
    );
  });

  it('sets a face’s gap above its text, where a taller ascent swallows it', () => {
    // Word: 14.11 for Candara beside Verdana — not 16.5, as it would stand
    // were Candara's 452-unit gap added on top of Verdana's ascent.
    expect(lineHeight(three(run('Candara', 'line #') + run('Verdana', ' verd')))).toBeCloseTo(
      line(11, 2059, 0, 564),
      3,
    );
  });

  it('grows by lines of itself at a spacing of more lines', () => {
    expect(lineHeight(three(run('Calibri', 'line #'), '', 276))).toBeCloseTo(1.15 * CALIBRI_11, 3);
    expect(lineHeight(three(run('Calibri', 'line #'), '', 480))).toBeCloseTo(2 * CALIBRI_11, 3);
  });
});

describe('a line in an East Asian face (§17.3.1.33)', () => {
  /** A run of `text` in `font`, every slot of it, at `sizePt`. */
  const ea = (font: string, text: string, sizePt = 11): string =>
    `<w:r><w:rPr><w:rFonts w:hint="eastAsia" w:ascii="${font}" w:hAnsi="${font}" ` +
    `w:eastAsia="${font}" w:cs="${font}"/><w:sz w:val="${sizePt * 2}"/></w:rPr>` +
    `<w:t xml:space="preserve">${text}</w:t></w:r>`;

  it('stands it 1.3 times its own ascent and descent apart, its gap left out', () => {
    // Word, fitted over 17–50 lines: MS Gothic, whose lines are all 1.0 em,
    // 14.26 at 11pt and 51.875 at 40pt (1.296875 em — 1.3 in its 256 units);
    // Meiryo, 1.5 em, 21.44; Yu Gothic 15.76, not its 17.6 with the gap.
    expect(lineHeight(three(ea('MS Gothic', '中文#')))).toBeCloseTo(line(11, ...MS), 3);
    expect(lineHeight(three(ea('MS Gothic', '中文#', 40)))).toBeCloseTo(51.875, 3);
    expect(lineHeight(three(ea('Meiryo', '中文#')))).toBeCloseTo(MEIRYO_11, 3);
    expect(lineHeight(three(ea('Yu Gothic', '中文#')))).toBeCloseTo(
      line(11, ...eastAsian(1802, 455, 2048)),
      3,
    );
    // Latin text in it alike: Word 14.26 for "Expected text" in MS Gothic.
    expect(lineHeight(three(ea('MS Gothic', 'line #')))).toBeCloseTo(line(11, ...MS), 3);
  });

  it('knows the face by the names its file gives as well as by the English one', () => {
    // Word: メイリオ 21.44, ＭＳ 明朝 14.27, 游ゴシック Light 15.77, 맑은 고딕 19.02.
    expect(lineHeight(three(ea('メイリオ', '中文#')))).toBeCloseTo(MEIRYO_11, 3);
    expect(lineHeight(three(ea('ＭＳ 明朝', 'line #')))).toBeCloseTo(line(11, ...MS), 3);
    expect(lineHeight(three(ea('游ゴシック Light', '中文#')))).toBeCloseTo(
      line(11, ...eastAsian(1802, 455, 2048)),
      3,
    );
    expect(lineHeight(three(ea('맑은 고딕', '中文#')))).toBeCloseTo(line(11, ...MALGUN), 3);
  });

  it('sets half the extra above the text and half below', () => {
    // Word: 20pt Calibri beside 11pt Meiryo stands 26.36 — Calibri's ascent
    // over Meiryo's descent and the half of its extra below it.
    const mixed = run('Calibri', 'line #', 20) + ea('Meiryo', '中文');
    expect(lineHeight(three(mixed))).toBeCloseTo((20 * 1950) / 2048 + (11 * MEIRYO[2]) / 2048, 3);
  });

  it('sets text the run’s face has no glyphs for on the line of the face Word falls back to', () => {
    // Word: Han and Kana in a Calibri run, or in a family it does not have,
    // 14.26 at 11pt whatever the w:lang; Hangul 19.02, Malgun Gothic's line.
    expect(lineHeight(three(ea('Calibri', '中文#')))).toBeCloseTo(line(11, ...MS), 3);
    expect(lineHeight(three(ea('Calibri', 'あいう#')))).toBeCloseTo(line(11, ...MS), 3);
    expect(lineHeight(three(ea('Nobody Mincho', '中文字')))).toBeCloseTo(line(11, ...MS), 3);
    expect(lineHeight(three(ea('Calibri', '예상#')))).toBeCloseTo(line(11, ...MALGUN), 3);
  });

  it('reads the rule off a family’s own face where its line is not known', () => {
    // The document's own copy of an East Asian face Word has no line for here
    // stands by the same rule: Noto Sans JP, 1.448 em by its lines, 1.882.
    const jp = new Uint8Array(readFileSync('tests/fixtures/fonts/NotoSansJP-subset.ttf'));
    const flow = Ream.parse(three(ea('Nobody Mincho', '中文字'))).flow;
    const laid = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(flow),
      embeddedFonts: new Map([['nobody mincho', FontRegistry.fromBytes({ regular: jp })]]),
    });
    const [, second, third] = laid.pages[0]!.commands.filter(
      (c): c is TextLineItem => c.type === 'line',
    );
    expect(third!.baselineY - second!.baselineY).toBeCloseTo(
      line(11, ...eastAsian(1160, 288, 1000)),
      3,
    );
  });

  it('stands a blank paragraph on its mark’s East Asian line', () => {
    // Word: 14.26 between blank paragraphs whose marks are MS Gothic.
    const mark = `<w:rPr><w:rFonts w:ascii="MS Gothic" w:hAnsi="MS Gothic"/><w:sz w:val="22"/></w:rPr>`;
    const docx = buildDocxFromBody(
      para(run('Calibri', 'before')) +
        para('', mark) +
        para('', mark) +
        para(run('Calibri', 'after')) +
        SECTION,
    );
    const [before, after] = lines(docx).filter((l) =>
      l.line.tokens.some((t) => t.kind === 'text' && !t.isSpace),
    );
    expect(after!.baselineY - before!.baselineY).toBeCloseTo(CALIBRI_11 + 2 * line(11, ...MS), 3);
  });

  it('takes as many lines of a document grid as that line needs', () => {
    // §17.6.5 — Word on an 18pt grid: 10.5pt MS Mincho 18 apart, Meiryo 36
    // (its line is 20.47); on a 13pt grid MS Mincho 26 (13.61), Calibri 13.
    const grid = (pitch: number, content: string): Uint8Array =>
      buildDocxFromBody(
        [0, 1, 2].map((i) => para(content.replace('#', String(i)))).join('') +
          SECTION.replace(
            '</w:sectPr>',
            `<w:docGrid w:type="lines" w:linePitch="${String(pitch)}"/></w:sectPr>`,
          ),
      );
    expect(lineHeight(grid(360, ea('MS Mincho', '中文#', 10.5)))).toBeCloseTo(18, 3);
    expect(lineHeight(grid(360, ea('Meiryo', '中文#', 10.5)))).toBeCloseTo(36, 3);
    expect(lineHeight(grid(260, ea('MS Mincho', '中文#', 10.5)))).toBeCloseTo(26, 3);
    expect(lineHeight(grid(260, run('Calibri', 'line #', 10.5)))).toBeCloseTo(13, 3);
  });
});

describe('a list marker on the line', () => {
  const bullet = (font: string, text: string, sizePt?: number): string =>
    '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>' +
    `<w:numFmt w:val="bullet"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/>` +
    '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>' +
    `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}"/>` +
    `${sizePt ? `<w:sz w:val="${sizePt * 2}"/>` : ''}</w:rPr></w:lvl></w:abstractNum>` +
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
  const list = (numbering: string): Uint8Array =>
    buildDocxFromBody(
      [0, 1, 2]
        .map((i) =>
          para(
            run('Calibri', `item ${String(i)}`),
            '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>',
          ),
        )
        .join('') + SECTION,
      { numberingXml: numbering },
    );

  it('raises it by the marker’s ascent, and adds nothing below', () => {
    // Word: 14.02 under a Symbol bullet over 11pt Calibri — Symbol's ascent
    // over Calibri's descent; 19.59 under a 20pt Courier New "o", whose own
    // descent (6pt) would make it 22.7.
    expect(lineHeight(list(bullet('Symbol', '')))).toBeCloseTo(line(11, 2059, 0, 550), 3);
    expect(lineHeight(list(bullet('Courier New', 'o', 20)))).toBeCloseTo(
      (20 * 1705 + 11 * 550) / 2048,
      3,
    );
  });

  it('leaves a line alone that its marker does not reach above', () => {
    // Word: 13.44 under an 11pt Courier New "o", Calibri's line to the point.
    expect(lineHeight(list(bullet('Courier New', 'o')))).toBeCloseTo(CALIBRI_11, 3);
  });

  it('raises it by an East Asian marker’s line, in the face its eastAsia slot names', () => {
    // Word, ideographic numbers over 10pt Times New Roman: 15.005 in eastAsia
    // Meiryo, 12.222 in eastAsia Times New Roman — MS Mincho's line stands in
    // for a face without Han — and 11.486 under decimal ones. A 中 here, which
    // the fixture face draws (a marker it cannot draw turns into a bullet).
    const jp = new Uint8Array(readFileSync('tests/fixtures/fonts/NotoSansJP-subset.ttf'));
    const han = (eastAsia: string): number => {
      const numbering =
        '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>' +
        '<w:numFmt w:val="bullet"/><w:lvlText w:val="中"/><w:lvlJc w:val="left"/>' +
        '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>' +
        `<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="${eastAsia}"/></w:rPr>` +
        '</w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
      const flow = Ream.parse(list(numbering)).flow;
      const laid = layoutStyledDocument(flow.body, {
        registry: FontRegistry.fromBytes({ regular: jp }),
        ...flowRenderOptions(flow),
      });
      const [, second, third] = laid.pages[0]!.commands.filter(
        (c): c is TextLineItem => c.type === 'line',
      );
      return third!.baselineY - second!.baselineY;
    };
    expect(han('Meiryo')).toBeCloseTo((11 * (MEIRYO[0] + 550)) / 2048, 3);
    expect(han('Calibri')).toBeCloseTo((11 * (MS[0] + 550)) / 2048, 3);
  });
});

describe('a picture on a line of text', () => {
  const PNG = buildTinyPng(4, 4, [0, 120, 200, 255]);
  const picture = (sizePt: number): string => {
    const emu = Math.round(sizePt * 12700);
    return (
      `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${emu}" cy="${emu}"/>` +
      '<wp:docPr id="1" name="P"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="P"/><pic:cNvPicPr/></pic:nvPicPr>' +
      '<pic:blipFill><a:blip r:embed="rId20"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
      `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu}" cy="${emu}"/></a:xfrm>` +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
    );
  };
  const withPicture = (spacing: number): Uint8Array =>
    buildDocxFromBody(
      [0, 1, 2]
        .map((i) =>
          para(
            run('Calibri', `line ${String(i)} x `) + picture(30) + run('Calibri', ' y'),
            '',
            spacing,
          ),
        )
        .join('') + SECTION,
      { images: { rId20: { contentType: 'image/png', bytes: PNG, extension: 'png' } } },
    );
  const descent = (11 * 550) / 2048;

  it('stands it on the baseline, with the text’s descent under it', () => {
    // Word: 32.99 for a 30pt picture among 11pt Calibri.
    expect(lineHeight(withPicture(240))).toBeCloseTo(30 + descent, 3);
  });

  it('grows by lines of the text at a spacing of more lines, not of the picture', () => {
    // Word: 35.00 at 1.15 and 46.38 at double — 2.01 and 13.4 more.
    expect(lineHeight(withPicture(276))).toBeCloseTo(30 + descent + 0.15 * CALIBRI_11, 3);
    expect(lineHeight(withPicture(480))).toBeCloseTo(30 + descent + CALIBRI_11, 3);
  });
});

describe('a blank paragraph', () => {
  it('stands as tall as its mark, formatted by the document’s defaults and styles', () => {
    // A 12pt Calibri default and a 20pt style: the two blank paragraphs
    // between the lines stand at their own marks' lines.
    const docx = buildDocxFromBody(
      para(run('Calibri', 'before', 12)) +
        para('') +
        para('', '<w:pStyle w:val="Big"/>') +
        para(run('Calibri', 'after', 12)) +
        SECTION,
      {
        stylesXml:
          '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>' +
          '<w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults>' +
          '<w:style w:type="paragraph" w:styleId="Big"><w:name w:val="Big"/>' +
          '<w:rPr><w:sz w:val="40"/></w:rPr></w:style>',
      },
    );
    const text = lines(docx).filter((l) =>
      l.line.tokens.some((t) => t.kind === 'text' && !t.isSpace),
    );
    const [before, after] = text;
    // Baseline to baseline: the first line, then the two blank ones.
    const calibri = (size: number): number => line(size, 1950, 0, 550);
    expect(after!.baselineY - before!.baselineY).toBeCloseTo(2 * calibri(12) + calibri(20), 3);
  });
});

describe('a line of exact height', () => {
  /** The first baseline under the top margin of a page of lines `rule` `line` twips apart. */
  const firstBaseline = (content: string, twips: number, rule = 'exact'): number => {
    const p = `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="${String(twips)}" w:lineRule="${rule}"/></w:pPr>${content}</w:p>`;
    const [first] = lines(buildDocxFromBody(p + p + SECTION));
    return first!.baselineY - 72;
  };

  it('stands its baseline four fifths of the way down, whatever the faces on it', () => {
    // Word: 24.00 under the top of a 30pt line in Arial, Courier New, Calibri,
    // Cambria, Georgia, Verdana and MS Gothic, at 6, 11 and 22pt alike; 48.00
    // in a 60pt line; 9.60 in a 12pt line holding 22pt text.
    expect(firstBaseline(run('Arial', 'line'), 600)).toBeCloseTo(24, 3);
    expect(firstBaseline(run('Courier New', 'line'), 600)).toBeCloseTo(24, 3);
    expect(firstBaseline(run('Calibri', 'line', 22), 600)).toBeCloseTo(24, 3);
    expect(firstBaseline(run('Arial', 'line', 6), 600)).toBeCloseTo(24, 3);
    expect(firstBaseline(run('Courier New', 'line'), 1200)).toBeCloseTo(48, 3);
    expect(firstBaseline(run('Arial', 'line', 22), 240)).toBeCloseTo(9.6, 3);
  });

  it('leaves a line of least height hung from the bottom by its descent', () => {
    // Word: 27.57 under the top of a 30pt atLeast line of 11pt Arial.
    expect(firstBaseline(run('Arial', 'line'), 600, 'atLeast')).toBeCloseTo(
      30 - (11 * 434) / 2048,
      3,
    );
  });
});

describe('a line spaced under 100 %', () => {
  /** The first two baselines under the top margin of a page of lines spaced at `share` percent. */
  const baselines = (
    content: string,
    share: number,
    layoutProfile: 'word' | 'libreoffice' = 'word',
  ): ReadonlyArray<number> => {
    const { flow } = Ream.parse(
      buildDocxFromBody(para(content, '', share * 2.4).repeat(2) + SECTION, {
        images: {
          rId1: {
            contentType: 'image/png',
            bytes: buildTinyPng(4, 4, [0, 120, 200, 255]),
            extension: 'png',
          },
        },
      }),
    );
    const { pages } = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(flow),
      layoutProfile,
    });
    return pages[0]!.commands
      .filter((c): c is TextLineItem => c.type === 'line')
      .map((l) => l.baselineY - 72);
  };

  it('is scaled whole by Word, what is under its words too', () => {
    // Word, 28pt at the top of a page: Arial 18.5 under it at 70 %, Calibri 18.7. Lines in
    // the middle of a page stand within 0.3pt of the rule from 40 to 95 % (probe ltu15).
    for (const share of [70, 50]) {
      for (const [font, above, below] of [
        ['Arial', 1854 + 67, 434],
        ['Calibri', 1950, 550],
      ] as const) {
        const [first, second] = baselines(run(font, 'line', 28), share);
        const scale = ((share / 100) * 28) / 2048;
        expect(first).toBeCloseTo(above * scale, 2);
        expect(second! - first!).toBeCloseTo((above + below) * scale, 2);
      }
    }
  });

  it('stands four fifths of the way down in LibreOffice, and never under half its height', () => {
    const { ascender, descender, unitsPerEm } = parseTtf(FONTS.regular);
    const single = ((ascender - descender) * 28) / unitsPerEm;
    const text = run('Arial', 'line', 28);
    for (const [share, scale] of [
      [70, 0.7],
      [50, 0.5],
      [40, 0.5],
    ] as const) {
      const [first, second] = baselines(text, share, 'libreoffice');
      expect(first).toBeCloseTo(0.8 * scale * single, 3);
      expect(second! - first!).toBeCloseTo(scale * single, 3);
    }
    // A picture in the line is scaled with it (LibreOffice: 37.4 under the top at 70 %).
    const [withPicture] = baselines(text + `<w:r>${PICTURE}</w:r>`, 70, 'libreoffice');
    expect(withPicture).toBeCloseTo(0.8 * 0.7 * (60 - (descender * 28) / unitsPerEm), 3);
  });
});

describe('a super- or subscript (§17.3.2.42)', () => {
  const scripted = (font: string, align: string, sizePt = 11): string =>
    `<w:r><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}"/><w:vertAlign w:val="${align}"/>` +
    `<w:sz w:val="${String(sizePt * 2)}"/></w:rPr><w:t>x</w:t></w:r>`;

  /** The first line's base text token and its scripted one. */
  const tokensOf = (
    font: string,
    align: string,
    sizePt = 11,
  ): { base: { fontSizePt: number }; small: { fontSizePt: number; risePt?: number } } => {
    const [first] = lines(
      buildDocxFromBody(para(run(font, 'H', sizePt) + scripted(font, align, sizePt)) + SECTION),
    );
    const texts = first!.line.tokens.filter((t) => t.kind === 'text');
    return { base: texts[0]!, small: texts[texts.length - 1]! };
  };

  it('draws it at the size its face asks, in whole half points', () => {
    // Word: 7pt for an 11pt run (Arial, Calibri, Cambria and Times New Roman
    // alike: 22 × 1331/2048 half points, rounded), 15.5 at 24pt, 9 at 14pt.
    expect(tokensOf('Arial', 'superscript').small.fontSizePt).toBe(7);
    expect(tokensOf('Cambria', 'subscript').small.fontSizePt).toBe(7);
    expect(tokensOf('Arial', 'superscript', 24).small.fontSizePt).toBe(15.5);
    expect(tokensOf('Times New Roman', 'superscript', 14).small.fontSizePt).toBe(9);
  });

  it('raises it by its face’s offset, held under the top of its run’s line', () => {
    // Word: Cambria 11pt raised 2.40 (its 503/2048 of 22 half points is 5.4,
    // so 2.5 snapped to Word's 0.24pt steps), Georgia 24pt 6.48 (6.5). Arial's
    // 977/2048 would be 5.25 at 11pt, but its 7pt superscript's ascent stops
    // at the line's top: Word 4.56, the rule 4.0.
    expect(tokensOf('Cambria', 'superscript').small.risePt).toBe(2.5);
    expect(tokensOf('Georgia', 'superscript', 24).small.risePt).toBe(6.5);
    expect(tokensOf('Arial', 'superscript').small.risePt).toBe(4);
    expect(tokensOf('Arial', 'superscript', 24).small.risePt).toBe(8.5);
  });

  it('drops a subscript by its offset, held over the bottom of its run’s line', () => {
    // Word: Arial 11pt dropped 0.96, 36pt 2.40; Cambria 24pt 1.92.
    expect(tokensOf('Arial', 'subscript').small.risePt).toBe(-1);
    expect(tokensOf('Arial', 'subscript', 36).small.risePt).toBe(-2.5);
    expect(tokensOf('Cambria', 'subscript', 24).small.risePt).toBe(-2);
  });

  it('stands a line of them alone on its run’s own line, not the small text’s', () => {
    // Word: 12.65 apart for lines of 7pt superscripts of 11pt Arial, as for
    // 11pt Arial itself; 27.60 at 24pt.
    expect(lineHeight(three(scripted('Arial', 'superscript')))).toBeCloseTo(
      line(11, 1854, 67, 434),
      3,
    );
    expect(lineHeight(three(scripted('Arial', 'subscript', 24)))).toBeCloseTo(
      line(24, 1854, 67, 434),
      3,
    );
  });

  it('keeps Ream’s own two thirds and third outside Word’s line model', () => {
    const flow = Ream.parse(
      buildDocxFromBody(para(run('Arial', 'H') + scripted('Arial', 'superscript')) + SECTION),
    ).flow;
    const { typesetBy: _word, ...asRead } = flowRenderOptions(flow);
    const laid = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...asRead,
    });
    const [first] = laid.pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line');
    const small = first!.line.tokens.filter((t) => t.kind === 'text').at(-1)!;
    expect(small.fontSizePt).toBeCloseTo(11 * 0.66, 6);
    expect(small.risePt).toBeCloseTo(11 / 3, 6);
  });
});

describe('the documents set as Word sets them', () => {
  it('are the ones Word writes: .docx and .doc', () => {
    expect(readDocx(buildDocxFromBody(para(run('Calibri', 'x')))).doc.typesetBy).toBe('word');
    expect(readDoc(buildDoc([{ text: 'x\r', compressed: false }])).doc.typesetBy).toBe('word');
  });
});
