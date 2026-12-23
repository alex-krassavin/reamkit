import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { expectLinear } from './fixtures/cost-growth';
import type { Numbering, NumberingFormat } from '@/core/document-model';
import type { ResourceId } from '@/core/ir';
import type { Line, TextLineItem } from '@/layout/page-doc';
import { eighthPtToPt, emuToPt, halfPtToPt, twipsToPt } from '@/core/ir';

import { parseNumbering } from '@/word';
import { CUSTOM_FORMATS, FORMATS } from '@/word/numbering-parser';
import { NumberingState, formatCounter } from '@/core/numbering';
import { flowRenderOptions } from '@/core/converter/project';
import { FontRegistry } from '@/core/font';
import { computeJustifyExtra } from '@/layout/line-paint';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { readDocx } from '@/word/docx-reader';

const encoder = new TextEncoder();
const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

function parse(xml: string, resolveImage?: (relId: string) => ResourceId | undefined): Numbering {
  return parseNumbering(
    encoder.encode(
      `<?xml version="1.0" encoding="UTF-8"?>\n<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${xml}</w:numbering>`,
    ),
    resolveImage,
  );
}

describe('parseNumbering', () => {
  it('a level whose bullet is a picture carries the image and its size', () => {
    // §17.9.9 / §17.9.21 — the `w:lvlText` glyph is only the fallback beside it.
    const numbering = parse(
      `
      <w:numPicBullet w:numPicBulletId="3">
        <w:pict>
          <v:shape style="width:11.25pt;height:0.25in" o:bullet="t">
            <v:imagedata r:id="rId7"/>
          </v:shape>
        </w:pict>
      </w:numPicBullet>
      <w:abstractNum w:abstractNumId="0">
        <w:lvl w:ilvl="0">
          <w:numFmt w:val="bullet"/>
          <w:lvlText w:val="&#xF0B7;"/>
          <w:lvlPicBulletId w:val="3"/>
        </w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>`,
      (relId) => (relId === 'rId7' ? ('res-1' as ResourceId) : undefined),
    );
    const lvl = numbering.abstractNums.get('0')!.levels.get(0)!;
    expect(lvl.picBullet?.widthPt).toBeCloseTo(11.25, 6);
    expect(lvl.picBullet?.heightPt).toBeCloseTo(18, 6); // 0.25in
  });

  it('a picture bullet sized by a length with a long run of blanks reads in linear time', () => {
    // The two `\s*` round an empty unit split the run every way between them.
    expectLinear((n) => {
      const xml = `
      <w:numPicBullet w:numPicBulletId="3">
        <w:pict>
          <v:shape style="width:0${' '.repeat(n)}!;height:9pt" o:bullet="t">
            <v:imagedata r:id="rId7"/>
          </v:shape>
        </w:pict>
      </w:numPicBullet>
      <w:abstractNum w:abstractNumId="0">
        <w:lvl w:ilvl="0">
          <w:numFmt w:val="bullet"/>
          <w:lvlText w:val="&#xF0B7;"/>
          <w:lvlPicBulletId w:val="3"/>
        </w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>`;
      return () => {
        const numbering = parse(xml, (relId) =>
          relId === 'rId7' ? ('res-1' as ResourceId) : undefined,
        );
        expect(numbering.abstractNums.get('0')!.levels.get(0)!.picBullet?.widthPt).toBeUndefined();
      };
    }, 100_000);
  }, 60_000);

  it('a picture bullet with no picture is not a bullet', () => {
    // §17.9.21 — lvlPicBulletId.docx declares a three-inch `v:shape` with no
    // `v:imagedata`; the level's own glyph is what Word draws.
    const numbering = parse(`
      <w:numPicBullet w:numPicBulletId="3">
        <w:pict><v:shape style="width:3in;height:3in" o:bullet="t"/></w:pict>
      </w:numPicBullet>
      <w:abstractNum w:abstractNumId="0">
        <w:lvl w:ilvl="0">
          <w:numFmt w:val="bullet"/>
          <w:lvlText w:val="&#xF0B7;"/>
          <w:lvlPicBulletId w:val="3"/>
        </w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>`);
    expect(numbering.abstractNums.get('0')!.levels.get(0)!.picBullet).toBeUndefined();
  });

  it('parses a single-level decimal abstractNum + num link', () => {
    const numbering = parse(`
      <w:abstractNum w:abstractNumId="0">
        <w:lvl w:ilvl="0">
          <w:start w:val="1"/>
          <w:numFmt w:val="decimal"/>
          <w:lvlText w:val="%1."/>
          <w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
        </w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
    `);
    expect(numbering.abstractNums.size).toBe(1);
    expect(numbering.numInstances.size).toBe(1);
    const abstractNum = numbering.abstractNums.get('0')!;
    const level = abstractNum.levels.get(0)!;
    expect(level.format).toBe('decimal');
    expect(level.lvlText).toBe('%1.');
    expect(level.start).toBe(1);
    expect(level.paragraphProperties.indentLeft).toBe(twipsToPt(720));
    expect(level.paragraphProperties.indentFirstLine).toBe(twipsToPt(-360));
    expect(numbering.numInstances.get('1')!.abstractNumId).toBe('0');
  });

  // §17.9.25 — a level that states no `w:start` starts at ZERO, and the second
  // item is 1: FDO74105.docx omits it and its list runs 0, 1, 2, …
  it('starts a level with no w:start at zero, and counts on from there', () => {
    const numbering = parse(`
      <w:abstractNum w:abstractNumId="0">
        <w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
    `);
    expect(numbering.abstractNums.get('0')!.levels.get(0)!.start).toBe(0);
    const state = new NumberingState();
    const ref = { numId: '1', ilvl: 0 };
    expect(state.resolveMarker(numbering, ref)).toBe('0.');
    expect(state.resolveMarker(numbering, ref)).toBe('1.');
    expect(state.resolveMarker(numbering, ref)).toBe('2.');
  });

  it('parses multi-level numbering with different formats', () => {
    const numbering = parse(`
      <w:abstractNum w:abstractNumId="0">
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="upperRoman"/><w:lvlText w:val="%1."/></w:lvl>
        <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="upperLetter"/><w:lvlText w:val="%2."/></w:lvl>
        <w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%3."/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="3"><w:abstractNumId w:val="0"/></w:num>
    `);
    const abstractNum = numbering.abstractNums.get('0')!;
    expect(abstractNum.levels.get(0)!.format).toBe('upperRoman');
    expect(abstractNum.levels.get(1)!.format).toBe('upperLetter');
    expect(abstractNum.levels.get(2)!.format).toBe('decimal');
  });
});

describe('NumberingState marker generation', () => {
  it('produces sequential decimal markers for a single level', () => {
    const numbering = parse(`
      <w:abstractNum w:abstractNumId="0">
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
    `);
    const state = new NumberingState();
    expect(state.resolveMarker(numbering, { numId: '1', ilvl: 0 })).toBe('1.');
    expect(state.resolveMarker(numbering, { numId: '1', ilvl: 0 })).toBe('2.');
    expect(state.resolveMarker(numbering, { numId: '1', ilvl: 0 })).toBe('3.');
  });

  it('resets deeper levels when a shallower level advances', () => {
    const numbering = parse(`
      <w:abstractNum w:abstractNumId="0">
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/></w:lvl>
        <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%1.%2"/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
    `);
    const state = new NumberingState();
    expect(state.resolveMarker(numbering, { numId: '1', ilvl: 0 })).toBe('1');
    expect(state.resolveMarker(numbering, { numId: '1', ilvl: 1 })).toBe('1.a');
    expect(state.resolveMarker(numbering, { numId: '1', ilvl: 1 })).toBe('1.b');
    expect(state.resolveMarker(numbering, { numId: '1', ilvl: 0 })).toBe('2');
    expect(state.resolveMarker(numbering, { numId: '1', ilvl: 1 })).toBe('2.a');
  });

  it('formats roman numerals (lower and upper)', () => {
    const numbering = parse(`
      <w:abstractNum w:abstractNumId="0">
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="upperRoman"/><w:lvlText w:val="%1."/></w:lvl>
      </w:abstractNum>
      <w:abstractNum w:abstractNumId="1">
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="lowerRoman"/><w:lvlText w:val="%1)"/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
      <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
    `);
    const state = new NumberingState();
    for (let i = 0; i < 4; i++) state.resolveMarker(numbering, { numId: '1', ilvl: 0 });
    expect(state.resolveMarker(numbering, { numId: '1', ilvl: 0 })).toBe('V.');
    expect(state.resolveMarker(numbering, { numId: '2', ilvl: 0 })).toBe('i)');
    expect(state.resolveMarker(numbering, { numId: '2', ilvl: 0 })).toBe('ii)');
  });

  it('treats lvlText as bullet character when numFmt=bullet', () => {
    const numbering = parse(`
      <w:abstractNum w:abstractNumId="0">
        <w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
    `);
    const state = new NumberingState();
    expect(state.resolveMarker(numbering, { numId: '1', ilvl: 0 })).toBe('•');
    expect(state.resolveMarker(numbering, { numId: '1', ilvl: 0 })).toBe('•');
  });

  it('substitutes Symbol-font private-use bullets with U+2022', () => {
    const numbering = parse(`
      <w:abstractNum w:abstractNumId="0">
        <w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val=""/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
    `);
    const state = new NumberingState();
    expect(state.resolveMarker(numbering, { numId: '1', ilvl: 0 })).toBe('•');
  });

  it('reads a symbol-face bullet as the character the face draws', () => {
    // SymbolMT's U+F02D is its glyph `minus`: Word marks the items with a dash.
    const level = (ilvl: number, code: number, font: string): string =>
      `<w:lvl w:ilvl="${ilvl}"><w:numFmt w:val="bullet"/><w:lvlText w:val="&#x${code.toString(16)};"/>` +
      `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:hint="default"/></w:rPr></w:lvl>`;
    const numbering = parse(`
      <w:abstractNum w:abstractNumId="0">
        ${level(0, 0xf02d, 'Symbol')}${level(1, 0xf0b7, 'Symbol')}${level(2, 0xf0a7, 'Wingdings')}
        ${level(3, 0xf0ff, 'Symbol')}${level(4, 0x6f, 'Courier New')}
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
    `);
    const state = new NumberingState();
    const marker = (ilvl: number): string | null =>
      state.resolveMarker(numbering, { numId: '1', ilvl });
    expect([0, 1, 2, 3, 4].map(marker)).toEqual(['−', '•', '▪', '•', 'o']);
  });

  it('reads the Wingdings bullets of Word’s gallery as the characters Wingdings draws', () => {
    // The arrowhead `Ø`, the diamond `v`, the check `ü`, the square `§`, the
    // shadowed square `q`; the Windows logo `ÿ` Unicode has no character for.
    const level = (ilvl: number, code: number): string =>
      `<w:lvl w:ilvl="${ilvl}"><w:numFmt w:val="bullet"/><w:lvlText w:val="&#x${code.toString(16)};"/>` +
      '<w:rPr><w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings" w:hint="default"/></w:rPr></w:lvl>';
    const codes = [0xf0d8, 0xf076, 0xf0fc, 0xf0a7, 0xf071, 0xf0ff];
    const numbering = parse(`
      <w:abstractNum w:abstractNumId="0">${codes.map((c, i) => level(i, c)).join('')}</w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
    `);
    const state = new NumberingState();
    const marker = (ilvl: number): string | null =>
      state.resolveMarker(numbering, { numId: '1', ilvl });
    expect(codes.map((_, i) => marker(i))).toEqual([
      String.fromCodePoint(0x2b9a),
      '❖',
      '✓',
      '▪',
      String.fromCodePoint(0x2751),
      '•',
    ]);
  });

  it('reads the bullet in the paragraph mark’s font when the level names none', () => {
    const numberingXml =
      '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/>' +
      '<w:lvlText w:val="&#xF02D;"/></w:lvl></w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
    const item = (font: string): string =>
      '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>' +
      `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}"/></w:rPr></w:pPr>` +
      '<w:r><w:t>x</w:t></w:r></w:p>';
    const { doc } = readDocx(
      buildDocxFromBody(item('Symbol') + item('Times New Roman'), { numberingXml }),
    );
    const markers = doc.body.flatMap((b) =>
      b.kind === 'paragraph' ? b.paragraph.runs.filter((r) => r.listMarker).map((r) => r.text) : [],
    );
    expect(markers).toEqual(['−\t', '•\t']);
  });

  it('respects per-level start value', () => {
    const numbering = parse(`
      <w:abstractNum w:abstractNumId="0">
        <w:lvl w:ilvl="0"><w:start w:val="5"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
    `);
    const state = new NumberingState();
    expect(state.resolveMarker(numbering, { numId: '1', ilvl: 0 })).toBe('5.');
    expect(state.resolveMarker(numbering, { numId: '1', ilvl: 0 })).toBe('6.');
  });
});

describe('the ideograph and decimal variants (§17.18.59)', () => {
  const runFmt = (fmt: string, count: number): Array<string> => {
    const numbering = parse(
      `<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>` +
        `<w:numFmt w:val="${fmt}"/><w:lvlText w:val="%1"/></w:lvl></w:abstractNum>` +
        `<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>`,
    );
    const state = new NumberingState();
    return Array.from(
      { length: count },
      () => state.resolveMarker(numbering, { numId: '1', ilvl: 0 }) ?? '',
    );
  };

  // What Word prints for the matching cjklist*.docx: the cycles fall back to
  // digits past their end, the counting systems elide the leading 一 of the
  // tens place and the formal one does not. Word's eleventh branch is 戍
  // (U+620D), where LibreOffice draws 戌.
  it('numbers the twelve branches, then in digits', () => {
    expect(runFmt('ideographZodiac', 14)).toEqual([
      '子',
      '丑',
      '寅',
      '卯',
      '辰',
      '巳',
      '午',
      '未',
      '申',
      '酉',
      '戍',
      '亥',
      '13',
      '14',
    ]);
  });

  it('numbers the ten stems, then in digits', () => {
    expect(runFmt('ideographTraditional', 12).slice(8)).toEqual(['壬', '癸', '11', '12']);
  });

  it('counts 十一 and writes the formal numerals 壹拾壹', () => {
    expect(runFmt('taiwaneseCountingThousand', 21).slice(9)).toEqual([
      '十',
      '十一',
      '十二',
      '十三',
      '十四',
      '十五',
      '十六',
      '十七',
      '十八',
      '十九',
      '二十',
      '二十一',
    ]);
    expect(runFmt('ideographLegalTraditional', 12).slice(8)).toEqual([
      '玖',
      '壹拾',
      '壹拾壹',
      '壹拾貳',
    ]);
  });

  it('writes the digital systems digit by digit', () => {
    expect(runFmt('koreanDigital2', 12).slice(8)).toEqual(['九', '一零', '一一', '一二']);
    expect(runFmt('decimalFullWidth', 11).slice(8)).toEqual(['９', '１０', '１１']);
  });

  it('pads a decimalZero and suffixes an ordinal', () => {
    expect(runFmt('decimalZero', 11).slice(8)).toEqual(['09', '10', '11']);
    expect(runFmt('ordinal', 4)).toEqual(['1st', '2nd', '3rd', '4th']);
    expect(runFmt('ordinal', 22).slice(10)).toEqual([
      '11th',
      '12th',
      '13th',
      '14th',
      '15th',
      '16th',
      '17th',
      '18th',
      '19th',
      '20th',
      '21st',
      '22nd',
    ]);
  });
});

// tests/fixtures/numbering/word-number-formats.tsv: what Word for Mac prints
// for every §17.18.59 format (and Word's own beyond it) at each counter it was
// given, by the language of the item's paragraph mark.
const WORD_NUMBERS = readFileSync('tests/fixtures/numbering/word-number-formats.tsv', 'utf8')
  .split('\n')
  .filter((line) => line !== '' && !line.startsWith('#'))
  .map((line) => {
    const [lang, format, n, text] = line.split('\t') as [string, NumberingFormat, string, string];
    return { lang, format, n: Number(n), text };
  });

describe('every number format, as Word prints it (§17.18.59)', () => {
  it.each([...new Set(WORD_NUMBERS.map((w) => w.lang))])(
    'numbers every format at every counter as Word does in %s',
    (lang) => {
      const readings = WORD_NUMBERS.filter((w) => w.lang === lang);
      const misses = readings
        .filter((w) => formatCounter(w.format, w.n, lang) !== w.text)
        .map(
          (w) =>
            `${w.format} ${String(w.n)}: Word ${JSON.stringify(w.text)}, ` +
            JSON.stringify(formatCounter(w.format, w.n, lang)),
        );
      expect(misses).toEqual([]);
      expect(readings.length).toBeGreaterThan(20);
    },
  );

  it('has a reading of every format the reader knows', () => {
    const measured = new Set(WORD_NUMBERS.map((w) => w.format));
    const known = [...FORMATS, ...CUSTOM_FORMATS.values()].filter((f) => f !== 'bullet');
    expect(known.filter((f) => !measured.has(f))).toEqual([]);
  });

  // Word 2010 writes its own formats as the Choice of an mc:AlternateContent,
  // `custom` with a sample of the numerals, and decimal as the Fallback.
  const customLevel = (sample: string): string =>
    '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="28"/>' +
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
    `<mc:Choice Requires="w14"><w:numFmt w:val="custom" w:format="${sample}"/></mc:Choice>` +
    '<mc:Fallback><w:numFmt w:val="decimal"/></mc:Fallback></mc:AlternateContent>' +
    '<w:lvlText w:val="%1)"/></w:lvl></w:abstractNum>' +
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
  const markersOf = (numbering: Numbering): Array<string | null> => {
    const state = new NumberingState();
    return [0, 1].map(() => state.resolveMarker(numbering, { numId: '1', ilvl: 0 }));
  };

  it('reads Word’s own formats from the Choice of an mc:AlternateContent', () => {
    const greek = parse(customLevel('α, β, γ, ...'));
    expect(greek.abstractNums.get('0')?.levels.get(0)?.format).toBe('greekLower');
    expect(markersOf(greek)).toEqual(['κη)', 'κθ)']);
    expect(markersOf(parse(customLevel('0001, 0002, 0003, ...')))).toEqual(['0028)', '0029)']);
    expect(markersOf(parse(customLevel('a, ç, ĝ, ...')))).toEqual(['y)', 'z)']);
    expect(markersOf(parse(customLevel('А, Й, К, ...')))).toEqual(['Ю)', 'Я)']);
  });

  it('numbers a custom format it does not know by the Fallback, in decimal', () => {
    const unknown = parse(customLevel('1st, 2nd, 3rd, ...'));
    expect(unknown.abstractNums.get('0')?.levels.get(0)?.format).toBe('decimal');
    expect(markersOf(unknown)).toEqual(['28)', '29)']);
  });

  // Word for Mac on ordinalText items numbered 21, each language set in one
  // place: the document default, the paragraph style, the paragraph mark, the
  // level's rPr, the text beside the number.
  const ordinal21 = (where: {
    readonly defaults?: string;
    readonly style?: string;
    readonly level?: string;
    readonly mark?: string;
    readonly text?: string;
  }): string => {
    const lang = (l: string | undefined): string =>
      l ? `<w:rPr><w:lang w:val="${l}"/></w:rPr>` : '';
    const numberingXml =
      '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="21"/>' +
      `<w:numFmt w:val="ordinalText"/><w:lvlText w:val="%1"/>${lang(where.level)}</w:lvl>` +
      '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
    const stylesXml =
      `<w:docDefaults><w:rPrDefault>${lang(where.defaults ?? 'en-US')}</w:rPrDefault></w:docDefaults>` +
      `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>${lang(where.style)}</w:style>`;
    const body =
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>${lang(where.mark)}</w:pPr>` +
      `<w:r>${lang(where.text)}<w:t>item</w:t></w:r></w:p>`;
    const { doc } = readDocx(buildDocxFromBody(body, { numberingXml, stylesXml }));
    const first = doc.body[0];
    return first?.kind === 'paragraph'
      ? first.paragraph.runs
          .filter((r) => r.listMarker)
          .map((r) => r.text)
          .join('')
      : '';
  };

  it('spells a number in the language of the paragraph mark, as Word does', () => {
    expect(ordinal21({ defaults: 'ru-RU' })).toBe('Двадцать первый\t');
    expect(ordinal21({ style: 'ru-RU' })).toBe('Двадцать первый\t');
    expect(ordinal21({ mark: 'ru-RU' })).toBe('Двадцать первый\t');
    expect(ordinal21({ defaults: 'ru-RU', mark: 'en-US' })).toBe('Twenty-first\t');
    expect(ordinal21({ level: 'de-DE', mark: 'ru-RU' })).toBe('Двадцать первый\t');
    expect(ordinal21({ level: 'ru-RU', mark: 'de-DE' })).toBe('Einundzwanzigste\t');
  });

  it('takes no language from the level or from the text beside the number', () => {
    expect(ordinal21({ level: 'ru-RU' })).toBe('Twenty-first\t');
    expect(ordinal21({ text: 'ru-RU' })).toBe('Twenty-first\t');
    expect(ordinal21({ defaults: 'ru-RU', level: 'en-US' })).toBe('Двадцать первый\t');
    expect(ordinal21({ defaults: 'ru-RU', text: 'en-US' })).toBe('Двадцать первый\t');
  });
});

describe('numbering a paragraph carries through its style (§17.9.24)', () => {
  it('numbers a heading whose w:numPr lives in the style, not the paragraph', () => {
    // chtoutline.docx numbers Heading 1 "第 %1 章" from the style alone, and
    // reading the paragraph's own properties dropped the chapter number.
    const numberingXml =
      '<w:abstractNum w:abstractNumId="0">' +
      '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
      '<w:lvlText w:val="Chapter %1."/></w:lvl>' +
      '</w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
    const stylesXml =
      '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>' +
      '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr></w:style>';
    const body =
      '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Test</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Again</w:t></w:r></w:p>';
    const { doc } = readDocx(buildDocxFromBody(body, { numberingXml, stylesXml }));
    const markers = doc.body.flatMap((b) =>
      b.kind === 'paragraph' ? b.paragraph.runs.filter((r) => r.listMarker).map((r) => r.text) : [],
    );
    expect(markers).toEqual(['Chapter 1.\t', 'Chapter 2.\t']);
  });
});

describe('a list marker takes its fonts slot by slot (§17.3.2.26)', () => {
  it('lays the level’s ASCII font over the paragraph mark’s other slots', () => {
    const numberingXml =
      '<w:abstractNum w:abstractNumId="0">' +
      '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
      '<w:lvlText w:val="Глава %1."/><w:rPr><w:rFonts w:ascii="Arial"/></w:rPr></w:lvl>' +
      '</w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
    const body =
      '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>' +
      '<w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/></w:rPr></w:pPr>' +
      '<w:r><w:t>Текст</w:t></w:r></w:p>';
    const { doc } = readDocx(buildDocxFromBody(body, { numberingXml }));
    const marker = doc.body.flatMap((b) =>
      b.kind === 'paragraph' ? b.paragraph.runs.filter((r) => r.listMarker) : [],
    )[0];
    expect(marker?.properties.fontFamily).toEqual({ ascii: 'Arial', hAnsi: 'Georgia' });
  });
});

describe('what follows a list marker (§17.9.29)', () => {
  // Word for Mac, on probes of each suffix: a tab out to the next stop, one
  // space, or the text right against the marker; no `w:suff` is a tab.
  const level = (suff: string, sizePt = 12): string =>
    '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
    `${suff ? `<w:suff w:val="${suff}"/>` : ''}<w:lvlText w:val="%1."/>` +
    `<w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr><w:rPr><w:sz w:val="${sizePt * 2}"/></w:rPr></w:lvl>`;
  const lists = (levels: ReadonlyArray<string>): string =>
    levels.map((l, i) => `<w:abstractNum w:abstractNumId="${i}">${l}</w:abstractNum>`).join('') +
    levels
      .map((_, i) => `<w:num w:numId="${i + 1}"><w:abstractNumId w:val="${i}"/></w:num>`)
      .join('');
  const item = (numId: number, text: string, pPr = ''): string =>
    `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr>${pPr}</w:pPr>` +
    `<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

  it('ends each marker in the tab, space or nothing its level asks for', () => {
    const numberingXml = lists([level('tab'), level('space'), level('nothing'), level('')]);
    const body = [1, 2, 3, 4].map((n) => item(n, 'Alpha')).join('');
    const { doc } = readDocx(buildDocxFromBody(body, { numberingXml }));
    const markers = doc.body.map((b) =>
      b.kind === 'paragraph'
        ? b.paragraph.runs
            .filter((r) => r.listMarker)
            .map((r) => (r.listMarkerSpace ? `[${r.text}]` : r.text))
        : [],
    );
    expect(markers).toEqual([['1.\t'], ['1.', '[ ]'], ['1.'], ['1.\t']]);
  });

  it('reads a suffix it does not know as the tab', () => {
    const numbering = parse(
      `<w:abstractNum w:abstractNumId="0">${level('space')}</w:abstractNum>` +
        `<w:abstractNum w:abstractNumId="1">${level('tab')}</w:abstractNum>` +
        `<w:abstractNum w:abstractNumId="2">${level('dot')}</w:abstractNum>`,
    );
    const suffixes = ['0', '1', '2'].map(
      (id) => numbering.abstractNums.get(id)!.levels.get(0)!.suffix,
    );
    expect(suffixes).toEqual(['space', undefined, undefined]);
  });

  /** The first line of each paragraph, as laid out for the page. */
  const firstLines = (docx: Uint8Array): Array<Line> => {
    const flow = readDocx(docx).doc;
    const laid = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(flow),
    });
    return laid.pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line')
      .map((c) => c.line)
      .filter((l) => l.tokens.some((t) => t.kind === 'text' && t.listMarker));
  };
  /** Where the text after the marker starts, from the line's left. */
  const textStart = (line: Line): number => {
    let x = 0;
    for (const t of line.tokens) {
      if (!(t.kind === 'text' && t.listMarker)) return x;
      x += t.widthPt;
    }
    return x;
  };

  it('sets the space at a fixed 0.278 em of the marker, whatever its face', () => {
    // Word: at 48pt a space after Courier New, Arial, Verdana, Times New Roman,
    // Georgia, Calibri, Tahoma, Impact and Songti markers is the same 13.45pt
    // (±0.4, Word's readout) — Arial's space, 569/2048 of the em; 9.9 at 36pt.
    const numberingXml = lists([level('nothing', 48), level('space', 48), level('space', 36)]);
    const body = item(1, 'Alpha') + item(2, 'Alpha') + item(3, 'Alpha');
    const [nothing, space48, space36] = firstLines(buildDocxFromBody(body, { numberingXml }));
    expect(textStart(space48!) - textStart(nothing!)).toBeCloseTo((48 * 569) / 2048, 3);
    const markerAt36 = space36!.tokens[0]!.widthPt;
    expect(textStart(space36!) - markerAt36).toBeCloseTo((36 * 569) / 2048, 3);
  });

  it('keeps the space its width in a justified line', () => {
    // Word: the first word of a justified item stands where it does in a
    // left-aligned one, 89.4 against 89.4; only the spaces between words grow.
    const words = Array.from({ length: 40 }, (_, i) => `w${i}`).join(' ');
    const numberingXml = lists([level('space')]);
    const body = item(1, words) + item(1, words, '<w:jc w:val="both"/>');
    const [left, justified] = firstLines(buildDocxFromBody(body, { numberingXml }));
    expect(computeJustifyExtra(justified!)).toBeGreaterThan(0);
    const gap = justified!.tokens.find((t) => t.kind === 'text' && t.listMarkerSpace);
    expect(gap?.isSpace).toBe(false);
    expect(textStart(justified!)).toBeCloseTo(textStart(left!), 6);
  });
});
