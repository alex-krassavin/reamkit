// §17.6.22 `continuous` sections on the page the one before them ends on, as
// Word for Mac and LibreOffice set them (our probes csa to csj, 22.12): where a
// footnote ends the page (Word up to 2010), which bands of columns are evened
// out, what a page break at a section's end does, the space over a section's
// first paragraph, the rules between columns, the margins the notes stand at,
// and the paragraph that holds nothing but the section's break.
import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import type { LaidOutPdfDocument, LayoutProfile } from '@/layout/styled-layout';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

const PICTURE = {
  contentType: 'image/png',
  bytes: buildTinyPng(2, 2, [200, 0, 0, 255]),
  extension: 'png',
};

type Mode = 15 | 14 | 'none';
/** Every way the document may be set: Word's three modes and LibreOffice. */
const WORD_2010: ReadonlyArray<Mode> = [14, 'none'];
const MODES: ReadonlyArray<Mode> = [15, ...WORD_2010];
const LINE = 14;
const EXACT = `w:line="${String(LINE * 20)}" w:lineRule="exact"`;

/** A paragraph of one 14pt line: 46 of them fill a Letter page's 648pt. */
const p = (text: string, pPr = '', runs = '', beforePt = 0, afterPt = 0): string =>
  `<w:p><w:pPr>${pPr.includes('<w:pageBreakBefore/>') ? '<w:pageBreakBefore/>' : ''}` +
  `<w:spacing w:before="${String(beforePt * 20)}" w:after="${String(afterPt * 20)}" ${EXACT}/>` +
  `${pPr.replace('<w:pageBreakBefore/>', '')}</w:pPr>` +
  `${text === '' ? '' : `<w:r><w:t>${text}</w:t></w:r>`}${runs}</w:p>`;

interface Part {
  /** How many lines it has, `a0.`, `a1.`, … in the first section. */
  readonly lines: number;
  readonly cols?: number;
  readonly sep?: true;
  readonly gutterPt?: number;
  /** The line that refers to a note. */
  readonly noteOn?: number;
  readonly endnoteOn?: number;
  readonly beforePt?: number;
  /** The space after the last line. */
  readonly afterPt?: number;
  readonly leftPt?: number;
  readonly topPt?: number;
  /** Runs after the last line's text. */
  readonly tail?: string;
  /** The break stands in a paragraph of its own, with these properties. */
  readonly mark?: string;
  readonly markRuns?: string;
  readonly nextPage?: true;
  readonly nextColumn?: true;
  readonly landscape?: true;
  /** The lines stand in a table. */
  readonly inTable?: true;
}

const PAGE_BREAK = '<w:r><w:br w:type="page"/></w:r>';
const reference = (kind: 'footnote' | 'endnote', id: number): string =>
  `<w:r><w:${kind}Reference w:id="${String(id)}"/></w:r>`;

const sectPr = (part: Part): string =>
  `<w:sectPr><w:type w:val="${part.nextPage ? 'nextPage' : part.nextColumn ? 'nextColumn' : 'continuous'}"/>` +
  (part.landscape
    ? '<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>'
    : '<w:pgSz w:w="12240" w:h="15840"/>') +
  `<w:pgMar w:top="${String((part.topPt ?? 72) * 20)}" w:right="1440" w:bottom="1440" w:left="${String((part.leftPt ?? 72) * 20)}" w:header="720" w:footer="720" w:gutter="0"/>` +
  `<w:cols w:num="${String(part.cols ?? 1)}"${part.sep ? ' w:sep="1"' : ''} w:space="${String((part.gutterPt ?? 36) * 20)}"/></w:sectPr>`;

function layoutOf(
  parts: ReadonlyArray<Part>,
  mode: Mode,
  layoutProfile: LayoutProfile,
  compat: string,
): LaidOutPdfDocument {
  let footnotes = '';
  let endnotes = '';
  const body = parts.map((part, s) => {
    const letter = 'abcdefgh'[s]!;
    const last = s === parts.length - 1;
    const ending = last ? '' : sectPr(part);
    const own = part.mark !== undefined;
    let out = '';
    for (let i = 0; i < part.lines; i++) {
      let runs = '';
      if (part.noteOn === i) {
        footnotes += `<w:footnote w:id="${String(s + 1)}">${p(`n${letter}`)}</w:footnote>`;
        runs += reference('footnote', s + 1);
      }
      if (part.endnoteOn === i) {
        endnotes += `<w:endnote w:id="${String(s + 1)}">${p(`m${letter}`)}</w:endnote>`;
        runs += reference('endnote', s + 1);
      }
      const ends = i === part.lines - 1;
      if (ends) runs += part.tail ?? '';
      out += p(
        `${letter}${String(i)}.`,
        ends && !own ? ending : '',
        runs,
        i === 0 ? part.beforePt : 0,
        ends ? part.afterPt : 0,
      );
    }
    if (part.inTable) {
      out =
        '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr>' +
        '<w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr>' +
        `<w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${out}</w:tc></w:tr></w:tbl>`;
    }
    if (own) out += p('', part.mark + ending, part.markRuns);
    return last ? out + sectPr(part) : out;
  });
  const separators = (kind: string): string =>
    `<w:${kind} w:type="separator" w:id="-1">${p('', '', '<w:r><w:separator/></w:r>')}</w:${kind}>`;
  const version =
    mode === 'none'
      ? ''
      : '<w:compatSetting w:name="compatibilityMode" ' +
        `w:uri="http://schemas.microsoft.com/office/word" w:val="${String(mode)}"/>`;
  const docx = buildDocxFromBody(body.join(''), {
    settingsXml: `<w:compat>${compat}${version}</w:compat>`,
    images: { rId20: PICTURE },
    ...(footnotes ? { footnotesXml: separators('footnote') + footnotes } : {}),
    ...(endnotes ? { endnotesXml: separators('endnote') + endnotes } : {}),
  });
  const flow = Ream.parse(docx).flow;
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    layoutProfile,
  });
}

/**
 * Each page as `a0-3@0 b0-1@4 b2-3@4/2 na`: the lines of a section one under
 * another, the line of the page the first stands on (space over it counted in
 * lines), and the column it is in past the first; then the notes.
 */
function pagesOf(
  parts: ReadonlyArray<Part>,
  mode: Mode = 15,
  layoutProfile: LayoutProfile = 'word',
  compat = '',
): ReadonlyArray<string> {
  const top = topBaseline();
  return layoutOf(parts, mode, layoutProfile, compat).pages.map((page) => {
    const runs: Array<{ letter: string; from: number; to: number; at: number; x: number }> = [];
    const notes: Array<string> = [];
    for (const c of page.commands) {
      if (c.type !== 'line') continue;
      const text = c.line.tokens.map((t) => (t.kind === 'text' ? t.text : '')).join('');
      const note = /[mn][a-h]$/u.exec(text);
      if (note) notes.push(note[0]);
      const line = /^([a-h])(\d+)\./u.exec(text);
      if (!line) continue;
      const i = Number(line[2]);
      const last = runs[runs.length - 1];
      if (
        last &&
        last.letter === line[1] &&
        last.to === i - 1 &&
        Math.abs(last.x - c.originX) < 1
      ) {
        last.to = i;
        continue;
      }
      const at = Math.round(((c.baselineY - top) / LINE) * 10) / 10;
      runs.push({ letter: line[1]!, from: i, to: i, at, x: c.originX });
    }
    return [
      ...runs.map(
        (r) =>
          `${r.letter}${String(r.from)}-${String(r.to)}@${String(r.at)}${r.x > 300 ? '/2' : ''}`,
      ),
      ...notes,
    ].join(' ');
  });
}

let firstBaseline: number | undefined;
/** Where the first line of a page has its baseline. */
function topBaseline(): number {
  if (firstBaseline === undefined) {
    const page = layoutOf([{ lines: 1 }], 15, 'word', '').pages[0]!;
    firstBaseline = page.commands.flatMap((c) => (c.type === 'line' ? [c.baselineY] : []))[0]!;
  }
  return firstBaseline;
}

const A: Part = { lines: 4 };
const NOTED: Part = { lines: 4, noteOn: 2 };
const TWO: Part = { lines: 4, cols: 2 };

describe('a continuous section after a footnote (§17.6.22)', () => {
  it('begins on the next page in Word up to 2010, and on the same one in 2013 and LibreOffice', () => {
    for (const mode of WORD_2010) {
      expect(pagesOf([NOTED, A], mode)).toEqual(['a0-3@0 na', 'b0-3@0']);
      // …whatever the columns and margins of either.
      expect(pagesOf([NOTED, TWO, A], mode)).toEqual(['a0-3@0 na', 'b0-1@0 b2-3@0/2 c0-3@2']);
      expect(pagesOf([NOTED, { lines: 4, leftPt: 108 }], mode)).toEqual(['a0-3@0 na', 'b0-3@0']);
    }
    expect(pagesOf([NOTED, A], 15)).toEqual(['a0-3@0 b0-3@4 na']);
    expect(pagesOf([NOTED, A], 14, 'libreoffice')).toEqual(['a0-3@0 b0-3@4 na']);
  });

  it('goes on beneath the text where the note is an endnote, or stands on a page before', () => {
    expect(pagesOf([{ lines: 4, endnoteOn: 2 }, A], 14)).toEqual(['a0-3@0 b0-3@4 ma']);
    expect(pagesOf([{ lines: 50, noteOn: 0 }, A], 14)).toEqual(['a0-43@0 na', 'a44-49@0 b0-3@6']);
  });

  it('leaves the columns that end there uneven', () => {
    const columns: Part = { ...TWO, noteOn: 2 };
    expect(pagesOf([columns, A], 14)).toEqual(['a0-3@0 na', 'b0-3@0']);
    expect(pagesOf([columns, A], 15)).toEqual(['a0-1@0 a2-3@0/2 b0-3@2 na']);
  });

  it('holds for a section of several columns alone under w:footnoteLayoutLikeWW8', () => {
    const like97 = (parts: ReadonlyArray<Part>): ReadonlyArray<string> =>
      pagesOf(parts, 14, 'word', '<w:footnoteLayoutLikeWW8/>');
    expect(like97([NOTED, A])).toEqual(['a0-3@0 b0-3@4 na']);
    expect(like97([{ ...TWO, noteOn: 2 }, A])).toEqual(['a0-3@0 na', 'b0-3@0']);
    // The note is the section's own, not one of the page's.
    expect(like97([NOTED, TWO, A])).toEqual(['a0-3@0 b0-1@4 b2-3@4/2 c0-3@6 na']);
  });
});

describe('the columns of a section (§17.6.4)', () => {
  it('are evened out where a continuous section ends them, and nowhere else', () => {
    for (const [mode, profile] of [
      [15, 'word'],
      [14, 'word'],
      [15, 'libreoffice'],
    ] as const) {
      expect(pagesOf([TWO, A], mode, profile)).toEqual(['a0-1@0 a2-3@0/2 b0-3@2']);
      expect(pagesOf([TWO], mode, profile)).toEqual(['a0-3@0']);
      expect(pagesOf([TWO, { lines: 4, nextPage: true }], mode, profile)).toEqual([
        'a0-3@0',
        'b0-3@0',
      ]);
    }
  });

  it('are evened out over or with the space before their first paragraph', () => {
    const parts: ReadonlyArray<Part> = [A, { lines: 5, cols: 2, beforePt: 28 }, A];
    // Word up to 2010 evens the lines and sets the space over the first column.
    expect(pagesOf(parts, 14)).toEqual(['a0-3@0 b0-2@6 b3-4@4/2 c0-3@9']);
    // Later ones count it as that column's text.
    expect(pagesOf(parts, 15)).toEqual(['a0-3@0 b0-1@6 b2-4@4/2 c0-3@8']);
    // LibreOffice sets it over them all.
    expect(pagesOf(parts, 14, 'libreoffice')).toEqual(['a0-3@0 b0-2@6 b3-4@6/2 c0-3@9']);
  });

  it('have the rule between them beside their own band alone', () => {
    const rules = (
      parts: ReadonlyArray<Part>,
      profile: LayoutProfile = 'word',
    ): ReadonlyArray<ReadonlyArray<ReadonlyArray<number>>> =>
      layoutOf(parts, 15, profile, '').pages.map((page) =>
        page.commands.flatMap((c) =>
          c.type === 'border' && c.side === 'left' ? [[c.x, c.y, c.height, c.borderSizePt]] : [],
        ),
      );
    const ruled: Part = { lines: 4, cols: 2, sep: true };
    expect(rules([A, ruled, A, { lines: 4, nextPage: true }])).toEqual([
      [[306, 72 + 4 * LINE, 2 * LINE, 0.96]],
      [],
    ]);
    expect(rules([A, ruled, A], 'libreoffice')).toEqual([[[306, 72 + 4 * LINE, 2 * LINE, 0.1]]]);
    // The page of the section after them has none, and theirs has its own.
    expect(
      rules([
        { lines: 50, cols: 2, sep: true },
        { lines: 4, nextPage: true },
      ]),
    ).toEqual([[[306, 72, 46 * LINE, 0.96]], []]);
    // Word rules no gutter with no text after it, LibreOffice each.
    expect(rules([ruled])).toEqual([[]]);
    expect(rules([ruled], 'libreoffice')).toEqual([[[306, 72, 4 * LINE, 0.1]]]);
  });

  it('all start at the top margin of the section that begins the page', () => {
    // Past the first, they stood at that of the section before.
    const parts: ReadonlyArray<Part> = [
      { lines: 4, topPt: 100 },
      { lines: 50, cols: 2, nextPage: true, sep: true },
    ];
    for (const mode of [15, 14] as const) {
      expect(pagesOf(parts, mode)).toEqual(['a0-3@2', 'b0-45@0 b46-49@0/2']);
    }
    const rule = layoutOf(parts, 15, 'word', '').pages[1]!.commands.find(
      (c) => c.type === 'border',
    );
    expect(rule).toMatchObject({ x: 306, y: 72, height: 46 * LINE });
  });

  it('go on to the next page whole where not a line of them fits', () => {
    for (const mode of [15, 14] as const) {
      expect(pagesOf([{ lines: 46 }, TWO, A], mode)).toEqual(['a0-45@0', 'b0-1@0 b2-3@0/2 c0-3@2']);
    }
  });
});

describe('a section of the type nextColumn (§17.6.22)', () => {
  const next: Part = { ...TWO, nextColumn: true };

  it('is a page break where the columns or the paper differ, and in LibreOffice in mode 15', () => {
    for (const mode of MODES) {
      for (const profile of ['word', 'ream', 'libreoffice'] as const) {
        expect(pagesOf([A, { ...A, nextColumn: true }], mode, profile)).toEqual([
          'a0-3@0',
          'b0-3@0',
        ]);
        expect(pagesOf([TWO, { ...A, nextColumn: true }], mode, profile)).toHaveLength(2);
        expect(pagesOf([TWO, { ...next, cols: 3 }], mode, profile)).toHaveLength(2);
        expect(pagesOf([TWO, { ...next, landscape: true }], mode, profile)).toHaveLength(2);
      }
    }
    expect(pagesOf([TWO, next], 15, 'libreoffice')).toEqual(['a0-3@0', 'b0-3@0']);
  });

  it('begins in the next column in Word of any version, on a new page after the last', () => {
    for (const mode of MODES) {
      for (const profile of ['word', 'ream'] as const) {
        expect(pagesOf([TWO, next], mode, profile)).toEqual(['a0-3@0 b0-3@0/2']);
        // Under the band the columns are of, and the next section under the longer.
        expect(pagesOf([A, TWO, { ...next, lines: 6 }, A], mode, profile)).toEqual([
          'a0-3@0 b0-3@4 c0-5@4/2 d0-3@10',
        ]);
        expect(pagesOf([{ ...TWO, lines: 60 }, next], mode, profile)).toEqual([
          'a0-45@0 a46-59@0/2',
          'b0-3@0',
        ]);
        expect(pagesOf([TWO, { ...next, lines: 60 }], mode, profile)).toEqual([
          'a0-3@0 b0-45@0/2',
          'b46-59@0',
        ]);
      }
    }
  });

  it('is a page break after one that ends the section before it, where Word keeps that', () => {
    const parts: ReadonlyArray<Part> = [{ ...TWO, tail: PAGE_BREAK }, next];
    expect(pagesOf(parts, 15)).toEqual(['a0-3@0', 'b0-3@0']);
    for (const mode of WORD_2010) {
      expect(pagesOf(parts, mode)).toEqual(['a0-3@0 b0-3@0/2']);
      expect(pagesOf(parts, mode, 'ream')).toEqual(['a0-3@0', 'b0-3@0']);
    }
  });

  it('stands on the margins and in the columns of the section before it, on every page', () => {
    const own: Part = { ...next, leftPt: 108, topPt: 100, gutterPt: 72, lines: 60 };
    for (const mode of MODES) {
      expect(pagesOf([TWO, own], mode)).toEqual(['a0-3@0 b0-45@0/2', 'b46-59@0']);
      const xs = layoutOf([TWO, own], mode, 'word', '').pages.map((page) => [
        ...new Set(page.commands.flatMap((c) => (c.type === 'line' ? [c.originX] : []))),
      ]);
      expect(xs).toEqual([[72, 324], [72]]);
      // …and begun on a new page, after the last column.
      expect(pagesOf([{ ...TWO, lines: 60 }, own], mode)[1]).toBe('b0-45@0 b46-59@0/2');
    }
  });

  it('has a rule on its left where the section before it asks for one', () => {
    const rules = (parts: ReadonlyArray<Part>): ReadonlyArray<ReadonlyArray<number>> =>
      layoutOf(parts, 14, 'word', '').pages.flatMap((page) =>
        page.commands.flatMap((c) =>
          c.type === 'border' && c.side === 'left' ? [[c.x, c.y, c.height]] : [],
        ),
      );
    expect(rules([{ ...TWO, sep: true }, next])).toEqual([[306, 72, 4 * LINE]]);
    expect(rules([TWO, { ...next, sep: true }])).toEqual([]);
  });

  it('is a page of one column in LibreOffice, of the page style before it', () => {
    // n652364.docx: no rule there, where the section asks for one.
    const parts: ReadonlyArray<Part> = [TWO, { ...next, sep: true, leftPt: 108, topPt: 100 }, A];
    for (const mode of WORD_2010) {
      expect(pagesOf(parts, mode, 'libreoffice')).toEqual(['a0-1@0 a2-3@0/2', 'b0-3@0 c0-3@4']);
      const page = layoutOf(parts, mode, 'libreoffice', '').pages[1]!;
      expect(page.commands.some((c) => c.type === 'border')).toBe(false);
      expect(page.commands.flatMap((c) => (c.type === 'line' ? [c.originX] : []))).toEqual(
        Array.from({ length: 8 }, () => 72),
      );
    }
  });
});

describe('a page break at the end of a section (§17.3.3.1)', () => {
  const broken: Part = { lines: 4, tail: PAGE_BREAK };

  it('leaves no blank page before a section on a new page', () => {
    const parts: ReadonlyArray<Part> = [broken, { lines: 4, nextPage: true }];
    for (const mode of [15, 14] as const) {
      expect(pagesOf(parts, mode)).toEqual(['a0-3@0', 'b0-3@0']);
    }
    expect(pagesOf(parts, 14, 'libreoffice')).toEqual(['a0-3@0', 'b0-3@0']);
  });

  it('is dropped before a continuous one in Word up to 2010 only', () => {
    for (const mode of WORD_2010) expect(pagesOf([broken, A], mode)).toEqual(['a0-3@0 b0-3@4']);
    expect(pagesOf([broken, A], 15)).toEqual(['a0-3@0', 'b0-3@0']);
    expect(pagesOf([broken, A], 14, 'libreoffice')).toEqual(['a0-3@0', 'b0-3@0']);
    // …nor by default: Word 2007 itself broke the page there.
    expect(pagesOf([broken, A], 14, 'ream')).toEqual(['a0-3@0', 'b0-3@0']);
    // …and only in the section's last paragraph.
    expect(pagesOf([{ ...broken, mark: '' }, A], 14)).toEqual(['a0-3@0', 'b0-3@0']);
  });
});

describe('w:splitPgBreakAndParaMark (§17.15.3)', () => {
  const split = (parts: ReadonlyArray<Part>, mode: Mode, profile: LayoutProfile = 'word') =>
    pagesOf(parts, mode, profile, '<w:splitPgBreakAndParaMark/>');
  const broken: Part = { lines: 4, tail: PAGE_BREAK };
  const marked: Part = { ...broken, mark: '' };

  it('sets the mark after a page break on the next page, in Word up to 2010 and LibreOffice', () => {
    for (const mode of WORD_2010) expect(split([marked, A], mode)).toEqual(['a0-3@0', 'b0-3@1']);
    expect(split([marked, A], 15)).toEqual(['a0-3@0', 'b0-3@0']);
    expect(split([marked, A], 15, 'libreoffice')).toEqual(['a0-3@0', 'b0-3@1']);
  });

  it('holds for the last paragraph of a section in Word, whose break then counts', () => {
    expect(split([broken, A], 14)).toEqual(['a0-3@0', 'b0-3@1']);
    expect(split([broken, { lines: 4, nextPage: true }], 14)).toEqual(['a0-3@0', '', 'b0-3@0']);
    expect(split([broken, A], 14, 'libreoffice')).toEqual(['a0-3@0', 'b0-3@0']);
  });

  it('leaves the columns above the break uneven', () => {
    expect(split([{ ...marked, cols: 2 }, A], 14)).toEqual(['a0-3@0', 'b0-3@1']);
  });
});

describe('the space before the first paragraph of a continuous section', () => {
  const spaced: Part = { lines: 4, beforePt: 28 };

  it('stands under the text above it', () => {
    expect(pagesOf([A, spaced], 15)).toEqual(['a0-3@0 b0-3@6']);
    expect(pagesOf([A, spaced], 14)).toEqual(['a0-3@0 b0-3@6']);
    expect(pagesOf([A, spaced], 15, 'libreoffice')).toEqual(['a0-3@0 b0-3@6']);
  });

  it('holds at the top of the page it goes on to in Word, not in LibreOffice', () => {
    expect(pagesOf([{ lines: 46 }, spaced], 15)).toEqual(['a0-45@0', 'b0-3@2']);
    expect(pagesOf([{ lines: 46 }, spaced], 14)).toEqual(['a0-45@0', 'b0-3@2']);
    expect(pagesOf([{ lines: 46 }, spaced], 14, 'libreoffice')).toEqual(['a0-45@0', 'b0-3@0']);
  });
});

describe('the footnotes of a page several sections share (§17.11)', () => {
  const noteAt = (parts: ReadonlyArray<Part>, mode: Mode): number => {
    const line = layoutOf(parts, mode, 'word', '')
      .pages.flatMap((page) => page.commands)
      .find(
        (c) => c.type === 'line' && c.line.tokens.some((t) => t.kind === 'text' && t.text === 'nb'),
      );
    return line?.type === 'line' ? line.originX : NaN;
  };

  it('stand at the margins the page began with in Word 2013, at their own before', () => {
    const parts: ReadonlyArray<Part> = [A, { lines: 4, leftPt: 144, noteOn: 2 }];
    const own = noteAt([{ lines: 1 }, { lines: 4, noteOn: 2 }], 15);
    expect(noteAt(parts, 15)).toBeCloseTo(own, 3);
    expect(noteAt(parts, 14)).toBeCloseTo(own + 72, 3);
  });

  it('stand at the margins of a section on a page of its own', () => {
    const parts: ReadonlyArray<Part> = [
      { lines: 4, cols: 2 },
      { lines: 4, leftPt: 144, noteOn: 2, nextPage: true },
    ];
    expect(noteAt(parts, 15)).toBeCloseTo(noteAt(parts, 14), 3);
  });
});

describe('a paragraph that holds nothing but the section break (§17.6.17)', () => {
  const marked = (mark: string, more: Partial<Part> = {}): Part => ({ lines: 4, mark, ...more });
  const bySide = (parts: ReadonlyArray<Part>): ReadonlyArray<ReadonlyArray<string>> => [
    pagesOf(parts, 15),
    pagesOf(parts, 14),
    pagesOf(parts, 14, 'libreoffice'),
  ];

  it('is no line under another paragraph, whatever it states', () => {
    const beneath = ['a0-3@0 b0-3@4'];
    expect(bySide([marked(''), A])).toEqual([beneath, beneath, beneath]);
    const ruled = '<w:pBdr><w:bottom w:val="single" w:sz="8" w:space="1" w:color="auto"/></w:pBdr>';
    const docs = [15, 14].map((mode) => layoutOf([marked(ruled), A], mode as Mode, 'word', ''));
    for (const doc of docs) {
      expect(doc.pages[0]!.commands.filter((c) => c.type === 'border')).toEqual([]);
    }
    expect(pagesOf([marked(ruled), A], 15)).toEqual(beneath);
  });

  it('takes no page of its own for its w:pageBreakBefore in Word', () => {
    expect(bySide([marked('<w:pageBreakBefore/>'), A])).toEqual([
      ['a0-3@0 b0-3@4'],
      ['a0-3@0 b0-3@4'],
      ['a0-3@0', 'b0-3@0'],
    ]);
  });

  it('parts the spacing over it from that under it in Word, not in LibreOffice', () => {
    const added = ['a0-3@0 b0-3@6'];
    const parts: ReadonlyArray<Part> = [marked('', { afterPt: 14 }), { lines: 4, beforePt: 14 }];
    expect(bySide(parts)).toEqual([added, added, ['a0-3@0 b0-3@5']]);
  });

  it('is a line under a table in mode 15 alone', () => {
    const line = ['a0-3@0 b0-3@5'];
    const none = ['a0-3@0 b0-3@4'];
    for (const markRuns of ['', '<w:r><w:t></w:t></w:r>']) {
      expect(bySide([marked('', { inTable: true, markRuns }), A])).toEqual([line, none, none]);
    }
  });

  it('is a line where it holds an equation, a picture or a check box', () => {
    const drawn = '<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:checkBox><w:sizeAuto/>';
    const holds = [
      '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>',
      '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
        '<wp:extent cx="127000" cy="127000"/><wp:docPr id="1" name="p"/>' +
        '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
        '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
        '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
        '<pic:blipFill><a:blip r:embed="rId20"/></pic:blipFill><pic:spPr/></pic:pic>' +
        '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>',
      `${drawn}<w:default w:val="0"/></w:checkBox></w:ffData></w:fldChar></w:r>` +
        '<w:r><w:instrText> FORMCHECKBOX </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>',
    ];
    // The picture stands 10 pt tall, not the 14 pt of a line.
    for (const [k, line] of [5, 4.7, 5].entries()) {
      const under = [`a0-3@0 b0-3@${String(line)}`];
      expect(bySide([marked('', { markRuns: holds[k]! }), A])).toEqual([under, under, under]);
    }
  });

  it('is a line as the whole of its section', () => {
    const alone = ['a0-3@0 c0-3@5'];
    expect(bySide([A, { lines: 0, mark: '' }, A])).toEqual([alone, alone, alone]);
  });

  it('spaces its line before up to 2010 only, and never rules it, in Word', () => {
    const spaced = `<w:spacing w:before="280" w:after="280" ${EXACT}/>`;
    const parts: ReadonlyArray<Part> = [A, { lines: 0, mark: spaced }, A];
    expect(pagesOf(parts, 15)).toEqual(['a0-3@0 c0-3@6']);
    expect(pagesOf(parts, 14)).toEqual(['a0-3@0 c0-3@7']);
    const rule = '<w:top w:val="single" w:sz="8" w:space="13" w:color="auto"/>';
    const ruled = `<w:pBdr>${rule}${rule.replaceAll('top', 'bottom')}</w:pBdr>`;
    for (const mode of [14, 15] as const) {
      expect(pagesOf([A, { lines: 0, mark: ruled }, A], mode)).toEqual(['a0-3@0 c0-3@5']);
    }
  });

  it('stays on a page with no room for its line in Word', () => {
    const parts: ReadonlyArray<Part> = [{ lines: 46 }, { lines: 0, mark: '' }, A];
    expect(pagesOf(parts, 15)).toEqual(['a0-45@0', 'c0-3@0']);
    expect(pagesOf(parts, 14)).toEqual(['a0-45@0', 'c0-3@0']);
    // …and with a footnote the page ends at.
    const noted: ReadonlyArray<Part> = [NOTED, { lines: 0, mark: '' }, A];
    expect(pagesOf(noted, 14)).toEqual(['a0-3@0 na', 'c0-3@0']);
    expect(pagesOf(noted, 15)).toEqual(['a0-3@0 c0-3@5 na']);
  });
});
