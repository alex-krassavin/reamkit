import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §17.11 in a section of columns, as Word for Mac sets it (our probes in Word).
// Up to compatibility mode 14 each column has a band of its own under it, at
// its width, holding the notes of the references it holds, and a note the
// column cannot hold goes on to the next column's band under the continuation
// separator, as a page's does to the next page; the endnotes run through the
// columns like the text, each column they go on to opened with the continuation
// separator. In mode 15 the notes of a page stand in one band across its foot,
// under every column, set in columns of their own and balanced, and the
// endnotes stand apart under the body's balanced columns.
//
// Lines here are exact 20 pt: a Letter page with 1-inch margins has 648 pt, 32
// lines a column; two columns 0.5 inch apart are 216 pt wide, the second from
// x 324.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

const sect = (cols: number, extra = ''): string =>
  `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:num="${String(cols)}" w:space="720"/>${extra}</w:sectPr>`;
const SECT2 = sect(2);
const mode = (n: number): string =>
  `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${String(n)}"/></w:compat>`;
const exact = (twips: number): string =>
  `<w:spacing w:before="0" w:after="0" w:line="${String(twips)}" w:lineRule="exact"/>`;
const PPR = '<w:widowControl w:val="0"/>' + exact(400);
const SUP = '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>';

type Kind = 'footnote' | 'endnote';
const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (inner: string, pPr = PPR): string => `<w:p><w:pPr>${pPr}</w:pPr>${inner}</w:p>`;
const ref = (kind: Kind, id: number): string =>
  `<w:r>${SUP}<w:${kind}Reference w:id="${String(id)}"/></w:r>`;
/** Body lines 1..n; `refs` puts references on some of them. */
const body = (kind: Kind, n: number, refs: Record<number, ReadonlyArray<number>>): string => {
  let s = '';
  for (let k = 1; k <= n; k++) {
    s += p(t(`Line ${String(k)}.`) + (refs[k] ?? []).map((id) => ref(kind, id)).join(''));
  }
  return s;
};
/** A note of one paragraph whose lines are broken where `text` has several. */
const note = (kind: Kind, id: number, text: ReadonlyArray<string>): string =>
  `<w:${kind} w:id="${String(id)}">${p(
    `<w:r>${SUP}<w:${kind}Ref/></w:r>${t(' ' + text[0]!)}${text
      .slice(1)
      .map((x) => `<w:r><w:br/><w:t xml:space="preserve">${x}</w:t></w:r>`)
      .join('')}`,
  )}</w:${kind}>`;
const separators = (kind: Kind): string =>
  `<w:${kind} w:type="separator" w:id="-1">${p('<w:r><w:separator/></w:r>', exact(240))}</w:${kind}>` +
  `<w:${kind} w:type="continuationSeparator" w:id="0">${p('<w:r><w:continuationSeparator/></w:r>', exact(240))}</w:${kind}>`;

/** Body lines `from`..`to` as rows of `per` lines in a table a column wide; `refs` as for body. */
const rows = (
  kind: Kind,
  from: number,
  to: number,
  per: number,
  refs: Record<number, ReadonlyArray<number>>,
): string => {
  let out = '';
  for (let k = from; k <= to; k += per) {
    const ks = Array.from({ length: Math.min(per, to - k + 1) }, (_, i) => k + i);
    const runs = ks
      .map(
        (j, i) =>
          (i > 0 ? '<w:r><w:br/></w:r>' : '') +
          t(`Line ${String(j)}.`) +
          (refs[j] ?? []).map((id) => ref(kind, id)).join(''),
      )
      .join('');
    out += `<w:tr><w:tc><w:tcPr><w:tcW w:w="4320" w:type="dxa"/></w:tcPr>${p(runs)}</w:tc></w:tr>`;
  }
  return (
    '<w:tbl><w:tblPr><w:tblW w:w="4320" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>' +
    `<w:tblGrid><w:gridCol w:w="4320"/></w:tblGrid>${out}</w:tbl>`
  );
};

interface Command {
  readonly type: string;
}
interface Laid {
  readonly pages: ReadonlyArray<{ readonly commands: ReadonlyArray<Command> }>;
}

function layoutOf(
  kind: Kind,
  bodyXml: string,
  notes: ReadonlyArray<string>,
  setup: { readonly sectPr?: string; readonly settings?: string } = {},
): Laid {
  const docx = buildDocxFromBody(bodyXml + (setup.sectPr ?? SECT2), {
    [kind === 'footnote' ? 'footnotesXml' : 'endnotesXml']: separators(kind) + notes.join(''),
    settingsXml:
      `<w:${kind}Pr><w:${kind} w:id="-1"/><w:${kind} w:id="0"/></w:${kind}Pr>` +
      (setup.settings ?? ''),
  });
  const flow = Ream.parse(docx).flow;
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
}

interface Placed {
  readonly page: number;
  readonly x: number;
  readonly baselineY: number;
  readonly text: string;
}

function linesOf(laid: Laid): Array<Placed> {
  const out: Array<Placed> = [];
  for (const [page, { commands }] of laid.pages.entries()) {
    for (const c of commands) {
      if (c.type !== 'line') continue;
      const line = c as unknown as {
        line: { tokens: ReadonlyArray<{ kind: string; text?: string }> };
        originX: number;
        baselineY: number;
      };
      const text = line.line.tokens.map((tok) => (tok.kind === 'text' ? tok.text : '')).join('');
      out.push({ page, x: line.originX, baselineY: line.baselineY, text });
    }
  }
  return out;
}

/** The line that holds `text` (a note's begins with its mark). */
function lineOf(laid: Laid, text: string): Placed {
  const found = linesOf(laid).find((l) => l.text.includes(text));
  if (!found) throw new Error(`no line holds ${text}`);
  return found;
}

/** The separators' rules on a page, as [x, width] rounded to the point. */
function rulesOf(laid: Laid, page: number): Array<[number, number]> {
  return laid.pages[page]!.commands.filter(
    (c): c is { type: 'fill'; x: number; width: number; height: number } =>
      c.type === 'fill' && (c as unknown as { height: number }).height < 3,
  )
    .map((r): [number, number] => [Math.round(r.x), Math.round(r.width)])
    .sort((a, b) => a[0] - b[0]);
}

describe('footnotes in a section of columns (§17.11, §17.6.4)', () => {
  it('a note stands under the column of its reference, which alone gives up the room', () => {
    // The reference is column 2's 8th line. Column 1 keeps all its 32 lines;
    // column 2 holds 30 above the separator (12) and the note (20). One band
    // across the page took the room from both and stood at the left.
    const laid = layoutOf('footnote', body('footnote', 80, { 40: [1] }), [
      note('footnote', 1, ['The note.']),
    ]);
    expect(lineOf(laid, 'Line 32.')).toMatchObject({ page: 0, x: 72 });
    expect(lineOf(laid, 'Line 33.')).toMatchObject({ page: 0, x: 324 });
    expect(lineOf(laid, 'Line 62.').page).toBe(0);
    expect(lineOf(laid, 'Line 63.').page).toBe(1);
    expect(lineOf(laid, 'The note.')).toMatchObject({ page: 0, x: 324 });
    expect(rulesOf(laid, 0)).toEqual([[324, 144]]);
  });

  it("a note is set at its column's width", () => {
    const words = 'alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi';
    const laid = layoutOf('footnote', body('footnote', 80, { 5: [1] }), [
      note('footnote', 1, [words]),
    ]);
    const noteLines = linesOf(laid).filter(
      (l) => l.page === 0 && /alpha|kappa|lambda|xi\b/.test(l.text),
    );
    // 216 pt does not hold the fourteen words on one line; 468 did.
    expect(noteLines.length).toBeGreaterThanOrEqual(2);
    expect(noteLines.every((l) => l.x === 72)).toBe(true);
  });

  it("a note the column cannot hold goes on under the next column's continuation separator", () => {
    // Under line 28 (560 pt) the separator and three of the note's eight lines
    // fit (72 of 88 pt); the other five open column 2's band under a rule the
    // column's width. They went to the next page.
    const lines = Array.from({ length: 8 }, (_, i) => `Note line ${String(i + 1)}`);
    const laid = layoutOf('footnote', body('footnote', 80, { 28: [1] }), [
      note('footnote', 1, lines),
    ]);
    expect(lineOf(laid, 'Note line 3')).toMatchObject({ page: 0, x: 72 });
    expect(lineOf(laid, 'Note line 4')).toMatchObject({ page: 0, x: 324 });
    expect(lineOf(laid, 'Note line 8')).toMatchObject({ page: 0, x: 324 });
    expect(rulesOf(laid, 0)).toEqual([
      [72, 144],
      [324, 216],
    ]);
    // Column 1 ends with the reference's line; column 2 holds 26 lines above
    // its band (12 + 100 pt).
    expect(lineOf(laid, 'Line 29.')).toMatchObject({ page: 0, x: 324 });
    expect(lineOf(laid, 'Line 54.').page).toBe(0);
    expect(lineOf(laid, 'Line 55.').page).toBe(1);
  });
});

describe('endnotes in a section of columns (§17.11)', () => {
  it('run through the columns at their width, each column they go on to under the continuation separator', () => {
    // 30 lines, each with a reference, and the separator leave column 1 room
    // for one of the 30 one-line notes; column 2 opens with the continuation
    // separator, its rule the column's width, and takes the rest.
    const ids = Array.from({ length: 30 }, (_, i) => i + 1);
    const laid = layoutOf(
      'endnote',
      body('endnote', 30, Object.fromEntries(ids.map((id) => [id, [id]]))),
      ids.map((id) => note('endnote', id, [`Note ${String(id)}.`])),
    );
    expect(lineOf(laid, 'Line 30.')).toMatchObject({ page: 0, x: 72 });
    expect(lineOf(laid, 'Note 1.')).toMatchObject({ page: 0, x: 72 });
    expect(lineOf(laid, 'Note 2.')).toMatchObject({ page: 0, x: 324 });
    expect(lineOf(laid, 'Note 30.')).toMatchObject({ page: 0, x: 324 });
    expect(rulesOf(laid, 0)).toEqual([
      [72, 144],
      [324, 216],
    ]);
  });
});

describe('footnotes in a section of columns in compatibility mode 15 (§17.11, [MS-DOCX])', () => {
  const MODE15 = { settings: mode(15) };
  const WORDS = 'alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi';

  it('stand in one band across the page, which every column gives up the room for', () => {
    // The reference is column 2's 10th line; the band of the separator (12)
    // and the note (20) takes 32 pt from both columns: 30 lines each. Mode 14
    // stands it under column 2 and column 1 keeps 32.
    const refs = { 40: [1] };
    const notes = [note('footnote', 1, ['The note.'])];
    const laid = layoutOf('footnote', body('footnote', 80, refs), notes, MODE15);
    expect(lineOf(laid, 'Line 30.')).toMatchObject({ page: 0, x: 72 });
    expect(lineOf(laid, 'Line 31.')).toMatchObject({ page: 0, x: 324 });
    expect(lineOf(laid, 'Line 60.').page).toBe(0);
    expect(lineOf(laid, 'Line 61.').page).toBe(1);
    expect(lineOf(laid, 'The note.')).toMatchObject({ page: 0, x: 72 });
    expect(rulesOf(laid, 0)).toEqual([[72, 144]]);
    const old = layoutOf('footnote', body('footnote', 80, refs), notes, { settings: mode(14) });
    expect(lineOf(old, 'Line 32.')).toMatchObject({ page: 0, x: 72 });
    expect(lineOf(old, 'The note.')).toMatchObject({ page: 0, x: 324 });
  });

  it('a line whose notes cannot all begin goes on: to the next column while the band can still grow, then to the next page', () => {
    // Lines 3 to 10 bring ten one-line notes each. Column 1 holds six lines
    // over a band of the separator and 25 rows (512 pt); the seventh line
    // goes on to column 2, where its notes still fit; the eighth's would make
    // 30 rows, more than the page holds under column 1, and it begins page 2.
    // Word for Mac, fifteen notes a line (zH): five lines in column 1, three
    // in column 2 over 90 notes, the next line on page 2.
    const refs: Record<number, ReadonlyArray<number>> = {};
    for (let k = 0; k < 8; k++) refs[3 + k] = Array.from({ length: 10 }, (_, i) => 10 * k + i + 1);
    const notes = Array.from({ length: 80 }, (_, i) =>
      note('footnote', i + 1, [`Note ${String(i + 1)}.`]),
    );
    const laid = layoutOf('footnote', body('footnote', 12, refs), notes, MODE15);
    expect(lineOf(laid, 'Line 6.')).toMatchObject({ page: 0, x: 72 });
    expect(lineOf(laid, 'Line 7.')).toMatchObject({ page: 0, x: 324 });
    expect(lineOf(laid, 'Note 50.').page).toBe(0);
    expect(lineOf(laid, 'Line 8.').page).toBe(1);
    expect(lineOf(laid, 'Note 51.').page).toBe(1);
  });

  it("set their notes in the section's columns, balanced", () => {
    // Four one-line notes stand two and two: the band is the separator and two
    // lines (52 pt), and the columns hold 29 lines.
    const laid = layoutOf(
      'footnote',
      body('footnote', 80, { 5: [1, 2, 3, 4] }),
      ['A', 'B', 'C', 'D'].map((c, i) => note('footnote', i + 1, [`Note ${c}.`])),
      MODE15,
    );
    const [a, b, c, d] = ['Note A.', 'Note B.', 'Note C.', 'Note D.'].map((x) => lineOf(laid, x));
    expect([a!.x, b!.x, c!.x, d!.x]).toEqual([72, 72, 324, 324]);
    expect(c!.baselineY).toBeCloseTo(a!.baselineY, 3);
    expect(d!.baselineY).toBeCloseTo(b!.baselineY, 3);
    expect(lineOf(laid, 'Line 29.').x).toBe(72);
    expect(lineOf(laid, 'Line 30.').x).toBe(324);
  });

  it("lay their separator out across the page and their notes at the band's columns", () => {
    // Three columns of 132 pt: the rule is 144 pt long, the note broken at 132.
    const laid = layoutOf(
      'footnote',
      body('footnote', 120, { 5: [1] }),
      [note('footnote', 1, [WORDS])],
      { sectPr: sect(3), settings: mode(15) },
    );
    expect(rulesOf(laid, 0)).toEqual([[72, 144]]);
    const noteLines = linesOf(laid).filter((l) => /alpha|kappa|lambda|xi\b/.test(l.text));
    expect(noteLines.length).toBeGreaterThanOrEqual(2);
  });

  it('stand in as many columns as w15:footnoteColumns asks', () => {
    // One column under two: the note is set at the page's width, on one line,
    // and both columns give up its 32 pt.
    const laid = layoutOf(
      'footnote',
      body('footnote', 80, { 40: [1] }),
      [note('footnote', 1, [WORDS])],
      { sectPr: sect(2, '<w15:footnoteColumns w:val="1"/>'), settings: mode(15) },
    );
    const noteLines = linesOf(laid).filter((l) => /alpha|kappa|lambda|xi\b/.test(l.text));
    expect(noteLines).toHaveLength(1);
    expect(noteLines[0]!.x).toBe(72);
    expect(lineOf(laid, 'Line 31.')).toMatchObject({ page: 0, x: 324 });
  });

  it('keep a note whole where a later column can take its line', () => {
    // A note of sixteen lines, referred to on column 1's 28th line: Word lays
    // the page out again with the band that holds it, eight and eight
    // (172 pt), the columns 23 lines each, and the line goes to column 2.
    const lines = Array.from({ length: 16 }, (_, i) => `Note line ${String(i + 1)}`);
    const laid = layoutOf(
      'footnote',
      body('footnote', 80, { 28: [1] }),
      [note('footnote', 1, lines)],
      MODE15,
    );
    expect(lineOf(laid, 'Line 23.')).toMatchObject({ page: 0, x: 72 });
    expect(lineOf(laid, 'Line 28.')).toMatchObject({ page: 0, x: 324 });
    expect(lineOf(laid, 'Note line 8')).toMatchObject({ page: 0, x: 72 });
    expect(lineOf(laid, 'Note line 9')).toMatchObject({ page: 0, x: 324 });
    expect(lineOf(laid, 'Note line 16').page).toBe(0);
  });

  it('begin the next page with the line whose band the page cannot make room for', () => {
    // Column 2's 30th line refers to a note of eight lines: with its band the
    // columns would hold 27 lines and the line would not be on the page; Word
    // starts the next page with it, and the page before has no band.
    const lines = Array.from({ length: 8 }, (_, i) => `Note line ${String(i + 1)}`);
    const laid = layoutOf(
      'footnote',
      body('footnote', 120, { 62: [1] }),
      [note('footnote', 1, lines)],
      MODE15,
    );
    expect(lineOf(laid, 'Line 61.').page).toBe(0);
    expect(lineOf(laid, 'Line 62.')).toMatchObject({ page: 1, x: 72 });
    expect(rulesOf(laid, 0)).toEqual([]);
    expect(lineOf(laid, 'Note line 1').page).toBe(1);
    expect(lineOf(laid, 'Note line 5')).toMatchObject({ page: 1, x: 324 });
  });

  it('give a note they cannot hold whole the rest of the page, the body the least that holds its line', () => {
    // A note of 40 lines referred to on line 40: whole it would leave the
    // columns no room for its line. Word sets lines 1 to 40 twenty and twenty —
    // the least that holds the line — and gives the note the rest: the
    // separator (12) and eleven rows of two (Word for Mac: 70 lines on the
    // 40th, 20 and 20 above 30 and 30). The rest goes on to the next page,
    // under the separator, not the continuation separator.
    const lines = Array.from({ length: 40 }, (_, i) => `Note line ${String(i + 1)}`);
    const laid = layoutOf(
      'footnote',
      body('footnote', 120, { 40: [1] }),
      [note('footnote', 1, lines)],
      MODE15,
    );
    expect(lineOf(laid, 'Line 20.')).toMatchObject({ page: 0, x: 72 });
    expect(lineOf(laid, 'Line 21.')).toMatchObject({ page: 0, x: 324 });
    expect(lineOf(laid, 'Line 40.')).toMatchObject({ page: 0, x: 324 });
    expect(lineOf(laid, 'Line 41.').page).toBe(1);
    expect(lineOf(laid, 'Note line 11')).toMatchObject({ page: 0, x: 72 });
    expect(lineOf(laid, 'Note line 12')).toMatchObject({ page: 0, x: 324 });
    expect(lineOf(laid, 'Note line 22')).toMatchObject({ page: 0, x: 324 });
    expect(lineOf(laid, 'Note line 23').page).toBe(1);
    expect(rulesOf(laid, 1)).toEqual([[72, 144]]);
  });

  it('run their columns on to the band under the line whose note goes on', () => {
    // The same note on line 39: twenty lines a column hold it, and line 40
    // stands under it in column 2 (Word: a note of 120 lines on the 5th line,
    // the 6th under it; one of eight on the 93rd, the 94th).
    const lines = Array.from({ length: 40 }, (_, i) => `Note line ${String(i + 1)}`);
    const laid = layoutOf(
      'footnote',
      body('footnote', 120, { 39: [1] }),
      [note('footnote', 1, lines)],
      MODE15,
    );
    expect(lineOf(laid, 'Line 21.')).toMatchObject({ page: 0, x: 324 });
    expect(lineOf(laid, 'Line 40.')).toMatchObject({ page: 0, x: 324 });
    expect(lineOf(laid, 'Line 41.').page).toBe(1);
    expect(lineOf(laid, 'Note line 22').page).toBe(0);
  });

  it('cut a note under widow control where the longer piece fits, past a shorter one that does not', () => {
    // A widow-controlled note of eight lines on line 58: 29 lines a column
    // leave the separator and two rows. Three lines cannot be cut and stand
    // three rows; four stand two and two (Word for Mac: an eight-line note on
    // the 95th line, four on the page).
    const lines = Array.from({ length: 8 }, (_, i) => `Note line ${String(i + 1)}`);
    const widow = (id: number): string =>
      note('footnote', id, lines).replace(PPR, '<w:widowControl/>' + exact(400));
    const laid = layoutOf('footnote', body('footnote', 120, { 58: [1] }), [widow(1)], MODE15);
    expect(lineOf(laid, 'Line 29.')).toMatchObject({ page: 0, x: 72 });
    expect(lineOf(laid, 'Line 58.')).toMatchObject({ page: 0, x: 324 });
    expect(lineOf(laid, 'Note line 2')).toMatchObject({ page: 0, x: 72 });
    expect(lineOf(laid, 'Note line 3')).toMatchObject({ page: 0, x: 324 });
    expect(lineOf(laid, 'Note line 4')).toMatchObject({ page: 0, x: 324 });
    expect(lineOf(laid, 'Note line 5').page).toBe(1);
  });

  it('endnotes stand under the balanced columns, balanced in columns of their own', () => {
    // 30 lines stand 15 and 15; the separator across the page under them, the
    // twelve notes six and six, column 2 opened by no separator of its own.
    const ids = Array.from({ length: 12 }, (_, i) => i + 1);
    const laid = layoutOf(
      'endnote',
      body('endnote', 30, { 30: ids }),
      ids.map((id) => note('endnote', id, [`Note ${String(id)}.`])),
      MODE15,
    );
    expect(lineOf(laid, 'Line 15.')).toMatchObject({ page: 0, x: 72 });
    expect(lineOf(laid, 'Line 16.')).toMatchObject({ page: 0, x: 324 });
    const [first, seventh] = [lineOf(laid, 'Note 1.'), lineOf(laid, 'Note 7.')];
    expect(first).toMatchObject({ page: 0, x: 72 });
    expect(seventh).toMatchObject({ page: 0, x: 324 });
    expect(seventh.baselineY).toBeCloseTo(first.baselineY, 3);
    expect(first.baselineY).toBeGreaterThan(lineOf(laid, 'Line 15.').baselineY);
    expect(rulesOf(laid, 0)).toEqual([[72, 144]]);
  });

  it("endnotes going on open each page's first column under a rule its width, and even out on their last", () => {
    // Body 30 lines in two columns of 216 (15 and 15), the note's 200 under
    // them. The pages it goes on to set the continuation separator over the
    // first column only, a rule 216 long, taking none of its room (32 lines
    // of 20 in each column, the first's last 4 pt under the margin); the last
    // page's 40 lines stand 20 and 20 (Word for Mac: 51 and 51 lines of 12.65,
    // then the last 28 at 14 and 14).
    const text = Array.from({ length: 200 }, (_, i) => `Note line ${String(i + 1)}`);
    const laid = layoutOf(
      'endnote',
      body('endnote', 30, { 30: [1] }),
      [note('endnote', 1, text)],
      MODE15,
    );
    const at = (s: string): Placed => linesOf(laid).find((l) => l.text.endsWith(s))!;
    expect(rulesOf(laid, 1)).toEqual([[72, 216]]);
    const first = at('Note line 33');
    expect(first.page).toBe(1);
    expect(at('Note line 64').page).toBe(1);
    expect(at('Note line 65')).toMatchObject({ page: 1, x: 324 });
    expect(at('Note line 96').page).toBe(1);
    const last = laid.pages.length - 1;
    expect(at('Note line 161')).toMatchObject({ page: last, x: 72 });
    expect(at('Note line 181')).toMatchObject({ page: last, x: 324 });
    // The second column opens at the page's top, the first under the rule.
    expect(at('Note line 161').baselineY - at('Note line 181').baselineY).toBeCloseTo(12, 1);
  });

  it('give the columns over a note they cut the least height that holds its row, rows whole', () => {
    // Rows of four lines, the 38th referring to a note of 70: the columns stop
    // at five rows each, 20 and 20 lines, the 38th in the second's last row;
    // the band takes the rest (Word for Mac: 20 and 20 lines of 12.65).
    const text = Array.from({ length: 70 }, (_, i) => `Note line ${String(i + 1)}`);
    const laid = layoutOf(
      'footnote',
      rows('footnote', 1, 120, 4, { 38: [1] }),
      [note('footnote', 1, text)],
      MODE15,
    );
    const at = (s: string): Placed => linesOf(laid).find((l) => l.text.endsWith(s))!;
    expect(at('Line 20.')).toMatchObject({ page: 0 });
    expect(at('Line 21.')).toMatchObject({ page: 0 });
    expect(at('Line 21.').x - at('Line 1.').x).toBeCloseTo(252, 1);
    expect(at('Line 21.').baselineY).toBeCloseTo(at('Line 1.').baselineY, 1);
    expect(at('Line 40.').baselineY).toBeCloseTo(at('Line 20.').baselineY, 1);
    expect(at('Line 41.').page).toBe(1);
  });

  it('in mode 14 set the rest of a row broken under a note past the column the note fills', () => {
    // The row of lines 21–24 breaks under the 22nd, whose note of 60 lines
    // goes on: the second column is the note's from top to foot, so lines 23
    // and 24 open the next page (Word for Mac, mode 14, two columns).
    const text = Array.from({ length: 60 }, (_, i) => `Note line ${String(i + 1)}`);
    const laid = layoutOf(
      'footnote',
      rows('footnote', 1, 120, 4, { 22: [1] }),
      [note('footnote', 1, text)],
      { settings: mode(14) },
    );
    const at = (s: string): Placed => linesOf(laid).find((l) => l.text.startsWith(s))!;
    expect(at('Line 22.').page).toBe(0);
    expect(at('Line 23.')).toMatchObject({ page: 1 });
    expect(at('Line 23.').x).toBeCloseTo(at('Line 1.').x, 1);
    expect(linesOf(laid).filter((l) => l.page === 0 && l.text.startsWith('Line ')).length).toBe(22);
  });
});
