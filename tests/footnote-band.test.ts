import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §17.11 — the footnote band as Word for Mac sets it (our probes in Word: the
// separator paragraphs and the carry-over of a note to the next page). Lines
// here are exact 20 pt, so the page's arithmetic holds whatever the font:
// a Letter page with 1-inch margins has 648 pt for the body and the band.

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const exact = (twips: number, before = 0, after = 0): string =>
  `<w:spacing w:before="${String(before)}" w:after="${String(after)}" w:line="${String(twips)}" w:lineRule="exact"/>`;
const LINE20 = exact(400);
const WOFF = '<w:widowControl w:val="0"/>';
const WON = '<w:widowControl/>';
const SUP = '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>';

const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (inner: string, pPr = WOFF + LINE20): string =>
  `<w:p><w:pPr>${pPr}</w:pPr>${inner}</w:p>`;
const ref = (id: number): string => `<w:r>${SUP}<w:footnoteReference w:id="${String(id)}"/></w:r>`;
const lines = (from: number, to: number, pPr?: string): string => {
  let s = '';
  for (let k = from; k <= to; k++) s += p(t(`Line ${String(k)}.`), pPr);
  return s;
};
/** A note of one paragraph whose lines are broken where `text` has several. */
const note = (id: number, text: ReadonlyArray<string>, pPr = WOFF + LINE20): string =>
  `<w:footnote w:id="${String(id)}">${p(
    `<w:r>${SUP}<w:footnoteRef/></w:r>${t(' ' + text[0]!)}${text
      .slice(1)
      .map((x) => `<w:r><w:br/><w:t xml:space="preserve">${x}</w:t></w:r>`)
      .join('')}`,
    pPr,
  )}</w:footnote>`;
const SEP = p('<w:r><w:separator/></w:r>', exact(240));
const CSEP = p('<w:r><w:continuationSeparator/></w:r>', exact(240));
const separators = (sep = SEP, csep = CSEP): string =>
  `<w:footnote w:type="separator" w:id="-1">${sep}</w:footnote>` +
  `<w:footnote w:type="continuationSeparator" w:id="0">${csep}</w:footnote>`;
/** §17.11.11 — Word takes the separators from footnotes.xml only when the settings name them. */
const NAMED = '<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>';

interface Laid {
  readonly pages: ReadonlyArray<{ readonly commands: ReadonlyArray<{ type: string }> }>;
}

/** `settingsXml` empty: no settings part at all. */
function layoutOf(body: string, footnotesXml: string, settingsXml = NAMED): Laid {
  const docx = buildDocxFromBody(body + SECT, { footnotesXml, settingsXml });
  const flow = Ream.parse(docx).flow;
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
}

function pageTexts(laid: Laid): Array<string> {
  return laid.pages.map((page) => {
    let out = '';
    for (const c of page.commands) {
      if (c.type !== 'line') continue;
      const line = (
        c as unknown as { line: { tokens: ReadonlyArray<{ kind: string; text?: string }> } }
      ).line;
      for (const tok of line.tokens) if (tok.kind === 'text') out += tok.text ?? '';
      out += '\n';
    }
    return out;
  });
}

function pageOf(laid: Laid, text: string): number {
  const at = pageTexts(laid).findIndex((page) => page.includes(text));
  expect(at, text).toBeGreaterThanOrEqual(0);
  return at;
}

/** The thin fills a page draws: the separator's rules (the probes draw no other). */
function rulesOf(
  laid: Laid,
  page: number,
): Array<{ x: number; y: number; width: number; height: number }> {
  return laid.pages[page]!.commands.filter(
    (c): c is { type: 'fill'; x: number; y: number; width: number; height: number } =>
      c.type === 'fill' && (c as unknown as { height: number }).height < 3,
  );
}

describe('the footnote band (§17.11) as Word sets it', () => {
  it("the separator is a paragraph: its spacing and line take the band's room", () => {
    // A separator of 20 pt before, a 20 pt line and 20 pt after: 60 pt. A
    // reference on line 29 (580 pt) leaves 68 pt, less than the separator and
    // its one-line note; the line moves on with its note. With the guessed
    // 10 pt of before, it stayed.
    const body = lines(1, 28) + p(t('Ref line 29') + ref(1)) + lines(30, 40);
    const sep = p('<w:r><w:separator/></w:r>', exact(400, 400, 400));
    const laid = layoutOf(body, separators(sep) + note(1, ['The note.']));
    expect(pageOf(laid, 'Line 28.')).toBe(0);
    expect(pageOf(laid, 'Ref line 29')).toBe(1);
    expect(pageOf(laid, 'The note.')).toBe(1);
  });

  it("the settings not naming the separators, Word's own is one plain line and the part's is not used", () => {
    // The same part, but no w:footnotePr in the settings: Word draws its
    // built-in separator, one single line of the default font, and line 29
    // and its note stand on page 1.
    const body = lines(1, 28) + p(t('Ref line 29') + ref(1)) + lines(30, 40);
    const sep = p('<w:r><w:separator/></w:r>', exact(400, 400, 400));
    const laid = layoutOf(body, separators(sep) + note(1, ['The note.']), '');
    expect(pageOf(laid, 'Ref line 29')).toBe(0);
    expect(pageOf(laid, 'The note.')).toBe(0);
    const [rule] = rulesOf(laid, 0);
    expect(rule?.width).toBeCloseTo(144, 1);
  });

  it('a table in a note takes its room in the band, as a line of text does', () => {
    const rows = 3;
    const row =
      '<w:tr><w:trPr><w:trHeight w:val="800" w:hRule="exact"/></w:trPr><w:tc><w:p/></w:tc></w:tr>';
    const tbl = `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${row.repeat(rows)}</w:tbl>`;
    const body = p(t('Ref') + ref(1));
    const plain = note(1, ['The note.']);
    const [bare] = rulesOf(layoutOf(body, separators() + plain), 0);
    const [ruled] = rulesOf(
      layoutOf(body, separators() + plain.replace('</w:footnote>', `${tbl}</w:footnote>`)),
      0,
    );
    expect(bare!.y - ruled!.y).toBeCloseTo(rows * 40, 0);
  });

  it("an empty separator paragraph draws no rule; the separator run's size sets the rule's weight", () => {
    const body = p(t('Ref') + ref(1));
    const empty = layoutOf(body, separators(p('', LINE20)) + note(1, ['The note.']));
    expect(pageOf(empty, 'The note.')).toBe(0);
    expect(rulesOf(empty, 0)).toEqual([]);
    // A 24 pt separator mark: Word's rule is 1.2 pt (a twentieth of the size).
    const big = layoutOf(
      body,
      separators(p('<w:r><w:rPr><w:sz w:val="48"/></w:rPr><w:separator/></w:r>', '')) +
        note(1, ['The note.']),
    );
    const [rule] = rulesOf(big, 0);
    expect(rule?.height).toBeCloseTo(1.2, 2);
    expect(rule?.width).toBeCloseTo(144, 1);
  });

  it('under a note of its own page, a line that fits stays and its note goes on under the continuation separator', () => {
    // Line 1's note opens the band: 12 + 20 pt. Line 30 ends at 600 pt, above
    // the band, but its note's 20 pt do not fit under it: Word keeps the line
    // and carries the note to page 2, under a rule the column's width.
    const body =
      p(t('Line 1') + ref(1)) + lines(2, 29) + p(t('Ref line 30') + ref(2)) + lines(31, 40);
    const laid = layoutOf(body, separators() + note(1, ['Early note.']) + note(2, ['Late note.']));
    expect(pageOf(laid, 'Ref line 30')).toBe(0);
    expect(pageOf(laid, 'Early note.')).toBe(0);
    expect(pageOf(laid, 'Late note.')).toBe(1);
    expect(rulesOf(laid, 0).map((r) => Math.round(r.width))).toEqual([144]);
    expect(rulesOf(laid, 1).map((r) => Math.round(r.width))).toEqual([468]);
  });

  it('in compatibility mode 15 the page a note goes on to opens with the separator, in 14 with the continuation separator', () => {
    // The same page, its settings naming a mode: Word 2013 on draws the short
    // rule over the note carried on, Word 2010 the continuation's (Word for
    // Mac, separators of their own text: "SEP" over the carried note in mode
    // 15, "CONT" in mode 14). Endnotes keep the continuation separator in both.
    const body =
      p(t('Line 1') + ref(1)) + lines(2, 29) + p(t('Ref line 30') + ref(2)) + lines(31, 40);
    const notes = separators() + note(1, ['Early note.']) + note(2, ['Late note.']);
    const compat = (n: number): string =>
      `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${String(n)}"/></w:compat>`;
    const m15 = layoutOf(body, notes, NAMED + compat(15));
    expect(pageOf(m15, 'Late note.')).toBe(1);
    expect(rulesOf(m15, 1).map((r) => Math.round(r.width))).toEqual([144]);
    const m14 = layoutOf(body, notes, NAMED + compat(14));
    expect(rulesOf(m14, 1).map((r) => Math.round(r.width))).toEqual([468]);
  });

  it('a separator with text before its mark draws its rule after the text', () => {
    // "SEP" before the separator mark: Word starts the 144 pt rule where the
    // text ends; "CONT" before the continuation's, its rule runs from there to
    // the margin.
    const body =
      p(t('Line 1') + ref(1)) + lines(2, 29) + p(t('Ref line 30') + ref(2)) + lines(31, 40);
    const sep = p(t('SEP') + '<w:r><w:separator/></w:r>', exact(240));
    const csep = p(t('CONT') + '<w:r><w:continuationSeparator/></w:r>', exact(240));
    const laid = layoutOf(body, separators(sep, csep) + note(1, ['Early.']) + note(2, ['Late.']));
    const [short] = rulesOf(laid, 0);
    expect(short!.x).toBeGreaterThan(80);
    expect(short!.width).toBeCloseTo(144, 1);
    const [long] = rulesOf(laid, 1);
    expect(long!.x).toBeGreaterThan(short!.x);
    expect(long!.x + long!.width).toBeCloseTo(540, 1);
  });

  it('a note that only starts under its line is split there, and the body ends with that line', () => {
    // An empty band: line 30 stays when the separator and the note's first
    // line fit under it (600 + 12 + 20 pt). The note's other two lines go on.
    // The 16 pt left under the line take none of the body: Word starts the
    // 4 pt lines after it on page 2.
    let fine = '';
    for (let k = 1; k <= 10; k++) fine += p(t(`fine${String(k)}`), WOFF + exact(80));
    const body = lines(1, 29) + p(t('Ref line 30') + ref(1)) + fine + p(t('End.'));
    const laid = layoutOf(
      body,
      separators() + note(1, ['Note line 1', 'Note line 2', 'Note line 3']),
    );
    expect(pageOf(laid, 'Ref line 30')).toBe(0);
    expect(pageOf(laid, 'Note line 1')).toBe(0);
    expect(pageOf(laid, 'Note line 2')).toBe(1);
    expect(pageOf(laid, 'Note line 3')).toBe(1);
    expect(pageOf(laid, 'fine1')).toBe(1);
    expect(rulesOf(laid, 1).map((r) => Math.round(r.width))).toEqual([468]);
  });

  it('under widow control a three-line note cannot split, and its line moves on with it', () => {
    const body = lines(1, 29) + p(t('Ref line 30') + ref(1)) + lines(31, 40);
    const laid = layoutOf(
      body,
      separators() + note(1, ['Note line 1', 'Note line 2', 'Note line 3'], WON + LINE20),
    );
    expect(pageOf(laid, 'Line 29.')).toBe(0);
    expect(pageOf(laid, 'Ref line 30')).toBe(1);
    expect(pageOf(laid, 'Note line 1')).toBe(1);
  });

  it('a note carried on that fills the next page leaves it to the note, and the text goes on under the rest', () => {
    // Line 20's note runs 60 lines: 11 fit under the body on page 1; page 2
    // is the note's from top to foot (its separator and 31 lines of 20), so
    // Line 21 does not stand over it but opens page 3, over the note's last
    // 18 lines (Word for Mac: a note of 120 lines carried from page 1 takes
    // all of page 2, in modes 14 and 15, and the text goes on on page 3).
    const text = Array.from({ length: 60 }, (_, i) => `Note line ${String(i + 1)}`);
    const body = lines(1, 19) + p(t('Line 20.') + ref(1)) + lines(21, 60);
    const laid = layoutOf(body, separators() + note(1, text));
    const notesOn = (page: number): number =>
      pageTexts(laid)
        [page]!.split('\n')
        .filter((l) => l.includes('Note line')).length;
    expect(pageOf(laid, 'Line 20.')).toBe(0);
    expect(notesOn(0)).toBe(11);
    expect(notesOn(1)).toBe(31);
    expect(pageTexts(laid)[1]).not.toContain('Line ');
    expect(pageOf(laid, 'Line 21.')).toBe(2);
    expect(pageOf(laid, 'Note line 60')).toBe(2);
  });

  it('a table row is a line: under a note of its page, it stays and its note goes on', () => {
    const cell = (inner: string): string =>
      `<w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr>${p(inner)}</w:tc>`;
    const rows = ['Row 29', 'Row 30', 'Row 31', 'Row 32'].map(
      (r) => `<w:tr>${cell(t(r) + (r === 'Row 30' ? ref(2) : ''))}</w:tr>`,
    );
    const tbl =
      '<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid>' +
      rows.join('') +
      '</w:tbl>';
    const body = p(t('Line 1') + ref(1)) + lines(2, 28) + tbl + p(t('After.'));
    const laid = layoutOf(body, separators() + note(1, ['Early note.']) + note(2, ['Row note.']));
    expect(pageOf(laid, 'Row 30')).toBe(0);
    expect(pageOf(laid, 'Row note.')).toBe(1);
    expect(pageOf(laid, 'Row 31')).toBe(1);
  });

  it('a row breaks under the line whose note goes on, as the body ends with it', () => {
    // A row of four lines, its second referring to a note of 30: under line
    // 22 the page holds the separator and 9 of them, so the note goes on and
    // the row breaks there, its last two lines opening page 2 (Word for Mac,
    // one column, modes 14 and 15: a four-line row breaks after the line).
    const cell = (inner: string): string =>
      `<w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr>${p(inner)}</w:tc>`;
    const brk = '<w:r><w:br/></w:r>';
    const row = `<w:tr>${cell(t('Line 21.') + brk + t('Line 22.') + ref(1) + brk + t('Line 23.') + brk + t('Line 24.'))}</w:tr>`;
    const tbl =
      '<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid>' +
      row +
      '</w:tbl>';
    const text = Array.from({ length: 30 }, (_, i) => `Note line ${String(i + 1)}`);
    const laid = layoutOf(lines(1, 20) + tbl + lines(25, 40), separators() + note(1, text));
    expect(pageOf(laid, 'Line 22.')).toBe(0);
    expect(pageOf(laid, 'Note line 9')).toBe(0);
    expect(pageOf(laid, 'Note line 10')).toBe(1);
    expect(pageOf(laid, 'Line 23.')).toBe(1);
  });

  describe('widow control under a line whose note goes on (§17.3.1.44)', () => {
    // A paragraph whose first line refers to a note of 40 lines, its lines
    // broken by w:br: Word for Mac, 120 one-line notes referred to on the
    // first of three lines (z8, z5) or of seven (zC), Arial 11, one column.
    const COMPAT = (n: number): string =>
      NAMED +
      `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${String(n)}"/></w:compat>`;
    const brk = (text: string): string =>
      `<w:r><w:br/><w:t xml:space="preserve">${text}</w:t></w:r>`;
    const held = (rest: ReadonlyArray<string>): string =>
      p(t('Ref A') + ref(1) + rest.map(brk).join(''), WON + LINE20);
    const notes =
      separators() +
      note(
        1,
        Array.from({ length: 40 }, (_, i) => `Note line ${String(i + 1)}`),
      );

    it('in mode 14 keeps a three-line paragraph on its page, the band giving up their room', () => {
      // Word: the three lines over 45 notes on page 1 (47 under the first
      // line alone, widow control off), where the body ends. Here 200 pt of
      // lines and 60 of the paragraph leave 388: the separator and 18 lines.
      const laid = layoutOf(
        lines(1, 10) + held(['second', 'third']) + lines(14, 30),
        notes,
        COMPAT(14),
      );
      expect(pageOf(laid, 'Ref A')).toBe(0);
      expect(pageOf(laid, 'third')).toBe(0);
      expect(pageOf(laid, 'Note line 18')).toBe(0);
      expect(pageOf(laid, 'Note line 19')).toBe(1);
      expect(pageOf(laid, 'Line 14.')).toBe(1);
    });

    it('keeps two lines where more follow, and the rest goes on', () => {
      const rest = ['second', 'third', 'fourth', 'fifth', 'sixth', 'seventh'];
      const laid = layoutOf(lines(1, 10) + held(rest) + lines(14, 30), notes, COMPAT(14));
      expect(pageOf(laid, 'second')).toBe(0);
      expect(pageOf(laid, 'Note line 19')).toBe(0);
      expect(pageOf(laid, 'third')).toBe(1);
    });

    it('in mode 15 moves the paragraph on, and keeps its three lines where it opens the page', () => {
      // Word: the paragraph opens page 2, its three lines over the notes.
      const laid = layoutOf(
        lines(1, 10) + held(['second', 'third']) + lines(14, 30),
        notes,
        COMPAT(15),
      );
      expect(pageOf(laid, 'Line 10.')).toBe(0);
      expect(pageOf(laid, 'Ref A')).toBe(1);
      expect(pageOf(laid, 'third')).toBe(1);
      expect(pageOf(laid, 'Note line 28')).toBe(1);
      expect(pageOf(laid, 'Note line 29')).toBe(2);
    });
  });

  describe('in compatibility mode 15, a line whose notes cannot all begin on its page', () => {
    // Word for Mac, one-line notes, Arial 11, one column (zA, zE): the line
    // stands on a page only if every note it brings begins there after what
    // the band holds, unless the page holds nothing yet. In mode 14 a line
    // keeps its page while its first note begins there.
    const COMPAT15 =
      NAMED +
      '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>';
    const refs = (from: number, n: number): string =>
      Array.from({ length: n }, (_, i) => ref(from + i)).join('');
    const notes = (n: number): string =>
      separators() +
      Array.from({ length: n }, (_, i) => note(i + 1, [`Note ${String(i + 1)}.`])).join('');

    it('goes on to the next page, where all of them stand', () => {
      // Under ten lines (200 pt) and its own, the band has 428 pt: the
      // separator and 20 of its 30 notes. Word moves it on; page 2 holds the
      // line and the separator and all 30 (632 pt).
      const laid = layoutOf(lines(1, 10) + p(t('Ref A') + refs(1, 30)), notes(30), COMPAT15);
      expect(pageOf(laid, 'Line 10.')).toBe(0);
      expect(pageOf(laid, 'Ref A')).toBe(1);
      expect(pageOf(laid, 'Note 1.')).toBe(1);
      expect(pageOf(laid, 'Note 30.')).toBe(1);
      const old = layoutOf(lines(1, 10) + p(t('Ref A') + refs(1, 30)), notes(30), NAMED);
      expect(pageOf(old, 'Ref A')).toBe(0);
    });

    it('goes on under a line whose notes stand there already', () => {
      // Two lines of 15 notes each under ten lines: the first line's take 312
      // pt of the band, and the second's 300 more do not fit.
      const laid = layoutOf(
        lines(1, 10) + p(t('Ref A') + refs(1, 15)) + p(t('Ref B') + refs(16, 15)),
        notes(30),
        COMPAT15,
      );
      expect(pageOf(laid, 'Ref A')).toBe(0);
      expect(pageOf(laid, 'Note 15.')).toBe(0);
      expect(pageOf(laid, 'Ref B')).toBe(1);
      expect(pageOf(laid, 'Note 16.')).toBe(1);
    });

    it('stands where the page holds nothing yet, and the next one goes on past the notes carried', () => {
      // 40 notes: no page holds them all. The line opens page 2 over 30 of
      // them; page 3 opens with the other 10 (212 pt) and the next line's 25
      // do not fit under them: it goes on to page 4.
      const laid = layoutOf(
        lines(1, 2) + p(t('Ref A') + refs(1, 40)) + p(t('Ref B') + refs(41, 25)) + lines(3, 4),
        notes(65),
        COMPAT15,
      );
      expect(pageOf(laid, 'Line 2.')).toBe(0);
      expect(pageOf(laid, 'Ref A')).toBe(1);
      expect(pageOf(laid, 'Note 30.')).toBe(1);
      expect(pageOf(laid, 'Note 31.')).toBe(2);
      expect(pageOf(laid, 'Note 40.')).toBe(2);
      expect(pageOf(laid, 'Ref B')).toBe(3);
      expect(pageOf(laid, 'Note 41.')).toBe(3);
      expect(pageTexts(laid)[2]).not.toContain('Line');
    });
  });
});

describe('the notes of a band, one under another, in Word', () => {
  // Our probes two and au in modes 14 and 15: where the rule stands over notes
  // of a line of 20 pt each, by their space before and after in points.
  const over = (...notes: ReadonlyArray<readonly [before: number, after: number]>): number =>
    rulesOf(
      layoutOf(
        notes.map((_, i) => p(t('Ref.') + ref(i + 1))).join(''),
        separators() +
          notes
            .map(([before, after], i) =>
              note(i + 1, ['The note.'], WOFF + exact(400, before * 20, after * 20)),
            )
            .join(''),
      ),
      0,
    )[0]!.y;

  it('are parted by the larger of the space after and the space before', () => {
    const bare = over([0, 0], [0, 0]);
    expect(bare - over([0, 10], [0, 0])).toBeCloseTo(10, 5);
    expect(bare - over([0, 10], [20, 0])).toBeCloseTo(20, 5);
    expect(bare - over([0, 20], [10, 0])).toBeCloseTo(20, 5);
    // …each two on their own: a third note's line, 10 pt and 20.
    expect(bare - over([0, 10], [10, 10], [20, 0])).toBeCloseTo(20 + 30, 5);
  });

  it('keep the space after the last of them', () => {
    expect(over([0, 0]) - over([0, 20])).toBeCloseTo(20, 5);
    expect(over([0, 0], [0, 0]) - over([0, 0], [0, 20])).toBeCloseTo(20, 5);
  });

  it('are bare where they hold no number of their own, but in LibreOffice', () => {
    const own = `<w:footnote w:id="1">${p(t('Bare.'))}</w:footnote>`;
    const docx = buildDocxFromBody(p(t('Text') + ref(1)) + SECT, { footnotesXml: own });
    const { flow } = Ream.parse(docx);
    const noteIn = (layoutProfile: 'word' | 'ream' | 'libreoffice'): string =>
      pageTexts(
        layoutStyledDocument(flow.body, {
          registry: FontRegistry.fromBytes(FONTS),
          ...flowRenderOptions(flow),
          layoutProfile,
        }),
      )[0]!
        .split('\n')
        .find((line) => line.includes('Bare.'))!;
    expect(noteIn('word')).toBe('Bare.');
    expect(noteIn('ream')).toBe('Bare.');
    expect(noteIn('libreoffice')).toBe('1 Bare.');
  });
});

describe('the line over the notes under the libreoffice profile', () => {
  const normal = (halfPoints: number, pPr = ''): string =>
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>' +
    `<w:pPr>${pPr}</w:pPr><w:rPr><w:sz w:val="${String(halfPoints)}"/></w:rPr></w:style>`;
  const endnote = `<w:endnote w:id="1">${p(`<w:r><w:endnoteRef/></w:r>${t(' End.')}`)}</w:endnote>`;
  const ENDNOTE_REF = '<w:r><w:endnoteReference w:id="1"/></w:r>';
  const laidOut = (body: string, options: Parameters<typeof buildDocxFromBody>[1]): Laid => {
    const flow = Ream.parse(buildDocxFromBody(body + SECT, options)).flow;
    return layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(flow),
      layoutProfile: 'libreoffice',
    });
  };
  // Where the rule over an endnote stands, under two lines of 20 pt.
  const endRule = (stylesXml: string, separator?: string): { y: number; height: number } => {
    const [rule] = rulesOf(
      laidOut(lines(1, 1) + p(t('Ref.') + ENDNOTE_REF), {
        stylesXml,
        endnotesXml:
          (separator === undefined
            ? ''
            : `<w:endnote w:type="separator" w:id="0">${separator}</w:endnote>`) + endnote,
        ...(separator === undefined
          ? {}
          : { settingsXml: '<w:endnotePr><w:endnote w:id="0"/></w:endnotePr>' }),
      }),
      0,
    );
    return rule!;
  };

  it('is a line of the default paragraph style, whatever the separator’s own paragraph asks for', () => {
    const plain = endRule(normal(20));
    expect(plain.height).toBeCloseTo(0.5, 5);
    const own = p('<w:r><w:separator/></w:r>', exact(800, 480, 480));
    expect(endRule(normal(20), own).y).toBeCloseTo(plain.y, 5);
    // Nor Normal's own spacing: only its font.
    expect(endRule(normal(20, exact(800, 480, 480))).y).toBeCloseTo(plain.y, 5);
    // The rule stands three fifths down a line of it: at 20 pt twice as far
    // under the text as at 10 pt.
    const down = (r: { y: number }): number => r.y - (72 + 40);
    expect(down(endRule(normal(40))) / down(plain)).toBeCloseTo(2, 2);
  });

  // Where the rule stands over notes of a line each, by their space before and
  // after in points, one line of the body referring to each.
  const over = (...notes: ReadonlyArray<readonly [before: number, after: number]>): number =>
    rulesOf(
      laidOut(notes.map((_, i) => p(t('Ref.') + ref(i + 1))).join(''), {
        stylesXml: normal(20),
        footnotesXml: notes
          .map(([before, after], i) =>
            note(i + 1, ['The note.'], WOFF + exact(400, before * 20, after * 20)),
          )
          .join(''),
      }),
      0,
    )[0]!.y;

  it('leaves no space after the last footnote of a page', () => {
    expect(over([0, 20])).toBeCloseTo(over([0, 0]), 5);
    expect(over([0, 0], [0, 20])).toBeCloseTo(over([0, 0], [0, 0]), 5);
  });

  it('keeps the larger of the two spaces between footnotes', () => {
    const bare = over([0, 0], [0, 0]);
    expect(bare - over([0, 10], [0, 0])).toBeCloseTo(10, 5);
    expect(bare - over([0, 0], [20, 0])).toBeCloseTo(20, 5);
    expect(bare - over([0, 10], [20, 30])).toBeCloseTo(20, 5);
    expect(bare - over([0, 20], [10, 0])).toBeCloseTo(20, 5);
  });

  it('gives the body the room the last footnote’s space would take', () => {
    // 648 pt hold a rule's line, two notes of 20 pt and thirty lines of 19.
    const small = WOFF + exact(380);
    const body = p(t('A.') + ref(1), small) + p(t('B.') + ref(2), small) + lines(3, 30, small);
    const pages = (after: number): number =>
      laidOut(body, {
        stylesXml: normal(20),
        footnotesXml: note(1, ['One.']) + note(2, ['Two.'], WOFF + exact(400, 0, after * 20)),
      }).pages.length;
    expect(pages(0)).toBe(1);
    expect(pages(40)).toBe(1);
  });
});
