import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

// §17.11 — the endnotes after the body as Word for Mac sets them (our probes in
// Word): the separator is a paragraph flowing on from the body's last one, kept
// with the first note, and each page the notes go on to opens with the
// continuation separator. Lines here are exact 20 pt, so the page's arithmetic
// holds whatever the font: a Letter page with 1-inch margins has 648 pt.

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
const SUP = '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>';

const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (inner: string, pPr = WOFF + LINE20): string =>
  `<w:p><w:pPr>${pPr}</w:pPr>${inner}</w:p>`;
const ref = (id: number): string => `<w:r>${SUP}<w:endnoteReference w:id="${String(id)}"/></w:r>`;
/** Body lines 1..n, the last holding the reference to endnote 1. */
const body = (n: number): string => {
  let s = '';
  for (let k = 1; k < n; k++) s += p(t(`Line ${String(k)}.`));
  return s + p(t(`Ref line ${String(n)}`) + ref(1));
};
/** Endnote 1, one paragraph whose lines are broken where `text` has several. */
const note = (text: ReadonlyArray<string>): string =>
  `<w:endnote w:id="1">${p(
    `<w:r>${SUP}<w:endnoteRef/></w:r>${t(' ' + text[0]!)}${text
      .slice(1)
      .map((x) => `<w:r><w:br/><w:t xml:space="preserve">${x}</w:t></w:r>`)
      .join('')}`,
  )}</w:endnote>`;
const SEP = p('<w:r><w:separator/></w:r>', exact(240));
const CSEP = p('<w:r><w:continuationSeparator/></w:r>', exact(240));
const separators = (sep = SEP, csep = CSEP): string =>
  `<w:endnote w:type="separator" w:id="-1">${sep}</w:endnote>` +
  `<w:endnote w:type="continuationSeparator" w:id="0">${csep}</w:endnote>`;
/** §17.11.4 — Word takes the separators from endnotes.xml only when the settings name them. */
const NAMED = '<w:endnotePr><w:endnote w:id="-1"/><w:endnote w:id="0"/></w:endnotePr>';
const compat = (n: number): string =>
  `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${String(n)}"/></w:compat>`;

interface Command {
  readonly type: string;
}
interface Laid {
  readonly pages: ReadonlyArray<{ readonly commands: ReadonlyArray<Command> }>;
}

/** `settingsXml` empty: no settings part at all. */
function layoutOf(bodyXml: string, endnotesXml: string, settingsXml = NAMED): Laid {
  const docx = buildDocxFromBody(bodyXml + SECT, { endnotesXml, settingsXml });
  const flow = Ream.parse(docx).flow;
  return layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
}

/** Whether the font the document embeds holds a glyph for each of `chars`. */
function embeds(laid: Laid, chars: string): boolean {
  const { fontResources } = laid as unknown as {
    fontResources: ReadonlyMap<
      string,
      {
        parsed: { glyphForCodepoint: (cp: number) => number };
        gids: ReadonlySet<number>;
      }
    >;
  };
  return [...chars].every((ch) =>
    [...fontResources.values()].some((res) => {
      const gid = res.parsed.glyphForCodepoint(ch.codePointAt(0)!);
      return gid > 0 && res.gids.has(gid);
    }),
  );
}

/** The page and baseline of the line that holds `text`. */
function lineOf(laid: Laid, text: string): { page: number; baselineY: number } {
  for (const [page, { commands }] of laid.pages.entries()) {
    for (const c of commands) {
      if (c.type !== 'line') continue;
      const line = c as unknown as {
        line: { tokens: ReadonlyArray<{ kind: string; text?: string }> };
        baselineY: number;
      };
      const joined = line.line.tokens.map((tok) => (tok.kind === 'text' ? tok.text : '')).join('');
      if (joined.includes(text)) return { page, baselineY: line.baselineY };
    }
  }
  throw new Error(`no line holds ${text}`);
}

/** The thin fills a page draws: the separators' rules (the probes draw no other). */
function rulesOf(laid: Laid, page: number): Array<{ width: number; height: number }> {
  return laid.pages[page]!.commands.filter(
    (c): c is { type: 'fill'; width: number; height: number } =>
      c.type === 'fill' && (c as unknown as { height: number }).height < 3,
  );
}

describe('the endnotes after the body (§17.11) as Word sets them', () => {
  it("the separator is a paragraph flowing on from the body's last: its spacing and line take the room", () => {
    // 10 pt before, an exact 30 pt line, 5 pt after: the note's line stands
    // 20 + 45 pt below the body's last. The guessed rule took 14.75.
    const sep = p('<w:r><w:separator/></w:r>', exact(600, 200, 100));
    const laid = layoutOf(body(3), separators(sep) + note(['The note.']));
    const last = lineOf(laid, 'Ref line 3');
    const first = lineOf(laid, 'The note.');
    expect(first.page).toBe(last.page);
    expect(first.baselineY - last.baselineY).toBeCloseTo(65, 1);
  });

  it("the settings not naming the separators, Word's own is one plain line and the part's spacing is not used", () => {
    const spaced = p('<w:r><w:separator/></w:r>', exact(600, 200, 100));
    const gap = (laid: Laid): number =>
      lineOf(laid, 'The note.').baselineY - lineOf(laid, 'Ref line 3').baselineY;
    const own = gap(layoutOf(body(3), separators(spaced) + note(['The note.']), ''));
    const plain = gap(
      layoutOf(
        body(3),
        separators(p('<w:r><w:separator/></w:r>', '<w:spacing w:before="0" w:after="0"/>')) +
          note(['The note.']),
      ),
    );
    expect(own).toBeCloseTo(plain, 1);
    expect(own).toBeLessThan(65);
  });

  it('an empty separator paragraph draws no rule; the rule weighs a twentieth of its size on a 0.24 pt grid', () => {
    const empty = layoutOf(body(3), separators(p('')) + note(['The note.']));
    expect(rulesOf(empty, 0)).toEqual([]);
    // Word: 0.48 pt at 11 pt, 1.2 pt at 24 pt.
    const at = (sz: number): number | undefined =>
      rulesOf(
        layoutOf(
          body(3),
          separators(
            p(`<w:r><w:rPr><w:sz w:val="${String(sz)}"/></w:rPr><w:separator/></w:r>`, ''),
          ) + note(['The note.']),
        ),
        0,
      )[0]?.height;
    expect(at(22)).toBeCloseTo(0.48, 2);
    expect(at(48)).toBeCloseTo(1.2, 2);
  });

  it("a separator's text prints, its glyphs in the embedded font even where nothing else draws them", () => {
    // "QZ" stands nowhere else in the document, so only the separators can ask
    // for them: a subset built without them drew the text blank.
    const sep = p('<w:r><w:separator/></w:r>') + p(t('QZ'));
    const laid = layoutOf(body(3), separators(sep) + note(['The note.']));
    const text = lineOf(laid, 'QZ');
    expect(text.page).toBe(0);
    expect(text.baselineY).toBeGreaterThan(lineOf(laid, 'Ref line 3').baselineY);
    expect(text.baselineY).toBeLessThan(lineOf(laid, 'The note.').baselineY);
    expect(embeds(laid, 'QZ')).toBe(true);
  });

  it('notes that run past the page go on line by line under the continuation separator', () => {
    // 28 lines (560 pt), the separator (12 pt): three of the note's six lines
    // fit under it; the other three open page 2 under a rule the column's width.
    const lines = ['Note line 1', 'Note line 2', 'Note line 3', 'Note line 4', 'Note line 5'];
    const laid = layoutOf(body(28), separators() + note([...lines, 'Note line 6']));
    expect(lineOf(laid, 'Note line 3').page).toBe(0);
    expect(lineOf(laid, 'Note line 4').page).toBe(1);
    expect(rulesOf(laid, 0).map((r) => Math.round(r.width))).toEqual([144]);
    expect(rulesOf(laid, 1).map((r) => Math.round(r.width))).toEqual([468]);
    // The continuation separator's 12 pt stand above the note's first line
    // there, as page 1's first line stands at the top.
    expect(lineOf(laid, 'Note line 4').baselineY - lineOf(laid, 'Line 1.').baselineY).toBeCloseTo(
      12,
      1,
    );
  });

  it('in compatibility mode 15 the continuation separator takes no room: its page holds a line more, the last under the margin', () => {
    // Three of the note's 40 lines fit on page 1 (as above). Word 2010 (mode
    // 14) gives page 2 the separator's 12 pt and 31 lines of 20; Word 2013 on
    // gives the lines the page's whole 648, 32 of them, the last ending 4 pt
    // under the margin (Word for Mac: 51 lines of 12.65 where mode 14 sets 50,
    // and 51 under a separator 30 pt tall).
    const text = Array.from({ length: 40 }, (_, i) => `Note line ${String(i + 1)}`);
    const m15 = layoutOf(body(28), separators() + note(text), NAMED + compat(15));
    expect(lineOf(m15, 'Note line 4').page).toBe(1);
    expect(lineOf(m15, 'Note line 35').page).toBe(1);
    expect(lineOf(m15, 'Note line 36').page).toBe(2);
    const m14 = layoutOf(body(28), separators() + note(text), NAMED + compat(14));
    expect(lineOf(m14, 'Note line 34').page).toBe(1);
    expect(lineOf(m14, 'Note line 35').page).toBe(2);
  });

  it("in compatibility mode 15 the continuation separator's space before is dropped at the top of the page", () => {
    // 24 pt before it: Word 2010 keeps them over the rule, Word 2013 on sets
    // the rule and the note's first line where they stand without (Word for
    // Mac: the rule at 79.44 with 24 pt before and without, 103.44 in mode 14).
    const csep = p('<w:r><w:continuationSeparator/></w:r>', exact(240, 480));
    const notes =
      separators(SEP, csep) + note(['Note line 1', 'Note line 2', 'Note line 3', 'Note line 4']);
    const lift = (laid: Laid): number =>
      lineOf(laid, 'Note line 4').baselineY - lineOf(laid, 'Line 1.').baselineY;
    expect(lift(layoutOf(body(28), notes, NAMED + compat(15)))).toBeCloseTo(12, 1);
    expect(lift(layoutOf(body(28), notes, NAMED + compat(14)))).toBeCloseTo(36, 1);
  });

  it('a separator with no room for a line of the note under it goes on with the note', () => {
    // 31 lines (620 pt) leave 28: the separator's 12 fit, the note's 20 do not.
    // Word opens page 2 with the separator, its short rule, and the note.
    const laid = layoutOf(body(31), separators() + note(['The note.']));
    expect(lineOf(laid, 'Ref line 31').page).toBe(0);
    expect(lineOf(laid, 'The note.').page).toBe(1);
    expect(rulesOf(laid, 0)).toEqual([]);
    expect(rulesOf(laid, 1).map((r) => Math.round(r.width))).toEqual([144]);
  });
});

describe('a run of reference marks no line can hold', () => {
  const roman = (n: number): string => {
    const steps: ReadonlyArray<[number, string]> = [
      [50, 'l'],
      [40, 'xl'],
      [10, 'x'],
      [9, 'ix'],
      [5, 'v'],
      [4, 'iv'],
      [1, 'i'],
    ];
    let out = '';
    for (const [value, numeral] of steps) {
      while (n >= value) {
        out += numeral;
        n -= value;
      }
    }
    return out;
  };

  it('goes to a line of its own with the word it is glued to, and breaks between the marks', () => {
    // Word for Mac (e22): "Line" stands alone, then "30." and the marks to
    // xlvii fill the next line and xlviii to lxxx the one after, inside the
    // margin; a mark is never cut. We ran all 80 on one line past the margin.
    const ids = Array.from({ length: 80 }, (_, i) => i + 1);
    const notes = ids
      .map((id) => `<w:endnote w:id="${String(id)}">${p(t(`Note ${String(id)}.`))}</w:endnote>`)
      .join('');
    const para = `<w:p><w:pPr>${WOFF}</w:pPr>${t('Line 30.')}${ids.map(ref).join('')}</w:p>`;
    const laid = layoutOf(para, separators() + notes);
    type Tok = { kind: string; text?: string; widthPt: number };
    const lines = laid.pages[0]!.commands.filter((c) => c.type === 'line').map(
      (c) => (c as unknown as { line: { tokens: ReadonlyArray<Tok> } }).line.tokens,
    );
    const texts = (tokens: ReadonlyArray<Tok>): Array<string> =>
      tokens.filter((tok) => tok.kind === 'text').map((tok) => tok.text!);
    expect(texts(lines[0]!).join('').trim()).toBe('Line');
    expect(texts(lines[1]!).join('')).toMatch(/^30\./u);
    const marks = lines.slice(1).filter((tokens) => !texts(tokens).join('').includes('Note'));
    expect(marks.length).toBeGreaterThan(1);
    for (const tokens of marks) {
      expect(tokens.reduce((sum, tok) => sum + tok.widthPt, 0)).toBeLessThanOrEqual(468.01);
    }
    expect(marks.flatMap(texts).join('')).toBe('30.' + ids.map(roman).join(''));
    expect(marks.flatMap(texts).filter((x) => /^[ivxl]+$/u.test(x))).toEqual(ids.map(roman));
  });
});
