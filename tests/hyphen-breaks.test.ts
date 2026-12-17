// A line breaks just after a typed hyphen, as Word breaks it: F10-word-images.doc
// sets "неразрывный пробел; e-" at the end of a line and "mail@example.test" on
// the next, where the word went down whole. The rules are Word's, measured in
// Courier New probes (.git/wip-hyphen): after a hyphen or a dash, whatever
// follows but another of them; never after U+2011.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { Line } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { flowRenderOptions } from '@/core/converter/project';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = { regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')) };

const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;

/** The lines of each paragraph of `body`, laid out by `profile`. */
function lines(body: string, profile?: 'word'): Array<Line> {
  // The package writes its defaults, so that 'word' sets it no larger than
  // the default profile (10 pt against 11) and what fits one fits the other.
  const stylesXml = '<w:docDefaults><w:rPrDefault/><w:pPrDefault/></w:docDefaults>';
  const flow = Ream.parse(buildDocxFromBody(body, { stylesXml })).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    ...(profile ? { layoutProfile: profile } : {}),
  });
  return laid.pages.flatMap((page) =>
    page.commands
      .filter((c) => c.type === 'line')
      .map((c) => (c as unknown as { line: Line }).line),
  );
}

const text = (line: Line): string =>
  line.tokens.map((t) => (t.kind === 'text' ? t.text : '')).join('');

/**
 * A paragraph of `runs` whose lines are as wide as `fits` is set, and a point
 * more: what follows it on that line has to go down to the next.
 */
function paragraphFitting(fits: string, runs: ReadonlyArray<string>): string {
  const [probe] = lines(`<w:p>${run(fits)}</w:p>`);
  const width = probe!.tokens.reduce((sum, t) => sum + t.widthPt, 0);
  const right = Math.round((probe!.availableWidthPt - width - 1) * 20);
  return `<w:p><w:pPr><w:ind w:right="${right}"/></w:pPr>${runs.map(run).join('')}</w:p>`;
}

describe('a line breaks after a typed hyphen', () => {
  it('sets the part before the hyphen at the end of the line', () => {
    // `e-mail@x.test` fits a line of its own: only the end of this one is short of it.
    const body = paragraphFitting('aaaa aaaa aaaa e-', ['aaaa aaaa aaaa e-mail@x.test']);
    for (const profile of [undefined, 'word'] as const) {
      expect(lines(body, profile).map(text)).toEqual(['aaaa aaaa aaaa e-', 'mail@x.test']);
    }
  });

  it('breaks between digits and after a dash', () => {
    expect(lines(paragraphFitting('aaaa 12345-', ['aaaa 12345-67890'])).map(text)).toEqual([
      'aaaa 12345-',
      '67890',
    ]);
    expect(lines(paragraphFitting('aaaa e\u2014', ['aaaa e\u2014mail'])).map(text)).toEqual([
      'aaaa e\u2014',
      'mail',
    ]);
  });

  it('breaks after a hyphen that ends one run and before the run that follows', () => {
    const body = paragraphFitting('aaaa e-', ['aaaa e-', 'mail@example.test']);
    expect(lines(body).map(text)).toEqual(['aaaa e-', 'mail@example.test']);
  });

  it('breaks a run of hyphens after its last', () => {
    const body = paragraphFitting('aaaa e-', ['aaaa e--mail']);
    expect(lines(body).map(text)).toEqual(['aaaa', 'e--mail']);
  });

  it('never breaks after a non-breaking hyphen', () => {
    const body = paragraphFitting('aaaa aaaa aaaa e\u2011', ['aaaa aaaa aaaa e\u2011mail']);
    expect(lines(body).map(text)).toEqual(['aaaa aaaa aaaa', 'e\u2011mail']);
  });

  it('sets a word that stays on one line as the one word it is', () => {
    const [line] = lines(`<w:p>${run('aaaa e-mail@example.test')}</w:p>`);
    expect(line!.tokens.map((t) => (t.kind === 'text' ? t.text : ''))).toEqual([
      'aaaa',
      ' ',
      'e-mail@example.test',
    ]);
  });
});

describe('a word wider than every line', () => {
  it('is cut into pieces that fit the narrowest line of its paragraph', () => {
    // fdo81492.docx: a link in a bibliography whose hanging indent leaves the
    // first line 36pt wider than the rest. Cut to the first line, no piece fitted
    // any line after it, and the whole link spilt past the margin of the first.
    const link = `http://example.test/${'abcdefghij'.repeat(30)}`;
    const body = `<w:p><w:pPr><w:ind w:left="720" w:hanging="720"/></w:pPr>${run(`Source. ${link}`)}</w:p>`;
    const laid = lines(body);
    expect(laid.length).toBeGreaterThan(2);
    for (const line of laid) {
      const reach = line.tokens.reduce((sum, t) => sum + t.widthPt, 0);
      expect(reach).toBeLessThanOrEqual(line.availableWidthPt + 0.01);
    }
    expect(laid.map(text).join('')).toBe(`Source.${link}`);
  });
});
