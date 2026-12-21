// LibreOffice sets each character of a Word document by its own script, not
// by its run's w:rtl or w:cs: a Latin letter in the run's w:b, w:i and w:sz
// and its ascii face, an Arabic one in its w:bCs, w:iCs and w:szCs and its cs
// face, an East Asian one in its w:b, w:i, w:sz and eastAsia face. A weak
// character (a blank, a dash, a quote) takes the type before it, and a
// right-to-left bidi level makes what stands there complex. An empty
// paragraph's mark has no character to take a script from: it is Latin. Read
// from LibreOffice 26.8's PDFs of our probes cs1, csm1 and loscript1 to
// loscript4 (21.12) and from its i18nutil source (scriptclass.cxx,
// scriptchangescanner.cxx).
import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { LayoutProfile } from '@/layout/styled-layout';
import type { TextLineItem } from '@/layout/page-doc';
import type { FlowDoc } from '@/core/ir/flow';
import { flowAsTypeset, flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { fontSlotOf, libreOfficeScriptClass } from '@/core/fonts/scripts';
import { resolveMarkProperties } from '@/core/style-cascade';
import { layoutStyledDocument } from '@/layout/styled-layout';

const here = dirname(fileURLToPath(import.meta.url));
const ARIMO = FontRegistry.fromBytes({
  regular: new Uint8Array(readFileSync(resolve(here, 'fixtures/fonts/Arimo-Regular.ttf'))),
});

/**
 * Each visible character of the document, in logical order, as
 * "char:size[b][i]": its size, and whether it is bold or italic.
 */
const setAs = (body: string, profile: LayoutProfile): string => {
  const flow = flowAsTypeset(Ream.parse(buildDocxFromBody(body)).flow, profile);
  return layoutStyledDocument(flow.body, {
    registry: ARIMO,
    ...flowRenderOptions(flow),
    layoutProfile: profile,
  })
    .pages.flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
    .flatMap(({ line }) => line.tokens)
    .flatMap((tok) => {
      if (tok.kind !== 'text') return [];
      const r = tok.resolvedRun;
      const cut = (r.bold ? 'b' : '') + (r.italic ? 'i' : '');
      return [...tok.text].map((ch) => `${ch === ' ' ? '_' : ch}:${r.fontSizePt}${cut}`);
    })
    .join(' ');
};

/** A run of Courier New, Arial for complex script, at w:sz 10 pt and w:szCs 18 pt. */
const run = (text: string, extra = ''): string =>
  '<w:r><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Arial"/>' +
  `${extra}<w:sz w:val="20"/><w:szCs w:val="36"/></w:rPr>` +
  `<w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (bidi: boolean, ...runs: ReadonlyArray<string>): string =>
  `<w:p>${bidi ? '<w:pPr><w:bidi/></w:pPr>' : ''}${runs.join('')}</w:p>`;
const RTL = '<w:rtl/><w:lang w:val="en-US" w:bidi="ar-SA"/>';

describe("LibreOffice's script class of a character", () => {
  it('reads the classes of its block table and of the Unicode scripts', () => {
    const of = (text: string): string =>
      [...text].map((ch) => libreOfficeScriptClass(ch.codePointAt(0)!)[0]).join('');
    // Basic Latin is Latin whole, its digits and signs too; the blank weak.
    expect(of('a1.( ')).toBe('llllw');
    expect(of(' ²é×')).toBe('wwll');
    expect(of('αЖԱ')).toBe('lll');
    expect(of('عשก१١')).toBe('ccccc');
    expect(of('漢あ。１한')).toBe('aaaaa');
    expect(of('—“€⅓́')).toBe('wwwww');
    expect(of('ﬁﭐﻼ')).toBe('lcc');
    expect(of('😀')).toBe('ww');
  });

  it('gives the slot LibreOffice sets a character in: no hAnsi, Arabic in cs', () => {
    const slot = (ch: string, profile: 'word' | 'libreoffice') =>
      fontSlotOf(ch.codePointAt(0)!, false, false, undefined, profile);
    expect(['Ж', 'ع', '漢', 'a'].map((ch) => slot(ch, 'libreoffice'))).toEqual([
      'ascii',
      'cs',
      'eastAsia',
      'ascii',
    ]);
    expect(['Ж', 'ع', '漢', 'a'].map((ch) => slot(ch, 'word'))).toEqual([
      'hAnsi',
      'ascii',
      'eastAsia',
      'ascii',
    ]);
  });
});

describe("a Word document's characters under 'libreoffice'", () => {
  it('sets the digits and the blank after Arabic at w:szCs, those before it at w:sz', () => {
    const body = para(false, run('عربي 123')) + para(false, run('123 عربي'));
    expect(setAs(body, 'libreoffice')).toBe(
      'ع:18 ر:18 ب:18 ي:18 _:18 1:18 2:18 3:18 1:10 2:10 3:10 _:10 ع:18 ر:18 ب:18 ي:18',
    );
    // Word sets a run marked neither by its w:sz whole.
    expect(setAs(body, 'word')).toBe(
      'ع:10 ر:10 ب:10 ي:10 _:10 1:10 2:10 3:10 1:10 2:10 3:10 _:10 ع:10 ر:10 ب:10 ي:10',
    );
  });

  it('sets a full stop after Arabic at w:sz, but in a right-to-left paragraph at w:szCs', () => {
    expect(setAs(para(false, run('عرب. ab')), 'libreoffice')).toBe(
      'ع:18 ر:18 ب:18 .:10 _:10 a:10 b:10',
    );
    expect(setAs(para(true, run('ab.')), 'libreoffice')).toBe('a:10 b:10 .:18');
  });

  it("sets a w:rtl run's Latin letters bold and at w:sz by its w:b, its Arabic by w:bCs", () => {
    const body = para(false, run('ab عرب', `<w:b/>${RTL}`));
    expect(setAs(body, 'libreoffice')).toBe('a:10b b:10b _:10b ع:18 ر:18 ب:18');
    // Word sets the whole of a w:rtl run by its w:bCs and w:szCs.
    expect(setAs(body, 'word')).toBe('a:18 b:18 _:18 ع:18 ر:18 ب:18');
  });

  it("sets an unmarked run's Arabic by its w:bCs and w:iCs", () => {
    const body = para(false, run('ab عرب', '<w:bCs/><w:i/>'));
    expect(setAs(body, 'libreoffice')).toBe('a:10i b:10i _:10i ع:18b ر:18b ب:18b');
  });

  it('sets a blank at the start of a paragraph by the first letter after it', () => {
    expect(setAs(para(false, run(' عرب')), 'libreoffice')).toBe('_:18 ع:18 ر:18 ب:18');
    expect(setAs(para(false, run('— ab')), 'libreoffice')).toBe('—:10 _:10 a:10 b:10');
  });

  it('sets the weak characters of a run hinted cs or eastAsia by the hint', () => {
    const hinted = (hint: string): string =>
      run(' “x”', '').replace('<w:rFonts ', `<w:rFonts w:hint="${hint}" `);
    const types = (body: string): string => {
      const flow = flowAsTypeset(Ream.parse(buildDocxFromBody(body)).flow, 'libreoffice');
      return layoutStyledDocument(flow.body, {
        registry: ARIMO,
        ...flowRenderOptions(flow),
        layoutProfile: 'libreoffice',
      })
        .pages.flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
        .flatMap(({ line }) => line.tokens)
        .flatMap((tok) =>
          tok.kind === 'text'
            ? [...tok.text].map(
                (ch) => `${ch === ' ' ? '_' : ch}${tok.resolvedRun.scriptType?.[0]}`,
              )
            : [],
        )
        .join('');
    };
    expect(types(para(false, run('ab'), hinted('eastAsia')))).toBe('albl_a“axl”a');
    expect(types(para(false, run('ab'), hinted('cs')))).toBe('albl_c“cxl”c');
    expect(types(para(false, run('ab'), hinted('default')))).toBe('albl_l“lxl”l');
  });

  it('leaves the profiles other than LibreOffice’s as they were', () => {
    const body = para(false, run('ab عرب 12', RTL));
    expect(setAs(body, 'ream')).toBe(setAs(body, 'word'));
  });
});

describe("an empty paragraph's mark under 'libreoffice'", () => {
  /** An empty paragraph of a bold mark at w:sz 7 and w:szCs 24, then "x". */
  const empty = (mark: string, bidi = false): FlowDoc =>
    Ream.parse(
      buildDocxFromBody(
        `<w:p><w:pPr>${bidi ? '<w:bidi/>' : ''}<w:rPr><w:b/><w:sz w:val="14"/>` +
          `<w:szCs w:val="48"/>${mark}</w:rPr></w:pPr></w:p>` +
          '<w:p><w:r><w:t>x</w:t></w:r></w:p>',
      ),
    ).flow;
  const MARKS = [empty('<w:rtl/>'), empty('<w:cs/>'), empty('', true), empty('')];

  it('is set at its w:sz and w:b, marked w:rtl or w:cs or in a w:bidi paragraph', () => {
    const mark = (flow: FlowDoc, byScript: boolean): string => {
      const el = flow.body[0];
      if (el?.kind !== 'paragraph') return '?';
      const { properties } = el.paragraph;
      const r = resolveMarkProperties(
        properties.runProperties ?? {},
        properties,
        flow.styles,
        byScript,
      );
      return `${r.fontSizePt}${r.bold ? 'b' : ''}`;
    };
    expect(MARKS.map((flow) => mark(flow, true))).toEqual(['7b', '7b', '7b', '7b']);
    // Word sets the first three by their w:szCs and w:bCs.
    expect(MARKS.map((flow) => mark(flow, false))).toEqual(['24', '24', '24', '7b']);
  });

  it('stands the line after it where an unmarked mark stands it', () => {
    const below = (flow: FlowDoc, profile: LayoutProfile): number => {
      const typeset = flowAsTypeset(flow, profile);
      return layoutStyledDocument(typeset.body, {
        registry: ARIMO,
        ...flowRenderOptions(typeset),
        layoutProfile: profile,
      })
        .pages.flatMap((page) => page.commands.filter((c): c is TextLineItem => c.type === 'line'))
        .find(({ line }) => line.tokens.some((t) => t.kind === 'text' && t.text === 'x'))!
        .baselineY;
    };
    const plain = below(MARKS[3]!, 'libreoffice');
    expect(MARKS.slice(0, 3).map((flow) => below(flow, 'libreoffice') - plain)).toEqual([0, 0, 0]);
    expect(below(MARKS[0]!, 'word') - below(MARKS[3]!, 'word')).toBeGreaterThan(10);
  });
});
