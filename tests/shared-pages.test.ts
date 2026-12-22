// ECMA-376 §17.6.22 — a page that a continuous section shares with the one
// before it belongs to one of them: whose header, footer, title page, page
// number, margins and borders it has. As Word for Mac prints our probes shr14,
// shr15, shb14, shb15, shc14 and shc15 (22.12), in modes 14 and 15 alike, and
// LibreOffice shr14, shb14 and shc14.
import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { LayoutProfile } from '@/layout/styled-layout';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
};

interface Part {
  /** How many lines of 14 pt it has: 46 of them fill a page. */
  readonly lines: number;
  readonly title?: true;
  readonly start?: number;
  readonly format?: string;
  readonly top?: number;
  readonly bottom?: number;
  readonly borders?: true;
  readonly nextPage?: true;
  /** What stands before the first line's text, and after the last line's. */
  readonly head?: string;
  readonly tail?: string;
  /** The first line's paragraph properties. */
  readonly pPr?: string;
}

const PAGE_BREAK = '<w:r><w:br w:type="page"/></w:r>';
/** The header parts the fixture holds: the default of A, of B, and B's first page's. */
const HEADERS = { a: 'rId10', b: 'rId14', first: 'rId12' };

const header = (text: string): string =>
  `<w:p><w:r><w:t>${text}</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
  '<w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  '<w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';

const sectPr = (part: Part, at: number): string =>
  `<w:sectPr><w:headerReference w:type="default" r:id="${at === 0 ? HEADERS.a : HEADERS.b}"/>` +
  `<w:headerReference w:type="first" r:id="${HEADERS.first}"/>` +
  `<w:type w:val="${part.nextPage ? 'nextPage' : 'continuous'}"/><w:pgSz w:w="12240" w:h="15840"/>` +
  `<w:pgMar w:top="${String((part.top ?? 72) * 20)}" w:right="1440" w:bottom="${String((part.bottom ?? 72) * 20)}" ` +
  'w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>' +
  (part.borders
    ? '<w:pgBorders><w:top w:val="single" w:sz="8" w:space="10" w:color="FF0000"/></w:pgBorders>'
    : '') +
  `<w:pgNumType${part.format ? ` w:fmt="${part.format}"` : ''}${part.start === undefined ? '' : ` w:start="${String(part.start)}"`}/>` +
  `<w:cols w:space="720"/>${part.title ? '<w:titlePg/>' : ''}</w:sectPr>`;

/**
 * Each page: its header (A's, B's or the first page's, and its number), then
 * the lines on it, `a0-3@0` being a's first four from the top of the page's
 * text at 72 pt (counted in lines), and `+` where it has a border.
 */
function pagesOf(parts: ReadonlyArray<Part>, layoutProfile: LayoutProfile = 'word'): Array<string> {
  const body = parts.map((part, s) => {
    const last = s === parts.length - 1;
    let out = '';
    for (let i = 0; i < part.lines; i++) {
      const ends = i === part.lines - 1;
      out +=
        `<w:p><w:pPr>${i === 0 ? (part.pPr ?? '') : ''}<w:spacing w:before="0" w:after="0" w:line="280" w:lineRule="exact"/>` +
        `${ends && !last ? sectPr(part, s) : ''}</w:pPr>${i === 0 ? (part.head ?? '') : ''}` +
        `<w:r><w:t>${'abc'[s]!}${String(i)}.</w:t></w:r>${ends ? (part.tail ?? '') : ''}</w:p>`;
    }
    return last ? out + sectPr(part, s) : out;
  });
  const docx = buildDocxFromBody(body.join(''), {
    headerXml: header('A'),
    evenHeaderXml: header('B'),
    firstHeaderXml: header('F'),
    settingsXml:
      '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>',
  });
  const flow = Ream.parse(docx).flow;
  const { pages } = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    layoutProfile,
  });
  return pages.map((page) => {
    let band = '';
    const runs: Array<{ letter: string; from: number; to: number; at: number }> = [];
    for (const c of page.commands) {
      if (c.type !== 'line') continue;
      const text = c.line.tokens.map((t) => (t.kind === 'text' ? t.text : '')).join('');
      if (/^[ABF][0-9ivx]+$/u.test(text)) band = text;
      const line = /^([abc])(\d+)\./u.exec(text);
      if (!line) continue;
      const i = Number(line[2]);
      const open = runs[runs.length - 1];
      if (open?.letter === line[1] && open?.to === i - 1) open.to = i;
      else runs.push({ letter: line[1]!, from: i, to: i, at: Math.round((c.baselineY - 82) / 14) });
    }
    const bordered = page.commands.some(
      (c) => c.type === 'border' && c.borderColorHex === 'FF0000',
    );
    return `${band}${bordered ? '+' : ''} ${runs
      .map((r) => `${r.letter}${String(r.from)}-${String(r.to)}@${String(r.at)}`)
      .join(' ')}`;
  });
}

const A: Part = { lines: 4 };
const FULL: Part = { lines: 46 };
const B: Part = { lines: 60 };

describe('a page two sections share (§17.6.22)', () => {
  it('has the header of the section it began in, the next page that of the section it begins in', () => {
    expect(pagesOf([A, B])).toEqual(['A1 a0-3@0 b0-41@4', 'B2 b42-59@0']);
    expect(pagesOf([B, B])).toEqual(['A1 a0-45@0', 'A2 a46-59@0 b0-31@14', 'B3 b32-59@0']);
    expect(pagesOf([A, A, B])).toEqual(['A1 a0-3@0 b0-3@4 c0-37@8', 'B2 c38-59@0']);
  });

  it('is the title page of the section it began in alone', () => {
    expect(pagesOf([A, { ...B, title: true }])).toEqual(['A1 a0-3@0 b0-41@4', 'B2 b42-59@0']);
    expect(pagesOf([{ ...A, title: true }, B])).toEqual(['F1 a0-3@0 b0-41@4', 'B2 b42-59@0']);
  });

  it('is not the first of a section with nothing on it, whose first is the next', () => {
    const titled = { ...B, title: true, start: 5 } as const;
    const next = ['F5 b0-45@0', 'B6 b46-59@0'];
    expect(pagesOf([FULL, titled])).toEqual(['A1 a0-45@0', ...next]);
    // …nor of one whose first paragraph breaks to the next page itself, though
    // a break within it stands on the page it ends.
    const pPr = '<w:pageBreakBefore/>';
    expect(pagesOf([A, { ...titled, pPr }])).toEqual(['A1 a0-3@0', ...next]);
    expect(pagesOf([A, { ...titled, head: PAGE_BREAK }])).toEqual([
      'A1 a0-3@0',
      'B6 b0-45@0',
      'B7 b46-59@0',
    ]);
  });

  it('has its numerals, margins and borders', () => {
    expect(pagesOf([{ ...A, format: 'lowerRoman' }, B])).toEqual([
      'Ai a0-3@0 b0-41@4',
      'B2 b42-59@0',
    ]);
    expect(pagesOf([A, { ...B, format: 'lowerRoman' }])).toEqual([
      'A1 a0-3@0 b0-41@4',
      'Bii b42-59@0',
    ]);
    expect(pagesOf([A, { ...B, top: 142 }])).toEqual(['A1 a0-3@0 b0-41@4', 'B2 b42-59@5']);
    expect(pagesOf([{ ...A, top: 142 }, B])).toEqual(['A1 a0-3@5 b0-36@9', 'B2 b37-59@0']);
    expect(pagesOf([A, { ...B, bottom: 142 }])).toEqual(['A1 a0-3@0 b0-41@4', 'B2 b42-59@0']);
    expect(pagesOf([{ ...A, bottom: 142 }, B])).toEqual(['A1 a0-3@0 b0-36@4', 'B2 b37-59@0']);
    expect(pagesOf([{ ...A, borders: true }, B])).toEqual(['A1+ a0-3@0 b0-41@4', 'B2 b42-59@0']);
    expect(pagesOf([A, { ...B, borders: true }])).toEqual(['A1 a0-3@0 b0-41@4', 'B2+ b42-59@0']);
  });

  it('is of a style in LibreOffice, a continuous section taking the next ones over at a page break alone', () => {
    const other = { ...B, title: true, start: 5, top: 142, format: 'lowerRoman' } as const;
    expect(pagesOf([A, other], 'libreoffice')).toEqual(['A1 a0-3@0 b0-41@4', 'A2 b42-59@0']);
    expect(pagesOf([FULL, other], 'libreoffice')).toEqual([
      'A1 a0-45@0',
      'A2 b0-45@0',
      'A3 b46-59@0',
    ]);
    // …and then without its title page.
    const broken = ['A1 a0-3@0', 'Bv b0-40@5', 'Bvi b41-59@5'];
    expect(pagesOf([{ ...A, tail: PAGE_BREAK }, other], 'libreoffice')).toEqual(broken);
    expect(pagesOf([A, { ...other, head: PAGE_BREAK }], 'libreoffice')).toEqual(broken);
    expect(pagesOf([A, { ...other, nextPage: true }], 'libreoffice')).toEqual([
      'A1 a0-3@0',
      'Fv b0-40@5',
      'Bvi b41-59@5',
    ]);
  });
});
