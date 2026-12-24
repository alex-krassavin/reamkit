// E-SHEET W4 — sheet header/footer text. Excel's &-code mini-language expands
// into band content: regions that stand together share ONE line, on tab stops
// at the middle and the far edge of the band, and a lone region is a line of
// its own, aligned. With &P/&N as
// dynamic PAGE/NUMPAGES field runs the renderer resolves per page and &A as the
// sheet name. The content rides on FlowDoc.headersFooters and the section's
// header/footer references, so the existing HF band layout paints it.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildXlsx } from './fixtures/build-xlsx';
import type { BodyElement, Run } from '@/core/document-model';
import type { Loss } from '@/core/ir/loss';
import type { SheetDoc } from '@/core/ir/sheet';
import { buildHeaderFooterContent } from '@/excel/header-footer';
import { projectSheetDoc } from '@/excel/sheet-to-flow';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { convertXlsxToPdfSync } from '@/core/converter';

const paraRuns = (
  content: ReadonlyArray<BodyElement>,
  alignment: 'left' | 'center' | 'right',
): ReadonlyArray<Run> => {
  const el = content.find(
    (e) => e.kind === 'paragraph' && e.paragraph.properties.alignment === alignment,
  );
  return el?.kind === 'paragraph' ? el.paragraph.runs : [];
};

describe('header/footer &-codes (E-SHEET W4)', () => {
  it('sets &L/&C/&R on ONE line, on the stops they stand at', () => {
    // Excel draws the three regions across one line, and so does every reader.
    // A paragraph apiece stacked them: 45540_classic_Header.xlsx came back
    // three lines deep where the sheet has one.
    const content = buildHeaderFooterContent('&LLeft&CCenter&RRight', 'Sheet1');
    expect(content).toHaveLength(1);
    const line = content[0];
    if (line?.kind !== 'paragraph') throw new Error('one line');
    expect(line.paragraph.runs.map((r) => r.text)).toEqual(['Left', '\t', 'Center', '\t', 'Right']);
    // …the middle of the band and its far edge, both stated against the band.
    expect(line.paragraph.properties.tabs).toEqual([
      { positionPt: 0, relativeTo: 'center', alignment: 'center' },
      { positionPt: 0, relativeTo: 'right', alignment: 'right' },
    ]);
  });

  it('stands the right region at the far edge where nothing is in the middle', () => {
    // Excel for Mac prints our probe s3 so, `&L&A&Rpage &P of &N`. The one tab before the
    // right region went to the middle.
    const [both, right] = buildHeaderFooterContent('&LLeft\nA&C\nB&RRight\nC', 'Sheet1').map(
      (el) => (el.kind === 'paragraph' ? el.paragraph : undefined),
    );
    expect(both?.runs.map((r) => r.text)).toEqual(['Left', '\t', 'Right']);
    expect(both?.properties.tabs).toEqual([
      { positionPt: 0, relativeTo: 'right', alignment: 'right' },
    ]);
    // …line by line: the next one has all three.
    expect(right?.runs.map((r) => r.text)).toEqual(['A', '\t', 'B', '\t', 'C']);
    expect(right?.properties.tabs).toHaveLength(2);
  });

  it('leaves a single region a line of its own, aligned', () => {
    const right = buildHeaderFooterContent('&RRight', 'Sheet1');
    expect(right).toHaveLength(1);
    expect(paraRuns(right, 'right')[0]?.text).toBe('Right');
  });

  it('stands the k-th line of each region with the k-th of the others', () => {
    // A region is not necessarily one line, and Excel pairs them up.
    const content = buildHeaderFooterContent('&LA\nB&RC', 'Sheet1');
    expect(content).toHaveLength(2);
    const texts = content.map((el) =>
      el.kind === 'paragraph' ? el.paragraph.runs.map((r) => r.text).join('') : '',
    );
    expect(texts).toEqual(['A\tC', 'B']);
  });

  it('treats the default region (no code) as centre', () => {
    const content = buildHeaderFooterContent('My Title', 'Sheet1');
    expect(paraRuns(content, 'center')[0]?.text).toBe('My Title');
    expect(paraRuns(content, 'left')).toEqual([]);
  });

  it('maps &P/&N to PAGE/NUMPAGES field runs and &A to the sheet name', () => {
    const runs = paraRuns(buildHeaderFooterContent('&CPage &P of &N — &A', 'Budget'), 'center');
    expect(runs.map((r) => r.text)).toEqual(['Page ', '1', ' of ', '1', ' — Budget']);
    expect(runs.map((r) => r.field)).toEqual([undefined, 'PAGE', undefined, 'NUMPAGES', undefined]);
  });

  it('applies &B bold and unescapes &&', () => {
    const runs = paraRuns(buildHeaderFooterContent('&CA &B&& B', 'S'), 'center');
    expect(runs[0]).toMatchObject({ text: 'A ', properties: {} });
    expect(runs[runs.length - 1]).toMatchObject({ properties: { bold: true } });
    expect(runs.map((r) => r.text).join('')).toBe('A & B');
  });

  it('drops non-deterministic / styling codes (&D &F &"font" &14)', () => {
    const runs = paraRuns(buildHeaderFooterContent('&C&"Arial,Bold"&14Title &D&F', 'S'), 'center');
    expect(runs.map((r) => r.text).join('')).toBe('Title ');
  });

  it('returns no content for an empty string', () => {
    expect(buildHeaderFooterContent('', 'S')).toEqual([]);
  });
});

describe('sheet header/footer — projection (E-SHEET W4)', () => {
  it('attaches header/footer band content to the section', () => {
    const flow = Ream.parse(
      buildXlsx({
        rows: [['data']],
        headerFooter: { oddHeader: '&CReport', oddFooter: '&RPage &P' },
      }),
    ).flow;
    // The id carries the sheet's index: the map is document-level, so a fixed
    // id let a second sheet overwrite the first's bands and left every sheet
    // after the first with no header at all.
    expect(flow.section?.headers).toEqual([
      { type: 'default', relationshipId: '_xlsxHeaderDefault0' },
    ]);
    expect(flow.section?.footers).toEqual([
      { type: 'default', relationshipId: '_xlsxFooterDefault0' },
    ]);
    expect(flow.headersFooters?.has('_xlsxHeaderDefault0')).toBe(true);
    expect(flow.headersFooters?.has('_xlsxFooterDefault0')).toBe(true);
  });

  it('leaves a sheet with no header/footer without bands', () => {
    const flow = Ream.parse(buildXlsx({ rows: [[1]] })).flow;
    expect(flow.headersFooters).toBeUndefined();
  });
});

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
  italic: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Italic.ttf')),
  boldItalic: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-BoldItalic.ttf')),
};

function pageText(commands: ReadonlyArray<{ type: string }>): string {
  let out = '';
  for (const c of commands) {
    if (c.type !== 'line') continue;
    const line = (
      c as unknown as { line: { tokens: ReadonlyArray<{ kind: string; text?: string }> } }
    ).line;
    for (const t of line.tokens) if (t.kind === 'text') out += t.text ?? '';
    out += '\n';
  }
  return out;
}

describe('sheet header/footer — render (E-SHEET W4)', () => {
  it('resolves &P/&N per page in the footer band', () => {
    const xlsx = buildXlsx({
      rows: [['a'], ['b']],
      rowBreaks: [1], // row 1 starts page 2 → two pages
      headerFooter: { oddFooter: '&CPage &P of &N' },
    });
    const flow = Ream.parse(xlsx).flow;
    const laid = layoutStyledDocument(flow.body, {
      registry: FontRegistry.fromBytes(FONTS),
      ...flowRenderOptions(flow),
    });
    expect(laid.pages.length).toBe(2);
    expect(pageText(laid.pages[0]!.commands)).toContain('Page 1 of 2');
    expect(pageText(laid.pages[1]!.commands)).toContain('Page 2 of 2');
  });

  it('applies &U, &nn and the style half of &"family,style"', () => {
    // tdf171828.xlsx writes its header as &"BernhardFashion BT,Bold"&16&U… —
    // three codes we dropped, so a 16pt bold underlined title printed as plain
    // body text. The family itself stays dropped (one font set is available).
    const xlsx = buildXlsx({
      rows: [['x']],
      headerFooter: { oddHeader: '&L&"Some Face,Bold Italic"&16&UTitle&RPlain' },
    });
    const flow = Ream.parse(xlsx).flow;
    const bands = [...(flow.headersFooters?.values() ?? [])].flat();
    const runs = bands.flatMap((b) => (b.kind === 'paragraph' ? b.paragraph.runs : []));
    const title = runs.find((r) => r.text === 'Title');
    expect(title?.properties).toMatchObject({
      bold: true,
      italic: true,
      underline: 'single',
      fontSizePt: 16,
    });
    // Each region starts from the sheet's own font — the right region here is
    // plain, exactly as LibreOffice prints tdf171828's "Seite &P".
    expect(runs.find((r) => r.text === 'Plain')?.properties).toMatchObject({
      bold: false,
      italic: false,
      underline: 'none',
    });
  });

  it('renders a sheet with a header to a valid PDF', () => {
    const xlsx = buildXlsx({ rows: [['x']], headerFooter: { oddHeader: '&CMy Report' } });
    const pdf = convertXlsxToPdfSync(xlsx, { fonts: FONTS });
    expect(pdf.length).toBeGreaterThan(1000);
    expect(new TextDecoder().decode(pdf.subarray(0, 5))).toBe('%PDF-');
  });
});

describe('&D and &T print the caller\u2019s reference date', () => {
  it('substitutes the date and the time when one is supplied', () => {
    // customIndexedColors.xlsx heads every page with `&F - &A - &P`, then
    // `&D - &A - &T`. LibreOffice prints "07/31/2026 - - 17:41:36" there.
    const when = new Date(Date.UTC(2026, 6, 31, 17, 41, 36));
    const content = buildHeaderFooterContent('&C&D - &T', 'Sheet1', { now: when });
    expect(
      paraRuns(content, 'center')
        .map((r) => r.text)
        .join(''),
    ).toBe('07/31/2026 - 17:41:36');
  });

  it('drops both without one, so the output never reads the wall clock', () => {
    const content = buildHeaderFooterContent('&C&D - &T', 'Sheet1');
    expect(
      paraRuns(content, 'center')
        .map((r) => r.text)
        .join(''),
    ).toBe(' - ');
  });
});

describe('what a header or footer asks for and does not get is told', () => {
  const bytesOf = (...headers: ReadonlyArray<string>): Uint8Array =>
    buildXlsx({
      sheets: headers.map((oddHeader, i) => ({
        name: `S${i + 1}`,
        rows: [['x']],
        headerFooter: { oddHeader },
      })),
    });
  const book = (...headers: ReadonlyArray<string>): SheetDoc =>
    readXlsxToSheetDoc(bytesOf(...headers));
  const told = (
    doc: SheetDoc,
    options: { now?: Date; fileName?: string; screen?: boolean } = {},
  ): ReadonlyArray<string> => {
    const losses: Array<Loss> = [];
    projectSheetDoc(doc, { ...options, losses });
    return losses.map(({ detail, where }) =>
      where === undefined ? detail : `${detail}; ${where}`,
    );
  };

  it('once for each thing, with the option that fills it', () => {
    expect(told(book('&L&D&R&T', '&C&D &F &D'))).toEqual([
      'in a header or footer the date is left out without a date set as `now` (2 sheets)',
      'in a header or footer the time is left out without a date set as `now`; sheet "S1"',
      'in a header or footer the workbook\'s name is left out without a name set as `fileName`; sheet "S2"',
    ]);
  });

  it('not where the caller fills it, nor on a screen, which has no header', () => {
    const doc = book('&L&D&C&F&R&T');
    expect(told(doc, { now: new Date(0), fileName: 'a.xlsx' })).toEqual([]);
    expect(told(doc, { screen: true })).toEqual([]);
  });

  it('for what no option fills', () => {
    expect(told(book('&Z&G&O&H'))).toHaveLength(4);
    expect(told(book('&P&N&A&B&I&U&E&X&Y&S&&D&K FF0000&14 &"-,Bold"T'))).toEqual([]);
  });

  it('and strict refuses a PDF of it until it is filled', async () => {
    const parsed = Ream.parse(bytesOf('&C&D'));
    const options = { strict: true, fonts: FONTS };
    await expect(parsed.convert('pdf', options)).rejects.toThrow('`now`');
    const bytes = await parsed.convert('pdf', { ...options, now: new Date(0) });
    expect(bytes.length).toBeGreaterThan(0);
  });
});
