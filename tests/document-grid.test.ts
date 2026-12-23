// ECMA-376 Part 1 §17.6.5 — the document grid: which lines stand on it, how many of its
// rows each takes and where in them. Measured in Word for Mac and in LibreOffice, our
// probes grw (86 cases), grc and grs (18 each), in compatibility modes 14 and 15.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { BuildDocxOptions } from './fixtures/build-docx';
import { FontRegistry } from '@/core/font';
import { Ream } from '@/core/converter/ream';
import { flowRenderOptions } from '@/core/converter/project';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};
type Profile = 'word' | 'libreoffice';
const TOP = 72;

const run = (text: string, size = 11): string =>
  `<w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="${String(size * 2)}"/></w:rPr><w:t>${text}</w:t></w:r>`;
const p = (inner: string, spacing = 'w:line="240" w:lineRule="auto"', more = ''): string =>
  `<w:p><w:pPr>${more}<w:spacing w:before="0" w:after="0" ${spacing}/></w:pPr>${inner}</w:p>`;
const two = (name: string, size = 11): string =>
  `${run(`${name}1`, size)}<w:r><w:br/></w:r>${run(`${name}2`, size)}`;

type Asked = BuildDocxOptions & { profile?: Profile; refs?: string };

/** How far under the head of the text area each line's first word has its baseline. */
function baselines(body: string, asked: Asked = {}): Readonly<Record<string, number>> {
  const { profile = 'word', refs = '', ...options } = asked;
  const section =
    `<w:sectPr>${refs}<w:pgSz w:w="9000" w:h="8000"/><w:pgMar w:top="${String(TOP * 20)}"` +
    ' w:right="720" w:bottom="720" w:left="720" w:header="200" w:footer="200"/>' +
    '<w:docGrid w:type="lines" w:linePitch="360"/></w:sectPr>';
  const { flow } = Ream.parse(buildDocxFromBody(body + section, options));
  const { pages } = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
    layoutProfile: profile,
  });
  return Object.fromEntries(
    pages[0]!.commands.flatMap((item): Array<[string, number]> => {
      if (item.type !== 'line') return [];
      const word = item.line.tokens.find((k) => k.kind === 'text' && /^[a-z]\d$/u.test(k.text));
      return word?.kind === 'text' ? [[word.text, item.baselineY - TOP]] : [];
    }),
  );
}
const tenth = (n: number): number => Math.round(n * 10 + 1e-6) / 10;

describe('a line on a document grid (§17.6.5)', () => {
  it('counts the paragraph’s spacing by the grid’s pitch, and an exact height off it', () => {
    // Where the middles of two lines of a paragraph stand under the head of the text.
    const middles = (size: number, spacing: string, profile: Profile = 'word'): Array<number> => {
      const { q1, q2 } = baselines(p(two('q', size), spacing), { profile });
      return [q1!, q2!].map((y) => tenth(y - (size * (1950 - 550)) / 4096));
    };
    const auto = (of: number): string =>
      `w:line="${String(Math.round(of * 240))}" w:lineRule="auto"`;
    const rule = (points: number, name: string): string =>
      `w:line="${String(points * 20)}" w:lineRule="${name}"`;
    expect(middles(11, auto(1))).toEqual([9, 27]);
    expect(middles(11, auto(1.15))).toEqual([10.4, 31.1]);
    expect(middles(11, auto(2))).toEqual([18, 54]);
    expect(middles(11, auto(0.8))).toEqual([9, 27]);
    expect(middles(16, auto(1.15))).toEqual([18, 54]);
    expect(middles(16, auto(3))).toEqual([27, 81]);
    expect(middles(11, rule(10, 'atLeast'))).toEqual([9, 27]);
    expect(middles(11, rule(40, 'atLeast'))).toEqual([31, 71]);
    expect(middles(16, rule(40, 'atLeast'))).toEqual([22, 62]);
    // An exact line has its baseline at four fifths of its height.
    const low = (size: number, heightPt: number): number =>
      tenth(heightPt * 0.8 - (size * 1400) / 4096);
    expect(middles(11, rule(20, 'exact'))).toEqual([low(11, 20), low(11, 20) + 20]);
    // LibreOffice: the extra is under the rows, and text in the middle of a height stated.
    const past = (size: number, spacing: string): Array<number> => {
      const single = middles(size, auto(1), 'libreoffice');
      return middles(size, spacing, 'libreoffice').map((y, i) => tenth(y - single[i]!));
    };
    expect(past(11, auto(1.5))).toEqual([0, 9]);
    expect(past(16, auto(1.5))).toEqual([0, 18]);
    expect(past(16, auto(0.8))).toEqual([0, 0]);
    expect(past(11, rule(20, 'exact'))).toEqual([1, 3]);
    expect(past(11, rule(40, 'atLeast'))).toEqual([11, 33]);
  });

  // 11pt Calibri: a row of 18 has its baseline at 12.8 and 30.8, a line of its own at 10.5.
  const ON = [12.8, 30.8];
  const OFF = [10.5, 23.9];
  /** The step between two lines off it, in LibreOffice by the stand-in's own line. */
  const STEP = { word: 13.4, libreoffice: 14.5 };
  const cell = (inner: string): string =>
    `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${inner}</w:tc></w:tr></w:tbl>${p('')}`;
  const adjusted = { settingsXml: '<w:compat><w:adjustLineHeightInTable/></w:compat>' };
  const pair = (body: string, asked: Asked = {}): Array<number> => {
    const { q1, q2 } = baselines(body, asked);
    return [tenth(q1!), tenth(q2!)];
  };

  it('is a line of the body, and of a cell only where the document says so', () => {
    for (const profile of ['word', 'libreoffice'] as const) {
      const body = p(two('q'));
      const off = pair(p(two('q'), undefined, '<w:snapToGrid w:val="0"/>'), { profile });
      const on = pair(body, { profile });
      expect(tenth(on[1]! - on[0]!)).toBe(18);
      expect(tenth(off[1]! - off[0]!)).toBe(STEP[profile]);
      expect(pair(cell(body), { profile })).toEqual(off);
      expect(pair(cell(cell(body)), { profile })).toEqual(off);
      expect(pair(cell(body), { profile, ...adjusted })).toEqual(on);
      expect(pair(cell(cell(body)), { profile, ...adjusted })).toEqual(on);
      if (profile === 'word') expect([on, off]).toEqual([ON, OFF]);
    }
  });

  it('is one of a text box, a frame or a note in Word, not in LibreOffice', () => {
    const apart = (body: string, asked?: Asked): Array<boolean> =>
      (['word', 'libreoffice'] as const).map((profile) => {
        const [first, second] = pair(body, { ...asked, profile });
        const pitch = tenth(second! - first!);
        expect([18, STEP[profile]]).toContain(pitch);
        return pitch === 18;
      });
    const box =
      '<w:r><w:pict><v:shape style="position:absolute;margin-left:200pt;margin-top:0;width:120pt;height:90pt">' +
      `<v:textbox inset="0,0,0,0"><w:txbxContent>${p(two('q'))}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
    expect(apart(p(run('a1') + box))).toEqual([true, false]);
    const frame =
      '<w:framePr w:w="2000" w:wrap="around" w:vAnchor="text" w:hAnchor="text" w:x="5560" w:y="1"/>';
    expect(apart(p(two('q'), undefined, frame) + p(run('a1')))).toEqual([true, false]);
    const note = `${run('a1')}<w:r><w:footnoteReference w:id="2"/></w:r>`;
    const footnotesXml = `<w:footnote w:id="2">${p(two('q'))}</w:footnote>`;
    expect(apart(p(note), { footnotesXml })).toEqual([true, false]);
  });

  it('is none of a header or a footer', () => {
    const refs =
      '<w:headerReference w:type="default" r:id="rId10"/><w:footerReference w:type="default" r:id="rId11"/>';
    const asked = { refs, headerXml: p(two('h')), footerXml: p(two('f')), ...adjusted };
    for (const profile of ['word', 'libreoffice'] as const) {
      const { h1, h2, f1, f2 } = baselines(p(run('q1')), { ...asked, profile });
      expect([tenth(h2! - h1!), tenth(f2! - f1!)]).toEqual([STEP[profile], STEP[profile]]);
    }
  });

  it('stays on it beside a frame, which breaks its paragraph anew', () => {
    const frame =
      '<w:framePr w:w="2000" w:wrap="around" w:vAnchor="text" w:hAnchor="text" w:x="5560" w:y="1"/>';
    expect(pair(p(run('a1'), undefined, frame) + p(two('q')))).toEqual(ON);
  });
});
