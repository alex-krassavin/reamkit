// §17.3.1.13 — a justified line its spaces do not stretch stays at the side
// its paragraph's lines start from, and a `w:bidi` paragraph's start on the
// right. Measured in Word for Mac (probes in `.git/wip-bidi-justify/`, x from
// the text boundary of a 468pt measure): the one-word last line of an RTL
// `both` paragraph ends its mark at 431.2, flush right like a start-aligned
// paragraph's; under `w:doNotExpandShiftReturn` a line that ends at a soft
// break reads 344.95, the start-aligned paragraph's again, and without the
// setting it is stretched. A `distribute` paragraph stretches its last line.

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import type { BuildDocxOptions } from './fixtures/build-docx';
import type { TextLineItem } from '@/layout/page-doc';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { flowRenderOptions } from '@/core/converter/project';
import { layoutStyledDocument } from '@/layout/styled-layout';

const FONTS = {
  regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
  bold: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Bold.ttf')),
};

// A4, one-inch margins: the text runs from 72 to 523.3.
const LEFT = 72;
const RIGHT = 11906 / 20 - 72;
const SECTION =
  '<w:pgSz w:w="11906" w:h="16838"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>';

const BIDI = '<w:bidi/>';
const jc = (value: string): string => `<w:jc w:val="${value}"/>`;
const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (pPr: string, ...runs: ReadonlyArray<string>): string =>
  `<w:p><w:pPr>${pPr}</w:pPr>${runs.join('')}</w:p>`;
/** `n` words tagged `tag`, enough of them to wrap to a short last line. */
const words = (tag: string, n: number): string =>
  Array.from({ length: n }, (_, i) => `${tag}${String(i)}`).join(' ');

function linesOf(body: string, options: BuildDocxOptions = {}): Array<TextLineItem> {
  const docx = buildDocxFromBody(body, options);
  const flow = Ream.parse(docx).flow;
  const laid = layoutStyledDocument(flow.body, {
    registry: FontRegistry.fromBytes(FONTS),
    ...flowRenderOptions(flow),
  });
  return laid.pages[0]!.commands.filter((c): c is TextLineItem => c.type === 'line');
}

const inBody = (body: string, options: BuildDocxOptions = {}): Array<TextLineItem> =>
  linesOf(`${body}<w:sectPr>${SECTION}</w:sectPr>`, options);

/** The line that carries `word`. */
function lineWith(lines: ReadonlyArray<TextLineItem>, word: string): TextLineItem {
  const line = lines.find((l) => l.line.tokens.some((t) => t.kind === 'text' && t.text === word));
  if (!line) throw new Error(`no line carries ${word}`);
  return line;
}

const rightEdge = (l: TextLineItem): number => l.originX + l.line.contentWidthPt;

describe('a justified line its spaces do not stretch, in a right-to-left paragraph', () => {
  it('is the last line, set flush right, the stretched lines above it from margin to margin', () => {
    const lines = inBody(para(BIDI + jc('both'), run(words('a', 60))));
    const last = lineWith(lines, 'a59');
    expect(lines.length).toBeGreaterThan(1);
    expect(lineWith(lines, 'a0').originX).toBeCloseTo(LEFT, 3);
    expect(last.line.contentWidthPt).toBeLessThan(RIGHT - LEFT - 50);
    expect(rightEdge(last)).toBeCloseTo(RIGHT, 3);
  });

  it('stays at the left in a left-to-right paragraph', () => {
    const lines = inBody(para(jc('both'), run(words('a', 60))));
    expect(lineWith(lines, 'a59').originX).toBeCloseTo(LEFT, 3);
  });

  it('is a line ending at a soft break when the document asks not to expand those', () => {
    const body = para(
      BIDI + jc('both'),
      run('x0 x1 x2'),
      '<w:r><w:br/></w:r>',
      run(words('y', 60)),
    );
    const kept = inBody(body, { settingsXml: '<w:compat><w:doNotExpandShiftReturn/></w:compat>' });
    expect(rightEdge(lineWith(kept, 'x0'))).toBeCloseTo(RIGHT, 3);
    // Without the setting the line is stretched, from the left margin.
    expect(lineWith(inBody(body), 'x0').originX).toBeCloseTo(LEFT, 3);
  });

  it('is not the last line of a distributed paragraph, which is stretched too', () => {
    const lines = inBody(para(BIDI + jc('distribute'), run(words('a', 60))));
    expect(lineWith(lines, 'a59').originX).toBeCloseTo(LEFT, 3);
  });

  // The same pair wherever it is placed: a justified one-line paragraph ends
  // where a start-aligned one does.
  const pair = para(BIDI + jc('both'), run('p q')) + para(BIDI, run('r s t u'));
  const endsTogether = (lines: ReadonlyArray<TextLineItem>): void => {
    const justified = lineWith(lines, 'p');
    const start = lineWith(lines, 'r');
    expect(rightEdge(justified)).toBeCloseTo(rightEdge(start), 3);
    expect(justified.originX).toBeGreaterThan(start.originX);
  };

  it('is placed the same in a table cell', () => {
    endsTogether(
      inBody(
        '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr>' +
          '<w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr>' +
          `<w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${pair}</w:tc>` +
          `</w:tr></w:tbl>${para('', run('after'))}`,
      ),
    );
  });

  it('in a header', () => {
    endsTogether(
      linesOf(
        `${para('', run('body'))}<w:sectPr>` +
          `<w:headerReference w:type="default" r:id="rId10"/>${SECTION}</w:sectPr>`,
        { headerXml: pair },
      ),
    );
  });

  it('and in a text box', () => {
    endsTogether(
      inBody(
        `<w:p><w:r><w:drawing>
          <wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
            <wp:extent cx="2540000" cy="1270000"/>
            <wp:positionH relativeFrom="page"><wp:posOffset>1270000</wp:posOffset></wp:positionH>
            <wp:positionV relativeFrom="page"><wp:posOffset>2540000</wp:posOffset></wp:positionV>
            <wp:wrapNone/>
            <wp:docPr id="1" name="Box 1"/>
            <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                <wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                  <wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm>
                    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>
                  <wps:txbx><w:txbxContent>${pair}</w:txbxContent></wps:txbx>
                  <wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/>
                </wps:wsp>
              </a:graphicData>
            </a:graphic>
          </wp:anchor>
        </w:drawing></w:r></w:p>`,
      ),
    );
  });
});
