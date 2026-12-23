// §20.4.2.37 `w:txbxContent` — what a text box holds beside words: drawings in its
// lines, and of shapes a locked canvas (§20.3), never a shape or a group of Word's
// own, and never a floating drawing. Word stands still at a file that nests them.

import { unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import type { BodyElement, Paragraph, ShapeBlock, ShapeTextBody } from '@/core/document-model';
import type { FlowDoc } from '@/core/ir/flow';
import { readDocx } from '@/word/docx-reader';
import { writeDocx } from '@/word/docx-writer';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const LC = 'http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const EMU = 12700;
const PNG = {
  contentType: 'image/png',
  bytes: buildTinyPng(2, 2, [200, 30, 30, 255]),
  extension: 'png',
};

const xfrm = (x: number, y: number, w: number, h: number, attrs = '') =>
  `<a:xfrm${attrs}><a:off x="${x * EMU}" y="${y * EMU}"/><a:ext cx="${w * EMU}" cy="${h * EMU}"/></a:xfrm>`;
const rect = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
const drawing = (w: number, h: number, data: string) =>
  `<w:drawing><wp:inline xmlns:wp="${WP}"><wp:extent cx="${w * EMU}" cy="${h * EMU}"/><wp:docPr id="1" name="d"/>` +
  `<a:graphic xmlns:a="${A}">${data}</a:graphic></wp:inline></w:drawing>`;

/** A 300 × 200 pt text box with `inside` for its paragraphs. */
const textBox = (inside: string) =>
  `<w:p><w:r>${drawing(
    300,
    200,
    `<a:graphicData uri="${WPS}"><wps:wsp xmlns:wps="${WPS}"><wps:cNvSpPr txBox="1"/>` +
      `<wps:spPr>${xfrm(0, 0, 300, 200)}${rect}</wps:spPr>` +
      `<wps:txbx><w:txbxContent>${inside}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData>`,
  )}</w:r></w:p>`;

/** fdo76249.docx's canvas in small: a picture, a turned label, and a group of one box, turned by `turn`. */
const canvas = (words: string, turn = '') =>
  drawing(
    200,
    100,
    `<a:graphicData uri="${LC}"><lc:lockedCanvas xmlns:lc="${LC}"><a:nvGrpSpPr><a:cNvPr id="0" name=""/><a:cNvGrpSpPr/></a:nvGrpSpPr>` +
      `<a:grpSpPr>${xfrm(0, 0, 200, 100).replace('</a:xfrm>', `<a:chOff x="0" y="0"/><a:chExt cx="${200 * EMU}" cy="${100 * EMU}"/></a:xfrm>`)}</a:grpSpPr>` +
      `<a:pic><a:nvPicPr><a:cNvPr id="2" name="p"/><a:cNvPicPr/></a:nvPicPr><a:blipFill><a:blip xmlns:r="${R}" r:embed="rId5"/>` +
      `<a:stretch><a:fillRect/></a:stretch></a:blipFill><a:spPr>${xfrm(0, 0, 40, 60)}${rect}</a:spPr></a:pic>` +
      `<a:sp><a:nvSpPr><a:cNvPr id="3" name="s"/><a:cNvSpPr/></a:nvSpPr><a:spPr>${xfrm(50, 10, 120, 30, ' rot="5400000"')}${rect}` +
      '<a:solidFill><a:srgbClr val="FFEE00"/></a:solidFill></a:spPr>' +
      `<a:txSp><a:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/>${words}</a:txBody><a:useSpRect/></a:txSp></a:sp>` +
      `<a:grpSp><a:nvGrpSpPr><a:cNvPr id="4" name="g"/><a:cNvGrpSpPr/></a:nvGrpSpPr><a:grpSpPr>` +
      `${xfrm(100, 60, 80, 30, turn).replace('</a:xfrm>', `<a:chOff x="0" y="0"/><a:chExt cx="${80 * EMU}" cy="${30 * EMU}"/></a:xfrm>`)}</a:grpSpPr>` +
      `<a:sp><a:nvSpPr><a:cNvPr id="5" name="s"/><a:cNvSpPr/></a:nvSpPr><a:spPr>${xfrm(10, 5, 60, 20)}${rect}</a:spPr></a:sp></a:grpSp>` +
      '</lc:lockedCanvas></a:graphicData>',
  );

const LABEL =
  '<a:p><a:pPr marL="127000" indent="-63500" algn="ctr"><a:lnSpc><a:spcPct val="150000"/></a:lnSpc><a:spcBef><a:spcPts val="600"/></a:spcBef></a:pPr>' +
  '<a:r><a:rPr lang="en-US" sz="1300" b="1" i="1" u="dbl" strike="sngStrike" spc="100"><a:solidFill><a:srgbClr val="7030A0"/></a:solidFill>' +
  '<a:latin typeface="Rockwell"/><a:ea typeface="MS Mincho"/></a:rPr><a:t>Athena &amp; Co</a:t></a:r><a:br/>' +
  '<a:r><a:rPr sz="900" baseline="30000"/><a:t>two</a:t></a:r></a:p>';

const read = (bytes: Uint8Array) => readDocx(bytes).doc;
const written = (doc: FlowDoc) => {
  const { bytes, losses } = writeDocx(doc);
  return { bytes, losses, xml: new TextDecoder().decode(unzipSync(bytes)['word/document.xml']) };
};
const insideBoxes = (xml: string) =>
  [...xml.matchAll(/<w:txbxContent>.*?<\/w:txbxContent>/gsu)].map((m) => m[0]).join('');
/** The shapes of a block sequence, those in text boxes and groups under the ones that hold them. */
const shapesIn = (blocks: ReadonlyArray<BodyElement>): Array<ShapeBlock> =>
  blocks.flatMap((el) => (el.kind === 'shape' ? [el.shape] : []));
const box = (doc: FlowDoc) => shapesIn(doc.body)[0]!;
const textOf = (shape: ShapeBlock) => shape.text!.content;
const paragraphs = (text: ShapeTextBody) =>
  text.content.flatMap((el): Array<Paragraph> => (el.kind === 'paragraph' ? [el.paragraph] : []));

describe('drawings inside a text box, written as .docx', () => {
  const source = read(
    buildDocxFromBody(textBox(`<w:p><w:r>${canvas(LABEL)}</w:r></w:p><w:p/>`), {
      images: { rId5: PNG },
    }),
  );

  it('go back as a locked canvas, not as a shape or a group of Word’s own', () => {
    const { xml, losses } = written(source);
    const inside = insideBoxes(xml);
    expect(inside).toContain('<lc:lockedCanvas');
    expect(inside).not.toMatch(/<(wps|wpg|wpc|pic):/u);
    expect(inside).not.toContain('<wp:anchor');
    expect(losses).toEqual([]);
  });

  it('come back as they were: members, places, turns, fills', () => {
    const copy = shapesIn(textOf(box(read(written(source).bytes))))[0]!;
    const first = shapesIn(textOf(box(source)))[0]!;
    const outline = (s: ShapeBlock): unknown => [
      s.width,
      s.height,
      s.transform,
      s.fill.kind,
      s.children?.map((c) => [c.xPt, c.yPt, 'shape' in c ? outline(c.shape) : 'chart']),
    ];
    expect(first.children).toHaveLength(3);
    expect(outline(copy)).toEqual(outline(first));
  });

  it('keep the turn and the flip of a group among them', () => {
    const turned = read(
      buildDocxFromBody(
        textBox(`<w:p><w:r>${canvas(LABEL, ' rot="1800000" flipH="1"')}</w:r></w:p><w:p/>`),
        { images: { rId5: PNG } },
      ),
    );
    const group = (doc: FlowDoc) => {
      const member = shapesIn(textOf(box(doc)))[0]!.children![2]!;
      if (!('shape' in member)) throw new Error('no group');
      return member.shape.transform;
    };
    expect(group(turned)).toEqual({ rotation60k: 1800000, flipH: true });
    expect(group(read(written(turned).bytes))).toEqual(group(turned));
  });

  it('keep their words, each run as it looked', () => {
    const label = (doc: FlowDoc) => {
      const member = shapesIn(textOf(box(doc)))[0]!.children![1]!;
      if (!('shape' in member)) throw new Error('no shape');
      return member.shape.text!;
    };
    const [was, is] = [label(source), label(read(written(source).bytes))];
    expect(is).toMatchObject({ anchor: 'ctr' });
    const look = (text: ShapeTextBody) =>
      paragraphs(text).map(({ properties: p, runs }) => ({
        p: [p.alignment, p.indentLeft, p.indentFirstLine, p.spacingBefore, p.spacingLine],
        runs: runs.map((r) => [
          r.text,
          r.properties.fontSizePt,
          r.properties.bold,
          r.properties.italic,
          r.properties.underline,
          r.properties.strike,
          r.properties.colorHex,
          r.properties.letterSpacingPt,
          r.properties.fontFamily?.ascii,
          r.properties.fontFamily?.eastAsia,
          r.properties.verticalAlign,
        ]),
      }));
    expect(look(is)).toEqual(look(was));
    expect(look(is)[0]!.runs[0]!.slice(0, 5)).toEqual(['Athena & Co\n', 13, true, true, 'double']);
  });
});

describe('what a text box cannot hold as it is', () => {
  const source = read(
    buildDocxFromBody(textBox('<w:p><w:r><w:t>words</w:t></w:r></w:p>'), {
      images: { rId5: PNG },
    }),
  );
  /** The document with `inside` for its text box's text. */
  const holding = (inside: ReadonlyArray<BodyElement>): FlowDoc => {
    const shape = box(source);
    const text = { ...shape.text!, content: inside };
    return { ...source, body: [{ kind: 'shape', shape: { ...shape, text } }] };
  };
  const [words] = textOf(box(source));
  const note: ShapeBlock = { ...box(source), text: { content: [words!] } };

  it('writes a lone shape as the only member of a canvas', () => {
    const { xml, bytes, losses } = written(holding([{ kind: 'shape', shape: note }, words!]));
    expect(insideBoxes(xml)).not.toContain('<wps:wsp');
    const inner = shapesIn(textOf(box(read(bytes))))[0]!;
    const shape = inner.children?.[0];
    expect(shape && 'shape' in shape && paragraphs(shape.shape.text!)[0]!.runs[0]!.text).toBe(
      'words',
    );
    expect(losses).toEqual([]);
  });

  it('sets a floating drawing in the lines, and says so', () => {
    const float = { horizontal: { relativeFrom: 'page', offsetPt: 90 } } as never;
    const { xml, losses } = written(
      holding([{ kind: 'shape', shape: { ...note, float } }, words!]),
    );
    expect(insideBoxes(xml)).not.toContain('<wp:anchor');
    expect(losses).toMatchObject([
      { severity: 'degraded', detail: 'a floating drawing inside a text box, set in its lines' },
    ]);
  });

  const table = read(
    buildDocxFromBody(
      '<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>',
    ),
  ).body[0]!;

  it('ends in a paragraph where its text ends in a table, as a cell does', () => {
    expect(insideBoxes(written(holding([words!, table])).xml)).toMatch(
      /<\/w:tbl><w:p>(?:(?!<w:t[ >]).)*<\/w:p><\/w:txbxContent>$/u,
    );
    if (table.kind !== 'table') throw new Error('no table');
    const { table: t } = table;
    const [row] = t.rows;
    const cell = { ...row!.cells[0]!, content: [words!, table] };
    const nested = { ...t, rows: [{ ...row!, cells: [cell] }] };
    const { xml } = written({ ...source, body: [{ kind: 'table', table: nested }, words!] });
    expect(xml).toMatch(/<\/w:tbl><w:p>(?:(?!<w:t[ >]).)*<\/w:p><\/w:tc>/u);
  });

  it('keeps the words of a table in such a shape, and says the table is lost', () => {
    const { xml, losses } = written(
      holding([{ kind: 'shape', shape: { ...note, text: { content: [table] } } }, words!]),
    );
    expect(insideBoxes(xml)).toContain('<a:t>cell</a:t>');
    expect(losses).toMatchObject([
      { severity: 'degraded', detail: 'a table in the text of a shape inside a text box' },
    ]);
  });
});
