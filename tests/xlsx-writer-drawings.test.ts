// What lies over the cells of a sheet when it is written as .xlsx: notes, pictures,
// shapes and controls. What is not written is told of.

import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

import { ARIMO } from './fixtures/arimo';
import { buildTinyPng } from './fixtures/build-png';
import { buildXls, rec } from './fixtures/build-xls';
import { buildXlsx } from './fixtures/build-xlsx';
import type { XlsxBuilderOptions } from './fixtures/build-xlsx';
import type { Loss } from '@/core/ir';
import type { Sheet, SheetDoc, SheetImageRef } from '@/core/ir/sheet';
import { ConversionLossError, ResourceStore } from '@/core/ir';
import { createConverter } from '@/index';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';
import { readXlsxToSheetDoc } from '@/excel/xlsx-reader';
import { writeXlsx } from '@/excel/xlsx-writer';

const lossesOf = (options: XlsxBuilderOptions): ReadonlyArray<Loss> =>
  writeXlsx(readXlsxToSheetDoc(buildXlsx(options))).losses;

const NOTES = {
  comments: [
    { ref: 'A1', author: 'Ann', text: 'First' },
    { ref: 'B2', author: 'Ann', text: 'Second' },
  ],
  threadedComments: [
    { ref: 'A1', personId: '{1}', text: 'Asked' },
    { ref: 'A1', personId: '{1}', text: 'Answered' },
  ],
  persons: [{ id: '{1}', name: 'Ann' }],
};

const RED = buildTinyPng(4, 3, [200, 30, 30, 255]);
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const HYPERLINK = `${REL}/hyperlink`;
const BAR_CHART =
  '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"' +
  ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea>' +
  '<c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit>' +
  '<c:ptCount val="1"/><c:pt idx="0"><c:v>5</c:v></c:pt></c:numLit></c:val></c:ser>' +
  '</c:barChart></c:plotArea></c:chart></c:chartSpace>';

/** A workbook with a picture, or with a chart, some of whose drawing's parts are written by hand. */
function withPicture(
  edit: (xml: string) => string,
  link?: string,
  options: XlsxBuilderOptions = { rows: [['a']] },
): Uint8Array {
  const parts = unzipSync(
    buildXlsx(options.sheetChart ? options : { ...options, sheetImage: { pngBytes: RED } }),
  );
  const change = (name: string, by: (xml: string) => string): void => {
    parts[name] = strToU8(by(strFromU8(parts[name]!)));
  };
  change('xl/drawings/drawing1.xml', edit);
  if (link !== undefined) {
    const relationship = `<Relationship Id="rIdL" Type="${HYPERLINK}" ${link}/></Relationships>`;
    change('xl/drawings/_rels/drawing1.xml.rels', (xml) =>
      xml.replace('</Relationships>', relationship),
    );
  }
  return zipSync(parts);
}

const linkPicture = (xml: string): string =>
  xml.replace(
    '<xdr:cNvPr id="2" name="Picture 1"/>',
    '<xdr:cNvPr id="2" name="Picture 1"><a:hlinkClick r:id="rIdL"/></xdr:cNvPr>',
  );

/** The first sheet read, written and read again. */
function again(doc: SheetDoc): {
  readonly sheet: Sheet;
  readonly doc: SheetDoc;
  readonly losses: ReadonlyArray<Loss>;
  readonly part: (name: string) => string;
  readonly names: ReadonlyArray<string>;
} {
  const { bytes, losses } = writeXlsx(doc);
  const parts = unzipSync(bytes);
  const read = readXlsxToSheetDoc(bytes);
  return {
    sheet: read.sheets[0]!,
    doc: read,
    losses,
    part: (name) => strFromU8(parts[name] ?? new Uint8Array()),
    names: Object.keys(parts),
  };
}

/** A tree with these pictures on its only sheet, none of them read from a file. */
function treeWith(images: (put: SheetDoc['resources']) => ReadonlyArray<SheetImageRef>): SheetDoc {
  const { source: _, ...doc } = readXlsxToSheetDoc(buildXlsx({ rows: [['a']] }));
  const resources = new ResourceStore();
  return { ...doc, resources, sheets: [{ ...doc.sheets[0]!, images: images(resources) }] };
}

describe('the pictures of a written sheet', () => {
  it('stand where they stood, held by the same cells, with the same bytes', () => {
    const bytes = withPicture((xml) =>
      xml.replace('<xdr:twoCellAnchor>', '<xdr:twoCellAnchor editAs="oneCell">'),
    );
    const first = readXlsxToSheetDoc(bytes);
    const { sheet, doc, losses, part, names } = again(first);
    expect(losses).toEqual([]);
    expect(sheet.images).toEqual(first.sheets[0]!.images);
    expect(sheet.images?.[0]?.anchor).toEqual({
      from: { col: 1, colOffPt: 0, row: 1, rowOffPt: 0 },
      to: { col: 4, colOffPt: 0, row: 8, rowOffPt: 0 },
      editAs: 'oneCell',
    });
    expect(doc.resources.get(sheet.images![0]!.resourceId)).toEqual(RED);
    expect(names).toContain('xl/media/image1.png');
    expect(part('[Content_Types].xml')).toContain('image/png');
  });

  it('keep the part of them that is shown, their turn and their mirroring', () => {
    const first = readXlsxToSheetDoc(
      withPicture((xml) =>
        xml
          .replace('<a:stretch>', '<a:srcRect l="25000" t="10000" r="-5000"/><a:stretch>')
          .replace('<a:xfrm>', '<a:xfrm rot="5400000" flipH="1">'),
      ),
    );
    const { sheet, part } = again(first);
    expect(part('xl/drawings/drawing1.xml')).toContain(
      '<a:srcRect l="25000" t="10000" r="-5000"/>',
    );
    expect(sheet.images).toEqual(first.sheets[0]!.images);
    expect(sheet.images?.[0]).toMatchObject({ rotation60k: 5400000, flipH: true });
  });

  it('are held by the cells under them where only their place in points is known', () => {
    const at = { xPt: 60, yPt: 40, widthPt: 90, heightPt: 30 };
    const { sheet } = again(
      treeWith((store) => [{ resourceId: store.put(RED), ...at, rotation60k: 5400000 }]),
    );
    const [image] = sheet.images!;
    expect(image?.anchor).toMatchObject({ from: { col: 1, row: 0 }, to: { col: 2, row: 6 } });
    for (const key of ['xPt', 'yPt', 'widthPt', 'heightPt'] as const) {
      expect(image?.[key]).toBeCloseTo(at[key], 3);
    }
  });

  it('share the part of the same bytes', () => {
    const { sheet, names } = again(
      treeWith((store) => {
        const resourceId = store.put(RED);
        const size = { widthPt: 20, heightPt: 20 };
        return [
          { resourceId, xPt: 0, yPt: 0, ...size },
          { resourceId, xPt: 90, yPt: 0, ...size },
        ];
      }),
    );
    expect(sheet.images).toHaveLength(2);
    expect(names.filter((name) => name.startsWith('xl/media/'))).toEqual(['xl/media/image1.png']);
  });

  it('keep what they show in words, and where they lead', () => {
    const named = (xml: string): string =>
      linkPicture(xml).replace(
        'name="Picture 1"',
        'name="Picture 1" descr="A &quot;red&quot; box"',
      );
    const outside = 'Target="https://example.org/?a=1&amp;b=2" TargetMode="External"';
    const { sheet } = again(readXlsxToSheetDoc(withPicture(named, outside)));
    expect(sheet.images?.[0]).toMatchObject({
      altText: 'A "red" box',
      link: { href: 'https://example.org/?a=1&b=2' },
    });
    const { sheet: inside, part } = again(
      readXlsxToSheetDoc(withPicture(linkPicture, `Target="#'My sheet'!A1"`)),
    );
    expect(inside.images?.[0]?.link).toEqual({ anchor: "'My sheet'!A1" });
    expect(part('xl/drawings/_rels/drawing1.xml.rels')).not.toContain('External');
  });

  it('lead nowhere where the address would run something, and that is told', () => {
    const script = 'Target="javascript:alert(1)" TargetMode="External"';
    const { sheet, losses, part } = again(readXlsxToSheetDoc(withPicture(linkPicture, script)));
    expect(sheet.images).toHaveLength(1);
    expect(sheet.images?.[0]?.link).toBeUndefined();
    expect(part('xl/drawings/_rels/drawing1.xml.rels')).not.toContain('javascript');
    expect(losses).toContainEqual({
      severity: 'degraded',
      feature: 'hyperlinks',
      detail: '1 drawing(s) are written without their link, whose target has a disallowed scheme',
      where: 'sheet "Sheet1"',
    });
  });

  it('are left out and told of where a workbook cannot hold their bytes', () => {
    const bytes = new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8]);
    const { sheet, losses } = again(
      treeWith((store) => [{ resourceId: store.put(bytes), widthPt: 20, heightPt: 20 }]),
    );
    expect(sheet.images).toBeUndefined();
    expect(losses).toContainEqual({
      severity: 'dropped',
      feature: 'images',
      detail: '1 picture(s) of a kind a workbook cannot hold are not written',
      where: 'sheet "Sheet1"',
    });
  });

  it('are painted over and under the charts as before', () => {
    const first = readXlsxToSheetDoc(
      buildXlsx({ rows: [[1]], sheetChart: { chartXml: BAR_CHART } }),
    );
    const { source: _, ...doc } = first;
    const resources = new ResourceStore();
    const resourceId = resources.put(RED);
    const size = { widthPt: 20, heightPt: 20, xPt: 0, yPt: 0 };
    const [sheet] = doc.sheets;
    const { part } = again({
      ...doc,
      resources,
      sheets: [
        {
          ...sheet!,
          charts: [{ ...sheet!.charts![0]!, order: 1 }],
          images: [
            { resourceId, ...size, order: 2 },
            { resourceId, ...size, order: 0 },
          ],
        },
      ],
    });
    const written = part('xl/drawings/drawing1.xml');
    expect(written.match(/<xdr:(?:pic|graphicFrame)\b/g)).toEqual([
      '<xdr:pic',
      '<xdr:graphicFrame',
      '<xdr:pic',
    ]);
    const ids = [...written.matchAll(/<xdr:cNvPr id="(\d+)"/g)].map((m) => m[1]);
    expect(new Set(ids).size).toBe(3);
  });

  it('are told of where the file only names a place outside of it', () => {
    const losses: Array<Loss> = [];
    readXlsxToSheetDoc(
      withPicture((xml) => xml.replace('r:embed="rId1"', 'r:link="rId1"')),
      losses,
    );
    expect(losses).toContainEqual({
      severity: 'dropped',
      feature: 'images',
      detail: '1 picture(s) the file only names, outside of it, are not read',
      where: 'sheet "Sheet1"',
    });
  });

  it('show their words and their link on a page', async () => {
    const outside = 'Target="https://example.org/" TargetMode="External"';
    const bytes = withPicture(
      (xml) => linkPicture(xml).replace('name="Picture 1"', 'name="Picture 1" title="A box"'),
      outside,
    );
    const html = strFromU8((await createConverter().convert(bytes, { to: 'html' })).bytes);
    expect(html).toMatch(/<a [^>]*href="https:\/\/example\.org\/"[^>]*>\s*<img[^>]* alt="A box"/);
    const pdf = strFromU8(
      (await createConverter().convert(bytes, { to: 'pdf', fonts: ARIMO })).bytes,
      true,
    );
    expect(pdf).toContain('/URI (https://example.org/)');
  });
});

describe('the charts of a written sheet', () => {
  const said = (target: string): Uint8Array =>
    withPicture(
      (xml) =>
        xml
          .replace('<xdr:wsDr ', `<xdr:wsDr xmlns:r="${REL}" `)
          .replace(
            '<xdr:cNvPr id="2" name="Chart 1"/>',
            '<xdr:cNvPr id="2" name="Chart 1" descr="Sales &amp; costs"><a:hlinkClick r:id="rIdL"/></xdr:cNvPr>',
          ),
      target,
      { rows: [[1]], sheetChart: { chartXml: BAR_CHART } },
    );
  const outside = 'Target="https://example.org/" TargetMode="External"';

  it('keep what they show in words, and where they lead', () => {
    const { sheet, part } = again(readXlsxToSheetDoc(said(outside)));
    expect(sheet.charts).toMatchObject([
      { altText: 'Sales & costs', link: { href: 'https://example.org/' } },
    ]);
    expect(part('xl/drawings/drawing1.xml')).toContain(' descr="Sales &amp; costs"');
    const place = again(readXlsxToSheetDoc(said('Target="#Sheet1!A1"')));
    expect(place.sheet.charts?.[0]?.link).toEqual({ anchor: 'Sheet1!A1' });
  });

  it('show their words and their link on a page', async () => {
    const html = strFromU8((await createConverter().convert(said(outside), { to: 'html' })).bytes);
    expect(html).toMatch(
      /<a href="https:\/\/example\.org\/"><svg[^>]* aria-label="Sales &amp; costs"/,
    );
    const { bytes } = await createConverter().convert(said(outside), { to: 'pdf', fonts: ARIMO });
    expect(strFromU8(bytes, true)).toContain('/URI (https://example.org/)');
    const svg = strFromU8(
      (await createConverter().convert(said(outside), { to: 'svg', fonts: ARIMO })).bytes,
    );
    expect(svg).toMatch(/<a href="https:\/\/example\.org\/" aria-label="Sales &amp; costs"/);
    const inside = said('Target="#Sheet1!A1"');
    const page = strFromU8((await createConverter().convert(inside, { to: 'html' })).bytes);
    expect(page).not.toContain('<a ');
  });
});

describe('a picture with a link that a page break parts', () => {
  it('is clicked on each page where it shows', async () => {
    const outside = 'Target="https://example.org/" TargetMode="External"';
    const rows = Array.from({ length: 8 }, (_, i) => [i]);
    const book = withPicture(linkPicture, outside, { rows, rowBreaks: [4] });
    const { bytes } = await createConverter().convert(book, { to: 'pdf', fonts: ARIMO });
    const rects = [...strFromU8(bytes, true).matchAll(/\/Rect \[([^\]]+)\]/g)].map((m) =>
      m[1]!.trim().split(/\s+/).map(Number),
    );
    // Rows 2 to 4 on the first page, 5 to 8 on the next: three of 15 points and four.
    expect(rects.map(([, y0, , y1]) => Math.round(y1! - y0!))).toEqual([45, 60]);
  });
});

describe('the pictures of an .xls that stand for something else', () => {
  /** §2.4.181 — a picture object with these flags, whose parts after them are these. */
  const pictureObject = (
    flags: number,
    ...parts: ReadonlyArray<ReadonlyArray<number>>
  ): Uint8Array =>
    rec(
      0x005d,
      Uint8Array.from([
        ...[0x15, 0, 0x12, 0, 0x08, 0, 1, 0, ...new Array<number>(14).fill(0)],
        ...[0x07, 0, 2, 0, 2, 0, 0x08, 0, 2, 0, flags, 0],
        ...parts.flat(),
        ...[0, 0, 0, 0],
      ]),
    );
  const MACRO = [0x04, 0, 6, 0, 1, 2, 3, 4, 5, 6];
  const SOURCE = [0x09, 0, 4, 0, 0, 0, 0, 0];
  const lossesOfObject = (object: Uint8Array): ReadonlyArray<string> =>
    writeXlsx(
      readXlsToSheetDoc(buildXls({ sheets: [{ name: 'S', records: [object] }] })),
    ).losses.map(({ feature, detail }) => `${feature}: ${detail}`);

  it.each([
    [0x01, 'the data of its embedded objects'],
    [0x02, 'links of pictures to other programs'],
    // 15228.xls has one of these.
    [0x31, 'ActiveX controls behind their pictures'],
    [0x81, 'links of pictures to the cells they show'],
  ])('are told of, and so are their macros: flags %i', (flags, what) => {
    const told = (all: string): Array<string> => [
      `unread: the workbook also has ${all}; none of it is written`,
    ];
    expect(lossesOfObject(pictureObject(flags, SOURCE))).toEqual(told(what));
    expect(lossesOfObject(pictureObject(flags, MACRO, SOURCE))).toEqual(
      told(`the macros its drawings run, ${what}`),
    );
  });

  it('and a picture that is only a picture is not', () => {
    expect(lossesOfObject(pictureObject(1))).toEqual([]);
  });
});

describe('the notes of a written sheet', () => {
  const RICH =
    '<text><r><rPr><b/><sz val="9"/><color indexed="81"/><rFont val="Tahoma"/><family val="2"/>' +
    '</rPr><t>Ann:</t></r><r><rPr><sz val="9"/><color rgb="FFFF0000"/><rFont val="Tahoma"/></rPr>' +
    '<t xml:space="preserve">\nLook &amp; see</t></r></text>';
  /** §19 — a note's shape: its cell, its box and what else its data says. */
  const shape = (row: number, column: number, anchor: string, more = ''): string =>
    `<v:shape id="_x0000_s${1025 + row}" type="#_x0000_t202" fillcolor="#ccffcc"` +
    ' strokecolor="#0000ff"><v:shadow on="t"/><x:ClientData ObjectType="Note">' +
    `<x:Anchor>${anchor}</x:Anchor><x:Row>${row}</x:Row><x:Column>${column}</x:Column>` +
    `${more}</x:ClientData></v:shape>`;

  function withNotes(comments: string, shapes: string): SheetDoc {
    const parts = unzipSync(
      buildXlsx({ rows: [['a', 'b']], comments: [{ ref: 'A1', author: 'Ann', text: 'x' }] }),
    );
    parts['xl/comments1.xml'] = strToU8(
      '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        `<authors><author>Ann</author><author>Bo &lt;b@c&gt;</author></authors>` +
        `<commentList>${comments}</commentList></comments>`,
    );
    const rels = 'xl/worksheets/_rels/sheet1.xml.rels';
    const VML = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing';
    parts[rels] = strToU8(
      strFromU8(parts[rels]!).replace(
        '</Relationships>',
        `<Relationship Id="rIdV" Type="${VML}" Target="../drawings/v.vml"/></Relationships>`,
      ),
    );
    parts['xl/worksheets/sheet1.xml'] = strToU8(
      strFromU8(parts['xl/worksheets/sheet1.xml']!).replace(
        '</worksheet>',
        '<legacyDrawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdV"/></worksheet>',
      ),
    );
    parts['xl/drawings/v.vml'] = strToU8(
      '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"' +
        ` xmlns:x="urn:schemas-microsoft-com:office:excel">${shapes}</xml>`,
    );
    return readXlsxToSheetDoc(zipSync(parts));
  }

  it('say what they said, in the same fonts, by the same authors', () => {
    const first = withNotes(
      `<comment ref="A1" authorId="0">${RICH}</comment>` +
        '<comment ref="B1" authorId="1"><text><t>Plain</t></text></comment>',
      '',
    );
    const { sheet, losses } = again(first);
    expect(first.sheets[0]!.comments).toHaveLength(2);
    expect(sheet.comments?.map(({ hiddenBox: _, ...said }) => said)).toEqual(
      first.sheets[0]!.comments,
    );
    expect(losses).toEqual([]);
  });

  it('stand in the boxes they stood in, shown or not, painted the same', () => {
    const notes = ['A1', 'B1', 'A2']
      .map((ref) => `<comment ref="${ref}" authorId="0"><text><t>x</t></text></comment>`)
      .join('');
    const first = withNotes(
      notes,
      shape(0, 0, '1, 12, 0, 4, 3, 20, 5, 8', '<x:TextHAlign>Center</x:TextHAlign>') +
        shape(0, 1, '4, 0, 2, 0, 6, 0, 9, 0', '<x:TextVAlign>Bottom</x:TextVAlign><x:Visible/>'),
    );
    const { sheet, part } = again(first);
    const [hidden, shown, unboxed] = first.sheets[0]!.comments!;
    expect(hidden).toMatchObject({ hiddenBox: { fillHex: 'CCFFCC', textAlign: 'center' } });
    expect(shown).toMatchObject({ shown: { lineHex: '0000FF', textAnchor: 'b' } });
    expect(unboxed?.hiddenBox).toBeUndefined();
    expect(sheet.comments?.slice(0, 2)).toEqual([hidden, shown]);
    // One without a box gets what Excel gives a new note.
    const boxes = part('xl/drawings/vmlDrawing1.vml');
    expect([...boxes.matchAll(/<x:Anchor>([^<]*)</g)].map((m) => m[1])).toEqual([
      '1, 12, 0, 4, 3, 20, 5, 8',
      '4, 0, 2, 0, 6, 0, 9, 0',
      '1, 15, 0, 10, 3, 15, 4, 4',
    ]);
    expect(part('xl/worksheets/sheet1.xml')).toContain('<legacyDrawing r:id="rIdBoxes"/>');
    expect(part('[Content_Types].xml')).toContain('Extension="vml"');
  });

  it('number their boxes apart from those of other sheets', () => {
    const { source: _, ...doc } = readXlsxToSheetDoc(buildXlsx({ rows: [['a']] }));
    const comments = [{ ref: 'A1', text: 'x', threaded: false }];
    const { part } = again({
      ...doc,
      sheets: ['One', 'Two'].map((name) => ({ ...doc.sheets[0]!, name, comments })),
    });
    const ids = [1, 2].map(
      (n) => /<v:shape id="([^"]*)"/.exec(part(`xl/drawings/vmlDrawing${n}.vml`))?.[1],
    );
    expect(ids).toEqual(['_x0000_s1025', '_x0000_s2049']);
  });

  it('hold a conversation under the names of who spoke, which is told', () => {
    const { sheet, losses } = again(readXlsxToSheetDoc(buildXlsx({ rows: [['a']], ...NOTES })));
    expect(sheet.comments?.map(({ ref, text }) => ({ ref, text }))).toEqual([
      { ref: 'A1', text: 'Asked\nAnn: Answered' },
      { ref: 'B2', text: 'Second' },
    ]);
    expect(losses).toEqual([
      {
        severity: 'degraded',
        feature: 'comments',
        detail: '1 conversation(s) are written as notes, without their dates',
        where: 'sheet "Sheet1"',
      },
    ]);
  });
});

describe('what a written sheet lacks', () => {
  it('tells of a note that names no cell', () => {
    const { source: _, ...doc } = readXlsxToSheetDoc(buildXlsx({ rows: [['a']] }));
    const comments = [{ ref: '#REF!', text: 'x', threaded: false }];
    const { losses } = writeXlsx({ ...doc, sheets: [{ ...doc.sheets[0]!, comments }] });
    expect(losses).toEqual([
      {
        severity: 'dropped',
        feature: 'comments',
        detail: '1 note(s) that name no cell are not written',
        where: 'sheet "Sheet1"',
      },
    ]);
  });

  it('tells of its controls', () => {
    const formControls = [{ name: 'Check Box 1', objectType: 'CheckBox', checked: true }];
    expect(lossesOf({ rows: [['a']], formControls })).toContainEqual({
      severity: 'dropped',
      feature: 'shapes',
      detail: '1 control(s) are not written',
      where: 'sheet "Sheet1"',
    });
  });

  it('says nothing of a sheet that has only cells', () => {
    expect(lossesOf({ rows: [['a']] })).toEqual([]);
  });

  it('is refused by strict as .xlsx and not as PDF', async () => {
    const rawShapeXml =
      '<xdr:sp macro="Book!Go"><xdr:nvSpPr><xdr:cNvPr id="2" name="Go"/><xdr:cNvSpPr/></xdr:nvSpPr>' +
      '<xdr:spPr><a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="FFC000"/></a:solidFill>' +
      '</xdr:spPr></xdr:sp>';
    const bytes = buildXlsx({ rows: [['a']], sheetShape: { rawShapeXml } });
    const refused = createConverter().convert(bytes, { to: 'xlsx', strict: true });
    await expect(refused).rejects.toBeInstanceOf(ConversionLossError);
    const page = await createConverter().convert(bytes, { to: 'pdf', strict: true, fonts: ARIMO });
    expect(page.losses).toEqual([]);
  });
});
