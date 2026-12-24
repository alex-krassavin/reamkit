import { describe, expect, it } from 'vitest';

import { NORMAL_TABLE_STYLE, buildDocxFromBody } from './fixtures/build-docx';
import { buildTinyPng } from './fixtures/build-png';
import type { FlowDoc } from '@/core/ir/flow';
import type { Chart, NumberingLevel, ShapeTextBody } from '@/core/document-model';
import { Ream } from '@/core/converter/ream';
import { ResourceStore, pt } from '@/core/ir';
import { OpcPackage } from '@/core/opc';
import { EMPTY_STYLE_SHEET } from '@/core/style-cascade';
import { writeDocx } from '@/word/docx-writer';
import { readDocx } from '@/word/docx-reader';
import { FLOAT_CARRIER, shapeBlock } from '@/pdf-reader/flow-build';

const decode = (b: Uint8Array) => new TextDecoder().decode(b);

const BODY =
  '<w:p><w:r><w:t>first paragraph</w:t></w:r></w:p>' +
  '<w:p><w:r><w:t xml:space="preserve">spaced  &amp; escaped &lt;text&gt;</w:t></w:r></w:p>' +
  '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
  '<w:pgMar w:top="1440" w:right="1080" w:bottom="1440" w:left="1080"/></w:sectPr>';

describe('docx writer (E-DOCX D2 skeleton)', () => {
  it('round-trips text and page geometry through its own reader', () => {
    const { doc: flow } = readDocx(buildDocxFromBody(BODY));
    const { bytes, losses } = writeDocx(flow);
    expect(losses).toHaveLength(0);

    const { doc: again } = readDocx(bytes);
    const texts = again.body.flatMap((el) =>
      el.kind === 'paragraph' ? [el.paragraph.runs.map((r) => r.text).join('')] : [],
    );
    expect(texts).toEqual(['first paragraph', 'spaced  & escaped <text>']);
    // Page geometry survives (A4 portrait, custom margins).
    const sect = again.sections[0]?.properties ?? again.section;
    expect(sect?.pageSize?.width).toBeCloseTo(11906 / 20, 1);
    expect(sect?.margins?.left).toBeCloseTo(54, 1);
  });

  it('is exposed as the docx target on Ream.convert', async () => {
    const src = buildDocxFromBody('<w:p><w:r><w:t>via facade</w:t></w:r></w:p>');
    const out = await Ream.parse(src).convert('docx');
    const pkg = OpcPackage.open(out);
    expect(decode(pkg.getMainDocument().data)).toContain('via facade');
  });

  it('is deterministic', () => {
    const { doc: flow } = readDocx(buildDocxFromBody(BODY));
    expect([...writeDocx(flow).bytes]).toEqual([...writeDocx(flow).bytes]);
  });

  it('round-trips run formatting (bold/italic/size/color/valign) as direct rPr', () => {
    const body =
      '<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="240" w:after="120"/>' +
      '<w:ind w:left="720" w:firstLine="360"/></w:pPr>' +
      '<w:r><w:rPr><w:b/><w:i/><w:sz w:val="28"/><w:color w:val="FF0000"/></w:rPr>' +
      '<w:t>styled</w:t></w:r>' +
      '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>sup</w:t></w:r></w:p>';
    const { doc: flow } = readDocx(buildDocxFromBody(body));
    const { doc: again } = readDocx(writeDocx(flow).bytes);

    const para = again.body[0];
    if (para?.kind !== 'paragraph') throw new Error('expected paragraph');
    const pPr = para.paragraph.properties as Record<string, unknown>;
    expect(pPr.alignment).toBe('center');
    expect(pPr.spacingBefore).toBeCloseTo(12, 1); // 240 twips
    expect(pPr.spacingAfter).toBeCloseTo(6, 1);
    expect(pPr.indentLeft).toBeCloseTo(36, 1); // 720 twips
    expect(pPr.indentFirstLine).toBeCloseTo(18, 1);

    const r0 = para.paragraph.runs[0]!.properties as Record<string, unknown>;
    expect(r0.bold).toBe(true);
    expect(r0.italic).toBe(true);
    expect(r0.fontSizePt).toBeCloseTo(14, 1); // sz=28 half-points
    expect(r0.colorHex).toBe('FF0000');
    const r1 = para.paragraph.runs[1]!.properties as Record<string, unknown>;
    expect(r1.verticalAlign).toBe('superscript');
  });

  it('round-trips capitals and small capitals (§17.3.2.5, §17.3.2.33)', () => {
    // Read and never written: tdf104354's heading, set in capitals, and
    // FDO77715's small capitals came back in the case they were typed in.
    const body =
      '<w:p><w:r><w:rPr><w:caps/></w:rPr><w:t>caps</w:t></w:r>' +
      '<w:r><w:rPr><w:smallCaps/></w:rPr><w:t>small</w:t></w:r>' +
      '<w:r><w:t>plain</w:t></w:r></w:p>';
    const { doc: again } = readDocx(writeDocx(readDocx(buildDocxFromBody(body)).doc).bytes);
    const para = again.body[0];
    if (para?.kind !== 'paragraph') throw new Error('expected paragraph');
    const props = para.paragraph.runs.map((r) => r.properties as Record<string, unknown>);
    expect(props.map((p) => p.caps === true)).toEqual([true, false, false]);
    expect(props.map((p) => p.smallCaps === true)).toEqual([false, true, false]);
  });

  it('writes a line spaced in lines back in 240ths of a line, as it was read (§17.3.1.33)', () => {
    // Word's own Normal sets its lines 1.08 apart (259); written as twelfths
    // of a point it came back 0.65 of a line (155), each line over the last.
    for (const [line, rule] of [
      [259, 'auto'],
      [360, 'auto'],
      [300, 'exact'],
    ] as const) {
      const body = `<w:p><w:pPr><w:spacing w:line="${line}" w:lineRule="${rule}"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>`;
      const written = writeDocx(readDocx(buildDocxFromBody(body)).doc).bytes;
      expect(decode(OpcPackage.open(written).getMainDocument().data)).toContain(
        `<w:spacing w:line="${line}" w:lineRule="${rule}"/>`,
      );
    }
  });

  it('writes a line break back as w:br, not as a newline inside w:t (§17.3.3.1)', () => {
    // Inside `w:t` a newline is whitespace: read and written again, an
    // address's lines ran together.
    const body =
      '<w:p><w:r><w:t>One street</w:t><w:br/><w:t>Two town</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>Left</w:t></w:r><w:r><w:br w:type="column"/></w:r><w:r><w:t>Right</w:t></w:r></w:p>';
    const written = writeDocx(readDocx(buildDocxFromBody(body)).doc).bytes;
    const xml = decode(OpcPackage.open(written).getMainDocument().data);
    expect(xml).toContain(
      '<w:t xml:space="preserve">One street</w:t><w:br/><w:t xml:space="preserve">Two town</w:t>',
    );
    expect(xml).toContain('<w:br w:type="column"/>');
    expect(xml).not.toMatch(/<w:t[^>]*>[^<]*\n/u);
    const again = readDocx(written).doc.body[0];
    if (again?.kind !== 'paragraph') throw new Error('a paragraph');
    expect(again.paragraph.runs.map((r) => r.text).join('')).toBe('One street\nTwo town');
  });

  it('omits default-valued properties (no rPr/pPr noise for plain text)', () => {
    const { doc: flow } = readDocx(buildDocxFromBody('<w:p><w:r><w:t>plain</w:t></w:r></w:p>'));
    const xml = new TextDecoder().decode(
      OpcPackage.open(writeDocx(flow).bytes).getMainDocument().data,
    );
    expect(xml).toContain('<w:p><w:r><w:t xml:space="preserve">plain</w:t></w:r></w:p>');
    expect(xml).not.toContain('<w:rPr>');
    expect(xml).not.toContain('<w:pPr>');
  });

  it('round-trips a numbered list: numPr + numbering.xml, markers regenerated', () => {
    const numberingXml =
      '<w:abstractNum w:abstractNumId="0">' +
      '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
      '<w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>' +
      '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/>' +
      '<w:lvlText w:val="%2)"/></w:lvl>' +
      '</w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
    const li = (ilvl: number, t: string) =>
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="1"/></w:numPr></w:pPr>` +
      `<w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
    const body = li(0, 'first') + li(0, 'second') + li(1, 'nested');
    const { doc: flow } = readDocx(buildDocxFromBody(body, { numberingXml }));
    const { bytes } = writeDocx(flow);

    // The package carries numbering.xml.
    const pkg = OpcPackage.open(bytes);
    expect(pkg.getPart('word/numbering.xml')).toBeDefined();

    const { doc: again } = readDocx(bytes);
    const paras = again.body.flatMap((el) => (el.kind === 'paragraph' ? [el.paragraph] : []));
    // Each paragraph keeps its list reference (numId/ilvl).
    expect(paras[0]!.properties.numbering).toMatchObject({ numId: '1', ilvl: 0 });
    expect(paras[2]!.properties.numbering).toMatchObject({ numId: '1', ilvl: 1 });
    // Markers regenerate identically — and exactly once (no doubling).
    expect(paras[0]!.runs.map((r) => r.text).join('')).toBe('1.\tfirst');
    expect(paras[2]!.runs.map((r) => r.text).join('')).toBe('a)\tnested');
  });

  it('round-trips what follows each marker (§17.9.29)', () => {
    // Left out of numbering.xml, a level's space or nothing re-read as a tab.
    const lvl = (suff: string) =>
      '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
      `<w:suff w:val="${suff}"/><w:lvlText w:val="%1."/></w:lvl>`;
    const numberingXml =
      `<w:abstractNum w:abstractNumId="0">${lvl('space')}</w:abstractNum>` +
      `<w:abstractNum w:abstractNumId="1">${lvl('nothing')}</w:abstractNum>` +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
      '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>';
    const li = (numId: number, t: string) =>
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr></w:pPr>` +
      `<w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
    const { doc: flow } = readDocx(
      buildDocxFromBody(li(1, 'spaced') + li(2, 'tight'), { numberingXml }),
    );
    const { doc: again } = readDocx(writeDocx(flow).bytes);
    const texts = again.body.flatMap((el) =>
      el.kind === 'paragraph' ? [el.paragraph.runs.map((r) => r.text).join('')] : [],
    );
    expect(texts).toEqual(['1. spaced', '1.tight']);
  });

  it('omits numbering.xml when the document has no lists', () => {
    const { doc: flow } = readDocx(buildDocxFromBody('<w:p><w:r><w:t>plain</w:t></w:r></w:p>'));
    const pkg = OpcPackage.open(writeDocx(flow).bytes);
    expect(pkg.getPart('word/numbering.xml')).toBeUndefined();
  });

  it('round-trips an external hyperlink: w:hyperlink r:id + external rel', () => {
    const body =
      '<w:p><w:r><w:t xml:space="preserve">see </w:t></w:r>' +
      '<w:hyperlink r:id="rId50"><w:r><w:t>the site</w:t></w:r></w:hyperlink>' +
      '<w:r><w:t xml:space="preserve"> now</w:t></w:r></w:p>';
    const { doc: flow } = readDocx(
      buildDocxFromBody(body, { hyperlinks: { rId50: 'https://reamkit.dev' } }),
    );
    const { bytes } = writeDocx(flow);
    const { doc: again } = readDocx(bytes);

    const para = again.body[0];
    if (para?.kind !== 'paragraph') throw new Error('expected paragraph');
    const linked = para.paragraph.runs.find((r) => r.text === 'the site');
    expect(linked?.href).toBe('https://reamkit.dev');
    // The surrounding runs are not linked.
    expect(para.paragraph.runs.find((r) => r.text === 'see ')?.href).toBeUndefined();
  });

  it('round-trips an internal anchor link: w:hyperlink w:anchor (no rel)', () => {
    const body =
      '<w:p><w:hyperlink w:anchor="target"><w:r><w:t>jump</w:t></w:r></w:hyperlink></w:p>' +
      '<w:p><w:bookmarkStart w:id="1" w:name="target"/><w:r><w:t>here</w:t></w:r>' +
      '<w:bookmarkEnd w:id="1"/></w:p>';
    const { doc: flow } = readDocx(buildDocxFromBody(body));
    const { doc: again } = readDocx(writeDocx(flow).bytes);

    const linkPara = again.body[0];
    if (linkPara?.kind !== 'paragraph') throw new Error('expected paragraph');
    expect(linkPara.paragraph.runs[0]!.anchor).toBe('target');
    expect(linkPara.paragraph.runs[0]!.href).toBeUndefined();
    // The bookmark survives onto its paragraph.
    const targetPara = again.body[1];
    if (targetPara?.kind !== 'paragraph') throw new Error('expected paragraph');
    expect(targetPara.paragraph.bookmarks).toContain('target');
  });

  it('numbering and hyperlink relationships share one rId space', () => {
    const numberingXml =
      '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/>' +
      '<w:lvlText w:val="%1."/></w:lvl></w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
    const body =
      '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
      '<w:r><w:t>item</w:t></w:r></w:p>' +
      '<w:p><w:hyperlink r:id="rId50"><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p>';
    const { doc: flow } = readDocx(
      buildDocxFromBody(body, { numberingXml, hyperlinks: { rId50: 'https://x.test' } }),
    );
    const { doc: again } = readDocx(writeDocx(flow).bytes);
    // Both survive — distinct rIds in document.xml.rels.
    const linkPara = again.body[1];
    expect(linkPara?.kind === 'paragraph' && linkPara.paragraph.runs[0]!.href).toBe(
      'https://x.test',
    );
    const listPara = again.body[0];
    expect(listPara?.kind === 'paragraph' && listPara.paragraph.properties.numbering?.numId).toBe(
      '1',
    );
  });

  it('states a table’s properties even when it has none — Word requires them', () => {
    // §17.4 CT_Tbl declares w:tblPr minOccurs="1". A table read from a real
    // document always carries SOMETHING, so this went unseen until one was
    // reconstructed from a PDF's glyph positions and carried nothing at all:
    // Word turned the file away, and nothing in the report said why.
    const bare =
      '<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:p><w:r><w:t>only text</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
    const { doc } = readDocx(buildDocxFromBody(bare));
    const xml = decode(OpcPackage.open(writeDocx(doc).bytes).getPart('word/document.xml')!);
    expect(xml).toContain('<w:tbl><w:tblPr>');
    // Every table in the output, without exception.
    expect(/<w:tbl>(?!<w:tblPr>)/.test(xml)).toBe(false);
  });

  it('round-trips a table: grid, borders, shading, header row', () => {
    const body =
      '<w:tbl><w:tblPr>' +
      '<w:tblBorders><w:top w:val="single" w:sz="8" w:color="FF0000"/>' +
      '<w:insideH w:val="single" w:sz="4"/></w:tblBorders>' +
      '</w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
      '<w:tr><w:trPr><w:tblHeader/></w:trPr>' +
      '<w:tc><w:tcPr><w:shd w:val="clear" w:fill="4472C4"/></w:tcPr><w:p><w:r><w:t>H1</w:t></w:r></w:p></w:tc>' +
      '<w:tc><w:p><w:r><w:t>H2</w:t></w:r></w:p></w:tc></w:tr>' +
      '<w:tr><w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc>' +
      '<w:tc><w:p><w:r><w:t>b</w:t></w:r></w:p></w:tc></w:tr>' +
      '</w:tbl>';
    const { doc: flow } = readDocx(buildDocxFromBody(body));
    const { doc: again } = readDocx(writeDocx(flow).bytes);

    const tbl = again.body.find((el) => el.kind === 'table');
    if (tbl?.kind !== 'table') throw new Error('expected table');
    const t = tbl.table;
    expect(t.grid.map((w) => Math.round(w))).toEqual([100, 150]); // 2000/3000 twips
    expect(t.properties.borders?.top).toMatchObject({ style: 'single', colorHex: 'FF0000' });
    expect(t.properties.borders?.top?.width).toBeCloseTo(1, 1); // sz=8 eighths
    expect(t.rows[0]!.properties.isHeader).toBe(true);
    expect(t.rows[0]!.cells[0]!.properties.shading?.colorHex).toBe('4472C4');
    const cellText = (r: number, c: number) => {
      const cell = t.rows[r]!.cells[c]!.content[0]!;
      return cell.kind === 'paragraph' ? cell.paragraph.runs.map((x) => x.text).join('') : '';
    };
    expect(cellText(0, 0)).toBe('H1');
    expect(cellText(1, 1)).toBe('b');
  });

  it('round-trips column/row spans (gridSpan + vMerge)', () => {
    const body =
      '<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>wide</w:t></w:r></w:p></w:tc></w:tr>' +
      '<w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>tall</w:t></w:r></w:p></w:tc>' +
      '<w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr>' +
      '<w:tr><w:tc><w:tcPr><w:vMerge w:val="continue"/></w:tcPr><w:p/></w:tc>' +
      '<w:tc><w:p><w:r><w:t>y</w:t></w:r></w:p></w:tc></w:tr>' +
      '</w:tbl>';
    const { doc: flow } = readDocx(buildDocxFromBody(body));
    const { doc: again } = readDocx(writeDocx(flow).bytes);
    const tbl = again.body.find((el) => el.kind === 'table');
    if (tbl?.kind !== 'table') throw new Error('expected table');
    const t = tbl.table;
    expect(t.rows[0]!.cells[0]!.properties.colSpan).toBe(2);
    expect(t.rows[1]!.cells[0]!.properties.merge).toBe('start');
    expect(t.rows[2]!.cells[0]!.properties.merge).toBe('end');
  });

  it('round-trips w:cs, which puts a run’s every character in its complex-script font', () => {
    // §17.3.2.7 — dropped, the Thai of a run Word sets in its cs font came back
    // set in its hAnsi one.
    const body =
      '<w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Tahoma"/><w:cs/></w:rPr>' +
      '<w:t>กขค</w:t></w:r><w:r><w:t>abc</w:t></w:r></w:p>';
    const { doc: flow } = readDocx(buildDocxFromBody(body));
    const { doc: again } = readDocx(writeDocx(flow).bytes);
    const para = again.body.find((el) => el.kind === 'paragraph');
    if (para?.kind !== 'paragraph') throw new Error('expected paragraph');
    expect(para.paragraph.runs.map((r) => [r.text, r.properties.complexScript])).toEqual([
      ['กขค', true],
      ['abc', undefined],
    ]);
  });

  it('round-trips the mark of a paragraph that is no list item (§17.3.1.29)', () => {
    // The mark sets the line of an empty paragraph: written for list items
    // alone, tdf124398_groupshapeChart.docx's empty 12pt lines came back 11pt.
    const body =
      '<w:p><w:pPr><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/></w:rPr></w:pPr></w:p>' +
      '<w:p><w:r><w:t>after</w:t></w:r></w:p>';
    const { doc: flow } = readDocx(buildDocxFromBody(body));
    const { doc: again } = readDocx(writeDocx(flow).bytes);
    const mark = (doc: FlowDoc) => {
      const first = doc.body[0];
      if (first?.kind !== 'paragraph') throw new Error('expected paragraph');
      return first.paragraph.properties.runProperties;
    };
    expect(mark(flow)?.fontSizePt).toBe(12);
    expect(mark(again)?.fontSizePt).toBe(12);
    expect(mark(again)?.fontFamily?.ascii).toBe('Arial');
  });

  it('round-trips a cell that does not count its mark (§17.4.20)', () => {
    // Its mark now comes back at its own size, and an empty cell is as tall as
    // that mark unless the flag comes back with it.
    const body =
      '<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:hideMark/></w:tcPr>' +
      '<w:p><w:pPr><w:rPr><w:sz w:val="48"/></w:rPr></w:pPr></w:p></w:tc></w:tr></w:tbl><w:p/>';
    const { doc: flow } = readDocx(buildDocxFromBody(body));
    const { doc: again } = readDocx(writeDocx(flow).bytes);
    const cell = (doc: FlowDoc) => {
      const table = doc.body.find((b) => b.kind === 'table');
      if (table?.kind !== 'table') throw new Error('expected a table');
      return table.table.rows[0]!.cells[0]!.properties;
    };
    expect(cell(flow).hideMark).toBe(true);
    expect(cell(again).hideMark).toBe(true);
  });

  it('round-trips where a cell sets its content, and writes it in CT_TcPr order (§17.4.70)', () => {
    const body =
      '<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr>' +
      '<w:tcW w:w="0" w:type="auto"/><w:shd w:val="clear" w:color="auto" w:fill="DDEEFF"/>' +
      '<w:tcMar><w:left w:w="200" w:type="dxa"/></w:tcMar><w:textDirection w:val="btLr"/>' +
      '<w:vAlign w:val="center"/></w:tcPr><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>';
    const { doc: flow } = readDocx(buildDocxFromBody(body));
    const bytes = writeDocx(flow).bytes;
    const cell = (doc: FlowDoc) => {
      const table = doc.body.find((b) => b.kind === 'table');
      if (table?.kind !== 'table') throw new Error('expected a table');
      const p = table.table.rows[0]!.cells[0]!.properties;
      return [p.verticalAlign, p.textDirection, p.widthType, p.shading?.colorHex];
    };
    expect(cell(flow)).toEqual(['center', 'vert270', 'auto', 'DDEEFF']);
    expect(cell(readDocx(bytes).doc)).toEqual(cell(flow));
    const tcPr =
      /<w:tcPr>.*?<\/w:tcPr>/u.exec(decode(OpcPackage.open(bytes).getMainDocument().data))?.[0] ??
      '';
    const at = ['w:tcW', 'w:shd', 'w:tcMar', 'w:textDirection', 'w:vAlign'].map((tag) =>
      tcPr.indexOf(`<${tag}`),
    );
    expect(at.every((i) => i >= 0)).toBe(true);
    expect([...at].sort((a, b) => a - b)).toEqual(at);
  });

  it('round-trips the face and the language of East Asian text (§17.3.2.26, §17.3.2.20)', () => {
    // Which drawing of a unified Han character a run is in is its East Asian
    // language; the writer stated the Latin one alone, and no East Asian face.
    const body =
      '<w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="MS Mincho"/>' +
      '<w:lang w:val="en-US" w:eastAsia="ja-JP"/></w:rPr><w:t>直</w:t></w:r></w:p>';
    const { doc: flow } = readDocx(buildDocxFromBody(body));
    const { doc: again } = readDocx(writeDocx(flow).bytes);
    const para = again.body[0];
    if (para?.kind !== 'paragraph') throw new Error('expected paragraph');
    const r = para.paragraph.runs[0]!.properties;
    expect(r.fontFamily?.eastAsia).toBe('MS Mincho');
    expect(r.eastAsianLang).toBe('ja-JP');
    expect(r.lang).toBe('en-US');
  });

  it('round-trips a nested table (table inside a cell)', () => {
    const inner =
      '<w:tbl><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:p><w:r><w:t>inner</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
    const body =
      '<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>' +
      `<w:tr><w:tc>${inner}<w:p/></w:tc></w:tr></w:tbl>`;
    const { doc: flow } = readDocx(buildDocxFromBody(body));
    const { doc: again } = readDocx(writeDocx(flow).bytes);
    const outer = again.body.find((el) => el.kind === 'table');
    if (outer?.kind !== 'table') throw new Error('expected table');
    const nested = outer.table.rows[0]!.cells[0]!.content.find((el) => el.kind === 'table');
    expect(nested?.kind).toBe('table');
    if (nested?.kind !== 'table') throw new Error('expected nested table');
    const innerCell = nested.table.rows[0]!.cells[0]!.content[0]!;
    expect(innerCell.kind === 'paragraph' && innerCell.paragraph.runs[0]!.text).toBe('inner');
  });

  it('writes back how a picture is drawn: crop, turn, flip and opacity', () => {
    // Read and never written, a cropped picture came back whole and squeezed
    // into the frame its crop was sized for — the most common edit a picture
    // in a document gets. A PDF's turned and clipped pictures went the same way.
    const png = buildTinyPng(2, 2, [255, 0, 0, 255]);
    const drawing =
      '<w:r><w:drawing><wp:inline ' +
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
      '<wp:extent cx="914400" cy="685800"/><wp:docPr id="1" name="Pic"/>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:blipFill><a:blip r:embed="rId20"/><a:srcRect l="25000" b="50000"/>' +
      '<a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
      '<pic:spPr><a:xfrm rot="5400000" flipV="1"><a:off x="0" y="0"/>' +
      '<a:ext cx="914400" cy="685800"/></a:xfrm></pic:spPr>' +
      '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    const { doc: flow } = readDocx(
      buildDocxFromBody(`<w:p>${drawing}</w:p>`, {
        images: { rId20: { contentType: 'image/png', bytes: png, extension: 'png' } },
      }),
    );
    const xml = new TextDecoder().decode(
      OpcPackage.open(writeDocx(flow).bytes).getMainDocument().data,
    );
    expect(xml).toContain('<a:srcRect l="25000" b="50000"/><a:stretch>');
    expect(xml).toContain('<a:xfrm rot="5400000" flipV="1">');
  });

  it('writes a picture drawn part-way through (§20.1.8.4 a:alphaModFix)', () => {
    // alphatrans.pdf lays a photograph in at half strength over three squares.
    const png = buildTinyPng(1, 1, [0, 0, 255, 255]);
    const drawing =
      '<w:r><w:drawing><wp:inline ' +
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
      '<wp:extent cx="254000" cy="254000"/><wp:docPr id="1" name="Pic"/>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:blipFill><a:blip r:embed="rId20"/></pic:blipFill>' +
      '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="254000" cy="254000"/></a:xfrm></pic:spPr>' +
      '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    const { doc: flow } = readDocx(
      buildDocxFromBody(`<w:p>${drawing}</w:p>`, {
        images: { rId20: { contentType: 'image/png', bytes: png, extension: 'png' } },
      }),
    );
    const faded = {
      ...flow,
      body: flow.body.map((b) =>
        b.kind === 'image' ? { ...b, image: { ...b.image, alpha: 0.52 } } : b,
      ),
    };
    const xml = new TextDecoder().decode(
      OpcPackage.open(writeDocx(faded).bytes).getMainDocument().data,
    );
    expect(xml).toMatch(/<a:blip r:embed="rId\d+"><a:alphaModFix amt="52000"\/><\/a:blip>/u);
  });

  it('round-trips an image: media part + blip rel, dimensions and alt text', () => {
    const png = buildTinyPng(2, 2, [255, 0, 0, 255]);
    const drawing =
      '<w:r><w:drawing><wp:inline ' +
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
      '<wp:extent cx="914400" cy="685800"/><wp:docPr id="1" name="Pic" descr="a red square"/>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:blipFill><a:blip r:embed="rId20"/></pic:blipFill>' +
      '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="685800"/></a:xfrm></pic:spPr>' +
      '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    const { doc: flow } = readDocx(
      buildDocxFromBody(`<w:p>${drawing}</w:p>`, {
        images: { rId20: { contentType: 'image/png', bytes: png, extension: 'png' } },
      }),
    );
    const { bytes, losses } = writeDocx(flow);
    expect(losses).toHaveLength(0);

    const pkg = OpcPackage.open(bytes);
    // The media part is present and the bytes survive verbatim.
    expect(pkg.getPart('word/media/image1.png')).toBeDefined();
    expect([...pkg.getPart('word/media/image1.png')!]).toEqual([...png]);

    const { doc: again } = readDocx(bytes);
    const el = again.body.find((b) => b.kind === 'image');
    if (el?.kind !== 'image') throw new Error('expected image block');
    expect(el.image.resource).toBeDefined(); // resolved to a stored resource
    expect(el.image.width).toBeCloseTo(72, 1); // 914400 EMU = 72pt
    expect(el.image.height).toBeCloseTo(54, 1); // 685800 EMU
    expect(el.image.altText).toBe('a red square');
  });

  it('round-trips GIF and EMF media by magic number, not extension', () => {
    // The reader stores any blip bytes verbatim; the writer must recognise the
    // format from the magic number and pick the right media extension and
    // content type. A GIF89a header and an EMF EMR_HEADER (" EMF" at byte 40)
    // exercise the two detection paths beyond the raster set detectImageFormat
    // knows. The bytes need not be a full valid image — only the signature.
    // A whole 2×2 GIF89a: since the reader decodes GIF, a header alone is a
    // corrupt picture rather than an opaque blob.
    const gif = new Uint8Array([
      0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 0x02, 0x00, 0x02, 0x00, 0xf0, 0x00, 0x00, 0xff, 0x00,
      0x00, 0x00, 0xff, 0x00, 0x2c, 0x00, 0x00, 0x00, 0x00, 0x02, 0x00, 0x02, 0x00, 0x00, 0x02,
      0x03, 0x44, 0x02, 0x05, 0x00, 0x3b,
    ]);
    const emf = new Uint8Array(88);
    emf.set([0x01, 0x00, 0x00, 0x00], 0); // iType = EMR_HEADER
    emf.set([0x20, 0x45, 0x4d, 0x46], 40); // " EMF" signature
    const drawing = (rId: string) =>
      `<w:r><w:drawing><wp:inline ` +
      `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">` +
      `<wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="P"/>` +
      `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
      `<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
      `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
      `<pic:blipFill><a:blip r:embed="${rId}"/></pic:blipFill>` +
      `<pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;

    for (const [bytes, ext, contentType] of [
      [gif, 'gif', 'image/gif'],
      [emf, 'emf', 'image/x-emf'],
    ] as const) {
      const { doc: flow } = readDocx(
        buildDocxFromBody(`<w:p>${drawing('rId20')}</w:p>`, {
          images: { rId20: { contentType, bytes, extension: ext } },
        }),
      );
      const { bytes: written, losses } = writeDocx(flow);
      expect(losses).toHaveLength(0);

      const pkg = OpcPackage.open(written);
      // The format-correct media part is present and the bytes survive verbatim.
      expect(pkg.getPart(`word/media/image1.${ext}`)).toBeDefined();
      expect([...pkg.getPart(`word/media/image1.${ext}`)!]).toEqual([...bytes]);

      // The image is not lost on re-read: it round-trips to a stored resource.
      const { doc: again } = readDocx(written);
      const el = again.body.find((b) => b.kind === 'image');
      if (el?.kind !== 'image') throw new Error(`expected ${ext} image block`);
      expect(el.image.resource).toBeDefined();
    }
  });

  it('deduplicates a resource used twice into one media part', () => {
    const png = buildTinyPng(1, 1, [0, 255, 0, 255]);
    const d = (rId: string) =>
      `<w:r><w:drawing><wp:inline ` +
      `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">` +
      `<wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="P"/>` +
      `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
      `<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
      `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
      `<pic:blipFill><a:blip r:embed="${rId}"/></pic:blipFill>` +
      `<pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
    const { doc: flow } = readDocx(
      buildDocxFromBody(`<w:p>${d('rId20')}</w:p><w:p>${d('rId21')}</w:p>`, {
        images: {
          rId20: { contentType: 'image/png', bytes: png, extension: 'png' },
          rId21: { contentType: 'image/png', bytes: png, extension: 'png' },
        },
      }),
    );
    const pkg = OpcPackage.open(writeDocx(flow).bytes);
    // Same bytes ⇒ one content-addressed resource ⇒ a single media part.
    expect(pkg.getPart('word/media/image1.png')).toBeDefined();
    expect(pkg.getPart('word/media/image2.png')).toBeUndefined();
  });

  it('round-trips a composite document (heading, list, link, bookmark, table, image)', () => {
    const png = buildTinyPng(2, 2, [0, 0, 255, 255]);
    const numberingXml =
      '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/>' +
      '<w:lvlText w:val="%1."/></w:lvl></w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
    const body =
      '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:rPr><w:b/></w:rPr>' +
      '<w:t>Title</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
      '<w:r><w:t>item one</w:t></w:r></w:p>' +
      '<w:p><w:bookmarkStart w:id="1" w:name="mark"/><w:r><w:t xml:space="preserve">See </w:t></w:r>' +
      '<w:hyperlink r:id="rId30"><w:r><w:t>link</w:t></w:r></w:hyperlink>' +
      '<w:bookmarkEnd w:id="1"/></w:p>' +
      '<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
    const { doc: flow } = readDocx(
      buildDocxFromBody(body, {
        numberingXml,
        hyperlinks: { rId30: 'https://reamkit.dev' },
      }),
    );
    const { doc: again } = readDocx(writeDocx(flow).bytes);

    // Heading bold + outline survive.
    const heading = again.body[0];
    expect(heading?.kind === 'paragraph' && heading.paragraph.runs[0]!.text).toBe('Title');
    // List reference survives.
    const item = again.body[1];
    expect(item?.kind === 'paragraph' && item.paragraph.properties.numbering?.numId).toBe('1');
    // Bookmark + hyperlink survive on the third paragraph.
    const linkPara = again.body[2];
    if (linkPara?.kind !== 'paragraph') throw new Error('expected paragraph');
    expect(linkPara.paragraph.bookmarks).toContain('mark');
    expect(linkPara.paragraph.runs.find((r) => r.text === 'link')?.href).toBe(
      'https://reamkit.dev',
    );
    // Table survives.
    expect(again.body.some((el) => el.kind === 'table')).toBe(true);
  });

  it('round-trips a header and footer through their parts', () => {
    const body =
      '<w:p><w:r><w:t>body</w:t></w:r></w:p>' +
      '<w:sectPr>' +
      '<w:headerReference w:type="default" r:id="rId10"/>' +
      '<w:footerReference w:type="default" r:id="rId11"/>' +
      '<w:pgSz w:w="11906" w:h="16838"/></w:sectPr>';
    const { doc: flow } = readDocx(
      buildDocxFromBody(body, {
        headerXml: '<w:p><w:r><w:t>page header</w:t></w:r></w:p>',
        footerXml: '<w:p><w:r><w:t>page footer</w:t></w:r></w:p>',
      }),
    );
    const { bytes } = writeDocx(flow);
    const pkg = OpcPackage.open(bytes);
    expect(decode(pkg.requirePart('word/header1.xml'))).toContain('page header');
    expect(decode(pkg.requirePart('word/footer1.xml'))).toContain('page footer');

    // Re-read resolves the parts through their relationships.
    const { doc: again } = readDocx(bytes);
    const sect = again.sections[0]?.properties ?? again.section;
    const headerRel = sect?.headers.find((h) => h.type === 'default')?.relationshipId;
    expect(headerRel).toBeDefined();
    const headerContent = again.headersFooters?.get(headerRel!);
    const headerText =
      headerContent?.[0]?.kind === 'paragraph'
        ? headerContent[0].paragraph.runs.map((r) => r.text).join('')
        : '';
    expect(headerText).toBe('page header');
  });

  it('writes no page longer than the 22 inches Word makes, and says what it cut', () => {
    const page = (w: number, h: number, right = 720, bottom = 720): string =>
      `<w:sectPr><w:pgSz w:w="${w}" w:h="${h}"/><w:pgMar w:top="720" w:right="${right}" ` +
      `w:bottom="${bottom}" w:left="720" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>`;
    const said = (sectPr: string): string => `<w:p><w:pPr>${sectPr}</w:pPr></w:p>`;
    const wide = page(32000, 21600);
    const { doc } = readDocx(
      buildDocxFromBody(said(wide) + said(page(37600, 40000)) + said(page(31680, 31680)) + wide),
    );
    const written = (flow: FlowDoc) => {
      const { bytes, losses } = writeDocx(flow);
      const xml = decode(OpcPackage.open(bytes).getPart('word/document.xml')!);
      const sizes = [...xml.matchAll(/<w:pgSz w:w="(\d+)" w:h="(\d+)"/gu)];
      const margins = [...xml.matchAll(/w:right="(\d+)" w:bottom="(\d+)"/gu)];
      return {
        pages: sizes.map(([, w, h], i) => [w, h, margins[i]![1], margins[i]![2]].map(Number)),
        cut: losses.filter((l) => l.feature === 'sections').map((l) => l.detail),
      };
    };
    // A page of a PDF or a deck: the margins give up what the side loses.
    const { typesetBy: _word, ...own } = doc;
    expect(written(own)).toEqual({
      pages: [
        [31680, 21600, 400, 720],
        [31680, 31680, 0, 0],
        [31680, 31680, 720, 720],
        [31680, 21600, 400, 720],
      ],
      cut: [
        'a page of 22.2 × 15 inches is written as one of 22 × 15: Word makes none longer than 22',
        'a page of 26.1 × 27.8 inches is written as one of 22 × 22: Word makes none longer than 22',
      ],
    });
    // What a Word document states itself stands.
    expect(written(doc)).toEqual({
      pages: [
        [32000, 21600, 720, 720],
        [37600, 40000, 720, 720],
        [31680, 31680, 720, 720],
        [32000, 21600, 720, 720],
      ],
      cut: [],
    });
    // A hair over 22 inches is the same number of twips; a margin the text stands
    // out by gives up nothing.
    const [{ properties }] = doc.sections as [(typeof doc.sections)[0]];
    const section = {
      ...properties,
      pageSize: { ...properties.pageSize!, width: pt(1584.02), height: pt(1600) },
      margins: { ...properties.margins!, bottom: pt(-5) },
    };
    const { bytes, losses } = writeDocx({
      ...own,
      sections: [{ ...doc.sections[0]!, properties: section }],
    });
    const xml = decode(OpcPackage.open(bytes).getPart('word/document.xml')!);
    expect(xml).toContain('w:bottom="-100"');
    expect(losses.map((l) => l.detail)).toEqual([
      'a page of 22 × 22.2 inches is written as one of 22 × 22: Word makes none longer than 22',
    ]);
    const hair = { ...properties, pageSize: { width: pt(1584.02), height: pt(700) } };
    const whole = writeDocx({ ...own, sections: [{ ...doc.sections[0]!, properties: hair }] });
    expect(whole.losses).toEqual([]);
  });

  it('round-trips a multi-section document (per-section page geometry)', () => {
    // Section 1 closes on its last paragraph (sectPr in pPr); section 2 is the
    // final body-level sectPr — different page sizes prove they stay distinct.
    const body =
      '<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr>' +
      '<w:r><w:t>section one</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>section two</w:t></w:r></w:p>' +
      '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/></w:sectPr>';
    const { doc: flow } = readDocx(buildDocxFromBody(body));
    expect(flow.sections.length).toBe(2);
    const { doc: again } = readDocx(writeDocx(flow).bytes);

    // Both sections survive with their own geometry.
    expect(again.sections.length).toBe(2);
    expect(again.sections[0]!.properties.pageSize?.width).toBeCloseTo(11906 / 20, 1); // portrait
    expect(again.sections[1]!.properties.pageSize?.width).toBeCloseTo(16838 / 20, 1); // landscape
    expect(again.sections[1]!.properties.pageSize?.orientation).toBe('landscape');
    // No paragraph added or lost — the section break rides the carrier.
    const texts = again.body.flatMap((el) =>
      el.kind === 'paragraph' ? [el.paragraph.runs.map((r) => r.text).join('')] : [],
    );
    expect(texts).toEqual(['section one', 'section two']);
  });

  it('round-trips multi-column geometry (w:cols) and titlePg', () => {
    const body =
      '<w:p><w:r><w:t>x</w:t></w:r></w:p>' +
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:cols w:num="2" w:space="708"/><w:titlePg/></w:sectPr>';
    const { doc: flow } = readDocx(buildDocxFromBody(body));
    const { doc: again } = readDocx(writeDocx(flow).bytes);
    const sect = again.sections[0]?.properties ?? again.section;
    expect(sect?.columns?.count).toBe(2);
    expect(sect?.columns?.spacePt).toBeCloseTo(708 / 20, 1);
    expect(sect?.titlePg).toBe(true);
  });

  // An inline picture with no bytes: still a clean dropped loss to assert on.
  const IMAGE_BODY =
    '<w:p><w:r><w:drawing><wp:inline ' +
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
    '<wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="Pic"/>' +
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
    '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:blipFill><a:blip r:embed="rIdImg"/></pic:blipFill></pic:pic>' +
    '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';

  it('writes a line’s own dash pattern and opacity back (§20.1.8.21 a:custDash)', () => {
    // Read and never written, a custom pattern came back solid — from a .docx
    // read and saved again, and from every dashed line a PDF draws.
    const shape =
      '<w:p><w:r><w:drawing>' +
      '<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
      '<wp:extent cx="914400" cy="12700"/><wp:docPr id="1" name="Rule"/>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="12700"/></a:xfrm>' +
      '<a:prstGeom prst="line"><a:avLst/></a:prstGeom>' +
      '<a:ln w="12700" cap="flat"><a:solidFill><a:srgbClr val="000000"><a:alpha val="45000"/>' +
      '</a:srgbClr></a:solidFill>' +
      '<a:custDash><a:ds d="300000" sp="100000"/><a:ds d="100000" sp="100000"/></a:custDash></a:ln>' +
      '</wps:spPr><wps:bodyPr/></wps:wsp>' +
      '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
    const { doc: flow } = readDocx(buildDocxFromBody(shape));
    const xml = new TextDecoder().decode(
      OpcPackage.open(writeDocx(flow).bytes).getMainDocument().data,
    );
    // …and its opacity, which went the same way.
    expect(xml).toContain(
      '<a:ln w="12700" cap="flat"><a:solidFill><a:srgbClr val="000000"><a:alpha val="45000"/>' +
        '</a:srgbClr></a:solidFill>' +
        '<a:custDash><a:ds d="300000" sp="100000"/><a:ds d="100000" sp="100000"/></a:custDash></a:ln>',
    );
  });

  it('round-trips a DrawingML shape (preset geometry, fill, line)', () => {
    // A lone shape paragraph: the reader collapses it to a ShapeBlock, the
    // writer re-emits wps:wsp, and a re-read recovers the same geometry/fill —
    // so no empty carrier paragraph drifts the block count.
    const shape =
      '<w:p><w:r><w:drawing>' +
      '<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
      '<wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="Rounded"/>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm>' +
      '<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 16667"/></a:avLst></a:prstGeom>' +
      '<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill>' +
      '<a:ln w="12700"><a:solidFill><a:srgbClr val="2F5496"/></a:solidFill></a:ln>' +
      '</wps:spPr><wps:bodyPr/></wps:wsp>' +
      '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
    const { doc: flow } = readDocx(buildDocxFromBody(shape));
    const { bytes, losses } = writeDocx(flow);
    expect(losses).toHaveLength(0); // shapes are written, not dropped
    const xml = new TextDecoder().decode(OpcPackage.open(bytes).getMainDocument().data);
    expect(xml).toContain('<wps:wsp');
    expect(xml).toContain('prst="roundRect"');

    const { doc: again } = readDocx(bytes);
    const el = again.body.find((b) => b.kind === 'shape');
    if (el?.kind !== 'shape') throw new Error('expected a shape block');
    expect(el.shape.geometry.kind).toBe('preset');
    expect(el.shape.geometry.preset).toBe('roundRect');
    expect(el.shape.geometry.adjust?.get('adj')).toBe(16667);
    expect(el.shape.fill).toEqual({ kind: 'solid', colorHex: '4472C4' });
    expect(el.shape.line?.colorHex).toBe('2F5496');
    expect(el.shape.width).toBeCloseTo(72, 1); // 914400 EMU
  });

  it("keeps a text box's vertical text, upright text and growing to its text (wps:bodyPr)", () => {
    // Read and never written, a box that grew to its text came back the
    // height it was stated, its words turned back level.
    const box = (bodyPr: string): string =>
      '<w:p><w:r><w:drawing>' +
      '<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
      '<wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="Box"/>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm>' +
      '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></wps:spPr>' +
      '<wps:txbx><w:txbxContent><w:p><w:r><w:t>Inside</w:t></w:r></w:p></w:txbxContent></wps:txbx>' +
      bodyPr +
      '</wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
    const again = (bodyPr: string): ShapeTextBody => {
      const { doc } = readDocx(writeDocx(readDocx(buildDocxFromBody(box(bodyPr))).doc).bytes);
      const el = doc.body.find((b) => b.kind === 'shape');
      if (el?.kind !== 'shape' || !el.shape.text) throw new Error('expected a shape with text');
      return el.shape.text;
    };
    const grown = again('<wps:bodyPr anchor="t"><a:spAutoFit/></wps:bodyPr>');
    expect(grown.autoFit).toBe(true);
    expect(grown.anchor).toBe('t');
    expect(again('<wps:bodyPr anchor="t"><a:noAutofit/></wps:bodyPr>').autoFit).toBeUndefined();
    expect(again('<wps:bodyPr vert="vert270"/>').vertical).toBe('vert270');
    expect(again('<wps:bodyPr vert="eaVert"/>').vertical).toBe('vert');
    expect(again('<wps:bodyPr rot="5400000" upright="1"/>').upright).toBe(true);
  });

  it('leaves a document’s own box as high as it is, though its lines are higher', () => {
    const line = '<w:p><w:r><w:rPr><w:sz w:val="40"/></w:rPr><w:t>Inside</w:t></w:r></w:p>';
    const body =
      '<w:p><w:r><w:drawing>' +
      '<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" behindDoc="0">' +
      '<wp:positionH relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionH>' +
      '<wp:positionV relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionV>' +
      '<wp:extent cx="914400" cy="457200"/><wp:wrapNone/><wp:docPr id="1" name="Box"/>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/>' +
      '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>' +
      `<wps:txbx><w:txbxContent>${line.repeat(4)}</w:txbxContent></wps:txbx><wps:bodyPr/>` +
      '</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>';
    const { bytes } = writeDocx(readDocx(buildDocxFromBody(body)).doc);
    const xml = decode(OpcPackage.open(bytes).getPart('word/document.xml')!);
    expect(xml).toContain('<wp:extent cx="914400" cy="457200"/>');
  });

  it('round-trips an empty hyperlink (link target survives without visible content)', () => {
    // A bookmark hyperlink whose only run is empty (e.g. a TOC page-ref field a
    // tracked change deleted) must keep its anchor — the writer gives the link a
    // single empty run instead of dropping it.
    const body =
      '<w:p><w:r><w:t xml:space="preserve">see </w:t></w:r>' +
      '<w:hyperlink w:anchor="_Toc1"><w:r><w:t></w:t></w:r></w:hyperlink></w:p>';
    const { doc: flow } = readDocx(buildDocxFromBody(body));
    const { doc: again } = readDocx(writeDocx(flow).bytes);
    const para = again.body.find((b) => b.kind === 'paragraph');
    if (para?.kind !== 'paragraph') throw new Error('expected a paragraph');
    expect(para.paragraph.runs.some((r) => r.anchor === '_Toc1')).toBe(true);
  });

  it('round-trips an in-paragraph page break (w:br type=page)', () => {
    // §17.3.3.1 — a run carrying only a page break must survive: it is emitted
    // as <w:br w:type="page"/>, not dropped for having empty text.
    const body =
      '<w:p><w:r><w:t>before</w:t></w:r>' +
      '<w:r><w:br w:type="page"/></w:r>' +
      '<w:r><w:t>after</w:t></w:r></w:p>';
    const { doc: flow } = readDocx(buildDocxFromBody(body));
    const bytes = writeDocx(flow).bytes;
    const xml = new TextDecoder().decode(OpcPackage.open(bytes).getMainDocument().data);
    expect(xml).toContain('<w:br w:type="page"/>');
    // The break is preserved on re-read (the run keeps its pageBreak flag).
    const { doc: again } = readDocx(bytes);
    const para = again.body.find((b) => b.kind === 'paragraph');
    if (para?.kind !== 'paragraph') throw new Error('expected a paragraph');
    expect(para.paragraph.runs.some((r) => r.pageBreak === true)).toBe(true);
  });

  it('keeps a page break where it stands in a run it shares with text', () => {
    // §17.3.3.1 — read as a flag on the run, the break was written after all of
    // its text, and "before" and "after" came back as one word on one page.
    const body = '<w:p><w:r><w:t>before</w:t><w:br w:type="page"/><w:t>after</w:t></w:r></w:p>';
    const { doc: flow } = readDocx(buildDocxFromBody(body));
    const { doc: again } = readDocx(writeDocx(flow).bytes);
    const para = again.body.find((b) => b.kind === 'paragraph');
    if (para?.kind !== 'paragraph') throw new Error('expected a paragraph');
    expect(para.paragraph.runs.map((r) => [r.text, r.pageBreak === true])).toEqual([
      ['before', false],
      ['', true],
      ['after', false],
    ]);
  });

  it('reports unwritten block kinds as losses (v0)', () => {
    const { doc: flow } = readDocx(buildDocxFromBody(IMAGE_BODY));
    const { losses } = writeDocx(flow);
    expect(losses.some((l) => l.feature === 'images' && l.severity === 'dropped')).toBe(true);
  });

  it('strict mode surfaces writer losses', async () => {
    await expect(
      Ream.parse(buildDocxFromBody(IMAGE_BODY)).convert('docx', { strict: true }),
    ).rejects.toThrow();
  });
});

describe('the package is a document XML can carry', () => {
  it('drops the characters XML forbids instead of writing a file nothing opens', () => {
    // XML 1.0 §2.2 — everything under U+0020 but tab, newline and return is
    // forbidden, and no escape exists: `&#2;` is as ill-formed as the byte.
    // They arrive from a subset font that states neither /ToUnicode nor
    // /Encoding /Differences: a subset's codes start at 1, 2, 3, and the
    // last-resort Latin-1 reading turns a page of prose into control
    // characters. TAMReview.pdf did exactly that, and LibreOffice answered
    // "source file could not be loaded" — the whole conversion lost over it.
    const { doc: flow } = readDocx(buildDocxFromBody('<w:p><w:r><w:t>x</w:t></w:r></w:p>'));
    const para = flow.body.find((b) => b.kind === 'paragraph');
    if (para?.kind !== 'paragraph') throw new Error('expected a paragraph');
    const run = para.paragraph.runs[0]!;
    const dirty = {
      ...flow,
      body: [
        {
          ...para,
          paragraph: {
            ...para.paragraph,
            runs: [{ ...run, text: 'a\u0002b\u0003c\td\u001fe' }],
          },
        },
      ],
    } as unknown as FlowDoc;
    const bytes = writeDocx(dirty).bytes;
    const xml = decode(OpcPackage.open(bytes).getMainDocument().data);
    expect(xml).toContain('ab');
    // Checked by code point rather than a pattern: a regular expression that
    // matches control characters has to contain them.
    expect(
      [...xml].some((ch) => {
        const cp = ch.codePointAt(0)!;
        return cp < 0x20 && cp !== 0x9 && cp !== 0xa && cp !== 0xd;
      }),
    ).toBe(false);
    // A tab survives, as the ELEMENT §17.3.3.30 spells it with: written inside
    // `w:t` Word draws it as nothing at all.
    expect(xml).toContain('<w:t xml:space="preserve">abc</w:t><w:tab/>');
    expect(xml).toContain('<w:t xml:space="preserve">de</w:t>');
    // And the package parses as XML, which is the whole point.
    expect(() => readDocx(bytes)).not.toThrow();
  });

  it('writes a byte of Windows’ code page as the character it stands for', () => {
    // forum-mso-en4-134670.xlsx holds U+0092 where an apostrophe was meant, and
    // Word for Mac opens no file with a character of U+007F to U+009F in it.
    const { doc: flow } = readDocx(buildDocxFromBody('<w:p><w:r><w:t>x</w:t></w:r></w:p>'));
    const para = flow.body.find((b) => b.kind === 'paragraph');
    if (para?.kind !== 'paragraph') throw new Error('expected a paragraph');
    const text = String.fromCodePoint(0x4f, 0x92, 0x20, 0x96, 0x20, 0x9c, 0x81, 0x7f, 0xa0, 0x2e);
    const runs = [{ ...para.paragraph.runs[0]!, text }];
    const dirty = { ...flow, body: [{ ...para, paragraph: { ...para.paragraph, runs } }] };
    const xml = decode(OpcPackage.open(writeDocx(dirty).bytes).getMainDocument().data);
    expect(xml).toContain(`<w:t xml:space="preserve">O’ – œ${String.fromCodePoint(0xa0)}.</w:t>`);
  });
});

describe('the package carries no picture the format cannot show', () => {
  it('drops a JPEG 2000 picture and says why, rather than writing a hole', () => {
    // §15.2.14 lists the image parts a WordprocessingML package may carry, and
    // JPEG 2000 is not among them. S2.pdf put six of them in a .docx and both
    // of its plates came back blank — in Word and in LibreOffice alike — with
    // the loss report saying only "image bytes missing", which they were not.
    const jp2 = new Uint8Array([
      0, 0, 0, 0x0c, 0x6a, 0x50, 0x20, 0x20, 0x0d, 0x0a, 0x87, 0x0a, 0, 0, 0, 0,
    ]);
    const { doc: flow } = readDocx(buildDocxFromBody('<w:p><w:r><w:t>x</w:t></w:r></w:p>'));
    const withJp2 = {
      ...flow,
      resources: new Map([['r1', jp2]]),
      body: [
        {
          kind: 'image' as const,
          image: { resource: 'r1', width: 40, height: 20, paragraphProperties: {} },
        },
      ],
    } as unknown as FlowDoc;
    const { bytes, losses } = writeDocx(withJp2);
    const pkg = OpcPackage.open(bytes);
    expect(pkg.listParts().some((path) => path.endsWith('.jp2'))).toBe(false);
    const dropped = losses.find((l) => l.detail.includes('JPEG 2000'));
    expect(dropped?.severity).toBe('dropped');
  });
});

describe('a drawing that states where it goes is placed there (§20.4.2.3)', () => {
  const floatingShape = (offsetXPt: number, offsetYPt: number) => ({
    width: 40,
    height: 20,
    fill: { kind: 'solid' as const, colorHex: '336699' },
    geometry: { kind: 'preset' as const, preset: 'rect' },
    paragraphProperties: {},
    float: {
      wrap: 'none' as const,
      posH: { relativeFrom: 'page' as const, offsetPt: offsetXPt },
      posV: { relativeFrom: 'page' as const, offsetPt: offsetYPt },
    },
  });
  const docWith = (body: ReadonlyArray<unknown>) => {
    const { doc: flow } = readDocx(buildDocxFromBody('<w:p><w:r><w:t>x</w:t></w:r></w:p>'));
    return { ...flow, body } as unknown as FlowDoc;
  };
  const xmlOf = (body: ReadonlyArray<unknown>) =>
    decode(OpcPackage.open(writeDocx(docWith(body)).bytes).getMainDocument().data);

  it('writes a wp:anchor, with everything CT_Anchor requires on it', () => {
    // The model has carried the anchor since the reader learned to read one,
    // and the writer threw it away: every drawing went out inline, so a page
    // of placed artwork came back as a column of it in document order.
    const xml = xmlOf([{ kind: 'shape' as const, shape: floatingShape(72, 144) }]);
    expect(xml).toContain('<wp:anchor');
    expect(xml).not.toContain('<wp:inline');
    // Required attributes — Word refuses the document without them.
    for (const attr of [
      'simplePos=',
      'relativeHeight=',
      'behindDoc=',
      'locked=',
      'layoutInCell=',
      'allowOverlap=',
    ]) {
      expect(xml).toContain(attr);
    }
    // And the placement itself, in EMU: 72pt is an inch is 914400.
    expect(xml).toContain('<wp:positionH relativeFrom="page"><wp:posOffset>914400</wp:posOffset>');
    expect(xml).toContain('<wp:positionV relativeFrom="page"><wp:posOffset>1828800</wp:posOffset>');
    expect(xml).toContain('<wp:wrapNone/>');
  });

  it('reads its own anchor back', () => {
    const bytes = writeDocx(
      docWith([{ kind: 'shape' as const, shape: floatingShape(72, 144) }]),
    ).bytes;
    const { doc: again } = readDocx(bytes);
    const shape = again.body.find((b) => b.kind === 'shape');
    if (shape?.kind !== 'shape') throw new Error('expected a shape');
    expect(shape.shape.float?.posH?.relativeFrom).toBe('page');
    expect(shape.shape.float?.posH?.offsetPt).toBeCloseTo(72, 1);
    expect(shape.shape.float?.posV?.offsetPt).toBeCloseTo(144, 1);
  });

  it('gathers consecutive placed drawings into one carrier paragraph', () => {
    // A floating drawing is placed by its anchor, not by where its paragraph
    // lands — so a paragraph each is a paragraph of FLOW each. 160F-2019.pdf is
    // one page of 355 placed rules, and one paragraph apiece ran it to sixteen.
    const xml = xmlOf(
      Array.from({ length: 5 }, (_, i) => ({
        kind: 'shape' as const,
        shape: floatingShape(10 * i, 10 * i),
      })),
    );
    expect((xml.match(/<wp:anchor/gu) ?? []).length).toBe(5);
    expect((xml.match(/<w:p>/gu) ?? []).length).toBe(1);
  });

  it('writes a drawing lifted out of a paragraph back into that paragraph', () => {
    // Both Word readers set an anchored drawing just ahead of the paragraph it
    // is anchored in, with no paragraph of its own. Written in a carrier, it
    // came back with one more empty line: F10-word-images.doc's text beside its
    // JPEG began a line lower after a trip through .docx.
    const { doc } = readDocx(
      buildDocxFromBody(
        '<w:p><w:r><w:t>before</w:t></w:r></w:p><w:p><w:r><w:t>beside</w:t></w:r></w:p>',
      ),
    );
    const [before, beside] = doc.body;
    const body = [before, { kind: 'shape' as const, shape: floatingShape(72, 144) }, beside];
    const xml = xmlOf(body);
    expect((xml.match(/<w:p>/gu) ?? []).length).toBe(2);
    expect(xml).toMatch(/<w:p><w:r><w:drawing><wp:anchor[^]*?<\/w:r><w:r><w:t[^>]*>beside</u);
    const again = readDocx(writeDocx(docWith(body)).bytes).doc.body;
    expect(again.map((b) => b.kind)).toEqual(['paragraph', 'shape', 'paragraph']);
  });

  const opensPage = (text: string) => {
    const { doc } = readDocx(
      buildDocxFromBody(`<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`),
    );
    const next = doc.body[0];
    if (next?.kind !== 'paragraph') throw new Error('expected a paragraph');
    return {
      kind: 'paragraph' as const,
      paragraph: {
        ...next.paragraph,
        properties: { ...next.paragraph.properties, pageBreakBefore: true },
      },
    };
  };

  it('keeps the carrier before a paragraph that opens a page, where Word does not set it', () => {
    // What stands before a page break stands on the page before it: a slide's
    // shapes follow the paragraph that opens their slide, ahead of the next one.
    const { typesetBy: _word, ...slides } = docWith([
      { kind: 'shape' as const, shape: floatingShape(72, 144) },
      opensPage('next slide'),
    ]);
    const xml = decode(OpcPackage.open(writeDocx(slides).bytes).getMainDocument().data);
    expect((xml.match(/<w:p>/gu) ?? []).length).toBe(2);
    expect(xml).toMatch(/<w:p><w:r><w:drawing><wp:anchor[^]*?<\/w:p><w:p>/u);
  });

  it("writes a Word document's drawing back into the paragraph that opens its page", () => {
    // A Word document's drawing stands before the paragraph it is anchored
    // in, a page-opening one too: in a carrier, it was anchored on the page
    // before, and Word drew it there.
    const xml = xmlOf([
      { kind: 'shape' as const, shape: floatingShape(72, 144) },
      opensPage('on its page'),
    ]);
    expect((xml.match(/<w:p>/gu) ?? []).length).toBe(1);
    expect(xml).toMatch(
      /<w:p><w:pPr><w:pageBreakBefore\/>[^]*?<\/w:pPr><w:r><w:drawing><wp:anchor[^]*?<w:t[^>]*>on its page</u,
    );
  });

  it('reads a paragraph with an anchored drawing back as one, in the body and in a cell', () => {
    const anchor =
      '<w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"' +
      ' distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="2"' +
      ' behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>' +
      '<wp:positionH relativeFrom="column"><wp:align>right</wp:align></wp:positionH>' +
      '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
      '<wp:extent cx="914400" cy="457200"/><wp:effectExtent l="0" t="0" r="0" b="0"/>' +
      '<wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="S"/>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp>' +
      '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
    const once = readDocx(
      buildDocxFromBody(
        `<w:p>${anchor}<w:r><w:t>beside</w:t></w:r></w:p>` +
          '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>' +
          `<w:p>${anchor}<w:r><w:t>in a cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>`,
      ),
    ).doc;
    const twice = readDocx(writeDocx(once).bytes).doc;
    const kinds = (doc: FlowDoc) => doc.body.map((b) => b.kind);
    const cellKinds = (doc: FlowDoc) => {
      const table = doc.body.find((b) => b.kind === 'table');
      if (table?.kind !== 'table') throw new Error('expected a table');
      return table.table.rows[0]!.cells[0]!.content.map((b) => b.kind);
    };
    expect(kinds(once)).toEqual(['shape', 'paragraph', 'table', 'paragraph']);
    expect(cellKinds(once)).toEqual(['shape', 'paragraph']);
    expect(kinds(twice)).toEqual(kinds(once));
    expect(cellKinds(twice)).toEqual(cellKinds(once));
  });

  it('reserves the area a turned drawing actually reaches (§20.4.2.3)', () => {
    // `wp:extent` is the shape's own size, unrotated — fdo75722-dml.docx states
    // it there and repeats it in `a:ext` — and the turn's overhang goes in
    // `wp:effectExtent`. Written as zeroes, a renderer reserves the flat box
    // for a shape that draws across the turned one.
    const turned = {
      ...floatingShape(0, 0),
      transform: { rotation60k: 16200000 }, // a quarter turn, 270°
    };
    const xml = xmlOf([{ kind: 'shape' as const, shape: turned }]);
    // 40 × 20 pt turned upright spans 20 × 40: it hangs 10pt off top and bottom
    // and nothing off the sides.
    expect(xml).toContain('<wp:effectExtent l="0" t="127000" r="0" b="127000"/>');
    // The extent itself stays the shape's own size.
    expect(xml).toContain(`<wp:extent cx="${String(40 * 12700)}" cy="${String(20 * 12700)}"/>`);
  });

  it('draws a fill that is seen through as that transparent (§20.1.2.3.1)', () => {
    // bug1755507.pdf lays a card on a shadow painted at a fifth of full
    // strength: the model carried the alpha and the writer dropped it, and
    // the shadow came back as a solid black slab around the card.
    const shadow = {
      ...floatingShape(0, 0),
      fill: { kind: 'solid' as const, colorHex: '000000', alpha: 0.2 },
    };
    const bytes = writeDocx(docWith([{ kind: 'shape' as const, shape: shadow }])).bytes;
    const xml = decode(OpcPackage.open(bytes).getMainDocument().data);
    expect(xml).toContain('<a:srgbClr val="000000"><a:alpha val="20000"/></a:srgbClr>');
    // …and reads back as the same colour at the same strength.
    const again = readDocx(bytes).doc.body.find((b) => b.kind === 'shape');
    if (again?.kind !== 'shape') throw new Error('expected a shape');
    expect(again.shape.fill).toMatchObject({ kind: 'solid', colorHex: '000000' });
    expect(again.shape.fill.alpha).toBeCloseTo(0.2, 3);
  });

  it('leaves a drawing that states no placement inline', () => {
    const { float: _drop, ...flowing } = floatingShape(0, 0);
    const xml = xmlOf([{ kind: 'shape' as const, shape: flowing }]);
    expect(xml).toContain('<wp:inline');
    expect(xml).not.toContain('<wp:anchor');
  });
});

describe('an attribute is written only where the schema admits its value', () => {
  // Word does not ignore an attribute it cannot read and does not round one it
  // could: it refuses the whole document, saying only that it "experienced an
  // error trying to open the file". Both of these shipped in output Ream wrote.

  it('leaves out a measurement that is no number', () => {
    // A property that was COMPUTED rather than read can come out `NaN`, and
    // `NaN` is not a value ST_SignedTwipsMeasure admits.
    // `Ream.parse(pdf).convert('docx')` wrote 355 of them on one form, and
    // `w:jc w:val="undefined"` beside each.
    const { doc: flow } = readDocx(buildDocxFromBody('<w:p><w:r><w:t>x</w:t></w:r></w:p>'));
    const para = flow.body.find((b) => b.kind === 'paragraph');
    if (para?.kind !== 'paragraph') throw new Error('expected a paragraph');
    const broken = {
      ...flow,
      body: [
        {
          ...para,
          paragraph: {
            ...para.paragraph,
            properties: {
              ...para.paragraph.properties,
              indentLeft: NaN,
              indentRight: NaN,
              indentFirstLine: NaN,
              spacingBefore: NaN,
              spacingAfter: NaN,
              alignment: undefined,
            },
          },
        },
      ],
    };
    // The type forbids these values. The point of the test is that a runtime
    // object carries them anyway, out of arithmetic that had nothing to work on.
    const xml = decode(
      OpcPackage.open(writeDocx(broken as unknown as FlowDoc).bytes).getMainDocument().data,
    );
    expect(xml).not.toMatch(/NaN/u);
    expect(xml).not.toMatch(/"undefined"/u);
  });

  it('states a path in whole units, however finely it was measured', () => {
    // §20.1.10.16 — ST_Coordinate is a long. A path lifted off a PDF is in
    // points and lands between them; 160F-2019.pdf carried 1777 fractional
    // coordinates. A path space is arbitrary, so the path is restated in a
    // finer one rather than rounded where it stands.
    const { doc: flow } = readDocx(buildDocxFromBody('<w:p><w:r><w:t>x</w:t></w:r></w:p>'));
    const para = flow.body.find((b) => b.kind === 'paragraph');
    if (para?.kind !== 'paragraph') throw new Error('expected a paragraph');
    const withShape = {
      ...flow,
      body: [
        {
          kind: 'shape' as const,
          shape: {
            width: 100,
            height: 20,
            fill: { kind: 'solid' as const, colorHex: '000000' },
            paragraphProperties: para.paragraph.properties,
            geometry: {
              kind: 'custom' as const,
              custom: {
                pathWidth: 246.478,
                pathHeight: 15.024000000000001,
                commands: [
                  { cmd: 'move' as const, x: 0, y: 15.024000000000001 },
                  { cmd: 'line' as const, x: 246.478, y: 15.024000000000001 },
                  { cmd: 'close' as const },
                ],
              },
            },
          },
        },
      ],
    };
    const xml = decode(
      OpcPackage.open(writeDocx(withShape as unknown as FlowDoc).bytes).getMainDocument().data,
    );
    expect(xml).toContain('<a:custGeom>');
    // No coordinate attribute carries a fraction.
    expect(xml).not.toMatch(/(?:x|y|w|h|l|t|r|b|cx|cy)="-?\d+\.\d+"/u);
    // And the shape it describes is still the one measured, to a part in 1e6.
    const path = /<a:path w="(\d+)" h="(\d+)"/u.exec(xml);
    expect(path).not.toBeNull();
    expect(Number(path![1]) / Number(path![2])).toBeCloseTo(246.478 / 15.024, 3);
  });
});

describe('what a reader can actually draw', () => {
  const shapeDoc = (
    pathWidth: number,
    pathHeight: number,
    commands: ReadonlyArray<{ cmd: string; x: number; y: number }> = [
      { cmd: 'move', x: 0, y: 0 },
      { cmd: 'line', x: pathWidth, y: pathHeight },
    ],
  ): FlowDoc =>
    ({
      body: [
        {
          kind: 'shape',
          shape: {
            width: 300,
            height: 1,
            geometry: {
              kind: 'custom',
              custom: { pathWidth, pathHeight, commands },
            },
            fill: { kind: 'none' },
            line: { width: 1, colorHex: 'FF0000', fill: 'solid' },
            paragraphProperties: {},
          },
        },
      ],
      sections: [],
      styles: EMPTY_STYLE_SHEET,
      resources: { images: new Map() },
    }) as unknown as FlowDoc;

  it('never states a path space with no size in it (§20.1.9.15)', () => {
    // `a:path @w/@h` is the coordinate space the shape's extent is mapped
    // onto, so a zero is a space nothing can be mapped into: a horizontal rule
    // written `h="0"` is in the package and on no page.
    const flat = decode(OpcPackage.open(writeDocx(shapeDoc(570, 0)).bytes).getMainDocument().data);
    expect(flat).toContain('<a:path w="570" h="1">');
    const upright = decode(
      OpcPackage.open(writeDocx(shapeDoc(0, 570)).bytes).getMainDocument().data,
    );
    expect(upright).toContain('<a:path w="1" h="570">');
  });

  it('states a path however many points it runs through', () => {
    // comments.pdf's chart labels are drawn in the glyphs traced for them, a
    // chart's letters one path of twenty thousand curves: its coordinates,
    // spread into one call to find the largest, overran the stack.
    const commands = Array.from({ length: 200_000 }, (_, k) => ({
      cmd: k === 0 ? 'move' : 'line',
      x: (k % 1000) / 7,
      y: Math.floor(k / 1000) / 7,
    }));
    const xml = decode(
      OpcPackage.open(writeDocx(shapeDoc(1000 / 7, 200 / 7, commands)).bytes).getMainDocument()
        .data,
    );
    expect(xml.match(/<a:lnTo>/gu)).toHaveLength(199_999);
  });

  it('writes run properties in the order CT_RPr states them (§17.3.2.28)', () => {
    // The element is a SEQUENCE and a reader may drop what arrives out of it:
    // with `w:u` ahead of `w:rFonts`, LibreOffice ignored the underline.
    const src = buildDocxFromBody(
      '<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:b/><w:u w:val="wave" w:color="4B99FF"/>' +
        '<w:sz w:val="20"/></w:rPr><w:t>marked</w:t></w:r></w:p>',
    );
    const { doc } = readDocx(src);
    const xml = decode(OpcPackage.open(writeDocx(doc).bytes).getMainDocument().data);
    const rPr = /<w:rPr>.*?<\/w:rPr>/u.exec(xml)?.[0] ?? '';
    const order = ['w:rFonts', 'w:b', 'w:sz', 'w:u'];
    const at = order.map((tag) => rPr.indexOf(`<${tag}`));
    expect(at.every((i) => i >= 0)).toBe(true);
    expect([...at].sort((a, b) => a - b)).toEqual(at);
    // And the underline keeps the colour it was given.
    expect(rPr).toContain('w:color="4B99FF"');
  });

  it('writes every property block in the ORDER the schema states (§17.3.1.26)', () => {
    // Word enforces the sequence CT_PPrBase declares and LibreOffice does not:
    // a child out of order is a file Word refuses or a property it drops. The
    // rules and the stops a reconstructed PDF carries were appended after
    // `w:jc`, which is exactly the mistake this checks for — on the writer's
    // own output, so no reader is needed to catch it.
    const source =
      '<w:p><w:pPr><w:pageBreakBefore/>' +
      '<w:framePr w:w="2880" w:wrap="around" w:hAnchor="page" w:x="5000" w:y="200"/>' +
      '<w:widowControl w:val="0"/><w:pBdr><w:top w:val="single"/></w:pBdr>' +
      '<w:tabs><w:tab w:val="left" w:pos="2000"/></w:tabs>' +
      '<w:spacing w:before="120"/><w:ind w:left="240"/><w:jc w:val="center"/>' +
      '<w:outlineLvl w:val="1"/></w:pPr>' +
      '<w:r><w:rPr><w:b/><w:caps/><w:color w:val="FF0000"/><w:sz w:val="28"/></w:rPr>' +
      '<w:t>a line the page set out</w:t></w:r>' +
      '<w:r><w:rPr><w:i/><w:smallCaps/><w:strike/></w:rPr><w:t>in small capitals</w:t></w:r></w:p>' +
      '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/><w:tblInd w:w="360" w:type="dxa"/>' +
      '<w:tblLayout w:type="fixed"/>' +
      '<w:tblCellMar><w:left w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="2500"/><w:gridCol w:w="2500"/></w:tblGrid>' +
      '<w:tr><w:trPr><w:trHeight w:val="300"/></w:trPr>' +
      '<w:tc><w:tcPr><w:tcW w:w="2500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc>' +
      '<w:tc><w:tcPr><w:tcW w:w="2500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>b</w:t></w:r></w:p></w:tc>' +
      '</w:tr></w:tbl>' +
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgNumType w:fmt="lowerRoman" w:start="3"/>' +
      '<w:titlePg/>' +
      '<w:textDirection w:val="tbRl"/></w:sectPr>';
    const { doc: flow } = readDocx(buildDocxFromBody(source));
    const xml = decode(OpcPackage.open(writeDocx(flow).bytes).getMainDocument().data);
    // §17.3.1.26, §17.3.2.28, §17.6.17, §17.4.60, §17.4.82, §17.4.70 — the
    // children each of these may hold, in the order they may hold them.
    const SEQUENCES: Readonly<Record<string, ReadonlyArray<string>>> = {
      'w:pPr': [
        'w:pStyle',
        'w:keepNext',
        'w:keepLines',
        'w:pageBreakBefore',
        'w:framePr',
        'w:widowControl',
        'w:numPr',
        'w:pBdr',
        'w:shd',
        'w:tabs',
        'w:autoSpaceDE',
        'w:autoSpaceDN',
        'w:bidi',
        'w:spacing',
        'w:ind',
        'w:contextualSpacing',
        'w:jc',
        'w:outlineLvl',
        'w:rPr',
        'w:sectPr',
      ],
      'w:rPr': [
        'w:rStyle',
        'w:rFonts',
        'w:b',
        'w:bCs',
        'w:i',
        'w:iCs',
        'w:caps',
        'w:smallCaps',
        'w:strike',
        'w:color',
        'w:spacing',
        'w:sz',
        'w:szCs',
        'w:highlight',
        'w:u',
        'w:shd',
        'w:vertAlign',
        'w:rtl',
        'w:cs',
        'w:lang',
      ],
      'w:sectPr': [
        'w:headerReference',
        'w:footerReference',
        'w:type',
        'w:pgSz',
        'w:pgMar',
        'w:pgNumType',
        'w:cols',
        'w:titlePg',
        'w:textDirection',
        'w:bidi',
        'w:docGrid',
      ],
      'w:tblPr': [
        'w:tblStyle',
        'w:tblW',
        'w:jc',
        'w:tblInd',
        'w:tblBorders',
        'w:shd',
        'w:tblLayout',
        'w:tblCellMar',
        'w:tblLook',
      ],
      'w:trPr': ['w:gridBefore', 'w:gridAfter', 'w:cantSplit', 'w:trHeight', 'w:tblHeader', 'w:jc'],
      'w:tcPr': [
        'w:tcW',
        'w:gridSpan',
        'w:hMerge',
        'w:vMerge',
        'w:tcBorders',
        'w:shd',
        'w:noWrap',
        'w:tcMar',
        'w:textDirection',
        'w:vAlign',
      ],
    };
    for (const [parent, order] of Object.entries(SEQUENCES)) {
      const rank = new Map(order.map((tag, i) => [tag, i]));
      const blocks = xml.match(new RegExp(`<${parent}>.*?</${parent}>`, 'gsu')) ?? [];
      for (const block of blocks) {
        const kids: Array<string> = [];
        let depth = 0;
        for (const m of block
          .slice(parent.length + 2)
          .matchAll(/<(\/?)(w:[A-Za-z]+)[^>]*?(\/?)>/gu)) {
          const [, closing, tag, selfClose] = m;
          if (closing === '/') {
            depth--;
            continue;
          }
          if (depth === 0) kids.push(tag!);
          if (selfClose !== '/') depth++;
        }
        const ranks = kids.flatMap((tag) => (rank.has(tag) ? [rank.get(tag)!] : []));
        expect(ranks, `${parent}: ${kids.join(' ')}`).toEqual([...ranks].sort((a, b) => a - b));
      }
    }
    // §17.4.65 — the table's indent, which the model read and the writer
    // dropped: a table set in from its margin came back against it.
    expect(xml).toContain('<w:tblInd w:w="360" w:type="dxa"/>');
  });
});

describe('the defaults a property stated nowhere takes (§17.7.5)', () => {
  it("are stated in a styles part, so a reader does not take its own template's", () => {
    // Without one, Word set every paragraph in its template's Normal: 8pt
    // after each, lines 1.08 apart, and the model's own 11pt runs in 12.
    // (A document no Word set: a size its runs state nowhere is that 11pt.)
    const { typesetBy: _word, ...read } = readDocx(
      buildDocxFromBody('<w:p><w:r><w:t>Body</w:t></w:r></w:p>'),
    ).doc;
    const flow = { ...read, styles: EMPTY_STYLE_SHEET };
    const written = writeDocx(flow).bytes;
    const pkg = OpcPackage.open(written);
    const styles = decode(pkg.getPart('word/styles.xml')!);
    expect(styles).toContain(
      '<w:rPrDefault><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault>',
    );
    expect(styles).toContain(
      '<w:pPrDefault><w:pPr><w:widowControl/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>',
    );
    expect(styles).toContain('<w:style w:type="paragraph" w:default="1" w:styleId="Normal">');
    expect(decode(pkg.getPart('word/_rels/document.xml.rels')!)).toContain(
      'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"',
    );
  });

  it("states Word's Normal Table as the default table style, for margins a table leaves out", () => {
    // A table that states no cell margins is laid out 5.4pt in from its left
    // and right rules, Normal Table's 108 twips. Written without a default
    // table style, Word for Mac set its text 0.48pt from the left rule.
    const source = buildDocxFromBody(
      '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr>' +
        '<w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
        '<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>' +
        '<w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>',
      { stylesXml: NORMAL_TABLE_STYLE },
    );
    const pkg = OpcPackage.open(writeDocx(readDocx(source).doc).bytes);
    const styles = decode(pkg.getPart('word/styles.xml')!);
    const table = /<w:style w:type="table"[^>]*>.*?<\/w:style>/.exec(styles)?.[0] ?? '';
    expect(table).toContain('w:default="1"');
    // Word knows the style by its name, and takes its margins from that.
    expect(table).toContain('<w:name w:val="Normal Table"/>');
    expect(table).toContain(
      '<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/>' +
        '<w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>',
    );
    // The table names no style of its own, so the default is the one it takes.
    expect(decode(pkg.getPart('word/document.xml')!)).not.toContain('w:tblStyle');
  });
});

describe('a text frame (§17.3.1.11)', () => {
  it('keeps the box it takes and where it hangs', () => {
    // Read and never written: Bug51170's page number, framed at the right of
    // its foot, came back at the left margin a line above it.
    const frame =
      '<w:framePr w:w="1440" w:h="400" w:hRule="exact" w:hSpace="180" w:vSpace="90" ' +
      'w:wrap="around" w:hAnchor="margin" w:vAnchor="page" w:xAlign="right" w:y="15000"/>';
    const source = buildDocxFromBody(
      `<w:p><w:pPr>${frame}</w:pPr><w:r><w:t>2</w:t></w:r></w:p>` +
        '<w:p><w:pPr><w:framePr w:wrap="around" w:vAnchor="text" w:hAnchor="page" w:x="-200" w:y="-30"/>' +
        '</w:pPr><w:r><w:t>side</w:t></w:r></w:p>',
    );
    const { doc } = readDocx(source);
    const frames = (d: FlowDoc): Array<unknown> =>
      d.body.map((el) => (el.kind === 'paragraph' ? el.paragraph.properties.frame : undefined));
    expect(frames(doc)[0]).toBeDefined();
    expect(frames(readDocx(writeDocx(doc).bytes).doc)).toEqual(frames(doc));
  });
});

describe('a size a Word document states nowhere (§17.3.2.38)', () => {
  it('is left to the reader, and a size stated 11pt is written on its run', () => {
    // Word sets a run no layer states a size for in its own 10pt, and so does
    // the 'word' profile; with the package's 11pt default stated, it came back
    // a stated 11pt.
    const source = buildDocxFromBody(
      '<w:p><w:r><w:t>unsized</w:t></w:r>' +
        '<w:r><w:rPr><w:sz w:val="22"/></w:rPr><w:t>eleven</w:t></w:r></w:p>',
    );
    const written = writeDocx(readDocx(source).doc).bytes;
    expect(decode(OpcPackage.open(written).getPart('word/styles.xml')!)).not.toContain('w:sz');
    const para = readDocx(written).doc.body[0];
    if (para?.kind !== 'paragraph') throw new Error('expected paragraph');
    const [unsized, eleven] = para.paragraph.runs.map((r) => r.properties);
    expect(unsized?.fontSizeDefault).toBe(true);
    expect(eleven?.fontSizePt).toBe(11);
    expect(eleven?.fontSizeDefault).toBeUndefined();
  });
});

describe('widow control (§17.3.1.44)', () => {
  it('is on where nothing says otherwise, and stays off where a paragraph or its style says so', () => {
    const source = buildDocxFromBody(
      '<w:p><w:r><w:t>Plain</w:t></w:r></w:p>' +
        '<w:p><w:pPr><w:widowControl w:val="0"/></w:pPr><w:r><w:t>Off</w:t></w:r></w:p>' +
        '<w:p><w:pPr><w:pStyle w:val="Loose"/></w:pPr><w:r><w:t>Styled</w:t></w:r></w:p>',
      {
        stylesXml:
          '<w:style w:type="paragraph" w:styleId="Loose"><w:name w:val="Loose"/>' +
          '<w:pPr><w:widowControl w:val="0"/></w:pPr></w:style>',
      },
    );
    const widows = (doc: FlowDoc): Array<boolean | undefined> =>
      doc.body.map((el) =>
        el.kind === 'paragraph' ? el.paragraph.properties.widowControl : undefined,
      );
    const flow = readDocx(source).doc;
    expect(widows(flow)).toEqual([true, false, false]);
    const written = writeDocx(flow).bytes;
    const body = decode(OpcPackage.open(written).getMainDocument().data);
    expect(body.match(/<w:widowControl w:val="0"\/>/gu)).toHaveLength(2);
    expect(widows(readDocx(written).doc)).toEqual([true, false, false]);
  });
});

describe('the settings a document is set by (§17.15.1)', () => {
  it('writes them back, so a round trip keeps them', () => {
    // 20 of the corpus's .docx turn on headers of their own for the even
    // pages; written without a settings part, every page printed the odd
    // pages' header once saved.
    const source = buildDocxFromBody(
      '<w:p><w:r><w:t>Body</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>',
      {
        settingsXml:
          '<w:gutterAtTop/><w:evenAndOddHeaders/><w:compat><w:doNotExpandShiftReturn/>' +
          '<w:footnoteLayoutLikeWW8/><w:adjustLineHeightInTable/>' +
          '<w:doNotUseHTMLParagraphAutoSpacing/><w:splitPgBreakAndParaMark/></w:compat>',
      },
    );
    const written = writeDocx(readDocx(source).doc).bytes;
    const settings = OpcPackage.open(written).getPart('word/settings.xml');
    expect(settings).toBeDefined();
    expect(decode(settings!)).toMatch(
      /<w:gutterAtTop\/><w:evenAndOddHeaders\/><w:compat><w:doNotExpandShiftReturn\/><w:footnoteLayoutLikeWW8\/><w:adjustLineHeightInTable\/><w:doNotUseHTMLParagraphAutoSpacing\/><w:splitPgBreakAndParaMark\/><\/w:compat>/u,
    );
    const again = readDocx(written).doc;
    expect(again.sections.every((s) => s.properties.evenAndOddHeaders === true)).toBe(true);
    expect(again.gutterAtTop).toBe(true);
    expect(again.doNotExpandShiftReturn).toBe(true);
    expect(again.footnoteLayoutLikeWW8).toBe(true);
    expect(again.adjustLineHeightInTable).toBe(true);
    expect(again.splitPgBreakAndParaMark).toBe(true);
    expect(again.doNotUseHTMLParagraphAutoSpacing).toBe(true);
  });

  it('keeps the version of Word the document is laid out for, last in w:compat', () => {
    // [MS-DOCX] compatibilityMode — written without it, a Word 2013 document
    // opened again in Compatibility Mode: laid out as Word 2007 laid it out.
    const mode =
      '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>';
    const source = buildDocxFromBody('<w:p><w:r><w:t>Body</w:t></w:r></w:p>', {
      settingsXml: `<w:compat><w:doNotExpandShiftReturn/>${mode}</w:compat>`,
    });
    const written = writeDocx(readDocx(source).doc).bytes;
    const settings = OpcPackage.open(written).getPart('word/settings.xml');
    expect(decode(settings!)).toContain(`<w:compat><w:doNotExpandShiftReturn/>${mode}</w:compat>`);
    expect(readDocx(written).doc.compatibilityMode).toBe(15);
  });

  it('writes no settings part where the document states none', () => {
    const written = writeDocx(
      readDocx(buildDocxFromBody('<w:p><w:r><w:t>Body</w:t></w:r></w:p>')).doc,
    ).bytes;
    expect(OpcPackage.open(written).getPart('word/settings.xml')).toBeUndefined();
  });
});

describe('a document written for another program to read', () => {
  const bodyOf = (bytes: Uint8Array): string =>
    decode(OpcPackage.open(bytes).getMainDocument().data);

  it('names the FAMILY a face belongs to, and lists it in the font table (§17.8.3)', () => {
    // A PDF names a face — `Inter-SemiBold` — and a reader looks a font up by
    // the family it was installed under. Written as the face, an invoice set in
    // Inter came back in LibreOffice's default serif.
    const { doc } = readDocx(
      buildDocxFromBody(
        '<w:p><w:r><w:rPr><w:rFonts w:ascii="inter-semibold" w:hAnsi="inter-semibold"/><w:b/></w:rPr>' +
          '<w:t>Invoice</w:t></w:r></w:p>',
      ),
    );
    const flow: FlowDoc = {
      ...doc,
      faceFamilies: new Map([['inter-semibold', { family: 'Inter', generic: 'swiss' as const }]]),
    };
    const bytes = writeDocx(flow).bytes;
    expect(bodyOf(bytes)).toContain(
      '<w:rFonts w:ascii="Inter" w:hAnsi="Inter" w:eastAsia="Inter" w:cs="Inter"/>',
    );
    const table = OpcPackage.open(bytes).getPart('word/fontTable.xml');
    expect(table).toBeDefined();
    expect(decode(table!)).toContain(
      '<w:font w:name="Inter"><w:family w:val="swiss"/><w:pitch w:val="variable"/></w:font>',
    );
  });

  it('writes a page number as a COMPLEX field, in the run’s own properties (§17.16.18)', () => {
    // Inside `w:fldSimple` LibreOffice sets the result in the paragraph's
    // default size: a receipt's "Page 1 of 2" came back with both numbers half
    // as large again as the words around them.
    const { doc } = readDocx(
      buildDocxFromBody(
        '<w:p><w:r><w:rPr><w:sz w:val="15"/></w:rPr><w:t xml:space="preserve">Page </w:t></w:r>' +
          '<w:fldSimple w:instr=" PAGE \\* MERGEFORMAT "><w:r><w:rPr><w:sz w:val="15"/></w:rPr>' +
          '<w:t>1</w:t></w:r></w:fldSimple></w:p>',
      ),
    );
    const bytes = writeDocx(doc).bytes;
    const xml = bodyOf(bytes);
    expect(xml).not.toContain('w:fldSimple');
    for (const piece of [
      '<w:fldChar w:fldCharType="begin"/>',
      '<w:instrText xml:space="preserve"> PAGE \\* MERGEFORMAT </w:instrText>',
      '<w:fldChar w:fldCharType="separate"/>',
      '<w:fldChar w:fldCharType="end"/>',
    ]) {
      expect(xml).toContain(`<w:rPr><w:sz w:val="15"/></w:rPr>${piece}`);
    }
    // …and it reads back as the page number it is.
    const runs = readDocx(bytes).doc.body.flatMap((b) =>
      b.kind === 'paragraph' ? b.paragraph.runs : [],
    );
    expect(runs.some((r) => r.field === 'PAGE')).toBe(true);
  });

  it('writes the rule between two ruled paragraphs as `w:between` (§17.3.1.5)', () => {
    // §17.3.1.24 CT_PBdr has no inside edges; the rule between two members of
    // a bordered set is `w:between`, and `w:insideH` there is a file Word turns
    // away.
    const para =
      '<w:p><w:pPr><w:pBdr><w:top w:val="single" w:sz="6" w:color="EBEBEB"/>' +
      '<w:between w:val="single" w:sz="6" w:color="EBEBEB"/></w:pBdr></w:pPr>' +
      '<w:r><w:t>Subtotal</w:t></w:r></w:p>';
    const { doc } = readDocx(buildDocxFromBody(para + para));
    const first = doc.body[0];
    expect(
      first?.kind === 'paragraph' && first.paragraph.properties.borders?.insideH,
    ).toMatchObject({ style: 'single', colorHex: 'EBEBEB' });
    const xml = bodyOf(writeDocx(doc).bytes);
    expect(xml).toContain('<w:between w:val="single" w:sz="6" w:color="EBEBEB"/>');
    expect(xml).not.toContain('w:insideH');
  });

  it('writes a border as it was read: a double at its w:sz, a dash-dot rule as ST_Border names it', () => {
    // A double's width is three times its w:sz, each line w:sz wide; written
    // as its width it came back three times as heavy each time round. The
    // model names the dash-dot pair as a spreadsheet does, which §17.18.2 does
    // not: written as `dashDot` it was no ST_Border at all.
    const body =
      '<w:tbl><w:tblPr><w:tblBorders><w:top w:val="dotDash" w:sz="4"/>' +
      '<w:left w:val="dotDotDash" w:sz="4"/><w:bottom w:val="double" w:sz="4"/></w:tblBorders></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:p><w:r><w:t>X</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
      '<w:p><w:pPr><w:pBdr><w:top w:val="double" w:sz="12"/></w:pBdr></w:pPr></w:p>';
    let bytes = buildDocxFromBody(body);
    for (let i = 0; i < 2; i++) bytes = writeDocx(readDocx(bytes).doc).bytes;
    const xml = bodyOf(bytes);
    expect(xml).toContain(
      '<w:tblBorders><w:top w:val="dotDash" w:sz="4"/><w:left w:val="dotDotDash" w:sz="4"/>' +
        '<w:bottom w:val="double" w:sz="4"/></w:tblBorders>',
    );
    expect(xml).toContain('<w:pBdr><w:top w:val="double" w:sz="12"/></w:pBdr>');
  });

  it('writes a paragraph rule the model draws in parts or strokes as the document spelled it', () => {
    // A compound, 3-D or stroked pattern is drawn as lines or strokes as deep
    // as the whole pattern: spelled from its style and width, a wave of w:sz 4
    // came back a solid rule of 3 pt, an emboss of 4 one of 2, a
    // thinThickSmallGap a double.
    const rules: ReadonlyArray<[string, string]> = [
      ['top', 'wave'],
      ['left', 'threeDEmboss'],
      ['bottom', 'thinThickSmallGap'],
      ['right', 'dashDotStroked'],
    ];
    const body =
      '<w:p><w:pPr><w:pBdr>' +
      rules
        .map(([side, val]) => `<w:${side} w:val="${val}" w:sz="4" w:space="4" w:color="FF0000"/>`)
        .join('') +
      '</w:pBdr></w:pPr><w:r><w:t>Boxed</w:t></w:r></w:p>';
    let bytes = buildDocxFromBody(body);
    for (let i = 0; i < 2; i++) bytes = writeDocx(readDocx(bytes).doc).bytes;
    const xml = bodyOf(bytes);
    for (const [side, val] of rules)
      expect(xml).toContain(`<w:${side} w:val="${val}" w:sz="4" w:space="4" w:color="FF0000"/>`);
  });

  it('reads an outset rule as Word draws it and writes it back as it was read (tdf104354-2)', () => {
    // tdf104354-2.docx boxes its cells in outset rules of w:sz 6. Word for Mac
    // draws outset and inset as one line of the stated width, as single:
    // 0.72pt at w:sz 6 and 2.88pt at 24 (our probe's PDF). They were read as a
    // double three times as wide, 2.25pt, and written back as a double of 18.
    const side = (s: string): string =>
      `<w:${s} w:val="outset" w:sz="6" w:space="0" w:color="auto"/>`;
    const body =
      '<w:tbl><w:tblPr><w:tblW w:w="2000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
      `<w:tr><w:tc><w:tcPr><w:tcBorders>${['top', 'left', 'bottom', 'right'].map(side).join('')}</w:tcBorders></w:tcPr>` +
      '<w:p><w:r><w:t>X</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
    const cellBorders = (bytes: Uint8Array) => {
      const tbl = readDocx(bytes).doc.body.find((el) => el.kind === 'table');
      if (tbl?.kind !== 'table') throw new Error('expected table');
      return tbl.table.rows[0]!.cells[0]!.properties.borders;
    };
    const written = writeDocx(readDocx(buildDocxFromBody(body)).doc).bytes;
    expect(bodyOf(written)).toContain('<w:top w:val="single" w:sz="6"/>');
    for (const bytes of [buildDocxFromBody(body), written]) {
      const borders = cellBorders(bytes);
      for (const s of ['top', 'left', 'bottom', 'right'] as const) {
        expect(borders?.[s]).toMatchObject({ style: 'single', width: 0.75 });
      }
    }
  });

  it("writes a paragraph's shading, and how far its rules stand off it (§17.3.1.31)", () => {
    const para =
      '<w:p><w:pPr><w:pBdr><w:top w:val="single" w:sz="4" w:space="6" w:color="404040"/></w:pBdr>' +
      '<w:shd w:val="clear" w:color="auto" w:fill="404040"/></w:pPr>' +
      '<w:r><w:rPr><w:color w:val="FFFFFF"/></w:rPr><w:t>Canvas element</w:t></w:r></w:p>';
    const { doc } = readDocx(buildDocxFromBody(para));
    const xml = bodyOf(writeDocx(doc).bytes);
    expect(xml).toContain('<w:shd w:val="clear" w:color="auto" w:fill="404040"/>');
    expect(xml).toContain('<w:top w:val="single" w:sz="4" w:space="6" w:color="404040"/>');
    // …and it reads back as it was written.
    const back = readDocx(writeDocx(doc).bytes).doc.body[0];
    expect(back?.kind === 'paragraph' && back.paragraph.properties.shading).toEqual({
      colorHex: '404040',
    });
  });

  it('writes a foot whose run names no face at all', () => {
    // A band's runs come with RAW properties, and a run the page set in a face
    // with no name has no font map: ZapfDingbats.pdf's foot threw, and the
    // whole package with it.
    const { doc } = readDocx(buildDocxFromBody('<w:p><w:r><w:t>body</w:t></w:r></w:p>'));
    const foot = {
      kind: 'paragraph' as const,
      paragraph: { properties: {}, runs: [{ text: 'Page 1', properties: {} }] },
    };
    const flow = {
      ...doc,
      sections: doc.sections.map((s) => ({
        ...s,
        properties: {
          ...s.properties,
          footers: [{ type: 'default' as const, relationshipId: 'rIdFoot' }],
        },
      })),
      headersFooters: new Map([['rIdFoot', [foot]]]),
    } as unknown as FlowDoc;
    expect(() => writeDocx(flow)).not.toThrow();
  });

  it('writes z-orders the way Word reads them (§20.4.2.3)', () => {
    // Word reads a relativeHeight of 0 or 1 as ABOVE everything, and a
    // negative one is no value the attribute admits: a PDF's first two marks
    // came back over everything drawn after them, and a tagged reading, which
    // counts up from minus a million, wrote numbers no reader should accept.
    const mark = (z: number) =>
      shapeBlock(
        {
          orderKey: [z],
          segs: [
            { op: 'move', x: 10, y: 10 },
            { op: 'line', x: 20, y: 10 },
            { op: 'line', x: 20, y: 20 },
            { op: 'close' },
          ],
          minX: 10,
          minY: 10,
          maxX: 20,
          maxY: 20,
          fillHex: '2E6DAD',
        },
        { left: 0, top: 100 },
        z,
      );
    const { doc } = readDocx(buildDocxFromBody('<w:p><w:r><w:t>after</w:t></w:r></w:p>'));
    const xml = bodyOf(writeDocx({ ...doc, body: [mark(-1_000_000), mark(0), mark(1)] }).bytes);
    const heights = [...xml.matchAll(/relativeHeight="(\d+)"/gu)].map((m) => Number(m[1]));
    expect(heights).toHaveLength(3);
    expect(heights.every((h) => h >= 2)).toBe(true);
    expect([...heights].sort((a, b) => a - b)).toEqual(heights);
  });

  it('anchors a floating mark in a paragraph that takes no room (§17.3.1.33)', () => {
    // Every rule and fill a page draws is anchored where it was drawn. The
    // paragraph carrying it is on no page, and written bare it took a reader's
    // default line: a blank line in the flow for each.
    const rule = shapeBlock(
      {
        orderKey: [0],
        segs: [
          { op: 'move', x: 30, y: 700 },
          { op: 'line', x: 582, y: 700 },
          { op: 'line', x: 582, y: 701 },
          { op: 'line', x: 30, y: 701 },
          { op: 'close' },
        ],
        minX: 30,
        minY: 700,
        maxX: 582,
        maxY: 701,
        fillHex: 'EBEBEB',
      },
      { left: 0, top: 792 },
      0,
      true,
    );
    const { doc } = readDocx(buildDocxFromBody('<w:p><w:r><w:t>after</w:t></w:r></w:p>'));
    const xml = bodyOf(writeDocx({ ...doc, body: [rule, ...doc.body] }).bytes);
    expect(xml).toMatch(
      /<w:p><w:pPr><w:spacing w:line="1" w:lineRule="exact"\/><\/w:pPr><w:r><w:drawing>/u,
    );
    expect(FLOAT_CARRIER.spacingLineRule).toBe('exact');
  });
});

describe('what a Word document states is on its copy', () => {
  type Item = Extract<FlowDoc['body'][number], { kind: 'paragraph' }>['paragraph'];
  const paragraphs = (doc: FlowDoc): Array<Item> =>
    doc.body.flatMap((el) => (el.kind === 'paragraph' ? [el.paragraph] : []));
  const part = (bytes: Uint8Array, name: string): string =>
    decode(OpcPackage.open(bytes).getPart(`word/${name}`)!);
  const p = (text: string, pPr = '', rPr = ''): string =>
    `<w:p><w:pPr>${pPr}</w:pPr><w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const DEFAULTS =
    '<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/>' +
    '<w:lang w:val="pl-PL" w:eastAsia="ja-JP" w:bidi="he-IL"/></w:rPr></w:rPrDefault>' +
    '<w:pPrDefault/></w:docDefaults>';

  it('names the styles where w:contextualSpacing goes by them (§17.3.1.9), and nowhere else', () => {
    const styles =
      `${DEFAULTS}<w:style w:type="paragraph" w:default="1" w:styleId="Standard"><w:name w:val="Normal"/></w:style>` +
      '<w:style w:type="paragraph" w:styleId="Listenabsatz"><w:name w:val="List Paragraph"/>' +
      '<w:pPr><w:spacing w:after="160"/><w:contextualSpacing/></w:pPr></w:style>' +
      // An id the package has for a style of its own.
      '<w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Fancy"/></w:style>';
    const list = '<w:pStyle w:val="Listenabsatz"/>';
    const source = readDocx(
      buildDocxFromBody(
        p('one', list) +
          p('two', list) +
          p('body', '<w:pStyle w:val="Standard"/>') +
          p('fancy', '<w:pStyle w:val="Normal"/>'),
        { stylesXml: styles },
      ),
    ).doc;
    const written = writeDocx(source).bytes;
    const copy = paragraphs(readDocx(written).doc).map((q) => q.properties);
    expect(copy.map((q) => q.contextualSpacing)).toEqual([true, true, false, false]);
    expect(copy.map((q) => q.styleId)).toEqual([
      'Listenabsatz',
      'Listenabsatz',
      'Normal',
      'Normal_',
    ]);
    expect(copy.map((q) => q.spacingAfter)).toEqual([8, 8, 0, 0]);
    expect(part(written, 'styles.xml')).toContain(
      '<w:style w:type="paragraph" w:styleId="Listenabsatz"><w:name w:val="List Paragraph"/>' +
        '<w:basedOn w:val="Normal"/></w:style>',
    );
    const plain = readDocx(
      buildDocxFromBody(p('fancy', '<w:pStyle w:val="Normal"/>'), { stylesXml: styles }),
    ).doc;
    expect(part(writeDocx(plain).bytes, 'document.xml')).not.toContain('w:pStyle');
  });

  it('keeps two tables one after the other apart, by a style (§17.4.62)', () => {
    const styles =
      `${DEFAULTS}<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/></w:style>` +
      '<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/></w:style>' +
      '<w:style w:type="table" w:styleId="Own"><w:name w:val="Own"/></w:style>' +
      '<w:style w:type="table" w:styleId="Own2"><w:name w:val="Own2"/></w:style>';
    const tbl = (style = ''): string =>
      `<w:tbl><w:tblPr>${style && `<w:tblStyle w:val="${style}"/>`}<w:tblW w:w="3000" w:type="dxa"/></w:tblPr>` +
      '<w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>' +
      `${p('cell')}</w:tc></w:tr></w:tbl>`;
    /** The style each table of the copy names. */
    const named = (body: string, wordSet = true): Array<string | undefined> => {
      const { typesetBy, ...rest } = readDocx(buildDocxFromBody(body, { stylesXml: styles })).doc;
      const { bytes } = writeDocx(wordSet && typesetBy ? { ...rest, typesetBy } : rest);
      const tables = part(bytes, 'document.xml').split('<w:tbl>').slice(1);
      const out = tables.map((t) => /^<w:tblPr><w:tblStyle w:val="([^"]*)"/.exec(t)?.[1]);
      const sheet = part(bytes, 'styles.xml');
      const has = [...sheet.matchAll(/w:styleId="(Table(?!Normal)[^"]*)"/g)].map((m) => m[1]);
      expect(has.sort()).toEqual([...new Set(out.filter((id) => id !== undefined))].sort());
      // Under a style that states no indent Word 2010 and earlier keep a table in the column.
      const indented = [...sheet.matchAll(/w:styleId="([^"]*)">(?:(?!<\/w:style>).)*<w:tblInd/g)];
      expect(indented.map((m) => m[1]).filter((id) => id!.includes('Inset'))).toEqual([]);
      if (out.includes('TableApart')) expect(indented.map((m) => m[1])).toContain('TableApart');
      return out;
    };
    const none = undefined;
    // tdf104061_tableSectionColumns.docx: LibreOffice made one table of the three.
    expect(named(tbl() + tbl('TableGrid') + tbl() + p('x'))).toEqual([none, 'TableApart', none]);
    // One style, and Word itself takes them for one table.
    expect(named(tbl('TableGrid') + tbl('TableGrid') + p('x'))).toEqual([none, none]);
    expect(named(tbl() + p('x') + tbl('TableGrid') + p('x'))).toEqual([none, none]);
    // Tables of any other source stood apart.
    expect(named(tbl() + tbl() + p('x'), false)).toEqual([none, 'TableApart']);
    // One that Word keeps in the column, beside those that stand out of it.
    expect(named(tbl() + tbl('Own') + tbl('Own2') + p('x'))).toEqual([
      none,
      'TableInsetApart',
      'TableInset',
    ]);
    // …and in a document of no others, with no Normal Table to stand it out.
    expect(named(tbl('Own') + p('x') + tbl('Own2') + p('x'))).toEqual([none, none]);
  });

  it('keeps the columns a row leaves empty after it, and its own alignment (§17.4.15)', () => {
    const cell = (w: number): string =>
      `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>${p('cell')}</w:tc>`;
    const trPr =
      '<w:trPr><w:gridBefore w:val="1"/><w:wBefore w:w="500" w:type="dxa"/><w:gridAfter w:val="2"/>' +
      '<w:wAfter w:w="1100" w:type="dxa"/><w:jc w:val="center"/></w:trPr>';
    const body =
      '<w:tbl><w:tblPr><w:tblW w:w="3600" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="500"/>' +
      '<w:gridCol w:w="2000"/><w:gridCol w:w="800"/><w:gridCol w:w="300"/></w:tblGrid>' +
      `<w:tr>${trPr}${cell(2000)}</w:tr>` +
      `<w:tr>${cell(500)}${cell(2000)}${cell(800)}${cell(300)}</w:tr></w:tbl>${p('x')}`;
    const written = part(writeDocx(readDocx(buildDocxFromBody(body)).doc).bytes, 'document.xml');
    expect(written.match(/<w:trPr>.*?<\/w:trPr>/g)).toEqual([trPr]);
    // A row that stops short and says nothing is left so: gridbefore.docx.
    const short = body.replace(trPr, '');
    expect(
      part(writeDocx(readDocx(buildDocxFromBody(short)).doc).bytes, 'document.xml'),
    ).not.toContain('<w:gridAfter');
  });

  it('keeps the bold, the slant and the size of its complex script (§17.3.2.2)', () => {
    const forms = (doc: FlowDoc): Array<unknown> =>
      paragraphs(doc).map(({ runs: [r] }) => {
        const { bold, italic, fontSizePt, boldCs, italicCs, fontSizeCsPt, latinForm } =
          r!.properties;
        return { bold, italic, fontSizePt, boldCs, italicCs, fontSizeCsPt, latinForm };
      });
    const source = readDocx(
      buildDocxFromBody(
        p('latin', '', '<w:b/><w:sz w:val="18"/><w:szCs w:val="28"/>') +
          p('both', '', '<w:bCs/><w:i/><w:sz w:val="18"/>') +
          p('שלום', '', '<w:b/><w:iCs/><w:sz w:val="18"/><w:szCs w:val="28"/><w:rtl/>'),
        { stylesXml: DEFAULTS },
      ),
    ).doc;
    const [latin, both, rtl] = forms(source) as Array<Record<string, unknown>>;
    expect(latin).toMatchObject({ bold: true, fontSizePt: 9, fontSizeCsPt: 14 });
    expect(both).toMatchObject({ bold: false, boldCs: true, italic: true });
    expect(rtl).toMatchObject({ bold: false, italic: true, fontSizePt: 14 });
    expect(forms(readDocx(writeDocx(source).bytes).doc)).toEqual(forms(source));
    // A document of another program states one of each, and the copy both.
    const { fontSizeCsPt: _size, ...one } = paragraphs(source)[0]!.runs[0]!.properties;
    const other: FlowDoc = {
      ...source,
      body: [
        {
          kind: 'paragraph',
          paragraph: { properties: {}, runs: [{ text: 'x', properties: one }] },
        },
      ],
    };
    expect(part(writeDocx(other).bytes, 'document.xml')).toContain(
      '<w:b/><w:bCs/><w:sz w:val="18"/><w:szCs w:val="18"/>',
    );
  });

  it('keeps the document grid, who stands off it, and a side tab that reads upwards', () => {
    const source = readDocx(
      buildDocxFromBody(
        p('on') +
          p('off', '<w:snapToGrid w:val="0"/>') +
          p('up', '<w:textDirection w:val="btLr"/>') +
          p('tight', '<w:spacing w:line="-260" w:lineRule="auto"/>') +
          '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:docGrid w:type="lines" w:linePitch="360"/></w:sectPr>',
      ),
    ).doc;
    const copy = readDocx(writeDocx(source).bytes).doc;
    expect(source.sections[0]?.properties.gridLinePitchPt).toBe(18);
    expect(copy.sections[0]?.properties.gridLinePitchPt).toBe(18);
    const of = paragraphs(copy).map((q) => q.properties);
    expect(of.map((q) => q.snapToGrid)).toEqual([undefined, false, undefined, undefined]);
    expect(of[2]?.textDirection).toBe('btLr');
    expect(of[3]?.spacingLine).toBe(-13);
  });

  it('writes a tab to an edge of the column as the w:ptab it is (§17.3.3.15)', () => {
    const header =
      '<w:p><w:r><w:t>left</w:t></w:r>' +
      '<w:r><w:ptab w:relativeTo="margin" w:alignment="center" w:leader="none"/><w:t>mid</w:t></w:r>' +
      '<w:r><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/><w:t>right</w:t></w:r></w:p>';
    const source = readDocx(
      buildDocxFromBody(
        p('body') +
          '<w:sectPr><w:headerReference w:type="default" r:id="rId10"/><w:pgSz w:w="12240" w:h="15840"/>' +
          '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>',
        { headerXml: header },
      ),
    ).doc;
    const xml = part(writeDocx(source).bytes, 'header1.xml');
    // …with a stop where each goes, for LibreOffice, which takes it for a tab.
    expect(xml).toContain(
      '<w:tabs><w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/></w:tabs>',
    );
    expect(xml).toMatch(
      /left<\/w:t><\/w:r>.*w:alignment="center" w:leader="none"\/>.*mid<.*w:alignment="right" w:leader="none"\/>.*right</u,
    );
    expect(xml).not.toContain('<w:tab/>');
    expect(xml).not.toContain('w:pos="0"');
  });

  it('keeps what a list level says of its number, in the order of the schema', () => {
    const level =
      '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>' +
      '<w:pPr><w:tabs><w:tab w:val="num" w:pos="720"/></w:tabs><w:ind w:left="720" w:hanging="360"/><w:jc w:val="right"/></w:pPr>' +
      '<w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="Batang" w:hint="default"/><w:bCs/><w:caps/>' +
      '<w:color w:val="auto"/><w:spacing w:val="20"/><w:sz w:val="18"/><w:szCs w:val="28"/><w:lang w:val="pl-PL"/></w:rPr></w:lvl>';
    const source = readDocx(
      buildDocxFromBody(
        p('kept', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>') +
          p(
            'taken away',
            '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:tabs><w:tab w:val="clear" w:pos="720"/></w:tabs>',
          ),
        {
          numberingXml: `<w:abstractNum w:abstractNumId="0">${level}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>`,
        },
      ),
    ).doc;
    const written = writeDocx(source).bytes;
    const copy = readDocx(written).doc;
    const first = (doc: FlowDoc): unknown => doc.numbering?.abstractNums.get('0')?.levels.get(0);
    expect(first(copy)).toEqual(first(source));
    expect(part(written, 'numbering.xml')).toMatch(/<w:tabs>.*<w:ind .*<w:jc /u);
    const stops = (doc: FlowDoc): Array<unknown> =>
      paragraphs(doc).map((q) => q.properties.tabs?.map((t) => t.positionPt));
    expect(stops(source)).toEqual([[36], []]);
    expect(stops(copy)).toEqual(stops(source));
  });

  it('is in the language of the defaults (§17.3.2.20)', () => {
    const source = readDocx(buildDocxFromBody(p('tekst'), { stylesXml: DEFAULTS })).doc;
    expect(source.language).toBe('pl-PL');
    const written = writeDocx(source).bytes;
    expect(readDocx(written).doc.language).toBe('pl-PL');
    expect(part(written, 'styles.xml')).toContain(
      '<w:lang w:val="pl-PL" w:eastAsia="ja-JP" w:bidi="he-IL"/></w:rPr></w:rPrDefault>',
    );
  });

  it('leaves out the half of the defaults its package left to Word (§17.7.5)', () => {
    // Word fills a half that is not there from its template: 12pt, and 8pt
    // after lines of 278/240. An empty w:rPrDefault is there, and is 10pt.
    const halves = (stylesXml: string): [boolean, boolean, FlowDoc] => {
      const source = readDocx(
        buildDocxFromBody(p('plain') + p('stated', '<w:spacing w:after="0" w:line="240"/>'), {
          stylesXml,
        }),
      ).doc;
      const written = writeDocx(source).bytes;
      const xml = part(written, 'styles.xml');
      return [
        xml.includes('<w:rPrDefault>'),
        xml.includes('<w:pPrDefault>'),
        readDocx(written).doc,
      ];
    };
    const [run, paragraph, neither] = halves('<w:docDefaults/>');
    expect([run, paragraph]).toEqual([false, false]);
    expect(neither.styles.wordTemplate?.run?.fontSizePt).toBe(12);
    const [plain, stated] = paragraphs(neither).map((q) => q.properties);
    expect([plain?.spacingAfterDefault, plain?.spacingLineDefault]).toEqual([true, true]);
    expect([stated?.spacingAfterDefault, stated?.spacingLineDefault]).toEqual([
      undefined,
      undefined,
    ]);
    const [empty, both, unsized] = halves(
      '<w:docDefaults><w:rPrDefault><w:rPr/></w:rPrDefault><w:pPrDefault/></w:docDefaults>',
    );
    expect([empty, both]).toEqual([true, true]);
    expect(unsized.styles.wordTemplate).toBeUndefined();
    expect(paragraphs(unsized)[0]?.runs[0]?.properties).toMatchObject({
      fontSizeDefault: true,
      fontSizeCsPt: 10,
    });
  });

  it('writes a symbol by its font and code, a checkbox as its field, and a page number with no result', () => {
    const field = (code: string, data = ''): string =>
      `<w:r><w:fldChar w:fldCharType="begin">${data}</w:fldChar></w:r><w:r><w:instrText> ${code} </w:instrText></w:r>` +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
    const box =
      '<w:ffData><w:checkBox><w:size w:val="28"/><w:default w:val="1"/></w:checkBox></w:ffData>';
    const source = readDocx(
      buildDocxFromBody(
        '<w:p><w:r><w:sym w:font="Wingdings" w:char="F0E8"/></w:r></w:p>' +
          `<w:p>${field('FORMCHECKBOX', box)}</w:p><w:p>${field('PAGE')}</w:p>`,
      ),
    ).doc;
    const runs = (doc: FlowDoc): Array<unknown> =>
      paragraphs(doc).map((q) =>
        q.runs.map(({ text, symbolFont, writtenAs, formCheckBox, field: page }) => ({
          text,
          symbolFont,
          writtenAs,
          formCheckBox,
          page,
        })),
      );
    expect(runs(source)).toMatchObject([
      [{ symbolFont: 'Wingdings', writtenAs: '\uF0E8' }],
      [{ formCheckBox: { checked: true, sizePt: 14 } }],
      [{ text: '', page: 'PAGE' }],
    ]);
    expect(runs(readDocx(writeDocx(source).bytes).doc)).toEqual(runs(source));
  });

  // What stands of a table: where it floats, and what its rows leave empty.
  const table = (rows: string, pr: string, grid = [2000, 1000, 1500]): string =>
    `<w:tbl><w:tblPr>${pr}<w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>` +
    `${grid.map((w) => `<w:gridCol w:w="${String(w)}"/>`).join('')}</w:tblGrid>${rows}</w:tbl>`;
  const cell = (text: string): string =>
    `<w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/></w:tcPr>${p(text)}</w:tc>`;
  const tables = (doc: FlowDoc) =>
    doc.body.flatMap((el) => (el.kind === 'table' ? [el.table] : []));

  it('keeps where a floating table stands (§17.4.58), and the columns a row leaves empty (§17.4.14)', () => {
    const at = (attrs: string): string =>
      table(`<w:tr>${cell('a')}</w:tr>`, `<w:tblpPr ${attrs}/>`, [1500]);
    const source = readDocx(
      buildDocxFromBody(
        at(
          'w:leftFromText="180" w:rightFromText="140" w:topFromText="20" w:bottomFromText="40" w:vertAnchor="page" w:horzAnchor="margin" w:tblpX="-200" w:tblpY="2881"',
        ) +
          at(
            'w:vertAnchor="margin" w:horzAnchor="page" w:tblpXSpec="outside" w:tblpYSpec="bottom"',
          ) +
          at('w:vertAnchor="text" w:tblpY="1"') +
          table(
            `<w:tr><w:trPr><w:gridBefore w:val="2"/><w:wBefore w:w="3000" w:type="dxa"/></w:trPr>${cell('b')}</w:tr>`,
            '',
          ) +
          p('end'),
      ),
    ).doc;
    const floats = (doc: FlowDoc): Array<unknown> => tables(doc).map((t) => t.properties.float);
    expect(floats(source)).toMatchObject([
      {
        posH: { relativeFrom: 'margin', offsetPt: -10 },
        posV: { relativeFrom: 'page', offsetPt: 144.05 },
        wrapDist: { leftPt: 9, rightPt: 7, topPt: 1, bottomPt: 2 },
      },
      { posH: { align: 'outside' }, posV: { relativeFrom: 'margin', align: 'bottom' } },
      { posH: { relativeFrom: 'column' }, posV: { relativeFrom: 'paragraph', offsetPt: 0.05 } },
      undefined,
    ]);
    const written = writeDocx(source).bytes;
    expect(floats(readDocx(written).doc)).toEqual(floats(source));
    expect(tables(readDocx(written).doc)[3]!.rows[0]!.properties.gridBefore).toBe(2);
    const xml = part(written, 'document.xml');
    expect(xml).toContain('<w:gridBefore w:val="2"/><w:wBefore w:w="3000" w:type="dxa"/>');
    // §17.4.59 CT_TblPrBase: before the width.
    expect(xml).toMatch(/<w:tblPr><w:tblpPr [^>]*\/><w:tblW /);
  });

  it('keeps a section’s page borders, line numbers, gutter and the rule between its columns (§17.6)', () => {
    const side = (name: string): string =>
      `<w:${name} w:val="single" w:sz="12" w:space="24" w:color="FF0000" w:shadow="1"/>`;
    const source = readDocx(
      buildDocxFromBody(
        `${p('text')}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>` +
          '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="280"/>' +
          `<w:pgBorders w:display="firstPage" w:offsetFrom="page">${['top', 'left', 'bottom', 'right'].map(side).join('')}</w:pgBorders>` +
          '<w:lnNumType w:countBy="5" w:start="3" w:distance="400" w:restart="continuous"/>' +
          '<w:cols w:num="2" w:sep="1" w:space="720"/></w:sectPr>',
        {
          stylesXml: `${DEFAULTS}<w:style w:type="character" w:styleId="Zeilennummer"><w:name w:val="line number"/><w:rPr><w:b/><w:sz w:val="16"/></w:rPr></w:style>`,
        },
      ),
    ).doc;
    const { margins, pageBorders, lineNumbering, columns } = source.sections[0]!.properties;
    expect(margins?.gutter).toBe(14);
    expect(pageBorders).toMatchObject({
      display: 'firstPage',
      offsetFrom: 'page',
      borders: { left: { spacePt: 24, shadow: true } },
    });
    expect(lineNumbering).toMatchObject({
      countBy: 5,
      start: 4,
      distancePt: 20,
      restart: 'continuous',
      runProperties: { bold: true, fontSizePt: 8 },
    });
    expect(columns?.separator).toBe(true);
    const written = writeDocx(source).bytes;
    const copy = readDocx(written).doc.sections[0]!.properties;
    expect(copy.margins).toEqual(margins);
    expect(copy.pageBorders).toEqual(pageBorders);
    expect(copy.lineNumbering).toEqual(lineNumbering);
    expect(copy.columns).toEqual(columns);
    // §17.6.17 CT_SectPr's order.
    expect(part(written, 'document.xml')).toMatch(
      /<w:pgMar [^>]*\/><w:pgBorders .*<\/w:pgBorders><w:lnNumType [^>]*\/><w:cols /,
    );
  });

  it('fills its pages with their colour, gradient or picture, and has them printed (§17.2.1)', () => {
    const plain = readDocx(buildDocxFromBody(p('text'))).doc;
    const stop = (offset: number, colorHex: string) => ({ offset, colorHex });
    const gradient = (g: object): FlowDoc =>
      ({
        ...plain,
        pageBackgroundColorHex: 'FFFFFF',
        pageBackgroundFill: { kind: 'gradient', gradient: g },
      }) as unknown as FlowDoc;
    const [red, blue, green] = ['FF0000', '0000FF', '00FF00'] as const;
    const pages: ReadonlyArray<FlowDoc> = [
      { ...plain, pageBackgroundColorHex: 'FFEEDD' },
      gradient({ kind: 'linear', angle: 90, stops: [stop(0, red), stop(1, blue)] }),
      gradient({ kind: 'linear', angle: 45, stops: [stop(0, red), stop(0.5, blue), stop(1, red)] }),
      gradient({
        kind: 'linear',
        angle: 0,
        stops: [stop(0, red), stop(0.3, green), stop(1, blue)],
      }),
    ];
    for (const flow of pages) {
      const { bytes, losses } = writeDocx(flow);
      const copy = readDocx(bytes).doc;
      expect(losses).toEqual([]);
      expect(copy.pageBackgroundColorHex).toBe(flow.pageBackgroundColorHex);
      const { angle, stops, kind } = flow.pageBackgroundFill?.gradient ?? {};
      const back = copy.pageBackgroundFill?.gradient;
      expect(back?.kind).toBe(kind);
      expect(back && (((back.angle ?? 0) % 360) + 360) % 360).toBe(angle);
      expect(back?.stops.map((s) => stop(Math.round(s.offset * 100) / 100, s.colorHex))).toEqual(
        stops?.map((s) => stop(s.offset, s.colorHex)),
      );
      expect(part(bytes, 'settings.xml')).toMatch(/<w:settings[^>]*><w:displayBackgroundShape\/>/);
    }
    expect(part(writeDocx(plain).bytes, 'document.xml')).not.toContain('w:background');
  });

  it('keeps a picture bullet (§17.9.21), a line’s colour where none is drawn, and an equation’s size', () => {
    const lvl =
      '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/>' +
      '<w:rPr><w:u w:color="00FF00"/><w14:ligatures w14:val="standard" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"/></w:rPr></w:lvl>';
    const read = readDocx(
      buildDocxFromBody(
        p('item', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>') +
          p('ruled', '', '<w:u w:color="FF0000"/>') +
          '<w:p><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:f><m:num><m:r><w:rPr><w:sz w:val="40"/></w:rPr><m:t>a</m:t></m:r></m:num>' +
          '<m:den><m:r><w:rPr><w:sz w:val="40"/></w:rPr><m:t>b</m:t></m:r></m:den></m:f></m:oMath></w:p>',
        {
          numberingXml: `<w:abstractNum w:abstractNumId="0">${lvl}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>`,
        },
      ),
    ).doc;
    const image = buildTinyPng(2, 2, [9, 9, 9, 255]);
    const resources = new ResourceStore();
    const picBullet = { resource: resources.put(image), widthPt: pt(9), heightPt: pt(8) };
    const [abstract] = [...read.numbering!.abstractNums.values()];
    const bullet: NumberingLevel = { ...abstract!.levels.get(0)!, picBullet };
    const levels = new Map([[0, bullet]]);
    const abstractNums = new Map([[abstract!.id, { ...abstract!, levels }]]);
    const source: FlowDoc = { ...read, resources, numbering: { ...read.numbering!, abstractNums } };
    const { bytes, losses } = writeDocx(source);
    expect(losses).toEqual([]);
    const copy = readDocx(bytes).doc;
    const written = [...copy.numbering!.abstractNums.values()][0]!.levels.get(0)!;
    expect(written.picBullet).toMatchObject({ widthPt: 9, heightPt: 8 });
    expect(copy.resources.get(written.picBullet!.resource)).toEqual(image);
    expect(written.runProperties).toMatchObject({
      ligatures: 'standard',
      underlineColorHex: '00FF00',
    });
    const [, ruled, sum] = paragraphs(copy);
    expect(ruled!.runs[0]!.properties).toMatchObject({ underlineColorHex: 'FF0000' });
    expect(ruled!.runs[0]!.properties.underline).toBe(
      paragraphs(source)[1]!.runs[0]!.properties.underline,
    );
    expect(sum!.runs[0]!.math).toBeDefined();
    expect(sum!.runs[0]!.properties.fontSizePt).toBe(20);
    expect(part(bytes, 'document.xml')).toContain(
      '<m:f><m:fPr><m:ctrlPr><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/>' +
        '<w:sz w:val="40"/><w:szCs w:val="40"/></w:rPr></m:ctrlPr></m:fPr>',
    );
  });
});

describe('what a document says once for all of it is on its copy', () => {
  const again = (flow: FlowDoc): FlowDoc => readDocx(writeDocx(flow).bytes).doc;
  const body = '<w:p><w:r><w:t>words</w:t></w:r></w:p>';

  it('names the faces, the size and the language of its defaults, and what its font table says', () => {
    const { doc: flow } = readDocx(
      buildDocxFromBody(body, {
        stylesXml:
          '<w:docDefaults><w:rPrDefault><w:rPr>' +
          '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia" w:cs="Arial"/><w:sz w:val="18"/>' +
          '<w:lang w:val="de-DE"/></w:rPr></w:rPrDefault></w:docDefaults>',
        fontTableXml:
          '<w:font w:name="Goudy"><w:altName w:val="Goudy Old Style"/><w:charset w:val="00"/>' +
          '<w:family w:val="roman"/></w:font>',
      }),
    );
    const copy = again(flow);
    expect(copy.styles.defaultRunProperties).toMatchObject({
      fontFamily: { ascii: 'Georgia', hAnsi: 'Georgia', cs: 'Arial' },
      fontSizePt: 9,
      lang: 'de-DE',
    });
    expect(copy.fontTable).toEqual(flow.fontTable);
    expect(copy.fontTable!.get('goudy')).toEqual({
      altName: 'Goudy Old Style',
      family: 'roman',
      charset: '00',
    });
  });

  it('states a table’s indent of 0, and writes no table without a row', () => {
    const table = (rows: number, properties: object): object => ({
      kind: 'table',
      table: {
        grid: [100],
        properties,
        rows: Array.from({ length: rows }, () => ({
          properties: {},
          cells: [{ properties: {}, content: [] }],
        })),
      },
    });
    const { doc: flow } = readDocx(buildDocxFromBody(body));
    const xml = (...els: ReadonlyArray<object>): string =>
      new TextDecoder().decode(
        OpcPackage.open(writeDocx({ ...flow, body: els } as unknown as FlowDoc).bytes).getPart(
          'word/document.xml',
        ),
      );
    expect(xml(table(1, { indentPt: 0 }))).toContain('<w:tblInd w:w="0" w:type="dxa"/>');
    expect(xml(table(1, {}))).not.toContain('<w:tblInd');
    expect(xml(table(0, {}))).not.toContain('<w:tbl>');
  });

  it('states an indent of 0 a table’s style has or inherits, not the default’s where it names none (§17.4.65)', () => {
    const style = (id: string, name: string, rest: string): string =>
      `<w:style w:type="table" ${rest}w:styleId="${id}"><w:name w:val="${name}"/>`;
    const ind = '<w:tblPr><w:tblInd w:w="0" w:type="dxa"/></w:tblPr></w:style>';
    const stylesXml =
      `${style('TableNormal', 'Normal Table', 'w:default="1" ')}${ind}` +
      `${style('Own', 'Own', '')}<w:basedOn w:val="TableNormal"/>${ind}` +
      `${style('Plain', 'Plain', '')}<w:basedOn w:val="TableNormal"/></w:style>`;
    const written = (id?: string): string => {
      const table =
        `<w:tbl><w:tblPr>${id === undefined ? '' : `<w:tblStyle w:val="${id}"/>`}</w:tblPr>` +
        '<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/>';
      const { doc } = readDocx(buildDocxFromBody(table, { stylesXml }));
      return new TextDecoder().decode(
        OpcPackage.open(writeDocx(doc).bytes).getPart('word/document.xml'),
      );
    };
    expect(written('Own')).toContain('<w:tblInd w:w="0" w:type="dxa"/>');
    // …as LibreOffice reads it: tdf123757.docx's first table inherits its 0.
    expect(written('Plain')).toContain('<w:tblInd w:w="0" w:type="dxa"/>');
    expect(written('TableNormal')).toContain('<w:tblInd w:w="0" w:type="dxa"/>');
    expect(written()).not.toContain('<w:tblInd');
  });

  it('writes all seven attributes of a page’s margins, a gutter of none as 0 (§17.6.11)', () => {
    const margins = (attrs: string): string | undefined => {
      const { doc } = readDocx(
        buildDocxFromBody(
          `<w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar ${attrs}/></w:sectPr>`,
        ),
      );
      const xml = new TextDecoder().decode(
        OpcPackage.open(writeDocx(doc).bytes).getPart('word/document.xml'),
      );
      return /<w:pgMar ([^>]*)\/>/.exec(xml)?.[1];
    };
    const sides = 'w:top="1440" w:right="1080" w:bottom="1440" w:left="1080"';
    expect(margins(sides)).toBe(`${sides} w:header="720" w:footer="720" w:gutter="0"`);
    const all = `${sides} w:header="0" w:footer="708" w:gutter="280"`;
    expect(margins(all)).toBe(all);
  });

  it('sets Normal in the default paragraph style’s own face and size (§17.7.4.17)', () => {
    const { doc } = readDocx(
      buildDocxFromBody('<w:p><w:r><w:t>x</w:t></w:r></w:p>', {
        stylesXml:
          '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>' +
          '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="28"/></w:rPr></w:style>',
      }),
    );
    const styles = new TextDecoder().decode(
      OpcPackage.open(writeDocx(doc).bytes).getPart('word/styles.xml'),
    );
    const normal = /<w:style w:type="paragraph" w:default="1".*?<\/w:style>/.exec(styles)?.[0];
    expect(normal).toMatch(
      /<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"[^>]*\/><w:sz w:val="28"\/>/,
    );
    expect(styles).toMatch(/<w:docDefaults>.*w:ascii="Calibri".*<\/w:docDefaults>/);
  });

  it('names no face on Normal where a run’s text states none, not being based on it', () => {
    const { doc } = readDocx(
      buildDocxFromBody(
        '<w:p><w:r><w:t>in Normal</w:t></w:r></w:p>' +
          '<w:p><w:pPr><w:pStyle w:val="Alone"/></w:pPr><w:r><w:t>alone</w:t></w:r></w:p>',
        {
          stylesXml:
            '<w:docDefaults><w:rPrDefault><w:rPr/></w:rPrDefault></w:docDefaults>' +
            '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Georgia"/></w:rPr></w:style>' +
            '<w:style w:type="paragraph" w:styleId="Alone"><w:name w:val="Alone"/></w:style>',
        },
      ),
    );
    const styles = new TextDecoder().decode(
      OpcPackage.open(writeDocx(doc).bytes).getPart('word/styles.xml'),
    );
    expect(styles).not.toContain('Georgia');
  });

  it('keeps its title, its author and its dates (ECMA-376 Part 2 §11.1)', () => {
    const { doc: flow } = readDocx(buildDocxFromBody(body));
    const info = {
      title: 'Q3 <draft> & notes',
      author: 'A. Writer',
      subject: 'Plans',
      keywords: 'one, two',
      creationDate: new Date('2024-02-03T04:05:06Z'),
      modificationDate: new Date('2025-01-01T00:00:00Z'),
    };
    expect(again({ ...flow, info }).info).toEqual(info);
    expect(again({ ...flow, info: { creationDate: new Date(NaN) } }).info).toBeUndefined();
  });

  it('names the theme’s body font where that is all its text is set in (§17.7.5)', () => {
    const face = (name: string): string =>
      `<a:latin typeface="${name}"/><a:ea typeface=""/><a:cs typeface=""/>`;
    const themeXml =
      '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements>' +
      `<a:fontScheme name="t"><a:majorFont>${face('Arial')}</a:majorFont>` +
      `<a:minorFont>${face('Georgia')}</a:minorFont></a:fontScheme></a:themeElements></a:theme>`;
    const stylesXml =
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';
    const themed = readDocx(buildDocxFromBody(body, { stylesXml, themeXml })).doc;
    expect(themed.styles.wordTemplate!.run!.fontFamily!.ascii).toBe('Georgia');
    expect(again(themed).styles.wordTemplate!.run).toMatchObject({
      fontFamily: { ascii: 'Georgia', hAnsi: 'Georgia' },
    });
    const parts = (flow: FlowDoc): boolean =>
      OpcPackage.open(writeDocx(flow).bytes).getPart('word/theme/theme1.xml') !== undefined;
    expect(parts(themed)).toBe(true);
    // Word's own, where the package has no theme to say so.
    expect(parts(readDocx(buildDocxFromBody(body, { stylesXml })).doc)).toBe(false);
  });
});

describe('what a drawing states is on its copy', () => {
  const resources = new ResourceStore();
  const picture = resources.put(buildTinyPng(4, 4, [9, 90, 9, 255]));
  const flowOf = (...body: ReadonlyArray<unknown>): FlowDoc =>
    ({ body, sections: [], styles: EMPTY_STYLE_SHEET, resources }) as unknown as FlowDoc;
  const copyOf = (flow: FlowDoc): FlowDoc => {
    const { bytes, losses } = writeDocx(flow);
    expect(losses).toEqual([]);
    return readDocx(bytes).doc;
  };
  const float = {
    wrap: 'square',
    wrapSide: 'bothSides',
    zOrder: 251658240,
    posH: { relativeFrom: 'page', offsetPt: 72 },
    posV: { relativeFrom: 'page', offsetPt: 144 },
    wrapDist: { topPt: 0, bottomPt: 0, leftPt: 9, rightPt: 9 },
  };
  const rect = { kind: 'preset', preset: 'rect', adjust: new Map() };
  const shape = (own: object): object => ({
    kind: 'shape',
    shape: {
      width: 100,
      height: 50,
      geometry: rect,
      fill: { kind: 'none' },
      float,
      paragraphProperties: {},
      ...own,
    },
  });
  const shapes = (doc: FlowDoc) =>
    doc.body.flatMap((el) => (el.kind === 'shape' ? [el.shape] : []));

  it('fills a shape with its picture: cut, set in, seen through or repeated (§20.1.8.14)', () => {
    const fills = [
      { kind: 'picture', imageResource: picture, alpha: 0.7 },
      {
        kind: 'picture',
        imageResource: picture,
        imageCrop: { left: 0.1, top: 0, right: 0.2, bottom: 0 },
      },
      {
        kind: 'picture',
        imageResource: picture,
        imageFillRect: { left: 0.25, top: 0, right: 0, bottom: 0.5 },
        duotone: { shadowHex: '102030', highlightHex: 'FFEEDD' },
      },
      { kind: 'picture', imageResource: picture, tiled: true, tileScale: { sx: 0.5, sy: 0.5 } },
    ];
    const copy = shapes(copyOf(flowOf(...fills.map((fill) => shape({ fill })))));
    expect(copy.map((s) => s.fill)).toMatchObject(fills);
    expect(copy.map((s) => s.fill.tiled)).toEqual([undefined, undefined, undefined, true]);
    const lost = writeDocx(flowOf(shape({ fill: { kind: 'picture', imageResource: 'gone' } })));
    expect(lost.losses).toMatchObject([{ severity: 'dropped', feature: 'images' }]);
  });

  it('keeps a shape’s shadow, the ends of its line, where its sweep starts and its share of the page', () => {
    const own = {
      line: {
        width: 2,
        colorHex: 'FF0000',
        headEnd: { type: 'oval' },
        tailEnd: { type: 'triangle', width: 'lg', length: 'sm' },
      },
      shadow: {
        ...{ dxPt: 3, dyPt: -4, blurPt: 2, colorHex: '000000', alpha: 0.4 },
        turnsWithShape: true,
        warp: { scaleX: 1.02, scaleY: -0.5, skewXDeg: 30, skewYDeg: -15, align: 'br' },
      },
      fill: {
        kind: 'gradient',
        gradient: {
          kind: 'radial',
          sweep: 'rect',
          center: { x: 0.25, y: 0.75 },
          mix: 'office',
          stops: [
            { offset: 0, colorHex: 'FF0000' },
            { offset: 1, colorHex: 'FFFFFF', alpha: 0.5 },
          ],
        },
      },
      relativeSize: { widthPct: 0.4, widthFrom: 'margin', heightPct: 0.25, heightFrom: 'page' },
    };
    const flow = flowOf(shape(own));
    const [copy] = shapes(copyOf(flow));
    expect(copy!.line).toEqual(own.line);
    expect(copy!.relativeSize).toEqual(own.relativeSize);
    expect(copy!.fill).toEqual(own.fill);
    expect(copy!.shadow!.dxPt).toBeCloseTo(3, 3);
    expect(copy!.shadow!.dyPt).toBeCloseTo(-4, 3);
    expect(copy!.shadow).toMatchObject({ blurPt: 2, colorHex: '000000', alpha: 0.4 });
    expect(copy!.shadow!.warp).toEqual(own.shadow.warp);
    expect(copy!.shadow!.turnsWithShape).toBe(true);
    const xml = decode(OpcPackage.open(writeDocx(flow).bytes).getPart('word/document.xml')!);
    // [MS-ODRAWXML] — after the graphic, in a namespace an older Word skips.
    expect(xml).toMatch(/<\/a:graphic><wp14:sizeRelH .*<\/wp14:sizeRelV><\/wp:anchor>/);
    expect(xml).toMatch(/mc:Ignorable="[^"]*wp14/);
  });

  it('keeps a picture’s frame, shadow, wash and the space it states around itself', () => {
    const look = {
      outline: { colorHex: '112233', widthPt: 1.5 },
      shadow: { dxPt: 5, dyPt: 0, blurPt: 0, colorHex: '808080', alpha: 1 },
      wash: { gain: 0.3, black: 0.35 },
      effectExtent: { leftPt: 4, topPt: 5, rightPt: 6, bottomPt: 7 },
    };
    const image = { resource: picture, width: 40, height: 40, paragraphProperties: {}, ...look };
    const copy = copyOf(flowOf({ kind: 'image', image })).body.flatMap((el) =>
      el.kind === 'image' ? [el.image] : [],
    )[0]!;
    expect(copy.wash!.gain).toBeCloseTo(0.3, 6);
    expect(copy).toMatchObject({ ...look, wash: { black: 0.35 } });
    // §20.1.8.42 — contrast upwards, which VML states as a gain over 1.
    const up = copyOf(
      flowOf({ kind: 'image', image: { ...image, wash: { gain: 2, black: -0.1 } } }),
    );
    expect(up.body[0]).toMatchObject({ image: { wash: { gain: 2, black: -0.1 } } });
  });

  it('keeps a framed picture in a group, a chain of text boxes and WordArt that fills its box', () => {
    const line = { width: 2, colorHex: 'FFFFFF' };
    const fill = { kind: 'picture', imageResource: picture };
    const round = { kind: 'preset', preset: 'roundRect', adjust: new Map() };
    const member = (geometry: object) => ({
      shape: { width: 20, height: 20, geometry, fill, line, paragraphProperties: {} },
      xPt: 5,
      yPt: 5,
    });
    const said = (text: string) => [
      { kind: 'paragraph', paragraph: { properties: {}, runs: [{ text, properties: {} }] } },
    ];
    const copy = shapes(
      copyOf(
        flowOf(
          shape({ children: [member(round), member(rect)] }),
          shape({ text: { content: said('first'), chain: { id: '3', seq: 0 } } }),
          shape({ text: { content: [], chain: { id: '3', seq: 1 } } }),
          shape({ text: { content: said('ART'), warp: { preset: 'textPlain' } } }),
        ),
      ),
    );
    const [rounded, square] = copy[0]!.children!.map((c) => c.shape);
    expect(rounded).toMatchObject({ geometry: { preset: 'roundRect' }, fill, line });
    expect(square).toMatchObject({ geometry: { preset: 'rect' }, fill });
    expect(copy.slice(1).map((s) => s.text!.chain)).toEqual([
      { id: '3', seq: 0 },
      { id: '3', seq: 1 },
      undefined,
    ]);
    expect(copy[3]!.text!.warp).toEqual({ preset: 'textPlain' });
  });

  it('bends its text through the curve it names, and lets it run past the box', () => {
    const texts = [
      { content: [], warp: { preset: 'textChevron', adjust: 25000 } },
      { content: [], noWrap: true },
    ].map((text) => ({
      ...text,
      content: [{ kind: 'paragraph', paragraph: { properties: {}, runs: [] } }],
    }));
    const copy = shapes(copyOf(flowOf(...texts.map((text) => shape({ text })))));
    expect(copy.map((s) => [s.text!.warp, s.text!.noWrap])).toEqual([
      [{ preset: 'textChevron', adjust: 25000 }, undefined],
      [undefined, true],
    ]);
  });

  it('puts a shape that stood in a line back in it', () => {
    const inline =
      '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
      '<wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="S"/>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm>' +
      '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp>' +
      '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    const text = (s: string): string => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`;
    // One in the line, and one that is a paragraph by itself.
    const { doc: flow } = readDocx(
      buildDocxFromBody(
        `<w:p>${inline}</w:p><w:p>${text('before')}${inline}${text('after')}</w:p>`,
        { stylesXml: '<w:docDefaults><w:rPrDefault><w:rPr/></w:rPrDefault></w:docDefaults>' },
      ),
    );
    const { bytes } = writeDocx(flow);
    const xml = decode(OpcPackage.open(bytes).getMainDocument().data);
    const order = [...xml.matchAll(/<w:p>|before|<w:drawing>|after/gu)].map(([m]) => m);
    expect(order).toEqual(['<w:p>', '<w:drawing>', '<w:p>', 'before', '<w:drawing>', 'after']);
    const kinds = (doc: FlowDoc): Array<string> => doc.body.map((el) => el.kind);
    expect(kinds(readDocx(bytes).doc)).toEqual(kinds(flow));
  });

  it('keeps the chart of a note', () => {
    const chart: Chart = {
      type: 'bar',
      categories: ['a', 'b'],
      series: [{ values: [1, 2] }],
      hasLegend: false,
    } as unknown as Chart;
    const block = { chartRelId: 'c1', width: 200, height: 100, paragraphProperties: {} };
    const copy = copyOf({
      ...flowOf({
        kind: 'paragraph',
        paragraph: { properties: {}, runs: [{ text: '', properties: {}, footnoteRef: '1' }] },
      }),
      footnotes: new Map([['1', [{ kind: 'chart', chart: block }]]]),
      charts: new Map([['c1', chart]]),
    } as unknown as FlowDoc);
    const noted = [...copy.footnotes!.values()].flat();
    expect(noted).toMatchObject([{ kind: 'chart', chart: { width: 200 } }]);
    const key = noted.flatMap((el) => (el.kind === 'chart' ? [el.chart.chartRelId] : []))[0]!;
    expect(copy.charts!.get(key)?.series[0]!.values).toEqual([1, 2]);
  });

  it('stands a floating chart where it is anchored', () => {
    const chart: Chart = {
      type: 'bar',
      categories: ['a', 'b'],
      series: [{ values: [1, 2] }],
      hasLegend: false,
    } as unknown as Chart;
    const block = {
      chartRelId: 'c1',
      width: 200,
      height: 100,
      float: { ...float, wrap: 'none', wrapSide: undefined },
      paragraphProperties: {},
    };
    const copy = copyOf({
      ...flowOf({ kind: 'chart', chart: block }),
      charts: new Map([['c1', chart]]),
    });
    expect(copy.body.find((el) => el.kind === 'chart')).toMatchObject({
      chart: { width: 200, float: { wrap: 'none', posH: float.posH, posV: float.posV } },
    });
  });

  it('rules a cell from corner to corner, and reports what a Word table has nothing for', () => {
    const run = { kind: 'paragraph', paragraph: { properties: {}, runs: [] } };
    const down = { style: 'single', width: 1, colorHex: 'FF0000' };
    const grid = (properties: object): object => ({
      kind: 'table',
      table: {
        properties: {},
        grid: [100],
        rows: [{ properties: {}, cells: [{ properties, content: [run] }] }],
      },
    });
    const copy = copyOf(flowOf(grid({ borders: { diagonalDown: down, diagonalUp: down } })));
    const cell = copy.body.flatMap((el) => (el.kind === 'table' ? [el.table] : []))[0]!.rows[0]!
      .cells[0]!;
    expect(cell.properties.borders).toMatchObject({ diagonalDown: down, diagonalUp: down });
    const { losses } = writeDocx(
      flowOf(grid({ dataBar: { fraction: 0.5, colorHex: '638EC6' }, stacked: true })),
    );
    expect(losses.map((l) => `${l.severity} ${l.detail}`)).toEqual([
      'degraded a data bar is not drawn in a Word table',
      'degraded a cell’s letters stacked one under another run along its line in a Word table',
    ]);
  });
});
