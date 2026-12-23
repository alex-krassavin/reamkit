import { describe, expect, it } from 'vitest';

import { FONTS, PAGE, PNG, modeXml, picture, t } from './fixtures/wrapped-text';
import { buildDocxFromBody } from './fixtures/build-docx';
import type { BuildDocxOptions } from './fixtures/build-docx';
import type { Profile } from './fixtures/wrapped-text';
import type { FlowDoc } from '@/core/ir/flow';
import type { LaidOutPage, PageItem } from '@/layout/page-doc';
import { convertDocxToPdfSync } from '@/core/converter';
import { flowRenderOptions } from '@/core/converter/project';
import { Ream } from '@/core/converter/ream';
import { FontRegistry } from '@/core/font';
import { pageItemBounds, paintPlan } from '@/layout/page-doc';
import { drawingsInLines, lineDrawingOf } from '@/layout/line-drawings';
import { tokenPlaces } from '@/layout/line-paint';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { writeSvg } from '@/svg/svg-writer';
import { writeDocx } from '@/word/docx-writer';

// §20.4.2.8 `wp:inline` — a shape, a group and a chart stand in their line as a
// picture does, as one character of it: Word for Mac in modes 14 and 15, and
// LibreOffice (probes ila and ilb in .git/wip-wsym/il, 58 layouts, each with a
// picture, a shape and a group). The text area runs from x 72 to 540, from y 72.

const emu = (n: number): string => String(Math.round(n * 12700));
type Kind = 'picture' | 'shape' | 'group' | 'vml' | 'chart';
interface Look {
  readonly rot?: number;
  /** What a shape holds. */
  readonly text?: string;
  readonly alt?: string;
  readonly rgb?: string;
  /** `wp:effectExtent`, left, top, right, bottom. */
  readonly reach?: readonly [number, number, number, number];
  /** What its run states. */
  readonly rPr?: string;
  /** Whether a picture throws a shadow. */
  readonly shadow?: boolean;
  /** What stands over it in a group. */
  readonly over?: string;
}

const wsp = (w: number, h: number, { rot = 0, text = '', rgb = 'FF0000' }: Look = {}): string =>
  `<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm rot="${String(rot * 60000)}"><a:off x="0" y="0"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill></wps:spPr>` +
  (text ? `<wps:txbx><w:txbxContent>${text}</w:txbxContent></wps:txbx>` : '') +
  '<wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/></wps:wsp>';
const SHADOW =
  '<a:effectLst><a:outerShdw dist="50800" dir="2700000"><a:srgbClr val="808080"/></a:outerShdw></a:effectLst>';
const pic = (w: number, h: number, { rot = 0, shadow = false }: Look): string =>
  '<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
  '<pic:blipFill><a:blip r:embed="rIdP"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  `<pic:spPr><a:xfrm rot="${String(rot * 60000)}"><a:off x="0" y="0"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="rect"/>${shadow ? SHADOW : ''}</pic:spPr></pic:pic>`;
const graphic = (kind: string, inner: string): string => {
  const base =
    kind === 'picture' || kind === 'chart'
      ? `http://schemas.openxmlformats.org/drawingml/2006/${kind}`
      : `http://schemas.microsoft.com/office/word/2010/wordprocessing${kind}`;
  return `<a:graphic><a:graphicData uri="${base}">${inner}</a:graphicData></a:graphic>`;
};
/** A run with a drawing in its line, `w` by `h` pt. */
const draw = (kind: Kind, w: number, h: number, look: Look = {}): string => {
  const rPr = look.rPr ? `<w:rPr>${look.rPr}</w:rPr>` : '';
  if (kind === 'vml') {
    return `<w:r>${rPr}<w:pict><v:rect style="width:${String(w)}pt;height:${String(h)}pt" fillcolor="red" stroked="f"/></w:pict></w:r>`;
  }
  const inner =
    kind === 'picture'
      ? graphic('picture', pic(w, h, look))
      : kind === 'shape'
        ? graphic('Shape', wsp(w, h, look))
        : kind === 'chart'
          ? graphic('chart', '<c:chart r:id="rIdC"/>')
          : graphic(
              'Group',
              `<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/><a:chOff x="0" y="0"/><a:chExt cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm></wpg:grpSpPr>${wsp(w, h, look)}${look.over ?? ''}</wpg:wgp>`,
            );
  const [l, top, r, b] = look.reach ?? [];
  const reach =
    top === undefined
      ? ''
      : `<wp:effectExtent l="${emu(l!)}" t="${emu(top)}" r="${emu(r!)}" b="${emu(b!)}"/>`;
  return (
    `<w:r>${rPr}<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${emu(w)}" cy="${emu(h)}"/>${reach}` +
    `<wp:docPr id="1" name="D1"${look.alt ? ` descr="${look.alt}"` : ''}/>${inner}</wp:inline></w:drawing></w:r>`
  );
};
const TAB = '<w:r><w:tab/></w:r>';
const p = (inner: string, pr = ''): string =>
  `<w:p><w:pPr>${pr}<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>${inner}</w:p>`;
const jc = (side: string): string => `<w:jc w:val="${side}"/>`;
const sect = (inner = ''): string => `<w:sectPr>${inner}${PAGE}</w:sectPr>`;

/** A chart of nothing at all. */
const CHART =
  '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea/></c:chart></c:chartSpace>';

interface Asked extends BuildDocxOptions {
  readonly mode?: 14 | 15;
  readonly profile?: Profile;
  readonly section?: string;
  readonly grid?: string;
}
const flowOf = (
  body: string,
  { mode = 15, section = '', grid = '', ...rest }: Asked = {},
): FlowDoc =>
  Ream.parse(
    buildDocxFromBody(`${body}<w:sectPr>${section}${PAGE}${grid}</w:sectPr>`, {
      images: { rIdP: PNG },
      charts: { rIdC: CHART },
      settingsXml: modeXml(mode),
      ...rest,
    }),
  ).flow;
const pagesOf = (flow: FlowDoc, layoutProfile: Profile = 'word'): ReadonlyArray<LaidOutPage> =>
  layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes(FONTS),
    layoutProfile,
  }).pages;
const svgOf = (flow: FlowDoc): string => {
  const laid = layoutStyledDocument(flow.body, {
    ...flowRenderOptions(flow),
    registry: FontRegistry.fromBytes(FONTS),
    layoutProfile: 'word',
  });
  return new TextDecoder().decode(writeSvg(laid).bytes);
};
const round = (n: number): string => String(Math.round(n) + 0);
const boxOf = (item: PageItem): string => {
  const reached = pageItemBounds(item);
  // A shape's bounds leave a point round it for its outline.
  const pad = item.type === 'shape' ? 1 : 0;
  const b = {
    x0: reached.x0 + pad,
    y0: reached.y0 + pad,
    x1: reached.x1 - pad,
    y1: reached.y1 - pad,
  };
  return `[] ${round(b.x0)} ${round(b.y0)} ${round(b.x1 - b.x0)}x${round(b.y1 - b.y0)}`;
};
/** What a page shows: `[] x y wxh` for a drawing, `word x baseline` for each piece of text. */
const shown = (page: LaidOutPage): Array<string> =>
  page.commands.flatMap((item): Array<string> => {
    if (item.type === 'shape' || item.type === 'image') return [boxOf(item)];
    if (item.type !== 'line') return [];
    const places = tokenPlaces(item.line);
    return item.line.tokens.flatMap((k, i): Array<string> => {
      const x = item.originX + places[i]!;
      if (k.kind === 'image' && k.imageResourceName !== '') {
        const { dxPt, dyPt, widthPt, heightPt } = { dxPt: 0, dyPt: 0, ...k, ...k.drawBox };
        const y = item.baselineY - dyPt - heightPt;
        return [`[] ${round(x + dxPt)} ${round(y)} ${round(widthPt)}x${round(heightPt)}`];
      }
      if (k.kind !== 'text' || k.text.trim() === '') return [];
      return [`${k.text} ${round(x)} ${round(item.baselineY)}`];
    });
  });
const stands = (body: string, asked: Asked = {}): Array<Array<string>> =>
  pagesOf(flowOf(body, asked), asked.profile).map(shown);
/** …on its first page, and the same for each kind of drawing: the picture's, once they agree. */
const alike = (body: (kind: Kind) => string, asked: Asked = {}): Array<string> => {
  const kinds: Array<Kind> = ['picture', 'shape', 'group', 'vml'];
  const [first, ...rest] = kinds.map((kind) => stands(body(kind), asked).map((s) => s.sort()));
  for (const other of rest) expect(other).toEqual(first);
  return first![0]!;
};

describe('a drawing in a line of text', () => {
  it('stands between the words, its foot on their baseline', () => {
    const at = alike((kind) => p(t('a ') + draw(kind, 60, 30) + t(' b')));
    expect(at).toEqual(['[] 81 72 60x30', 'a 72 102', 'b 144 102']);
  });

  it('stands by another at a tab stop, as tdf123435.docx has two', () => {
    const tabs = '<w:tabs><w:tab w:val="left" w:pos="5754"/></w:tabs>';
    const two = (kind: Kind): string => draw(kind, 213, 20) + TAB + draw(kind, 170, 20);
    expect(alike((kind) => p(two(kind), tabs))).toEqual(['[] 360 72 170x20', '[] 72 72 213x20']);
  });

  it('keeps the room its effects ask for', () => {
    const look = { reach: [10, 12, 14, 16] as const };
    const drawn: ReadonlyArray<Kind> = ['picture', 'shape', 'group'];
    for (const kind of drawn) {
      // Among words, and alone in its paragraph, where the line sends it.
      const own = (rest: string): string => rest + draw(kind, 60, 30, look) + rest;
      const [page] = stands(p(own(t('a'))) + p(own(''), jc('right')) + p(t('z')));
      expect(page!.sort()).toEqual([
        '[] 466 145 60x30',
        '[] 89 84 60x30',
        'a 163 130',
        'a 72 130',
        'z 72 203',
      ]);
    }
    // A chart's line is as tall.
    const chart = draw('picture', 60, 30, look).replace(
      /<a:graphicData.*<\/a:graphicData>/u,
      '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId8"/></a:graphicData>',
    );
    const space =
      '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>';
    for (const [body, asked] of [
      [p(chart), { charts: { rId8: space } }],
      [p(draw('shape', 60, 30, look)), {}],
    ] as const) {
      expect(stands(body + p(t('z')), asked)[0]!.at(-1)).toBe('z 72 141');
    }
    // …and has it again in the file it is written to.
    for (const [body, count] of [
      [p(t('a') + draw('shape', 60, 30, look)), 1],
      [p(draw('group', 60, 30, look)) + p(draw('shape', 60, 30, look), jc('right')), 2],
    ] as const) {
      const flow = flowOf(body);
      const back = Ream.parse(writeDocx(flow).bytes).flow;
      const reaches = back.body.flatMap((el) =>
        el.kind === 'shape' ? [Object.values(el.shape.effectExtent ?? {})] : [],
      );
      expect(reaches).toEqual(Array.from({ length: count }, () => [10, 12, 14, 16]));
      expect(pagesOf(back).map(shown)).toEqual(pagesOf(flow).map(shown));
    }
    // An anchored one's is its anchor's alone.
    const reach = /<wp:effectExtent.*?\/>/u.exec(draw('shape', 60, 30, look))![0];
    const anchored = picture({ w: 60, h: 30, wrap: 'None' })
      .replace(/<a:graphic>.*<\/a:graphic>/u, graphic('Shape', wsp(60, 30)))
      .replace(/(<wp:extent [^>]*>)(<wp:effectExtent[^>]*>)?/u, `$1${reach}`);
    const [box] = flowOf(p(anchored + t('a'))).body;
    if (box?.kind !== 'shape') throw new Error('no box');
    expect([box.shape.effectExtent, box.shape.float?.effectExtent]).toEqual([
      undefined,
      { leftPt: 10, topPt: 12, rightPt: 14, bottomPt: 16 },
    ]);
  });

  /** The drawings of the first page, and its last line, a "z". */
  const seats = (body: string, asked: Asked = {}): string =>
    stands(body, asked)[0]!
      .filter((s) => /^[[z]/u.test(s))
      .join(' ');
  const LINE = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>';
  /** A paragraph of drawings alone, its mark as large as it says in half points, and a line of text. */
  const lone = (drawn: string, markSize?: number): string =>
    `<w:p><w:pPr>${LINE}${markSize ? `<w:rPr>${sized(markSize)}</w:rPr>` : ''}</w:pPr>${drawn}</w:p>${p(t('z'))}`;
  const sized = (halfPts: number): string => `<w:sz w:val="${String(halfPts)}"/>`;
  const THREE: ReadonlyArray<Kind> = ['picture', 'shape', 'group'];

  it('has a line no lower than one of text, at whose foot it stands in Word', () => {
    // Probe ilb, cases 31 to 63. A line of the default font, 12pt, is 14.6pt tall
    // here, and one of 40pt 48.8.
    const [low, high] = ['[] 72 82 60x5 z 72 98', '[] 72 116 60x5 z 72 132'];
    for (const kind of THREE) {
      const plain = lone(draw(kind, 60, 5));
      const underBigMark = lone(draw(kind, 60, 5), 80);
      const inBigRun = lone(draw(kind, 60, 5, { rPr: sized(80) }));
      const lines = [plain, underBigMark, inBigRun];
      // The paragraph mark's font asks for it up to mode 14, the run's own from 15 on…
      expect(lines.map((b) => seats(b, { mode: 14 }))).toEqual([low, high, low]);
      expect(lines.map((b) => seats(b))).toEqual([low, low, high]);
      // …beside a tab the tab's, and beside words the run's still.
      const two = lone(draw(kind, 60, 5) + TAB + draw(kind, 60, 8), 80);
      for (const mode of [14, 15] as const) {
        expect(seats(two, { mode })).toBe('[] 72 82 60x5 [] 144 79 60x8 z 72 98');
      }
      const beside = p(t('a') + draw(kind, 60, 5, { rPr: sized(80) })) + p(t('z'));
      expect(seats(beside, { mode: 14 })).toBe('[] 79 78 60x5 z 72 98');
      expect(seats(beside)).toBe('[] 79 112 60x5 z 72 132');
      // LibreOffice asks the paragraph's style, and stands it at the line's head.
      for (const body of lines) {
        expect(seats(body, { profile: 'libreoffice' })).toBe('[] 72 72 60x5 z 72 98');
      }
    }
  });

  it('has no line but its own height where the paragraph wraps after it, up to mode 14', () => {
    // 128197_compat14.docx, and its twin of mode 15: a rule as wide as the column.
    // LibreOffice sets both so; Word's line is inferred from what its fix for them says.
    const seated = (kind: Kind, asked: Asked, size = 20): string => {
      const words = (s: string): string =>
        `<w:r><w:rPr>${sized(size)}</w:rPr><w:t>${s}</w:t></w:r>`;
      return stands(p(words('a') + draw(kind, 468, 5) + words('z')), asked)[0]!
        .sort()
        .join(' ');
    };
    for (const kind of THREE) {
      expect(seated(kind, { mode: 14 })).toBe('[] 72 84 468x5 a 72 81 z 72 99');
      expect(seated(kind, { mode: 14, profile: 'libreoffice' })).toBe(
        '[] 72 85 468x5 a 72 82 z 72 101',
      );
      expect(seated(kind, { mode: 15 })).toBe('[] 72 94 468x5 a 72 81 z 72 108');
      // LibreOffice stands it on the line of the words before it, at its head.
      const lo15 = { mode: 15, profile: 'libreoffice' } as const;
      expect(seated(kind, lo15)).toBe('[] 72 85 468x5 a 72 82 z 72 109');
      expect(seated(kind, lo15, 80)).toBe('[] 72 125 468x5 a 72 114 z 72 219');
      // A break after it ends its line as the paragraph does.
      const broken = p(t('a') + draw(kind, 468, 5) + '<w:r><w:br/></w:r>' + t('z'));
      const cut = stands(broken, { mode: 14, profile: 'libreoffice' })[0]!;
      expect(cut.join(' ')).toBe('a 72 84 [] 72 87 468x5 z 72 113');
    }
  });

  it('has the line of the break it ends at in Word, up to mode 14', () => {
    // Inferred: the mark's line counts where the paragraph ends (ilb), the break's here.
    const at = (size: number): string => {
      const br = `<w:r><w:rPr>${sized(size)}</w:rPr><w:br/></w:r>`;
      return stands(p(t('a ') + draw('shape', 468, 5) + br + t('z')), { mode: 14 })[0]!.at(-1)!;
    };
    expect([at(20), at(80)]).toEqual(['z 72 110', 'z 72 147']);
  });

  it('keeps the room of effects in LibreOffice for a shadow, and for no other picture nor a chart', () => {
    // Probe ilc, cases 49 to 63; imgshadow.docx sets six pictures so.
    const reach = [10, 12, 14, 16] as const;
    const at = (drawn: string, profile: Profile): string => {
      const [page] = stands(p(t('a') + drawn + t('b')), { profile });
      return page!.find((s) => s.startsWith('b'))!;
    };
    const chart = draw('chart', 60, 30, { reach });
    const picture = draw('picture', 60, 30, { reach });
    const shadowed = draw('picture', 60, 30, { reach, shadow: true });
    const roomy = 'b 162 130';
    const inWord = [picture, shadowed, chart].map((d) => at(d, 'word'));
    expect(new Set(inWord)).toEqual(new Set(['b 163 130']));
    expect([picture, shadowed, chart].map((d) => at(d, 'libreoffice'))).toEqual([
      'b 138 102',
      roomy,
      'b 138 102',
    ]);
  });

  it('stands at the head of its rows on a document grid (§17.6.5)', () => {
    // Probe ilc in LibreOffice; Word is not asked yet. A line of text is centred on its row.
    const grid = '<w:docGrid w:type="lines" w:linePitch="360"/>';
    for (const kind of THREE) {
      expect(seats(lone(draw(kind, 60, 30)), { grid })).toBe('[] 72 72 60x30 z 72 121');
      expect(seats(p(t('a') + draw(kind, 60, 30)) + p(t('z')), { grid })).toBe(
        '[] 79 72 60x30 z 72 121',
      );
    }
  });

  it('is painted over the fill of the text box it stands in', () => {
    // n705956-1.docx: a picture alone in a box of a canvas.
    const box = draw('shape', 200, 100, { text: p(draw('picture', 60, 30)) });
    const { images, pictures } = paintPlan(pagesOf(flowOf(p(box)))[0]!.commands);
    expect(images).toEqual([]);
    expect(pictures.map((items) => items.map((item) => item.type))).toEqual([['shape', 'image']]);
  });

  it('stands over or under the baseline as its run is raised (§17.3.2.24)', () => {
    // Probes ila 49 to 54 and ilb 67 to 78. LibreOffice does not read it of a drawing.
    const at = (raise: number): string => `<w:position w:val="${String(raise * 2)}"/>`;
    for (const kind of THREE) {
      const among = (raise: number): string =>
        p(t('a') + draw(kind, 60, 30, { rPr: at(raise) })) + p(t('z'));
      const alone = (raise: number): string => lone(draw(kind, 60, 30, { rPr: at(raise) }));
      const words = (raise: number, profile: Profile = 'word'): Array<string> =>
        stands(among(raise), { profile })[0]!.sort();
      expect(words(12)).toEqual(['[] 79 72 60x30', 'a 72 114', 'z 72 129']);
      expect(words(-12)).toEqual(['[] 79 72 60x30', 'a 72 90', 'z 72 113']);
      expect(words(12, 'libreoffice')).toEqual(words(0, 'libreoffice'));
      expect(seats(alone(12))).toBe('[] 72 72 60x30 z 72 125');
      expect(seats(alone(-12))).toBe(seats(alone(0)));
      // By no more than its own height.
      expect(words(-70)).toEqual(words(-30));
    }
  });

  it('is alone in its paragraph as it is in a line: no smaller, and as it is turned', () => {
    for (const kind of THREE) {
      expect(seats(lone(draw(kind, 500, 30)))).toBe('[] 72 72 500x30 z 72 113');
      const [first, second] = stands(p(t('a')) + lone(draw(kind, 60, 700)));
      expect([first, second]).toEqual([['a 72 83'], ['[] 72 72 60x700']]);
    }
    // Turned by a quarter, its line takes it lying: the two there are in LibreOffice too.
    for (const kind of ['picture', 'shape'] as const) {
      for (const profile of ['word', 'libreoffice'] as const) {
        const body = lone(draw(kind, 60, 30, { rot: 90, reach: [0, 15, 0, 15] }));
        expect(seats(body, { profile })).toMatch(/ z 72 17[34]$/u);
      }
    }
  });

  it('goes to the next line where it has no room left', () => {
    const at = alike((kind) => p(t('a ') + draw(kind, 300, 30) + draw(kind, 200, 20) + t('b')));
    expect(at).toEqual(['[] 72 105 200x20', '[] 81 72 300x30', 'a 72 102', 'b 272 125']);
  });

  it('goes where the paragraph sends its line', () => {
    const line = (kind: Kind, side: string): string =>
      p(t('a ') + draw(kind, 60, 30) + t(' b'), jc(side));
    expect(alike((kind) => line(kind, 'center'))[0]).toBe('[] 276 72 60x30');
    expect(alike((kind) => line(kind, 'right'))[0]).toBe('[] 470 72 60x30');
  });

  it('is moved by the blanks of a justified line', () => {
    const words = Array.from({ length: 80 }, () => 'nnnnn').join(' ');
    const at = alike((kind) =>
      p(t('nnnnn nnnnn ') + draw(kind, 61, 30) + t(` ${words}`), jc('both')),
    );
    const loose = alike((kind) => p(t('nnnnn nnnnn ') + draw(kind, 61, 30) + t(` ${words}`)));
    const x = (all: ReadonlyArray<string>): number =>
      Number(all.find((s) => s[0] === '[')!.split(' ')[1]);
    expect(x(at)).toBeGreaterThan(x(loose));
  });

  it('keeps its size where that is wider than the column', () => {
    const at = alike((kind) => p(t('a ') + draw(kind, 500, 30) + t(' b')));
    expect(at).toContain('[] 72 87 500x30');
  });

  it('stands at the right of the words before it in a line from right to left', () => {
    const he = (s: string): string =>
      `<w:r><w:rPr><w:rtl/></w:rPr><w:t xml:space="preserve">${s}</w:t></w:r>`;
    const at = alike((kind) => p(he('אב ') + draw(kind, 60, 30) + he(' גד'), '<w:bidi/>'));
    const x = (key: string): number => Number(at.find((s) => s.startsWith(key))!.split(' ')[1]);
    expect(x('אב')).toBeGreaterThan(x('[]') + 60);
    expect(x('גד')).toBeLessThan(x('[]'));
  });

  it('stands there in a header, a note, a text box and a cell too', () => {
    const line = (kind: Kind): string => p(t('q ') + draw(kind, 60, 30) + t(' r'));
    expect(
      alike(() => p(t('a')), {
        headerXml: line('shape'),
        section: '<w:headerReference w:type="default" r:id="rId10"/>',
      }),
    ).toEqual(['[] 82 36 60x30', 'a 72 83', 'q 72 66', 'r 145 66']);
    const note = `<w:footnote w:id="1">${line('group')}</w:footnote>`;
    const noted = stands(p(t('a') + '<w:r><w:footnoteReference w:id="1"/></w:r>'), {
      footnotesXml: note,
    })[0]!;
    expect(noted.filter((s) => s.startsWith('['))).toEqual(['[] 82 687 60x30']);
    const boxed = stands(p(t('a ') + draw('shape', 200, 100, { text: line('group') })))[0]!;
    expect(boxed.sort()).toEqual([
      '[] 81 72 200x100',
      '[] 91 72 60x30',
      'a 72 172',
      'q 81 102',
      'r 154 102',
    ]);
    const cell = (kind: Kind, dir = ''): string =>
      `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${dir ? '<w:trPr><w:trHeight w:val="3000" w:hRule="exact"/></w:trPr>' : ''}<w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/>${dir}</w:tcPr>${line(kind)}</w:tc></w:tr></w:tbl>`;
    expect(alike((kind) => cell(kind) + p(''))).toContain('[] 82 72 60x30');
    const down = stands(cell('shape', '<w:textDirection w:val="btLr"/>') + p(''))[0]!;
    expect(down.find((s) => s[0] === '[')).toBe('[] 73 152 30x60');
  });

  it('turns with a section whose lines run down the sheet', () => {
    const section = '<w:textDirection w:val="tbRl"/>';
    const body = p(t('a ') + draw('shape', 60, 30) + t(' b'));
    // The line runs down the right edge, the drawing's foot to the left.
    expect(stands(body, { section })[0]!.find((s) => s[0] === '[')).toBe('[] 510 81 30x60');
  });

  it('opens the page with its paragraph', () => {
    const body = (kind: Kind): string =>
      p(t('before')) + p(t('a ') + draw(kind, 60, 30), '<w:pageBreakBefore/>');
    expect(stands(body('shape')).map((s) => s.sort())).toEqual(
      stands(body('picture')).map((s) => s.sort()),
    );
    expect(stands(body('shape'))[1]!.sort()).toEqual(['[] 81 72 60x30', 'a 72 102']);
  });

  it('leaves each section its own blocks', () => {
    const line = (kind: Kind): string => p(t('a ') + draw(kind, 60, 30) + draw(kind, 30, 30));
    const body = (kind: Kind): string =>
      line(kind) + `<w:p><w:pPr>${sect()}</w:pPr>${t('end')}</w:p>` + line(kind) + p(t('last'));
    const drawn = stands(body('group'));
    expect(drawn.map((s) => s.sort())).toEqual(stands(body('picture')).map((s) => s.sort()));
    expect(drawn.map((s) => s.length)).toEqual([4, 4]);
  });

  it('takes the room it stands in where it is turned', () => {
    // Word lays the box on its side from 45 degrees up to 135 (ila, ilb).
    const at = (rot: number, profile: Profile = 'word'): Array<string> =>
      stands(p(t('a ') + draw('shape', 60, 30, { rot }) + t(' b')), { profile })[0]!.sort();
    expect(at(90)).toEqual(['[] 81 72 30x60', 'a 72 132', 'b 114 132']);
    expect(at(44).slice(1)).toEqual(['a 72 102', 'b 144 102']);
    expect(at(45).slice(1)).toEqual(['a 72 132', 'b 114 132']);
    expect(at(135).slice(1)).toEqual(['a 72 102', 'b 144 102']);
    // LibreOffice keeps the words clear of what the turn takes above and below.
    expect(at(44, 'libreoffice').slice(1)).toEqual(['a 72 135', 'b 143 135']);
    expect(at(90, 'libreoffice')).toEqual(['[] 81 72 30x60', 'a 72 132', 'b 113 132']);
  });

  it('is written back to its line, between the words of one run', () => {
    const run = (inner: string): string =>
      `<w:r><w:t xml:space="preserve">a </w:t>${/<w:drawing>.*<\/w:drawing>/u.exec(inner)![0]}<w:t xml:space="preserve"> b</w:t></w:r>`;
    const flow = flowOf(p(run(draw('shape', 60, 30))));
    const expected = ['[] 81 72 60x30', 'a 72 102', 'b 144 102'];
    expect(shown(pagesOf(flow)[0]!).sort()).toEqual(expected);
    const back = Ream.parse(writeDocx(flow).bytes).flow;
    expect(shown(pagesOf(back)[0]!).sort()).toEqual(expected);
  });

  it('is written back alone in its paragraph with what its run states', () => {
    for (const kind of THREE) {
      const run = draw(kind, 60, 5, { rPr: `${sized(80)}<w:position w:val="24"/>` });
      const flow = flowOf(p(run) + p(t('z')));
      const { bytes } = writeDocx(flow);
      const back = Ream.parse(bytes).flow;
      const plain = shown(pagesOf(flowOf(p(draw(kind, 60, 5)) + p(t('z'))))[0]!);
      expect(shown(pagesOf(flow)[0]!)).not.toEqual(plain);
      expect(shown(pagesOf(back)[0]!)).toEqual(shown(pagesOf(flow)[0]!));
    }
  });

  it('stands where the page draws a picture', () => {
    const words = Array.from({ length: 80 }, () => 'nnnnn').join(' ');
    const lines = [
      (kind: Kind) => p(t('nnnnn nnnnn ') + draw(kind, 61, 30) + t(` ${words}`), jc('both')),
      (kind: Kind) =>
        p(
          `<w:r><w:rPr><w:rtl/></w:rPr><w:t xml:space="preserve">אב </w:t></w:r>` +
            draw(kind, 60, 30) +
            t('c'),
          '<w:bidi/>',
        ),
    ];
    for (const line of lines) {
      const svg = svgOf(flowOf(line('picture')));
      const x = Number(/<image[^>]* x="([\d.]+)"/u.exec(svg)![1]);
      const box = pagesOf(flowOf(line('shape')))[0]!.commands.find((c) => c.type === 'shape')!;
      expect(pageItemBounds(box).x0 + 1).toBeCloseTo(x, 1);
    }
  });

  it('is told from a drawing anchored in its paragraph', () => {
    const anchored = picture({ x: 200, y: 100, w: 20, h: 20, wrap: 'None' });
    const line = t('a ') + draw('shape', 60, 30) + anchored + draw('group', 40, 20);
    expect(stands(p(line))[0]!.sort()).toEqual(
      ['[] 142 82 40x20', '[] 272 172 20x20', '[] 82 72 60x30', 'a 72 102'].map((s) =>
        s.replace('[] 82 72', '[] 81 72').replace('[] 142', '[] 141'),
      ),
    );
  });

  it('is left a block where the document has fewer than there are places', () => {
    const body = flowOf(p(t('a ') + draw('shape', 60, 30) + t(' b'))).body;
    const [box, line] = body;
    if (box?.kind !== 'shape' || line?.kind !== 'paragraph') throw new Error('no box and its line');
    expect(drawingsInLines([line], false)).toEqual([line]);
    expect(drawingsInLines([line, box], false)).toEqual([line, box]);
    // A run that holds more than its place keeps the rest, after the drawing.
    const runs = [{ text: 'c', properties: {}, liftedDrawing: true as const }];
    const [full] = drawingsInLines(
      [box, { kind: 'paragraph', paragraph: { ...line.paragraph, runs } }],
      false,
    );
    if (full?.kind !== 'paragraph') throw new Error('no line');
    expect(full.paragraph.runs.map((run) => [run.text, lineDrawingOf(run)])).toEqual([
      ['', box],
      ['c', undefined],
    ]);
  });

  it('goes with the text box that holds its line', () => {
    const inner = p(t('q ') + draw('shape', 20, 10, { rgb: '00FF00' }));
    const boxes = (body: string, asked: Asked = {}): ReadonlyArray<PageItem> => {
      const [page] = pagesOf(flowOf(body, asked), asked.profile);
      const of = (rgb: string): PageItem =>
        page!.commands.find((c) => c.type === 'shape' && c.shape.fillColorHex === rgb)!;
      return [of('FF0000'), of('00FF00')];
    };
    const centre = (item: PageItem): [number, number] => {
      const b = pageItemBounds(item);
      return [(b.x0 + b.x1) / 2, (b.y0 + b.y1) / 2];
    };
    // Turned with it, about its middle.
    const [flat, small] = boxes(p(draw('shape', 200, 100, { text: inner })));
    const [turned, there] = boxes(p(draw('shape', 200, 100, { text: inner, rot: 30 })));
    const [cx, cy] = centre(flat!);
    const [dx, dy] = [centre(small!)[0] - cx, centre(small!)[1] - cy];
    const [tx, ty] = centre(turned!);
    const [cos, sin] = [Math.cos(Math.PI / 6), Math.sin(Math.PI / 6)];
    expect(centre(there!)[0]).toBeCloseTo(tx + dx * cos - dy * sin, 1);
    expect(centre(there!)[1]).toBeCloseTo(ty + dx * sin + dy * cos, 1);
    // Behind the page's text, or over it.
    const float = (behind: 0 | 1): string =>
      picture({ w: 200, h: 100, wrap: 'None', behind: behind === 1 }).replace(
        /<a:graphic>.*<\/a:graphic>/u,
        graphic('Shape', wsp(200, 100, { text: inner })),
      );
    for (const behind of [0, 1] as const) {
      const [box, own] = boxes(p(float(behind) + t('a')));
      expect([own!.behind, own!.over, own!.z]).toEqual([box!.behind, box!.over, box!.z]);
      expect([box!.behind, box!.over]).toEqual(behind ? [true, undefined] : [undefined, true]);
    }
    // Cut where its line is, at the foot of a box with no room for all of it.
    const own = '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr>';
    const tall = (p(t('x')).repeat(3) + inner).replaceAll('<w:r><w:t', `<w:r>${own}<w:t`);
    const [, cut] = boxes(p(draw('shape', 200, 40, { text: tall })));
    if (cut?.type !== 'shape') throw new Error('no drawing');
    expect(cut.clip).toMatchObject({ y: 72, height: 40 });
    expect(boxes(p(draw('shape', 200, 60, { text: tall })))[1]).not.toHaveProperty('clip');
    // One picture with the group, where a member of it covers its words.
    const [group, member] = boxes(
      p(draw('group', 200, 100, { text: inner, over: wsp(30, 30, { rgb: '0000FF' }) })),
    );
    expect(group!.pictureId).toBeDefined();
    expect(member!.pictureId).toBe(group!.pictureId);
    expect(pageItemBounds(member!).x0).toBeGreaterThan(pageItemBounds(group!).x0 + 5);
  });

  it('stays above its line where its text runs on in a box of its own', () => {
    const chained = (seq: string, inner: string): string =>
      draw('shape', 60, 30).replace('<wps:bodyPr', `${inner.replace('#', seq)}<wps:bodyPr`);
    const first = chained(
      '',
      `<wps:txbx id="1"><w:txbxContent>${p(t('x'))}</w:txbxContent></wps:txbx>`,
    );
    const next = chained('1', '<wps:linkedTxbx id="1" seq="#"/>');
    const at = stands(p(t('a ') + first + next))[0]!;
    expect(at.filter((s) => s[0] === '[')).toEqual(['[] 72 72 60x30', '[] 72 102 60x30']);
  });

  it('is a figure of its paragraph in a tagged file, and drawn in an SVG', () => {
    const body = p(t('a ') + draw('shape', 60, 30, { alt: 'A red box' }) + t(' b'));
    const pdf = Buffer.from(
      convertDocxToPdfSync(buildDocxFromBody(body), { fonts: FONTS, tagged: true }),
    ).toString('latin1');
    const alt = `FEFF${Buffer.from('A red box', 'utf16le').swap16().toString('hex')}`.toUpperCase();
    const figure = /\/S \/Figure[^\n]*/u.exec(pdf)!;
    expect(figure[0]).toContain(`/Alt <${alt}>`);
    const parent = /\/P (\d+) 0 R/u.exec(figure[0])![1]!;
    expect(new RegExp(`\\n${parent} 0 obj\\s*<<[^>]*/S /P\\b`, 'u').test(pdf)).toBe(true);
    expect(svgOf(flowOf(body))).toMatch(/#FF0000/iu);
    // One that says nothing of itself is named for what it is.
    const named = (kind: Kind): string => {
      const docx = buildDocxFromBody(p(draw(kind, 60, 30)), { images: { rIdP: PNG } });
      const tagged = convertDocxToPdfSync(docx, { fonts: FONTS, tagged: true });
      const stated = /\/Alt <FEFF([0-9A-F]*)>/u.exec(Buffer.from(tagged).toString('latin1'));
      return Buffer.from(stated?.[1] ?? '', 'hex')
        .swap16()
        .toString('utf16le');
    };
    expect([named('shape'), named('picture')]).toEqual(['Shape', 'Image']);
  });
});
