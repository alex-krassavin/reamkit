// The laid-out diagram as the DRAWING part PowerPoint would have cached
// (§21.4.4 `dsp:drawing`). Emitting the same XML a file with a drawing part
// carries means the whole path behind it — geometry, fill, the node's text and
// its font colour, pictures — is the one already tested against files that DO
// carry one, instead of a second renderer that would drift from it.

import type { DiagramColors } from '@/core/drawingml/diagram/colors';
import type { LaidNode } from '@/core/drawingml/diagram/layout-engine';
import type { PoNode } from '@/core/po-helpers';
import { poAttr, poAttrs, poChildren, poIs, poTag, poText } from '@/core/po-helpers';
import { pointPaint } from '@/core/drawingml/diagram/colors';
import { presetTextRect } from '@/core/drawingml/preset-geometry';
import { EMU_PER_PT } from '@/core/drawingml/shape-render';

/**
 * An attribute of our own on `a:normAutofit`, for the reader of the drawing we
 * write: this text has never been fitted, where an autofit in a file states what
 * PowerPoint settled on.
 */
export const UNFITTED = 'unfitted';

/** Another beside it: which boxes of the diagram have their words at one size (`op="equ"`). */
export const SIZED_WITH = 'sizedWith';

const EMPTY_PARAGRAPH = '<a:p/>';

const NS =
  'xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" ' +
  'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';

/**
 * A `dsp:drawing` for boxes the engine laid out.
 *
 * @param nodes  The laid-out boxes, in the diagram's own EMU frame.
 * @param frame  The frame the slide gives the diagram.
 * @param colors The colours part, when the file carries one.
 * @param bg     §21.4.2.4 `dgm:bg` — the fill behind the whole diagram.
 * @returns The XML text of the drawing part.
 */
export function diagramDrawingXml(
  nodes: ReadonlyArray<LaidNode>,
  frame: { readonly cx: number; readonly cy: number },
  colors?: DiagramColors,
  bg?: PoNode,
): string {
  // §21.4.2.4 — the whole diagram's own fill, painted under every box.
  const back = pointPaint(bg).fill;
  const panel =
    back === undefined
      ? ''
      : `<dsp:sp><dsp:spPr><a:xfrm><a:off x="0" y="0"/>` +
        `<a:ext cx="${r(frame.cx)}" cy="${r(frame.cy)}"/></a:xfrm>` +
        `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${back}<a:ln><a:noFill/></a:ln></dsp:spPr>` +
        `<dsp:txBody><a:bodyPr/><a:lstStyle/><a:p/></dsp:txBody></dsp:sp>`;
  const shapes = nodes
    .map((n) => {
      const { xfrm, label } = framesOf(n);
      // §21.4.5 — the colours part names a RUN of accents per style label, so
      // sibling boxes differ; only a file without one falls back to a single
      // accent for the lot.
      // §21.4.3.9 — a box whose shape hides its geometry is there for the room
      // it takes, not to be seen: the picture lists space their nodes with one,
      // and painting it drew a bar of accent colour across the top of each.
      // §21.4.2.20 — what the AUTHOR set on this point beats the style label's
      // run: a cycle-matrix with one quarter recoloured by hand says so here.
      // …and what is set on the one box, not on all the point's, beats that. A
      // picture put into the point goes into the box its layout keeps for one.
      const own = pointPaint(n.point.spPr);
      const box = pointPaint(n.boxPr);
      const picture = box.picture ?? (n.takesPicture === true ? own.picture : undefined);
      const paint =
        n.hideGeom === true
          ? '<a:noFill/><a:ln><a:noFill/></a:ln>'
          : (picture ??
              box.fill ??
              own.fill ??
              colors?.fill(n.styleLbl, n.index) ??
              (colors?.knows(n.styleLbl) === true
                ? '<a:noFill/>'
                : '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>')) +
            // §21.4.5 — `linClrLst` is the box's outline, and for the follower
            // boxes it is the whole of them: `conFgAcc1` is `lt1` at 90% inside
            // an `accent1` line, so unlined it is white on white.
            (box.line ?? own.line ?? colors?.line(n.styleLbl, n.index) ?? '');
      const body = bodyXml(n, colors?.textFill(n.styleLbl, n.index));
      const isWordless = body.endsWith(EMPTY_PARAGRAPH);
      return (
        `<dsp:sp><dsp:spPr>${xfrm}` +
        `<a:prstGeom prst="${esc(n.shapeType)}"><a:avLst/></a:prstGeom>${paint}</dsp:spPr>` +
        `<dsp:style><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></dsp:style>` +
        `<dsp:txBody>${body}</dsp:txBody>${isWordless ? '' : label}</dsp:sp>`
      );
    })
    .join('');
  // §21.4.4 — the group's own transform states the CHILD extent the boxes are
  // laid out in, and the reader maps that onto the graphic frame the slide
  // gives the diagram. Without it the boxes land at their raw EMU sizes inside
  // a frame that is a different size entirely, which is how five 80pt boxes
  // came out at half that and floating in the corner.
  const grp =
    `<dsp:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${r(frame.cx)}" cy="${r(frame.cy)}"/>` +
    `<a:chOff x="0" y="0"/><a:chExt cx="${r(frame.cx)}" cy="${r(frame.cy)}"/></a:xfrm></dsp:grpSpPr>`;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dsp:drawing ${NS}><dsp:spTree>${grp}${panel}${shapes}</dsp:spTree></dsp:drawing>`;
}

/**
 * The frame of a box and that of its words, as PowerPoint stores them: of 317 boxes with words
 * in the corpus's drawings, 273 have their `dsp:txXfrm` on their preset's text area
 * (§20.1.9.22), and the rest are of layouts that give the words a node of their own.
 *
 * §21.4.3.5 `dgm:shape@rot` — a turned shape fills the room the layout gives it when it is
 * turned, so at a quarter turn its own frame has its sides exchanged (tdf145528_SmartArt_Matrix,
 * n862510_2); its words stand upright in the area the turned shape then has, their frame undoing
 * the turn, unless the layout says that they turn with it.
 */
function framesOf(n: LaidNode): { readonly xfrm: string; readonly label: string } {
  const at = (midX: number, midY: number, cx: number, cy: number): string =>
    `<a:off x="${r(midX - cx / 2)}" y="${r(midY - cy / 2)}"/><a:ext cx="${r(cx)}" cy="${r(cy)}"/>`;
  const rot = (turn: number): string => (turn === 0 ? '' : ` rot="${r(turn)}"`);
  const turn = n.rotation60k ?? 0;
  const radians = (turn / 60000 / 180) * Math.PI;
  const [sin, cos] = [Math.sin(radians), Math.cos(radians)];
  const lies = Math.abs(sin) > Math.SQRT1_2;
  const [cx, cy] = lies ? [n.cy, n.cx] : [n.cx, n.cy];
  const [midX, midY] = [n.x + n.cx / 2, n.y + n.cy / 2];
  const xfrm = `<a:xfrm${rot(turn)}>${at(midX, midY, cx, cy)}</a:xfrm>`;

  const area = presetTextRect(n.shapeType, cx / EMU_PER_PT, cy / EMU_PER_PT, new Map());
  if (!area && turn === 0) return { xfrm, label: '' };
  const { left, top, right, bottom } = area ?? { left: 0, top: 0, right: 0, bottom: 0 };
  const wide = cx - (left + right) * EMU_PER_PT;
  const high = cy - (top + bottom) * EMU_PER_PT;
  // The middle of the area, from the shape's own, turned with the shape.
  const dx = ((left - right) / 2) * EMU_PER_PT;
  const dy = ((top - bottom) / 2) * EMU_PER_PT;
  const turned = n.wordsTurn === true;
  const [w, h] = lies && !turned ? [high, wide] : [wide, high];
  const words = at(midX + dx * cos - dy * sin, midY + dx * sin + dy * cos, w, h);
  return { xfrm, label: `<dsp:txXfrm${rot(turned ? 0 : -turn)}>${words}</dsp:txXfrm>` };
}

/**
 * A formula of a node's text as it was written, its runs (§22.1.2.87 `m:r`) in the size and
 * colour `runPr` gives a run of text there.
 */
function formulaXml(node: PoNode, runPr: (stated: PoNode | undefined) => string): string {
  const tag = poTag(node);
  // `m:ctrlPr` says how a sign of the formula is edited, and draws nothing.
  if (tag === undefined || tag === 'm:ctrlPr') return '';
  if (tag === 'm:t') return `<m:t>${esc(poText(node))}</m:t>`;
  const attrs = poAttrs(node)
    .filter(([name]) => !name.startsWith('xmlns'))
    .map(([name, value]) => ` ${name}="${esc(value)}"`)
    .join('');
  const children = poChildren(node);
  if (tag !== 'm:r')
    return `<${tag}${attrs}>${children.map((c) => formulaXml(c, runPr)).join('')}</${tag}>`;
  const properties = children.filter((c) => poIs(c, 'm:rPr'));
  const texts = children.filter((c) => poIs(c, 'm:t'));
  return (
    '<m:r>' +
    properties.map((c) => formulaXml(c, runPr)).join('') +
    runPr(children.find((c) => poIs(c, 'a:rPr'))) +
    texts.map((c) => formulaXml(c, runPr)).join('') +
    '</m:r>'
  );
}

// The node's own text, re-emitted as the drawing part spells it. Only the runs'
// text is carried: the size and colour a diagram's text takes come from the
// style, not from the data part's runs.
function bodyXml(node: LaidNode, textFill?: string): string {
  const runPr = (src: PoNode | undefined): string => {
    // §21.4.3 — the layout states a point size (`primFontSz` for a node's
    // own label, `secFontSz` for its descendants'), and it is a large one:
    // a diagram's text fills its box rather than sitting at the deck's
    // default. But it is only where the size starts when the RUN does not
    // state one of its own, and the run usually does. The drawings
    // PowerPoint itself cached prove it: customGeo.pptx writes `3600` in its
    // data and PowerPoint kept 3600 where it fitted and wrote 2500 and 3100
    // where it did not, while the files whose data names no size at all are
    // the ones it filled with 36pt to 65pt. Imposing 65 on every run set a
    // 16pt label three times over.
    const stated = poAttr(src, 'sz');
    const sz =
      stated !== undefined
        ? ` sz="${esc(stated)}"`
        : node.fontSizePt === undefined
          ? ''
          : ` sz="${Math.round(node.fontSizePt * 100)}"`;
    // Bold and italic are the author's own emphasis in the same way —
    // smartart-missing-bullet sets `b="1"` on its heading and nothing else
    // in the file says so.
    const emph = (['b', 'i', 'u'] as const)
      .map((a) => {
        const v = poAttr(src, a);
        return v === undefined ? '' : ` ${a}="${esc(v)}"`;
      })
      .join('');
    return textFill === undefined
      ? `<a:rPr lang="en-US"${sz}${emph}/>`
      : `<a:rPr lang="en-US"${sz}${emph}>${textFill}</a:rPr>`;
  };
  const paragraphs: Array<string> = [];
  for (const p of node.point.text ? poChildren(node.point.text) : []) {
    if (!poIs(p, 'a:p')) continue;
    let runs = '';
    for (const r of poChildren(p)) {
      // §21.1.2.2.1 `a:br` — the break the author typed inside a paragraph.
      // Dropped, "Max size" and "(65 pt)" ran together and the box broke the
      // result where it fell instead: "Max size(65 / pt)".
      if (poIs(r, 'a:br')) {
        runs += '<a:br/>';
        continue;
      }
      if (poIs(r, 'a14:m')) {
        runs += `<a14:m>${poChildren(r)
          .map((c) => formulaXml(c, runPr))
          .join('')}</a14:m>`;
        continue;
      }
      if (!poIs(r, 'a:r')) continue;
      const text = poText(poChildren(r).find((c) => poIs(c, 'a:t')));
      if (text !== '') {
        const rPr = runPr(poChildren(r).find((c) => poIs(c, 'a:rPr')));
        runs += `<a:r>${rPr}<a:t>${esc(text)}</a:t></a:r>`;
      }
    }
    if (runs !== '') paragraphs.push(`<a:p>${paraPr(node, p)}${runs}</a:p>`);
  }
  // §20.1.10.42 — a `normAutofit` marked as unfitted asks the layout, which has
  // the glyphs, to measure this text and shrink it until it fits. (Unmarked, it
  // is a file's, and says that the text fits as stated.) Nothing here can: the stated 65pt of "Automatically shrinked text" stood
  // three lines deep and half a box wide outside the box it names.
  const anchor = node.anchor === undefined ? 'ctr' : esc(node.anchor);
  const side = (name: string, pt: number | undefined): string =>
    pt === undefined ? '' : ` ${name}="${r(pt * EMU_PER_PT)}"`;
  const insets = side('lIns', node.marginLeftPt) + side('rIns', node.marginRightPt);
  // A box whose words the author sized is not one of those that share a size.
  const shares =
    node.sizedWith === undefined || statesSize(node.point.text)
      ? ''
      : ` ${SIZED_WITH}="${esc(node.sizedWith)}"`;
  const body =
    `<a:bodyPr anchor="${anchor}"${node.bulleted === true ? ' anchorCtr="0"' : ''}${insets}>` +
    `<a:normAutofit ${UNFITTED}="1"${shares}/></a:bodyPr><a:lstStyle/>`;
  return body + (paragraphs.length > 0 ? paragraphs.join('') : EMPTY_PARAGRAPH);
}

/** Whether any run of a text states the size of its words. */
function statesSize(text: PoNode | undefined): boolean {
  return (text ? poChildren(text) : []).some((p) =>
    poChildren(p).some((r) =>
      poChildren(r).some((c) => poIs(c, 'a:rPr') && poAttr(c, 'sz') !== undefined),
    ),
  );
}

/**
 * One paragraph's properties. `bulletEnabled` on a layout node says only that
 * bullets are ALLOWED here; which bullet a paragraph actually takes — or that it
 * takes none — is the data part's to state, and smartart-missing-bullet is a
 * file of exactly two paragraphs, one `a:buNone` and one `a:buChar`, that came
 * out with the same marker on both. So a paragraph that states its own bullet or
 * its own alignment keeps them, and only one that states neither falls back to
 * the layout's answer: ranged left behind a bullet where the layout allows one,
 * centred where it does not.
 */
function paraPr(node: LaidNode, para: PoNode): string {
  const src = poChildren(para).find((c) => poIs(c, 'a:pPr'));
  const kids = poChildren(src);
  const bullet = kids.find(
    (c) => poIs(c, 'a:buNone') || poIs(c, 'a:buChar') || poIs(c, 'a:buAutoNum'),
  );
  const listed = bullet === undefined ? node.bulleted === true : !poIs(bullet, 'a:buNone');
  const algn = poAttr(src, 'algn') ?? node.align ?? (listed ? 'l' : 'ctr');
  if (!listed) return `<a:pPr algn="${esc(algn)}"/>`;
  const marL = poAttr(src, 'marL') ?? '171450';
  const indent = poAttr(src, 'indent') ?? '-171450';
  const char =
    bullet !== undefined && poIs(bullet, 'a:buChar') ? poAttr(bullet, 'char') : undefined;
  return (
    `<a:pPr algn="${esc(algn)}" marL="${esc(marL)}" indent="${esc(indent)}">` +
    `<a:buChar char="${esc(char ?? '•')}"/></a:pPr>`
  );
}

const r = (v: number): number => Math.round(v);

function esc(s: string): string {
  return s
    .replace(/&/gu, '&amp;')
    .replace(/</gu, '&lt;')
    .replace(/>/gu, '&gt;')
    .replace(/"/gu, '&quot;');
}
