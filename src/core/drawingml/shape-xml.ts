// DrawingML spelled from the model, for the writers: what a picture and a shape
// say in the same words in a Word file and in a workbook.

import type {
  FormulaGeometry,
  FormulaPathCmd,
  ImageBlock,
  ImageCrop,
  LineEnd,
  ShapeFill,
  ShapeGeometry,
  ShapeGuide,
  ShapeLine,
  ShapeTextBody,
  ShapeTransform,
} from '@/core/document-model';

import { srgbXml } from '@/core/drawingml/fill-xml';
import { FULL_TURN_60K } from '@/core/drawingml/group-turn';
import { isKnownPreset } from '@/core/drawingml/preset-geometry';
import { EMU_PER_PT } from '@/core/drawingml/shape-render';
import { escapeAttr } from '@/core/xml-escape';

/**
 * §20.1.8.55 `a:srcRect` — each edge cut away, in thousandths of a percent; below
 * nought where the frame reaches past the picture.
 *
 * @param crop The part of the picture its frame shows.
 * @returns The element; nothing for a whole picture.
 */
export function srcRectXml(crop: ImageCrop | undefined): string {
  if (!crop) return '';
  const edge = (name: string, share: number): string => {
    const v = Math.round(share * 100000);
    return v === 0 ? '' : ` ${name}="${String(v)}"`;
  };
  const attrs =
    edge('l', crop.left) + edge('t', crop.top) + edge('r', crop.right) + edge('b', crop.bottom);
  return attrs === '' ? '' : `<a:srcRect${attrs}/>`;
}

/**
 * The attributes of an `a:xfrm` that say how a shape or a group is turned and mirrored.
 *
 * @param t How it is.
 * @returns The attributes, each after a space.
 */
export function turnAttrs(t: ShapeTransform | undefined): string {
  const rot = t?.rotation60k !== undefined ? ` rot="${t.rotation60k}"` : '';
  return `${rot}${t?.flipH ? ' flipH="1"' : ''}${t?.flipV ? ' flipV="1"' : ''}`;
}

/**
 * §20.1.8.13 `a:blip` — the picture itself, and what is done to its pixels: its
 * opacity (§20.1.8.4), a colour of it replaced or taken out (§20.1.8.16), the
 * two tones it is drawn in (§20.1.8.23) and its brightness and contrast
 * (§20.1.8.42), which VML states as a black level and a gain.
 *
 * @param relId What its bytes go by in the relationships of the part.
 * @param look  What is done to it.
 * @returns The element.
 */
export function blipXml(
  relId: string,
  look: Pick<ImageBlock, 'alpha' | 'colorChange' | 'wash'> & Pick<ShapeFill, 'duotone'>,
): string {
  const { alpha, colorChange: change, duotone, wash } = look;
  const pct = (v: number): string => String(Math.round(Math.max(-1, Math.min(1, v)) * 100000));
  const inner =
    (alpha !== undefined && alpha < 1 ? `<a:alphaModFix amt="${pct(Math.max(0, alpha))}"/>` : '') +
    (change
      ? `<a:clrChange><a:clrFrom>${srgbXml(change.fromHex, undefined)}</a:clrFrom>` +
        `<a:clrTo>${srgbXml(change.toHex, change.transparent ? 0 : undefined)}</a:clrTo></a:clrChange>`
      : '') +
    (duotone?.threshold !== undefined ? `<a:biLevel thresh="${pct(duotone.threshold)}"/>` : '') +
    (duotone && duotone.threshold === undefined
      ? `<a:duotone>${srgbXml(duotone.shadowHex, undefined)}${srgbXml(duotone.highlightHex, undefined)}</a:duotone>`
      : '') +
    (wash
      ? `<a:lum bright="${pct(wash.black * 2)}" contrast="${pct(wash.gain > 1 ? 1 - 1 / wash.gain : wash.gain - 1)}"/>`
      : '');
  return inner === ''
    ? `<a:blip r:embed="${relId}"/>`
    : `<a:blip r:embed="${relId}">${inner}</a:blip>`;
}

/**
 * The factor that carries a path into whole units, and the space it lands in.
 *
 * §20.1.10.16 — ST_Coordinate is a LONG: a path states its geometry in whole
 * units, and a fractional one is not a value the attribute admits. Word does
 * not round it, and does not ignore the shape: it refuses the document, saying
 * only that it "experienced an error trying to open the file".
 *
 * A path space is arbitrary — `a:path w`/`h` declare the coordinate system the
 * shape's extent is mapped onto — so a path that does not land on whole units
 * is restated in a finer space rather than rounded where it stands. A path read
 * off a PDF is in points, and a point split ten thousand ways is finer than any
 * renderer draws. The factor is bounded so the space stays far inside the
 * coordinate range whatever the path's own size, and a path already on whole
 * units is left exactly as it is.
 */
const PATH_SPACE = 1e7;

function pathScale(g: NonNullable<ShapeGeometry['custom']>): number {
  const values = [g.pathWidth, g.pathHeight];
  for (const c of g.commands) {
    if (c.cmd === 'move' || c.cmd === 'line') values.push(c.x, c.y);
    else if (c.cmd === 'cubic') values.push(c.x1, c.y1, c.x2, c.y2, c.x, c.y);
    else if (c.cmd === 'quad') values.push(c.x1, c.y1, c.x, c.y);
    else if (c.cmd === 'arc') values.push(c.wR, c.hR);
  }
  if (values.every((v) => Number.isInteger(v))) return 1;
  // Folded rather than spread: a label's traced letters are one path of tens of
  // thousands of numbers, past what a call takes as arguments.
  const span = values.reduce(
    (most, v) => (Number.isFinite(v) ? Math.max(most, Math.abs(v)) : most),
    1,
  );
  return Math.max(1, Math.floor(PATH_SPACE / span));
}

// §20.1.9.8 — a geometry by formulas, as its file stated it. The values it was
// drawn at stay its own, so that Word works them out at whatever size the shape
// is given there.
function formulaGeomXml({ adjust, guides, textRect, paths }: FormulaGeometry): string {
  const list = (all: ReadonlyArray<ShapeGuide>): string =>
    all.map((g) => `<a:gd name="${escapeAttr(g.name)}" fmla="${escapeAttr(g.formula)}"/>`).join('');
  const command = (c: FormulaPathCmd): string => {
    if (c.cmd === 'close') return '<a:close/>';
    if (c.cmd === 'arc') {
      const [wR, hR, stAng, swAng] = [c.wR, c.hR, c.stAng, c.swAng].map(escapeAttr);
      return `<a:arcTo wR="${wR}" hR="${hR}" stAng="${stAng}" swAng="${swAng}"/>`;
    }
    const points = c.points.map((p) => `<a:pt x="${escapeAttr(p.x)}" y="${escapeAttr(p.y)}"/>`);
    return `<a:${PATH_ELEMENTS[c.cmd]}>${points.join('')}</a:${PATH_ELEMENTS[c.cmd]}>`;
  };
  const drawn = paths.map(({ width, height, fillMode, unstroked, commands }) => {
    const size =
      (width === undefined ? '' : ` w="${width}"`) + (height === undefined ? '' : ` h="${height}"`);
    const painted = (fillMode ? ` fill="${fillMode}"` : '') + (unstroked ? ' stroke="0"' : '');
    return `<a:path${size}${painted}>${commands.map(command).join('')}</a:path>`;
  });
  const { left, top, right, bottom } = textRect ?? WHOLE_BOX;
  const [l, t, r, b] = [left, top, right, bottom].map(escapeAttr);
  return (
    `<a:custGeom><a:avLst>${list(adjust)}</a:avLst><a:gdLst>${list(guides)}</a:gdLst>` +
    `<a:rect l="${l}" t="${t}" r="${r}" b="${b}"/>` +
    `<a:pathLst>${drawn.join('')}</a:pathLst></a:custGeom>`
  );
}

const PATH_ELEMENTS = {
  move: 'moveTo',
  line: 'lnTo',
  quad: 'quadBezTo',
  cubic: 'cubicBezTo',
} as const;

const WHOLE_BOX = { left: 'l', top: 't', right: 'r', bottom: 'b' };

/**
 * §20.1.9.8 `a:custGeom`, §20.1.9.18 `a:prstGeom` — the outline of a shape.
 *
 * @param g The outline.
 * @returns The element; a rectangle for a preset by a name that is none.
 */
export function geomXml(g: ShapeGeometry): string {
  if (g.formulas) return formulaGeomXml(g.formulas);
  if (g.kind === 'custom' && g.custom) {
    const k = pathScale(g.custom);
    // A coordinate that is no number states nothing, and the origin is the one
    // place a path can start from that draws nothing wrong.
    const c1 = (v: number): number => (Number.isFinite(v) ? Math.round(v * k) : 0);
    const cmds = g.custom.commands
      .map((c) => {
        switch (c.cmd) {
          case 'move':
            return `<a:moveTo><a:pt x="${c1(c.x)}" y="${c1(c.y)}"/></a:moveTo>`;
          case 'line':
            return `<a:lnTo><a:pt x="${c1(c.x)}" y="${c1(c.y)}"/></a:lnTo>`;
          case 'cubic':
            return (
              '<a:cubicBezTo>' +
              `<a:pt x="${c1(c.x1)}" y="${c1(c.y1)}"/>` +
              `<a:pt x="${c1(c.x2)}" y="${c1(c.y2)}"/>` +
              `<a:pt x="${c1(c.x)}" y="${c1(c.y)}"/>` +
              '</a:cubicBezTo>'
            );
          case 'quad':
            return (
              `<a:quadBezTo><a:pt x="${c1(c.x1)}" y="${c1(c.y1)}"/>` +
              `<a:pt x="${c1(c.x)}" y="${c1(c.y)}"/></a:quadBezTo>`
            );
          case 'arc':
            // The radii are coordinates and scale with the space; the angles are
            // in 60000ths of a degree (§20.1.10.3) and do not.
            return (
              `<a:arcTo wR="${c1(c.wR)}" hR="${c1(c.hR)}" ` +
              `stAng="${Math.round(c.stAng)}" swAng="${Math.round(c.swAng)}"/>`
            );
          case 'close':
            return '<a:close/>';
        }
      })
      .join('');
    // §20.1.9.15 `a:path @w/@h` — the coordinate space the shape's extent is
    // mapped onto, so a zero is a space with no size in that direction and
    // nothing can be mapped into it: a horizontal rule written `h="0"` is in
    // the package and on no page, which is what became of
    // annotation-line-without-appearance-empty-Rect.pdf's red line and of
    // every flat rule drawn as a path.
    const w = Math.max(1, c1(g.custom.pathWidth));
    const h = Math.max(1, c1(g.custom.pathHeight));
    // §20.1.9.22 — the text rectangle counts in the shape's own EMU and not in the
    // path's: Word prints no words at all in one of a thousand by six hundred.
    return (
      '<a:custGeom><a:avLst/><a:gdLst/><a:rect l="l" t="t" r="r" b="b"/>' +
      `<a:pathLst><a:path w="${w}" h="${h}">${cmds}</a:path></a:pathLst></a:custGeom>`
    );
  }
  const gds =
    g.adjust && g.adjust.size > 0
      ? [...g.adjust].map(([n, v]) => `<a:gd name="${escapeAttr(n)}" fmla="val ${v}"/>`).join('')
      : '';
  // A name the schema does not have makes Word refuse the whole file.
  const preset = g.preset !== undefined && isKnownPreset(g.preset) ? g.preset : 'rect';
  return `<a:prstGeom prst="${preset}"><a:avLst>${gds}</a:avLst></a:prstGeom>`;
}

/** §20.1.10.53 ST_RectAlignment — where a tiled fill's first copy stands. */
function tileAlign({ tileFromCentre, tileAnchor }: ShapeFill): string {
  if (tileFromCentre === true) return 'ctr';
  const { x, y } = tileAnchor ?? { x: 0, y: 0 };
  const down = y === 0 ? 't' : y === 1 ? 'b' : '';
  const across = x === 0 ? 'l' : x === 1 ? 'r' : '';
  return down + across || 'ctr';
}

/**
 * §20.1.8.14 `a:blipFill` — the picture a shape is filled with: the part of it
 * shown, and stretched over the shape's box or the part of it `a:fillRect`
 * leaves (§20.1.8.30), or repeated at its own size (§20.1.8.58).
 *
 * @param f     The fill.
 * @param relId What the picture's bytes go by in the relationships of the part.
 * @returns The element.
 */
export function pictureFillXml(f: ShapeFill, relId: string): string {
  const pct = (v: number): string => String(Math.round(v * 100000));
  const emu = (v: number): string => String(Math.round(v * EMU_PER_PT));
  const { tileScale: scale, imageFillRect: rect } = f;
  const { x: tx, y: ty } = f.tileOffsetPt ?? { x: 0, y: 0 };
  const mode =
    f.tiled === true
      ? `<a:tile tx="${emu(tx)}" ty="${emu(ty)}" sx="${pct(scale?.sx ?? 1)}" sy="${pct(scale?.sy ?? 1)}"` +
        ` flip="${f.tileFlip ?? 'none'}" algn="${tileAlign(f)}"/>`
      : `<a:stretch>${
          rect
            ? `<a:fillRect l="${pct(rect.left)}" t="${pct(rect.top)}" r="${pct(rect.right)}" b="${pct(rect.bottom)}"/>`
            : '<a:fillRect/>'
        }</a:stretch>`;
  return (
    `<a:blipFill dpi="0" rotWithShape="${f.imageHeldToPage ? '0' : '1'}">${blipXml(relId, f)}` +
    `${srcRectXml(f.imageCrop) || '<a:srcRect/>'}${mode}</a:blipFill>`
  );
}

/**
 * §20.1.2.2.24 `a:ln` — the line round a shape or a picture.
 *
 * @param l The line.
 * @returns The element.
 */
export function lineXml(l: ShapeLine): string {
  const w = l.width !== undefined ? ` w="${Math.round(l.width * EMU_PER_PT)}"` : '';
  const cap =
    l.cap === 'round'
      ? ' cap="rnd"'
      : l.cap === 'square'
        ? ' cap="sq"'
        : l.cap === 'flat'
          ? ' cap="flat"'
          : '';
  const inner: Array<string> = [];
  if (l.fill === 'none') inner.push('<a:noFill/>');
  else if (l.colorHex) inner.push(`<a:solidFill>${srgbXml(l.colorHex, l.alpha)}</a:solidFill>`);
  // §20.1.8.21 — the author's own pattern wins over a preset beside it, in
  // thousandths of a percent of the line's width, a dash and a space a pair.
  const custom = l.customDash ?? [];
  if (custom.length >= 2) {
    const pairs: Array<string> = [];
    for (let i = 0; i + 1 < custom.length; i += 2)
      pairs.push(
        `<a:ds d="${Math.round(custom[i]! * 100000)}" sp="${Math.round(custom[i + 1]! * 100000)}"/>`,
      );
    inner.push(`<a:custDash>${pairs.join('')}</a:custDash>`);
  } else if (l.dash) inner.push(`<a:prstDash val="${l.dash}"/>`);
  // §20.1.8.38 / §20.1.8.57 — what stands at its ends.
  const end = (tag: string, e: LineEnd | undefined): string =>
    e
      ? `<${tag} type="${e.type}"${e.width ? ` w="${e.width}"` : ''}${e.length ? ` len="${e.length}"` : ''}/>`
      : '';
  inner.push(end('a:headEnd', l.headEnd), end('a:tailEnd', l.tailEnd));
  const cmpd = l.compound && l.compound !== 'sng' ? ` cmpd="${l.compound}"` : '';
  return `<a:ln${w}${cap}${cmpd}>${inner.join('')}</a:ln>`;
}

/**
 * §21.1.2.1.1 `a:bodyPr` — how the words of a shape stand in it.
 *
 * @param text The words.
 * @param tag  The element's name, which a Word file has one of its own for.
 * @returns The element.
 */
export function bodyPrXml(text: ShapeTextBody | undefined, tag: 'a:bodyPr' | 'wps:bodyPr'): string {
  if (!text) return `<${tag}/>`;
  const ins = (v: number | undefined, name: string): string =>
    v !== undefined ? ` ${name}="${Math.round(v * EMU_PER_PT)}"` : '';
  const anchor = text.anchor ? ` anchor="${text.anchor}"` : '';
  // Word makes a box that does not wrap as wide as its longest line. A locked
  // canvas's text leaves its box as wide as it states, and so must its copy.
  const keeps = text.insetFromEdge === true && tag === 'wps:bodyPr';
  const wrap = text.noWrap === true && !keeps ? ' wrap="none"' : '';
  const outer = text.keepsOuterSpace === true ? ' spcFirstLastPara="1"' : '';
  // §20.1.10.83 — the reader keeps 'vert270' and reads every other stacked
  // mode as 'vert', with a mark on the two that leave East Asian letters
  // standing; §20.1.10.55 upright text; §20.1.10.28 a box that grows to its
  // text, which went back a box of its stated height.
  const standing = text.uprightEastAsian === true && text.vertical === 'vert';
  const vert = text.vertical ? ` vert="${standing ? 'eaVert' : text.vertical}"` : '';
  const upright = text.upright === true ? ' upright="1"' : '';
  const centred = text.anchorCtr === true ? ' anchorCtr="1"' : '';
  const turned = text.rotation60k !== undefined ? ` rot="${String(text.rotation60k)}"` : '';
  const columns = text.columns
    ? ` numCol="${String(text.columns.count)}"` +
      ins(text.columns.gap, 'spcCol') +
      (text.columns.rightToLeft === true ? ' rtlCol="1"' : '')
    : '';
  // `@vertOverflow` / `@horzOverflow` — the text that stops at its box.
  const clip = text.overflowClip;
  const clipped =
    (clip?.vertical === true || clip?.ellipsis === true
      ? ` vertOverflow="${clip.ellipsis === true ? 'ellipsis' : 'clip'}"`
      : '') + (clip?.horizontal === true ? ' horzOverflow="clip"' : '');
  // §20.1.9.19 — WordArt: the curve its text is bent through.
  const { warp } = text;
  const adjust =
    warp?.adjust !== undefined ? `<a:gd name="adj" fmla="val ${String(warp.adjust)}"/>` : '';
  const preset = warp?.preset;
  const inner =
    (preset !== undefined
      ? `<a:prstTxWarp prst="${escapeAttr(preset)}"><a:avLst>${adjust}</a:avLst></a:prstTxWarp>`
      : '') +
    (text.autoFit === true
      ? '<a:spAutoFit/>'
      : text.shrinkToFit !== undefined && text.shrinkToFit !== false
        ? '<a:normAutofit/>'
        : '') +
    (text.cameraTurn60k !== undefined
      ? '<a:scene3d><a:camera prst="orthographicFront">' +
        `<a:rot lat="0" lon="0" rev="${String(FULL_TURN_60K - text.cameraTurn60k)}"/></a:camera>` +
        '<a:lightRig rig="threePt" dir="t"/></a:scene3d>'
      : '');
  return (
    `<${tag}` +
    turned +
    outer +
    clipped +
    vert +
    wrap +
    ins(text.insetLeft, 'lIns') +
    ins(text.insetTop, 'tIns') +
    ins(text.insetRight, 'rIns') +
    ins(text.insetBottom, 'bIns') +
    columns +
    anchor +
    centred +
    upright +
    (inner !== '' ? `>${inner}</${tag}>` : '/>')
  );
}
