// An EMF or WMF picture as SVG: the lines, areas, words and bitmaps a page and a PDF
// draw of it (see `metafileDrawing`), as elements of the web page.

import type { MetaPicture, PictureImage, PicturePath, PictureText } from '@/core/metafile/picture';
import type { PathSegment, StrokeStyle } from '@/core/vector';
import type { PictureColors } from '@/core/drawingml/picture-colors';
import { drawnColor } from '@/core/drawingml/picture-colors';
import { scaledText } from '@/core/metafile/text-size';
import { svgPathData } from '@/core/vector';

/** What of the page's own ways of writing a picture is drawn with. */
export interface SvgKit {
  readonly fmt: (n: number) => string;
  /** A text as the content of an element. */
  readonly escape: (text: string) => string;
  /** The families a text is set in, as an attribute's value. */
  readonly family: (name: string | undefined) => string;
  readonly strokeAttrs: (stroke: StrokeStyle | undefined) => string;
  readonly base64: (bytes: Uint8Array) => string;
}

/**
 * A line is drawn no thinner than this. A page's is half of it, which whoever shows a
 * PDF widens to a dot of the screen; a browser makes it fainter instead.
 */
const THINNEST_PT = 0.5;

/**
 * A metafile's picture, drawn from the corner of a box `widthPt` by `heightPt`.
 *
 * @param pic    The picture, in its own units.
 * @param colors How the document changes its colours: one that is declared away is not drawn.
 * @returns The elements, for an `<svg>` whose units are points.
 */
export function metafileSvg(
  pic: MetaPicture,
  widthPt: number,
  heightPt: number,
  colors: PictureColors,
  kit: SvgKit,
): string {
  const { fmt } = kit;
  const [sx, sy] = [widthPt / pic.width, heightPt / pic.height];
  const atX = (x: number): number => (x - pic.left) * sx;
  const atY = (y: number): number => (y - pic.top) * sy;

  const placed = (seg: PathSegment): PathSegment => {
    if (seg.op === 'close') return seg;
    const end = { x: atX(seg.x), y: atY(seg.y) };
    return seg.op === 'cubic'
      ? { op: 'cubic', x1: atX(seg.x1), y1: atY(seg.y1), x2: atX(seg.x2), y2: atY(seg.y2), ...end }
      : { op: seg.op, ...end };
  };
  /** What a path is painted with, or nothing where its colours are declared away. */
  const paintOf = ({ fillColorHex, stroke }: PicturePath): string | undefined => {
    const fill = fillColorHex === undefined ? null : drawnColor(fillColorHex, colors);
    const line = stroke ? drawnColor(stroke.colorHex, colors) : null;
    if (fill === null && line === null) return undefined;
    const pen =
      stroke && line !== null
        ? { ...stroke, colorHex: line, widthPt: Math.max(THINNEST_PT, stroke.widthPt * sx) }
        : undefined;
    return ` fill="${fill === null ? 'none' : `#${fill}`}"${kit.strokeAttrs(pen)}`;
  };
  const words = (prim: PictureText): string => {
    const color = drawnColor(prim.colorHex, colors);
    if (color === null || prim.text.trim() === '') return '';
    const { sizePt, along, widthScale, dropPt } = scaledText(prim, sx, sy);
    const turn = prim.escapement ? ` rotate(${fmt(-prim.escapement / 10)})` : '';
    const wide =
      Math.abs(widthScale - 1) > 0.005 ? ` scale(${String(+widthScale.toFixed(4))} 1)` : '';
    const at = `translate(${fmt(atX(prim.x))} ${fmt(atY(prim.y))})${turn}${wide}`;
    const anchor = { left: '', center: ' text-anchor="middle"', right: ' text-anchor="end"' };
    return (
      `<text transform="${at}"${dropPt > 0 ? ` y="${fmt(dropPt)}"` : ''} font-size="${fmt(sizePt)}" ` +
      `font-family="${kit.family(prim.fontFamily)}"${prim.bold ? ' font-weight="bold"' : ''}` +
      `${prim.italic ? ' font-style="italic"' : ''} fill="#${color}"${anchor[prim.alignH]}` +
      `${lengthAttrs(prim, along / widthScale)}>${kit.escape(keptSpaces(prim.text))}</text>`
    );
  };
  const bitmap = ({ x, y, width, height, png }: PictureImage): string =>
    width > 0 && height > 0
      ? `<image x="${fmt(atX(x))}" y="${fmt(atY(y))}" width="${fmt(width * sx)}" height="${fmt(height * sy)}" ` +
        `preserveAspectRatio="none" href="data:image/png;base64,${kit.base64(png)}"/>`
      : '';

  const out: Array<string> = [];
  // Paths one after another in the same paint name it once.
  let paint: string | undefined;
  let run: Array<string> = [];
  const flush = (): void => {
    if (paint !== undefined && run.length > 0) out.push(`<g${paint}>${run.join('')}</g>`);
    run = [];
    paint = undefined;
  };
  for (const prim of pic.prims) {
    if (prim.kind !== 'path') {
      flush();
      out.push(prim.kind === 'text' ? words(prim) : bitmap(prim));
      continue;
    }
    const own = paintOf(prim);
    if (own === undefined) continue;
    if (own !== paint) flush();
    paint = own;
    for (const { segments, fillRule } of prim.paths) {
      const rule = fillRule === 'evenodd' ? ' fill-rule="evenodd"' : '';
      run.push(`<path d="${svgPathData(segments.map(placed), fmt)}"${rule}/>`);
    }
  }
  flush();
  return out.join('');
}

/**
 * The length a text is set to, where its record says how far apart its characters stand.
 * What it says of the last one is how far the pen goes on from there: that character's
 * width in most, but the room to the next word in some and a filler in MathType's. So it
 * is believed only where a character may be that wide.
 *
 * The browser may not have the face the distances are of. Its own letters are then drawn
 * wider or narrower to run as far, but for a text that is spaced out on purpose.
 *
 * @param scale What a unit of the metafile comes to along the line.
 */
function lengthAttrs({ text, runLu, sizeLu }: PictureText, scale: number): string {
  const letters = [...text];
  const last = letters.at(-1);
  if (!runLu || last === undefined || letters.length < 2) return '';
  const stated = runLu.advance - runLu.lastAt;
  const usual = usualWidth(last) * sizeLu;
  const length = runLu.lastAt + (Math.abs(stated - usual) < 0.25 * sizeLu ? stated : usual);
  const natural = letters.reduce((sum, ch) => sum + usualWidth(ch) * sizeLu, 0);
  const stretch = length < 1.3 * natural ? ' lengthAdjust="spacingAndGlyphs"' : '';
  return ` textLength="${String(+(length * scale).toFixed(2))}"${stretch}`;
}

/** A text whose spaces all count: SVG drops those at its ends and joins those in a row. */
const keptSpaces = (text: string): string =>
  text.replaceAll(/^ +| +$| {2,}/gu, (spaces) => '\u00A0'.repeat(spaces.length));

/** About how wide a character is in the faces of text, in ems. */
function usualWidth(ch: string): number {
  if (ch >= '\u2E80') return 1;
  if (/[\sIfijlrt.,:;'!|()[\]]/u.test(ch)) return 0.3;
  return /[A-Zmw%&@]/u.test(ch) ? 0.75 : 0.5;
}
