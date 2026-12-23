// The shadows of a PDF (§20.1.8.45 `a:outerShdw`). One with a hard edge is
// drawn as what casts it is, in one colour. One with a soft edge is a picture in
// greys, as Office's own PDFs have it, for no operator of a PDF blurs.

import { zlibSync } from 'fflate';
import type { VectorShadow, VectorShape } from '@/core/vector';
import type { PdfRef, PdfValue } from '@/pdf/objects';
import type { DotScreens } from '@/pdf/dot-screen';
import type { PdfDocument } from '@/pdf/writer';
import type { PictureMask, Silhouette } from '@/pdf/silhouette';
import type { Box } from '@/pdf/page-ground';

import { PdfHexString, dict, name, ref, stream } from '@/pdf/objects';
import { emitClipPath, emitVectorShape } from '@/pdf/vector-graphics';
import { boundsOf, hexOf, outlineOf, over, rgbOf } from '@/pdf/page-ground';
import { silhouetteOf } from '@/pdf/silhouette';

type Matrix = VectorShape['transform'];

/** What the shadows need of the document they are drawn into. */
export interface ShadowResources {
  readonly doc: PdfDocument;
  /** Enters an XObject into the pages' resources. */
  readonly register: (resourceName: string, ref: PdfRef) => void;
  /** The name of the graphics state of an opacity below 1. */
  readonly alphaState: (alpha: number) => string;
  /** How see-through a picture is, where it says so. */
  readonly maskOf?: (resourceName: string) => PictureMask | undefined;
  /** Asks a viewer to smooth the pictures it enlarges, which PDF/A does not allow. */
  readonly smooth: boolean;
  /** Set where the file may hold no transparency (PDF/A-1): what is see-through is drawn in dots. */
  readonly screens?: DotScreens;
}

/** Something that casts a part of a shadow, in the shape's own frame. */
interface Piece {
  readonly shapes: ReadonlyArray<Omit<VectorShape, 'transform'>>;
  readonly alpha: number;
}

/** The darkest a grey of a picture is. */
const DARKEST = 255;

/** Draws the shadows of a document, one that falls many times from one picture. */
export class ShadowDrawings {
  private readonly silhouettes = new Map<string, Silhouette | undefined>();
  private readonly pictures = new Map<string, string>();
  private count = 0;

  /** @param to The document. */
  constructor(private readonly to: ShadowResources) {}

  /**
   * The operators that draw a shape's shadow.
   *
   * @param shape  The shape, its transform to a page whose y runs down.
   * @param height The page's height.
   * @param dots   The pattern of the dots, where it is drawn in them.
   * @returns The operators; none for a shape without a shadow.
   */
  draw(shape: VectorShape, height: number, dots: 0 | 1 = 0): Array<string> {
    const { shadow } = shape;
    if (!shadow || !(shadow.alpha > 0)) return [];
    const [a, b, c, d, e, f] = shape.transform;
    const [x, y] = [e + shadow.dxPt, height - f - shadow.dyPt];
    const isHard = !(shadow.blurPt > 0) && !shadow.fillFade && !shadow.fillPicture;
    const hard = isHard ? this.hard(shape, shadow, [a, -b, c, -d, x, y], dots) : undefined;
    return hard ?? this.soft(shape, shadow, [x, y], dots);
  }

  /** A shadow with a hard edge, or `undefined` for one that takes a picture. */
  private hard(
    shape: VectorShape,
    shadow: VectorShadow,
    transform: Matrix,
    dots: 0 | 1,
  ): Array<string> | undefined {
    const { alphaState, screens } = this.to;
    const { colorHex, groundHex } = shadow;
    const drawn = (inHex: string): Array<string> =>
      piecesOf(shape, shadow, inHex).flatMap(({ shapes }) =>
        shapes.flatMap((s) => emitVectorShape({ ...s, transform })),
      );
    const pieces = piecesOf(shape, shadow, colorHex);
    const [first] = pieces;
    if (!first) return [];
    const isOne = pieces.length === 1 && first.shapes.length === 1;
    const isSolid = pieces.every((piece) => piece.alpha >= 1);
    const alpha = shadow.alpha * (isOne ? first.alpha : 1);
    if ((isOne || isSolid) && alpha >= 1) return drawn(colorHex);
    if (groundHex !== undefined && (isOne || isSolid)) {
      return drawn(hexOf(over(rgbOf(colorHex), alpha, rgbOf(groundHex))));
    }
    if (!screens) {
      const inside = isOne ? drawn(colorHex) : this.together(pieces, transform);
      return ['q', `/${alphaState(alpha)} gs`, ...inside, 'Q'];
    }
    if (groundHex !== undefined || !isOne || first.shapes[0]!.stroke) return undefined;
    const box = boundsOf(outlineOf(shape.paths, transform));
    const screen = screens.over(alpha, box, dots);
    return [
      'q',
      ...emitClipPath(shape.paths, transform),
      `${colour(colorHex)} rg`,
      ...placed(screen.resourceName, screen.x, screen.y, screen.width, screen.height),
      'Q',
    ];
  }

  // ISO 32000-1 §11.6.6 — what is drawn as one and let through as one: where the
  // pieces lie over each other, the shadow is no darker than one of them.
  private together(pieces: ReadonlyArray<Piece>, transform: Matrix): Array<string> {
    const states: Record<string, PdfValue> = {};
    const content = pieces.flatMap(({ shapes, alpha }) => {
      if (alpha <= 0) return [];
      const state = `Sa${String(Object.keys(states).length)}`;
      if (alpha < 1) states[state] = dict({ ca: alpha, CA: alpha });
      const named = alpha < 1 ? state : undefined;
      return shapes.flatMap((s) => emitVectorShape({ ...s, transform }, undefined, named, named));
    });
    const reach = pieces.flatMap(({ shapes }) => shapes.map((s) => reachOf(s, transform)));
    const form = this.to.doc.add(
      stream(
        {
          Type: name('XObject'),
          Subtype: name('Form'),
          BBox: [
            Math.min(...reach.map((r) => r.x0)),
            Math.min(...reach.map((r) => r.y0)),
            Math.max(...reach.map((r) => r.x1)),
            Math.max(...reach.map((r) => r.y1)),
          ],
          Group: dict({ S: name('Transparency') }),
          Resources: dict(Object.keys(states).length > 0 ? { ExtGState: dict(states) } : {}),
        },
        new TextEncoder().encode(content.join('\n')),
      ),
    );
    return [`/${this.enter(form)} Do`];
  }

  /** A shadow with a soft edge: a picture, or dots. */
  private soft(
    shape: VectorShape,
    shadow: VectorShadow,
    [x, y]: readonly [number, number],
    dots: 0 | 1,
  ): Array<string> {
    const [a, b, c, d] = shape.transform;
    const { dxPt: _dx, dyPt: _dy, groundHex, colorHex, ...look } = shadow;
    const key = JSON.stringify([shape.paths, [a, b, c, d], look]);
    if (!this.silhouettes.has(key)) this.silhouettes.set(key, silhouetteOf(shape, this.to.maskOf));
    const seen = this.silhouettes.get(key);
    if (!seen) return [];
    const [width, height] = [seen.columns * seen.step, seen.rows * seen.step];
    const [left, bottom] = [x + seen.x, y - seen.y - height];
    const { screens } = this.to;
    if (screens && groundHex === undefined) {
      const rgb = rgbOf(colorHex);
      const darkness = (px: number, py: number): number => {
        const column = Math.floor((px - left) / seen.step);
        const row = Math.floor((bottom + height - py) / seen.step);
        const isIn = column >= 0 && column < seen.columns && row >= 0 && row < seen.rows;
        return isIn ? seen.values[row * seen.columns + column]! / DARKEST : 0;
      };
      const box = { x0: left, y0: bottom, x1: left + width, y1: bottom + height };
      const layers = screens.shaded(
        box,
        (px, py) => ({ rgb, from: rgb, to: rgb, share: 1, alpha: darkness(px, py) }),
        dots,
      );
      return layers.flatMap(({ screen }) => [
        'q',
        `${colour(colorHex)} rg`,
        ...placed(screen.resourceName, screen.x, screen.y, screen.width, screen.height),
        'Q',
      ]);
    }
    const pictureKey = `${colorHex} ${groundHex ?? ''} ${key}`;
    let picture = this.pictures.get(pictureKey);
    if (!picture) {
      const drawn =
        groundHex === undefined
          ? this.masked(seen, colorHex)
          : this.mixed(seen, colorHex, groundHex);
      picture = this.enter(drawn);
      this.pictures.set(pictureKey, picture);
    }
    return placed(picture, left, bottom, width, height);
  }

  /** The picture as one flat colour let through by a soft mask (ISO 32000-1 §11.6.5.3). */
  private masked(seen: Silhouette, colorHex: string): PdfRef {
    const { doc, smooth } = this.to;
    const mask = doc.add(
      stream(
        {
          ...pictureOf(seen, smooth),
          ColorSpace: name('DeviceGray'),
          BitsPerComponent: 8,
        },
        zlibSync(seen.values),
      ),
    );
    const plain = new Uint8Array(Math.ceil(seen.columns / 8) * seen.rows);
    return doc.add(
      stream(
        {
          ...pictureOf(seen, false),
          ColorSpace: paletteOf([colorHex]),
          BitsPerComponent: 1,
          SMask: ref(mask.id),
        },
        zlibSync(plain),
      ),
    );
  }

  /** The picture in the colours the shadow makes with the one it falls on, none where there is no shadow. */
  private mixed(seen: Silhouette, colorHex: string, groundHex: string): PdfRef {
    const [top, ground] = [rgbOf(colorHex), rgbOf(groundHex)];
    const greys = Array.from({ length: DARKEST + 1 }, (_, i) =>
      hexOf(over(top, i / DARKEST, ground)),
    );
    return this.to.doc.add(
      stream(
        {
          ...pictureOf(seen, false),
          ColorSpace: paletteOf(greys),
          BitsPerComponent: 8,
          // §8.9.6.4 — the samples of this value are not painted.
          Mask: [0, 0],
        },
        zlibSync(seen.values),
      ),
    );
  }

  private enter(xobject: PdfRef): string {
    const resourceName = `Shd${String(this.count++)}`;
    this.to.register(resourceName, xobject);
    return resourceName;
  }
}

/** What casts a hard shadow, all of it in one colour. */
function piecesOf(shape: VectorShape, shadow: VectorShadow, colorHex: string): Array<Piece> {
  const { paths } = shape;
  const { line, linePaths, heads, fillAlpha = 1 } = shadow;
  const out: Array<Piece> = [];
  if (fillAlpha > 0) {
    const isFaces = paths.some((path) => path.apart === true);
    const outlines = isFaces ? paths.map((path) => [path]) : [paths];
    out.push({
      shapes: outlines.map((of) => ({ paths: of, fillColorHex: colorHex })),
      alpha: fillAlpha,
    });
  }
  if (line) {
    const { alpha = 1, ...pen } = line;
    const ends = (heads ?? []).map((head) => ({ paths: [head], fillColorHex: colorHex }));
    out.push({
      shapes: [{ paths: linePaths ?? paths, stroke: { ...pen, colorHex } }, ...ends],
      alpha,
    });
  }
  return out;
}

/** The entries every picture has. */
const pictureOf = (seen: Silhouette, smooth: boolean): Record<string, PdfValue> => ({
  Type: name('XObject'),
  Subtype: name('Image'),
  Width: seen.columns,
  Height: seen.rows,
  Filter: name('FlateDecode'),
  ...(smooth ? { Interpolate: true } : {}),
});

/** ISO 32000-1 §8.6.6.3 — a colour space of nothing but these colours. */
const paletteOf = (colours: ReadonlyArray<string>): PdfValue => [
  name('Indexed'),
  name('DeviceRGB'),
  colours.length - 1,
  new PdfHexString(Uint8Array.from(colours.flatMap((hex) => rgbOf(hex)))),
];

/** The operands of a colour, 0…1 each. */
const colour = (hex: string): string =>
  rgbOf(hex)
    .map((v) => fixed(v / 255))
    .join(' ');

/** The operators that draw an XObject over a part of the page. */
const placed = (
  resourceName: string,
  x: number,
  y: number,
  width: number,
  height: number,
): Array<string> => [
  'q',
  `${fixed(width)} 0 0 ${fixed(height)} ${fixed(x)} ${fixed(y)} cm`,
  `/${resourceName} Do`,
  'Q',
];

/** The part of the page a shape of one piece covers, a mitred corner of its line with it. */
function reachOf(shape: Piece['shapes'][number], transform: Matrix): Box {
  const box = boundsOf(outlineOf(shape.paths, transform));
  const [a, b, c, d] = transform;
  const pen = ((shape.stroke?.widthPt ?? 0) / 2) * Math.max(Math.hypot(a, b), Math.hypot(c, d));
  const out = pen * MITER_LIMIT;
  return { x0: box.x0 - out, y0: box.y0 - out, x1: box.x1 + out, y1: box.y1 + out };
}

/** ISO 32000-1 §8.4.3.5 — how far a corner may stand out, in widths of the line. */
const MITER_LIMIT = 10;

const fixed = (v: number): string => String(Math.round(v * 1e4) / 1e4);
