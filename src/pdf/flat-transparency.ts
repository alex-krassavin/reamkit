// PDF/A-1 (ISO 19005-1 §6.4) allows no transparency: no opacity below one and
// no soft mask. What a document has see-through is made solid here, before the
// pages are written. Where it lies on one plain colour, the two are mixed and
// the page looks the same. Where it lies on more than that, a filled area and a
// picture keep their opacity as a screen of dots (dot-screen.ts), which lets
// through what is underneath; letters and lines are too thin for one, and take
// the colour they have over the mean of it. Each of those is told as a loss.

import type { ColourStep, PreparedImage } from '@/core/images';
import type { Feature, Loss, ResourceId } from '@/core/ir';
import type { Box, Ground, Outline, PictureLook, Region, Rgb } from '@/pdf/page-ground';
import type {
  ImageItem,
  ImageResource,
  ImageToken,
  LaidOutPage,
  PageItem,
  ShapeItem,
  TextLineItem,
  TextToken,
} from '@/layout/page-doc';
import type { ShapeGradient, VectorPath, VectorShape } from '@/core/vector';
import type { LaidOutPdfDocument } from '@/layout/styled-layout';
import {
  PageGround,
  UNKNOWN,
  boxOutline,
  hexOf,
  outlineOf,
  over,
  pictureRegion,
  rgbOf,
} from '@/pdf/page-ground';
import {
  duotoneStep,
  edgeOf,
  lookOf,
  lookThrough,
  pictureAsDots,
  pictureOnGround,
  washStep,
  withSteps,
} from '@/pdf/flat-pictures';
import { pageItemBounds, pageLayers, paintPlan } from '@/layout/page-doc';
import { shadowBlurLayers, shadowGrowth } from '@/pdf/vector-graphics';
import { FEATURES } from '@/core/ir';
import { pathFillColor } from '@/core/drawingml/shape-render';
import { runBackgroundHex } from '@/core/style-cascade';

/** What cannot be shown as it is, by what is done instead. */
type Change = 'fill' | 'jpx' | 'line' | 'picture' | 'shadow' | 'words';

const WHAT_IS_DONE: Record<Change, { readonly feature: Feature; readonly detail: string }> = {
  fill: {
    feature: FEATURES.pdfA,
    detail:
      'PDF/A-1 has no transparency: a see-through fill over other content is drawn as fine dots',
  },
  shadow: {
    feature: FEATURES.pdfA,
    detail: 'PDF/A-1 has no transparency: a shadow over other content is drawn as fine dots',
  },
  picture: {
    feature: FEATURES.pdfA,
    detail:
      'PDF/A-1 has no transparency: a see-through picture over other content is drawn as fine dots',
  },
  line: {
    feature: FEATURES.pdfA,
    detail:
      'PDF/A-1 has no transparency: a see-through line over other content is drawn solid, in the colour it has there on the whole',
  },
  words: {
    feature: FEATURES.pdfA,
    detail:
      'PDF/A-1 has no transparency: see-through text over other content is drawn solid, in the colour it has there on the whole',
  },
  jpx: {
    feature: FEATURES.imagesJp2,
    detail: 'PDF/A-1 does not allow JPEG 2000: the picture is left out',
  },
};

/**
 * Take the transparency out of a document's pages, for PDF/A-1.
 *
 * What is left see-through in a shape of the result (`fillAlpha`, a gradient
 * stop's `alpha`) is to be drawn as a screen of dots. Its shapes cast no
 * shadow that lets anything through: such a shadow is a shape before its own.
 *
 * @param laid   The laid-out document, its pictures with their soft masks.
 * @param losses Where what comes out changed is told, once for each kind of
 *   change, with the pages it is on.
 * @returns The same document with everything on it solid, or screened.
 */
export function flattenTransparency(
  laid: LaidOutPdfDocument,
  losses?: Array<Loss>,
): LaidOutPdfDocument {
  const changed = new Map<Change, Set<number>>();
  const pictures = new Pictures(laid.imageResources);
  const pages = laid.pages.map((page, i): LaidOutPage => {
    const tell = (change: Change): void => {
      const on = changed.get(change);
      if (on) on.add(i + 1);
      else changed.set(change, new Set([i + 1]));
    };
    return new PageFlattener(pictures, tell).flatten(page);
  });
  for (const [change, on] of changed) {
    const { feature, detail } = WHAT_IS_DONE[change];
    const numbers = [...on];
    losses?.push({
      severity: change === 'jpx' ? 'dropped' : 'degraded',
      feature,
      detail,
      where: `${numbers.length > 1 ? 'pages' : 'page'} ${numbers.join(', ')}`,
    });
  }
  return { ...laid, pages, imageResources: pictures.resources() };
}

/** The pictures of the document, and those made of them for where they stand. */
class Pictures {
  private readonly byName: ReadonlyMap<string, PreparedImage>;
  private readonly made = new Map<string, ImageResource>();
  /** The pictures drawn as they are, or at least with nothing but themselves. */
  private readonly kept = new Set<string>();
  private readonly replaced = new Set<string>();
  private readonly looks = new Map<string, PictureLook | undefined>();

  constructor(private readonly originals: ReadonlyMap<ResourceId, ImageResource>) {
    this.byName = new Map(
      [...originals.values()].flatMap((r) => (r.prepared ? [[r.resourceName, r.prepared]] : [])),
    );
  }

  get(resourceName: string): PreparedImage | undefined {
    return this.byName.get(resourceName);
  }

  /** Draw a picture by its own name. */
  keep(resourceName: string): string {
    this.kept.add(resourceName);
    return resourceName;
  }

  /** What a picture looks like, drawn by a name of its own or one made here. */
  readonly look = (resourceName: string): PictureLook | undefined => {
    if (this.looks.has(resourceName)) return this.looks.get(resourceName);
    const picture = this.byName.get(resourceName);
    const look = picture && lookOf(picture);
    this.looks.set(resourceName, look);
    return look;
  };

  /**
   * The name of a picture made from another, `make` making it the first time.
   *
   * @param of    The other's name.
   * @param drawn What its colours go through, and how opaque it is drawn.
   * @param key   What else tells it from others made from the same.
   * @param make  Makes it.
   */
  variant(
    of: string,
    drawn: { readonly steps: ReadonlyArray<ColourStep>; readonly alpha: number },
    key: string,
    make: () => PreparedImage,
  ): string {
    this.replaced.add(of);
    const id = `${of}|${JSON.stringify(drawn)} ${key}`;
    const known = this.made.get(id);
    if (known) return known.resourceName;
    const resourceName = `${of}f${String(this.made.size)}`;
    const look = (u: number, v: number): ReturnType<PictureLook> => {
      const own = this.look(of);
      return own
        ? lookThrough(own, drawn.steps, drawn.alpha)(u, v)
        : { rgb: UNKNOWN, alpha: drawn.alpha };
    };
    this.looks.set(resourceName, look);
    this.made.set(id, { resourceName, prepared: make() });
    return resourceName;
  }

  /**
   * The document's pictures now. One that is drawn in no page's own item (a
   * metafile's) and has a soft mask is laid on white; one replaced everywhere
   * is left out, and so is a JPEG 2000.
   */
  resources(): Map<ResourceId, ImageResource> {
    const out = new Map<ResourceId, ImageResource>();
    for (const [id, res] of this.originals) {
      const { prepared, resourceName } = res;
      if (prepared?.filter === 'JPXDecode') continue;
      if (this.replaced.has(resourceName) && !this.kept.has(resourceName)) continue;
      out.set(
        id,
        prepared?.smaskData
          ? { ...res, prepared: pictureOnGround(prepared, [], 1, [255, 255, 255]) }
          : res,
      );
    }
    for (const [key, res] of this.made) out.set(key as ResourceId, res);
    return out;
  }
}

/** One page, gone through in the order it is painted in. */
class PageFlattener {
  private readonly ground: PageGround;
  private readonly painted = new Set<PageItem>();
  /** The parts of the page screens lie on, and the pattern of dots each has. */
  private readonly screened: Array<{ readonly box: Box; readonly dots: 0 | 1 }> = [];
  /** What each item of the page has become. */
  private readonly now = new Map<PageItem, ReadonlyArray<PageItem>>();

  constructor(
    private readonly pictures: Pictures,
    private readonly tell: (change: Change) => void,
  ) {
    this.ground = new PageGround(pictures.look);
  }

  flatten(page: LaidOutPage): LaidOutPage {
    if (!page.commands.some((item) => this.isSeeThrough(item))) {
      for (const item of page.commands) this.keepPicturesOf(item);
      return page;
    }
    for (const layer of pageLayers(page.commands)) {
      const plan = paintPlan(layer.items);
      const inOrder: ReadonlyArray<PageItem> = [
        ...plan.behind,
        ...plan.fills,
        ...plan.images,
        ...plan.borders,
        ...plan.shapes,
        ...plan.pictures.flat(),
        ...plan.ordered.flat(),
        ...plan.lines,
      ];
      for (const item of inOrder) {
        const solid = this.isSeeThrough(item) ? this.solid(item) : [item];
        if (solid[0] === item) this.keepPicturesOf(item);
        this.now.set(item, solid);
        for (const it of solid) this.paint(it);
      }
    }
    return { ...page, commands: page.commands.flatMap((item) => this.now.get(item) ?? [item]) };
  }

  private paint(item: PageItem): void {
    if (this.painted.has(item)) return;
    this.painted.add(item);
    this.ground.add(item);
  }

  /**
   * The pattern for the dots of a screen: another than that of the screen it
   * lies on. In one pattern the upper dots would cover the lower ones.
   */
  private patternFor(boxes: ReadonlyArray<Box>): 0 | 1 {
    const box = {
      x0: Math.min(...boxes.map((b) => b.x0)),
      y0: Math.min(...boxes.map((b) => b.y0)),
      x1: Math.max(...boxes.map((b) => b.x1)),
      y1: Math.max(...boxes.map((b) => b.y1)),
    };
    const below = [...this.screened]
      .reverse()
      .find(({ box: b }) => b.x0 < box.x1 && b.x1 > box.x0 && b.y0 < box.y1 && b.y1 > box.y0);
    const dots = below?.dots === 0 ? 1 : 0;
    this.screened.push({ box, dots });
    return dots;
  }

  /** Shapes, those of them that are left see-through with a pattern for their dots. */
  private inDots(shapes: ReadonlyArray<ShapeItem>): Array<ShapeItem> {
    const isScreened = ({ shape }: ShapeItem): boolean => isFilled(shape) && !isSolidFill(shape);
    if (!shapes.some(isScreened)) return [...shapes];
    const dots = this.patternFor(shapes.filter(isScreened).map(pageItemBounds));
    return shapes.map((s) => (isScreened(s) ? { ...s, dots } : s));
  }

  private solid(item: PageItem): ReadonlyArray<PageItem> {
    if (item.type === 'shape') return this.shape(item);
    if (item.type === 'image') return [this.picture(item)];
    return item.type === 'line' ? [this.line(item)] : [item];
  }

  private isSeeThrough(item: PageItem): boolean {
    if (item.type === 'shape') {
      const { fillAlpha = 1, fillGradient, shadow, stroke } = item.shape;
      return (
        fillAlpha < 1 ||
        (stroke?.alpha ?? 1) < 1 ||
        (shadow?.alpha ?? 1) < 1 ||
        fillGradient?.stops.some((s) => (s.alpha ?? 1) < 1) === true
      );
    }
    if (item.type === 'image') return this.isSeeThroughPicture(item);
    if (item.type !== 'line') return false;
    return item.line.tokens.some((tok) =>
      tok.kind === 'image'
        ? (tok.shadow?.alpha ?? 1) < 1 || this.isSeeThroughPicture(tok)
        : tok.kind === 'text' && (tok.resolvedRun.textAlpha ?? 1) < 1,
    );
  }

  private isSeeThroughPicture(item: ImageItem | ImageToken): boolean {
    const picture = this.pictures.get(item.imageResourceName);
    if (!picture) return false;
    // A picture in a line has neither a duotone nor an opacity of its own.
    const { alpha = 1, duotone }: Partial<ImageItem> = 'kind' in item ? {} : item;
    return (
      picture.filter === 'JPXDecode' ||
      picture.smaskData !== undefined ||
      item.wash !== undefined ||
      duotone !== undefined ||
      alpha < 1
    );
  }

  private keepPicturesOf(item: PageItem): void {
    if (item.type === 'image') this.pictures.keep(item.imageResourceName);
    if (item.type !== 'line') return;
    for (const tok of item.line.tokens) {
      if (tok.kind === 'image') this.pictures.keep(tok.imageResourceName);
    }
  }

  // A shape becomes its shadow, its fill and its line, each solid or left to be
  // screened, in the order they paint in.
  private shape(item: ShapeItem): Array<ShapeItem> {
    const { shadow: _cast, stroke, ...plain } = item.shape;
    const as = (shape: VectorShape): ShapeItem => ({ ...item, shape });
    const outline = outlineOf(plain.paths, plain.transform);
    // What the shape hides at once of what is under it. Its shadow is there too.
    const hides =
      (plain.fillGradient ? !isFading(plain.fillGradient) : plain.fillColorHex !== undefined) &&
      (plain.fillAlpha ?? 1) >= 1;
    const out = this.inDots(this.shadow(item, hides ? outline : undefined).map(as));
    for (const it of out) this.paint(it);
    const fills = this.fill(plain, outline);
    const filled = this.inDots(fills.map(as));
    if (!stroke) return [...out, ...filled];
    const solid = (stroke.alpha ?? 1) >= 1;
    const last = fills.at(-1);
    // An opaque line is drawn with the fill, as ever.
    if (solid && fills.length === 1 && isSolidFill(last!))
      return [...out, as({ ...last!, stroke })];
    out.push(...filled);
    const line = { paths: plain.paths, transform: plain.transform };
    if (solid) return [...out, as({ ...line, stroke })];
    const { alpha = 1, ...pen } = stroke;
    if (alpha <= 0) return out;
    const under = this.ground.along(outline);
    if (!under.plain) this.tell('line');
    const colour = rgbOf(stroke.colorHex);
    const colorHex = hexOf(over(colour, alpha, under.rgb));
    // Half of it lies on the shape's own fill.
    const own = last && isFilled(last) ? this.fillUnder(last, under.rgb) : undefined;
    const insideHex = own && hexOf(over(colour, alpha, own));
    return [
      ...out,
      as({
        ...line,
        stroke: {
          ...pen,
          colorHex,
          ...(insideHex !== undefined && insideHex !== colorHex ? { insideHex } : {}),
        },
      }),
    ];
  }

  /** The colour a shape's fill has on the whole, over what is under it. */
  private fillUnder(shape: VectorShape, below: Rgb): Rgb {
    return over(rgbOf(shape.fillColorHex ?? '000000'), shape.fillAlpha ?? 1, below);
  }

  // A blurred shadow is a stack of silhouettes, each larger than the last, and
  // where they overlap its colour builds up (shadowBlurLayers). Here the largest
  // comes first, and each covers the one before in what the two make together.
  // In dots none may lie on another: a viewer that shows the page small makes a
  // tone of each screen by itself, and the two would be darker than either. So
  // each but the smallest is a ring round the next.
  private shadow(item: ShapeItem, hidden: Outline | undefined): Array<VectorShape> {
    const { shadow, paths, transform } = item.shape;
    if (!shadow) return [];
    const { count, alpha } = shadowBlurLayers(shadow);
    const [a, b, c, d, e, f] = transform;
    const grown = (layer: number): Matrix => shadowGrowth(item.shape, layer) ?? [1, 0, 0, 1, 0, 0];
    const at = (layer: number): VectorShape['transform'] => {
      const [sx, , , sy, tx, ty] = grown(layer);
      return [
        a * sx,
        b * sx,
        c * sy,
        d * sy,
        a * tx + c * ty + e + shadow.dxPt,
        b * tx + d * ty + f + shadow.dyPt,
      ];
    };
    const under =
      alpha >= 1
        ? { plain: true, rgb: rgbOf(shadow.colorHex) }
        : this.ground.under({
            outline: outlineOf(paths, at(count - 1)),
            ...(hidden ? { except: hidden } : {}),
          });
    if (!under.plain) this.tell('shadow');
    const colour = rgbOf(shadow.colorHex);
    const outlines = paths.map(({ fillMode: _shade, ...path }) => path);
    const out: Array<VectorShape> = [];
    for (let layer = count - 1; layer >= 0; layer--) {
      const built = 1 - Math.pow(1 - alpha, count - layer);
      const ring = (): VectorShape['paths'] => {
        const [sx, , , sy, tx, ty] = grown(layer);
        const [nx, , , ny, ux, uy] = grown(layer - 1);
        const [x, y] = [nx / (sx || 1), ny / (sy || 1)];
        const next = [x, 0, 0, y, (ux - tx) / (sx || 1), (uy - ty) / (sy || 1)] as const;
        return [...outlines, ...outlines.map((path) => movedPath(path, next))].map((path) => ({
          ...path,
          fillRule: 'evenodd',
        }));
      };
      out.push({
        paths: under.plain || layer === 0 ? outlines : ring(),
        transform: at(layer),
        ...(under.plain
          ? { fillColorHex: hexOf(over(colour, built, under.rgb)) }
          : { fillColorHex: shadow.colorHex, fillAlpha: built }),
      });
    }
    return out;
  }

  private fill(shape: VectorShape, outline: Outline): Array<VectorShape> {
    const { fillAlpha = 1, fillGradient, fillColorHex, ...bare } = shape;
    const fading = fillGradient !== undefined && isFading(fillGradient);
    if (fillGradient === undefined && fillColorHex === undefined) return [];
    if (fillAlpha >= 1 && !fading) return [shape];
    if (fillAlpha <= 0) return [];
    // A gradient whose stops fade goes by them alone, as in the other formats.
    const under = this.ground.under({ outline });
    if (!under.plain) this.tell('fill');
    if (fillGradient) {
      const alpha = fading ? 1 : fillAlpha;
      const colour = fillColorHex ?? '000000';
      if (!under.plain) {
        return [{ ...bare, fillColorHex: colour, fillGradient, ...(fading ? {} : { fillAlpha }) }];
      }
      return [
        {
          ...bare,
          fillColorHex: hexOf(over(rgbOf(colour), alpha, under.rgb)),
          fillGradient: gradientOver(fillGradient, alpha, under.rgb),
        },
      ];
    }
    const painted = (paths: VectorShape['paths'], hex: string): VectorShape => ({
      ...bare,
      paths,
      ...(under.plain
        ? { fillColorHex: hexOf(over(rgbOf(hex), fillAlpha, under.rgb)) }
        : { fillColorHex: hex, fillAlpha }),
    });
    if (!shape.paths.some((p) => p.fillMode !== undefined))
      return [painted(shape.paths, fillColorHex!)];
    // Each path in a shade of its own.
    return shape.paths.flatMap(({ fillMode, ...path }) =>
      fillMode === 'none' ? [] : [painted([path], pathFillColor(fillColorHex!, fillMode))],
    );
  }

  private picture(item: ImageItem): ImageItem {
    const { alpha = 1, wash: _wash, duotone: _duotone, ...rest } = item;
    const kept = item.crop
      ? { w: 1 - item.crop.left - item.crop.right, h: 1 - item.crop.top - item.crop.bottom }
      : { w: 1, h: 1 };
    return {
      ...rest,
      imageResourceName: this.drawnAs(
        item,
        alpha,
        () => this.ground.under(pictureRegion(item)),
        { widthPt: item.width / kept.w, heightPt: item.height / kept.h },
        pageItemBounds(item),
      ),
    };
  }

  /** The name of the picture to draw in a place, solid. */
  private drawnAs(
    item: ImageItem | ImageToken,
    alpha: number,
    under: () => Ground,
    size: { readonly widthPt: number; readonly heightPt: number },
    box: Box,
  ): string {
    const name = item.imageResourceName;
    const picture = this.pictures.get(name);
    if (!picture) return name;
    if (picture.filter === 'JPXDecode') {
      this.tell('jpx');
      return '';
    }
    const steps: Array<ColourStep> = [];
    if (item.wash) steps.push(washStep(item.wash));
    const { duotone }: Partial<ImageItem> = 'kind' in item ? {} : item;
    if (duotone) steps.push(duotoneStep(rgbOf(duotone.shadowHex), rgbOf(duotone.highlightHex)));
    const drawn = { steps, alpha };
    if (alpha >= 1 && edgeOf(picture) === 'none') {
      const { smaskData: _none, ...solid } = picture;
      return this.pictures.variant(name, drawn, '', () => withSteps(solid, steps));
    }
    const ground = under();
    if (ground.plain) {
      return this.pictures.variant(name, drawn, hexOf(ground.rgb), () =>
        pictureOnGround(picture, steps, alpha, ground.rgb),
      );
    }
    if (alpha < 1 || edgeOf(picture) === 'soft') this.tell('picture');
    const dots = this.patternFor([box]);
    // One mask for every size it is drawn at, for the picture goes with it.
    return this.pictures.variant(name, drawn, `dots ${String(dots)}`, () =>
      pictureAsDots(picture, steps, alpha, size, dots),
    );
  }

  private line(item: TextLineItem): TextLineItem {
    let found: Ground | undefined;
    // One ground for the whole of the line, looked up when something asks.
    const under = (): Ground => {
      if (found) return found;
      const box = pageItemBounds(item);
      const tall = Math.max(
        0,
        ...item.line.tokens.map((t) => (t.kind === 'image' ? t.heightPt : 0)),
      );
      const region: Region = {
        outline: boxOutline({ ...box, y0: Math.min(box.y0, item.baselineY - tall) }),
      };
      found = this.ground.under(region);
      return found;
    };
    const tokens = item.line.tokens.map((tok) => {
      if (tok.kind === 'text') return this.word(tok, under);
      return tok.kind === 'image' ? this.inlinePicture(tok, under, pageItemBounds(item)) : tok;
    });
    return { ...item, line: { ...item.line, tokens } };
  }

  private word(tok: TextToken, under: () => Ground): TextToken {
    const { textAlpha, ...run } = tok.resolvedRun;
    // Letters not filled at all are drawn so without an opacity.
    if (textAlpha === undefined || textAlpha >= 1 || textAlpha <= 0) return tok;
    const own = runBackgroundHex(tok.resolvedRun);
    const ground = own !== undefined ? { plain: true, rgb: rgbOf(own) } : under();
    if (!ground.plain) this.tell('words');
    const mixed = (hex: string): string => hexOf(over(rgbOf(hex), textAlpha, ground.rgb));
    return {
      ...tok,
      resolvedRun: {
        ...run,
        colorHex: mixed(run.colorHex),
        ...(run.underlineColorHex !== undefined
          ? { underlineColorHex: mixed(run.underlineColorHex) }
          : {}),
      },
      ...(tok.charColorsHex ? { charColorsHex: tok.charColorsHex.map(mixed) } : {}),
    };
  }

  private inlinePicture(tok: ImageToken, under: () => Ground, line: Box): ImageToken {
    const { shadow } = tok;
    let groundHex: string | undefined;
    if (shadow && shadow.alpha < 1) {
      const ground = under();
      if (!ground.plain) this.tell('shadow');
      if (ground.plain) groundHex = hexOf(ground.rgb);
    }
    const drawn = { ...tok, ...(groundHex !== undefined ? { shadowGroundHex: groundHex } : {}) };
    if (!this.isSeeThroughPicture(tok)) {
      this.pictures.keep(tok.imageResourceName);
      return drawn;
    }
    const { wash: _wash, ...plain } = drawn;
    const size = tok.drawBox ?? tok;
    return { ...plain, imageResourceName: this.drawnAs(tok, 1, under, size, line) };
  }
}

type Matrix = readonly [number, number, number, number, number, number];

/** A path stretched and moved within its own frame. */
function movedPath(path: VectorPath, [sx, , , sy, tx, ty]: Matrix): VectorPath {
  const x = (v: number): number => v * sx + tx;
  const y = (v: number): number => v * sy + ty;
  return {
    ...path,
    segments: path.segments.map((s) => {
      if (s.op === 'close') return s;
      const end = { x: x(s.x), y: y(s.y) };
      return s.op === 'cubic'
        ? { ...s, ...end, x1: x(s.x1), y1: y(s.y1), x2: x(s.x2), y2: y(s.y2) }
        : { ...s, ...end };
    }),
  };
}

const isFading = (gradient: ShapeGradient): boolean =>
  gradient.stops.some((s) => (s.alpha ?? 1) < 1);

const isFilled = (shape: VectorShape): boolean =>
  shape.fillColorHex !== undefined || shape.fillGradient !== undefined;

const isSolidFill = (shape: VectorShape): boolean =>
  isFilled(shape) &&
  (shape.fillAlpha ?? 1) >= 1 &&
  !(shape.fillGradient && isFading(shape.fillGradient));

/** How many steps a stretch between two stops is mixed in where its opacity changes along it. */
const FADE_STEPS = 12;

/**
 * A see-through gradient over one colour. Where the opacity changes between two
 * stops, the mix does not go in a straight line from the one to the other, and
 * is given stops of its own on the way.
 */
function gradientOver(gradient: ShapeGradient, alpha: number, ground: Rgb): ShapeGradient {
  const stops = [...gradient.stops].sort((p, q) => p.offset - q.offset);
  const out: Array<ShapeGradient['stops'][number]> = [];
  stops.forEach((stop, i) => {
    const next = stops[i + 1];
    const from = stop.alpha ?? 1;
    const to = next?.alpha ?? 1;
    const steps = next && next.offset > stop.offset && from !== to ? FADE_STEPS : 1;
    for (let k = 0; k < steps; k++) {
      const t = k / steps;
      const rgb = next ? over(rgbOf(next.colorHex), t, rgbOf(stop.colorHex)) : rgbOf(stop.colorHex);
      const opacity = (from + (to - from) * t) * alpha;
      out.push({
        offset: stop.offset + ((next?.offset ?? stop.offset) - stop.offset) * t,
        colorHex: hexOf(over(rgb, opacity, ground)),
      });
    }
  });
  return { ...gradient, stops: out };
}
