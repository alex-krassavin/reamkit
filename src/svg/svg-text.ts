// The text of a laid-out page, drawn as the PDF draws it: every glyph the
// shaper chose, from the face's own outline, at the point the layout put it.
//
// A `<text>` element hands the characters to the viewer's fonts instead — a
// sans for every family, at the sans's own advances — so a line set in one
// face and measured in another ran past the cell it was laid out to end in, a
// bold word left a gap after it, and an italic header came out upright. The
// outlines are the faces the layout measured: each glyph is defined once, as a
// path in a one-unit em, and placed with the matrix the PDF's text matrix is —
// size, condensing, a faked italic's shear — so the page is the same drawing
// in any viewer, with no font to find.
//
// Everything the PDF emitter draws beside the glyphs is drawn here the same
// way: a run's shading, a comment's highlight, underlines and strikes, faked
// bold, inline pictures and formulas, right-to-left order, justified spaces,
// turned lines and WordArt. The shared decisions (order, justification, one
// matrix or many) come from `@/layout/line-paint`, where both writers read them.

import type {
  FontResource,
  ImageToken,
  LaidOutDocument,
  Line,
  MathToken,
  TextLineItem,
  TextToken,
} from '@/layout/page-doc';
import type { ImageCrop } from '@/core/document-model';
import type { LetterRule, RuledStretch } from '@/layout/letter-rules';
import type { PathSegment, VectorShape } from '@/core/vector';
import type { TextSweep } from '@/layout/text-sweep';
import type { GlyphGroup } from '@/layout/placed-glyphs';
import type { PictureColors } from '@/core/drawingml/picture-colors';
import { pt } from '@/core/ir';
import { gradientSvgDef, pictureShadow } from '@/core/drawingml/shape-render';
import { shadowSvg } from '@/core/drawingml/shadow-svg';
import { svgPathData } from '@/core/vector';
import { formCheckBoxShapes } from '@/layout/form-check-box';
import { lineBand, metafileItems } from '@/layout/page-doc';
import {
  flatGlyphs,
  glyphOutline,
  hasOutlines,
  placedSegment,
  shownText,
  warpedGlyphs,
} from '@/layout/placed-glyphs';
import { computeJustifyExtra, lineReorders, lineVisualOrder } from '@/layout/line-paint';
import { flatRuleDepth, letterRules, ruleOutlines, ruledStretches } from '@/layout/letter-rules';
import { textSweeps } from '@/layout/text-sweep';
import { runBackgroundHex } from '@/core/style-cascade';
import {
  isWavyUnderline,
  ruleAlphas,
  underlineDash,
  underlineWaveHalves,
  wordUnderlineDash,
} from '@/core/underline-pattern';

/** The colour of a comment range's highlight — the PDF emitter's. */
const HIGHLIGHT_HEX = 'fff3a3';

/** The glyph outlines of a page's faces, each defined once and used by id. */
export class SvgGlyphs {
  private readonly ids = new Map<string, string | null>();
  private readonly defs: Array<string> = [];
  private readonly faceIds = new Map<Uint8Array, number>();

  /**
   * The id of the path that draws glyph `gid` of `font`, defining it on first
   * use: `null` for a glyph with no ink (a space), `undefined` where the face
   * carries no outlines this reads — the caller then sets the token as text.
   *
   * @param font The face.
   * @param gid  The glyph.
   * @returns The `<path>` id, `null`, or `undefined`.
   */
  use(font: FontResource, gid: number): string | null | undefined {
    if (!hasOutlines(font)) return undefined;
    let face = this.faceIds.get(font.parsed.raw);
    if (face === undefined) {
      face = this.faceIds.size;
      this.faceIds.set(font.parsed.raw, face);
    }
    // A glyph a face draws off its program's place, in the middle of a cell
    // (see `ParsedTtf.glyphShifts`), is a path of its own, moved as the PDF's
    // embedded program moves it.
    const shift = (font.parsed.glyphShifts?.get(gid) ?? 0) / font.parsed.unitsPerEm;
    const key = `g${String(face)}-${String(gid)}${shift === 0 ? '' : `s${fmtEm(shift)}`}`;
    const known = this.ids.get(key);
    if (known !== undefined) return known;
    const path = glyphOutline(font, gid);
    if (path.length === 0) {
      this.ids.set(key, null);
      return null;
    }
    this.defs.push(`<path id="${key}" d="${svgPathData(path, fmtEm)}"/>`);
    this.ids.set(key, key);
    return key;
  }

  /** The `<defs>` holding every glyph used, or nothing when none was. */
  defsXml(): string {
    return this.defs.length > 0 ? `<defs>${this.defs.join('')}</defs>` : '';
  }
}

/** What drawing a line needs from the writer around it. */
export interface SvgLineCtx {
  readonly glyphs: SvgGlyphs;
  /** The document-wide counter generated ids are numbered from. */
  readonly ids: { n: number };
  /** The address a picture goes by, the picture itself in it; none where it cannot be drawn. */
  readonly hrefOf: (resourceName: string) => string | undefined;
  /** A picture in a box, as the writer draws one. */
  readonly image: (out: Array<string>, placed: PlacedImage) => void;
  /** A vector shape, as the writer draws one. */
  readonly shape: (out: Array<string>, shape: VectorShape) => void;
}

/** A picture placed in a box on the page — its top-left corner and size, in points. */
export interface PlacedImage extends Pick<PictureColors, 'wash' | 'duotone'> {
  readonly resourceName: string;
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
  readonly crop?: ImageCrop;
  readonly rotationDeg?: number;
  readonly flipH?: boolean;
  readonly flipV?: boolean;
  readonly alpha?: number;
}

/**
 * Draw one laid-out line: what stands behind its glyphs, then the glyphs, a
 * picture or formula wherever one stands in it.
 *
 * @param out  The SVG fragment sink.
 * @param item The line, as the layout placed it.
 * @param ctx  The glyph definitions and the writer's own drawing.
 */
export function emitSvgLine(out: Array<string>, item: TextLineItem, ctx: SvgLineCtx): void {
  const clip = item.clip;
  if (clip) {
    const id = `clip${String(ctx.ids.n++)}`;
    out.push(`<clipPath id="${id}">${windowSvg(clip)}</clipPath>`, `<g clip-path="url(#${id})">`);
  }
  if (item.warp) {
    emitWarped(out, item, ctx);
  } else if (item.rotationDeg) {
    // A turned line is set flat inside a frame turned about its own origin —
    // its tabs, stretched spaces and rules turn with it. SVG's y runs down, so
    // a counter-clockwise turn on the page is a negative angle here.
    out.push(
      `<g transform="rotate(${fmt(-item.rotationDeg)} ${fmt(item.originX)} ${fmt(item.baselineY)})">`,
    );
    emitFlat(out, item, ctx);
    out.push('</g>');
  } else {
    emitFlat(out, item, ctx);
  }
  if (clip) out.push('</g>');
}

/** A line set along its baseline, token by token. */
function emitFlat(out: Array<string>, item: TextLineItem, ctx: SvgLineCtx): void {
  const line = item.line;
  const originX: number = item.originX;
  const baseline: number = item.baselineY;
  const extraPerSpace = computeJustifyExtra(line);
  const advance = (tok: (typeof line.tokens)[number]): number =>
    tok.widthPt + (tok.kind === 'text' && tok.isSpace ? extraPerSpace : 0);
  const band = lineBand(line);
  // The tokens, in the order they stand on the page (UAX #9 L2): the shading
  // and the rules are laid under the glyphs in this order too.
  const order = lineReorders(line) ? lineVisualOrder(line) : line.tokens.map((_, i) => i);
  const drawn = order.map((i) => line.tokens[i]!);

  // §17.3.2.32 — a run's own background, behind its glyphs; and a comment
  // range's highlight. Both span the line's box, as in the PDF.
  let x = originX;
  for (const tok of drawn) {
    const w = advance(tok);
    if (tok.kind === 'text') {
      const hex =
        runBackgroundHex(tok.resolvedRun) ?? (tok.highlight === true ? HIGHLIGHT_HEX : undefined);
      if (hex !== undefined) {
        out.push(
          `<rect x="${fmt(x)}" y="${fmt(baseline - band.above)}" width="${fmt(w)}" ` +
            `height="${fmt(band.above + band.below)}" fill="#${hex}"/>`,
        );
      }
    }
    x += w;
  }

  // §17.3.2.40 `w:u` / §17.3.2.37 `w:strike` — the rules, drawn before the
  // glyphs as the PDF draws them.
  const sweeps = textSweeps(item);
  for (const stretch of ruledStretches(line, drawn, advance, originX)) {
    const rules = letterRules(line, stretch.tok);
    const own = stretch.tok.resolvedRun.underlineColorHex !== undefined;
    const sweep = sweeps.get(stretch.tok);
    const emit = (to: Array<string>, tok: TextToken, of: typeof rules): void => {
      emitRules(to, line, { ...stretch, tok }, of, baseline);
    };
    // One in a colour of its own has no part in the sweep of the letters.
    if (sweep && own) emit(out, stretch.tok, { ...rules, through: [] });
    const swept = sweep && own ? { ...rules, under: [] } : rules;
    if (swept.under.length + swept.through.length === 0) continue;
    emitSwept(out, stretch.tok, sweep, [1, 0, 0, -1, originX, baseline], ctx, (to, tok) => {
      emit(to, tok, swept);
    });
  }

  // The tokens themselves, in that order.
  x = originX;
  for (const i of order) {
    const tok = line.tokens[i]!;
    if (tok.kind === 'image') emitImageToken(out, tok, x, baseline, ctx);
    else if (tok.kind === 'math') emitMathToken(out, tok, x, baseline, ctx);
    else if (tok.formCheckBox !== undefined) {
      // §17.16.5.20 — a form checkbox, drawn in its run's colour, not shown.
      const frame = [1, 0, 0, -1, x, baseline - (tok.risePt ?? 0)] as const;
      const colour = tok.resolvedRun.colorHex;
      for (const shape of formCheckBoxShapes(tok.formCheckBox, tok.widthPt, colour, frame)) {
        ctx.shape(out, shape);
      }
    } else {
      const at = x;
      emitSwept(out, tok, sweeps.get(tok), [1, 0, 0, -1, originX, baseline], ctx, (to, letters) => {
        emitTextToken(to, letters, at, baseline, ctx);
      });
    }
    x += advance(tok);
  }

  // The words themselves, unseen, over the glyphs that draw them: outlines
  // are pictures of text, and a page of them can be neither searched nor
  // selected nor read aloud. One element a line, its characters in reading
  // order, stretched to the line's width so a selection lands on the glyphs —
  // the way a PDF viewer lays its text over a page it has drawn.
  const words = line.tokens.map((t) => (t.kind === 'text' ? t.text : '')).join('');
  if (words.trim().length > 0) {
    out.push(
      `<text x="${fmt(originX)}" y="${fmt(baseline)}" font-size="${fmt(line.maxFontSizePt || 12)}" ` +
        `textLength="${fmt(x - originX)}" lengthAdjust="spacingAndGlyphs" fill-opacity="0" ` +
        `xml:space="preserve">${escapeXml(words)}</text>`,
    );
  }
}

/**
 * A token's letters, as `draw` draws them — filled, where they have one, with
 * their line's sweep of colours (see {@link textSweeps}): laid over the box of
 * the line and seen through the letters, with the line round them over it. A
 * fill of their own would be laid in the space of each glyph.
 */
function emitSwept(
  out: Array<string>,
  tok: TextToken,
  sweep: TextSweep | undefined,
  placed: TextSweep['placed'],
  ctx: SvgLineCtx,
  draw: (out: Array<string>, tok: TextToken) => void,
): void {
  if (!sweep) {
    draw(out, tok);
    return;
  }
  const { charColorsHex: _own, ...plain } = tok;
  const { textOutline, textAlpha, ...run } = tok.resolvedRun;
  const letters: Array<string> = [];
  draw(letters, { ...plain, resolvedRun: { ...run, colorHex: 'FFFFFF' } });
  if (letters.length === 0) return;
  const id = `sweep${String(ctx.ids.n++)}`;
  const { gradient, box } = sweep;
  // Letters that reach past the box have the colour at its edge.
  const pad = tok.fontSizePt;
  const swept =
    `<defs>${gradientSvgDef(`${id}g`, gradient, box, sweep.placed)}` +
    `<mask id="${id}">${letters.join('')}</mask></defs>` +
    `<g mask="url(#${id})"${textAlpha !== undefined ? ` opacity="${fmt(textAlpha)}"` : ''}>` +
    `<rect transform="matrix(${placed.map(fmtEm).join(' ')})" ` +
    `x="${fmt(box.minX - pad)}" y="${fmt(box.minY - pad)}" ` +
    `width="${fmt(box.maxX - box.minX + 2 * pad)}" ` +
    `height="${fmt(box.maxY - box.minY + 2 * pad)}" fill="url(#${id}g)"/></g>`;
  out.push(swept);
  if (textOutline) draw(out, { ...tok, resolvedRun: { ...tok.resolvedRun, textAlpha: 0 } });
}

/** One run's glyphs from `x` along the baseline. */
function emitTextToken(
  out: Array<string>,
  tok: TextToken,
  x: number,
  baseline: number,
  ctx: SvgLineCtx,
): void {
  if (tok.text.length === 0) return;
  const size = tok.fontSizePt;
  // ISO 32000-1 §9.3.6 — the faked bold (a stroke a thirtieth of the em wide,
  // in the text's colour) and §21.1.2.3.9's outline (one of its own).
  const outline = tok.resolvedRun.textOutline;
  const strokeWidth =
    outline !== undefined ? outline.widthPt : tok.synthetic?.bold === true ? size * 0.03 : 0;
  // A syllable a run boundary cut: each glyph in the colour of the first
  // character it stands for, where that is not the group's — and a faked
  // bold, which is the glyph's own weight, in that colour too.
  const isReversed = tok.bidiLevel % 2 === 1;
  const colours = isReversed ? tok.charColorsHex?.slice().reverse() : tok.charColorsHex;
  const sources = colours ? tok.font.measure.glyphSources(shownText(tok)) : undefined;
  const paint = (hex: string | undefined): string =>
    hex === undefined || hex === tok.resolvedRun.colorHex
      ? ''
      : ` fill="#${hex}"${strokeWidth > 0 && outline === undefined ? ` stroke="#${hex}"` : ''}`;
  const uses: Array<string> = [];
  const { matrix, glyphs } = flatGlyphs(tok, x, baseline);
  for (const { gid, x: gx, y: gy, index } of glyphs) {
    const id = ctx.glyphs.use(tok.font, gid);
    if (id === undefined) {
      emitAsText(out, tok, x, baseline);
      return;
    }
    if (id === null) continue;
    const fill = paint(sources ? colours?.[sources[index]!] : undefined);
    uses.push(
      `<use href="#${id}"${gx !== 0 ? ` x="${fmtEm(gx)}"` : ''}${gy !== 0 ? ` y="${fmtEm(gy)}"` : ''}${fill}/>`,
    );
  }
  if (uses.length === 0) return;
  const stroke =
    strokeWidth > 0
      ? ` stroke="#${outline?.colorHex ?? tok.resolvedRun.colorHex}" stroke-width="${fmtEm(strokeWidth / size)}"`
      : '';
  const group =
    `<g transform="matrix(${matrix.map((n, i) => (i < 4 ? fmtEm(n) : fmt(n))).join(' ')})"${fillOf(tok)}${stroke}>` +
    `${uses.join('')}</g>`;
  out.push(group);
}

/** A run of a face whose outlines cannot be read: its characters, for the viewer's fonts to set. */
function emitAsText(out: Array<string>, tok: TextToken, x: number, baseline: number): void {
  if (tok.text.trim().length === 0) return;
  out.push(
    `<text x="${fmt(x)}" y="${fmt(baseline - (tok.risePt ?? 0))}" font-family="sans-serif" ` +
      `font-size="${fmt(tok.fontSizePt)}" fill="#${tok.resolvedRun.colorHex}">${escapeXml(tok.text)}</text>`,
  );
}

/** The lines under and through a stretch of letters, where the PDF emitter draws them. */
function emitRules(
  out: Array<string>,
  line: Line,
  { tok, x, widthPt: w, from }: RuledStretch,
  { under, through }: ReturnType<typeof letterRules>,
  baseline: number,
): void {
  const run = tok.resolvedRun;
  const seen = ruleAlphas(run);
  const opacity = (alpha: number): string => (alpha < 1 ? ` opacity="${fmt(alpha)}"` : '');
  const box = (rule: LetterRule, paint: string): void => {
    if (rule.dash === undefined && rule.wave === undefined) {
      out.push(
        `<rect x="${fmt(x)}" y="${fmt(baseline + rule.topPt)}" width="${fmt(w)}" ` +
          `height="${fmt(rule.depthPt)}" ${paint}/>`,
      );
      return;
    }
    const d = ruleOutlines(rule, x, w)
      .map(
        (corners) => `M${corners.map(([cx, cy]) => `${fmt(cx)} ${fmt(baseline + cy)}`).join('L')}Z`,
      )
      .join('');
    if (d) out.push(`<path d="${d}" ${paint}/>`);
  };
  // The line round the letters goes round their lines too, in a drawing.
  const outline = line.ruledAsDrawing === true ? run.textOutline : undefined;
  if (under.length > 0 && seen.under > 0) {
    // §17.3.2.40 — the rule carries its own colour when the run gives one;
    // §17.18.99 — a heavy style is twice the weight, a double is two rules.
    const style = run.underline;
    const hex = run.underlineColorHex ?? run.colorHex;
    const word = line.wordUnderlines === true && line.ruledAsDrawing !== true;
    const { topPt, depthPt: t } = under[0]!;
    const top = baseline + topPt;
    const dashed = word
      ? wordUnderlineDash(style)
      : line.ruledAsDrawing === true
        ? undefined
        : underlineDash(style, t);
    if (word && isWavyUnderline(style)) {
      const d = underlineWaveHalves(from, x, x + w, top, flatRuleDepth(tok.fontSizePt), style)
        .map(
          ([sx, sy, ax, ay, bx, by, ex, ey]) =>
            `M${fmt(sx)} ${fmt(sy)}C${fmt(ax)} ${fmt(ay)} ${fmt(bx)} ${fmt(by)} ${fmt(ex)} ${fmt(ey)}`,
        )
        .join('');
      if (d) {
        out.push(
          `<path d="${d}" fill="none" stroke="#${hex}" stroke-width="${style === 'wavyHeavy' ? '0.96' : '0.24'}"${opacity(seen.under)}/>`,
        );
      }
    } else if (dashed) {
      const period = dashed.reduce((sum, n) => sum + n, 0);
      const phase = word ? (x - from) % period : 0;
      out.push(
        `<line x1="${fmt(x)}" y1="${fmt(top + t / 2)}" x2="${fmt(x + w)}" y2="${fmt(top + t / 2)}" ` +
          `stroke="#${hex}" stroke-width="${fmt(t)}" stroke-dasharray="${dashed.map(fmt).join(' ')}"` +
          `${phase > 0 ? ` stroke-dashoffset="${fmt(phase)}"` : ''}${opacity(seen.under)}/>`,
      );
    } else {
      for (const rule of under) box(rule, `fill="#${hex}"${opacity(seen.under)}`);
    }
  }
  // Through the letters, raised or lowered as they are.
  if (seen.through > 0) {
    for (const rule of through) box(rule, `fill="#${run.colorHex}"${opacity(seen.through)}`);
  }
  if (!outline) return;
  const drawn =
    `fill="none" stroke="#${outline.colorHex}" stroke-width="${fmt(outline.widthPt)}" ` +
    'stroke-linejoin="round"';
  for (const rule of [...under, ...through]) box(rule, drawn);
}

/**
 * An inline picture standing on the baseline, its bottom edge on it — or a
 * metafile, which draws itself from that corner in a frame of its own (y up).
 */
function emitImageToken(
  out: Array<string>,
  tok: ImageToken,
  x: number,
  baseline: number,
  ctx: SvgLineCtx,
): void {
  const b = tok.drawBox;
  const left = x + (b?.dxPt ?? 0);
  // The box's bottom edge: the baseline, raised by the box's own offset.
  const bottom = baseline - (b?.dyPt ?? 0);
  const width = b?.widthPt ?? tok.widthPt;
  const height = b?.heightPt ?? tok.heightPt;
  const meta = tok.metafile;
  if (meta) {
    // The metafile's frame is y-up from the box's bottom-left corner.
    for (const item of metafileItems(meta)) {
      if ('image' in item) {
        const { image } = item;
        if (image.resourceName === '') continue;
        ctx.image(out, {
          resourceName: image.resourceName,
          x: left + image.x,
          y: bottom - image.y - image.height,
          width: image.width,
          height: image.height,
          ...(image.rotationDeg !== undefined ? { rotationDeg: image.rotationDeg } : {}),
          ...(image.wash ? { wash: image.wash } : {}),
          ...(image.duotone ? { duotone: image.duotone } : {}),
        });
      } else if ('shape' in item) {
        ctx.shape(out, { ...item.shape, transform: [1, 0, 0, -1, left, bottom] });
      } else {
        const { line, x: dx, y: dy, rotationDeg } = item.text;
        emitSvgLine(
          out,
          {
            type: 'line',
            line,
            originX: pt(left + dx),
            baselineY: pt(bottom - dy),
            ...(rotationDeg ? { rotationDeg } : {}),
          },
          ctx,
        );
      }
    }
    return;
  }
  if (!tok.imageResourceName) return;
  // §20.1.8.45 — the shadow it casts, under it.
  if (tok.shadow) {
    const box = { x: left, y: bottom - height, width, height };
    const id = `shadow${String(ctx.ids.n++)}`;
    out.push(shadowSvg(pictureShadow(tok.shadow, box, tok), id, fmt));
  }
  ctx.image(out, {
    resourceName: tok.imageResourceName,
    x: left,
    y: bottom - height,
    width,
    height,
    ...(tok.crop ? { crop: tok.crop } : {}),
    ...(tok.rotationDeg !== undefined ? { rotationDeg: tok.rotationDeg } : {}),
    ...(tok.flipH === true ? { flipH: true } : {}),
    ...(tok.flipV === true ? { flipV: true } : {}),
    ...(tok.wash ? { wash: tok.wash } : {}),
    ...(tok.duotone ? { duotone: tok.duotone } : {}),
    ...(tok.alpha !== undefined ? { alpha: tok.alpha } : {}),
  });
  // §20.1.2.2.24 — the picture's own frame.
  const frame = tok.outline;
  if (frame) {
    out.push(
      `<rect x="${fmt(left)}" y="${fmt(bottom - height)}" width="${fmt(width)}" height="${fmt(height)}" ` +
        `fill="none" stroke="#${frame.colorHex}" stroke-width="${fmt(frame.widthPt)}"/>`,
    );
  }
}

/** An inline formula: its glyphs, rules and paths, placed from its origin on the baseline (y up). */
function emitMathToken(
  out: Array<string>,
  tok: MathToken,
  x: number,
  baseline: number,
  ctx: SvgLineCtx,
): void {
  for (const it of tok.items) {
    if (it.kind === 'glyph') {
      const run = it.font.measure.glyphRun(it.text);
      const upem = it.font.parsed.unitsPerEm;
      const uses: Array<string> = [];
      let pen = 0;
      for (let g = 0; g < run.gids.length; g++) {
        const id = ctx.glyphs.use(it.font, run.gids[g]!);
        if (id) uses.push(`<use href="#${id}"${pen !== 0 ? ` x="${fmtEm(pen)}"` : ''}/>`);
        pen += (run.advances[g] ?? 0) / upem;
      }
      if (uses.length > 0) {
        out.push(
          `<g transform="matrix(${fmt(it.sizePt)} 0 0 ${fmt(-it.sizePt)} ` +
            `${fmt(x + it.x)} ${fmt(baseline - it.y)})" fill="#${tok.colorHex}">${uses.join('')}</g>`,
        );
      }
    } else if (it.kind === 'rule') {
      out.push(
        `<rect x="${fmt(x + it.x)}" y="${fmt(baseline - it.y - it.h)}" width="${fmt(it.w)}" ` +
          `height="${fmt(it.h)}" fill="#${tok.colorHex}"/>`,
      );
    } else {
      ctx.shape(out, {
        paths: [{ segments: it.segments }],
        ...(it.fill === true ? { fillColorHex: tok.colorHex } : {}),
        ...(it.strokeWidthPt !== undefined
          ? { stroke: { colorHex: tok.colorHex, widthPt: it.strokeWidthPt } }
          : {}),
        transform: [1, 0, 0, -1, x, baseline],
      });
    }
  }
}

/**
 * §20.1.9.10 — WordArt: every glyph at its own point on the warp's curve, each
 * with its own matrix. The token's glyphs are rescaled to the width it was
 * measured at, as the PDF does, so the block still ends where the layout said.
 */
function emitWarped(out: Array<string>, item: TextLineItem, ctx: SvgLineCtx): void {
  const sweeps = textSweeps(item);
  let cursor: number = item.originX;
  for (const tok of item.line.tokens) {
    if (tok.kind === 'text' && !tok.isSpace) {
      const at = cursor;
      const sweep = sweeps.get(tok);
      emitSwept(out, tok, sweep, sweep?.placed ?? [1, 0, 0, 1, 0, 0], ctx, (to, letters) => {
        emitWarpedToken(to, letters, item, at, ctx);
      });
    }
    cursor += tok.widthPt;
  }
}

/** One token of a warped line, which begins `cursor` along it. */
function emitWarpedToken(
  out: Array<string>,
  tok: TextToken,
  item: TextLineItem,
  cursor: number,
  ctx: SvgLineCtx,
): void {
  const { textOutline } = tok.resolvedRun;
  const show = ({ matrix: m, glyphs }: GlyphGroup, hex?: string): void => {
    const fill = fillOf(tok, hex);
    if (textOutline) {
      // The line round the letters is as wide as it is stated, however far they
      // are stretched (ISO 32000-1 §9.3.6 has it in the page's units), so it is
      // drawn round them as they stand on the page.
      const [a, b, c, d, e, f] = m;
      const path = glyphs.flatMap(({ gid, x }) =>
        glyphOutline(tok.font, gid).map((seg) =>
          placedSegment(seg, [a, b, c, d, e + x * a, f + x * b]),
        ),
      );
      if (path.length === 0) return;
      const width = fmt(textOutline.widthPt);
      out.push(
        `<path d="${svgPathData(path, fmt)}"${fill} ` +
          `stroke="#${textOutline.colorHex}" stroke-width="${width}"/>`,
      );
      return;
    }
    const uses = glyphs.flatMap(({ gid, x }) => {
      const id = ctx.glyphs.use(tok.font, gid);
      return id ? [`<use href="#${id}"${x !== 0 ? ` x="${fmtEm(x)}"` : ''}/>`] : [];
    });
    if (uses.length === 0) return;
    out.push(`<g transform="matrix(${m.map(fmt).join(' ')})"${fill}>${uses.join('')}</g>`);
  };
  // A syllable a run boundary cut: each glyph in its first character's colour.
  const colours = tok.font.measure.clustered(tok.text) ? tok.charColorsHex : undefined;
  const sources = colours ? tok.font.measure.glyphSources(tok.text) : undefined;
  for (const group of warpedGlyphs(tok, item, cursor)) {
    show(group, sources ? colours?.[sources[group.glyphs[0]!.index]!] : undefined);
  }
}

/** How a token's letters are filled: in a colour, one the page shows through, or not at all. */
function fillOf(tok: TextToken, hex = tok.resolvedRun.colorHex): string {
  const alpha = tok.resolvedRun.textAlpha ?? 1;
  if (alpha <= 0) return ' fill="none"';
  return ` fill="#${hex}"${alpha < 1 ? ` fill-opacity="${String(Math.round(alpha * 1000) / 1000)}"` : ''}`;
}

export function escapeXml(s: string): string {
  return s
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;');
}

/** A page coordinate, to the hundredth of a point. */
export function fmt(n: number): string {
  const r = Math.round(n * 100) / 100;
  return Object.is(r, -0) ? '0' : String(r);
}

/** A coordinate in a one-unit em, to a ten-thousandth of it. */
function fmtEm(n: number): string {
  const r = Math.round(n * 10000) / 10000;
  return Object.is(r, -0) ? '0' : String(r);
}

/** A part of the page, turned about its own middle where it says so, as a rectangle. */
export function windowSvg(w: NonNullable<TextLineItem['clip']>): string {
  const turn =
    w.turnDeg !== undefined
      ? ` transform="rotate(${fmt(-w.turnDeg)} ${fmt(w.x + w.width / 2)} ${fmt(w.y + w.height / 2)})"`
      : '';
  return `<rect x="${fmt(w.x)}" y="${fmt(w.y)}" width="${fmt(w.width)}" height="${fmt(w.height)}"${turn}/>`;
}
