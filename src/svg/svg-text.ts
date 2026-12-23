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
  MathToken,
  TextLineItem,
  TextToken,
} from '@/layout/page-doc';
import type { ImageCrop } from '@/core/document-model';
import type { VectorShape } from '@/core/vector';
import type { PathSeg } from '@/pdf-reader/content';
import type { OutlineSource } from '@/pdf-reader/glyf-outline';
import type { TextSweep } from '@/layout/text-sweep';
import type { PictureColors } from '@/core/drawingml/picture-colors';
import { pt } from '@/core/ir';
import { reverseByCodePoint } from '@/core/bidi';
import { formatControlGlyphs } from '@/core/font';
import { gradientSvgDef, pictureShadow } from '@/core/drawingml/shape-render';
import { shadowSvg } from '@/core/drawingml/shadow-svg';
import { warpDrop, warpGlyphRun, warpLetters } from '@/core/drawingml/text-warp';
import { sanitizeHref } from '@/core/links';
import { svgPathData } from '@/core/vector';
import { formCheckBoxShapes } from '@/layout/form-check-box';
import { metafileItems, tokenStretch } from '@/layout/page-doc';
import {
  computeJustifyExtra,
  italicShear,
  lineReorders,
  lineVisualOrder,
} from '@/layout/line-paint';
import { textSweeps } from '@/layout/text-sweep';
import { cffOutlineSource, openTypeCff } from '@/pdf-reader/cff-outline';
import { outlineSource } from '@/pdf-reader/glyf-outline';
import { runBackgroundHex } from '@/core/style-cascade';
import {
  isHeavyUnderline,
  isWavyUnderline,
  ruleAlphas,
  underlineDash,
  underlineWaveHalves,
  wordPlainUnderline,
  wordUnderlineDash,
} from '@/core/underline-pattern';

/** The colour of a comment range's highlight — the PDF emitter's. */
const HIGHLIGHT_HEX = 'fff3a3';

/** The glyph outlines of a page's faces, each defined once and used by id. */
export class SvgGlyphs {
  // By the font's bytes: a face drawn from another's program (Word's own bold
  // of it, its boxes, a squeeze of it) draws the same outlines, defined once.
  private readonly sources = new Map<Uint8Array, OutlineSource | null>();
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
    const source = this.sourceOf(font);
    if (!source) return undefined;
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
    const path = this.outline(font, gid);
    if (path.length === 0) {
      this.ids.set(key, null);
      return null;
    }
    this.defs.push(`<path id="${key}" d="${svgPathData(path, fmtEm)}"/>`);
    this.ids.set(key, key);
    return key;
  }

  /**
   * The outline of glyph `gid` of `font` in a one-unit em, y up: empty for a
   * glyph with no ink.
   */
  outline(font: FontResource, gid: number): ReadonlyArray<PathSeg> {
    // A glyph the face keeps only to show a format control (a ZWNJ's bar, a
    // ZWJ's crossed one) draws nothing, as the PDF's subset leaves it.
    if (formatControlGlyphs(font.parsed).has(gid)) return [];
    const path = this.sourceOf(font)?.path(gid) ?? [];
    const shift = (font.parsed.glyphShifts?.get(gid) ?? 0) / font.parsed.unitsPerEm;
    return shift === 0 ? path : path.map((seg) => placedSegment(seg, [1, 0, 0, 1, shift, 0]));
  }

  /** The `<defs>` holding every glyph used, or nothing when none was. */
  defsXml(): string {
    return this.defs.length > 0 ? `<defs>${this.defs.join('')}</defs>` : '';
  }

  private sourceOf(font: FontResource): OutlineSource | undefined {
    const raw = font.parsed.raw;
    let source = this.sources.get(raw);
    if (source === undefined) {
      const cff = font.parsed.tables.has('CFF ') ? openTypeCff(raw) : undefined;
      source = (cff ? cffOutlineSource(cff) : outlineSource(raw)) ?? null;
      this.sources.set(raw, source);
    }
    return source ?? undefined;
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
  const lineFs = line.maxFontSizePt || 12;
  const boxAscent = Math.max(lineFs, line.mathAscentPt ?? 0);
  const boxDescent = Math.max(lineFs * 0.2, line.mathDescentPt ?? 0);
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
          `<rect x="${fmt(x)}" y="${fmt(baseline - boxAscent)}" width="${fmt(w)}" ` +
            `height="${fmt(boxAscent + boxDescent)}" fill="#${hex}"/>`,
        );
      }
    }
    x += w;
  }

  // §17.3.2.40 `w:u` / §17.3.2.9 `w:strike` — the rules, drawn before the
  // glyphs as the PDF draws them.
  // Word starts each underlined run's pattern again (Line.wordUnderlines).
  x = originX;
  let stretchX = originX;
  let stretchStyle: string | undefined;
  for (const tok of drawn) {
    const w = advance(tok);
    const ruled = tok.kind === 'text' ? tok.resolvedRun.underline : 'none';
    if (ruled === 'none') stretchStyle = undefined;
    else if (ruled !== stretchStyle) {
      stretchStyle = ruled;
      stretchX = x;
    }
    if (tok.kind === 'text' && (tok.resolvedRun.underline !== 'none' || tok.resolvedRun.strike)) {
      emitDecoration(out, tok, x, w, baseline, line.wordUnderlines === true ? stretchX : undefined);
    }
    x += w;
  }

  // The tokens themselves, in that order.
  const sweeps = textSweeps(item);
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
      `<text x="${fmt(originX)}" y="${fmt(baseline)}" font-size="${fmt(lineFs)}" ` +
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
  const { charColorsHex: _own, href, ...plain } = tok;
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
  const safe = href !== undefined ? sanitizeHref(href) : undefined;
  out.push(safe !== undefined ? `<a href="${escapeXml(safe)}">${swept}</a>` : swept);
  if (textOutline) draw(out, { ...tok, resolvedRun: { ...tok.resolvedRun, textAlpha: 0 } });
}

/**
 * One run's glyphs from `x` along the baseline: the shaped glyphs of its text
 * (reversed for a right-to-left run, as the PDF shows it), each at the advance
 * the shaper gave it plus the run's letter spacing.
 */
function emitTextToken(
  out: Array<string>,
  tok: TextToken,
  x: number,
  baseline: number,
  ctx: SvgLineCtx,
): void {
  if (tok.text.length === 0) return;
  const size = tok.fontSizePt;
  // §9.3.3's horizontal scaling: a condensed face drawn from a regular one, and
  // a run the document sets narrower than its face (§17.3.2.43).
  const scale = tokenStretch(tok);
  const slant = italicShear(tok.synthetic);
  const rise = tok.risePt ?? 0;
  const reversed = tok.bidiLevel % 2 === 1;
  const text = reversed ? reverseByCodePoint(tok.text) : tok.text;
  // A right-to-left word is shaped as written and drawn from its end, as the
  // PDF draws it (see `showTextRtl`).
  const run =
    reversed && !tok.font.measure.clustered(text)
      ? tok.font.measure.glyphRunRtl(tok.text)
      : tok.font.measure.glyphRun(text);
  const upem = tok.font.parsed.unitsPerEm;
  const spacingEm = (tok.resolvedRun.letterSpacingPt ?? 0) / (size * scale);
  // ISO 32000-1 §9.3.6 — the faked bold (a stroke a thirtieth of the em wide,
  // in the text's colour) and §21.1.2.3.9's outline (one of its own).
  const outline = tok.resolvedRun.textOutline;
  const strokeWidth =
    outline !== undefined ? outline.widthPt : tok.synthetic?.bold === true ? size * 0.03 : 0;
  // A syllable a run boundary cut: each glyph in the colour of the first
  // character it stands for, where that is not the group's — and a faked
  // bold, which is the glyph's own weight, in that colour too.
  const colours = reversed ? tok.charColorsHex?.slice().reverse() : tok.charColorsHex;
  const sources = colours ? tok.font.measure.glyphSources(text) : undefined;
  const paint = (hex: string | undefined): string =>
    hex === undefined || hex === tok.resolvedRun.colorHex
      ? ''
      : ` fill="#${hex}"${strokeWidth > 0 && outline === undefined ? ` stroke="#${hex}"` : ''}`;
  const uses: Array<string> = [];
  let pen = 0;
  for (let g = 0; g < run.gids.length; g++) {
    const id = ctx.glyphs.use(tok.font, run.gids[g]!);
    if (id === undefined) {
      emitAsText(out, tok, x, baseline);
      return;
    }
    // A mark the shaper set by its anchor stands off the pen, and off the
    // baseline (the em is y-up inside the group).
    const gx = pen + (run.xOffsets?.[g] ?? 0) / upem;
    const gy = (run.yOffsets?.[g] ?? 0) / upem;
    if (id !== null) {
      const fill = paint(sources ? colours?.[sources[g]!] : undefined);
      uses.push(
        `<use href="#${id}"${gx !== 0 ? ` x="${fmtEm(gx)}"` : ''}${gy !== 0 ? ` y="${fmtEm(gy)}"` : ''}${fill}/>`,
      );
    }
    // Spacing goes after each cluster of the scripts of India, not each glyph.
    const spaced = run.clusterEnds ? run.clusterEnds[g] === true : true;
    pen += (run.advances[g] ?? 0) / upem + (spaced ? spacingEm : 0);
  }
  if (uses.length === 0) return;
  const stroke =
    strokeWidth > 0
      ? ` stroke="#${outline?.colorHex ?? tok.resolvedRun.colorHex}" stroke-width="${fmtEm(strokeWidth / size)}"`
      : '';
  // The PDF's text matrix in the page's y-down frame: the em scaled to the
  // size (and condensed), y flipped, leaned for a faked italic, set on the
  // baseline lifted by the run's rise.
  const group =
    `<g transform="matrix(${fmt(size * scale)} 0 ${fmt(slant * size)} ${fmt(-size)} ` +
    `${fmt(x)} ${fmt(baseline - rise)})"${fillOf(tok)}${stroke}>` +
    `${uses.join('')}</g>`;
  const href = tok.href !== undefined ? sanitizeHref(tok.href) : undefined;
  out.push(href !== undefined ? `<a href="${escapeXml(href)}">${group}</a>` : group);
}

/** A run of a face whose outlines cannot be read: its characters, for the viewer's fonts to set. */
function emitAsText(out: Array<string>, tok: TextToken, x: number, baseline: number): void {
  if (tok.text.trim().length === 0) return;
  out.push(
    `<text x="${fmt(x)}" y="${fmt(baseline - (tok.risePt ?? 0))}" font-family="sans-serif" ` +
      `font-size="${fmt(tok.fontSizePt)}" fill="#${tok.resolvedRun.colorHex}">${escapeXml(tok.text)}</text>`,
  );
}

/**
 * A run's underline and strikethrough, where the PDF emitter draws them.
 * `wordFrom` is where the underlined stretch the token continues began, on a
 * line whose underlines are drawn as Word draws them (Line.wordUnderlines).
 */
function emitDecoration(
  out: Array<string>,
  tok: TextToken,
  x: number,
  w: number,
  baseline: number,
  wordFrom?: number,
): void {
  const size = tok.fontSizePt;
  const thickness = Math.max(0.4, size * 0.06);
  const style = tok.resolvedRun.underline;
  const seen = ruleAlphas(tok.resolvedRun);
  const opacity = (alpha: number): string => (alpha < 1 ? ` opacity="${fmt(alpha)}"` : '');
  // §17.18.99 `words` rules the words and leaves the spaces bare.
  if (style !== 'none' && seen.under > 0 && !(style === 'words' && tok.isSpace)) {
    // §17.3.2.40 — the rule carries its own colour when the run gives one;
    // §17.18.99 — a heavy style is twice the weight, a double is two rules.
    const hex = tok.resolvedRun.underlineColorHex ?? tok.resolvedRun.colorHex;
    // Word sets a plain rule where the face's post table says.
    const plain =
      wordFrom !== undefined ? wordPlainUnderline(style, tok.font.parsed, size) : undefined;
    const t = plain?.depthPt ?? (isHeavyUnderline(style) ? thickness * 2 : thickness);
    const top = baseline + (plain?.dropPt ?? size * 0.12);
    const dashed = wordFrom !== undefined ? wordUnderlineDash(style) : underlineDash(style, t);
    if (wordFrom !== undefined && isWavyUnderline(style)) {
      const d = underlineWaveHalves(wordFrom, x, x + w, top, thickness, style)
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
      const phase = wordFrom !== undefined ? (x - wordFrom) % period : 0;
      out.push(
        `<line x1="${fmt(x)}" y1="${fmt(top + t / 2)}" x2="${fmt(x + w)}" y2="${fmt(top + t / 2)}" ` +
          `stroke="#${hex}" stroke-width="${fmt(t)}" stroke-dasharray="${dashed.map(fmt).join(' ')}"` +
          `${phase > 0 ? ` stroke-dashoffset="${fmt(phase)}"` : ''}${opacity(seen.under)}/>`,
      );
    } else {
      out.push(
        `<rect x="${fmt(x)}" y="${fmt(top)}" width="${fmt(w)}" height="${fmt(t)}" fill="#${hex}"${opacity(seen.under)}/>`,
      );
      if (style === 'double') {
        out.push(
          `<rect x="${fmt(x)}" y="${fmt(top + t * 2)}" width="${fmt(w)}" height="${fmt(t)}" fill="#${hex}"${opacity(seen.under)}/>`,
        );
      }
    }
  }
  if (tok.resolvedRun.strike && seen.through > 0) {
    // Through the letters, raised or lowered as they are.
    const middle = baseline - (tok.risePt ?? 0) - size * 0.26;
    out.push(
      `<rect x="${fmt(x)}" y="${fmt(middle - thickness)}" width="${fmt(w)}" ` +
        `height="${fmt(thickness)}" fill="#${tok.resolvedRun.colorHex}"${opacity(seen.through)}/>`,
    );
  }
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

/** A glyph of a letter set on a warp's curve, and how far along the letter it stands, in ems. */
interface WarpedGlyph {
  readonly gid: number;
  readonly pen: number;
}

/** One token of a warped line, which begins `cursor` along it. */
function emitWarpedToken(
  out: Array<string>,
  tok: TextToken,
  item: TextLineItem,
  cursor: number,
  ctx: SvgLineCtx,
): void {
  const warp = item.warp!;
  const size = tok.fontSizePt;
  const baseline = item.baselineY + warpDrop(warp, tok.font.parsed, size);
  const { textOutline } = tok.resolvedRun;
  // The warp's matrix maps the glyph's text space (y up) into the page's
  // top-left frame; the em is the size.
  const show = (m: Matrix, glyphs: ReadonlyArray<WarpedGlyph>, hex?: string): void => {
    const [a, b, c, d] = [m[0] * size, m[1] * size, m[2] * size, m[3] * size];
    const fill = fillOf(tok, hex);
    if (textOutline) {
      // The line round the letters is as wide as it is stated, however far they
      // are stretched (ISO 32000-1 §9.3.6 has it in the page's units), so it is
      // drawn round them as they stand on the page.
      const path = glyphs.flatMap(({ gid, pen }) =>
        ctx.glyphs
          .outline(tok.font, gid)
          .map((seg) => placedSegment(seg, [a, b, c, d, m[4] + pen * a, m[5] + pen * b])),
      );
      if (path.length === 0) return;
      const width = fmt(textOutline.widthPt);
      out.push(
        `<path d="${svgPathData(path, fmt)}"${fill} ` +
          `stroke="#${textOutline.colorHex}" stroke-width="${width}"/>`,
      );
      return;
    }
    const uses = glyphs.flatMap(({ gid, pen }) => {
      const id = ctx.glyphs.use(tok.font, gid);
      return id ? [`<use href="#${id}"${pen !== 0 ? ` x="${fmtEm(pen)}"` : ''}/>`] : [];
    });
    if (uses.length === 0) return;
    const matrix = [a, b, c, d, m[4], m[5]].map(fmt).join(' ');
    out.push(`<g transform="matrix(${matrix})"${fill}>${uses.join('')}</g>`);
  };
  // The scripts of India go onto the curve as the shaper set them, glyph by
  // glyph in its order, a mark lifted off the baseline in its own matrix.
  if (tok.font.measure.clustered(tok.text)) {
    const glyphs = warpGlyphRun(
      warp,
      tok.font.measure.glyphRun(tok.text),
      cursor,
      tok.widthPt,
      size / tok.font.parsed.unitsPerEm,
      baseline,
    );
    // A syllable a run boundary cut: each glyph in its first character's colour.
    const colours = tok.charColorsHex;
    const sources = colours ? tok.font.measure.glyphSources(tok.text) : undefined;
    for (const g of glyphs) {
      const hex = sources ? colours?.[sources[g.index]!] : undefined;
      show(g.matrix, [{ gid: g.gid, pen: 0 }], hex);
    }
    return;
  }
  const chars = [...tok.text];
  const raw = chars.map((c) => tok.font.measure.textWidthPt(c, size));
  const stretch = tokenStretch(tok);
  const places = warpLetters(warp, raw, stretch, cursor, tok.widthPt, baseline);
  for (let i = 0; i < chars.length; i++) {
    const m = places[i];
    if (!m) continue;
    const run = tok.font.measure.glyphRun(chars[i]!);
    const upem = tok.font.parsed.unitsPerEm;
    let pen = 0;
    const glyphs = run.gids.map((gid, g): WarpedGlyph => {
      const at = pen;
      pen += (run.advances[g] ?? 0) / upem;
      return { gid, pen: at };
    });
    const [a, b, ...rest] = m;
    show([a * stretch, b * stretch, ...rest], glyphs);
  }
}

/** How a token's letters are filled: in a colour, one the page shows through, or not at all. */
function fillOf(tok: TextToken, hex = tok.resolvedRun.colorHex): string {
  const alpha = tok.resolvedRun.textAlpha ?? 1;
  if (alpha <= 0) return ' fill="none"';
  return ` fill="#${hex}"${alpha < 1 ? ` fill-opacity="${String(Math.round(alpha * 1000) / 1000)}"` : ''}`;
}

function escapeXml(s: string): string {
  return s
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;');
}

/** A page coordinate, to the hundredth of a point. */
function fmt(n: number): string {
  const r = Math.round(n * 100) / 100;
  return Object.is(r, -0) ? '0' : String(r);
}

type Matrix = readonly [number, number, number, number, number, number];

/** A path segment where a matrix takes it. */
function placedSegment(seg: PathSeg, [a, b, c, d, e, f]: Matrix): PathSeg {
  if (seg.op === 'close') return seg;
  const at = (x: number, y: number) => ({ x: a * x + c * y + e, y: b * x + d * y + f });
  if (seg.op !== 'cubic') return { ...seg, ...at(seg.x, seg.y) };
  const [one, two] = [at(seg.x1, seg.y1), at(seg.x2, seg.y2)];
  return { ...seg, ...at(seg.x, seg.y), x1: one.x, y1: one.y, x2: two.x, y2: two.y };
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
