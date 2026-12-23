// WordArt of the old kind: the text path of VML (§14.1.2.22 `v:textpath`) and of
// a binary document's shapes ([MS-ODRAW] §2.3.22, the geometry text). Both say
// the same things of it, and Word draws them alike.

import type { Pt } from '@/core/ir';
import type { RunProperties, ShapeFill, ShapeLine, ShapeTextBody } from '@/core/document-model';
import { followsPath, isTextWarp } from '@/core/drawingml/text-warp';
import { optComplex, optProperty } from '@/core/ole/office-art';
import { meanOfGradient } from '@/core/drawingml/office-shade';
import { pt } from '@/core/ir';

/** The words a text path draws, and how. */
export interface TextPath {
  readonly string: string;
  readonly fontFamily?: string;
  readonly bold: boolean;
  readonly italic: boolean;
  /** The ink of the letters fills the box, not the lines they stand on. */
  readonly trimmed: boolean;
  /** `o:spt`, [MS-ODRAW] MSOSPT: the shape type whose curve they follow. */
  readonly shapeType?: number;
  /** Where on its ellipse an arch, a circle or a button begins, in degrees; the type's own where not said. */
  readonly startDeg?: number;
}

/** What the letters are drawn in: the shape's own fill and outline. */
export interface TextPathPaint {
  readonly colorHex?: string;
  /** How opaque the fill is, `0..1`; 0 where the shape has none. */
  readonly alpha?: number;
  readonly line?: ShapeLine;
}

/**
 * What a text path's letters are drawn in: the shape's ground, a gradient's mean
 * colour and black for a picture, as VML's are (see `vmlWordArtBody`), and its line.
 *
 * @param fill The shape's ground.
 * @param line Its line, where it has one.
 * @returns The letters' paint.
 */
export function textPathPaint(fill: ShapeFill, line: ShapeLine | undefined): TextPathPaint {
  const colorHex =
    fill.kind === 'picture'
      ? '000000'
      : fill.gradient
        ? meanOfGradient(fill.gradient)
        : fill.colorHex;
  const alpha = fill.kind === 'none' ? 0 : fill.alpha;
  return {
    ...(colorHex ? { colorHex } : {}),
    ...(alpha !== undefined ? { alpha } : {}),
    ...(line ? { line } : {}),
  };
}

/**
 * A text path as DrawingML's WordArt. Its letters are stretched across and down
 * until they fill the box: Word for Mac draws "HEAD" 200 pt wide and 40 high in
 * a box of as much (our probe wart 1). Where the path is not trimmed, a
 * watermark's way, they fill what a text box's insets leave of it (wart 4 and 5,
 * wars 2 and 3). A line with nothing in it takes no room (wag 18 to 20).
 *
 * @param path   The words and their face.
 * @param paint  What they are drawn in.
 * @param width  The shape's width, for a size of the right order: the stretch
 *               decides how large the letters are drawn, but Word breaks a line
 *               of DrawingML's WordArt that is too long at the size it states,
 *               and only then stretches it (the copies of wart and wars).
 * @param height Its height, likewise.
 * @returns The text, or `undefined` when there are no words.
 */
export function textPathBody(
  path: TextPath,
  paint: TextPathPaint,
  width: Pt,
  height: Pt,
): ShapeTextBody | undefined {
  const lines = path.string.split(/\r\n|[\r\n]/u).filter((l) => l !== '');
  if (lines.length === 0) return undefined;
  // No letter of a text face is wider than 1.2 em by much, bold or not, and a
  // text box's default insets are 14.4 pt across.
  const longest = Math.max(1, ...lines.map((l) => [...l].length));
  const size = Math.min(height / lines.length, (width - 14.4) / (longest * 1.2));
  const { colorHex, alpha, line } = paint;
  const family = path.fontFamily;
  const properties: RunProperties = {
    fontSizePt: pt(Math.max(1, Math.floor(size * 2) / 2)),
    ...(family
      ? { fontFamily: { ascii: family, hAnsi: family, cs: family, eastAsia: family } }
      : {}),
    ...(path.bold ? { bold: true } : {}),
    ...(path.italic ? { italic: true } : {}),
    ...(colorHex ? { colorHex } : {}),
    ...(alpha !== undefined ? { textAlpha: alpha } : {}),
    ...(line?.colorHex !== undefined
      ? { textOutline: { colorHex: line.colorHex, widthPt: line.width ?? pt(0.75) } }
      : {}),
  };
  const none = { insetLeft: pt(0), insetRight: pt(0), insetTop: pt(0), insetBottom: pt(0) };
  return {
    content: lines.map((text) => ({
      kind: 'paragraph' as const,
      paragraph: {
        // The lines stand one under the other, with no space of a paragraph's.
        properties: {
          alignment: 'center' as const,
          spacingBefore: pt(0),
          spacingAfter: pt(0),
          spacingLine: pt(12),
          spacingLineRule: 'auto' as const,
        },
        runs: [{ text, properties }],
      },
    })),
    warp: warpOf(path),
    ...(path.trimmed ? none : {}),
  };
}

const PROP_GTEXT_STRING = 0x00c0; // a text path's words (gtextUNICODE)
const PROP_GTEXT_FONT = 0x00c5; // …and the face they are in
const PROP_GTEXT_BOOLS = 0x00ff; // its values below, each stated by a flag 16 bits up
const GTEXT_ON = 0x4000; // fGtext: the shape is a text path
const GTEXT_TRIMMED = 0x0200; // gtextFShrinkFit: its box is that of the letters' ink
const GTEXT_BOLD = 0x0020;
const GTEXT_ITALIC = 0x0010;

/**
 * [MS-ODRAW] §2.3.22 — the words of a binary shape that is a text path: WordArt,
 * and the watermark Word's own Design > Watermark puts in a header. One says so
 * by fGtext or by its shape type, whose default that is.
 *
 * @param shapeType The MSOSPT.
 * @param opt       The shape's FOPT body and property count, where it has one.
 * @returns The text path, or `undefined` for a shape that is none.
 */
export function readTextPath(
  shapeType: number,
  opt: { readonly data: Uint8Array; readonly count: number } | undefined,
): TextPath | undefined {
  if (!opt) return undefined;
  const bools = optProperty(opt.data, opt.count, PROP_GTEXT_BOOLS) ?? 0;
  const flag = (bit: number): boolean | undefined =>
    (bools & (bit << 16)) === 0 ? undefined : (bools & bit) !== 0;
  if (!(flag(GTEXT_ON) ?? isTextPathType(shapeType))) return undefined;
  const string = utf16Text(optComplex(opt.data, opt.count, PROP_GTEXT_STRING));
  if (string.trim() === '') return undefined;
  const fontFamily = utf16Text(optComplex(opt.data, opt.count, PROP_GTEXT_FONT));
  return {
    string,
    ...(fontFamily !== '' ? { fontFamily } : {}),
    bold: flag(GTEXT_BOLD) ?? false,
    italic: flag(GTEXT_ITALIC) ?? false,
    trimmed: flag(GTEXT_TRIMMED) ?? false,
    shapeType,
  };
}

/** A property's UTF-16 string, up to its NUL; empty where it has none. */
function utf16Text(blob: Uint8Array | undefined): string {
  let out = '';
  for (let i = 0; blob && i + 1 < blob.length; i += 2) {
    const unit = (blob[i] ?? 0) | ((blob[i + 1] ?? 0) << 8);
    if (unit === 0) break;
    out += String.fromCharCode(unit);
  }
  return out;
}

/** Whether a shape type is one of the text paths: `o:spt` 136 to 175. */
export function isTextPathType(shapeType: number): boolean {
  return shapeType >= 136 && shapeType <= 175;
}

/**
 * The curve a text path bends its words through: the shape types 136 to 175 are
 * DrawingML's text warps under other numbers. One that Ream has no curve for is
 * set flat, stretched to its box.
 *
 * An arch, a circle and a button have the words fill their path (`@fitpath`).
 * Word for Mac draws the bare path of one and none of its words (our probe
 * arcv15); they are set as PowerPoint sets such WordArt converted to DrawingML,
 * which is how LibreOffice draws these too.
 */
function warpOf({ shapeType, startDeg }: TextPath): NonNullable<ShapeTextBody['warp']> {
  const preset = shapeType !== undefined ? WARP_OF_SHAPE_TYPE.get(shapeType) : undefined;
  if (preset === undefined || !isTextWarp(preset)) return { preset: 'textPlain' };
  if (!followsPath(preset)) return { preset };
  return {
    preset,
    ...(startDeg !== undefined ? { adjust: Math.round(startDeg * 60000) } : {}),
    fillsPath: true,
  };
}

const WARP_OF_SHAPE_TYPE: ReadonlyMap<number, string> = new Map([
  [136, 'textPlain'],
  [137, 'textStop'],
  [138, 'textTriangle'],
  [139, 'textTriangleInverted'],
  [140, 'textChevron'],
  [141, 'textChevronInverted'],
  [142, 'textRingInside'],
  [143, 'textRingOutside'],
  [144, 'textArchUp'],
  [145, 'textArchDown'],
  [146, 'textCircle'],
  [147, 'textButton'],
  [152, 'textCurveUp'],
  [153, 'textCurveDown'],
  [154, 'textCascadeUp'],
  [155, 'textCascadeDown'],
  [156, 'textWave1'],
  [157, 'textWave2'],
  [158, 'textDoubleWave1'],
  [159, 'textWave4'],
  [160, 'textInflate'],
  [161, 'textDeflate'],
  [162, 'textInflateBottom'],
  [163, 'textDeflateBottom'],
  [164, 'textInflateTop'],
  [165, 'textDeflateTop'],
  [166, 'textDeflateInflate'],
  [167, 'textDeflateInflateDeflate'],
  [168, 'textFadeRight'],
  [169, 'textFadeLeft'],
  [170, 'textFadeUp'],
  [171, 'textFadeDown'],
  [172, 'textSlantUp'],
  [173, 'textSlantDown'],
  [174, 'textCanUp'],
  [175, 'textCanDown'],
]);
