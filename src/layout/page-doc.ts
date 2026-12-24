// PageDoc — the laid-out document schema (ir-design §6, FROZEN at stage 6.4).
//
// The second IR tree: what layoutStyledDocument produces and every writer
// consumes. Deliberately importing nothing outside core/ — a writer can
// depend on this file without dragging in any other format module.
//
// Page-frame geometry is branded Pt with a TOP-LEFT origin, y growing
// downward (like CSS/SVG); the PDF emitter converts into PDF's native y-up
// frame at emission. Offsets measured from a text baseline (math/inline-image
// boxes inside a Line) and styling magnitudes (font/stroke sizes) stay plain
// numbers — they are not page-frame coordinates.

import type { WarpPath } from '@/core/drawingml/text-warp';
import type {
  BorderStyle,
  ImageCrop,
  LinkTarget,
  PictureOutline,
  PictureTones,
  Run,
  ShapeShadow,
} from '@/core/document-model';
import type { Pt, ResourceId, ResourceStore } from '@/core/ir';
import type { FontMeasure, ParsedTtf } from '@/core/font';
import type { ResolvedParagraphProperties, ResolvedRunProperties } from '@/core/style-cascade';
import type { PathSegment, StrokeStyle, VectorPath, VectorShape } from '@/core/vector';
import type { PreparedImage } from '@/core/images';
import type { MetaPicture } from '@/core/metafile/picture';

/** What a run asks of its face: that its pairs are kerned, and its ligatures drawn. */
export interface RunCut {
  readonly kerned: boolean;
  readonly ligated: boolean;
}

/** A font bound into a {@link LaidOutDocument}: the parsed face plus what layout/emit need from it. */
export interface FontResource {
  readonly resourceName: string;
  readonly parsed: ParsedTtf;
  /**
   * Pure measurement/encoding (no `PdfDocument`): layout measures with this and
   * emit encodes with it; the PDF font objects are created in the emit phase.
   */
  readonly measure: FontMeasure;
  /** Glyphs collected by the usage walk — the emit phase subsets to these. */
  readonly gids: ReadonlySet<number>;
  /**
   * The text of each collected glyph that no character maps to — a conjunct,
   * a reph, a vowel sign's contextual form — for the PDF's /ToUnicode.
   */
  readonly glyphText?: ReadonlyMap<number, string>;
  /**
   * For each collected glyph several characters share in the face's `cmap`,
   * the one the document drew it for most often — what the PDF's /ToUnicode
   * names it (see `sharedGlyphCodes`).
   */
  readonly glyphChars?: ReadonlyMap<number, number>;
  /**
   * §17.8.3 — the face draws nothing but its missing glyph, for every
   * character it is given: Word's drawing of a symbol font it has no face of
   * (`wordBoxFace`). The glyph names no character, so the text it stands for
   * is carried beside it (ISO 32000-1 §14.9.4 /ActualText), as Word's PDF
   * keeps it.
   */
  readonly boxes?: true;
  /**
   * A token that draws the face's missing glyph for a character it lacks
   * carries its text beside it (ISO 32000-1 §14.9.4 /ActualText), so that the
   * character reads back as itself, as it does from LibreOffice's PDF. Not
   * under `'word'`, whose PDF reads a missing glyph as U+FFFD.
   */
  readonly missingAsText?: true;
  /**
   * How the face draws the bidi formatting characters once they have ordered
   * the text (its `measure` was built so, see `BidiMarkGlyphs`): under
   * `'word'` neither the marks (LRM, RLM, ALM) nor the embeddings (U+202A–202E),
   * as Word's PDF has none of them, under `'libreoffice'` neither RLM, LRM nor
   * the embeddings, and ALM and the isolates at no width, as LibreOffice's PDF
   * has them. One left out is not read back from an /ActualText either. Unset,
   * each is drawn as the face has it.
   */
  readonly bidiMarks?: 'word' | 'libreoffice';
  /**
   * On a slide and in a Word document, the face as a run is set in it that asks
   * for this: the same program under the same `resourceName`, each cut with a
   * `measure` of its own (see `runCut`), and one resource for all runs of a cut.
   */
  readonly byRun?: (cut: RunCut) => FontResource;
  /** Set on a kerned cut on a slide: a blank carries the pairs it makes. */
  readonly kernsBlanks?: true;
  /** …and in a Word document: a pair may stand across two tokens (see `withPairsAcross`). */
  readonly kernsAcross?: true;
}

/**
 * The face a run asked for and the registry could not give — what the page has
 * to draw itself. A font set carries only `regular` by contract, so a caller
 * who supplies one file still asks for bold headings and italic quotes.
 */
export interface SyntheticFace {
  /** No bold cut: the glyphs are stroked as well as filled. */
  readonly bold?: true;
  /** No italic cut: the glyphs are sheared. */
  readonly italic?: true;
  /**
   * How far a faked italic leans, where not `FAUX_ITALIC_SHEAR`: Word
   * leans the upright faces of a right-to-left run's italic by 0.34 (see
   * `RunProperties.italicShear`).
   */
  readonly shear?: number;
  /**
   * No condensed cut: the glyphs are set at this fraction of their advance
   * (`Arial Narrow` is 82 % of Arial). Layout measures through it too — the
   * squeeze decides where the line breaks, not just how it looks.
   */
  readonly widthScale?: number;
}

/** How wide a word's letters are set, as a share of their face's own width. */
export function tokenStretch(tok: TextToken): number {
  return (tok.synthetic?.widthScale ?? 1) * (tok.resolvedRun.widthScale ?? 1);
}

/** A run of text on a {@link Line}: the string plus its resolved font, size, width and link/tagging state. */
export interface TextToken {
  readonly kind: 'text';
  readonly text: string;
  readonly isSpace: boolean;
  /**
   * External hyperlink target inherited from the source run (rels-resolved).
   * Writers MUST sanitize the scheme (`core/links`) before emitting anything
   * clickable.
   */
  readonly href?: string;
  /**
   * §17.11.14 — the token renders a footnote reference number; pagination
   * reserves the note's block at the bottom of the page it lands on.
   */
  readonly footnoteRef?: string;
  /**
   * §17.11.14, §17.11.7 — the token is the number a footnote or endnote
   * reference draws, or the one the note itself begins with: one character to
   * the line breaker, never cut inside.
   */
  readonly noteMark?: true;
  /**
   * The token was cut out of a longer word, so a letter the word draws in a
   * ligature may stand alone in it: "fifi" cut after its third letter.
   */
  readonly isPiece?: true;
  /**
   * The token belongs to a run whose place is wanted (see `Run.placeId`): the
   * page it is laid on is read off the pages when they are done.
   */
  readonly placeId?: number;
  /**
   * §17.16.22 — internal link target: a bookmark name in this document (not a
   * URL; resolves to a GoTo destination, never through the scheme list).
   */
  readonly anchor?: string;
  /**
   * List-item marker glyphs (`"1."`, `"•"`) — tagged PDF brackets them in a Lbl
   * element separate from the item body.
   */
  readonly listMarker?: true;
  /**
   * The token's text as the document writes it, a code point for each of
   * `text`'s, where that is a symbol font's codes read as what they draw (see
   * `Run.writtenAs`): under `'libreoffice'`, carried beside the glyphs (ISO
   * 32000-1 §14.9.4 /ActualText), as LibreOffice's PDF names each by its code.
   */
  readonly writtenAs?: string;
  /**
   * What the token reads as, where that is not its own text: the first letter
   * of a word stacked letter under letter reads as the word, the others as
   * nothing (ISO 32000-1 §14.9.4 /ActualText).
   */
  readonly readsAs?: string;
  /**
   * §17.9.29 — the token is the space a list level's `w:suff="space"` puts
   * after its marker: a gap of fixed width with nothing drawn in it, which a
   * justified line does not stretch.
   */
  readonly listMarkerSpace?: true;
  /**
   * §17.3.3.1 — the token is the break of a `w:br w:type="column"`: what
   * follows it belongs in the next column.
   */
  readonly columnBreak?: true;
  /** §17.3.3.1 — the token is a line break that clears drawings (`Run.clearBreak`). */
  readonly clearBreak?: 'left' | 'right' | 'all';
  /**
   * §17.16.5.20 — the token is a form checkbox, which Word draws itself and
   * which shows no text: a square in a cell as wide as the token, reaching
   * `ascentPt` above the baseline and `descentPt` below it, crossed by its
   * diagonals when ticked (see `formCheckBoxShapes`).
   */
  readonly formCheckBox?: {
    readonly checked: boolean;
    readonly ascentPt: number;
    readonly descentPt: number;
  };
  /**
   * §17.3.3.1 — the token is a `w:br w:type="page"`: an empty mark of where it
   * stands, and what follows it belongs on the next page. Layout takes it out
   * of the line before the line is wrapped.
   */
  readonly pageBreak?: true;
  /**
   * §17.3.1.38 — the token IS a tab: its width is the distance to the stop it
   * advances to, resolved once the line is known, and its text is whatever
   * leader fills that gap.
   */
  readonly tab?: true;
  /**
   * §18.8.31 — the token is a blank a spreadsheet number format leaves
   * (Run.blankWidthOf): it draws its text, a space, but stands as wide as
   * `widthPt` says, the width of the character it keeps room for. A line keeps
   * it at either end and never stretches it.
   */
  readonly gap?: true;
  /**
   * How much of `widthPt` stands between this token's last letter and the next token's
   * first, and is not in the face's own widths: the space Word puts between two scripts (see
   * `withScriptGaps`), and what the pairs of a kerned blank take away. The end of a line has
   * none.
   */
  readonly gapAfterPt?: number;
  /**
   * §18.8.31 `*x` — the token fills what its spreadsheet cell has left with
   * this character (Run.fillChar). It is empty and takes no room until the cell
   * lays the line out against its own width (fillCellLine); then it holds as
   * many whole characters as fit, and the room they leave over.
   */
  readonly fill?: string;
  /**
   * The token falls inside a comment range (`commentRangeRefs`): the emitter
   * fills a soft highlight behind it (E-COMMENTS CM2c).
   */
  readonly highlight?: true;
  /**
   * Per code point of `text`, the colour it is drawn in, where the token holds
   * a syllable of the scripts of India that a run boundary cut: the syllable
   * is shaped whole in the run it begins in, and each character keeps the
   * colour of the run it was typed in. A glyph standing for several characters
   * takes the colour of the first. Absent when every character takes
   * `resolvedRun.colorHex`.
   */
  readonly charColorsHex?: ReadonlyArray<string>;
  readonly resolvedRun: ResolvedRunProperties;
  readonly font: FontResource;
  /** What the chosen face lacks and the emitter must fake (see {@link SyntheticFace}). */
  readonly synthetic?: SyntheticFace;
  readonly fontSizePt: number;
  /**
   * §17.3.2.42 / §18.4.2 `vertAlign` — how far off the baseline this token
   * draws: positive for a superscript, negative for a subscript, absent on the
   * baseline. The line's height is unchanged; only the glyphs move.
   */
  readonly risePt?: number;
  /**
   * §17.3.2.24 `w:position` — the part of {@link risePt} the run's raise asks
   * for (negative: lowered). Unlike a script's offset it makes the line
   * taller: Word grows the line's ascent by a raise and its descent by a
   * lowering, point for point (Arial 11, 2 to 10 pt either way).
   */
  readonly raisePt?: number;
  /**
   * §17.3.2.42 — the size a super/subscript's LINE is measured at: its run's
   * own, before the script made it smaller. Word stands a line of 7pt
   * superscripts of an 11pt Arial run 12.65pt apart, the 11pt line. Set under
   * Word's line model; elsewhere the line takes the token's own size.
   */
  readonly lineSizePt?: number;
  /**
   * The face Word draws the token in where its own rule takes it out of the
   * face the run names, whatever face Ream draws it in: Apple Color Emoji for
   * an emoji arrow (↔ ↕ ↖ ↗ ↘ ↙ ↩ ↪), Cambria or Calibri for what a face
   * without Latin letters lacks (Geeza Pro's `x`). Under Word's line model it
   * stands on that face's line. Set under the 'word' profile only.
   */
  readonly wordFace?: string;
  readonly widthPt: number;
  /**
   * UAX #9 embedding level of this token's characters (0 for pure-LTR docs).
   * Even = LTR, odd = RTL. Used for visual reordering at emit time.
   */
  readonly bidiLevel: number;
  /**
   * The stretch of its paragraph the token stands in, where Word keeps its
   * paragraph's stretches apart (see {@link BidiStretch}). Absent ⇒ none kept
   * apart.
   */
  readonly bidiStretch?: BidiStretch;
}

/**
 * A stretch of a paragraph that Word lays out on its own (see
 * `wordSegmentStretches`): no two tokens of two stretches are reversed
 * together above the paragraph's own level, as if that level stood between
 * them. Every token of one stretch shares one.
 */
export interface BidiStretch {
  /** Its place among the paragraph's stretches, from 0. */
  readonly index: number;
  /** The paragraph's own embedding level: 0 left to right, 1 right to left. */
  readonly paragraphLevel: number;
  /**
   * The level that stands between it and the stretch before it, where that
   * is not the paragraph's own: the runs after a note's mark that ends a
   * right-to-left stretch stand inside that stretch, apart from the mark, at
   * its level (see `wordMarkTail`). Absent ⇒ the paragraph's level.
   */
  readonly apartLevel?: number;
}

/** An inline image on a {@link Line}: its sized box plus the resource name binding to the page XObject. */
export interface ImageToken {
  readonly kind: 'image';
  readonly imageResourceName: string;
  /**
   * §20.4.2.5 — what the picture shows, in words, for the figure it is in a tagged
   * PDF: empty where the document does not say. Absent on a list's picture bullet,
   * which is a marker and no figure.
   */
  readonly altText?: string;
  /** A list's picture bullet: a marker, which stands on its line as its words do. */
  readonly listMarker?: true;
  readonly widthPt: number;
  readonly heightPt: number;
  /** §20.1.2.2.24 — the frame the picture is drawn with, when it has one. */
  readonly outline?: PictureOutline;
  /** §20.1.8.45 — the drop shadow under the picture, when it casts one. */
  readonly shadow?: ShapeShadow;
  /**
   * The one colour that shadow falls on, where the file may hold no
   * transparency (PDF/A-1) and the shadow is painted in the mix of the two.
   */
  readonly shadowGroundHex?: string;
  /** §14.1.2.10 — the contrast/brightness wash the picture is drawn through. */
  readonly wash?: { readonly gain: number; readonly black: number };
  /** §20.1.8.23 `a:duotone` — the two colours it is painted between. */
  readonly duotone?: PictureTones;
  /** §20.1.8.6 `a:alphaModFix` — how opaque it is drawn, 0…1. */
  readonly alpha?: number;
  /**
   * MS-EMF / MS-WMF — the picture to DRAW in this token's box, for an inline
   * metafile: it has no raster to place, so the emitter plays its primitives
   * where the token stands.
   */
  readonly metafile?: MetafileDrawing;
  /** §20.1.8.55 `a:srcRect` — the part of the source the frame shows. */
  readonly crop?: ImageCrop;
  /** §20.1.7.6 — degrees clockwise about the box's centre. */
  readonly rotationDeg?: number;
  /** §20.1.7.6 — the picture drawn mirrored in its box. */
  readonly flipH?: boolean;
  readonly flipV?: boolean;
  /**
   * §20.4.2.6 — where the picture itself sits inside the reserved box when the
   * drawing asked for an effect extent: offsets from the box's left edge and
   * from the baseline, plus the drawn size. Absent ⇒ the picture fills the box.
   */
  readonly drawBox?: {
    readonly dxPt: number;
    readonly dyPt: number;
    readonly widthPt: number;
    readonly heightPt: number;
  };
  /** §17.3.2.24 `w:position` — how far it stands over the baseline, or under it. */
  readonly raisePt?: number;
  /** The single line of its run's own font, where its line is to be no lower. */
  readonly runLinePt?: number;
  /** Constants kept to satisfy {@link Token} consumers — they never read these for images. */
  readonly isSpace: false;
  readonly bidiLevel: number;
  /** See {@link TextToken.bidiStretch}. */
  readonly bidiStretch?: BidiStretch;
}

/**
 * A math draw item with its font already resolved (`math-layout` emits a
 * variant; the tokenizer maps it to a {@link FontResource} so the emit phase
 * needs no fonts).
 */
export type ResolvedMathItem =
  | {
      readonly kind: 'glyph';
      readonly x: number;
      readonly y: number;
      readonly text: string;
      readonly font: FontResource;
      readonly sizePt: number;
    }
  | {
      readonly kind: 'rule';
      readonly x: number;
      readonly y: number;
      readonly w: number;
      readonly h: number;
    }
  | {
      readonly kind: 'path';
      readonly segments: ReadonlyArray<PathSegment>;
      readonly strokeWidthPt?: number;
      readonly fill?: boolean;
    };

/**
 * An inline OfficeMath object — an atomic box straddling the baseline (its own
 * ascent/descent extend the line height).
 */
export interface MathToken {
  readonly kind: 'math';
  readonly items: ReadonlyArray<ResolvedMathItem>;
  /** The colour it is all drawn in, `RRGGBB`. */
  readonly colorHex: string;
  readonly widthPt: number;
  /** What it reaches over the baseline and under it. */
  readonly ascentPt: number;
  readonly descentPt: number;
  /** The face the formula names, whose line it stands on, and the formula's size. */
  readonly font: FontResource;
  readonly fontSizePt: number;
  readonly family?: string;
  /** Whether it is the room between two stretches of a formula, gone at a line's ends. */
  readonly isSpace: boolean;
  /**
   * The side a formula on a line of its own asks to stand at; it is broken into
   * lines as a whole (see `ownFormulaLines`).
   */
  readonly own?: NonNullable<Run['mathPara']>;
  /** Whether the stretch begins with a relation: `=`, `<`, an arrow. */
  readonly relation?: true;
  /** Whether a line may begin with it though nothing blank stands before it. */
  readonly breakBefore?: true;
  readonly bidiLevel: number;
  /** See {@link TextToken.bidiStretch}. */
  readonly bidiStretch?: BidiStretch;
}

/** A positioned atom on a {@link Line}: a text run, an inline image, or an inline math box. */
export type Token = TextToken | ImageToken | MathToken;

/** A laid-out line of a paragraph: its broken tokens plus the geometry pagination needs. */
export interface Line {
  readonly tokens: ReadonlyArray<Token>;
  readonly contentWidthPt: number;
  readonly maxFontSizePt: number;
  readonly availableWidthPt: number;
  readonly firstLine: boolean;
  /**
   * How many spaces followed the line's last token in its paragraph that no
   * line holds: the break dropped them. A stacked cell's column gives each a
   * slot, and ends a word there (CellProperties.stacked).
   */
  readonly droppedSpaces?: number;
  /**
   * §17.11.14 — the footnotes referred to by blanks the line was set without:
   * at its end, the one it broke at, and those the next line opened with. A
   * custom mark that is only a blank (Symbol's F020) is dropped as any blank
   * is, and its note still goes with the line.
   */
  readonly noteRefs?: ReadonlyArray<string>;
  readonly resolved: ResolvedParagraphProperties;
  isLastInParagraph: boolean;
  /**
   * ECMA-376 §17.15.1.35 — the line ends at a soft line break in a document
   * that asked for `w:doNotExpandShiftReturn`, so justification leaves it at
   * its natural width (as the paragraph's own last line is left).
   */
  readonly noJustify?: boolean;
  /**
   * §17.3.3.1 — the line ends at a line break, and what that asks of the
   * drawings beside it (`Run.clearBreak`).
   */
  readonly endsAtBreak?: 'none' | 'left' | 'right' | 'all';
  /**
   * §17.3.1.11 — a side of a text frame by this line stands blank, as Word
   * leaves one the next word does not fit: `near`, the side its baseline opens
   * on, and the line stands on the far one; `far`, the one after it, and the
   * next line opens a baseline of its own.
   */
  readonly blankSide?: 'near' | 'far';
  /** It stands on the baseline of the line before it, beyond the second stretch there. */
  readonly onward?: true;
  /** How many baselines above this line stay blank, no side of them wide enough for its word. */
  readonly blankAbove?: number;
  /** Which of the paragraph's widths beside a drawing the line has, blank ones counted. */
  readonly widthIdx?: number;
  /** …and how wide the word it opens with is. */
  readonly wordPt?: number;
  /**
   * The share of their width this line's spaces may give up when it is pulled
   * in, where the breaker counted on Word's squeeze (see `WORD_SPACE_SHRINK`):
   * the line is drawn as far in as that, and no further. Absent ⇒ Ream's own
   * squeeze of `GLUE_SHRINK_RATIO`, reckoned on the narrowest space.
   */
  readonly spaceShrink?: number;
  /**
   * The line is justified already, in the widths of its tokens: one with East Asian
   * letters, which part where there is no blank between them.
   */
  readonly isFilledOut?: true;
  /**
   * Max ascent/descent contributed by math tokens (0 when none) — they straddle
   * the baseline, so the line height/descent must grow to fit them.
   */
  readonly mathAscentPt?: number;
  readonly mathDescentPt?: number;
  /**
   * §17.3.1.33 — the line's single height and descent (Pt) from the faces on
   * it, pictures included, where the line model reads faces (a Word document,
   * or a renderer-compat `layoutProfile`). Absent under the flat 1.2×/0.2
   * model.
   */
  readonly metricHeightPt?: number;
  readonly metricDescentPt?: number;
  /**
   * §21.1.2.2.5 — how much of a slide's line, 1.2 times its size high, is under the
   * baseline, by the faces on it (see `slideBaseline`). Absent elsewhere, where a fifth
   * of the size is.
   */
  readonly faceDescentPt?: number;
  /**
   * How much of that height is over the drawings of a line that holds nothing else and
   * is taller than they are, being no lower than a line of text.
   */
  readonly metricSparePt?: number;
  /**
   * §17.3.1.33 — the line is set by Word's line model, which stands a line of
   * exact height on a baseline four fifths of the way down it.
   */
  readonly exactAtFourFifths?: true;
  /**
   * §17.3.1.33 — where a line spaced under 100 % has its baseline. Word scales all of the
   * line, what is under its words too; LibreOffice stands it four fifths of the way down.
   */
  readonly whenTight?: 'scaled' | 'fourFifths';
  /**
   * §17.18.99 — the line's underlines are drawn as Word for Mac draws them
   * (`wordUnderlineDash`, `underlineWaveHalves`): each pattern in fixed
   * lengths from the start of its underlined stretch, a wave as a wave.
   * Absent, a pattern is in multiples of the rule's weight, as Excel draws a
   * text box's, and a wave is a plain rule.
   */
  readonly wordUnderlines?: true;
  /**
   * §21.1.2.3.9 — the lines under and through the letters are those of the words in a
   * drawing, on a slide or a sheet, where Office draws them (`letterRules`).
   */
  readonly ruledAsDrawing?: true;
  /**
   * The line of its TEXT alone (the paragraph mark's, on a line with none):
   * what a spacing of more lines adds per line, where a picture on the line
   * adds nothing.
   */
  readonly metricTextHeightPt?: number;
  /**
   * The document-outline item this line opens: the first line of a heading in
   * a table cell. Carried on the line because a cell's lines move as they are
   * — a row split across pages hands them to the chunk that prints them — and
   * the item has to be placed where that is.
   */
  readonly outline?: OutlineSeed;
}

/**
 * How far a run's shading, a highlight or a link reaches over and under its line's
 * baseline: the line's own height on a slide, elsewhere the size and a fifth of it; and as
 * far as a formula in the line does.
 *
 * @param line The laid-out line.
 * @returns Points over the baseline and under it.
 */
export function lineBand(line: Line): { readonly above: number; readonly below: number } {
  const size = line.maxFontSizePt || 12;
  const below = line.faceDescentPt ?? size * 0.2;
  const above = line.faceDescentPt === undefined ? size : size * 1.2 - below;
  return {
    above: Math.max(above, line.mathAscentPt ?? 0),
    below: Math.max(below, line.mathDescentPt ?? 0),
  };
}

/**
 * What a heading puts in a document's navigation outline — a PDF's bookmarks
 * (ISO 32000-1 §12.3.3) — before it is placed: the text the item shows and
 * the level it sits at.
 */
export interface OutlineSeed {
  /** The text the item shows, on one line. */
  readonly title: string;
  /** Its level, 1–9: a deeper item hangs under the nearest shallower one before it. */
  readonly level: number;
  /** Whether the item stands open, its children shown. Absent ⇒ open. */
  readonly open?: boolean;
  /**
   * The item is one the document states (`Paragraph.outlineEntries`), not one
   * a heading opens. A document with any such item takes those alone.
   */
  readonly stated?: boolean;
  /** The y-up height on its page the item jumps to, where the source named one. */
  readonly topPt?: number;
  /** Its place in the outline the source states (`OutlineEntry.order`). */
  readonly order?: number;
  /** The URI the item opens instead of jumping to its page (`OutlineEntry.uri`). */
  readonly uri?: string;
}

/** An image bound into a {@link LaidOutDocument}: its resource name plus the decoded/validated bytes. */
/**
 * MS-EMF / MS-WMF — a metafile picture, ready to draw: paths and words in a
 * local y-up frame whose origin is the picture box's bottom-left corner. The
 * same vocabulary a chart's layout carries, because a metafile draws the same
 * two things.
 */
export interface MetafileDrawing {
  readonly shapes: ReadonlyArray<{
    /** Its place among everything the picture draws, as in the two below. */
    readonly seq?: number;
    readonly paths: ReadonlyArray<VectorPath>;
    readonly fillColorHex?: string;
    readonly stroke?: StrokeStyle;
  }>;
  readonly texts: ReadonlyArray<{
    readonly seq?: number;
    readonly line: Line;
    readonly x: number;
    readonly y: number;
    readonly rotationDeg?: number;
  }>;
  /**
   * MS-EMF §2.3.1 — the bitmaps the picture blits into itself, each already a
   * page resource of its own. `x`/`y` are the box's BOTTOM-left corner, in the
   * same local frame as the shapes.
   */
  readonly images?: ReadonlyArray<{
    readonly seq?: number;
    readonly resourceName: string;
    /** What its colours go through, with those of the whole drawing. */
    readonly wash?: { readonly gain: number; readonly black: number };
    readonly duotone?: PictureTones;
    readonly x: number;
    readonly y: number;
    readonly width: number;
    readonly height: number;
    readonly rotationDeg?: number;
  }>;
}

/** One thing a metafile draws: a bitmap, a path or a line of words. */
type MetafileItem =
  | { readonly image: NonNullable<MetafileDrawing['images']>[number] }
  | { readonly shape: MetafileDrawing['shapes'][number] }
  | { readonly text: MetafileDrawing['texts'][number] };

/**
 * What an inline metafile draws, in the order it draws it: a label a later
 * panel buries stays buried.
 */
export function metafileItems(drawing: MetafileDrawing): ReadonlyArray<MetafileItem> {
  const { images = [], shapes, texts } = drawing;
  const at = ({ seq = Infinity }: { readonly seq?: number }): number => seq;
  return [
    ...images.map((image) => ({ at: at(image), item: { image } })),
    ...shapes.map((shape) => ({ at: at(shape), item: { shape } })),
    ...texts.map((text) => ({ at: at(text), item: { text } })),
  ]
    .sort((a, b) => a.at - b.at)
    .map(({ item }) => item);
}

export interface ImageResource {
  readonly resourceName: string;
  /**
   * Decoded/validated at layout time (the probe); the emit phase replays it
   * without touching the source bytes again. Absent for a METAFILE, which has
   * no raster to embed: it is drawn as the primitives `metafile` holds.
   */
  readonly prepared?: PreparedImage;
  /**
   * MS-EMF / MS-WMF — the picture read out of the resource, in its own logical
   * units. A metafile is a little drawing program, not a raster; the layout
   * turns these into the same primitives a chart is made of.
   */
  readonly metafile?: MetaPicture;
  /**
   * The resource name of each bitmap `metafile` blits, in the order its
   * primitives hold them. A metafile draws its own pictures, and each is an
   * ordinary image resource — entered under a key of its own, so the emitters
   * embed and name it without knowing where it came from.
   */
  readonly metafileImages?: ReadonlyArray<string>;
  /** The bytes of a bitmap a metafile blits, which no resource store holds. */
  readonly bytes?: Uint8Array;
}

/**
 * The fields every {@link PageItem} shares (ir-design §6, frozen at stage 6.4):
 * the positioned, layout-output vocabulary a page is made of. Page-frame
 * geometry is branded `Pt` (PostScript points) with a TOP-LEFT origin, y growing
 * downward (like CSS/SVG); the PDF emitter converts into PDF's native y-up frame
 * at emission. Offsets measured from a text baseline (math/inline-image boxes
 * inside a {@link Line}) and styling magnitudes (font/stroke sizes) stay plain
 * numbers — they are not page-frame coordinates.
 */
export interface PageItemBase {
  /**
   * §20.4.2.3 — the float's `relativeHeight`. Items with one are sorted by it
   * inside their layer before the page is written; the rest keep their order.
   */
  readonly z?: number;
  /**
   * Tagged PDF (§14.8): the logical structure node this item's content belongs
   * to. Set only on body content in tagged mode; undefined text in the line pass
   * is treated as an artifact. Ignored when not tagging.
   */
  readonly structId?: number;
  /**
   * §20.4.2.3 `@behindDoc` — the item is BEHIND the page's content: a
   * watermark, a slide's backdrop. Such items paint before everything else, in
   * their own order. Without that they rode the ordinary passes, where every
   * shape paints after every image — so a slide's white backdrop covered the
   * photograph the slide is made of (corpus: tdf156808, tdf157635, tdf156856).
   */
  readonly behind?: boolean;
  /**
   * The item stands IN FRONT of the page's text and covers it — a drawing
   * floating over a spreadsheet's cells or a Word page's words. A page paints
   * its text after its shapes, so such items are painted as a second layer,
   * every pass again, once the first layer's text is down. `false` is said of a
   * drawing that keeps out of that layer though its fellows go there.
   */
  readonly over?: boolean;
  /**
   * The part of the page the item may paint, when it is cut off — a
   * spreadsheet's drawing printed in pieces, each piece seen only over the
   * rows and columns of its own page (TableOverlay). Top-left frame, like the
   * item itself. Items sharing a window paint together, in their own order,
   * after the rest of their layer.
   */
  readonly window?: PageWindow;
  /**
   * The picture this item belongs to, when it is part of one. A metafile is a
   * list of drawing orders, and text among them is BOTH over what came before
   * and under what comes after: an embedded diagram writes a label, lays a
   * panel over it and writes the label again, offset, as its own drop shadow.
   * Painted in the ordinary passes — every shape, then every line — the buried
   * copy would show through the panel. Items sharing this id are held out of
   * those passes and painted together, in list order.
   */
  readonly pictureId?: number;
  /**
   * The text box the item belongs to, or the table row of an exact height, is
   * too small for it, and its cut hides the item, or words of it, from the
   * reader (see cutToBox).
   */
  readonly cutAway?: 'box' | 'row';
  /**
   * Tagged PDF: explicitly mark this item as a pagination artifact (running
   * header/footer, §14.8.2.2.2). Distinguishes header/footer text from
   * not-yet-tagged body content so it is typed `/Artifact /Pagination`, never a P.
   */
  readonly artifact?: 'pagination';
  /** Of the first item of a drawing that is a link: what of the page a click follows, and where. */
  readonly link?: LinkArea;
}

/** The part of a page that is a link. */
export interface LinkArea {
  readonly target: LinkTarget;
  /** What a reader who does not see it is told of it. */
  readonly text: string;
  /** Its box, turned as a {@link TextLineItem.clip} is. */
  readonly box: PageWindow & { readonly turnDeg?: number };
}

/** A rectangle of the page, top-left frame: what a {@link PageItemBase.window} lets through. */
export interface PageWindow {
  readonly x: Pt;
  readonly y: Pt;
  readonly width: Pt;
  readonly height: Pt;
}

/** A laid-out line of text (tokens carry their fonts/sizes/positions). */
export interface TextLineItem extends PageItemBase {
  readonly type: 'line';
  readonly line: Line;
  readonly originX: Pt;
  /** Distance from the page TOP down to the text baseline. */
  readonly baselineY: Pt;
  /**
   * The part of the page the line shows in, when it is cut off: a rectangle, and
   * how far that is turned about its own centre, counter-clockwise, where the
   * text box it belongs to stands askew.
   */
  readonly clip?: PageWindow & { readonly turnDeg?: number };
  /**
   * Counter-clockwise rotation about `(originX, baselineY)`, in degrees. A
   * value-axis title reads bottom-to-top in every reader (§21.2.2.216
   * `c:title/c:tx/…/a:bodyPr@rot` = -5400000, i.e. 90°); drawn flat it sat over
   * the plot's own tick labels. Absent ⇒ horizontal.
   */
  readonly rotationDeg?: number;
  /**
   * §20.1.9.10 `a:prstTxWarp` — the line is WordArt: each glyph is placed on
   * its own, bent through the preset's curve and stretched onto the shape's
   * box. Absent ⇒ the line is set flat, one text matrix for the whole of it.
   */
  readonly warp?: TextLineWarp;
  /**
   * The line is for a search and a reader alone, and is not painted: words a
   * sheet's cell has no room for (see outOfSight). No loss counts them, covered
   * or not, nor names a character of theirs that has no glyph.
   */
  readonly unseen?: true;
  /**
   * The picture (see {@link PageItemBase.pictureId}) that the drawings standing in
   * the line belong to where its words do not: those of the text box it is a line
   * of, which paints them over its fill.
   */
  readonly drawingsPictureId?: number;
}

/**
 * What placing a warped line needs: the preset, the shape box the warped block
 * is stretched onto, and the box the UN-warped block occupies — both in the
 * page's top-left frame, so a glyph's position in the second maps straight into
 * the first.
 */
export interface TextLineWarp {
  readonly preset: string;
  readonly adjust?: number;
  readonly boxX: Pt;
  readonly boxY: Pt;
  readonly boxWidth: Pt;
  readonly boxHeight: Pt;
  /** The un-warped block's left edge and width (its widest line). */
  readonly srcX: Pt;
  readonly srcWidth: Pt;
  /** The un-warped block's ink top and total ink height. */
  readonly srcTop: Pt;
  readonly srcHeight: Pt;
  /** Which band of a stack the line stands in, from the top. */
  readonly band?: number;
  /** The path its letters are set along, where the preset bends none of them. */
  readonly path?: WarpPath;
  /** How far the shape is turned, in degrees clockwise, and the point it turns about. */
  readonly turn?: { readonly deg: number; readonly x: number; readonly y: number };
}

/** One edge of a table-cell frame; `(x, y)` is the cell box's top-left corner. */
export interface BorderItem extends PageItemBase {
  readonly type: 'border';
  readonly side: 'top' | 'right' | 'bottom' | 'left';
  readonly x: Pt;
  readonly y: Pt;
  readonly width: Pt;
  readonly height: Pt;
  readonly borderSizePt: number;
  readonly borderColorHex: string;
  /**
   * §18.18.3 `ST_BorderStyle` — the rule's PATTERN, when it is not solid.
   * `dashed`/`dotted` are line patterns, not weights, and dropping them here
   * painted 57423.xlsx's dashed band as twelve continuous rules.
   */
  readonly borderStyle?: BorderStyle;
  /**
   * The box spans the rule from end to end, so it is stroked with square ends
   * that stop there. Otherwise a rule edging a cell projects half its width
   * past each end, to close the joints between cells. A Word table's rules are
   * laid out this way (emitCellBorders in styled-layout.ts).
   */
  readonly exactEnds?: boolean;
  /**
   * A pattern laid out for this rule rather than looked up by its style: its
   * dashes and gaps in points, from a dash, counted from the page's left edge
   * across and its top down (ruleDashPhase). A paragraph's rules grow their
   * dashes with their width (paragraphRuleDash in line-paint.ts).
   */
  readonly dashPt?: ReadonlyArray<number>;
  /**
   * `dashPt` is counted from the rule's own start, its left end across or its
   * top down, as DrawingML strokes a line (Border.dashWidths), and not from
   * the page's edges.
   */
  readonly dashFromStart?: true;
  /** The colour a patterned rule's gaps are painted in under its dashes. */
  readonly gapColorHex?: string;
}

/** A filled rectangle (cell shading); `(x, y)` is its top-left corner. */
export interface FillItem extends PageItemBase {
  readonly type: 'fill';
  readonly x: Pt;
  readonly y: Pt;
  readonly width: Pt;
  readonly height: Pt;
  readonly fillColorHex: string;
  /**
   * The corners of what is filled, where that is not the whole box: the ground
   * of a worksheet cell that leans with its text, inside the box round it.
   */
  readonly outline?: ReadonlyArray<{ readonly x: Pt; readonly y: Pt }>;
}

/**
 * A placed raster image (resource name binds to the page XObject dict); `(x, y)`
 * is its top-left corner.
 */
export interface ImageItem extends PageItemBase {
  readonly type: 'image';
  readonly x: Pt;
  readonly y: Pt;
  readonly width: Pt;
  readonly height: Pt;
  readonly imageResourceName: string;
  /** §20.1.8.55 `a:srcRect` — the part of the source the frame shows. */
  readonly crop?: ImageCrop;
  /** §14.1.2.10 — the contrast/brightness wash the picture is drawn through. */
  readonly wash?: { readonly gain: number; readonly black: number };
  /**
   * §20.1.8.4 `a:alphaModFix` — how opaque the picture is drawn, 0…1. A slide
   * backed by a photograph at 70 % shows a pale wash of it, not the photograph.
   */
  readonly alpha?: number;
  /**
   * §20.1.8.23 `a:duotone` — the picture painted between two colours instead of
   * its own: its dark end is the first, its light end the second.
   */
  readonly duotone?: PictureTones;
  /** §20.1.7.6 — degrees clockwise about the box's centre. */
  readonly rotationDeg?: number;
  /** §20.1.7.6 — the picture drawn mirrored in its box. */
  readonly flipH?: boolean;
  readonly flipV?: boolean;
  /**
   * §20.1.8.14 — a picture FILL is the shape's outline painted with a picture,
   * so it is clipped to that outline: the paths in the shape's local frame and
   * the matrix that maps them onto the page.
   */
  readonly clip?: {
    readonly paths: ReadonlyArray<VectorPath>;
    readonly transform: readonly [number, number, number, number, number, number];
  };
}

/**
 * DrawingML vector geometry. `shape.transform` maps the shape's local y-up frame
 * into the top-left page frame (see `flipTransform`).
 */
export interface ShapeItem extends PageItemBase {
  readonly type: 'shape';
  readonly shape: VectorShape;
  /**
   * The part of the page the shape shows in, when the text box it stands in or the
   * crop of the picture it belongs to cuts it off (see {@link TextLineItem.clip}).
   */
  readonly clip?: PageWindow & { readonly turnDeg?: number };
  /**
   * Which of two patterns a see-through fill's dots have, in a file that may
   * hold no transparency (PDF/A-1); see `DotScreens`.
   */
  readonly dots?: 0 | 1;
}

/** A positioned item on a laid-out page: a text line, border, fill, image, or vector shape. */
export type PageItem = TextLineItem | BorderItem | FillItem | ImageItem | ShapeItem;
// Canonical paint order of a laid-out page (oop-design §3.2): fills under
// everything, then images, borders, vector shapes, finally text. ONE owner
// for every writer (pdf emit, svg, future canvas) — and the switch is
// exhaustive, so a new PageItem kind refuses to compile until each group
// has a home. Order within a group is the layout's emission order.
export interface PagePaintPlan {
  /** What sits behind the page's content, in its own order — painted first. */
  readonly behind: ReadonlyArray<PageItem>;
  readonly fills: ReadonlyArray<FillItem>;
  readonly images: ReadonlyArray<ImageItem>;
  readonly borders: ReadonlyArray<BorderItem>;
  readonly shapes: ReadonlyArray<ShapeItem>;
  readonly lines: ReadonlyArray<TextLineItem>;
  /**
   * Pictures, each as its own list in the order the picture draws — one entry
   * per {@link PageItemBase.pictureId}. They paint where the shape pass does.
   */
  readonly pictures: ReadonlyArray<ReadonlyArray<PageItem>>;
  /**
   * §19.3.1 — the items of a page that STATES its own paint order, each run in
   * the order it paints, the runs sorted by the order they were given. A slide
   * is such a page: its shape tree is a z-order, and a picture standing after a
   * rectangle in it is drawn over that rectangle. Split by kind instead — every
   * image, then every shape — the six logos of 54542_cropped_bitmap.pptx were
   * painted first and the six panels they sit on were painted over them.
   */
  readonly ordered: ReadonlyArray<ReadonlyArray<PageItem>>;
}

export function paintPlan(commands: ReadonlyArray<PageItem>): PagePaintPlan {
  const fills: Array<FillItem> = [];
  const images: Array<ImageItem> = [];
  const borders: Array<BorderItem> = [];
  const shapes: Array<ShapeItem> = [];
  const lines: Array<TextLineItem> = [];
  // A PICTURE paints as one thing, in its own order (see `pictureId`), so its
  // items leave the passes below and travel together. So does everything the
  // page puts BEHIND its content, which paints first and in its own order.
  const pictures = new Map<number, Array<PageItem>>();
  const behind: Array<PageItem> = [];
  const ordered = new Map<string, Array<PageItem>>();
  const orderOf = new Map<string, number>();
  const placed: Array<TextLineItem> = [];
  for (const c of commands) {
    if (c.behind === true) {
      behind.push(c);
      continue;
    }
    // A page that states an order paints in it, whatever kind each item is.
    // A picture inside such a page is still one thing: its own items keep
    // travelling together, at the place in the order its first item names.
    //
    // A TABLE and the PAGE's OWN WORDS are the exceptions. The text pass is
    // where a tagged PDF brackets each line in its structure element and where
    // the page's links are collected. A table is its cell shading and its
    // rules, and those two passes have to stay in step with each other — the
    // rules are stroked in one batched run, and a rule pulled out of it and
    // painted before the shading it edges simply disappears.
    //
    // A PICTURE's words are not the page's: they belong to the drawing and
    // paint in ITS order, over the shapes it draws under them. Sent to the text
    // pass they were painted before every picture on the page, and each of
    // activex_picture.pptx's thirteen buttons then covered its own caption with
    // its own face.
    //
    // A text box's own table is not the page's, either: its cell shading and
    // its rules belong to the box and paint over its fill, so they travel in
    // the box's picture (see `pictureId`) like everything else it draws.
    if (
      c.z !== undefined &&
      (c.pictureId !== undefined || (c.type !== 'fill' && c.type !== 'border' && c.type !== 'line'))
    ) {
      const key = c.pictureId !== undefined ? `p${c.pictureId}` : `i${orderOf.size}`;
      const run = ordered.get(key);
      if (run) run.push(c);
      else {
        ordered.set(key, [c]);
        orderOf.set(key, c.z);
      }
      continue;
    }
    if (c.pictureId !== undefined) {
      const group = pictures.get(c.pictureId);
      if (group) group.push(c);
      else pictures.set(c.pictureId, [c]);
      continue;
    }
    switch (c.type) {
      case 'fill':
        fills.push(c);
        break;
      case 'image':
        images.push(c);
        break;
      case 'border':
        borders.push(c);
        break;
      case 'shape':
        shapes.push(c);
        break;
      case 'line':
        if (c.z === undefined) lines.push(c);
        else placed.push(c);
        break;
      default:
        assertNeverPageItem(c);
    }
  }
  // …and so do a drawing's words that something drawn after them covers: in
  // the text pass they came out on top of it. The rest stay in the text pass,
  // where nothing they could be under is left to paint.
  const covers = placed.length > 0 ? coveringItems([...ordered.values()].flat()) : [];
  for (const line of placed) {
    const z = line.z ?? 0;
    if (!isCovered(line, covers, (item) => (item.z ?? 0) > z)) {
      lines.push(line);
      continue;
    }
    const key = `i${orderOf.size}`;
    ordered.set(key, [line]);
    orderOf.set(key, z);
  }
  return {
    behind,
    fills,
    images,
    borders,
    shapes,
    lines,
    pictures: [...pictures.values()],
    ordered: [...ordered.entries()]
      .sort((a, b) => (orderOf.get(a[0]) ?? 0) - (orderOf.get(b[0]) ?? 0))
      .map(([, run]) => run),
  };
}

/** Something that hides what it is painted over, with the part of the page it paints. */
interface CoveringItem {
  readonly item: PageItem;
  readonly box: ReturnType<typeof pageItemBounds>;
}

/** The items of a list that hide what they are painted over: filled shapes, pictures and shading. */
function coveringItems(items: ReadonlyArray<PageItem>): Array<CoveringItem> {
  return items
    .filter(
      (item) =>
        item.type === 'image' ||
        item.type === 'fill' ||
        (item.type === 'shape' &&
          (item.shape.fillColorHex !== undefined || item.shape.fillGradient !== undefined)),
    )
    .map((item) => ({ item, box: pageItemBounds(item) }));
}

/**
 * Whether a line of text lies under one of the items that could cover it.
 *
 * @param line   The line.
 * @param covers What may cover it (see {@link coveringItems}).
 * @param after  Whether an item is painted after the line.
 */
function isCovered(
  line: TextLineItem,
  covers: ReadonlyArray<CoveringItem>,
  after: (item: PageItem) => boolean,
): boolean {
  if (covers.length === 0) return false;
  const text = pageItemBounds(line);
  // A shape's bounds stand a point outside it (pageItemBounds), so a box that
  // only touches the words is not over them.
  return covers.some(({ item, box }) => overlaps(box, text) && after(item));
}

/**
 * Whether a list painted in its own order buries some of its words: whether
 * something drawn after a line of text covers it.
 *
 * @param items The items, in the order they paint.
 */
export function buriesWords(items: ReadonlyArray<PageItem>): boolean {
  const at = new Map(items.map((item, i) => [item, i]));
  const covers = coveringItems(items);
  return items.some(
    (item, i) => item.type === 'line' && isCovered(item, covers, (c) => (at.get(c) ?? 0) > i),
  );
}

/**
 * Whether a list painted in its own order lays a picture on a shape drawn
 * before it. A page paints all its pictures before its shapes.
 *
 * @param items The items, in the order they paint.
 */
export function laysPicturesOnShapes(items: ReadonlyArray<PageItem>): boolean {
  const under: Array<ReturnType<typeof pageItemBounds>> = [];
  return items.some((item) => {
    const box = pageItemBounds(item);
    if (item.type === 'image') return under.some((shape) => overlaps(shape, box));
    if (item.type !== 'shape') return false;
    // A group paints nothing itself.
    const { fillColorHex, fillGradient, stroke, shadow } = item.shape;
    if (fillColorHex ?? fillGradient ?? stroke ?? shadow) under.push(box);
    return false;
  });
}

/** Whether two boxes share more than the point a shape's bounds stand outside it (pageItemBounds). */
function overlaps(
  a: ReturnType<typeof pageItemBounds>,
  b: ReturnType<typeof pageItemBounds>,
): boolean {
  return a.x0 + 1 < b.x1 && b.x0 < a.x1 - 1 && a.y0 + 1 < b.y1 && b.y0 < a.y1 - 1;
}

/**
 * A header's or footer's items with its words under the drawings in front of
 * them. Word for Mac hides those words, and prints the body's over the drawing
 * all the same (our probe frt15 c9, c10): a band stands behind the page. So a
 * band with covered words goes behind the content whole, in the order it paints.
 * One whose drawings cover none of its words comes back as it was.
 *
 * @param items The band's items, as laid out.
 * @param front Those of its drawings in front, with their z-order.
 */
export function underItsDrawings(
  items: ReadonlyArray<PageItem>,
  front: ReadonlyMap<PageItem, number>,
): Array<PageItem> {
  const covers = coveringItems([...front.keys()]);
  const under = items.filter((item) => !front.has(item));
  if (!under.some((item) => item.type === 'line' && isCovered(item, covers, () => true))) {
    return [...items];
  }
  const pass = (item: PageItem): number =>
    ['fill', 'image', 'border', 'shape', 'line'].indexOf(item.type);
  return [
    ...under.sort((a, b) => pass(a) - pass(b)),
    ...[...front].sort((a, b) => a[1] - b[1]).map(([item]) => item),
  ].map((item) => ({ ...item, behind: true }));
}

/**
 * A page's items in the layers they paint in: first the page's own, then each
 * group seen through a window of its own, then the same again for the items
 * that stand in front of the page's text (PageItemBase.over). Each layer is
 * painted pass by pass on its own, so a writer can cut a windowed one off with
 * a single clip. A page with neither comes back as one layer, its items as
 * they were.
 *
 * @param commands The page's items, in the order the layout placed them.
 * @returns The layers, in paint order; empty ones left out.
 */
export function pageLayers(
  commands: ReadonlyArray<PageItem>,
): Array<{ readonly items: Array<PageItem>; readonly window?: PageWindow }> {
  if (!commands.some((c) => c.over === true || c.window !== undefined)) {
    return [{ items: [...commands] }];
  }
  const out: Array<{ items: Array<PageItem>; window?: PageWindow }> = [];
  for (const over of [false, true]) {
    const layer = commands.filter((c) => (c.over === true) === over);
    const plain = layer.filter((c) => c.window === undefined);
    if (plain.length > 0 || !over) out.push({ items: plain });
    const windows = new Map<string, { items: Array<PageItem>; window: PageWindow }>();
    for (const c of layer) {
      const w = c.window;
      if (!w) continue;
      const key = `${w.x} ${w.y} ${w.width} ${w.height}`;
      const group = windows.get(key);
      if (group) group.items.push(c);
      else windows.set(key, { items: [c], window: w });
    }
    out.push(...windows.values());
  }
  return out;
}

/**
 * A page's items in the order they are painted, each layer pass by pass, as
 * every writer paints them.
 *
 * @param commands The page's items, in the order the layout placed them.
 * @returns The items, the first painted first.
 */
export function paintedInOrder(commands: ReadonlyArray<PageItem>): Array<PageItem> {
  return pageLayers(commands).flatMap((layer) => {
    const { behind, fills, images, borders, shapes, pictures, ordered, lines } = paintPlan(
      layer.items,
    );
    return [
      ...behind,
      ...fills,
      ...images,
      ...borders,
      ...shapes,
      ...pictures.flat(),
      ...ordered.flat(),
      ...lines,
    ];
  });
}

/** The box a line's clip lies in, turned or not, top-left frame. */
export function clipBounds(clip: NonNullable<TextLineItem['clip']>): {
  readonly x0: number;
  readonly y0: number;
  readonly x1: number;
  readonly y1: number;
} {
  const rad = ((clip.turnDeg ?? 0) * Math.PI) / 180;
  const cos = Math.abs(Math.cos(rad));
  const sin = Math.abs(Math.sin(rad));
  const halfW = (clip.width * cos + clip.height * sin) / 2;
  const halfH = (clip.width * sin + clip.height * cos) / 2;
  const cx = clip.x + clip.width / 2;
  const cy = clip.y + clip.height / 2;
  return { x0: cx - halfW, y0: cy - halfH, x1: cx + halfW, y1: cy + halfH };
}

/**
 * The part of the page an item can paint, top-left frame — generous where it
 * cannot be exact (a turned line, a turned picture), so that what falls
 * outside it surely paints nothing there.
 *
 * @param item The item.
 * @returns Its box: left, top, right and bottom edges.
 */
export function pageItemBounds(item: PageItem): {
  x0: number;
  y0: number;
  x1: number;
  y1: number;
} {
  switch (item.type) {
    case 'fill':
      return { x0: item.x, y0: item.y, x1: item.x + item.width, y1: item.y + item.height };
    case 'border': {
      const half = item.borderSizePt / 2;
      return {
        x0: item.x - half,
        y0: item.y - half,
        x1: item.x + item.width + half,
        y1: item.y + item.height + half,
      };
    }
    case 'image': {
      if (!item.rotationDeg) {
        return { x0: item.x, y0: item.y, x1: item.x + item.width, y1: item.y + item.height };
      }
      const r = Math.hypot(item.width, item.height) / 2;
      const cx = item.x + item.width / 2;
      const cy = item.y + item.height / 2;
      return { x0: cx - r, y0: cy - r, x1: cx + r, y1: cy + r };
    }
    case 'line': {
      if (item.clip) return clipBounds(item.clip);
      if (item.warp) {
        const { boxX: x, boxY: y, boxWidth: width, boxHeight: height, turn } = item.warp;
        return clipBounds({ x, y, width, height, ...(turn ? { turnDeg: turn.deg } : {}) });
      }
      const size = item.line.maxFontSizePt;
      const width = item.line.contentWidthPt;
      if (item.rotationDeg) {
        const r = width + size;
        return {
          x0: item.originX - r,
          y0: item.baselineY - r,
          x1: item.originX + r,
          y1: item.baselineY + r,
        };
      }
      return {
        x0: item.originX,
        y0: item.baselineY - size,
        x1: item.originX + width,
        y1:
          item.baselineY +
          (item.line.metricDescentPt ?? Math.max(lineBand(item.line).below, size * 0.25)),
      };
    }
    case 'shape': {
      const [a, b, c, d, e, f] = item.shape.transform;
      let x0 = Infinity;
      let y0 = Infinity;
      let x1 = -Infinity;
      let y1 = -Infinity;
      const take = (x: number, y: number): void => {
        const px = a * x + c * y + e;
        const py = b * x + d * y + f;
        x0 = Math.min(x0, px);
        y0 = Math.min(y0, py);
        x1 = Math.max(x1, px);
        y1 = Math.max(y1, py);
      };
      for (const path of item.shape.paths) {
        for (const seg of path.segments) {
          if (seg.op === 'close') continue;
          if (seg.op === 'cubic') {
            take(seg.x1, seg.y1);
            take(seg.x2, seg.y2);
          }
          take(seg.x, seg.y);
        }
      }
      if (x0 > x1) return { x0: 0, y0: 0, x1: 0, y1: 0 };
      // The line is drawn astride the path, and a shadow beside it.
      const sh = item.shape.shadow;
      const pen = Math.max(item.shape.stroke?.widthPt ?? 0, sh?.line?.widthPt ?? 0);
      const pad = pen / 2 + 1;
      return {
        x0: x0 - pad + Math.min(0, sh?.dxPt ?? 0) - (sh?.blurPt ?? 0),
        y0: y0 - pad + Math.min(0, sh?.dyPt ?? 0) - (sh?.blurPt ?? 0),
        x1: x1 + pad + Math.max(0, sh?.dxPt ?? 0) + (sh?.blurPt ?? 0),
        y1: y1 + pad + Math.max(0, sh?.dyPt ?? 0) + (sh?.blurPt ?? 0),
      };
    }
  }
}

function assertNeverPageItem(item: never): never {
  throw new Error(`Unhandled PageItem kind: ${String((item as PageItem).type)}`);
}

// PageDoc (ir-design §6, frozen at stage 6.4): the laid-out document a writer
// consumes — positioned PageItems per page plus the font/image resources the
// items reference. Format-neutral: the SVG writer renders exactly this; PDF
// needs the PdfLayoutAux companion on top.
export interface LaidOutDocument {
  readonly pages: ReadonlyArray<LaidOutPage>;
  // Content-addressed binaries the items reference (images) — ir-design §6.
  readonly resources: ResourceStore;
  readonly fontResources: Map<string, FontResource>;
  readonly imageResources: Map<ResourceId, ImageResource>;
  /** Where the bookmarks of the document stand, by name: a link may lead to one. */
  readonly bookmarks?: ReadonlyMap<string, BookmarkPosition>;
}

/**
 * §17.13.6.2 — a bookmark's GoTo destination: the page (0-based) and the y-up
 * top of the anchoring paragraph's first line.
 */
export interface BookmarkPosition {
  readonly pageIdx: number;
  readonly yTopPt: number;
}

export interface LaidOutPage {
  readonly commands: Array<PageItem>;
  readonly width: Pt;
  readonly height: Pt;
  /** §17.6.12 — the page's number, as its section counts. */
  readonly pageNumber?: number;
  /** The first and the last section with text on the page, by index. */
  readonly sections?: readonly [number, number];
}
