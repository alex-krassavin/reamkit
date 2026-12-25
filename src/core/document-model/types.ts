// Typed in-memory model produced by OOXML parsing and consumed by layout.
//
// All lengths are canonical points (Pt, 1/72"); readers convert format-native
// units (twips, half-points, EMU) at the parse boundary (ir-design.md §5).
//
// All "properties" objects use optional fields to allow inheritance / cascade:
// undefined = "inherit from parent in the style chain". The cascade resolver
// (style-cascade) merges these into ResolvedRunProperties / ResolvedParagraphProperties
// that the renderer consumes.

import type { NativeBag, Pt, ResourceId } from '@/core/ir';
import type { ShapeGradient } from '@/core/vector';

/** Paragraph horizontal alignment (`w:jc`); `both` = justified. */
export type Alignment = 'left' | 'right' | 'center' | 'both' | 'distribute';

/**
 * Run underline style (ECMA-376 §17.18.99 ST_Underline), named as Word names
 * each kind, save `dashHeavy`, which a .docx spells `dashedHeavy` (and a
 * DrawingML run's `u`, §20.1.10.82 ST_TextUnderlineType, `dashHeavy`).
 * `words` rules the run's words and not its spaces.
 */
export type UnderlineStyle =
  | 'none'
  | 'single'
  | 'double'
  | 'thick'
  | 'dotted'
  | 'dottedHeavy'
  | 'dash'
  | 'dashHeavy'
  | 'dashLong'
  | 'dashLongHeavy'
  | 'dotDash'
  | 'dashDotHeavy'
  | 'dotDotDash'
  | 'dashDotDotHeavy'
  | 'wave'
  | 'wavyHeavy'
  | 'wavyDouble'
  | 'words';

/** Run vertical alignment (`w:vertAlign`): baseline or super/subscript. */
export type VerticalAlign = 'baseline' | 'superscript' | 'subscript';

/**
 * [MS-DOCX] `w14:numForm`, `w14:numSpacing`, `w14:stylisticSets` and
 * `w14:cntxtAlts` — the other forms of its letters and figures a run asks its
 * face for. None is drawn; they are kept for a written copy, and told of.
 */
export interface LetterForms {
  /** Figures of one height, or some going up and down (`lnum`, `onum`). */
  readonly figures?: 'default' | 'lining' | 'oldStyle';
  /** Figures each of its own width, or all of one (`pnum`, `tnum`). */
  readonly figureWidths?: 'default' | 'proportional' | 'tabular';
  /** The stylistic sets turned on, by number (`ss01` to `ss20`). */
  readonly sets?: ReadonlyArray<number>;
  /** Letters that vary with their neighbours (`calt`). */
  readonly contextual?: boolean;
}

/**
 * [MS-DOCX] ST_Ligatures — which of a face's OpenType ligatures a run is set
 * with (`w14:ligatures`): the standard ones (`liga`), the contextual (`clig`),
 * the historical (`hlig`) and the discretionary (`dlig`), alone or together.
 */
export type Ligatures =
  | 'none'
  | 'standard'
  | 'contextual'
  | 'historical'
  | 'discretional'
  | 'standardContextual'
  | 'standardHistorical'
  | 'contextualHistorical'
  | 'standardDiscretional'
  | 'contextualDiscretional'
  | 'historicalDiscretional'
  | 'standardContextualHistorical'
  | 'standardContextualDiscretional'
  | 'standardHistoricalDiscretional'
  | 'contextualHistoricalDiscretional'
  | 'all';

/**
 * The four script slots of `w:rFonts` (§17.3.2.26). A character picks its font
 * from the slot its Unicode range maps to (ASCII, high-ANSI, complex-script,
 * East-Asian).
 */
export interface FontFamilyMap {
  readonly ascii?: string;
  readonly hAnsi?: string;
  readonly cs?: string;
  readonly eastAsia?: string;
}

/**
 * ECMA-376 Part 1 §17.3.2 — Run Properties (`rPr`). All fields optional so the
 * cascade can inherit them (undefined = "inherit from parent in the style
 * chain"). Boolean toggle properties follow §17.17.4: an absent `<w:b/>` means
 * "inherit"; a present `<w:b/>` with no val (or val=true/1/on) means true;
 * val=false/0/off means explicit false.
 */
/**
 * LibreOffice's script type of a character (its `i18n::ScriptType` but the
 * weak one, which takes its neighbours'): the face and properties it is set in
 * (see `RunProperties.scriptType`).
 */
export type ScriptType = 'latin' | 'asian' | 'complex';

/**
 * A complex-script run's own `w:b`, `w:i` and `w:sz` (see
 * `RunProperties.latinForm`).
 */
export interface LatinForm {
  readonly bold: boolean;
  readonly italic: boolean;
  readonly fontSizePt: Pt;
  /** The size is the root's default, which no layer stated. */
  readonly fontSizeDefault?: true;
}

export interface RunProperties {
  readonly styleId?: string;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: UnderlineStyle;
  /** §17.3.2.40 `w:u @w:color` — the underline's own colour, when it has one. */
  readonly underlineColorHex?: string;
  /**
   * §18.18.82 — the underline is one of a worksheet's accounts: below the letters that
   * go down, not close under the others, and each of its lines this deep.
   */
  readonly accountsUnderlinePt?: Pt;
  readonly strike?: boolean;
  /**
   * §17.3.2.9 `w:dstrike`, §21.1.2.3.9 `strike="dblStrike"` — two lines through the
   * words, and not one: `strike` is set too.
   */
  readonly doubleStrike?: boolean;
  /** §17.3.2.5 `w:caps` — the run is DISPLAYED in capitals, whatever it stores. */
  readonly caps?: boolean;
  /**
   * §17.3.2.33 `w:smallCaps` — displayed in capitals, with the letters that
   * were lower case set smaller.
   */
  readonly smallCaps?: boolean;
  /**
   * §17.3.2.41 `w:vanish` — hidden text: the run is kept and printed nowhere,
   * and takes no room. On a paragraph's mark, the paragraph runs on into the
   * next one (see `withoutHiddenText`, which leaves both out of what is
   * printed). A toggle: a hidden character style in a hidden paragraph style
   * shows its text.
   */
  readonly hidden?: boolean;
  /**
   * §17.3.2.44 `w:webHidden` — hidden where the document is shown as a web
   * page and printed all the same: the page numbers of Word's tables of
   * contents.
   */
  readonly webHidden?: boolean;
  /**
   * §17.3.2.36 `w:specVanish` — on a paragraph's mark that is `hidden`, Word's
   * style separator: the paragraph is a heading run in with the text after it.
   * It hides nothing on its own.
   */
  readonly specVanish?: boolean;
  readonly fontSizePt?: Pt;
  /**
   * §17.3.2.38 — on a resolved run: no layer of the cascade stated a size, and
   * `fontSizePt` is the application's own default. Kept apart from a stated
   * size of the same value because the applications differ: Word sets such
   * text in 10 pt (see `withWordDefaultFont`).
   */
  readonly fontSizeDefault?: boolean;
  readonly colorHex?: string;
  /**
   * §17.3.2.6 — the colour is the AUTOMATIC one (`w:color w:val="auto"`, with
   * `colorHex` 000000; on a resolved run, also a run no layer gave a colour).
   * Word draws it black, or white over a dark background (see
   * `resolveAutoTextColors`); a stated 000000 stays black whatever is behind.
   */
  readonly colorAuto?: boolean;
  /**
   * §17.3.2.6 `w:color`, where `w14:textFill` ([MS-DOCX]) fills the letters in
   * another: Word draws them in the fill, which is `colorHex` then, and
   * LibreOffice in this. Empty where the layer states no `w:color`.
   */
  readonly plainColor?: PlainColor;
  readonly fontFamily?: FontFamilyMap;
  /**
   * §17.3.2.26 — the eastAsia slot was stated by a pointer at a theme font the
   * document leaves empty (see `ResolvedRunProperties.eastAsiaEmpty`).
   */
  readonly eastAsiaEmpty?: boolean;
  /**
   * §17.3.2.26 `w:rFonts w:hint` — which slot the characters Western and East
   * Asian text share are set in: `eastAsia` sends them to the eastAsia font
   * (see `fontSlotOf`), `default` and `cs` leave them where they are.
   */
  readonly fontHint?: 'default' | 'eastAsia' | 'cs';
  readonly verticalAlign?: VerticalAlign;
  /**
   * How far a super- or subscript of a slide or a sheet's shape stands off the
   * line, as a share of the run's size: DrawingML's `a:rPr@baseline` (0.3 for
   * PowerPoint's superscript, -0.25 for its subscript) and a .ppt run's
   * `position`. Absent, the layout's own distance; read only beside a
   * {@link verticalAlign} that is one of the two.
   */
  readonly scriptRise?: number;
  /**
   * §17.3.2.24 `w:position` — how far the run's text is raised off the
   * baseline (lowered where negative), at the size it has: a drop cap's
   * letter is set down to the baseline of its last line by it.
   */
  readonly raisePt?: Pt;
  /**
   * ECMA-376 §17.3.2.30 — `w:rtl`. Marks the run as right-to-left, which seeds
   * the BiDi algorithm with an R/AL bias even for neutral characters.
   */
  readonly rtl?: boolean;
  /**
   * ECMA-376 §17.3.2.7 — `w:cs`. The run is complex script whole: Word sets
   * every character of it in the run's `cs` font, as it does a `w:rtl` run's,
   * where a run marked neither sets Arabic and Hebrew in `ascii` and Thai and
   * the scripts of India in `hAnsi` (see `fontSlotOf`).
   */
  readonly complexScript?: boolean;
  /**
   * ECMA-376 §17.3.2.2 `w:bCs`, §17.3.2.17 `w:iCs` and §17.3.2.39 `w:szCs` —
   * bold, italic and the size of a run marked right to left or complex script
   * (`rtl`, `complexScript`), which Word sets every character of in these and
   * in none of `bold`, `italic` and `fontSizePt` (see `withComplexScriptForm`).
   * A Word reader states the size at the root of its cascade, and a run of
   * any other source states none of the three.
   */
  readonly boldCs?: boolean;
  /** §17.3.2.17 `w:iCs` — see {@link RunProperties.boldCs}. */
  readonly italicCs?: boolean;
  /** §17.3.2.39 `w:szCs` — see {@link RunProperties.boldCs}. */
  readonly fontSizeCsPt?: Pt;
  /**
   * The run is italic, drawn as its upright faces leaning by this shear (the
   * `c` of the text matrix) rather than in italic ones: Word's italic of a
   * right-to-left run, set so under layoutProfile `'word'` (see
   * `withWordDefaultFont`). Such a run states `italic` false.
   */
  readonly italicShear?: number;
  /**
   * The run is a European number of a right-to-left run, which Word draws in
   * the run's ascii face, every character of it, where the rest of the run is
   * in its complex-script one: set so under layoutProfile `'word'`, which
   * splits such a run where its numbers stand (see `withWordRtlNumbers`).
   */
  readonly europeanNumber?: true;
  /**
   * The run is a number of fullwidth digits of a right-to-left run, which
   * Word draws in the run's eastAsia face where the rest of the run is in its
   * complex-script one: set so under layoutProfile `'word'`, as
   * `europeanNumber` is (see `withWordRtlNumbers`).
   */
  readonly eastAsianNumber?: true;
  /**
   * The script type LibreOffice sets every character of the run by: its face
   * the `ascii`, `eastAsia` or `cs` slot's, and `latin` and `asian` in `bold`,
   * `italic` and `fontSizePt`, `complex` in `boldCs`, `italicCs` and
   * `fontSizeCsPt`, whatever `rtl` and `complexScript` say. Set so under
   * layoutProfile `'libreoffice'`, which splits a Word document's runs where
   * the type changes (see `withLibreOfficeScriptTypes`).
   */
  readonly scriptType?: ScriptType;
  /**
   * The `w:b`, `w:i` and `w:sz` of a run marked `w:rtl` or `w:cs`, which its
   * cascade sets in its complex-script ones instead (see
   * `withComplexScriptForm`): what its Latin letters take where LibreOffice
   * sets them by their own script (see {@link RunProperties.scriptType}).
   */
  readonly latinForm?: LatinForm;
  /**
   * ECMA-376 §17.3.2.20 — `w:lang @w:val` (e.g. `"en-US"`, `"ru-RU"`). Used for
   * the tagged-PDF per-element `/Lang`; does not affect visual layout.
   */
  readonly lang?: string;
  /**
   * The language the run's EAST ASIAN text is written in, as a language tag
   * (`"zh-CN"`, `"ja-JP"`): §17.3.2.20 `w:lang @w:eastAsia`, DrawingML's
   * §21.1.2.3.9 `a:rPr @lang` (or `@altLang`) where it names one, a
   * spreadsheet font's §18.4.1 `charset`. Unified Han is one character in
   * Chinese, Japanese and Korean and a different drawing in each; this says
   * which one the run is in.
   */
  readonly eastAsianLang?: string;
  /**
   * The language the run's complex-script text is written in, as a language
   * tag (`"ar-SA"`, `"he-IL"`): §17.3.2.20 `w:lang @w:bidi`, a .doc's
   * `sprmCLidBi`. Word reads a right-to-left run's numbers by it (see
   * `withWordRtlNumbers`).
   */
  readonly bidiLang?: string;
  /**
   * §17.3.2.32 `w:rPr/w:shd` — the background painted behind the run's own
   * glyphs, already blended from the pattern, its colour and the fill.
   */
  readonly shadingColorHex?: string;
  /**
   * §17.3.2.15 `w:highlight` — the marker pen's colour behind the run. Where
   * the run is shaded as well the highlight is what shows; but an automatic
   * colour is judged by the shading alone (see `resolveAutoTextColors`).
   */
  readonly highlightColorHex?: string;
  /**
   * §17.3.2.35 `w:rPr/w:spacing` — extra space between the run's characters
   * (negative tightens). Word states it in twentieths of a point.
   */
  readonly letterSpacingPt?: Pt;
  /**
   * §17.3.2.43 `w:w` — each character set at this share of its own width
   * (1 is as the face sets it), the glyph itself narrowed or widened.
   */
  readonly widthScale?: number;
  /**
   * §17.3.2.19 `w:kern` — the run's glyph pairs are KERNED, at this size and
   * above (0 turns kerning off). Word kerns nothing a run does not ask for.
   */
  readonly kerningMinPt?: Pt;
  /**
   * [MS-DOCX] `w14:ligatures` — the face's ligatures the run is set with.
   * Word forms none at all in a document it opens in compatibility mode.
   */
  readonly ligatures?: Ligatures;
  /** [MS-DOCX] `w14:numForm` and its like — the forms the run asks its face for. */
  readonly letterForms?: LetterForms;
  /**
   * §21.1.2.3.9 `a:rPr/a:ln` — a line drawn round the glyphs themselves, which
   * DrawingML puts on a run and ISO 32000-1 §9.3.6 calls a text rendering mode
   * that strokes as well as fills.
   */
  readonly textOutline?: TextOutline;
  /**
   * §14.1.2.5 `v:fill @opacity`, [MS-DOCX] `w14:textFill` — how opaque the
   * letters' own fill is, `0..1`: half for a Word watermark, and 0 for letters
   * drawn by their {@link textOutline} alone. Absent, they are solid.
   */
  readonly textAlpha?: number;
  /**
   * §20.1.8.33 `a:rPr/a:gradFill` — the sweep of colours the letters are filled
   * with; `colorHex` is then its mean, for what draws them in one colour. Every
   * line shows the whole of it.
   */
  readonly textGradient?: ShapeGradient;
  /** §20.1.8.45 `a:rPr/a:effectLst/a:outerShdw` — the shadow of the letters, whatever their shape casts. */
  readonly letterShadow?: ShapeShadow;
  /** §21.1.2.3.9 `a:rPr/a:effectLst` — what is asked of the letters and not drawn; none, by an empty one. */
  readonly undrawnEffects?: ReadonlyArray<UndrawnEffect>;
}

/** The colour a run has but for its text effects (see {@link RunProperties.plainColor}). */
export interface PlainColor {
  readonly colorHex?: string;
  readonly colorAuto?: boolean;
  /** How opaque it is, where not as the text effects have it. */
  readonly textAlpha?: number;
  /** Linked words that say `u="none"`: PowerPoint rules them all the same, LibreOffice does not. */
  readonly underline?: 'none';
}

/**
 * A line drawn round a run's glyphs: its colour and how wide the pen is. One of
 * no width is no line, which is how a run turns its style's off.
 */
export interface TextOutline {
  readonly colorHex: string;
  readonly widthPt: Pt;
}

/**
 * ECMA-376 Part 1 §17.3.1 — Paragraph Properties (`pPr`). All lengths in
 * canonical Pt (converted from twips by the parser); all fields optional for
 * cascade inheritance.
 *
 * `indentFirstLine` encodes both `<w:ind w:firstLine="…"/>` (positive value)
 * and `<w:ind w:hanging="…"/>` (stored as the negative twips, so a hanging
 * indent of 360 twips becomes `indentFirstLine = -18pt` — the first line ends up
 * 360 twips to the left of `indentLeft`).
 */
/**
 * §17.3.1.38 `w:tab` — one stop in a paragraph's tab list: where the text after
 * a tab character goes, how it sits against that position, and what fills the
 * gap on the way there.
 */
export interface TabStop {
  /**
   * Distance from the text margin, in points (`w:pos`, twips). Ignored when
   * {@link relativeTo} names an edge — a §17.3.3.15 `w:ptab` positions against
   * the column itself, whose width only the layout knows.
   */
  readonly positionPt: Pt;
  /**
   * §17.3.3.15 `w:ptab` — an ABSOLUTE position tab, which goes to the middle
   * or the far side of the text column rather than to a stated distance.
   */
  readonly relativeTo?: 'center' | 'right';
  /** §17.18.90 ST_TabJc — how the text after the tab sits against the stop. */
  readonly alignment: 'left' | 'center' | 'right' | 'decimal';
  /** §17.18.89 ST_TabTlc — the character drawn across the gap. */
  readonly leader?: 'dot' | 'hyphen' | 'underscore' | 'middleDot';
}

/**
 * §17.3.1.33 `w:beforeLines`, `w:afterLines` — a space stated in lines. Word for
 * Mac takes it over any length, stated beside it or by another layer, and a line
 * is the pitch of the section's grid, or 12 pt where there is none (our probe
 * lns). LibreOffice takes a length stated beside it, and 12 pt a line without.
 */
export interface SpacingInLines {
  /** Hundredths of a line; 0 where a layer states none over one that does. */
  readonly hundredths: number;
  /** The space as LibreOffice reads it, once the styles are resolved. */
  readonly byLength?: Pt;
}

/**
 * §17.3.1.11 `w:framePr` — the paragraph is a floating TEXT FRAME: it leaves
 * the flow, takes the box this describes, and the body text wraps around it.
 * Consecutive paragraphs carrying the same frame are one frame together.
 */
export interface FrameProperties {
  /** `w:w` — the frame's width. Absent ⇒ as wide as the text needs. */
  readonly widthPt?: Pt;
  /** `w:h` with `w:hRule` — `exact` pins the height, anything else fits the text. */
  readonly heightPt?: Pt;
  readonly heightRule?: 'auto' | 'exact' | 'atLeast';
  /** `w:x`/`w:y` — the offset from whatever `hAnchor`/`vAnchor` names. */
  readonly xPt?: Pt;
  readonly yPt?: Pt;
  /** `w:xAlign`/`w:yAlign` — an alignment instead of an offset. */
  readonly xAlign?: 'left' | 'center' | 'right' | 'inside' | 'outside';
  readonly yAlign?: 'inline' | 'top' | 'center' | 'bottom' | 'inside' | 'outside';
  readonly hAnchor?: 'text' | 'margin' | 'page';
  readonly vAnchor?: 'text' | 'margin' | 'page';
  /** §17.18.104 ST_Wrap — how the body text runs past the frame. */
  readonly wrap?: 'auto' | 'around' | 'none' | 'notBeside' | 'tight' | 'through';
  readonly hSpacePt?: Pt;
  readonly vSpacePt?: Pt;
  /**
   * §17.3.1.11 `w:dropCap` — the frame is a drop cap: the paragraph's letter
   * stands at the start of the next paragraph (`drop`) or in the margin
   * before it (`margin`), and that paragraph's first {@link lines} lines run
   * beside it.
   */
  readonly dropCap?: 'drop' | 'margin';
  /** `w:lines` — the lines of the next paragraph a drop cap stands beside. */
  readonly lines?: number;
  /**
   * The paragraph states no `w:framePr` of its own: this is its style's. Word
   * frames it all the same, LibreOffice does not.
   */
  readonly fromStyle?: true;
}

export interface ParagraphProperties {
  readonly styleId?: string;
  /**
   * §17.7.2 — the `w:pPr` of the TABLE STYLE the paragraph's cell is formatted
   * by. It is not the paragraph's own formatting: the cascade puts it under the
   * paragraph's style (docDefaults < table style < numbering < paragraph style
   * < character style < direct), so it is carried apart from the direct
   * properties rather than merged into them. Empty where that style states
   * something of paragraphs or runs, but not for this cell (see
   * `StyleSheet.tableStyleOverNormal`).
   */
  readonly tableStyle?: ParagraphProperties;
  /**
   * §17.7.2 — a run layer that ranks BELOW the paragraph's own style and below
   * the character style a run names: the `w:rPr` of the table style the cell is
   * formatted by, or the `a:fontRef` colour a gallery-drawn shape lends the
   * text inside it (§20.1.4.2.14). Carried on the paragraph because every run
   * of it — and its MARK — reads the same layer.
   */
  readonly inheritedRun?: RunProperties;
  /**
   * §17.6.17 — the paragraph's mark carries a `w:sectPr`: it is the last
   * paragraph of its section, and the mark IS the section break. One with no
   * content of its own therefore prints nothing, not an empty line.
   */
  readonly sectionBreak?: boolean;
  /** §17.3.1.11 — the paragraph floats as a text frame. */
  readonly frame?: FrameProperties;
  /**
   * §17.3.1.41 `w:textDirection` — which way the paragraph's lines run.
   * `btLr` reads bottom-to-top, `tbRl` top-to-bottom, and so does `tbRlV`, in
   * which Word stands East Asian letters upright; `lrTb` is the default and is
   * not recorded.
   */
  readonly textDirection?: 'btLr' | 'tbRl' | 'tbRlV';
  /**
   * §17.3.1.32 `w:snapToGrid` — whether the paragraph's lines stand on the
   * section's document grid (§17.6.5). Absent ⇒ they do; Word's header and
   * footer styles are what usually says otherwise.
   */
  readonly snapToGrid?: boolean;
  /**
   * `w:autoSpaceDE` — whether an East Asian letter and a Latin one beside it stand
   * apart (see `withScriptGaps`). Absent ⇒ they do.
   */
  readonly spaceBesideLatin?: boolean;
  /** `w:autoSpaceDN` — whether an East Asian letter and a digit do. Absent ⇒ they do. */
  readonly spaceBesideDigits?: boolean;
  /**
   * §17.3.1.35 `w:suppressLineNumbers` — the paragraph's lines are passed over
   * where the section numbers its lines (§17.6.8): they carry no number and are
   * not counted.
   */
  readonly suppressLineNumbers?: boolean;
  readonly alignment?: Alignment;
  readonly spacingBefore?: Pt;
  readonly spacingAfter?: Pt;
  readonly spacingLine?: Pt;
  readonly spacingLineRule?: 'auto' | 'exact' | 'atLeast';
  /**
   * §17.3.1.33 — on a resolved paragraph of a package that leaves
   * `w:pPrDefault` out (see `StyleSheet.wordTemplate`): no layer of the
   * cascade stated the space after it, and `spacingAfter` is the cascade's
   * root. Kept apart from a stated space of the same value because Word puts
   * its template's after such a paragraph (see `withWordDefaultFont`).
   */
  readonly spacingAfterDefault?: boolean;
  /** …and so for the line spacing: `spacingLine` is the root's. */
  readonly spacingLineDefault?: boolean;
  /**
   * ECMA-376 Part 1 §17.3.1.9 — `w:contextualSpacing`. The space before and
   * after is dropped where the neighbour is a paragraph of the SAME style: a
   * list is written this way, so its items sit together while the list as a
   * whole keeps its space from the text around it.
   */
  readonly contextualSpacing?: boolean;
  /** ECMA-376 Part 1 §17.3.1.37 — the paragraph's own `w:tabs` stops. */
  readonly tabs?: ReadonlyArray<TabStop>;
  /**
   * §17.3.1.37, §17.18.90 ST_TabJc `clear` — where the paragraph (or style)
   * takes away a stop it would inherit. Its own {@link tabs} join the ones it
   * inherits; these leave them.
   */
  readonly tabsCleared?: ReadonlyArray<Pt>;
  /**
   * §21.1.2.2.7 `a:pPr@defTabSz` — a slide's paragraph: how far apart its
   * automatic stops are, past the last of its {@link tabs}. A Word document
   * states one distance for all of its paragraphs (`FlowDoc.defaultTabStopPt`).
   */
  readonly defaultTabStopPt?: Pt;
  /**
   * §17.3.1.24 `w:pBdr` — rules drawn around the paragraph. `w:space` is the
   * gap each keeps from the text, carried on the {@link Border} as `spacePt`.
   */
  readonly borders?: CellBorders;
  /**
   * §17.3.1.31 `w:pPr/w:shd` — the paragraph's own background fill. A colour
   * of `'auto'` is a `w:shd` that paints nothing: it takes away the shading
   * of the style below (Word for Mac: a paragraph in a shaded style stating
   * `clear` over `auto` is drawn unshaded), and a resolved paragraph never
   * carries it.
   */
  readonly shading?: CellShading;
  readonly indentLeft?: Pt;
  readonly indentRight?: Pt;
  readonly indentFirstLine?: Pt;
  /** The implicit default run properties for runs in this paragraph (`w:pPr/w:rPr`). */
  readonly runProperties?: RunProperties;
  /**
   * §17.3.1.3/§17.3.1.1 — the gap `w:beforeAutospacing`/`w:afterAutospacing`
   * asks the consumer for, already resolved to a length by the reader. It beats
   * the `w:before`/`w:after` beside it. A separate property because style
   * inheritance is per ATTRIBUTE: a style based on one that says
   * `beforeAutospacing` inherits the flag even when it states a `w:before` of
   * its own — which is how tdf104354_firstParaInSection gets its 75pt before,
   * and taking that literally spread one page over four. `false` turns off a
   * flag that a layer below turned on; absent leaves it as it was.
   */
  readonly spacingBeforeAuto?: Pt | false;
  readonly spacingAfterAuto?: Pt | false;
  /**
   * The side asks for an automatic space in a document that gives none (see
   * {@link StyleSheet.statesSpacing}): the length stated there is the space. For
   * a copy to ask again, and for LibreOffice, which gives one all the same.
   */
  readonly spacingBeforeAutoIdle?: true;
  readonly spacingAfterAutoIdle?: true;
  /** The space before or after as stated in lines, beside or over a length. */
  readonly spacingBeforeLines?: SpacingInLines;
  readonly spacingAfterLines?: SpacingInLines;
  readonly numbering?: NumberingReference;
  /**
   * §17.9.4 — a `w:numPr` that names a LEVEL and no `w:numId`: the instance is
   * whatever the style this one is based on refers to. Word's own Heading 2
   * says exactly this, and dropped it numbered num-parent-style.docx's headings
   * 1, 2, 3, 4 where its own text says they should read 1, 1.1, 2, 2.1.
   */
  readonly numberingLevel?: number;
  /**
   * ECMA-376 Part 1 §17.3.1.23 — `w:pageBreakBefore`. When true, the paragraph
   * starts on a fresh page even if there is room on the current one.
   */
  readonly pageBreakBefore?: boolean;
  /**
   * ECMA-376 Part 1 §17.3.1.15 — `w:keepNext`. The paragraph stands on the
   * same page as the start of the one after it: a heading is not left at the
   * foot of a page with its text on the next.
   */
  readonly keepNext?: boolean;
  /**
   * ECMA-376 Part 1 §17.3.1.14 — `w:keepLines`. The paragraph's lines stand on
   * one page, wherever one page holds them all.
   */
  readonly keepLines?: boolean;
  /**
   * ECMA-376 Part 1 §17.3.1.44 — `w:widowControl`. When on, a page or column
   * break that would leave the paragraph's first line alone at the foot of one
   * page, or its last line alone at the head of the next, is moved so that
   * neither stands alone. Word applies it wherever nothing says otherwise.
   */
  readonly widowControl?: boolean;
  /**
   * ECMA-376 §17.3.1.6 — `w:bidi`. Sets the paragraph's base direction to RTL,
   * so the BiDi paragraph embedding level is 1 and default alignment is right.
   * Stated `false`, the paragraph runs left to right whatever letter it starts
   * with, as every paragraph does in a flow whose direction is stated
   * (`FlowDoc.directionStated`); absent from such a flow, it takes its first
   * strong character's direction.
   */
  readonly bidi?: boolean;
  /**
   * ECMA-376 §17.3.1.20 — `w:outlineLvl`. Outline level 0–8 maps to Heading 1–9;
   * 9 (or absent) is body text. Drives tagged-PDF heading structure (H1–H6).
   */
  readonly outlineLevel?: number;
}

/**
 * ECMA-376 §20.4.2.8 — `wp:inline` picture extent inside a `w:r`. Stored on
 * {@link Run} alongside (or instead of) `text` so layout can position the image
 * as if it were a glyph in the line box.
 */
/**
 * §20.1.2.2.24 `a:ln` on a `pic:spPr` (VML: `@stroked`/`v:stroke`) — the frame
 * a picture is drawn with. Word's "Picture Border": a rule around the picture
 * box, not part of the image itself.
 */
export interface PictureOutline {
  readonly colorHex: string;
  readonly widthPt: Pt;
}

/** The picture a shape stands behind, and how it lies over the shape's box. */
export interface BehindPicture extends Pick<ShapeFill, 'imageFillRect' | 'imageCrop'> {
  /** Absent for one the file does not hold. */
  readonly resource?: ResourceId;
  /** How opaque the picture is drawn, `0..1`. */
  readonly alpha?: number;
  /** How far the shape reaches past the picture's frame on every side: half its line. */
  readonly outsetPt?: Pt;
}

/** The two tones a picture is drawn in: what is dark in it in one, what is light in the other. */
export interface PictureTones {
  readonly shadowHex: string;
  readonly highlightHex: string;
  /**
   * §20.1.8.11 `a:biLevel@thresh` — how light, `0..1`, what is drawn in the light
   * tone is at the least; there is nothing between the two then.
   */
  readonly threshold?: number;
  /** Set where they are stated in a way LibreOffice does not read: in VML, and in a .doc. */
  readonly byOfficeOnly?: true;
}

/** Where a link leads: outside the document by its URL, or to a bookmark in it. */
export interface LinkTarget {
  /** An external URL. */
  readonly href?: string;
  /** The name of a bookmark of this document. */
  readonly anchor?: string;
}

export interface InlineImage {
  /** §20.4.2.5 `wp:docPr @descr` — what the picture shows, in words. */
  readonly altText?: string;
  /**
   * Content-addressed bytes in the document's `ResourceStore`; absent when the
   * source relationship did not resolve (the layout box still reserves space).
   */
  readonly resource?: ResourceId;
  /** The picture's own frame, when it has one (see {@link PictureOutline}). */
  readonly outline?: PictureOutline;
  /**
   * §20.1.8.45 `a:outerShdw` — the drop shadow under the picture. Word writes
   * one on every screenshot pasted with a style; drawn nowhere, imgshadow.docx's
   * six stood flat on the page where both references lift them off it.
   */
  readonly shadow?: ShapeShadow;
  /**
   * §14.1.2.10 `@gain`/`@blacklevel` — the contrast and brightness the picture
   * is drawn through, about mid grey: `out = (in - 0.5) * gain + 0.5 + black`.
   * Word washes a watermark out this way.
   */
  readonly wash?: { readonly gain: number; readonly black: number };
  /**
   * §20.1.8.16 `a:clrChange` — one colour of the picture replaced by another,
   * or knocked out entirely when the destination states `a:alpha` at zero. A
   * logo on a white card goes onto a dark slide that way (corpus: tdf113163,
   * whose whole slide is a metafile with its white ground declared away).
   */
  readonly colorChange?: {
    readonly fromHex: string;
    readonly toHex: string;
    readonly transparent: boolean;
  };
  /** §20.1.8.6 `a:alphaModFix` — how opaque the picture is drawn, `0..1`; absent is opaque. */
  readonly alpha?: number;
  /** §20.1.8.23 `a:duotone`, §20.1.8.34 `a:grayscl`, §20.1.8.11 `a:biLevel` — the picture in two tones. */
  readonly duotone?: PictureTones;
  readonly width: Pt;
  readonly height: Pt;
  /** §20.1.8.55 `a:srcRect` — the part of the source the frame shows. */
  readonly crop?: ImageCrop;
  /** §20.1.7.6 `a:xfrm @rot` — the picture's own rotation (1/60000°, clockwise). */
  readonly rotation60k?: number;
  /** §20.1.7.6 `a:xfrm @flipH/@flipV` — the picture drawn mirrored. */
  readonly flipH?: boolean;
  readonly flipV?: boolean;
  /**
   * §20.4.2.6 `wp:effectExtent` — space the drawing needs BEYOND its extent,
   * for what a rotation or an effect throws outside the frame. The line box
   * reserves it; the picture itself is drawn inset by it.
   */
  readonly effectExtent?: {
    readonly leftPt: Pt;
    readonly topPt: Pt;
    readonly rightPt: Pt;
    readonly bottomPt: Pt;
  };
}

/**
 * ECMA-376 Part 1 §22 — OfficeMathML (OMML). A recursive math element tree.
 * The union grows by milestone; the layout engine renders structural elements
 * (fraction bars, radicals, big operators, stretchy delimiters) as vector
 * paths and ordinary symbols as font glyphs.
 */
export type MathNode =
  | MathRow
  | MathRun
  | MathFraction
  | MathScript
  | MathRadical
  | MathNary
  | MathFunc
  | MathLimit
  | MathDelimiter
  | MathMatrix
  | MathAccent
  | MathBar
  | MathGroupChr
  | MathBorderBox
  | MathPhantom
  | MathEqArray;

/** A sequence of sibling nodes (`m:oMath`, `m:e`, `m:num`, `m:den`, `m:fName` …). */
export interface MathRow {
  readonly type: 'row';
  readonly children: ReadonlyArray<MathNode>;
}

/**
 * `m:r` / `m:t` — literal symbols. `italic`/`bold` come from `m:rPr`/`m:sty`;
 * `nor` (normal text) forces upright. With none set, letters auto-italicise.
 */
export interface MathRun {
  readonly type: 'run';
  readonly text: string;
  /** `false` ⇒ its letters stand upright (`m:sty` p or b); absent, they slant. */
  readonly italic?: boolean;
  readonly bold?: boolean;
  /** `m:nor` — ordinary text: upright, its signs as typed, no room of an operator's. */
  readonly nor?: boolean;
  /** `m:scr` — the alphabet its letters are of; absent, the ordinary one. */
  readonly script?: 'script' | 'fraktur' | 'double-struck' | 'sans-serif' | 'monospace';
}

/** `m:f` — fraction. `barless` = `m:fPr/m:type val="noBar"`. */
export interface MathFraction {
  readonly type: 'fraction';
  readonly num: MathNode;
  readonly den: MathNode;
  readonly barless?: boolean;
  /** `m:type` lin: both parts on the line, a solidus between; skw: the first raised, the second lowered. */
  readonly slanted?: 'lin' | 'skw';
}

/** `m:sSup` / `m:sSub` / `m:sSubSup` / `m:sPre` (pre-scripts). */
export interface MathScript {
  readonly type: 'script';
  readonly base: MathNode;
  readonly sub?: MathNode;
  readonly sup?: MathNode;
  readonly pre?: boolean; // scripts sit before the base (m:sPre)
}

/** `m:rad` — radical with optional degree (`m:deg`). */
export interface MathRadical {
  readonly type: 'radical';
  readonly radicand: MathNode;
  readonly degree?: MathNode;
}

/** `m:nary` — n-ary operator (∑ ∏ ∫ …) with optional sub/sup limits. */
export interface MathNary {
  readonly type: 'nary';
  readonly op: string;
  readonly body: MathNode;
  readonly sub?: MathNode;
  readonly sup?: MathNode;
  readonly limLoc?: 'undOvr' | 'subSup'; // limits below/above vs at sub/sup
}

/** `m:func` — function application (sin x, …): a name applied to an argument. */
export interface MathFunc {
  readonly type: 'func';
  readonly name: MathNode;
  readonly body: MathNode;
}

/** `m:limLow` / `m:limUpp` — a limit below/above the base. */
export interface MathLimit {
  readonly type: 'limit';
  readonly base: MathNode;
  readonly lim: MathNode;
  readonly pos: 'low' | 'upp';
}

/** `m:d` — delimiters around one or more elements. */
export interface MathDelimiter {
  readonly type: 'delimiter';
  readonly begChr: string;
  readonly endChr: string;
  readonly sepChr?: string;
  readonly children: ReadonlyArray<MathNode>;
}

/** `m:m` — matrix of cells (rows × columns). */
export interface MathMatrix {
  readonly type: 'matrix';
  readonly rows: ReadonlyArray<ReadonlyArray<MathNode>>;
}

/** `m:acc` — accent character over a base (hat, bar, vec, dot, tilde …). */
export interface MathAccent {
  readonly type: 'accent';
  readonly char: string;
  readonly base: MathNode;
}

/** `m:bar` — a bar above or below the base. */
export interface MathBar {
  readonly type: 'bar';
  readonly base: MathNode;
  readonly pos: 'top' | 'bot';
}

/** `m:groupChr` — a grouping character (brace …) above or below the base. */
export interface MathGroupChr {
  readonly type: 'groupChr';
  readonly char: string;
  readonly base: MathNode;
  readonly pos: 'top' | 'bot';
  /** `m:vertJc` on the character's own side: the character, not the base, is on the line. */
  readonly onChar?: boolean;
}

/** `m:borderBox` — a frame about the base, and strokes through it. */
export interface MathBorderBox {
  readonly type: 'borderBox';
  readonly base: MathNode;
  /** The sides without a rule; absent, all four have one. */
  readonly open?: ReadonlyArray<'top' | 'bot' | 'left' | 'right'>;
  /** The strokes: across, upright, and from the foot or the top on the left to the right. */
  readonly strikes?: ReadonlyArray<'h' | 'v' | 'bltr' | 'tlbr'>;
}

/** `m:phant` — a base that takes its room and may not be drawn, or the reverse. */
export interface MathPhantom {
  readonly type: 'phantom';
  readonly base: MathNode;
  /** `m:show` 0 — the base is not drawn. */
  readonly hidden?: boolean;
  /** The measures counted as nothing (`m:zeroWid`, `m:zeroAsc`, `m:zeroDesc`). */
  readonly zero?: ReadonlyArray<'width' | 'ascent' | 'descent'>;
}

/**
 * `m:eqArr` — an equation array: a stack of equations, each on its own line,
 * left-aligned, the block vertically centred on the math axis.
 */
export interface MathEqArray {
  readonly type: 'eqArr';
  readonly rows: ReadonlyArray<MathNode>;
}

/**
 * §17.11.23 / §17.11.1 — which of the two rules a separator paragraph draws:
 * the band's own, or the one over a note continued from the page before.
 */
export type NoteSeparatorKind = 'separator' | 'continuationSeparator';

/**
 * §17.16.5.35 PAGE, §17.16.5.33 NUMPAGES, §17.16.5.56 SECTIONPAGES and
 * §17.16.5.55 SECTION — the fields that print a number of the pages: the
 * page's, how many there are, how many the section has, and the section's.
 */
export type PageField = 'PAGE' | 'NUMPAGES' | 'SECTIONPAGES' | 'SECTION';

/**
 * ECMA-376 Part 1 §17.3.2 — a run: a span of `text` (or an inline image / math
 * object) sharing one set of {@link RunProperties}, plus the reference markers
 * (hyperlink, note, comment, page-number field) the layout acts on.
 */
export interface Run {
  readonly native?: NativeBag;
  readonly text: string;
  readonly properties: RunProperties;
  /**
   * ECMA-376 §17.16.22 — the run sits inside a `w:hyperlink` whose `r:id`
   * resolved to an external target. The URL is stored as written in the rels
   * part; writers MUST pass it through the scheme allowlist (`core/links`)
   * before emitting anything clickable.
   */
  readonly href?: string;
  /**
   * §17.16.5 — the run is a field that prints a number of the pages (see
   * {@link PageField}); `text` holds the source's stored result. The layout
   * prints the number of the page the field stands on, or the count, in its
   * place, in a header and a footer, the body, a table, a text box and a note.
   */
  readonly field?: PageField;
  /**
   * What follows the name in the field's code, as written: the numerals it asks
   * for (`\* roman`, `\# 000`) and `\* MERGEFORMAT`.
   */
  readonly fieldSwitches?: string;
  /**
   * §17.16.19 `w:fldLock` — the field keeps its stored result, `text`: Word
   * prints it so in the body, its tables, text boxes and notes, and works the
   * field out all the same in a header or a footer.
   */
  readonly fieldLocked?: true;
  /**
   * The run's place is wanted: set by the layout on a page field of the body
   * and on the reference of a note that holds one, and carried by the run's
   * tokens, so that the page it was laid on can be read off the pages.
   */
  readonly placeId?: number;
  /**
   * §17.16.22 `w:hyperlink @w:anchor` — internal link target: a bookmark name
   * in this document (never a URL — bypasses the scheme allowlist).
   */
  // §17.11.14 w:footnoteReference / §17.11.6 w:endnoteReference — the run
  // marks a note reference; the layout assigns sequential numbers in reading
  // order and renders them superscript.
  readonly anchor?: string;
  readonly footnoteRef?: string;
  readonly endnoteRef?: string;
  /**
   * §17.11.14 `w:customMarkFollows` — the note this run refers to has a mark
   * of its own, the run's text, which it prints instead of a number. Such a
   * note takes no number: Word numbers the notes around it 1, *, 2.
   */
  readonly customMark?: true;
  /**
   * §17.13.4.1 `w:commentReference` — the run anchors a review comment by id;
   * the comment's content/author live in `FlowDoc.comments`.
   */
  readonly commentRef?: string;
  /**
   * §17.13.4.3/4 `w:commentRangeStart`/`End` — the ids of the comment ranges
   * this run falls inside (a run may be covered by several). Renderers highlight
   * the covered span; the marker run (`commentRef`) sits at the range's end.
   */
  readonly commentRangeRefs?: ReadonlyArray<string>;
  /**
   * §17.11.13 `w:footnoteRef` / §17.11.5 `w:endnoteRef` — inside note content:
   * render the OWNING note's number here.
   */
  readonly noteNumber?: true;
  /**
   * §17.11.23 `w:separator` / §17.11.1 `w:continuationSeparator` — inside a
   * notes band's separator paragraph: the rule over the band, short over the
   * notes a page opens and as wide as the column over a note continued from the
   * page before. It stands in the run's font like a character of its own.
   */
  readonly noteSeparator?: NoteSeparatorKind;
  /**
   * The run is a list-item marker materialized by `applyNumbering` (`"1."`,
   * `"•"`). Tagged PDF wraps its glyphs in a Lbl structure element (§14.8.4.3.3).
   */
  readonly listMarker?: true;
  /**
   * §17.9.29 `w:suff="space"` — the run (a `listMarker` one, its text a single
   * space) is the space a list level puts after its marker. Word sets it at a
   * fixed width for the marker's size, whatever the marker's face, and never
   * stretches it in a justified line.
   */
  readonly listMarkerSpace?: true;
  /**
   * On a slide's bullet: how far from its start the words after it begin, or
   * right behind it where it is wider than that. The blank or the tab the run
   * ends in, which is what a text format shows, is not measured.
   */
  readonly listMarkerIndentPt?: Pt;
  /**
   * §17.9.11 — a bullet level's `w:lvlText` as written, on its `listMarker`
   * run: the codes `text` reads in the fonts the marker names (a symbol face's
   * private-use code as the character it draws, one no table knows as a dot).
   * Word reads them in the faces it sets the marker in, which a font it has no
   * face of changes (see `withWordDefaultFont`).
   */
  readonly listMarkerCode?: string;
  /**
   * §17.9.6 — the bold and italic a bullet level's own `w:rPr` states, on its
   * `listMarker` run, `{}` where it states none: Word sets a bullet in these
   * alone, the paragraph mark's never reaching it (our probes lnb2 and lnb3,
   * 20.12: a mark bold and italic leaves Symbol's, Verdana's and Courier New's
   * bullets upright and regular, a level that states both sets them bold
   * italic). The run's `properties` hold the mark's too, as other readers set
   * a bullet (see `withWordDefaultFont`).
   */
  readonly listMarkerForm?: {
    readonly bold?: boolean;
    readonly italic?: boolean;
    readonly boldCs?: boolean;
    readonly italicCs?: boolean;
  };
  /**
   * §17.9.6 — the bold, italic and size a `listMarker` run's Latin properties
   * give (`w:b`, `w:i` and `w:sz` of the paragraph mark and the level), on one
   * marked right to left or complex script, whose `properties` the cascade
   * sets by its complex-script ones, and which of the two marks it: Word
   * takes a number's size by the paragraph mark's mark, its bold and italic
   * by the level's, so that under a mark marked `w:rtl` its Latin letters are
   * bold and italic by these at the complex-script size, and under a level
   * marked so regular at this size; a bullet in a symbol face or of a Latin
   * letter stands at this size (our probes lnb1 and lnb2, 20.12; see
   * `withWordListMarkers`).
   */
  readonly listMarkerLatin?: {
    readonly bold: boolean;
    readonly italic: boolean;
    readonly fontSizePt: Pt;
    /** Whether the paragraph mark is marked right to left or complex script. */
    readonly mark: boolean;
    /** Whether the level's own `w:rPr` marks it so. */
    readonly level: boolean;
  };
  /**
   * §17.18.59 — the script whose letters a numbered level's `w:numFmt` writes,
   * on its `listMarker` run: Arabic's (`arabicAlpha`, `arabicAbjad`),
   * Hebrew's (`hebrew1`, `hebrew2`), Thai's (`thaiLetters`, `thaiNumbers`,
   * `thaiCounting`) or Devanagari's (the `hindi…` ones). Word sets the whole
   * number by it, whatever letters its text shows: "3." and "3.س." of an
   * Arabic level put their digits in the ascii face under he-IL, where "3.س.45"
   * of a decimal level puts them in the complex-script one, and a left-to-right
   * paragraph sets the digits and signs of an Arabic or Hebrew level's number
   * regular at the Latin size, and a Thai or Hindi level's number whole by
   * its complex-script properties (our probes lv1, lvq1 and lvq2, 21.12, and
   * opn, 22.12; see `withWordListMarkers`).
   */
  readonly listMarkerLetters?: 'arabic' | 'hebrew' | 'thai' | 'devanagari';
  /**
   * The run's text is already what a symbol face draws, read out of the face's
   * own encoding: a `w:sym` (§17.3.3.30), or text Word sets in a symbol font it
   * has, read once (see `withWordDefaultFont`). Read again, the Greek of it
   * would be taken for a code page's bytes. A form checkbox's box
   * (§17.16.5.20), which Word draws itself, is marked so too: it is no text of
   * the run's face, and stands on that face's line, whichever face draws it.
   */
  readonly symbolsRead?: true;
  /**
   * Where `symbolsRead`: the run's text as the document writes it, a code
   * point for each of `text`'s — the symbol font's codes it was read from (a
   * `w:sym`'s `@w:char`, U+F0E0 for Wingdings' arrow). LibreOffice's PDF
   * names each glyph so drawn by its code (see `TextToken.writtenAs`).
   */
  readonly writtenAs?: string;
  /**
   * The run is the opening or the closing character of a `w:dir` or a
   * `w:bdo`, the embedding and the override a .docx writes as elements around
   * runs, its text holding no such character: U+202A LRE or U+202B RLE,
   * U+202D LRO or U+202E RLO, and U+202C PDF after them. Word for Mac sets
   * them as it sets those characters typed; LibreOffice reads the runs and
   * leaves the direction out, and so does the `'libreoffice'` layout profile
   * (our probe emb3, 21.12).
   */
  readonly bidiElement?: true;
  /**
   * §17.16.5.20, §17.16.32 — the run is a FORMCHECKBOX field's box, its text
   * the ☐ or ☒ that stands for it: whether it is ticked, and the size its
   * `w:size` gives it, where one does (with `w:sizeAuto`, or neither, the
   * run's own). Word for Mac draws it itself, a square in a cell as wide as
   * the line of the run's face at that size is tall.
   */
  readonly formCheckBox?: { readonly checked: boolean; readonly sizePt?: Pt };
  /**
   * §17.3.3.29 — the run is a U+00AD typed in the text (`w:t`), where a
   * `w:softHyphen` reads as the same character. Word draws it, the hyphen of a
   * Latin face and an East Asian face's own glyph, and never breaks a line at
   * it; a `w:softHyphen` it draws only where the line breaks. The .docx writer
   * writes it back in `w:t`, any other U+00AD as `w:softHyphen`.
   */
  readonly literalSoftHyphen?: true;
  /**
   * §17.3.3.30 — the symbol face Word draws the run's character in, a `w:sym`
   * read as the Unicode character it stands for (Wingdings' ●, Symbol's α), in
   * a run that keeps its own faces: Word sets it in that face, on that face's
   * line. The faces the run names are what the document says, for any writer
   * of it; the layout's typesetting sets the run in this one (see
   * `withWordDefaultFont`).
   */
  readonly symbolFont?: string;
  /**
   * §18.8.31 — the run is a blank a spreadsheet number format leaves: what `?`
   * keeps for a digit it has no use for, what `_x` keeps for x, a space the
   * format writes. It is as wide as this text in the run's font, nothing is
   * drawn in it, and a line keeps it at either end, where a space is dropped.
   * `text` is what a reader of plain text takes it for, a space.
   */
  readonly blankWidthOf?: string;
  /**
   * §18.8.31 `*x` — the run is x repeated across whatever room its spreadsheet
   * cell has left, which only a medium that knows the cell's width can do.
   * `text` is empty, so every other medium writes nothing for it.
   */
  readonly fillChar?: string;
  /** When set, the run renders this image inline in the line; `text` is ignored. */
  readonly inlineImage?: InlineImage;
  /**
   * A shape, a chart or a diagram stood in the line here. A run holds pictures
   * and nothing else, so it is a block just ahead of the paragraph, the first
   * such run's the first of them. A page's lines take it back, and so does a
   * writer.
   */
  readonly liftedDrawing?: true;
  /** When set, the run is an inline OfficeMath object; `text` is ignored. */
  readonly math?: MathNode;
  /**
   * The formula stands on a line of its own (`m:oMathPara`), at the side its
   * `m:jc` states: `centerGroup` where it states none. Absent, it is set among
   * the words of its line.
   */
  readonly mathPara?: 'left' | 'right' | 'center' | 'centerGroup';
  /**
   * ECMA-376 Part 1 §17.3.3.1 — `w:br w:type="page"`. A forced page break: the
   * paragraph's following content starts on a new page.
   */
  readonly pageBreak?: boolean;
  /**
   * §17.3.3.1 `w:br w:type="column"` — the text after this run continues in the
   * NEXT column of the section (or, past the last, on the next page).
   */
  readonly columnBreak?: boolean;
  /**
   * §17.3.3.1 `w:br @w:clear` — the run is a line break (its text the newline)
   * that goes on below the drawings beside the line: `all` of them, or on to
   * the next stretch of text no drawing keeps from the `left` or `right` edge.
   */
  readonly clearBreak?: 'left' | 'right' | 'all';
}

/** ECMA-376 Part 1 §17.3.1 — a paragraph: its {@link ParagraphProperties} and runs. */
export interface Paragraph {
  readonly native?: NativeBag;
  readonly properties: ParagraphProperties;
  readonly runs: ReadonlyArray<Run>;
  /**
   * §17.13.6.2 `w:bookmarkStart` — names of bookmarks opening in (or
   * immediately before) this paragraph. Paragraph-level v1: the destination
   * is the paragraph's first line.
   */
  readonly bookmarks?: ReadonlyArray<string>;
  /**
   * The entries this paragraph opens in the document's navigation outline — a
   * PDF's bookmarks (ISO 32000-1 §12.3.3) — when the document STATES its
   * outline rather than leaving it to its headings: the page that starts a
   * worksheet, under the sheet's name; the page that starts a slide, under its
   * title; the place a source PDF's own bookmark jumps to. A document that
   * states any entry has those entries for its outline, and its headings open
   * none — a PDF's own bookmarks and the headings read out of its pages would
   * otherwise each list the chapters once.
   */
  readonly outlineEntries?: ReadonlyArray<OutlineEntry>;
  /**
   * The heading this paragraph opens with, run in with its text: a heading
   * whose mark is hidden (Word's style separator), joined with the paragraph
   * after it (see `withoutHiddenText`). The outline lists it under these words
   * alone, at its level.
   */
  readonly runInHeading?: { readonly title: string; readonly level: number };
  /**
   * The place in its list of a slide's paragraph, for a format that sets lists itself: its
   * level, the outer 0, and the number that leads it, in whatever numerals its marker
   * writes it. A slide has no numbering definitions.
   */
  readonly listPlace?: { readonly level: number; readonly number?: number };
}

/**
 * An entry in a document's navigation outline that a paragraph stands for
 * (see {@link Paragraph.outlineEntries}).
 */
export interface OutlineEntry {
  /** The text the entry shows. */
  readonly title: string;
  /** Its level, 1–9: a deeper entry hangs under the nearest shallower one before it. */
  readonly level: number;
  /** Whether the entry stands open, its children shown. Absent ⇒ open. */
  readonly open?: boolean;
  /**
   * The height on its page the entry jumps to, y-up in points, where the
   * source names one and the page stands as the source drew it (a PDF read as
   * a page). Absent ⇒ the top of the paragraph's first line.
   */
  readonly topPt?: number;
  /**
   * The entry's place in the outline the source states, where that order is
   * not the order of the pages: a PDF's bookmarks are listed as its author
   * listed them, wherever on the pages each one jumps. Absent ⇒ where the
   * paragraph stands.
   */
  readonly order?: number;
  /**
   * The URI the entry opens instead of a place in the document: a source
   * PDF's bookmark whose action is a URI action (ISO 32000-1 §12.6.4.7). Such
   * an entry jumps to no page — the paragraph it rides gives it only its place
   * among the others (with `order`), and `topPt` means nothing for it. Only a
   * PDF's outline can hold one; the other writers leave it out.
   */
  readonly uri?: string;
}

/**
 * ECMA-376 Part 1 §17.13.4.2 `w:comment` — a review comment: its block content
 * plus the author/date attribution. Anchored from a run's `commentRef`.
 */
export interface Comment {
  readonly content: ReadonlyArray<BodyElement>;
  readonly author?: string;
  readonly initials?: string;
  /** Raw w:date timestamp (ISO 8601), as authored — not reformatted. */
  readonly date?: string;
  /**
   * The author's resolved identity (usually an email) from word/people.xml
   * (`w15:person` → `w15:presenceInfo/@w15:userId`), matched on the author name.
   * Absent when the file ships no people part or the author is not listed.
   */
  readonly authorId?: string;
  /**
   * Microsoft commentsExtended (w15) — the id of the comment this one replies
   * to, forming a thread. Set only when word/commentsExtended.xml links this
   * comment's paragraph to a parent (w15:paraIdParent). Top-level comments omit it.
   */
  readonly parentId?: string;
  /** w15:done — the comment thread was marked resolved. */
  readonly done?: boolean;
}

/**
 * ECMA-376 Part 1 §17.18.59 `ST_NumberFormat` — a list marker's (or a page
 * number's) numerals, every one Word prints; `formatCounter` gives the text.
 * The last nine are Word's own formats beyond the standard, which a .docx
 * writes as `w:numFmt w:val="custom"` with a `w:format` sample string
 * (`"001, 002, 003, ..."`) and a legacy .doc as an MSONFC code of its own.
 */
export type NumberingFormat =
  | 'decimal'
  | 'upperRoman'
  | 'lowerRoman'
  | 'upperLetter'
  | 'lowerLetter'
  | 'ordinal'
  | 'cardinalText'
  | 'ordinalText'
  | 'hex'
  /** The reference marks * † ‡ §, doubled each round. */
  | 'chicago'
  /** Digit-by-digit ideographs: 10 is 一〇, not 十. */
  | 'ideographDigital'
  | 'japaneseCounting'
  | 'aiueo'
  | 'iroha'
  | 'decimalFullWidth'
  | 'decimalHalfWidth'
  | 'japaneseLegal'
  | 'japaneseDigitalTenThousand'
  /** ①②③… up to twenty, then plain digits. */
  | 'decimalEnclosedCircle'
  | 'decimalFullWidth2'
  | 'aiueoFullWidth'
  | 'irohaFullWidth'
  | 'decimalZero'
  | 'bullet'
  | 'ganada'
  | 'chosung'
  | 'decimalEnclosedFullstop'
  | 'decimalEnclosedParen'
  | 'decimalEnclosedCircleChinese'
  | 'ideographEnclosedCircle'
  /** The ten heavenly stems 甲乙丙…, then plain digits. */
  | 'ideographTraditional'
  /** The twelve earthly branches 子丑寅…, then plain digits. */
  | 'ideographZodiac'
  /** The sixty-year cycle 甲子, 乙丑… */
  | 'ideographZodiacTraditional'
  | 'taiwaneseCounting'
  /** The formal (anti-fraud) numerals 壹貳參…, composed with 拾佰仟. */
  | 'ideographLegalTraditional'
  | 'taiwaneseCountingThousand'
  | 'taiwaneseDigital'
  /** Counting ideographs: 10 is 十, 11 is 十一, 21 is 二十一. */
  | 'chineseCounting'
  | 'chineseLegalSimplified'
  | 'chineseCountingThousand'
  | 'koreanDigital'
  | 'koreanCounting'
  | 'koreanLegal'
  | 'koreanDigital2'
  | 'vietnameseCounting'
  | 'russianLower'
  | 'russianUpper'
  | 'none'
  | 'numberInDash'
  /** Hebrew numerals (gematria): א, ב, … ט״ו, ט״ז, י״ז … */
  | 'hebrew1'
  /** The Hebrew alphabet as a sequence, carried on past ת. */
  | 'hebrew2'
  | 'arabicAlpha'
  | 'arabicAbjad'
  | 'hindiVowels'
  | 'hindiConsonants'
  | 'hindiNumbers'
  | 'hindiCounting'
  | 'thaiLetters'
  | 'thaiNumbers'
  | 'thaiCounting'
  | 'bahtText'
  | 'dollarText'
  /** Word's `custom` "001, 002, 003, ...": three digits, zero-padded. */
  | 'decimalZero3'
  /** Word's `custom` "0001, 0002, 0003, ...". */
  | 'decimalZero4'
  /** Word's `custom` "00001, 00002, 00003, ...". */
  | 'decimalZero5'
  /** Word's `custom` "α, β, γ, ...": the Greek alphabetic numerals. */
  | 'greekLower'
  /** Word's `custom` "Α, Β, Γ, ...". */
  | 'greekUpper'
  /** Word's `custom` "a, ç, ĝ, ...": the Turkish alphabet. */
  | 'turkishLower'
  /** Word's `custom` "A, Ç, Ĝ, ...". */
  | 'turkishUpper'
  /** Word's `custom` "а, й, к, ...": the Bulgarian alphabet. */
  | 'bulgarianLower'
  /** Word's `custom` "А, Й, К, ...". */
  | 'bulgarianUpper';

/** A paragraph's list reference (`w:numPr`): the numbering instance id + level. */
export interface NumberingReference {
  readonly numId: string;
  readonly ilvl: number;
}

/** One level of an abstract numbering definition (`w:lvl`): its format and chrome. */
export interface NumberingLevel {
  readonly ilvl: number;
  readonly start: number;
  readonly format: NumberingFormat;
  /** §17.9.11 `w:lvlText` — the marker template (e.g. `"%1."`). */
  readonly lvlText: string;
  /**
   * §17.9.9 `w:lvlPicBulletId` → §17.9.21 `w:numPicBullet` — the level's bullet
   * is a PICTURE, not a character, and the `w:lvlText` is only the fallback
   * glyph Word writes beside it.
   */
  readonly picBullet?: PictureBullet;
  /**
   * §17.9.4 `w:isLgl` — every level of this level's marker is printed in
   * DECIMAL, whatever format the level it names asks for. Word calls it legal
   * numbering: "Sect I.01" becomes "Sect 1.01".
   */
  readonly isLegal?: boolean;
  /**
   * §17.9.11 `w:lvlRestart` — after which level this one starts again: a number `n` means
   * after an item of the first `n` levels, and 0 that it counts on through the whole list.
   * Unstated, it starts again after an item of any level further out; so it does at a
   * number past those, which says nothing. A level an instance redefines
   * (`levelOverrides`) may state one too, but the count goes by the definition's own.
   */
  readonly restartAfter?: number;
  /**
   * §17.9.29 `w:suff` — what separates the marker from the paragraph's text:
   * a tab (the default, and what an absent value means), one space, or
   * nothing at all.
   */
  readonly suffix?: NumberingSuffix;
  readonly paragraphProperties: ParagraphProperties;
  readonly runProperties: RunProperties;
}

/** §17.18.53 `ST_LevelSuffix` — the character between a list marker and its text. */
export type NumberingSuffix = 'tab' | 'space' | 'nothing';

/** §17.9.21 `w:numPicBullet` — the image a level uses in place of a bullet. */
export interface PictureBullet {
  /** Content-addressed bytes. A bullet whose picture does not resolve is not one. */
  readonly resource: ResourceId;
  readonly widthPt: Pt;
  readonly heightPt: Pt;
}

/** §17.9.1 `w:abstractNum` — a reusable list definition keyed by level. */
export interface AbstractNumbering {
  readonly id: string;
  readonly levels: ReadonlyMap<number, NumberingLevel>;
}

/** §17.9.18 `w:num` — a concrete list instance bound to an {@link AbstractNumbering}. */
export interface NumberingInstance {
  readonly numId: string;
  readonly abstractNumId: string;
  /**
   * §17.9.27/§17.9.28 `w:lvlOverride/w:startOverride` — where THIS instance
   * starts a level, by `w:ilvl`, whatever the abstract definition says. Absent
   * when the instance takes the abstract starts unchanged.
   */
  readonly startOverrides?: ReadonlyMap<number, number>;
  /**
   * §17.9.27 `w:lvlOverride/w:lvl` — a level this instance REDEFINES whole,
   * shadowing the abstract definition's. NumberingWOverrides.docx rewrites all
   * nine levels of one instance this way.
   */
  readonly levelOverrides?: ReadonlyMap<number, NumberingLevel>;
}

/** The parsed `word/numbering.xml`: abstract definitions + their instances. */
export interface Numbering {
  readonly abstractNums: ReadonlyMap<string, AbstractNumbering>;
  readonly numInstances: ReadonlyMap<string, NumberingInstance>;
}

/** ECMA-376 Part 1 §17.7 — `w:style @w:type` style category. */
export type StyleType = 'paragraph' | 'character' | 'table' | 'numbering';

/**
 * §17.7.6 — one table-style formatting layer: the style's own base layer
 * (`w:style/tblPr` + `tcPr` + `rPr` + `pPr`) or one conditional override
 * (`w:tblStylePr`). Borders come from `tblBorders` (table layer) or `tcBorders`
 * (region layer) — whichever the layer carries.
 */
export interface TableStyleLayer {
  readonly borders?: CellBorders;
  /**
   * §17.4.43 `w:tblPr/w:tblCellMar` — the layer's TABLE-level cell margins.
   * The table's own `w:tblCellMar` outranks them side by side, a region's
   * included.
   */
  readonly cellMargins?: CellMargins;
  /**
   * §17.4.42 `w:tcPr/w:tcMar` — the layer's CELL-level margins. They outrank
   * every table-level margin, the table's own `w:tblCellMar` included; only a
   * cell's own `w:tcMar` beats them, side by side.
   */
  readonly cellLevelMargins?: CellMargins;
  /**
   * True when the layer carries a `w:tblPr` or `w:tcPr` of its own, margins
   * or not. A region that does replaces the margins a `basedOn` ancestor's
   * region of the same type gave, instead of adding to them.
   */
  readonly restatesMargins?: boolean;
  /** §17.4.65 `w:tblInd` — the table indent a whole-table layer declares. */
  readonly indentPt?: Pt;
  readonly shading?: CellShading;
  readonly runProperties?: RunProperties;
  readonly paragraphProperties?: ParagraphProperties;
}

/** §17.7.6.3 `w:tblStylePr @w:type` — the table regions a conditional layer targets. */
export type TableStyleConditionType =
  | 'wholeTable'
  | 'band1Vert'
  | 'band2Vert'
  | 'band1Horz'
  | 'band2Horz'
  | 'firstCol'
  | 'lastCol'
  | 'firstRow'
  | 'lastRow'
  | 'nwCell'
  | 'neCell'
  | 'swCell'
  | 'seCell';

/** A conditional table-style override: the region `type` and the layer it applies. */
export interface TableStyleCondition {
  readonly type: TableStyleConditionType;
  readonly layer: TableStyleLayer;
}

/**
 * ECMA-376 §17.7 — one style definition: its id, category, `basedOn` parent,
 * and the run/paragraph properties it contributes (plus the table-style layers
 * for `type === 'table'`).
 */
export interface Style {
  readonly id: string;
  readonly type: StyleType;
  readonly basedOn?: string;
  readonly isDefault: boolean;
  /**
   * §17.7.4.9 `w:name` — the style's primary name. Word knows its built-in
   * styles by this name, never by the id: a style named "heading 5" under the
   * id `X5` is its Heading 5, and one named "Fancy" under the id `Heading6` is
   * body text.
   */
  readonly name?: string;
  /**
   * The outline level (0–8) a built-in heading style ("heading 1" … "heading
   * 9") FIXES. A paragraph written in such a style takes this level whatever
   * its own `w:outlineLvl` says (Word reads a Heading 2 paragraph with a direct
   * body-text level 9 as level 2), and whatever the style's own `w:outlineLvl`
   * says (a "heading 4" that states none is level 4 all the same).
   */
  readonly builtInOutlineLevel?: number;
  readonly runProperties: RunProperties;
  readonly paragraphProperties: ParagraphProperties;
  /** Table styles only (§17.7.6): the base layer and conditional overrides. */
  readonly tableLayer?: TableStyleLayer;
  readonly tableConditions?: ReadonlyArray<TableStyleCondition>;
  /**
   * `w:tblPr/w:tblStyleRowBandSize` / `ColBandSize`: rows (columns) per band.
   * Absent here and up the `basedOn` chain, or 0, the style bands nothing.
   */
  readonly rowBandSize?: number;
  readonly colBandSize?: number;
}

/**
 * The parsed `word/styles.xml`: document defaults (`docDefaults`) plus the
 * styles map keyed by id. The cascade resolver merges these into the resolved
 * property objects the renderer consumes.
 */
export interface StyleSheet {
  readonly defaultRunProperties: RunProperties;
  readonly defaultParagraphProperties: ParagraphProperties;
  readonly styles: ReadonlyMap<string, Style>;
  /**
   * [MS-DOCX] `overrideTableStyleFontSizeAndJustification` off, as it is in a
   * document of Word 2010 and earlier that does not state it: the left alignment
   * and the 12 pt of the default paragraph style give way in a table's cells to
   * what the table's style states and, where that states neither, to the
   * document defaults'. So they do under a style that states anything of
   * paragraphs or runs, itself, by the one it is based on or for one of its
   * regions; under one of borders and cell shading alone they stand. Word for
   * Mac, our probes tjs (30 documents) and tjt (2), 22.12: any other alignment
   * or size of that style goes before the table style's, as with the setting on,
   * and so does what another paragraph style states.
   */
  readonly tableStyleOverNormal?: true;
  /**
   * §17.15.3 `w:doNotUseHTMLParagraphAutoSpacing` — an automatic space
   * (§17.3.1.3) is none: the length stated beside its flag, or by a layer below,
   * is the space, and there is none where none is stated. Word for Mac in modes
   * 14 and 15, our probes asn, atn, asr and asu (58 cases), 23.12; the
   * standard's 5 pt before and 10 pt after are not what it gives. Word writes
   * 5 pt beside a flag of its own.
   */
  readonly statesSpacing?: true;
  /**
   * §17.7.5 — what Word sets a Word package in where it leaves a half of
   * `w:docDefaults` out (no `w:rPrDefault` or no `w:pPrDefault`, or no styles
   * part at all): its own template's defaults for that half, not the
   * specification's. Word for Mac, our probe dn (16.12): a run naming no face
   * or size is set in the theme's minor font (Aptos where the package has no
   * theme) at 12 pt where no `w:rPrDefault` is written, and in Times New Roman
   * 10 pt under one, even an empty one; a paragraph stating no spacing has
   * 8 pt after it and lines of 278/240 where no `w:pPrDefault` is written, and
   * nothing after and single lines under one. Each half on its own; the
   * settings part plays no part. Laid out so under layoutProfile `'word'`
   * (see `withWordDefaultFont`); the cascade itself does not take it.
   */
  readonly wordTemplate?: {
    /** The template's run defaults, for a package without `w:rPrDefault`. */
    readonly run?: RunProperties;
    /** The template's paragraph defaults, for a package without `w:pPrDefault`. */
    readonly paragraph?: ParagraphProperties;
  };
}

// ECMA-376 Part 1 §17.4 — Tables.

/** §17.18.2 ST_Border — a cell-border line style (the subset Ream renders). */
export type BorderStyle =
  | 'none'
  | 'single'
  | 'double'
  | 'thick'
  | 'dotted'
  | 'dashed'
  // …and the same dash over a SHORTER gap, which both references draw as a
  // pattern of its own: `w:val="dashSmallGap"` in a document, a thin `dashed`
  // rule in a spreadsheet.
  | 'dashSmallGap'
  // §18.18.3 — the dash-DOT family. A dash and a dot alternate, which is what
  // tells these apart from `dashed` on the page: cell-borders.xlsx names five
  // of them and we drew a uniform dash for every one.
  | 'dashDot'
  | 'dashDotDot';

/** One border edge: its line style plus optional width and colour. */
export interface Border {
  readonly style: BorderStyle;
  readonly width?: Pt;
  readonly colorHex?: string;
  /** §17.3.1.24 `w:space` — how far a paragraph rule stands off its text. */
  readonly spacePt?: Pt;
  /**
   * §17.18.2 — a compound pattern's lines and gaps, alternately, across the
   * rule's depth from its top or left edge, which `width` is the sum of (see
   * stBorderParts). Absent on a rule of one line and on a `double`.
   */
  readonly parts?: ReadonlyArray<Pt>;
  /**
   * §17.18.2 — the colour of each of `parts`' lines, from the same top or left
   * edge, where they are not all `colorHex`: a 3-D pattern's light, middle and
   * dark shades of it (see stBorderPartColors).
   */
  readonly partColorsHex?: ReadonlyArray<string>;
  /**
   * §17.18.2 — a pattern drawn in hairline strokes rather than in lines, as
   * deep as `width` (see stBorderStrokes and strokedRuleItem).
   */
  readonly strokes?: 'wave' | 'doubleWave' | 'dashDotStroked';
  /**
   * §17.18.2 — the pattern as the document spells it, `w:val` and `w:sz`,
   * where the model draws it as something else: a compound, 3-D or stroked
   * pattern, which a writer spelling `style` and `width` would turn into a
   * solid rule as deep as the whole pattern. Written back as it was read.
   */
  readonly spelled?: { readonly val: string; readonly sz?: number };
  /**
   * §17.3.4 `w:shadow` — the rule casts a shadow, as deep as the rule, which
   * Word for Mac draws past a paragraph's right and bottom rules (see
   * shadowRuleItems) and a page's (pageBorderItems).
   */
  readonly shadow?: boolean;
  /**
   * A DrawingML rule's dashes and gaps, alternately from a dash, in widths of
   * the rule: `a:prstDash` on a slide table's `a:lnL`/`a:lnR`/`a:lnT`/`a:lnB`.
   * Office lays them out from the rule's own start and grows them with its
   * width — Excel's PDF of our probe x8d strokes a `dash` at 1 pt as 4 pt on
   * and 3 pt off, at 4 pt as 16 and 12 — where `style` names the nearest
   * pattern of a fixed length for the writers that spell one.
   */
  readonly dashWidths?: ReadonlyArray<number>;
}

/** §17.4.67 `w:tcBorders` — the per-edge borders of a cell (or, §17.4.39 `w:tblBorders`, a table). */
export interface CellBorders {
  readonly top?: Border;
  readonly right?: Border;
  readonly bottom?: Border;
  readonly left?: Border;
  readonly insideH?: Border;
  readonly insideV?: Border;
  /**
   * Diagonal strokes across the cell box: `diagonalDown` runs top-left →
   * bottom-right, `diagonalUp` bottom-left → top-right (Excel diagonal borders).
   */
  readonly diagonalDown?: Border;
  readonly diagonalUp?: Border;
}

/** §17.4.42 `w:tcMar` — a cell's inner padding per side. */
export interface CellMargins {
  readonly top?: Pt;
  readonly right?: Pt;
  readonly bottom?: Pt;
  readonly left?: Pt;
}

/** §17.4.33 `w:shd` — a cell's solid background fill (6-hex). */
export interface CellShading {
  readonly colorHex: string;
  /** A slide's cell filled with a sweep of colours, of which `colorHex` is the mean. */
  readonly sweep?: CellSweep;
}

/** §20.1.8.33 `a:gradFill` — the sweep of colours a cell of a slide's table shows. */
export interface CellSweep {
  readonly gradient: ShapeGradient;
  /**
   * It runs once over the whole table, and the cell shows the part it stands on.
   * Left out, it runs over the cell, with every row and column that one spans.
   */
  readonly overTable?: true;
  /**
   * What LibreOffice paints the cell in instead: one colour, or `'none'` where
   * it leaves it bare. Left out, it draws the sweep.
   */
  readonly libreOffice?: string;
}

/**
 * A conditional-format data bar: a horizontal bar of width `fraction` (`0..1` of
 * the cell), painted over the shading and under the text (E-SHEET SC1c). It
 * starts at `startFraction` from the cell's left (default 0); a mixed-sign range
 * puts the axis inside the cell so negative bars run left of it (tail TC4).
 */
export interface CellDataBar {
  readonly fraction: number;
  readonly colorHex: string;
  readonly startFraction?: number;
  /**
   * The bar runs LEFT from the axis (a negative value in a mixed-sign range),
   * so its solid end is its right one. Excel fades a data bar away from the
   * axis, and which way that is depends on the sign.
   */
  readonly negative?: boolean;
  /** The bar is one solid colour, not faded from the axis (`<x14:dataBar gradient="0">`). */
  readonly solid?: boolean;
  /** The line round the bar. */
  readonly borderColorHex?: string;
  /** The line at the bars' axis: how far across the cell it stands, `0..1`, and its colour. */
  readonly axis?: { readonly at: number; readonly colorHex: string };
  /** The rule states the side its bars begin at: a sheet that reads from the right leaves them so. */
  readonly keepsSide?: true;
  /** A value below zero under a rule of Office 2007, which knows no colour of its own for one. */
  readonly unmarkedBelowZero?: true;
}

/**
 * How a window flags a cell that carries a note: red for a legacy note, purple
 * for a threaded comment, in the top corner on the side the cell ends — the
 * right, or the left on a sheet that reads from the right.
 */
export interface CellNoteFlag {
  readonly kind: 'note' | 'thread';
  /** The note as one reads it on hover: author and text, a conversation line by line. */
  readonly text: string;
  readonly atLeft?: boolean;
}

/**
 * A conditional-format icon: a small glyph at the cell's left, chosen by the
 * value's bucket (E-SHEET SC1c). Format-neutral — the xlsx layer maps Excel's
 * named icon families (3TrafficLights, 3Arrows, …) onto these shapes + colours.
 */
export type CellIconShape =
  | 'circle'
  | 'square'
  | 'diamond'
  | 'triangleUp'
  | 'flatTriangleUp'
  | 'flatTriangleDown'
  | 'triangleRight'
  // The middle one of 3Triangles.
  | 'dash'
  | 'arrowUp'
  | 'arrowUpRight'
  | 'arrowRight'
  | 'arrowDownRight'
  | 'arrowDown'
  | 'flag'
  // Symbols families (3Symbols / 3Symbols2): a check / exclamation / cross mark.
  | 'check'
  | 'cross'
  | 'exclamation'
  // Meter families: ratings (a signal-strength bar histogram) and quarters (a
  // clock-fill pie), a star that may be half full, and four boxes. All read
  // `fill` for how many units are coloured in.
  | 'bars'
  | 'pie'
  | 'star'
  | 'boxes';
/** One resolved conditional-format icon: its {@link CellIconShape}, colour and fill level. */
export interface CellIcon {
  readonly shape: CellIconShape;
  readonly colorHex: string;
  /** What it stands on: white on a `disc` of its colour, or in a dark `frame`. */
  readonly on?: 'disc' | 'frame';
  /**
   * Meter glyphs (`bars` / `pie` / `star` / `boxes`): how many of `levels` units are filled with
   * `colorHex`; the rest are drawn in a neutral grey. Absent for single glyphs.
   */
  readonly fill?: { readonly filled: number; readonly levels: number };
  /** The size of the letters in its cell, which its own goes by. Absent: 11. */
  readonly lettersPt?: number;
}

/**
 * A sparkline: a mini chart filling the cell, plotting `values` (E-SHEET SC2).
 * Format-neutral — the xlsx layer resolves the data range to a value sequence;
 * the layout renders line / column / win-loss geometry sized to the cell.
 */
export interface CellSparkline {
  readonly kind: 'line' | 'column' | 'winLoss';
  /**
   * A blank/non-numeric cell in the range is a gap (`null`) so x-positions stay
   * aligned: a line breaks across it, a column/win-loss skips its slot.
   */
  readonly values: ReadonlyArray<number | null>;
  readonly colorHex?: string;
}

/**
 * Resolved position of a cell in a vertical merge group (ECMA-376 §17.4.85
 * `vMerge` markers are resolved by the reader): `start` opens a group that at
 * least one cell continues, `middle` / `end` are continuations; undefined =
 * not merged. Continuation cells stay in their rows (they hold the column
 * slot); writers that need an HTML-style rowSpan can derive it by counting a
 * start's middle/end run downwards.
 */
export type CellMerge = 'start' | 'middle' | 'end';

/**
 * Where a cell stands in the box its words are set in, when a page's edge cuts
 * that box. A sheet is laid out whole and then cut into pages (Excel for Mac,
 * probe edge1), so a merged cell on two pages is wrapped in its whole width and
 * aligned in its whole height, and so are words that run on over empty cells.
 */
export interface CellCut {
  /** How far before the cell, or after it where that is less than nothing, the box begins. */
  readonly beforePt: Pt;
  /** How far beyond the cell, and those its text is centred across, the box ends. */
  readonly afterPt: Pt;
  /** How much of the box is over the cell's first row: rows a print area leaves out. */
  readonly abovePt?: Pt;
  /** How much of it is under its last. */
  readonly belowPt?: Pt;
  /** The words may go on before the cell, on another page or on none. */
  readonly comesFromBefore?: true;
  /** …and beyond it, and the cells they run on over. */
  readonly goesOnAfter?: true;
}

/**
 * The rules of a merged cell's top and foot, one for each column it spans. A
 * worksheet leaves every cell of a merged range its own format (§18.3.1.55),
 * and Excel draws on the range's outline what each cell there states for the
 * side it has on it: a first cell with a box alone gives a corner, not a box.
 */
export interface SpannedRules {
  readonly top?: ReadonlyArray<Border | undefined>;
  readonly bottom?: ReadonlyArray<Border | undefined>;
}

/** §17.4.30 `w:tcPr` — a cell's properties: span/merge, chrome, and CF overlays. */
export interface CellProperties {
  readonly width?: Pt;
  /**
   * §17.4.72 `w:tcW w:type="pct"` — the cell's preferred width as a share of
   * the table (`w`/5000). Held apart from {@link width} because a percentage
   * cannot be resolved until the table's own width is known.
   */
  readonly widthFraction?: number;
  /** §17.18.90 ST_TblWidth — which of the two above the cell actually declared. */
  readonly widthType?: 'auto' | 'dxa' | 'pct' | 'nil';
  readonly colSpan?: number;
  readonly merge?: CellMerge;
  readonly borders?: CellBorders;
  readonly margins?: CellMargins;
  /**
   * How many of the spanned columns the cell's own PAINT covers, when that is
   * fewer than `colSpan`.
   *
   * Text overflow is modelled as a span — a cell whose value does not fit runs
   * across the empty neighbours to its right — but Excel runs the TEXT over an
   * unpainted cell without painting it. With one width for both, a filled cell
   * carried its fill along: 54436.xlsx ran its pivot header's blue a whole
   * column past the pivot. Absent ⇒ the paint covers the whole span, which is
   * what a merge wants.
   */
  readonly paintColumns?: number;
  /**
   * The paint covers the LAST {@link paintColumns} of the span rather than the
   * first. A sheet that reads from the right runs a cell's text over the
   * neighbours on its left, so the cell the paint belongs to ends the span.
   */
  readonly paintAtEnd?: boolean;
  /**
   * The rules along the top and the foot of a merged cell where they differ
   * from column to column (see {@link SpannedRules}). {@link borders} holds the
   * first column's, for an output that draws a side of a cell only whole.
   */
  readonly spannedRules?: SpannedRules;
  readonly shading?: CellShading;
  readonly dataBar?: CellDataBar;
  readonly icon?: CellIcon;
  readonly sparkline?: CellSparkline;
  /**
   * A data-validation `list` cell (E-SHEET SV1): the renderer paints an in-cell
   * dropdown affordance at the cell's right edge (a small button + ▾ glyph).
   */
  readonly dropdown?: boolean;
  /**
   * A note or comment on the cell, as a WINDOW flags it (E-SHEET W7): a small
   * triangle in the cell's top corner, the note's text shown on hover where
   * the medium can. Set by screen projections only — paper never shows it.
   */
  readonly noteFlag?: CellNoteFlag;
  /**
   * The cell's text is not allowed to wrap: it renders on one line and whatever
   * does not fit the cell box is cut, as a spreadsheet cell without `wrapText`
   * does. Only the paginated layout honours it — an HTML view has no page edge
   * to clip against and lets the browser decide.
   */
  readonly noWrap?: boolean;
  /**
   * How far that one line may run on out of the cell, in grid columns: over
   * cells that hold nothing, to its left and to its right. They stay cells of
   * their own, their grounds lie under the words, and a rule the words cross is
   * not drawn. Absent ⇒ the line is cut at the cell's own edges.
   */
  readonly textRoom?: { readonly before: number; readonly after: number };
  /**
   * §18.18.40 `centerContinuous` — how many of the cells after it the cell's
   * text is centred across together with its own, and wraps in where it wraps.
   * They are empty, stay cells of their own with their grounds, and no rule
   * stands between them. {@link textRoom} counts from the last of them.
   */
  readonly textAcross?: number;
  /**
   * §18.18.82 — the line of accounts under a worksheet's text: under the last of its
   * lines, as wide as the cell between its margins, whatever the words are and wherever
   * they stand. One line `depthPt` deep, or two with as much between them.
   */
  readonly accountsRule?: {
    readonly double: boolean;
    readonly depthPt: Pt;
    readonly colorHex: string;
  };
  /**
   * The cell is a part of a sheet's box that the edge of a page, or of the print
   * area, cuts: its words are those of the whole box, set and aligned in all of
   * it, and it shows the ones that stand over it (see {@link CellCut}).
   */
  readonly cut?: CellCut;
  /**
   * The row does not grow for the cell: what of its text the rows it stands in
   * have no room for is cut. So Excel treats every merged cell, also in a row
   * whose height the file does not state.
   */
  readonly leavesRowHeight?: true;
  /**
   * §17.4.21 `w:hideMark` — the cell's end-of-cell mark is not counted when the
   * row's height is measured, so an EMPTY cell that says so adds nothing at all.
   */
  readonly hideMark?: boolean;
  /**
   * The cell holds a NUMBER under a format of its own, so it may not be shown
   * truncated: a date cut to "4/30/201" is not a shorter date, it is the wrong
   * one. Excel and LibreOffice fill such a cell with `#` instead, which says
   * "widen me" and cannot be misread. Text is exempt — a clipped word is still
   * recognisably that word.
   */
  readonly hashOnOverflow?: boolean;
  /**
   * The cell holds a number its column has room for, by the width of the digits
   * of the font it names. Where the face that draws it is wider, its digits are
   * set narrower and none is cut: 8.3333 without its first is 3.3333.
   */
  readonly wholeNumber?: boolean;
  /**
   * The cell shows a row of `#` across its box, whatever its text says: a
   * number no section of a conditional format admits (§18.8.31), which Excel
   * shows that way however wide the column. The text stays the number, for a
   * medium that has no box.
   */
  readonly showHashes?: boolean;
  /**
   * Where the cell's content sits in a box taller than itself. A spreadsheet
   * cell defaults to `'bottom'` — §18.8.1, and both Excel and LibreOffice do it
   * — which is visible on any row taller than its text. Absent ⇒ the top, which
   * is a word-processor table's default.
   */
  readonly verticalAlign?: 'top' | 'center' | 'bottom';
  /**
   * §17.4.71 `w:textDirection` / §21.1.3.17 `a:tcPr@vert` — the cell's text is
   * turned a quarter: `vert` reads top-to-bottom (turned clockwise), `vert270`
   * bottom-to-top. Its lines then run along the cell's HEIGHT and stack across
   * its width, which is what makes a narrow header column readable.
   */
  readonly textDirection?: 'vert' | 'vert270';
  /**
   * §17.4.71 `tbRlV` and `tbLrV`, §21.1.3.17 `eaVert` and `mongolianVert` — the East
   * Asian letters of a `vert` cell stand upright. They are drawn turned with the
   * others, which is reported as a loss.
   */
  readonly uprightEastAsian?: true;
  /**
   * Where a turned cell's lines break. `'row'`: at the height of the cell's rows,
   * less the cell's top and bottom margins, a word too long for it broken inside —
   * PowerPoint's rule for a slide table, whose rows are as high as they state or as
   * their level text needs. Absent: at the height the row of a Word table comes to,
   * and elsewhere nowhere, the row growing to the longest line.
   *
   * Under `'row'` the cell's {@link verticalAlign} places the stack of turned
   * lines ACROSS the cell, from the side the lines' tops face: `top` against
   * the right margin of a cell read downwards (`vert`) and the left of one
   * read upwards, `bottom` against the other, `center` between; a stack wider
   * than the cell keeps that place and runs out past the far side (probes
   * i8p, i8r).
   */
  readonly turnedMeasure?: 'row';
  /**
   * §21.1.3.17 `a:tcPr@vert="wordArtVert"` — the cell's characters stand
   * upright, one under another, in columns that run from left to right. Each
   * stands in a square slot 7/6 of its face's Windows line deep; a column
   * holds what fits the height the row states, less the cell's margins, and
   * breaks at a word where it can and inside one where it cannot, the row
   * keeping its height. The cell's {@link verticalAlign} places the columns
   * across it, `top` at the left (PowerPoint, probes i8v, i8w).
   */
  readonly stacked?: true;
  /**
   * §18.8.1 `textRotation` — a worksheet cell's text is turned (see
   * {@link TurnedCellText}). Its paragraphs are the text as it reads; who has
   * no turned text sets them level.
   */
  readonly turnedText?: TurnedCellText;
}

/**
 * §18.8.1 `textRotation` — how a worksheet cell's text is turned, as Excel sets
 * it (measured in Excel for Mac, probes trA to trD). The cell's
 * {@link CellProperties.verticalAlign} goes on placing it down the row.
 */
export interface TurnedCellText {
  /**
   * How far it is turned, in degrees counter-clockwise: 90 reads up the cell,
   * -90 down it, never 0. `'stacked'` (255): the letters stand upright, one
   * under another.
   */
  readonly turn: number | 'stacked';
  /** Where the text stands between the sides of the cell. */
  readonly across: 'left' | 'center' | 'right';
  /** How far it is indented from the side it stands against. */
  readonly indent?: Pt;
  /**
   * Where the lines of text that wraps break: `'row'` at the height the row
   * states, `'cell'`, in a row that states none, so that as few stand under
   * one another as the cell's width has room for. Absent: nowhere.
   */
  readonly wraps?: 'row' | 'cell';
  /**
   * The cell leans with its text: its sides, its top and its ground run along
   * the slope from the row's foot (see `leanedRow`). Excel leans a cell that
   * holds text turned by less than a quarter and has a ground or a rule of its
   * own; never a merged one. The cell's shading and borders are those it would
   * have upright, for who cannot lean it.
   */
  readonly leans?: true;
}

/** §17.4.81 `w:trPr` — a table row's properties: height, split/header flags. */
export interface RowProperties {
  readonly height?: Pt;
  readonly heightRule?: 'auto' | 'atLeast' | 'exact';
  readonly cantSplit?: boolean;
  readonly isHeader?: boolean;
  /**
   * §17.4.20 `w:hidden` — the row's own mark is hidden, so that a row whose
   * text and marks are all hidden is left out whole (see `withoutHiddenText`);
   * one that states it over text that shows is printed as any other.
   */
  readonly hidden?: boolean;
  /**
   * §17.4.14 `w:gridBefore` — how many grid columns the row leaves empty
   * before its first cell, which is how a row starts part-way across a table.
   */
  readonly gridBefore?: number;
  /**
   * §17.4.15 `w:gridAfter` — how many grid columns the row says it leaves empty
   * after its last cell. A row may also stop short and say nothing, which
   * LibreOffice sets otherwise; the layout sets both alike.
   */
  readonly gridAfter?: number;
  /**
   * §17.4.27 `w:jc` — where the row stands across the page, where it says so
   * itself. The layout sets it by its table's; a written `.docx` states it
   * again, for LibreOffice sets such a row's `gridBefore` otherwise.
   */
  readonly alignment?: 'left' | 'center' | 'right';
  /**
   * Force this row to begin a new page (xlsx manual `<rowBreaks>`). The renderer
   * flushes the page before the row, then repeats any leading header rows.
   */
  readonly pageBreakBefore?: boolean;
  /**
   * §17.4.7 `w:cnfStyle` — the conditional formats of the table style this row
   * takes, whatever its position says. Word's calendar templates give a SECOND
   * header row `w:firstRow="1"` so it is painted like the first.
   */
  readonly conditional?: RowConditionalFormat;
  /**
   * Where a spreadsheet row's top stands on its sheet, measured down from the
   * sheet's first row in the frame its table's drawings are placed in (see
   * {@link TableOverlay}). A row the sheet does not have — the printed column
   * letters — carries none.
   */
  readonly sheetTopPt?: Pt;
  /**
   * A worksheet's row that has nothing of its own in this table, only words that
   * may run into it from a cell on another page ({@link CellCut}). At the
   * table's end it is not there where none of them come so far.
   */
  readonly ifReached?: true;
  /**
   * The sheet's title columns, repeated beside this page's own, hold something
   * in the row: it prints wherever the page does, its own columns empty or not.
   */
  readonly holdsTitles?: true;
}

/**
 * How far a worksheet's table is a guess: its projection has only an estimate of
 * how wide a cell's words are, and the layout, which measures them, takes away
 * the columns and rows they do not reach ({@link RowProperties.ifReached}). A
 * table nothing is left of prints no page.
 */
export interface TableReach {
  /**
   * How many of the last grid columns are past all that the sheet holds, for
   * words that run on out of it.
   */
  readonly spareColumns: number;
  /** They are the first ones: the sheet reads from the right. */
  readonly atStart?: true;
  /**
   * How many grid columns at the other end repeat the sheet's title columns:
   * words in them hold no page ({@link TableOverlay.titles}).
   */
  readonly titleColumns?: number;
  /** The table after this one is the rest of the same rows. */
  readonly goesOn?: true;
}

/** §17.4.7 — the row-level conditional-format flags a `w:cnfStyle` declares. */
export interface RowConditionalFormat {
  readonly firstRow?: boolean;
  readonly lastRow?: boolean;
}

/**
 * §17.4.62 `w:tblLook` — which of the table style's conditional formats apply.
 * Modern files carry explicit attributes; legacy files a hex bitmask (both
 * parsed). Band flags are negative ("no band") per the spec.
 */
export interface TableLook {
  readonly firstRow?: boolean;
  readonly lastRow?: boolean;
  readonly firstColumn?: boolean;
  readonly lastColumn?: boolean;
  readonly noHBand?: boolean;
  readonly noVBand?: boolean;
}

/** §17.4.60 `w:tblPr` — a table's properties: style ref, width/layout, chrome. */
export interface TableProperties {
  /**
   * §17.7.6 — raw reference to a table style (resolved by the reader's
   * `resolveTableStyles` transform; round-trip material afterwards).
   */
  readonly styleId?: string;
  readonly look?: TableLook;
  /** What of the table is there only for words that may run into it. */
  readonly reach?: TableReach;
  readonly widthPt?: Pt;
  readonly widthFraction?: number; // tblW type=pct: w/5000 (1.0 = full content width)
  readonly widthType?: 'auto' | 'dxa' | 'pct' | 'nil';
  readonly layout?: 'auto' | 'fixed';
  readonly defaultCellMargins?: CellMargins;
  /**
   * `false` where Word keeps a table that states no indent within the column
   * even in a document of Word 2010 and earlier, where others stand out of it
   * by their first cell's margin: one whose style, or the package's default
   * one, states no indent either, not even 0, or that falls under none.
   */
  readonly legacyOutdent?: boolean;
  readonly borders?: CellBorders;
  /**
   * A worksheet's gridlines as its WINDOW draws them (§18.3.1.87), where the
   * sheet was projected for a screen: the line a cell's edge takes when no
   * border claims it — but not around a filled cell, whose fill covers them.
   * A screen-only hint: the paginated layout draws a grid only where the
   * sheet PRINTS one, and that comes as `borders`.
   */
  readonly gridlines?: Border;
  /**
   * How high a row of a worksheet gets that grows with its text: what of the text
   * stands below is cut. A row that states a greater height has it.
   */
  readonly tallestRow?: Pt;
  /**
   * ECMA-376 §17.4.27 (`w:jc`) / xlsx `<printOptions horizontalCentered>`.
   * Centers or right-aligns a table narrower than the content width; absent ⇒ left.
   */
  readonly alignment?: 'left' | 'center' | 'right';
  /**
   * §17.4.1 `w:bidiVisual` — the table reads from right to left. Its rows hold
   * the cells as they are drawn, the leftmost first, whatever this says; it
   * tells which side the table begins at: Word stands it at the right, takes
   * {@link indentPt} from there, and turns {@link alignment} round.
   */
  readonly rightToLeft?: boolean;
  /**
   * §17.4.65 `w:tblInd` — how far the table's leading edge stands in from the
   * text margin. Distinct from {@link alignment}, which shares out the slack a
   * narrow table leaves.
   */
  readonly indentPt?: Pt;
  /**
   * §17.4.58 `w:tblpPr` — the table FLOATS: it is placed at an anchor of its
   * own and the text runs past it, exactly as an anchored drawing does. Read
   * into the same {@link FloatAnchor} the drawings use.
   */
  readonly float?: FloatAnchor;
  /**
   * A sticky-pane hint from a frozen worksheet view (E-SHEET SE3): the first
   * `rows` rows / `cols` columns stay pinned while the rest scrolls. Consumed
   * only by the HTML writer (an interactive target); PDF/SVG ignore it.
   */
  readonly frozen?: { readonly rows: number; readonly cols: number };
}

/** §17.4.66 `w:tc` — a table cell: its {@link CellProperties} and block content. */
export interface TableCell {
  readonly properties: CellProperties;
  readonly content: ReadonlyArray<BodyElement>;
}

/** §17.4.79 `w:tr` — a table row: its {@link RowProperties} and cells. */
export interface TableRow {
  readonly properties: RowProperties;
  readonly cells: ReadonlyArray<TableCell>;
}

/**
 * §17.4.38 `w:tbl` — a table: its {@link TableProperties}, the `w:tblGrid`
 * column widths (`grid`), and its rows.
 */
export interface Table {
  readonly native?: NativeBag;
  readonly properties: TableProperties;
  readonly grid: ReadonlyArray<Pt>;
  readonly rows: ReadonlyArray<TableRow>;
  /** The drawings that lie over a spreadsheet grid and print with it. */
  readonly overlay?: TableOverlay;
}

/**
 * §20.5 — a spreadsheet's drawings over the part of the sheet one table
 * prints. A drawing is anchored to cells, not to paper: each page the table
 * spans shows the part of every drawing that lies over the rows and columns it
 * prints, and cuts it off where they end — a chart across a page break is
 * printed in two pieces, a drawing in the repeated title rows on every page,
 * and what runs out of the print area not at all. Excel prints a sheet so.
 */
export interface TableOverlay {
  /** Where the sheet's columns this table prints begin, in the drawings' frame. */
  readonly sheetLeftPt: Pt;
  /** How wide those columns run. */
  readonly widthPt: Pt;
  /** Where they stand in the table, from its left edge (past a printed row-number column). */
  readonly leftPt: Pt;
  /**
   * §18.2.5 — the title columns (`_xlnm.Print_Titles`) this table repeats beside
   * them: a second window on the sheet, a drawing over it on every page that
   * repeats them.
   */
  readonly titles?: Pick<TableOverlay, 'sheetLeftPt' | 'widthPt' | 'leftPt'>;
  /** §18.3.1.87 — the sheet reads from the right: its first column stands at the right. */
  readonly mirrored?: boolean;
  /**
   * The drawings, out-of-flow floats placed in the sheet's own frame: `posH`
   * from the sheet's left edge, `posV` from its top, the frame of
   * {@link RowProperties.sheetTopPt}.
   */
  readonly drawings: ReadonlyArray<BodyElement>;
}

/**
 * ECMA-376 Part 1 §20.4.2.8 — a block-level image (`wp:inline` picture extent).
 * EMU = English Metric Units: 914400 per inch (1 pt = 12700 EMU).
 */
/**
 * §20.1.8.55 `a:srcRect` — how much of each edge of the source picture is cut
 * away before it is fitted to its frame, as a fraction of the source (so 0.25
 * on `left` drops its left quarter). Absent edges are zero; one below nought
 * leaves that much more than the picture free in the frame.
 */
export interface ImageCrop {
  readonly left: number;
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
}

export interface ImageBlock {
  /** §20.4.2.3 — present when the drawing is anchored (floating). */
  readonly float?: FloatAnchor;
  /** §17.3.2.41 — the run that holds the drawing is hidden (see `RunProperties.hidden`). */
  readonly hidden?: true;
  readonly resource?: ResourceId;
  /** The picture's own frame, when it has one (see {@link PictureOutline}). */
  readonly outline?: PictureOutline;
  /**
   * §20.1.8.45 `a:outerShdw` — the drop shadow under the picture. Word writes
   * one on every screenshot pasted with a style; drawn nowhere, imgshadow.docx's
   * six stood flat on the page where both references lift them off it.
   */
  readonly shadow?: ShapeShadow;
  /**
   * §14.1.2.10 `@gain`/`@blacklevel` — the contrast and brightness the picture
   * is drawn through, about mid grey: `out = (in - 0.5) * gain + 0.5 + black`.
   * Word washes a watermark out this way.
   */
  readonly wash?: { readonly gain: number; readonly black: number };
  /**
   * §20.1.8.4 `a:alphaModFix` — how opaque the picture is DRAWN, `0..1`; absent
   * is opaque. A layout that lays a photograph behind its text sets it low
   * (ArtisticEffectSample's cover shows one at 52%), and drawn full-strength
   * the words on it are unreadable.
   */
  readonly alpha?: number;
  /** §20.1.8.23 `a:duotone`, §20.1.8.34 `a:grayscl`, §20.1.8.11 `a:biLevel` — the picture in two tones. */
  readonly duotone?: PictureTones;
  /**
   * §20.1.8.16 `a:clrChange` — one colour of the picture replaced by another,
   * or knocked out entirely when the destination states `a:alpha` at zero.
   */
  readonly colorChange?: {
    readonly fromHex: string;
    readonly toHex: string;
    readonly transparent: boolean;
  };
  readonly width: Pt;
  readonly height: Pt;
  /** §20.1.8.55 `a:srcRect` — the part of the source the frame shows. */
  readonly crop?: ImageCrop;
  /** §20.1.7.6 `a:xfrm @rot` — the picture's own rotation (1/60000°, clockwise). */
  readonly rotation60k?: number;
  /** §20.1.7.6 `a:xfrm @flipH/@flipV` — the picture drawn mirrored. */
  readonly flipH?: boolean;
  readonly flipV?: boolean;
  /**
   * `wp14:sizeRelH/V` — a size stated as a share of the page or margins. Kept for
   * the writer: neither Word nor LibreOffice sets a picture by it.
   */
  readonly relativeSize?: RelativeSize;
  /** §20.4.2.6 `wp:effectExtent` — space reserved around the picture (see {@link InlineImage}). */
  readonly effectExtent?: InlineImage['effectExtent'];
  readonly paragraphProperties: ParagraphProperties;
  /**
   * §17.3.2 — the properties of the run that holds the drawing, where it is alone
   * in its paragraph: their size counts in the line it stands on, and so does the
   * raise.
   */
  readonly runProperties?: RunProperties;
  /** `wp:docPr @descr/@title` — alternate text for the tagged-PDF Figure (`/Alt`). */
  readonly altText?: string;
  /** §21.1.2.3.5 `a:hlinkClick` of its name — where a click on the picture leads. */
  readonly link?: LinkTarget;
}

// ECMA-376 Part 1 §20 — DrawingML shapes (wps:wsp inside a w:drawing).
// A standalone shape (a paragraph whose only content is a shape drawing)
// collapses to a ShapeBlock, mirroring ImageBlock; it carries the paragraph's
// properties for block spacing / alignment.

/**
 * §20.1.10.55 prstGeom path command (custGeom `<a:pathLst>`), in path-space
 * units (`a:path @w/@h`). `quad` is elevated to cubic at layout; `arc` uses the
 * DrawingML angle convention (1/60000°, clockwise, y-down) and is converted
 * to beziers by the geometry layer.
 */
export type CustomPathCmd =
  | { readonly cmd: 'move'; readonly x: number; readonly y: number }
  | { readonly cmd: 'line'; readonly x: number; readonly y: number }
  | {
      readonly cmd: 'cubic';
      readonly x1: number;
      readonly y1: number;
      readonly x2: number;
      readonly y2: number;
      readonly x: number;
      readonly y: number;
    }
  | {
      readonly cmd: 'quad';
      readonly x1: number;
      readonly y1: number;
      readonly x: number;
      readonly y: number;
    }
  | {
      readonly cmd: 'arc';
      readonly wR: number;
      readonly hR: number;
      readonly stAng: number;
      readonly swAng: number;
    }
  | { readonly cmd: 'close' };

/**
 * §20.1.9.8 `custGeom` — a custom geometry: its path-space extent
 * (`pathWidth`/`pathHeight`) and the {@link CustomPathCmd} list that draws it.
 */
export interface CustomGeometry {
  readonly pathWidth: number;
  readonly pathHeight: number;
  readonly commands: ReadonlyArray<CustomPathCmd>;
  /** Filled by the even-odd rule, as Office fills a DrawingML path; absent, by the nonzero one. */
  readonly evenOdd?: true;
}

/**
 * §20.1.9.11 `a:gd` — a value of a geometry by name: an adjust value or a guide,
 * with the formula it is worked out by (§20.1.10.27).
 */
export interface ShapeGuide {
  readonly name: string;
  readonly formula: string;
}

/**
 * A place in a {@link FormulaPath} as the file has it: a number, the name of a
 * {@link ShapeGuide}, or one of the names every shape has (`w`, `hc`, `ssd8`).
 */
export type GuidePlace = string;

/** One command of a {@link FormulaPath}, its places as the file has them. */
export type FormulaPathCmd =
  | {
      readonly cmd: 'move' | 'line' | 'quad' | 'cubic';
      readonly points: ReadonlyArray<{ readonly x: GuidePlace; readonly y: GuidePlace }>;
    }
  | {
      readonly cmd: 'arc';
      readonly wR: GuidePlace;
      readonly hR: GuidePlace;
      readonly stAng: GuidePlace;
      readonly swAng: GuidePlace;
    }
  | { readonly cmd: 'close' };

/** §20.1.9.15 `a:path` — one path of a {@link FormulaGeometry}. */
export interface FormulaPath {
  /** `@w` — the width its places are counted in; absent, the shape's own, in EMU. */
  readonly width?: number;
  /** `@h` — the same for its height. */
  readonly height?: number;
  /** §20.1.10.37 `@fill` — absent, the shape's fill as it is. */
  readonly fillMode?: 'none' | 'lighten' | 'lightenLess' | 'darken' | 'darkenLess';
  /** `@stroke="0"` — the shape's line does not follow this path. */
  readonly unstroked?: true;
  readonly commands: ReadonlyArray<FormulaPathCmd>;
}

/**
 * §20.1.9.8 `custGeom` as the file states it, for a geometry that needs the size
 * of its shape to be drawn, or that has more than one plain path: its values, its
 * text rectangle and its paths.
 */
export interface FormulaGeometry {
  /** §20.1.9.5 `a:avLst`. */
  readonly adjust: ReadonlyArray<ShapeGuide>;
  /** §20.1.9.12 `a:gdLst`, each worked out from those before it. */
  readonly guides: ReadonlyArray<ShapeGuide>;
  /** §20.1.9.22 `a:rect`; absent, the shape's box. */
  readonly textRect?: {
    readonly left: GuidePlace;
    readonly top: GuidePlace;
    readonly right: GuidePlace;
    readonly bottom: GuidePlace;
  };
  /** §20.1.9.16 `a:pathLst`, each painted over the one before it. */
  readonly paths: ReadonlyArray<FormulaPath>;
}

/** §20.1.9.18 `prstGeom` / §20.1.9.8 `custGeom` — a shape's geometry source. */
export interface ShapeGeometry {
  readonly kind: 'preset' | 'custom';
  readonly preset?: string; // kind==='preset', e.g. 'roundRect'
  readonly adjust?: ReadonlyMap<string, number>; // a:gd name → raw val (usually 0..100000)
  readonly custom?: CustomGeometry; // kind==='custom', one path in numbers
  readonly formulas?: FormulaGeometry; // kind==='custom', any other
}

/** A shape's fill mode (`a:noFill`/`a:solidFill`/`a:gradFill`/`a:blipFill`). */
export type ShapeFillKind = 'none' | 'solid' | 'gradient' | 'picture';

/** A shape's fill: none, a solid colour, a {@link ShapeGradient}, or a picture. */
export interface ShapeFill {
  readonly kind: ShapeFillKind;
  readonly colorHex?: string; // resolved 6-hex (kind==='solid')
  /** §20.1.8.47 `a:pattFill` — a hatch, of which {@link colorHex} is the tint it comes to. */
  readonly ofPattern?: true;
  readonly gradient?: ShapeGradient; // kind==='gradient' (a:gradFill, EP16)
  /**
   * §14.1.2.5 `@type="tile"` — the picture REPEATS at its own size rather than
   * stretching over the box. A parchment behind a page, a texture behind a
   * text box: stretched, such a fill is a blur where it should be a pattern.
   */
  readonly tiled?: boolean;
  /**
   * The size ONE copy of a tiled fill occupies, when the shape states it —
   * MS-ODRAW §2.3.7.11/.12 `fillWidth` / `fillHeight`. Absent, a tile is the
   * picture at its own resolution, which is the default both formats give.
   */
  readonly tileSizePt?: { readonly widthPt: number; readonly heightPt: number };
  /**
   * §20.1.8.58 `a:tile @sx @sy` — how far the picture is scaled BEFORE it is
   * repeated, as fractions of its own size (1 = 100 %). A texture halved tiles
   * four times as often, and read as a plain repeat it tiles once.
   */
  readonly tileScale?: { readonly sx: number; readonly sy: number };
  /**
   * Where the grid of copies is anchored. DrawingML pins it to the shape's
   * top-left corner (§20.1.8.58 `a:tile @algn`, which defaults to `tl`); an
   * MS-ODRAW texture fill (§2.3.7.13 `fillOriginX`/`fillOriginY`, both
   * defaulting to nothing) centres it on the shape instead. It only shows when
   * the copies do not divide the box evenly — and it shows most when ONE copy
   * is larger than the box, where the difference is which part of the picture
   * is visible at all.
   */
  readonly tileFromCentre?: boolean;
  /**
   * §20.1.8.58 `a:tile @algn` — how far across and down the box a first copy
   * stands, where that is neither the top-left corner nor the middle, which
   * `tileFromCentre` says: 0, a half or 1. The others go on from it.
   */
  readonly tileAnchor?: { readonly x: 0 | 0.5 | 1; readonly y: 0 | 0.5 | 1 };
  /** §20.1.8.58 `a:tile @tx @ty` — how far that first copy is moved from there. */
  readonly tileOffsetPt?: { readonly x: number; readonly y: number };
  /** §20.1.8.58 `a:tile @flip` — every second copy across, down or both ways is mirrored. */
  readonly tileFlip?: 'x' | 'y' | 'xy';
  /**
   * §20.1.8.14 `a:blipFill` — the picture painted across the shape's box. A
   * DrawingML picture IS a shape with one of these, which is how a `pic:pic`
   * inside a group reaches the page.
   */
  readonly imageResource?: ResourceId;
  /**
   * §20.1.8.30 `a:stretch/a:fillRect` (or an `a:srcRect` beside it) — the part
   * of the picture the box shows, as the fractions cut from each side.
   */
  readonly imageCrop?: ImageCrop;
  /**
   * §20.1.8.30 `a:stretch/a:fillRect` with POSITIVE insets — the part of the
   * shape's box the picture is stretched into, as fractions of that box. A
   * slide backed by a picture inset 55 % from the left shows it in the corner,
   * not across the slide (corpus: tdf153466.pptx). Negative insets are the
   * other case entirely — the picture zooming past the box — and read as a
   * crop of the source.
   */
  /**
   * §20.1.8.23 `a:duotone` — the picture recoloured into two tones: its dark
   * end becomes the first colour, its light end the second. An Office theme
   * that ships a photograph tints it this way, so a deck whose background is a
   * brown ridged texture is stored as a grey one (corpus: themes.pptx).
   */
  readonly duotone?: PictureTones;
  /** §20.1.8.42 `a:lum` — the picture brighter, darker or of another contrast. */
  readonly wash?: { readonly gain: number; readonly black: number };
  /**
   * §20.1.8.14 `a:blipFill@rotWithShape="0"` — the picture stays level when the
   * shape it fills is turned. Absent, it turns and is mirrored with the shape.
   */
  readonly imageHeldToPage?: true;
  /**
   * The shape is a picture cut to an outline (§19.3.1.37 `p:pic`), which LibreOffice
   * turns and mirrors with its frame, as it does no picture that fills a shape.
   */
  readonly ofPicture?: true;
  readonly imageFillRect?: {
    readonly left: number;
    readonly top: number;
    readonly right: number;
    readonly bottom: number;
  };
  /**
   * §20.1.2.3.1 `a:alpha` / §14.1.2.5 `@opacity` — how opaque the fill is,
   * `0..1`. Absent is opaque. The colour above is the fill's own, NOT composited
   * over the paper: what is behind the shape shows through it.
   */
  readonly alpha?: number;
}

/** §20.1.10.49 ST_PresetLineDashVal — a shape outline's preset dash pattern. */
export type ShapeDash =
  | 'solid'
  | 'dot'
  | 'dash'
  | 'dashDot'
  | 'lgDash'
  | 'lgDashDot'
  | 'lgDashDotDot'
  | 'sysDash'
  | 'sysDot'
  | 'sysDashDot'
  | 'sysDashDotDot';

/** §20.1.2.2.24 `a:ln` — a shape's outline (stroke). */
export interface ShapeLine {
  readonly width?: Pt; // a:ln @w; default 0.75pt
  readonly colorHex?: string; // resolved 6-hex
  readonly dash?: ShapeDash; // a:prstDash @val
  /**
   * §20.1.8.21 `a:custDash` — the author's own pattern: dash/space lengths as
   * MULTIPLES of the line width, in the order they are drawn.
   */
  readonly customDash?: ReadonlyArray<number>;
  readonly cap?: 'flat' | 'round' | 'square'; // a:ln @cap (flat=butt)
  readonly fill?: 'solid' | 'none'; // a:ln/a:noFill ⇒ no visible stroke
  /** §20.1.10.15 `a:ln @cmpd` — lines side by side in its width, of which one of that width is drawn; `sng` is one. */
  readonly compound?: 'sng' | 'dbl' | 'thickThin' | 'thinThick' | 'tri';
  /** `a:ln/a:gradFill`, `a:ln/a:pattFill` — what it is painted with, {@link colorHex} being the mean. */
  readonly painted?: 'gradient' | 'pattern';
  /** §20.1.2.3.1 `a:alpha` on the line's colour — how opaque the stroke is, `0..1`. */
  readonly alpha?: number;
  /** §20.1.8.38 `a:headEnd` — the decoration at the line's first point. */
  readonly headEnd?: LineEnd;
  /** §20.1.8.57 `a:tailEnd` — the decoration at the line's last point. */
  readonly tailEnd?: LineEnd;
}

/**
 * §20.1.8.38 / §20.1.8.57 — an arrowhead (or other decoration) at one end of a
 * line: its shape plus the width and length steps `ST_LineEndWidth` /
 * `ST_LineEndLength` name.
 */
export interface LineEnd {
  readonly type: 'triangle' | 'stealth' | 'diamond' | 'oval' | 'arrow';
  readonly width?: 'sm' | 'med' | 'lg';
  readonly length?: 'sm' | 'med' | 'lg';
}

/**
 * `wp14:sizeRelH` / `wp14:sizeRelV` — the drawing's size as a PERCENTAGE of
 * the page or the margins rather than the extent beside it. Word 2010 writes
 * it in the `wp14` namespace, with the extent as the fallback for readers that
 * do not know it.
 */
export interface RelativeSize {
  readonly widthPct?: number; // 0..1
  /**
   * §20.4.3.6 ST_SizeRelFromH — what the percentage is OF. `margin` is the text
   * area; the rest are the bands around it, and a drawing sized against one is
   * a fraction of that band alone (tdf123324 asks for 150% of the top margin).
   */
  readonly widthFrom?: 'margin' | 'page' | 'leftMargin' | 'rightMargin';
  readonly heightPct?: number;
  /** §20.4.3.7 ST_SizeRelFromV — the vertical twin. */
  readonly heightFrom?: 'margin' | 'page' | 'topMargin' | 'bottomMargin';
}

/** §20.1.7.6 `a:xfrm` — a shape's rotation (1/60000°, clockwise) + flips. */
export interface ShapeTransform {
  readonly rotation60k?: number;
  readonly flipH?: boolean;
  readonly flipV?: boolean;
}

/**
 * §21.1.2.1.1 `a:bodyPr @numCol`, `@spcCol` and `@rtlCol` — a shape's text in
 * columns side by side, each filled down to the foot of the box before the next.
 */
export interface TextColumns {
  /** How many, 2 to 16. */
  readonly count: number;
  /** The room between two of them, none where nothing states it. */
  readonly gap?: Pt;
  /** The first stands at the right. */
  readonly rightToLeft?: boolean;
}

/** `wps:txbx` (`w:txbxContent`) + `wps:bodyPr` — text inside a shape. */
export interface ShapeTextBody {
  readonly content: ReadonlyArray<BodyElement>;
  readonly insetLeft?: Pt;
  readonly insetTop?: Pt;
  readonly insetRight?: Pt;
  readonly insetBottom?: Pt;
  readonly anchor?: 't' | 'ctr' | 'b'; // vertical anchor
  /**
   * §21.1.2.1.1 `a:bodyPr @anchorCtr` — the text's own bounds, as wide as its
   * widest line, stand in the middle of the box, and each line is aligned
   * within them: a left-aligned word in a wide box stands in its middle. A
   * .ppt says so in its anchorText ([MS-ODRAW] MSOANCHOR, the *Centered
   * kinds).
   */
  readonly anchorCtr?: boolean;
  /**
   * §21.1.2.1.1 `a:bodyPr @rot` — a turn of the words alone, on top of the
   * shape's: half a turn sets the words of a box flipped top to bottom upright
   * again (tdf165261.pptx's pyramid).
   */
  readonly rotation60k?: number;
  /**
   * §20.1.5.5 `a:camera`, `a:rot @rev` — how far the words are turned, clockwise,
   * about the middle of their own block by a camera that looks straight at them.
   */
  readonly cameraTurn60k?: number;
  /**
   * §20.1.2.1.1 `a:bodyPr @wrap="none"` — the lines run as far as their words
   * do, whatever the box's width. A label placed where a page set it is sized
   * to the words it was measured from, and set in a face a little wider it
   * broke inside its one word.
   */
  readonly noWrap?: boolean;
  /**
   * §21.1.2.1.1 `a:bodyPr @spcFirstLastPara` — the space before the first paragraph and the one
   * after the last count, which the drawing engine leaves out (see `outerSpaces`).
   */
  readonly keepsOuterSpace?: true;
  /** The columns the text is set in, where it is more than one. */
  readonly columns?: TextColumns;
  /**
   * §20.1.10.83 ST_TextVerticalType (`a:bodyPr @vert`) — text set along the
   * box's long axis rather than across it. `vert` reads top-to-bottom (turned a
   * quarter clockwise), `vert270` bottom-to-top.
   */
  readonly vertical?: 'vert' | 'vert270';
  /**
   * §20.1.10.83 `eaVert` and `mongolianVert` — in lines that run down, the East
   * Asian letters stand upright and only the others are turned. They are drawn
   * turned like the others.
   */
  readonly uprightEastAsian?: true;
  /**
   * §20.1.10.55 `a:bodyPr @upright` — the words stay level however far the
   * shape is turned. bnc762542.xlsx turns each legend label a quarter and asks
   * for this, and every reader draws those labels lying flat.
   */
  readonly upright?: boolean;
  /**
   * §20.1.10.28 `a:spAutoFit` — the SHAPE follows its text: its height is
   * whatever the text needs, whatever the stated box says.
   */
  readonly autoFit?: boolean;
  /**
   * The insets stand in from the box's own edge, not from its outline's inner
   * edge as a Word text box's do: DrawingML text (`a:txBody`, a diagram's
   * `dsp:txBody`) that the drawing engine sets rather than Word.
   */
  readonly insetFromEdge?: boolean;
  /**
   * §20.1.4.2.14 — the shape's style has an `a:fontRef` that names no colour.
   * LibreOffice judges the automatic colour of such text by its paragraphs'
   * shading alone, not by the shape's fill.
   */
  readonly fontRefColorless?: true;
  /**
   * What LibreOffice makes of the words of a `.doc`'s shape: a frame of a text
   * box, of the box's size, and none of any other shape. A table keeps clear of
   * its frames alone.
   */
  readonly frame?: 'box' | 'none';
  /**
   * Set by the layout, never by a reader: the text names a font no face is had
   * for, and is set in another whose letters may be wider.
   */
  readonly inStandInFace?: true;
  /**
   * §20.1.9.10 `a:prstTxWarp`, §14.1.2.22 `v:textpath` — WordArt: the preset
   * curve the text is bent through (`textPlain` only stretches it), and the
   * `a:avLst` `adj` guide when the file states one. The
   * warped text does not wrap and is stretched to fill the shape's box, so the
   * size its runs state stops deciding how large it is drawn. `textNoShape` is
   * not carried: it is the enumeration's "no warp" member, and a body under it
   * is an ordinary text box.
   *
   * An arch, a circle and a button (`followsPath`) stretch nothing: their text
   * is set along a path at its own size, or at one that fills the path where
   * `fillsPath` says so, as old WordArt was.
   */
  readonly warp?: {
    readonly preset: string;
    readonly adjust?: number;
    readonly fillsPath?: boolean;
  };
  /**
   * §20.1.10.42 `a:normAutofit` — the text SHRINKS to fit the box, and only
   * shrinks: a size that already fits is left alone. `true` is for text nobody
   * has fitted, every box of a diagram laid out from its layout part rather
   * than from a cached drawing. A slide's text is `'in stand-in'`: PowerPoint
   * fitted it and wrote down what it settled on, applied at parse, so it is
   * fitted again only where a face that is not on hand is stood in for by one
   * of other widths, in which it may need more lines. So is the text of a box
   * of an .xls that Excel has made as large as its words (fFitShapeToText).
   */
  readonly shrinkToFit?: boolean | 'in stand-in';
  /**
   * The other boxes of a diagram whose words are of one size with these: as small as the
   * smallest of them all has to be (`op="equ"` on the size a SmartArt layout states).
   */
  readonly sizedWith?: ReadonlyArray<ShapeBlock>;
  /**
   * Excel has made the box as large as its words and keeps it so when they change: the
   * `a:spAutoFit` of a sheet's shape and the fFitShapeToText of an .xls.
   */
  readonly isFitted?: true;
  /**
   * `a:normAutofit @lnSpcReduction` — what the fit took off the spacing of the
   * lines, 0.2 for a fifth of a line. The paragraphs have it taken off already,
   * as PowerPoint takes it; LibreOffice scales their spacing by the rest.
   */
  readonly lineReduction?: number;
  /**
   * `wps:txbx @id` / `wps:linkedTxbx @id @seq` — the chain of boxes this one
   * belongs to. Text that overruns a box continues in the next of its chain;
   * `seq` 0 is the box that holds the words, and the rest carry none of their
   * own.
   */
  readonly chain?: { readonly id: string; readonly seq: number };
  /**
   * `a:bodyPr @vertOverflow` (`clip`, `ellipsis`) and `@horzOverflow` (`clip`)
   * on a sheet's drawing: the text stops at the box. Excel for Mac keeps only
   * the lines whose foot stands above the bottom inset, and always the first,
   * anchors those as though they were all the text, and cuts what they draw
   * at the box's top and foot; under `horizontal`, at its sides too (probes
   * x8j–x8l). Under `ellipsis`, where lines are left out, the last it keeps
   * ends in "…" (probe x8q). The words left out stay in the page's text, unseen.
   *
   * Excel does so with a note, and with a box of an .xls it has no DrawingML
   * copy of, though no file says it (`isExcelsOwn`; probe old1): LibreOffice
   * shows all their lines.
   */
  readonly overflowClip?: {
    readonly isExcelsOwn?: true;
    readonly vertical?: boolean;
    readonly horizontal?: boolean;
    readonly ellipsis?: boolean;
  };
}

/**
 * A block-level DrawingML shape (§20.1): its size, {@link ShapeGeometry}, fill,
 * outline, transform and optional text body. A standalone shape carries the
 * paragraph's properties for block spacing / alignment, mirroring
 * {@link ImageBlock}.
 */
/**
 * §20.1.8.45 `a:outerShdw` — the drop shadow under a shape: how far it is
 * displaced, how soft its edge is, and in what colour. `dxPt`/`dyPt` are the
 * displacement in page coordinates (y grows DOWN), resolved from the spec's
 * polar `dist`/`dir`.
 */
export interface ShapeShadow {
  readonly dxPt: number;
  readonly dyPt: number;
  /** `blurRad` in points; 0 is a hard edge. */
  readonly blurPt: number;
  readonly colorHex: string;
  /** 0..1, from the shadow colour's `a:alpha` (absent ⇒ opaque). */
  readonly alpha: number;
  /** §20.1.8.45 `@rotWithShape` — it turns and is mirrored with the shape. */
  readonly turnsWithShape?: true;
  /** `@sx`, `@sy`, `@kx`, `@ky` and `@algn`, where the shadow is not the shape's own size. */
  readonly warp?: ShadowWarp;
}

/** How a shadow is scaled and skewed, and round which point of the shape. */
export interface ShadowWarp {
  /** The size against the shape's, 1 = the same; below nought it is mirrored. */
  readonly scaleX: number;
  readonly scaleY: number;
  /** The slant in degrees. */
  readonly skewXDeg: number;
  readonly skewYDeg: number;
  /** §20.1.10.53 ST_RectAlignment — the point that stays in its place. */
  readonly align: 'tl' | 't' | 'tr' | 'l' | 'ctr' | 'r' | 'bl' | 'b' | 'br';
}

/**
 * §20.5.2.17 `wpg:wgp` — one member of a drawing group, and where it sits: the
 * offsets are from the group's own top-left corner, already mapped out of the
 * group's child coordinate space.
 */
export interface ShapeGroupChild {
  readonly shape: ShapeBlock;
  readonly xPt: Pt;
  readonly yPt: Pt;
}

/** §20.1.8, §20.1.5 — an effect of a shape or of its words that is read and not drawn, in plain words. */
export type UndrawnEffect =
  | 'glow'
  | 'reflection'
  | 'soft edge'
  | 'inner shadow'
  | 'preset shadow'
  | 'blur'
  | 'fill overlay'
  | 'bevel'
  | '3-D camera'
  | 'shadow';

export interface ShapeBlock {
  /** §20.4.2.3 — present when the drawing is anchored (floating). */
  readonly float?: FloatAnchor;
  /** §17.3.2.41 — the run that holds the drawing is hidden (see `RunProperties.hidden`). */
  readonly hidden?: true;
  readonly width: Pt; // wp:extent cx (fallback a:ext cx)
  readonly height: Pt; // wp:extent cy
  /** §20.5.2.17 — the shapes a group holds, drawn inside its own box. */
  readonly children?: ReadonlyArray<ShapeGroupChild>;
  readonly geometry: ShapeGeometry;
  readonly fill: ShapeFill;
  readonly line?: ShapeLine;
  readonly transform?: ShapeTransform;
  /** `wp14:sizeRelH/V` — a size stated as a share of the page or margins. */
  readonly relativeSize?: RelativeSize;
  readonly text?: ShapeTextBody;
  /**
   * §14.1 — the box was written in VML. LibreOffice reads less of one than Word
   * does: it keeps the size stated beside a share of the page, sets the text at
   * the top whatever its anchor, and only ever grows a box to its text.
   */
  readonly vml?: true;
  /** §20.1.8.45 — the shape's drop shadow, direct or from its style reference. */
  readonly shadow?: ShapeShadow;
  /**
   * The shape is what stands behind this picture, as large as it but for the line
   * round it: its ground, that line, and the shadow the three of them cast.
   */
  readonly behindPicture?: BehindPicture;
  /** §19.3.1.1 `p:bg` — the shape is the ground of its slide: as large as it, and under all that is on it. */
  readonly isSlideGround?: true;
  /** What else it asks for that is not drawn, each of which is a loss. */
  readonly undrawnEffects?: ReadonlyArray<UndrawnEffect>;
  /** §20.4.2.6 `wp:effectExtent` — the space its line keeps round it (see {@link InlineImage}); an anchored one's is its anchor's. */
  readonly effectExtent?: InlineImage['effectExtent'];
  readonly paragraphProperties: ParagraphProperties;
  /**
   * §17.3.2 — the properties of the run that holds the drawing, where it is alone
   * in its paragraph: their size counts in the line it stands on, and so does the
   * raise.
   */
  readonly runProperties?: RunProperties;
  /** `wp:docPr @descr/@title` — alternate text for the tagged-PDF Figure (`/Alt`). */
  readonly altText?: string;
  /** §21.1.2.3.5 `a:hlinkClick` of its name — where a click on the shape leads. Links of its words' own come first. */
  readonly link?: LinkTarget;
}

/**
 * ECMA-376 Part 1 §21.2 — the kind of a DrawingML chart. A chart is referenced
 * from a `w:drawing` (`a:graphicData uri=…/chart` → `c:chart r:id`) and its data
 * lives in a separate chart part (e.g. `word/charts/chart1.xml`). The parsed
 * {@link Chart} is keyed by that relationship id and supplied to the renderer
 * alongside the body (mirroring image bytes), so {@link ChartBlock} only carries
 * the ref.
 */
export type ChartType =
  | 'bar'
  | 'line'
  | 'pie'
  | 'area'
  | 'scatter'
  | 'radar'
  | 'surface'
  | 'unknown';

/**
 * What a chart holds and nothing draws: a part of one, a chart of another kind
 * beside it (`surfacePart`), or a look it is drawn without (`flatBubbles`,
 * `evenTone`, `stretchedPicture`).
 */
export type ChartUndrawn =
  | 'surfacePart'
  | 'dataTable'
  | 'shapes'
  | 'pictureFill'
  | 'evenTone'
  | 'stretchedPicture'
  | 'flatBubbles'
  | 'oneColorLine'
  | 'effects'
  | 'labelKeys';

/** A per-point colour override (`c:dPt`) at series index `idx`. */
export interface ChartDataPoint {
  readonly idx: number;
  readonly colorHex: string; // c:dPt per-point colour override
  /** What the point is filled with, where that is more than one opaque colour; see {@link ChartSeries.fill}. */
  readonly fill?: ShapeFill;
}

/** §21.2.2.211 `c:trendline` — a curve drawn through a series' points. */
export interface ChartTrendline {
  readonly kind: 'linear' | 'exp' | 'log' | 'power' | 'poly' | 'movingAvg';
  /** What the legend calls it; absent, by its kind and its series. */
  readonly name?: string;
  /** §21.2.2.129 — the highest power of a polynomial, 2 to 6; absent, 2. */
  readonly order?: number;
  /** How many points a moving average is taken over; absent, 2. */
  readonly period?: number;
  /** How far it runs on past the last point and before the first, in units of the x axis or categories. */
  readonly forward?: number;
  readonly backward?: number;
  /** Where it is made to cross the value axis. */
  readonly intercept?: number;
  readonly showsEquation?: true;
  readonly showsRSquared?: true;
  /** How it is ruled; what it leaves out is automatic. */
  readonly line?: ChartLineStyle;
  /** §21.2.2.212 `c:trendlineLbl` — how its equation and its R² stand on the page. */
  readonly label?: ChartTrendLabel;
}

/** The words beside a {@link ChartTrendline}. */
export interface ChartTrendLabel {
  /** Words of the author's own, in place of the equation. */
  readonly text?: string;
  /** What its numbers are written in; absent, General. */
  readonly numberFormat?: string;
  readonly style?: ChartTextStyle;
  readonly place?: ChartPlacement;
  readonly box?: ChartBox;
}

/** §21.2.2.55 `c:errBars` — how far off each point of a series may be, drawn through it. */
export interface ChartErrorBars {
  /** §21.2.2.57 — which axis of a scatter they run along; absent, the values'. */
  readonly along?: 'x';
  /** §21.2.2.56 — which side of the point they are on. */
  readonly ends: 'both' | 'plus' | 'minus';
  /**
   * §21.2.2.58 — how long they are: {@link value} itself, or in percent of the point's;
   * as many standard deviations, round the mean of them all; the standard error; or
   * each its own, {@link plus} and {@link minus}.
   */
  readonly by: 'value' | 'percent' | 'deviation' | 'error' | 'custom';
  readonly value?: number;
  /** One for each point, or one for all. */
  readonly plus?: ReadonlyArray<number>;
  readonly minus?: ReadonlyArray<number>;
  /** The cells those come from. */
  readonly plusRef?: string;
  readonly minusRef?: string;
  /** Whether they end without a stroke across. */
  readonly noCap?: true;
  readonly line?: ChartLineStyle;
}

/** One chart data series (`c:ser`): its name, values and colour overrides. */
export interface ChartSeries {
  readonly name?: string;
  /**
   * §21.2.2 — the chart group this series came from, when it is NOT the group
   * that gave {@link Chart.type}. A `c:plotArea` may hold several groups: a
   * combo chart writes `c:barChart` and `c:lineChart` side by side, and reading
   * only the first drops the other's series off the page entirely (57362.xlsx
   * loses its line). Absent ⇒ the series draws as the chart's own type.
   */
  readonly type?: ChartType;
  /**
   * §21.2.2.9 `c:axId` — the series plots against the SECONDARY value axis: its
   * group names a `c:valAx` other than the one the first group uses. 57362.xlsx
   * puts its line on an axis of its own at `axPos="r"`, and plotting it on the
   * primary scale puts every point at the wrong height whenever the two ranges
   * differ.
   */
  readonly secondaryAxis?: boolean;
  /**
   * §21.2.2.84 `c:idx` — the turn the series takes of the colours and markers the
   * chart leaves automatic, where that is not its place in {@link Chart.series}:
   * 47813.xlsx's two are the second and the third, the first being deleted.
   */
  readonly turn?: number;
  readonly values: ReadonlyArray<number>; // c:val/c:yVal numCache (idx-ordered, gaps → 0)
  /**
   * The points of {@link ChartSeries.values} that have no value — a cell left
   * empty, a point the cache leaves out, a scatter's point with no x — held
   * there as 0. Read only where the chart's {@link Chart.dispBlanksAs} says how
   * such points plot, or a {@link Chart.dataTable} has them empty.
   */
  readonly blanks?: ReadonlyArray<number>;
  /**
   * The points whose cell is `#N/A`, held in {@link ChartSeries.values} as 0.
   * Nothing is plotted there and a line runs straight past, whatever
   * {@link Chart.dispBlanksAs} says of an empty cell.
   */
  readonly notAvailable?: ReadonlyArray<number>;
  /**
   * §21.2.2.121 — the number format of the cells the values came from, as their
   * cache keeps it (`c:formatCode`), and the format of each point that has
   * another: what data labels that state none are written in.
   */
  readonly numberFormat?: string;
  readonly pointNumberFormats?: ReadonlyArray<{
    readonly idx: number;
    readonly formatCode: string;
  }>;
  readonly xValues?: ReadonlyArray<number>; // c:xVal numCache (scatter — paired with values)
  /**
   * §21.2.2.22 `c:bubbleSize` — how large the bubble of each point is, by the
   * same index as {@link ChartSeries.values}: 0 where the file states none,
   * below zero where {@link ChartBubbles.showNegative} decides.
   */
  readonly bubbleSizes?: ReadonlyArray<number>;
  /**
   * §21.2.2.227 `c:varyColors` of its group — whether each point that names no
   * colour, of a series that names none, takes its own turn of the colours, and
   * a key of its own in the legend. Absent, a slice of a pie does and nothing
   * else; a bar and a bubble do where the only series of a group says `true`.
   */
  readonly varyColors?: boolean;
  /**
   * §21.2.2.86 `c:invertIfNegative` — its bars below zero have their fill turned
   * round: {@link ChartSeries.negativeHex} for a colour, a gradient from its
   * other end. Bubbles are white below zero whatever it says ([MS-OI29500]).
   */
  readonly invertsNegative?: boolean;
  /** §21.2.2.177 `c:shape` — what its own bars are in a 3-D chart; absent, what the chart's are. */
  readonly barShape?: ChartBarShape;
  /** The points that say otherwise than their series whether they are turned round. */
  readonly pointInverts?: ReadonlyArray<{ readonly idx: number; readonly inverts: boolean }>;
  /** `c14:invertSolidFillFmt` — the colour of its bars that are; absent, white. */
  readonly negativeHex?: string;
  readonly colorHex?: string; // c:spPr solidFill
  /**
   * §21.2.2.197 `c:spPr` — what the series' bars, areas or bubbles are filled
   * with where one opaque colour does not say it: a gradient, a picture, a colour
   * one sees through, or nothing (`none`). {@link ChartSeries.colorHex} then
   * stands in for it wherever there is only room for a colour.
   */
  readonly fill?: ShapeFill;
  readonly pointColors?: ReadonlyArray<ChartDataPoint>; // c:dPt overrides (pie slices)
  /** §20.1.8.45 — the shadow each of its bars, slices or bubbles, its area or its line casts. */
  readonly shadow?: ShapeShadow;
  /** …and what those of its points cast that say so themselves; one without a shadow casts none. */
  readonly pointShadows?: ReadonlyArray<{ readonly idx: number; readonly shadow?: ShapeShadow }>;
  /**
   * `c:dPt/c:spPr/a:ln` and `c:dPt/c:marker` — one point's own rule and marker,
   * over its series': the outline of its slice or its column, or, in a line, the
   * stretch that leads to it.
   */
  readonly pointLines?: ReadonlyArray<{ readonly idx: number; readonly line: ChartLineStyle }>;
  readonly pointMarkers?: ReadonlyArray<{ readonly idx: number; readonly marker: ChartMarker }>;
  /** §21.2.2.194 `c:smooth` — the line runs in a curve through its points; absent, straight. */
  readonly smooth?: true;
  /** The curves through its points, and how far off those may be. */
  readonly trendlines?: ReadonlyArray<ChartTrendline>;
  readonly errorBars?: ReadonlyArray<ChartErrorBars>;
  /**
   * §21.2.2.61 `c:explosion` — how far a pie's slices stand out from its
   * centre, as a percentage of its radius: the series' own, and each point's
   * (`c:dPt/c:explosion`) over it.
   */
  readonly explosion?: number;
  readonly pointExplosions?: ReadonlyArray<{ readonly idx: number; readonly percent: number }>;
  /**
   * §21.2.2.49 `c:dLbl/c:tx` — a data label the author typed rather than one
   * the chart computes, by point index. Excel and Calc print it verbatim: it
   * is the only place a label like "Промышленные потребители; 22,7млрд.кВтч;
   * 67,3%" exists, and generating one from the value instead loses the whole
   * sentence. An empty text is a label its author deleted.
   */
  readonly pointLabels?: ReadonlyArray<ChartPointLabel>;
  /**
   * §21.2.2.49 `c:ser/c:dLbls` — what this series' labels show, over what the
   * chart's do: on every series, where they do not all show the same.
   */
  readonly dataLabels?: ChartDataLabels;
  /**
   * §21.2.2.47 `c:dLbl` — what one point's label shows, where that is not what
   * the rest do: how a chart names a single point of a line.
   */
  readonly pointDataLabels?: ReadonlyArray<ChartDataLabels & { readonly idx: number }>;
  /** What this series' labels are set in, where not in {@link ChartTextStyles.dataLabels}. */
  readonly labelText?: ChartTextStyle;
  /** …and those of its labels that are set otherwise than the rest, by point index. */
  readonly pointLabelText?: ReadonlyArray<ChartTextStyle & { readonly idx: number }>;
  /**
   * §21.2.2.47 `c:dLbl` — where one point's label stands, when the point says:
   * its own `c:dLblPos`, and the place it was dragged to.
   */
  readonly pointLabelPlacements?: ReadonlyArray<
    ChartPlacement & {
      readonly idx: number;
      readonly position?: ChartLabelPosition;
    }
  >;
  /**
   * §21.2.2.59 `c:val/c:numRef/c:f` and §21.2.2.215 `c:tx/c:strRef/c:f` — the
   * cells the series reads its numbers and its name from. A workbook's reader
   * plots what they hold, whatever the chart keeps of them, and its writer
   * names them again.
   */
  readonly valuesRef?: string;
  readonly nameRef?: string;
  /** `c:xVal/c:numRef/c:f` — where a scatter's series reads its x values from. */
  readonly xValuesRef?: string;
  /** `c:bubbleSize/c:numRef/c:f` — …and where its bubbles' sizes stand. */
  readonly bubbleSizesRef?: string;
  /**
   * §21.2.2.106 `c:marker` — the symbol this series stamps on each of its
   * points. Absent ⇒ the reader's own default.
   */
  readonly marker?: ChartMarker;
  /**
   * §21.2.2.198 `c:ser/c:spPr/a:ln` — the series' OWN rule. `<a:noFill/>` is
   * how Excel writes "scatter with markers only": the group still says
   * `lineMarker`, and it is this line that says the points are not joined.
   * SimpleScatterChart.xlsx is two loose dots in both references and we ran a
   * line between them.
   */
  readonly line?: ChartLineStyle;
}

/** §21.2.3.42 ST_Shape — a 3-D bar's: one `ToMax` is cut off where the greatest bar's would go on. */
export type ChartBarShape = 'box' | 'cylinder' | 'cone' | 'coneToMax' | 'pyramid' | 'pyramidToMax';

/**
 * §21.2.2.107 `c:symbol` (ST_MarkerStyle) — the shape of a scatter/line
 * series' point marker. `auto` and `picture` are left to the reader, so they
 * are not carried here.
 */
export type ChartMarkerSymbol =
  | 'circle'
  | 'dash'
  | 'diamond'
  | 'dot'
  | 'none'
  | 'plus'
  | 'square'
  | 'star'
  | 'triangle'
  | 'x';

/**
 * §21.2.2.106 `c:marker` — a series' point symbol and its size in points
 * (§21.2.2.153 `c:size`, 2–72). chartTitle_noTitle.xlsx asks for a 5pt circle
 * at every point and both references draw one; we stamped a square.
 */
export interface ChartMarker {
  readonly symbol: ChartMarkerSymbol;
  readonly sizePt?: number;
  /** `c:marker/c:spPr/a:solidFill` — RRGGBB; absent, the series' own colour. */
  readonly fillHex?: string;
  /** …and what more its fill is than that colour; see {@link ChartSeries.fill}. */
  readonly fill?: ShapeFill;
  /** `c:marker/c:spPr/a:noFill` — its outline alone is drawn, over what lies beneath. */
  readonly noFill?: boolean;
  /** `c:marker/c:spPr/a:ln` — its outline, or an x's, a star's, a plus's strokes. */
  readonly line?: ChartLineStyle;
  /** The shadow it casts; see {@link ChartSeries.shadow}. */
  readonly shadow?: ShapeShadow;
}

/** ST_TickMark (§21.2.3.48) — the side of its axis a tick mark stands on, `none` left out. */
export type ChartTickMark = 'in' | 'out' | 'cross';

/** What an axis draws at its major and minor units beside its line and labels. */
export interface ChartAxisMarks {
  /**
   * §21.2.2.101 `c:majorTickMark` — which side of the axis its marks stand on:
   * that of its labels (`out`), the other (`in`) or both. Absent, it has none.
   */
  readonly major?: ChartTickMark;
  /** §21.2.2.110 `c:minorTickMark` — the same at the minor units. */
  readonly minor?: ChartTickMark;
  /** §21.2.2.112 `c:minorUnit` — absent, a fifth of the major one. */
  readonly minorUnit?: number;
  /** §21.2.2.109 `c:minorGridlines` — absent, the axis rules none. */
  readonly minorGridLine?: ChartLineStyle;
  /** `c:tickMarkSkip` — how many categories stand between two marks; absent, one. */
  readonly markSkip?: number;
}

/** The rule and the marks an axis would have if it were drawn. */
export interface ChartAxisLook {
  readonly line: ChartLineStyle;
  readonly marks: ChartAxisMarks;
}

/**
 * §21.2.2.196 `c:spPr/a:ln` on an axis or its gridlines — the rule the author
 * gave it. `none` is `<a:ln><a:noFill/>`, which means the axis draws no line at
 * all: 57362.xlsx hides its secondary value axis that way and keeps its labels.
 */
export interface ChartLineStyle {
  readonly none?: boolean;
  readonly colorHex?: string;
  readonly widthPt?: number;
  /** §20.1.10.49 `a:prstDash` — the rule's dash pattern, when it names one. */
  readonly dash?: ShapeDash;
}

/** A 3-D chart's wall or floor (§21.2.2.11, §21.2.2.69, §21.2.2.191): its fill and rule. */
export interface ChartSurface {
  /** `c:spPr/a:solidFill` — RRGGBB; absent, unfilled. */
  readonly fillHex?: string;
  /** What more its fill is than one opaque colour; see {@link ChartSeries.fill}. */
  readonly fill?: ShapeFill;
  /** `c:spPr/a:ln` — its rule, `{ none: true }` for `a:noFill`; absent, the default. */
  readonly line?: ChartLineStyle;
}

/** §21.2.2.228 `c:view3D` — how a chart laid out in space is seen. */
export interface ChartView3D {
  /** `c:rotX` — how far the eye is over the floor, in degrees, −90…90. */
  readonly rotX: number;
  /** `c:rotY` — how far the chart is turned under it, 0…360. */
  readonly rotY: number;
  /** `c:hPercent` — its height in percent of its width; absent, as the room is. */
  readonly heightPercent?: number;
  /** `c:depthPercent` — its depth in percent of what its series would take. */
  readonly depthPercent: number;
  /** `c:rAngAx` — its axes stand square to each other on the page. */
  readonly rightAngles?: true;
  /** `c:perspective` — twice the angle it fills in the eye, in degrees; 0, none. */
  readonly perspective: number;
}

/** §21.2.2.13 `c:bandFmt` — how one band of a surface is painted. */
export interface ChartBand {
  /** Which band, from the foot of the value axis. */
  readonly idx: number;
  readonly fillHex?: string;
  readonly line?: ChartLineStyle;
}

/**
 * §21.2.2.204 `c:surfaceChart`, §21.2.2.203 `c:surface3DChart` — what a surface
 * chart says beyond its series: each category's values stand over one side of a
 * sheet and each series' over the other, and the sheet is coloured by the value
 * axis' major units.
 */
export interface ChartSurfaceSheet {
  /** The 3-D form and its view; absent, the contours of one seen from above. */
  readonly view?: ChartView3D;
  /** §21.2.2.230 `c:wireframe` — its lines alone, in the bands' colours. */
  readonly wireframe?: true;
  /** §21.2.2.14 `c:bandFmts`; a band without one is coloured as a series is. */
  readonly bands?: ReadonlyArray<ChartBand>;
  /** The rule of the sheet's own lines where they are drawn over its colours; absent, none. */
  readonly meshLine?: ChartLineStyle;
}

/** How a chart whose bars, lines or areas stand in space is seen, and how deep they are in it. */
export interface ChartDepthView {
  /** `c:rotX` — how far the eye is over the floor, in degrees, −90…90. */
  readonly rotX: number;
  /** `c:rotY` — how far the chart is turned under it, 0…360. */
  readonly rotY: number;
  /** `c:hPercent` — its height in percent of its width; absent, as the room is. */
  readonly heightPercent?: number;
  /** `c:depthPercent` — its depth: a bar's in percent of its width, or a series' of a category's. */
  readonly depthPercent: number;
  /** `c:gapDepth` — the room before and behind a bar or a series, in percent of its depth. */
  readonly gapDepth: number;
  /** `c:perspective` — twice the angle it fills in the eye, in degrees; absent, its axes stand square. */
  readonly perspective?: number;
}

/** §21.2.2.175 `c:serAx` — what a chart says of the axis its series stand along. */
export interface ChartSeriesAxis {
  readonly deleted?: true;
  readonly reversed?: true;
  readonly title?: string;
  readonly tickLabelPos?: 'low' | 'high' | 'none';
  /** `c:tickLblSkip` — every how manieth series it names; absent, as they fit. */
  readonly labelStep?: number;
  readonly line?: ChartLineStyle;
  /** `c:majorTickMark` — absent, none. */
  readonly majorMark?: ChartTickMark;
  readonly gridLine?: ChartLineStyle;
}

/**
 * §21.2.2.218 `c:upDownBars` — a bar at each category from the value of a line
 * group's first series to its last's: a stock chart's opening and closing price.
 */
export interface ChartUpDownBars {
  /** `c:gapWidth` — the gap between two bars, in percent of one's width; absent, 150. */
  readonly gapPercent?: number;
  /** `c:upBars` — the bars whose last value is the higher. */
  readonly up: ChartSurface;
  /** `c:downBars` — the bars whose last value is the lower. */
  readonly down: ChartSurface;
}

/** What a chart's series of one kind on one pair of axes draw together, beside their own shapes. */
export interface ChartLineGroup {
  /** The kind of those series; absent, lines. Areas have drop lines and bars series lines, no more. */
  readonly of?: 'area' | 'bar';
  /** The group on the secondary axes; absent, on the primary ones. */
  readonly secondaryAxis?: true;
  /** §21.2.2.198 `c:stockChart` — the group is written as one again. */
  readonly stock?: true;
  /** §21.2.2.53 `c:dropLines` — from the highest value of each category to its axis. */
  readonly dropLine?: ChartLineStyle;
  /** §21.2.2.80 `c:hiLowLines` — from the highest value of each category to the lowest. */
  readonly highLowLine?: ChartLineStyle;
  readonly upDownBars?: ChartUpDownBars;
  /** §21.2.2.176 `c:serLines` — from the end of each stacked bar to its series' in the next stack. */
  readonly seriesLine?: ChartLineStyle;
}

/**
 * §21.2.2.145 — how the series of one kind over one pair of axes stand, where they are not
 * the chart's own: the lines beside its bars, or its bars over the secondary axes. What
 * it leaves out is as a {@link Chart}'s own absent `grouping`, `gapPercent` and
 * `overlapPercent`.
 */
export interface ChartGroup {
  readonly type: ChartType;
  /** The group on the secondary axes; absent, on the primary ones. */
  readonly secondaryAxis?: true;
  readonly grouping?: NonNullable<Chart['grouping']>;
  readonly gapPercent?: number;
  readonly overlapPercent?: number;
}

/**
 * §21.2.2.216 `c:txPr`, §21.2.2.156 `c:rich` — how one kind of a chart's text
 * is set: the element's own run properties over the chart's (`c:chartSpace/
 * c:txPr`) over the application's defaults, theme tokens resolved.
 */
export interface ChartTextStyle {
  /** `a:latin@typeface` — the family, `+mn-lt`/`+mj-lt` already resolved. */
  readonly family?: string;
  /** `a:ea@typeface` — the face of its Han, Kana and Hangul, tokens resolved. */
  readonly eastAsia?: string;
  /**
   * The language of its East Asian text, as {@link RunProperties.eastAsianLang}:
   * which face draws unified Han, where {@link eastAsia} does not say.
   */
  readonly eastAsianLang?: string;
  /** `@sz`, in points. */
  readonly sizePt?: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  /** `a:solidFill` — the text colour as RRGGBB. */
  readonly colorHex?: string;
}

/** A chart's text by role, each resolved through the cascade on its own. */
export interface ChartTextStyles {
  /** `c:chart/c:title`. */
  readonly title?: ChartTextStyle;
  /** `c:legend` — the entries. */
  readonly legend?: ChartTextStyle;
  /** The category axis's tick labels — a scatter's horizontal value axis. */
  readonly catAxis?: ChartTextStyle;
  /** The value axis's tick labels — a scatter's upright one. */
  readonly valAxis?: ChartTextStyle;
  /** The series axis's tick labels, of a chart that has one ({@link ChartSeriesAxis}). */
  readonly seriesAxis?: ChartTextStyle;
  readonly seriesAxisTitle?: ChartTextStyle;
  /** The secondary value axis's tick labels. */
  readonly secondaryValAxis?: ChartTextStyle;
  readonly catAxisTitle?: ChartTextStyle;
  readonly valAxisTitle?: ChartTextStyle;
  readonly secondaryValAxisTitle?: ChartTextStyle;
  /** `c:dLbls` — the values and labels printed on the data. */
  readonly dataLabels?: ChartTextStyle;
  /** `c:dTable` — the values, the names and the categories of the table under the plot. */
  readonly dataTable?: ChartTextStyle;
}

/** §21.2.2.54 `c:dTable` — the table of its values under a chart's plot, a row a series. */
export interface ChartDataTable {
  /** §21.2.2.181 `c:showHorzBorder` — whether its rows are ruled off. */
  readonly rowRules: boolean;
  /** §21.2.2.190 `c:showVertBorder` — whether its columns are. */
  readonly columnRules: boolean;
  /** §21.2.2.186 `c:showOutline` — whether there is a rule round it. */
  readonly outline: boolean;
  /** §21.2.2.182 `c:showKeys` — whether a row has its series' legend key beside its name. */
  readonly keys: boolean;
  /** What it is ruled in. */
  readonly line?: ChartLineStyle;
  /** Whether it comes from an .xls: LibreOffice reads no table there. */
  readonly unreadByLibreOffice?: true;
}

/**
 * §21.2.2.104 `c:layout/c:manualLayout` — where an author put a title, a legend
 * or a data label, in fractions of the chart. What it does not say is as the
 * chart would have it.
 */
export interface ChartPlacement {
  /**
   * The element's own top left corner, counted from the chart's, where
   * {@link edge}; else how far it was moved, right and down, from the place the
   * chart would give it.
   */
  readonly x?: number;
  readonly y?: number;
  /** Its width and height; only a legend states them. */
  readonly w?: number;
  readonly h?: number;
  /** `c:xMode` and `c:yMode` `edge`. */
  readonly edge?: boolean;
}

/** An axis title's place, and how it is turned. */
export interface ChartTitlePlacement extends ChartPlacement {
  /**
   * `a:bodyPr@rot` — degrees counter-clockwise, where that is not what the
   * chart would do: an upright axis' title reads upwards, a lying one's level.
   */
  readonly rotationDeg?: number;
  /**
   * How far from the middle of its axis it was moved along it, up or to the
   * right, in lengths of the axis: a .xls says so beside the corner, and it holds
   * where the plot is not the one that corner was counted in.
   */
  readonly alongAxis?: number;
}

/** The box a chart's title or legend stands in, as its `c:spPr` paints it. */
export interface ChartBox extends ChartSurface {
  readonly shadow?: ShapeShadow;
}

/** §21.2.2.94 `c:legendEntry` — what one entry of a legend has of its own. */
export interface ChartLegendEntry {
  /** Which entry it is, counted in the order of the series, or of the points where those have the keys. */
  readonly idx: number;
  /** `c:delete` — the legend does without it. */
  readonly deleted?: true;
  /** `c:txPr` — what it is set in; absent, as the others. */
  readonly text?: ChartTextStyle;
}

/** What of a chart its author put somewhere of their own. */
export interface ChartPlacements {
  readonly title?: ChartPlacement;
  readonly legend?: ChartPlacement;
  readonly catAxisTitle?: ChartTitlePlacement;
  readonly valAxisTitle?: ChartTitlePlacement;
  readonly secondaryValAxisTitle?: ChartTitlePlacement;
  readonly seriesAxisTitle?: ChartTitlePlacement;
}

/** §21.2.2.48 ST_DLblPos — where a data label stands against its point. */
export type ChartLabelPosition =
  | 'bestFit'
  | 'b'
  | 'ctr'
  | 'inBase'
  | 'inEnd'
  | 'l'
  | 'outEnd'
  | 'r'
  | 't';

/** What of its point a field in a data label prints: the `type` of its `a:fld`. */
export type ChartLabelField =
  | 'value'
  | 'categoryName'
  | 'seriesName'
  | 'percentage'
  | 'xValue'
  | 'yValue';

/** A data label with words of its own. */
export interface ChartPointLabel {
  readonly idx: number;
  /** What it says, as the file keeps it. */
  readonly text: string;
  /** The same in its parts, where some are fields and follow what the chart plots. */
  readonly parts?: ReadonlyArray<string | { readonly field: ChartLabelField }>;
}

/**
 * §21.2.2.49 `c:dLbls` — what a chart's data labels show and how their parts
 * are joined: the chart group's switches, the first series' own over them.
 */
export interface ChartDataLabels {
  readonly showVal?: boolean;
  readonly showCatName?: boolean;
  readonly showSerName?: boolean;
  readonly showPercent?: boolean;
  /** §21.2.2.178 `c:showBubbleSize`. */
  readonly showBubbleSize?: boolean;
  /** §21.2.2.184 `c:showLegendKey` — the key of the series, or of the point, before the words. */
  readonly showLegendKey?: boolean;
  /** §21.2.2.166 `c:separator` — between the parts; absent, Excel's ", ". */
  readonly separator?: string;
  /** `c:dLbls/c:numFmt@formatCode`, when the labels have their own. */
  readonly numberFormat?: string;
  /** §21.2.2.48 `c:dLblPos` — where the labels stand. */
  readonly position?: ChartLabelPosition;
  /** `c:txPr/a:bodyPr@rot` — how far the labels are turned, in degrees counter-clockwise; absent, level. */
  readonly angleDeg?: number;
  /**
   * §21.2.2.183 `c:showLeaderLines` — a label set off its slice is tied back to
   * it; and, as Office 2013 has it for every other chart (`c15:showLeaderLines`),
   * one moved away from its point.
   */
  readonly showLeaderLines?: boolean;
  /** How those lines are drawn (`c:leaderLines`), where the labels say. */
  readonly leaderLine?: ChartLineStyle;
}

/** §21.2.2.20 `c:bubbleChart` — how the bubbles of a chart are sized. */
export interface ChartBubbles {
  /** §21.2.2.21 `c:bubbleScale` — in percent of the application's own size; absent, 100. */
  readonly scalePercent?: number;
  /** §21.2.2.193 `c:sizeRepresents` `w` — a size is a bubble's width; absent, its area. */
  readonly byWidth?: boolean;
  /** §21.2.2.185 `c:showNegBubbles` — those of a negative size are drawn, as large as without its sign. */
  readonly showNegative?: boolean;
}

/**
 * §21.2.2.126 `c:ofPieChart` — a pie some of whose points stand in a second plot
 * beside it, and are one slice of the first together. That slice is the point
 * after the series' last: an override for it names it by that number.
 */
export interface ChartOfPie {
  /** `c:ofPieType` `bar` — the second plot is a stacked bar; absent, a pie. */
  readonly asBar?: boolean;
  /**
   * §21.2.2.196 `c:splitType` — which points stand there: the last {@link splitAt}
   * of them, those under that value or under that percentage of the whole, or the
   * ones {@link secondPoints} names. Absent, the application's choice.
   */
  readonly split?: 'position' | 'value' | 'percent' | 'custom';
  /** §21.2.2.195 `c:splitPos`. */
  readonly splitAt?: number;
  /** `c:custSplit` — the points of the second plot by their index. */
  readonly secondPoints?: ReadonlyArray<number>;
  /** `c:secondPieSize` — the second plot's, in percent of the first pie's; absent, 75. */
  readonly sizePercent?: number;
  /** §21.2.2.176 `c:serLines` — how the slice and the second plot are joined; absent, they are not. */
  readonly seriesLine?: ChartLineStyle;
}

/** §21.2.3.49 ST_TimeUnit — what a date axis counts in. */
export type ChartTimeUnit = 'days' | 'months' | 'years';

/**
 * §21.2.2.39 `c:dateAx` — a category axis in dates, where each category stands
 * at its own date and as far from the next as the calendar has it, not one slot
 * after another.
 */
export interface ChartDateAxis {
  /** The date of each category as a serial; `undefined` where it has none, and no value either. */
  readonly serials: ReadonlyArray<number | undefined>;
  /** §21.2.2.38 `c:date1904` — whether the serials count from 1904. */
  readonly date1904?: boolean;
  /** The number format its labels print their dates in. */
  readonly numberFormat?: string;
  /**
   * §21.2.2.18 `c:baseTimeUnit` — the unit a slot of the axis is: dates within
   * one share its place. Absent ⇒ the application's own choice.
   */
  readonly baseUnit?: ChartTimeUnit;
  /**
   * §21.2.2.103 `c:majorUnit` and §21.2.2.102 `c:majorTimeUnit` — how far apart
   * its labels stand. Absent ⇒ as many as there is room for.
   */
  readonly majorUnit?: { readonly count: number; readonly unit: ChartTimeUnit };
  /** §21.2.2.157 `c:scaling/c:min|c:max` — its ends as the author fixed them, as serials. */
  readonly min?: number;
  readonly max?: number;
}

/**
 * A shape an author drew over a chart. It stands in the chart's frame, on top of
 * all the chart draws, and is placed by shares of the frame from its top left, so
 * that it goes with the chart at whatever size that is drawn.
 */
export interface ChartShape {
  readonly shape: ShapeBlock;
  readonly x: number;
  readonly y: number;
  /** Its size, in shares of the frame's too; absent, the size `shape` states. */
  readonly width?: number;
  readonly height?: number;
}

/** A parsed chart (§21.2): its type, title, categories, series and rendering options. */
export interface Chart {
  readonly type: ChartType;
  /** What its reader found and nothing draws, for the loss report; absent, nothing. */
  readonly undrawn?: ReadonlyArray<ChartUndrawn>;
  /** The shapes drawn over it, in the order they are painted; absent, none. */
  readonly shapesOver?: ReadonlyArray<ChartShape>;
  readonly title?: string;
  /**
   * The chart's text, role by role, as its application sets it. Absent when
   * the reader resolves none: the renderer then keeps its own sizes and greys
   * in the document's base face.
   */
  readonly text?: ChartTextStyles;
  readonly categories: ReadonlyArray<string>; // c:cat (shared across series)
  /** §21.2.2.24 `c:cat/…/c:f` — the cells the categories are read from. */
  readonly categoriesRef?: string;
  /**
   * §21.2.2.115 `c:multiLvlStrCache` — the outer levels of a category axis
   * labelled on more than one: each level's groups, innermost level first,
   * each group from the category it starts at to the next group's start.
   * {@link Chart.categories} is the innermost level, one label per category.
   */
  readonly categoryGroups?: ReadonlyArray<
    ReadonlyArray<{ readonly start: number; readonly label: string }>
  >;
  readonly series: ReadonlyArray<ChartSeries>;
  readonly hasLegend: boolean;
  readonly legendPos?: 'r' | 'l' | 't' | 'b' | 'tr';
  /** The table of its values under its plot; absent, none. A pie, a radar and a scatter have none. */
  readonly dataTable?: ChartDataTable;
  /** The entries of its legend that differ from the others; absent, none. */
  readonly legendEntries?: ReadonlyArray<ChartLegendEntry>;
  /** What its titles and its legend stand on; absent, on nothing of their own. */
  readonly boxes?: { readonly [TPart in keyof ChartPlacements]?: ChartBox };
  /** §21.2.2.132 `c:overlay` — what lies over the plot, which leaves it no room. */
  readonly overlaid?: { readonly [TPart in keyof ChartPlacements]?: true };
  readonly barDir?: 'col' | 'bar'; // c:barDir (bar charts)
  /** How the series of its own kind over its primary axes stand together; for the others see {@link groups}. */
  readonly grouping?: 'clustered' | 'stacked' | 'percentStacked' | 'standard';
  /** How its other series stand together, a group for each kind and pair of axes that says so. */
  readonly groups?: ReadonlyArray<ChartGroup>;
  readonly doughnut?: boolean; // c:doughnutChart (a pie with a central hole)
  /** §21.2.2.82 `c:holeSize` — how much of a doughnut its hole takes across, a percentage; 0, none; absent, half. */
  readonly holePercent?: number;
  /**
   * §21.2.2.154 `c:radarStyle` — how a radar chart shows its series: a line round the
   * centre (`standard`), one marked at its points (`marker`), or the area
   * inside it (`filled`). Absent, as the first.
   */
  readonly radarStyle?: 'standard' | 'marker' | 'filled';
  /**
   * Whether a radar's spokes are ruled, in its value axis' own line: Excel for Mac
   * rules them only where the category axis has major gridlines, whatever line
   * those state, or the value axis states a colour (our probes rad1 and rad2).
   */
  readonly radarSpokes?: boolean;
  /**
   * §21.2.2.140 `c:pie3DChart` with §21.2.2.228 `c:view3D` — a pie drawn as a
   * tilted disc: `rotX` the elevation in degrees (90 looks straight down),
   * `rotY` how far its first slice is turned clockwise from twelve o'clock.
   */
  readonly pie3D?: { readonly rotX: number; readonly rotY: number };
  /**
   * §21.2.2.15 `c:bar3DChart` with §21.2.2.228 `c:view3D` — bars drawn as
   * boxes standing in a box of walls and a floor; those of a chart whose
   * grouping is `standard` have each series behind the one before.
   */
  readonly bar3D?: ChartDepthView & {
    /** §21.2.2.177 `c:shape` — what its bars are, where they are no boxes. */
    readonly shape?: ChartBarShape;
  };
  /**
   * `c:line3DChart` and `c:area3DChart` — each series a ribbon or a slab, one
   * behind the other or, stacked, one on the other.
   */
  readonly layers3D?: ChartDepthView;
  /** §21.2.2.175 `c:serAx` — the axis along which the series of a 3-D chart stand one behind another. */
  readonly seriesAxis?: ChartSeriesAxis;
  /** §21.2.2.204 — what a surface chart says beyond its series. */
  readonly surface?: ChartSurfaceSheet;
  /**
   * §21.2.2.69 `c:floor` — a 3-D chart's floor, the wall its bars stand on:
   * its fill and its rule. Absent, it is unfilled and ruled in light grey.
   */
  readonly floor?: ChartSurface;
  /** §21.2.2.11 `c:backWall` — the wall behind the bars; absent, nothing drawn. */
  readonly backWall?: ChartSurface;
  /** §21.2.2.191 `c:sideWall` — the wall beside them; absent, nothing drawn. */
  readonly sideWall?: ChartSurface;
  /** §21.2.2.68 `c:firstSliceAng` — a flat pie's first slice, degrees clockwise from twelve. */
  readonly firstSliceAngle?: number;
  /**
   * §21.2.2.104 `c:plotArea/c:layout/c:manualLayout` in `edge` mode — the box
   * the author sized the plot to, as fractions of the chart from its top
   * left; a pie is fitted into it whole, keeping its shape.
   */
  readonly plotBox?: {
    readonly x: number;
    readonly y: number;
    readonly w: number;
    readonly h: number;
    /**
     * `c:layoutTarget` `inner` — the box is the plot's own rectangle, the
     * axes' labels outside it; else (`outer`) it holds them too.
     */
    readonly inner?: boolean;
  };
  /** The titles and the legend an author put in places of their own. */
  readonly placements?: ChartPlacements;
  readonly showValues?: boolean; // c:dLbls/c:showVal — print each datum's value
  /**
   * §21.2.2.49 — the data labels' switches, when the chart has a `c:dLbls` at
   * all. Absent, it labels nothing.
   */
  readonly dataLabels?: ChartDataLabels;
  /**
   * §21.2.2.75 `c:gapWidth` — the gap between category slots as a percentage
   * of the bar width. Absent ⇒ the schema's 150.
   */
  readonly gapPercent?: number;
  /**
   * §21.2.2.131 `c:overlap` — how far the bars of one category's cluster lie
   * over each other, as a percentage of a bar's width: −100 a bar's width
   * apart … 100 one on the next. Absent ⇒ 0, bars side by side.
   */
  readonly overlapPercent?: number;
  readonly catAxisTitle?: string; // c:catAx/c:title
  /**
   * §21.2.2.134 `c:catAx/c:scaling/c:orientation` = `maxMin` — the category
   * axis runs the other way. A ranked bar chart is written this way so its
   * first row reads at the TOP (dataValidationTableRange.xlsx ranks 38 counties
   * and we printed the ranking upside down). A scatter's lying axis runs from right to left.
   */
  readonly catAxisReversed?: boolean;
  /** The same of the value axis: columns hang from the top of the plot, and a radar's largest value stands at its centre. */
  readonly valAxisReversed?: boolean;
  /** …and of the secondary one. */
  readonly secondaryValAxisReversed?: boolean;
  /**
   * §21.2.2.33/§21.2.2.34 `c:catAx/c:crosses`, `c:crossesAt` — where along the
   * value axis the category axis lies, and so where bars grow from: at the
   * axis's minimum or maximum, or at a stated value. Absent ⇒ `autoZero`, at
   * zero (or the end of the value axis nearest it).
   */
  readonly catAxisCrosses?: 'min' | 'max' | number;
  /**
   * §21.2.2.207 `c:catAx/c:tickLblPos` — where the category labels stand: at
   * the low or high end of the value axis, or nowhere. Absent ⇒ `nextTo`,
   * beside the category axis wherever it crosses — on the zero line of a chart
   * with values below zero.
   */
  readonly catTickLabelPos?: 'low' | 'high' | 'none';
  /** The same of the value axis' labels: at the first or the last category, or nowhere. */
  readonly valTickLabelPos?: 'low' | 'high' | 'none';
  /**
   * §21.2.2.216 `c:catAx/c:txPr/a:bodyPr@rot`, `@vert` — how far the category
   * labels are turned, in degrees counter-clockwise, −90…90. Absent ⇒ as their
   * widths and the room for them have it: along the axis, or at 45° or 90°.
   */
  readonly catLabelAngleDeg?: number;
  /**
   * §21.2.2.208 `c:catAx/c:tickLblSkip` — every how manieth category is
   * labelled. Absent ⇒ as many as there is room for.
   */
  readonly catLabelStep?: number;
  /**
   * §21.2.2.33 `c:valAx/c:crosses` — where along the category axis the value
   * axis lies: at the last category (`max`) or the first (absent, `autoZero`).
   * The first is at the far end when the categories run backwards
   * ({@link Chart.catAxisReversed}): a ranked bar chart has its values on top.
   */
  readonly valAxisCrosses?: 'min' | 'max' | number;
  /**
   * The same of the secondary value axis, on the category axis of its own series:
   * absent, at the far end (`max`), across the plot from the first, as Office sets it.
   */
  readonly secondaryValAxisCrosses?: 'autoZero' | 'min' | number;
  /** §21.2.2.207 `c:tickLblPos` of the secondary value axis; absent ⇒ beside it. */
  readonly secondaryValTickLabelPos?: 'low' | 'high' | 'none';
  /**
   * §21.2.2.134 — whether the categories of the series over the secondary axes run
   * backwards; absent ⇒ as those of the others ({@link Chart.catAxisReversed}).
   */
  readonly secondaryCatAxisReversed?: boolean;
  readonly valAxisTitle?: string; // c:valAx/c:title
  /** §21.2.2.168 — the title of the secondary value axis, when one is drawn. */
  readonly secondaryValAxisTitle?: string;
  /**
   * §21.2.2.161 `c:scatterStyle` — whether a scatter's points are joined by a
   * line, marked, or both. The schema's default is `marker`; Excel writes
   * `lineMarker` for the chart most people insert. Whether the line is smoothed
   * each series says itself ({@link ChartSeries.smooth}).
   */
  readonly scatterStyle?: 'none' | 'line' | 'lineMarker' | 'marker' | 'smooth' | 'smoothMarker';
  /**
   * §21.2.2.20 `c:bubbleChart` — a scatter whose points are bubbles, each as
   * large as its series' {@link ChartSeries.bubbleSizes} has it.
   */
  readonly bubbles?: ChartBubbles;
  /**
   * §21.2.2.126 `c:ofPieChart` — a pie with a second plot of some of its points,
   * {@link gapPercent} (of half the two plots' mean width) away from it.
   */
  readonly ofPie?: ChartOfPie;
  /**
   * §21.2.2.106 `c:marker` on a `c:lineChart` — whether the group's series mark
   * their data points. WithChart.xlsx asks for them and we drew bare lines.
   */
  readonly lineMarkers?: boolean;
  /** The lines and bars its line series draw together, group by group. */
  readonly lineGroups?: ReadonlyArray<ChartLineGroup>;
  /**
   * §21.2.2.42 `c:dispBlanksAs` — how a line's points with no value plot: the
   * line broken there (`gap`), or drawn on across them (`span`). Absent ⇒
   * `zero`, the schema's default, where they plot as 0. A BIFF8 chart says the
   * same in its ShtProps's mdBlank (MS-XLS §2.4.261): 12843-1.xls's chart
   * sheets say gap, and every line of them fell to 0 past its last month.
   */
  readonly dispBlanksAs?: 'gap' | 'span';
  /**
   * §21.2.2.146 `c:plotVisOnly` 0 — the cells of hidden rows and columns are
   * plotted with the rest. Absent, they are left out.
   */
  readonly plotsHiddenCells?: boolean;
  /** §21.2.2.196 — the category axis's own rule, wherever it lies; a scatter's x axis's. */
  readonly catAxisLine?: ChartLineStyle;
  /** §21.2.2.196 — the value axis's own rule. */
  readonly valAxisLine?: ChartLineStyle;
  /** §21.2.2.196 — the secondary value axis's own rule. */
  readonly secondaryValAxisLine?: ChartLineStyle;
  /** The marks and minor gridlines of the category axis (a scatter's x axis). */
  readonly catAxisMarks?: ChartAxisMarks;
  /** The same of the value axis. */
  readonly valAxisMarks?: ChartAxisMarks;
  /** The same of the secondary value axis. */
  readonly secondaryValAxisMarks?: ChartAxisMarks;
  /**
   * §21.2.2.100 `c:majorGridlines` of the value axis (a scatter's upright one)
   * — its own rule (§21.2.2.197 `c:spPr/a:ln`). An axis without the element
   * rules nothing, which reads `{ none: true }`; absent, the default rule.
   */
  readonly gridLine?: ChartLineStyle;
  /** The same for a scatter's lying (x) axis. */
  readonly xGridLine?: ChartLineStyle;
  /**
   * §21.2.2.100 `c:majorGridlines` of a bar, line or area chart's category
   * axis: a rule at each boundary between categories, its own rule
   * (`c:spPr/a:ln`) or the default one. Absent, the categories are not ruled.
   */
  readonly catGridLine?: ChartLineStyle;
  /**
   * §21.2.2.34 `c:valAx/c:crossBetween` — whether the value axis crosses the
   * category axis between categories or at them, and so whether the category
   * axis's ticks and gridlines fall between the categories or on them; and
   * where its points stand: each at the middle of a slot of its own or, with the
   * axis at the categories, from one end of the plot to the other.
   */
  readonly crossBetween?: 'between' | 'midCat';
  /** §21.2.2.39 `c:dateAx` — the category axis as one in dates. */
  readonly dateAxis?: ChartDateAxis;
  /**
   * §21.2.2.6 `c:auto` 0 on a category axis — its author's word that the
   * categories are text though they be dates. Absent, dates make it a date axis.
   */
  readonly catAxisIsText?: boolean;
  /**
   * §21.2.2.40 `c:delete` — the author deleted the category axis (a scatter's
   * x axis): neither its rule nor its labels are drawn, nor room kept for them.
   */
  readonly catAxisDeleted?: boolean;
  /** §21.2.2.40 — …or the value axis (a scatter's upright one). */
  readonly valAxisDeleted?: boolean;
  /**
   * §21.2.2.157 `c:valAx/c:scaling/c:min|c:max` — the value axis the AUTHOR
   * fixed. Absent means "auto", and only then is the range read off the data:
   * a chart whose cells all read zero still has the axis its author pinned, and
   * scaling it to the data drew 0…1 where every reader draws 0…300.
   */
  readonly valAxisMin?: number;
  readonly valAxisMax?: number;
  /**
   * §21.2.2.103 `c:valAx/c:majorUnit` — the step between the value axis's
   * labels, when the author fixed it. Absent ⇒ the application's own choice.
   */
  readonly valAxisMajorUnit?: number;
  /**
   * §21.2.2.98 `c:valAx/c:scaling/c:logBase` — the base of a value axis that is
   * logarithmic, 2 to 1000. Its major unit is then how many times as much each label is.
   */
  readonly valAxisLogBase?: number;
  /**
   * The same of the secondary value axis: the ends and the step the author
   * fixed, its number format, and whether they deleted it (§21.2.2.40).
   */
  readonly secondaryValAxisMin?: number;
  readonly secondaryValAxisMax?: number;
  readonly secondaryValAxisMajorUnit?: number;
  readonly secondaryValAxisLogBase?: number;
  readonly secondaryNumberFormat?: string;
  readonly secondaryValAxisDeleted?: boolean;
  /**
   * §21.2.2.226 — a scatter's lying value axis, the x's: the ends and step the
   * author fixed and its number format, as {@link Chart.valAxisMin},
   * {@link Chart.valAxisMax}, {@link Chart.valAxisMajorUnit} and
   * {@link Chart.numberFormat} are its upright one's.
   */
  readonly xAxisMin?: number;
  readonly xAxisMax?: number;
  readonly xAxisMajorUnit?: number;
  readonly xAxisLogBase?: number;
  readonly xNumberFormat?: string;
  /**
   * §21.2.2.198 `c:chartSpace/c:spPr` — the frame around the whole chart: its
   * background fill and its outline. Excel writes both on every chart it
   * creates, and both references draw them.
   */
  readonly frameFillHex?: string;
  /**
   * What the frame is filled with where one opaque colour does not say it: a
   * gradient, a picture — chart-texture-bg.pptx papers its whole chart with a
   * woven cloth, and a chart on white is a different chart — or a colour one
   * sees through.
   */
  readonly frameFill?: ShapeFill;
  /**
   * The picture of {@link Chart.frameFill}, where it is one.
   *
   * @deprecated Read and set `frameFill`; this is not drawn where that is set.
   */
  readonly frameFillImage?: { readonly resource: ResourceId; readonly tiled?: boolean };
  readonly frameLineHex?: string;
  /** The frame rule's width and dash, when it states them. */
  readonly frameLineWidthPt?: number;
  readonly frameLineDash?: ShapeDash;
  /** §21.2.2.159 `c:roundedCorners` — the frame's corners are rounded, its fill with them. */
  readonly roundedCorners?: true;
  /** The shadow the whole chart casts on its page. */
  readonly frameShadow?: ShapeShadow;
  /**
   * §21.2.2.145 `c:plotArea/c:spPr` — the plot rectangle's own fill and rule,
   * which sit inside the frame. Chart_Plot_BorderLine_Style.docx rules its plot
   * in a heavy orange dash-dot.
   */
  readonly plotFillHex?: string;
  /** What more the plot's fill is than one opaque colour, as {@link Chart.frameFill}. */
  readonly plotFill?: ShapeFill;
  readonly plotLine?: ChartLineStyle;
  /** The shadow the plot rectangle casts. */
  readonly plotShadow?: ShapeShadow;
  /**
   * §21.2.2.121 `c:valAx/c:numFmt@formatCode` — the number format the value
   * axis's tick labels are drawn in, in the same code grammar cells use
   * (§18.8.31): its own, or its first series' cells' where it is linked to
   * them. Absent ⇒ a plain numeric render. Data labels do not follow it: they
   * have a format of their own ({@link ChartDataLabels.numberFormat}) or their
   * cells' ({@link ChartSeries.numberFormat}).
   */
  readonly numberFormat?: string;
  /**
   * §21.2.2.121 `c:catAx/c:numFmt@formatCode` — the format a category axis
   * writes numbers and dates in over their cells' own. {@link Chart.categories}
   * are written in it already.
   */
  readonly catNumberFormat?: string;
  /**
   * MS-ODRAWXML `chartColorStyle` (`colorsN.xml`): the cycle of series colours;
   * overrides the built-in Office accent cycle when present.
   */
  readonly seriesColorCycle?: ReadonlyArray<string>;
  /**
   * The width of a rule the chart leaves automatic — a marker's outline: the
   * first of the theme's line styles (`a:lnStyleLst`). Absent, 0.75 pt.
   */
  readonly autoLinePt?: number;
  /**
   * The width of a line or scatter series that states none: {@link
   * Chart.autoLinePt} times what the chart's style (`c:style`) says. Absent,
   * 1.5 pt, an Office 2013 theme's.
   */
  readonly autoSeriesLinePt?: number;
  /**
   * What the application makes up where the chart says nothing. A part of the
   * chart that is as it says was left unsaid, and a copy in a file that has the
   * same theme leaves it so again. Absent, nothing is known to be unsaid.
   */
  readonly automatic?: ChartAutomatic;
}

/**
 * What an application draws of a chart where the chart says nothing: by the theme
 * of its file, by the chart's style, and by the chart's own data.
 */
export interface ChartAutomatic {
  /** §21.2.2.202 `c:style` — the style its colours go by, 1 to 48; absent, 2. */
  readonly style?: number;
  /**
   * Whether its axes and gridlines are ruled in grey, not in black: in a file of
   * Office 2007, and where a chart states Office 2010's style (`c14:style`).
   */
  readonly greyRules?: true;
  /** Whether the chart brings a theme of its own, which a copy of it has not. */
  readonly ownTheme?: true;
  /** The title made up for it, of its series' name; absent where it has none, or one an author wrote. */
  readonly title?: string;
  /** Its frame. */
  readonly frame?: ChartSurface;
  /** Whether the chart says nothing of the fill and the rule of its plot, which then has none. */
  readonly barePlot?: true;
  /** Its axes and their major gridlines. */
  readonly axisLine?: ChartLineStyle;
  readonly minorGridLine?: ChartLineStyle;
  /** The outline of a bar, a slice or an area, in the styles that have one. */
  readonly outline?: ChartLineStyle;
  /** What a text is set in that says nothing: the chart's own (`c:chartSpace/c:txPr`) over {@link plainText}. */
  readonly text?: ChartTextStyle;
  /** …and what every text is where the chart says nothing either. */
  readonly plainText?: ChartTextStyle;
  /** The size of its title where the title states none. */
  readonly titlePt?: number;
  /** The titles that LibreOffice sets otherwise where they do not say. */
  readonly titlesByLibreOffice?: Partial<ChartTextStyles>;
  /**
   * Whether its legend lies over the plot because it does not say (§21.2.2.132), in a
   * file that Office 2007 did not write. LibreOffice has it beside the plot.
   */
  readonly legendOver?: true;
  /** …and its title. */
  readonly titleOver?: true;
  /**
   * The axes that are deleted because they do not say (§21.2.2.40), in such a file, and
   * how LibreOffice draws them, which has them there.
   */
  readonly axes?: {
    readonly catAxis?: ChartAxisLook;
    readonly valAxis?: ChartAxisLook;
    readonly secondaryValAxis?: ChartAxisLook;
    readonly seriesAxis?: ChartSeriesAxis;
  };
  /**
   * The angles that a chart's 3-D view (§21.2.2.228) leaves unsaid, in such a file, as
   * LibreOffice takes them.
   */
  readonly viewByLibreOffice?: { readonly rotX?: number; readonly rotY?: number };
  /**
   * The series, by index, whose points take a colour each because their group does
   * not say (§21.2.2.227), in such a file. LibreOffice has them in one.
   */
  readonly varied?: ReadonlyArray<number>;
  /**
   * Whether lines tie a pie's labels to their slices because its labels do not say
   * (§21.2.2.183), in such a file. LibreOffice has none.
   */
  readonly leaderLines?: true;
  /** The number format of an axis that is linked to its cells, theirs. */
  readonly formats?: {
    readonly valAxis?: string;
    readonly secondaryValAxis?: string;
    readonly xAxis?: string;
  };
}

/** A block-level chart reference (`c:chart`): its size and relationship id. */
export interface ChartBlock {
  /** §20.4.2.3 — present when the drawing is anchored (floating). */
  readonly float?: FloatAnchor;
  /** §17.3.2.41 — the run that holds the drawing is hidden (see `RunProperties.hidden`). */
  readonly hidden?: true;
  readonly chartRelId: string; // c:chart @r:id (resolve against the document's rels)
  readonly width: Pt;
  readonly height: Pt;
  /**
   * How large the chart is drawn against its own size, where a sheet is printed at
   * a scale: `width` and `height` are at it already, and all that stands in the
   * chart, its words and its rules, is drawn at it. Absent, its own size.
   */
  readonly scale?: number;
  /** §20.4.2.6 `wp:effectExtent` — the space its line keeps round it (see {@link InlineImage}); an anchored one's is its anchor's. */
  readonly effectExtent?: InlineImage['effectExtent'];
  readonly paragraphProperties: ParagraphProperties;
  /**
   * §17.3.2 — the properties of the run that holds the drawing, where it is alone
   * in its paragraph: their size counts in the line it stands on, and so does the
   * raise.
   */
  readonly runProperties?: RunProperties;
  /** `wp:docPr @descr/@title` — alternate text for the tagged-PDF Figure (`/Alt`). */
  readonly altText?: string;
  /** §21.1.2.3.5 `a:hlinkClick` of its name — where a click on it leads. */
  readonly link?: LinkTarget;
}

/** One top-level body item: a discriminated union over the block kinds. */
export type BodyElement =
  | { readonly kind: 'paragraph'; readonly paragraph: Paragraph }
  | { readonly kind: 'table'; readonly table: Table }
  | { readonly kind: 'image'; readonly image: ImageBlock }
  | { readonly kind: 'shape'; readonly shape: ShapeBlock }
  | { readonly kind: 'chart'; readonly chart: ChartBlock };

/** ECMA-376 Part 1 §17.6.13 `w:pgSz` — the section's page dimensions + orientation. */
export interface PageSize {
  readonly width: Pt;
  readonly height: Pt;
  readonly orientation?: 'portrait' | 'landscape';
}

/** §17.6.11 `w:pgMar` — the section's page margins (and header/footer offsets). */
export interface PageMargins {
  readonly top: Pt;
  readonly right: Pt;
  readonly bottom: Pt;
  readonly left: Pt;
  readonly header?: Pt;
  readonly footer?: Pt;
  /**
   * §17.6.11 `w:gutter` — the binding space, added to the left margin (or to
   * the top, when `w:settings/w:gutterAtTop` says so).
   */
  readonly gutter?: Pt;
}

/** §17.10 — which page class a header/footer reference applies to. */
export type HeaderFooterType = 'default' | 'first' | 'even';

/** §17.10.5/§17.10.2 `w:headerReference`/`w:footerReference` — a typed rels pointer. */
export interface HeaderFooterReference {
  readonly type: HeaderFooterType;
  readonly relationshipId: string;
}

/** §17.6.17 `w:sectPr` — a section's page setup, header/footer refs and columns. */
/** §17.18.77 ST_SectionMark — where a section starts (see {@link SectionProperties.sectionStart}). */
export type SectionStart = 'continuous' | 'nextPage' | 'nextColumn' | 'oddPage' | 'evenPage';

/**
 * Where a section's footnotes or endnotes start their count again
 * (ST_RestartNumber): never (`continuous`), at the section (`eachSect`), or
 * on each page (`eachPage`, footnotes only).
 */
export type NoteNumberRestart = 'continuous' | 'eachSect' | 'eachPage';

export interface SectionProperties {
  readonly pageSize?: PageSize;
  readonly margins?: PageMargins;
  readonly headers: ReadonlyArray<HeaderFooterReference>;
  readonly footers: ReadonlyArray<HeaderFooterReference>;
  /**
   * ECMA-376 §17.10.6 — `w:titlePg` toggle in `sectPr`. When true the first page
   * of the section uses the `first` header/footer references.
   */
  readonly titlePg?: boolean;
  /**
   * §17.6.12 `w:pgNumType w:start` — the number the section's first page is
   * printed with. Absent ⇒ the count carries on from the section before.
   */
  readonly pageNumberStart?: number;
  /**
   * §17.6.12 `w:pgNumType w:fmt` — how a PAGE field prints the section's page
   * numbers (§17.18.59): `lowerRoman` numbers a book's front matter i, ii,
   * iii before its body starts again at 1. Absent ⇒ decimal.
   */
  readonly pageNumberFormat?: NumberingFormat;
  /**
   * §17.11.17 `w:numFmt` of the section's `w:footnotePr` / `w:endnotePr`
   * ([MS-DOC] sprmSNfcFtnRef / sprmSNfcEdnRef) — the numerals its notes print
   * in, where the section states them. Word keeps them per section; the
   * document prints its notes in the last section's (see FlowDoc).
   */
  readonly footnoteFormat?: NumberingFormat;
  readonly endnoteFormat?: NumberingFormat;
  /**
   * `w:numStart` and `w:numRestart` of the section's `w:footnotePr` /
   * `w:endnotePr` ([MS-DOC] sprmSNFtn and sprmSRncFtn, sprmSNEdn and
   * sprmSRncEdn) — the number its notes start at and where their count starts
   * again, where the section states them. Absent, 1 and `continuous`. Word for
   * Mac reads them from the section alone, never from the settings or a
   * .doc's Dop (our probes nst and nstd, 20.12): see NoteCount.
   */
  readonly footnoteNumberStart?: number;
  readonly footnoteNumberRestart?: NoteNumberRestart;
  readonly endnoteNumberStart?: number;
  readonly endnoteNumberRestart?: NoteNumberRestart;
  /** §17.6.8 `w:lnNumType` — line numbers printed in the margin beside the text. */
  readonly lineNumbering?: {
    /** The numbers printed are those `countBy` divides. */
    readonly countBy: number;
    /** The number of the first line counted: one more than `w:start` says. */
    readonly start: number;
    /** How far the number stands off the text (`w:distance`); absent ⇒ Word's quarter inch. */
    readonly distancePt?: Pt;
    /** §17.18.55 — where the count restarts. */
    readonly restart: 'newPage' | 'newSection' | 'continuous';
    /**
     * §17.7.4.17 — the run the numbers are printed as in Word: the built-in
     * "line number" character style over the default paragraph style and the
     * document defaults, resolved. The line being numbered has no say in it:
     * Word sets the numbers of a Courier 24 line and of an Arial 8 line alike
     * in the default paragraph style's face and size. Absent where the reader
     * has no styles to resolve it from.
     */
    readonly runProperties?: RunProperties;
  };
  /**
   * ECMA-376 §17.15.1.36 — `w:evenAndOddHeaders` toggle in `word/settings.xml`
   * (document-wide, not per-section). When true even-numbered pages use the
   * `even` header/footer references.
   */
  readonly evenAndOddHeaders?: boolean;
  /** §17.6.4 `w:cols` — multi-column section layout. */
  readonly columns?: SectionColumns;
  /**
   * §17.6.10 `w:pgBorders` — the rules drawn around the page. `offsetFrom`
   * says what each edge's `spacePt` is measured from: the paper's edge, or the
   * text margin it stands outside of.
   */
  readonly pageBorders?: {
    readonly borders: CellBorders;
    readonly offsetFrom: 'page' | 'text';
    /**
     * §17.6.10 `@w:display` — the pages of the section they are drawn on: its
     * first page alone, or every page but its first. Absent ⇒ every page
     * (`allPages`). Word for Mac draws our probe pgb7 so, its .docx and the
     * .doc it saves from it alike.
     */
    readonly display?: 'firstPage' | 'notFirstPage';
  };
  /**
   * §17.6.22 `w:type` — where the section starts. `continuous` starts it on the
   * page already in hand rather than a fresh one; `nextPage` on the next sheet;
   * `oddPage` and `evenPage` on the next sheet of that PARITY, which means a
   * blank one in between when the count falls wrong. `nextColumn` starts it
   * in the next column of the page in hand where the section before has as many
   * columns, two or more, and Word 2010 or before wrote the document
   * (compatibility mode 14 or less), and as `nextPage` does otherwise.
   */
  readonly sectionStart?: SectionStart;
  /**
   * [MS-DOCX] `w15:footnoteColumns` — how many columns the footnotes of a
   * section of columns are set in, where Word lays them out in one band across
   * the page (compatibility mode 15). Unset, as many as the section has.
   */
  readonly footnoteColumns?: number;
  /**
   * §17.6.20 `w:textDirection` — which way the section's lines run. `tbRl`
   * sets each line top to bottom and the next one to the left of it: the
   * text turned a quarter clockwise on the sheet, which is how a viewer shows
   * a page turned by `/Rotate 90` whose words stood upright in its box. Word
   * lays a section out that way for `btLr` as well, so the layout reads both
   * alike. Only the body's text turns: the headers, the footers and every
   * drawing anchored to the page keep the sheet's own axes. Absent ⇒ left to
   * right, top to bottom.
   */
  readonly textDirection?: 'tbRl' | 'btLr';
  /**
   * §17.6.20 `tbRlV`, `tbLrV` — the section's lines run down, each to the right of the one
   * before. They are drawn level, which is reported as a loss.
   */
  readonly undrawnTextDirection?: 'tbRlV' | 'tbLrV';
  /**
   * §17.6.5 `w:docGrid` — the line grid a `lines`/`linesAndChars` section rules
   * its text onto, as the pitch in points. Every line of the section's text is
   * as tall as a whole number of these, however tall its own font makes it.
   * Absent ⇒ no grid (`w:type="default"`, or none stated).
   */
  readonly gridLinePitchPt?: Pt;
}

/**
 * §20.4.2.3 `wp:anchor` — a floating drawing's placement: out of the text's
 * flow, at the place its anchor names. The text runs over or under it (wrap
 * `'none'`), beside it (square/tight/through), or above and below it
 * (`topAndBottom`, which inside a table's cell takes its height from the
 * cell's flow).
 */
export interface FloatAnchor {
  /**
   * §20.4.2.3 / §17.18.104 — how body text runs past the drawing. `notBeside`
   * is the FRAME's own mode: the drawing keeps the place its anchor names, but
   * no text may stand beside it, so its band spans the whole column.
   */
  readonly wrap: 'none' | 'square' | 'tight' | 'through' | 'topAndBottom' | 'notBeside';
  readonly behind?: boolean; // wp:anchor @behindDoc
  /**
   * §20.4.2.3 `wp:anchor @relativeHeight` — the z-order among the floats on the
   * page: the higher number is drawn over the lower, whatever their order in
   * the document.
   */
  readonly zOrder?: number;
  readonly posH?: {
    /**
     * §20.4.3.4 ST_RelFromH. `leftMargin`/`rightMargin` are the margin BANDS
     * beside the text area, which is where a marginal note is placed:
     * tdf103573.docx centres one box in each, and read as plain `margin` they
     * both landed in the middle of the text and printed over each other.
     * `insideMargin`/`outsideMargin` are one band or the other by the page's
     * parity, and `character` is where the anchor stands in its line.
     */
    readonly relativeFrom:
      | 'margin'
      | 'page'
      | 'column'
      | 'character'
      | 'leftMargin'
      | 'rightMargin'
      | 'insideMargin'
      | 'outsideMargin';
    readonly offsetPt?: Pt; // wp:posOffset
    /**
     * §20.4.2.1 `wp:align` (§20.4.3.1 ST_AlignH). `inside` is the left on an
     * odd page and the right on an even one; `outside` the other way round.
     */
    readonly align?: 'left' | 'center' | 'right' | 'inside' | 'outside';
  };
  readonly posV?: {
    /**
     * §20.4.3.5 ST_RelFromV. `topMargin`/`bottomMargin` measure from the top
     * edge of the margin BAND they name — page-content-bottom.docx hangs a
     * square 312pt above the bottom margin, and read as plain `margin` it went
     * off the top of the page. `insideMargin`/`outsideMargin` are one band or
     * the other by the page's parity.
     */
    readonly relativeFrom:
      | 'margin'
      | 'page'
      | 'paragraph'
      | 'line'
      | 'topMargin'
      | 'bottomMargin'
      | 'insideMargin'
      | 'outsideMargin';
    readonly offsetPt?: Pt;
    /**
     * §20.4.2.2 `wp:align` (§20.4.3.2 ST_AlignV; VML: `mso-position-vertical`)
     * — a KEYWORD rather than an offset, which is how Word centres a watermark
     * in its page. `inside` is the top on an odd page and the bottom on an even
     * one; `outside` the other way round.
     */
    readonly align?: 'top' | 'center' | 'bottom' | 'inside' | 'outside';
  };
  /**
   * §20.4.2.3 `@wrapText` on the wrap element — which side(s) of the drawing
   * text may stand on. `bothSides` is the default and the only value that
   * fills BOTH gaps; `left`/`right` name one, `largest` the wider.
   */
  readonly wrapSide?: 'bothSides' | 'left' | 'right' | 'largest';
  /**
   * §20.4.2.16 `wp:wrapPolygon` — the outline that text hugging the drawing
   * (`tight`, `through`) keeps clear of, whatever the drawing shows: its points
   * in 21600ths of the extent, from the top left of the drawing unturned.
   */
  readonly wrapPolygon?: ReadonlyArray<readonly [x: number, y: number]>;
  /**
   * §20.4.2.3 `wp:anchor @layoutInCell` (VML `o:allowincell`) — present and
   * false when a drawing anchored inside a TABLE CELL is placed against the
   * page rather than against the cell. Absent means the default: the cell is
   * the frame every `relativeFrom` is measured in.
   */
  readonly inCell?: boolean;
  /**
   * §20.4.2.3 `wp:anchor @allowOverlap` off, `o:allowoverlap` off in VML, or
   * §17.4.56 `w:tblOverlap` `never` for a floating table: it may overlap no
   * other that is anchored on its page. Absent means it may.
   */
  readonly noOverlap?: true;
  /**
   * §20.4.2.3 `wp:anchor @distT/@distB/@distL/@distR` — how far the wrapped
   * text stands off each edge of the drawing. Absent sides are 0.
   */
  readonly wrapDist?: {
    readonly topPt: Pt;
    readonly bottomPt: Pt;
    readonly leftPt: Pt;
    readonly rightPt: Pt;
  };
  /**
   * §20.4.2.6 `wp:effectExtent` — how far the drawing's effects, or its turn,
   * reach past each edge of its extent. `'turned'`: as far as its turn takes it,
   * for a VML shape, which states none.
   */
  readonly effectExtent?:
    | 'turned'
    | {
        readonly topPt: Pt;
        readonly bottomPt: Pt;
        readonly leftPt: Pt;
        readonly rightPt: Pt;
      };
  /**
   * The box the drawing is placed by lies on its side with it, whatever the
   * version of Word: that of a .doc's drawing turned through a quarter. A
   * .docx's does so from compatibility mode 14 on.
   */
  readonly boxTurns?: true;
  /**
   * §17.3.1.11 `w:dropCap` — the float is a drop cap's frame. The text beside
   * it runs from its edge or from its paragraph's indent, whichever is
   * further, and a line whose top meets the frame's foot is beside it too.
   */
  readonly dropCap?: true;
  /**
   * §17.3.1.11 — the float is a text frame (`w:framePr`): text fills each side
   * of it wider than a quarter inch, where a drawing's side must hold more.
   */
  readonly textFrame?: true;
}

/**
 * §17.6.4 — column definitions: an equal-width `count` + gutter, or explicit
 * per-column widths/gutters (`w:col` children).
 */
export interface SectionColumns {
  readonly count: number;
  readonly spacePt: number;
  readonly explicit?: ReadonlyArray<{ readonly widthPt: number; readonly spacePt: number }>;
  /** §17.6.4 `w:sep` — a vertical rule drawn down the middle of every gutter. */
  readonly separator?: boolean;
}

/**
 * One section descriptor for a multi-section document (ECMA-376 §17.6.17). Each
 * section's `sectPr` lives either inside a paragraph's `pPr` (mid-document
 * break) or as the final child of `w:body` (final section). Records the
 * properties and the upper-exclusive bound in `BodyElement[]` the section
 * covers — section i applies to
 * `body[sections[i-1].endIndex..sections[i].endIndex)`.
 */
export interface Section {
  readonly properties: SectionProperties;
  readonly endIndex: number;
  /**
   * The worksheet this section IS, where a workbook was projected for a screen
   * rather than for paper (`ProjectSheetOptions.screen`): its tab's name. Such
   * a section is one surface with no pages — the grid as Excel shows it — and
   * a float in it is placed from the surface's top-left corner, which is the
   * corner of the first cell.
   */
  readonly sheet?: { readonly name: string };
}

/** The parsed WordprocessingML document: body, stylesheet, numbering and section setup. */
export interface DocumentModel {
  readonly body: ReadonlyArray<BodyElement>;
  readonly styleSheet: StyleSheet;
  readonly numbering?: Numbering;
  readonly section?: SectionProperties;
}

/**
 * Document metadata (PDF `/Info`-shaped, sourced from `docProps/core.xml` and/or
 * caller options). Lives in the model so FlowDoc can carry it format-neutrally.
 */
export interface DocumentInfo {
  readonly title?: string;
  readonly author?: string;
  readonly subject?: string;
  readonly keywords?: string;
  readonly creator?: string;
  /** Producer; defaults to "Ream" if not provided. */
  readonly producer?: string;
  /** ISO 8601 date; converted to PDF date format (`D:YYYYMMDDHHmmSS`). */
  readonly creationDate?: Date;
  readonly modificationDate?: Date;
}
