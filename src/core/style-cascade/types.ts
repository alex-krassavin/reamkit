// Fully-resolved properties consumed by the renderer.
// Every field is required — the cascade has already collapsed all undefined
// values against document defaults and style inheritance.

import type {
  Alignment,
  CellBorders,
  CellShading,
  FontFamilyMap,
  FrameProperties,
  LatinForm,
  LetterForms,
  Ligatures,
  NumberingReference,
  PlainColor,
  RunProperties,
  ScriptType,
  ShapeShadow,
  SpacingInLines,
  TabStop,
  TextOutline,
  UnderlineStyle,
  VerticalAlign,
} from '@/core/document-model';
import type { Pt } from '@/core/ir';
import type { ShapeGradient } from '@/core/vector';
import { halfPtToPt, twipsToPt } from '@/core/ir';

/**
 * A run's fully-resolved properties: every field required because the cascade
 * has collapsed all inheritance against document defaults and the style chain.
 * Consumed directly by the renderer.
 */
export interface ResolvedRunProperties {
  readonly bold: boolean;
  readonly italic: boolean;
  readonly underline: UnderlineStyle;
  /** §17.3.2.40 `w:u @w:color` — the underline's own colour; absent means the text's. */
  readonly underlineColorHex?: string;
  /** How deep each line of a worksheet's accounts is (see `RunProperties.accountsUnderlinePt`). */
  readonly accountsUnderlinePt?: Pt;
  readonly strike: boolean;
  /** Two lines through the words (see `RunProperties.doubleStrike`). */
  readonly doubleStrike?: boolean;
  /** §17.3.2.5 `w:caps` — displayed in capitals. */
  readonly caps: boolean;
  /** §17.3.2.33 `w:smallCaps` — displayed in capitals, the lower case smaller. */
  readonly smallCaps: boolean;
  /** §17.3.2.41 `w:vanish` — hidden text; absent when it shows. */
  readonly hidden?: boolean;
  /** §17.3.2.44 `w:webHidden` — hidden on a web page; absent when it is not. */
  readonly webHidden?: boolean;
  /** §17.3.2.36 `w:specVanish` — see `RunProperties.specVanish`; absent when unstated. */
  readonly specVanish?: boolean;
  readonly fontSizePt: Pt;
  /** §17.3.2.38 — `fontSizePt` is the root default, which no layer of the cascade stated. */
  readonly fontSizeDefault?: boolean;
  readonly colorHex: string;
  /** §17.3.2.6 — `colorHex` is the automatic colour, which no layer of the cascade named. */
  readonly colorAuto?: boolean;
  /** What `colorHex` would be but for a `w14:textFill` (see `RunProperties.plainColor`). */
  readonly plainColor?: PlainColor;
  readonly fontFamily: FontFamilyMap;
  /**
   * §17.3.2.26 — the eastAsia slot was stated by a pointer at a theme font the
   * document leaves empty, which leaves the cascade unnamed. Word sets such a
   * run's Hangul in Malgun Gothic and its Han and Kana in MS Mincho, as for a
   * face without them, not by the class of its Latin face as where no layer
   * states the slot: Times New Roman's Hangul in Malgun Gothic, not Batang
   * (Word for Mac's PDF of our probe eaunset1, 16.12).
   */
  readonly eastAsiaEmpty?: boolean;
  /**
   * §17.3.2.26 — `w:hint="eastAsia"` holds: the characters Western and East
   * Asian text share are set in the eastAsia font (see `fontSlotOf`). Or
   * `w:hint="cs"`, which Word sets no character otherwise by and LibreOffice
   * sets the run's weak ones complex by (see `withLibreOfficeScriptTypes`).
   */
  readonly fontHint?: 'eastAsia' | 'cs';
  readonly verticalAlign: VerticalAlign;
  /** How far a super- or subscript stands off the line, of its size (see `RunProperties.scriptRise`). */
  readonly scriptRise?: number;
  /** §17.3.2.24 `w:position` — the text raised (lowered where negative); absent, none. */
  readonly raisePt?: Pt;
  readonly rtl: boolean;
  /** §17.3.2.7 `w:cs` — the run is complex script whole; absent when it is not. */
  readonly complexScript?: boolean;
  /**
   * §17.3.2.2 `w:bCs`, §17.3.2.17 `w:iCs`, §17.3.2.39 `w:szCs` — what a run
   * marked `rtl` or `complexScript` is set bold, italic and at; on such a run
   * of a Word source, `bold`, `italic` and `fontSizePt` are these already.
   */
  readonly boldCs?: boolean;
  readonly italicCs?: boolean;
  readonly fontSizeCsPt?: Pt;
  /** Italic drawn as the upright faces leaning so (see `RunProperties.italicShear`). */
  readonly italicShear?: number;
  /** A European number Word draws in the run's ascii face (see `RunProperties.europeanNumber`). */
  readonly europeanNumber?: true;
  /** Fullwidth digits Word draws in the run's eastAsia face (see `RunProperties.eastAsianNumber`). */
  readonly eastAsianNumber?: true;
  /** LibreOffice's script type of the run's characters (see `RunProperties.scriptType`). */
  readonly scriptType?: ScriptType;
  /** The `w:b`, `w:i` and `w:sz` of a complex-script run (see `RunProperties.latinForm`). */
  readonly latinForm?: LatinForm;
  /**
   * Natural language (`w:lang @w:val`). Optional — only set when the source
   * specifies one; consumed by the tagged-PDF per-element `/Lang`, never layout.
   */
  readonly lang?: string;
  /**
   * The language the run's East Asian text is written in, where the source
   * names one: which of the Han faces draws its ideographs.
   */
  readonly eastAsianLang?: string;
  /**
   * The language the run's complex-script text is written in, where the
   * source names one: how Word reads its right-to-left numbers.
   */
  readonly bidiLang?: string;
  /** §17.3.2.32 — the background painted behind the run's glyphs. */
  readonly shadingColorHex?: string;
  /** §17.3.2.15 — the run's highlight, which shows over its shading. */
  readonly highlightColorHex?: string;
  /** §17.3.2.35 — extra space between the run's characters, in points. */
  readonly letterSpacingPt?: Pt;
  /** §17.3.2.43 — the share of its own width each character is set at. */
  readonly widthScale?: number;
  /** §17.3.2.19 — the run is kerned at this size and above (0: not at all). */
  readonly kerningMinPt?: Pt;
  /** [MS-DOCX] `w14:ligatures` — the face's ligatures the run is set with. */
  readonly ligatures?: Ligatures;
  /** [MS-DOCX] `w14:numForm` and its like — the forms the run asks its face for. */
  readonly letterForms?: LetterForms;
  /** §21.1.2.3.9 — a line drawn round the glyphs themselves. */
  readonly textOutline?: TextOutline;
  /** How opaque the letters' own fill is, `0..1`: 0 leaves their outline alone. */
  readonly textAlpha?: number;
  /** §20.1.8.33 — the sweep of colours the letters are filled with, on each line the whole of it. */
  readonly textGradient?: ShapeGradient;
  /** §20.1.8.45 — the shadow of the letters. */
  readonly letterShadow?: ShapeShadow;
}

/**
 * A paragraph's fully-resolved properties: every field required, the cascade
 * having collapsed all inheritance. Consumed directly by the renderer.
 */
export interface ResolvedParagraphProperties {
  readonly alignment: Alignment;
  readonly spacingBefore: Pt;
  /**
   * §17.3.1.3 `w:beforeAutospacing` — present, and equal to
   * {@link spacingBefore}, where the space before is the automatic (HTML) one:
   * Word does not give it to the document's first paragraph.
   */
  readonly spacingBeforeAuto?: Pt;
  /**
   * The `w:before` the automatic space, or one in lines, stands over: what is
   * left where a layer turns it off.
   */
  readonly spacingBeforeStated?: Pt;
  readonly spacingAfter: Pt;
  /**
   * §17.3.1.1 `w:afterAutospacing` — present, and equal to
   * {@link spacingAfter}, where the space after is the automatic (HTML) one.
   */
  readonly spacingAfterAuto?: Pt;
  /** The `w:after` the automatic space stands over (see {@link spacingBeforeStated}). */
  readonly spacingAfterStated?: Pt;
  /** See {@link ParagraphProperties.spacingBeforeAutoIdle}. */
  readonly spacingBeforeAutoIdle?: true;
  readonly spacingAfterAutoIdle?: true;
  /** §17.3.1.33 — the space before as stated in lines, by a layer or by one below. */
  readonly spacingBeforeLines?: SpacingInLines;
  readonly spacingAfterLines?: SpacingInLines;
  readonly spacingLine: Pt;
  readonly spacingLineRule: 'auto' | 'exact' | 'atLeast';
  /**
   * Where the package leaves `w:pPrDefault` out: {@link spacingAfter} is the
   * cascade's root, which Word sets in its template's instead (see
   * `StyleSheet.wordTemplate`).
   */
  readonly spacingAfterDefault?: boolean;
  /** …and so {@link spacingLine}. */
  readonly spacingLineDefault?: boolean;
  readonly indentLeft: Pt;
  readonly indentRight: Pt;
  readonly indentFirstLine: Pt;
  readonly pageBreakBefore: boolean;
  /** §17.3.1.15 — on the same page as the start of the next paragraph. */
  readonly keepNext: boolean;
  /** §17.3.1.14 — every line on one page. */
  readonly keepLines: boolean;
  /** §17.3.1.44 — no first or last line left alone on a page. */
  readonly widowControl: boolean;
  /** §17.3.1.9 — drop the space between this paragraph and a same-styled neighbour. */
  readonly contextualSpacing: boolean;
  /** §17.3.1.37 — the paragraph's tab stops, in ascending position order. */
  readonly tabs: ReadonlyArray<TabStop>;
  /** §17.3.1.24 `w:pBdr` — rules drawn around the paragraph. */
  readonly borders?: CellBorders;
  /** §17.3.1.31 `w:pPr/w:shd` — the paragraph's own background fill. */
  readonly shading?: CellShading;
  readonly bidi: boolean;
  /**
   * ECMA-376 §17.3.1.20 — resolved outline level (0–8). Undefined = body text.
   * Used only by tagged-PDF heading detection.
   */
  readonly outlineLevel?: number;
  /**
   * The paragraph's style id (e.g. `"Heading2"`), carried through for heading
   * detection when a style lacks an explicit outline level.
   */
  readonly styleId?: string;
  /**
   * §17.3.1.29 `w:pPr/w:rPr` — the formatting of the paragraph MARK. An empty
   * paragraph is as tall as its mark, so dropping this on resolution collapsed
   * a 36pt empty cell to a line of body text (conditionalstyles-tbllook.docx).
   */
  readonly runProperties?: RunProperties;
  /** §17.3.1.11 — the paragraph floats as a text frame. */
  readonly frame?: FrameProperties;
  /** §17.3.1.41 — which way the paragraph's lines run (`lrTb` is not recorded). */
  readonly textDirection?: 'btLr' | 'tbRl' | 'tbRlV';
  /** §17.3.1.32 — whether these lines stand on the section's grid. Absent ⇒ they do. */
  readonly snapToGrid?: boolean;
  /** Whether East Asian letters stand apart from Latin ones beside them. Absent ⇒ they do. */
  readonly spaceBesideLatin?: boolean;
  /** Whether they stand apart from digits. Absent ⇒ they do. */
  readonly spaceBesideDigits?: boolean;
  /** §17.3.1.35 — the section's line numbers pass these lines over. Absent ⇒ they do not. */
  readonly suppressLineNumbers?: boolean;
  /**
   * §17.6.17 — the paragraph mark carries the section break, so a paragraph
   * with no content of its own prints nothing at all.
   */
  readonly sectionBreak?: boolean;
  /**
   * §17.9 list reference, carried through for tagged-PDF list structure
   * (L/LI nesting) — markers themselves are materialized by `applyNumbering`.
   */
  readonly numbering?: NumberingReference;
  /**
   * §17.6.5 — the line pitch of the section's document grid, in points. Not a
   * property of the paragraph at all: the section it falls in owns it, and the
   * layout stamps it here so a line knows the grid it stands on.
   */
  readonly gridLinePitchPt?: Pt;
  /** The lines stand on that grid as LibreOffice sets them, not as Word does. */
  readonly gridOfLibreOffice?: true;
  /**
   * §17.15.1.25 — the interval of the document's automatic tab stops, in
   * points. Not a Word paragraph's either: the document's settings own it, and
   * the layout stamps it here, beside the grid, so a tab knows where the stops
   * past the paragraph's own fall. A slide's paragraph states its own
   * (§21.1.2.2.7 `defTabSz`). Absent ⇒ half an inch.
   */
  readonly defaultTabStopPt?: Pt;
}

/**
 * The root of the run cascade: what a run is where no layer, `docDefaults`
 * included, states a property. Its 11 pt is not what Word sets a run that
 * states no size in, which is 10 pt: `fontSizeDefault` keeps the root's size
 * apart from a stated one, for the profile that sets it as Word does (see
 * `withWordDefaultFont`).
 */
export const DEFAULT_RESOLVED_RUN: ResolvedRunProperties = {
  bold: false,
  italic: false,
  underline: 'none',
  strike: false,
  caps: false,
  smallCaps: false,
  fontSizePt: halfPtToPt(22),
  fontSizeDefault: true,
  colorHex: '000000',
  colorAuto: true,
  fontFamily: {},
  verticalAlign: 'baseline',
  rtl: false,
};

/** Word's empty-document paragraph defaults (used when `docDefaults` is absent). */
export const DEFAULT_RESOLVED_PARAGRAPH: ResolvedParagraphProperties = {
  alignment: 'left',
  spacingBefore: twipsToPt(0),
  spacingAfter: twipsToPt(0),
  spacingLine: twipsToPt(240),
  spacingLineRule: 'auto',
  indentLeft: twipsToPt(0),
  indentRight: twipsToPt(0),
  indentFirstLine: twipsToPt(0),
  pageBreakBefore: false,
  keepNext: false,
  keepLines: false,
  // §17.3.1.44 — on where nothing says otherwise: Word's Normal states no
  // `w:widowControl` and keeps a paragraph's lines in twos across a page.
  widowControl: true,
  contextualSpacing: false,
  tabs: [],
  bidi: false,
};

/**
 * {@link DEFAULT_RESOLVED_PARAGRAPH} for a package that leaves `w:pPrDefault`
 * out: the same, marking its space after and its line spacing as the root's,
 * which Word sets in its template's instead (see `StyleSheet.wordTemplate`).
 */
export const TEMPLATE_RESOLVED_PARAGRAPH: ResolvedParagraphProperties = {
  ...DEFAULT_RESOLVED_PARAGRAPH,
  spacingAfterDefault: true,
  spacingLineDefault: true,
};
