// Minimal PowerPoint 97–2003 `.ppt` builder for tests — packs a `PowerPoint
// Document` stream (a DocumentContainer with a slide list, plus a SlideContainer
// per slide) and a `Current User` stream into a CFB container, so the `.ppt`
// reader has a deterministic input without a checked-in binary. Mirrors
// build-doc.ts: it writes exactly the records ppt-text.ts reads back — the record
// headers, the Current User → UserEditAtom → PersistDirectoryAtom indirection
// (with absolute stream offsets), the SlideListWithText with its per-slide
// SlidePersistAtoms, and the TextCharsAtom / TextBytesAtom text atoms — so the
// round trip validates the offset / persist / record logic rather than restating it.

import { buildCfb } from './build-cfb';

// [MS-PPT] record types the builder emits.
const RT_DOCUMENT = 0x03e8;
const RT_DOCUMENT_ATOM = 0x03e9;
const RT_SLIDE_LIST_WITH_TEXT = 0x0ff0;
const RT_SLIDE_SHOW_INFO_ATOM = 0x03f9;
const RT_SLIDE_PERSIST_ATOM = 0x03f3;
const RT_SLIDE = 0x03ee;
const RT_USER_EDIT_ATOM = 0x0ff5;
const RT_PERSIST_DIRECTORY_ATOM = 0x1772;
const RT_CURRENT_USER_ATOM = 0x0ff6;
const RT_TEXT_CHARS_ATOM = 0x0fa0;
const RT_STYLE_TEXT_PROP_ATOM = 0x0fa1;
const RT_TEXT_BYTES_ATOM = 0x0fa8;
const RT_TEXT_SPECIAL_INFO_ATOM = 0x0faa;
const RT_TEXT_SPECIAL_INFO_DEFAULT_ATOM = 0x0fa9;
const RT_TEXT_HEADER_ATOM = 0x0f9f;
const RT_OUTLINE_TEXT_REF_ATOM = 0x0f9e;
const RT_TEXT_MASTER_STYLE_ATOM = 0x0fa3;
const RT_TEXT_RULER_ATOM = 0x0fa6;
const RT_PP_DRAWING = 0x040c;
const RT_DRAWING_GROUP = 0x040b;
const RT_SLIDE_ATOM = 0x03ef;
const RT_MAIN_MASTER = 0x03f8;
const RT_ENVIRONMENT = 0x03f2;
const RT_FONT_COLLECTION = 0x07d5;
const RT_FONT_ENTITY_ATOM = 0x0fb7;
const RT_COLOR_SCHEME_ATOM = 0x07f0;
const COLOR_SCHEME_INSTANCE = 1; // slideSchemeColorSchemeAtom (vs scheme-list 6)
const SLIDE_FLAG_MASTER_SCHEME = 0x0002; // slideAtom.slideFlags.fMasterScheme
const SLIDE_FLAG_MASTER_OBJECTS = 0x0001; // slideAtom.slideFlags.fMasterObjects
const SLIDE_FLAG_MASTER_BACKGROUND = 0x0004; // slideAtom.slideFlags.fMasterBackground
const COLORREF_FLAG_SCHEME = 0x08; // OfficeArtCOLORREF fSchemeIndex flags byte

// OfficeArt (Escher) record types for the picture store + picture shapes (PPT-3).
const FBT_DGG_CONTAINER = 0xf000;
const FBT_BSTORE_CONTAINER = 0xf001;
const FBT_BSE = 0xf007;
const FBT_SP_CONTAINER = 0xf004;
const FBT_FSP = 0xf00a;
const FBT_OPT = 0xf00b;
const FBT_CLIENT_TEXTBOX = 0xf00d;
const FBT_CLIENT_ANCHOR = 0xf010;
const FBT_SPGR_CONTAINER = 0xf003;
const FBT_SPGR = 0xf009;
const FBT_CHILD_ANCHOR = 0xf00f;
const PROP_FILL_TYPE = 0x0180;
const PROP_GTEXT_UNICODE_COMPLEX = 0x80c0; // gtextUNICODE with fComplex
const PROP_GTEXT_SIZE = 0x00c3;
const PROP_GTEXT_FONT_COMPLEX = 0x80c5; // gtextFont with fComplex
const PROP_FILL_WIDTH = 0x0189;
const PROP_FILL_HEIGHT = 0x018a;
const PROP_FILL_BLIP_COMPLEX = 0x8186; // fillBlip with fComplex: the blip follows
const FBT_BLIP_PNG_INLINE = 0xf01e;
const FBT_CLIENT_DATA = 0xf011;
const RT_PLACEHOLDER_ATOM = 0x0bc3;
const RT_HEADERS_FOOTERS = 0x0fd9;
const RT_HEADERS_FOOTERS_ATOM = 0x0fda;
const RT_CSTRING = 0x0fba;
const RT_DOC_INFO_LIST = 0x07d0;
const RT_PROG_TAGS = 0x1388;
const RT_PROG_BINARY_TAG = 0x138a;
const RT_BINARY_TAG_DATA_BLOB = 0x138b;
const RT_BLIP_COLLECTION9 = 0x07f8;
const RT_BLIP_ENTITY9_ATOM = 0x07f9;
const RT_TEXT_MASTER_STYLE9_ATOM = 0x0fad;
const RT_STYLE_TEXT_PROP9_ATOM = 0x0fac;
const RT_OUTLINE_TEXT_PROPS9 = 0x0fae;
const RT_OUTLINE_TEXT_PROPS_HEADER9_ATOM = 0x0faf;
const FIRST_SLIDE_ID = 256;
const HF_INSTANCE_SLIDES = 0x003;
const FBT_BLIP_PNG = 0xf01e;
const PROP_PIB_ID = 0x4104; // OPT property id: pib (0x0104) with the fBid flag (0x4000)
const PROP_FILL_COLOR = 0x0181;
const PROP_FILL_BACK_COLOR = 0x0183;
const PROP_FILL_ANGLE = 0x018b;
const PROP_FILL_FOCUS = 0x018c;
const PROP_LINE_COLOR = 0x01c0;
const PROP_FILL_BOOLS = 0x01bf; // fill style booleans (fFilled + its usage bit)
const PROP_LINE_BOOLS = 0x01ff; // line style booleans (fLine + its usage bit)
const PROP_GEO_LEFT = 0x0140; // geometry bounds (simple LONGs), PPT-7
const PROP_GEO_TOP = 0x0141;
const PROP_GEO_RIGHT = 0x0142;
const PROP_GEO_BOTTOM = 0x0143;
const PROP_VERTICES_COMPLEX = 0x8145; // pVertices (0x0145) with the fComplex flag (0x8000)
const PROP_SEGMENT_INFO_COMPLEX = 0x8146; // pSegmentInfo (0x0146) with fComplex
const FSP_FLAG_BACKGROUND = 0x0400; // OfficeArtFSP.fBackground
const ARRAY_HEADER_BYTES = 6; // IMsoArray: nElems, nElemsAlloc, cbElem
const MASTER_PER_POINT = 8; // 576 master units / inch ÷ 72 points / inch

const TOKEN_UNENCRYPTED = 0xe391c05f;
const TOKEN_ENCRYPTED = 0xf3d1c4df;

// DocumentAtom.slideSize unit: master units, 576 per inch (must match ppt-text.ts).
const MASTER_UNITS_PER_INCH = 576;

// A run of character formatting in a StyleTextPropAtom, over `length` characters.
/** What a [MS-PPT] TextPFException9 states of a paragraph's bullet; a level's or a text's own. */
export interface PptProps9 {
  /** bulletBlipRef, 0xFFFF for no picture. */
  readonly blipRef?: number;
  readonly numbered?: boolean;
  /** The scheme of its numbers and the first of them; `false` leaves both out. */
  readonly scheme?: readonly [scheme: number, startNum: number] | false;
}

export interface PptStyleRun {
  /** [MS-PPT] CFStyle.pp9rt — which entry of the StyleTextProp9Atom is the run's. */
  readonly pp9rt?: number;
  readonly length: number;
  // Stated off as well as on: false sets the mask's bit and not the style's.
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly shadow?: boolean;
  readonly sizePt?: number;
  readonly colorHex?: string; // 6-hex → an explicit-RGB ColorIndexStruct (index 0xFE)
  // A ColorIndexStruct naming a SCHEME slot (index 0–7) instead of an sRGB.
  readonly colorSchemeIndex?: number;
  // An index into the deck's font collection (see BuildPptOptions.fonts).
  readonly fontRef?: number;
  // The face of the run's East Asian text (oldEAFontRef), by the same index.
  readonly eastAsianFontRef?: number;
  // The face of the run's symbol characters (symbolFontRef), by the same index.
  readonly symbolFontRef?: number;
  /** §2.9.14 position: hundredths above the line, below it where negative. */
  readonly position?: number;
}

// A paragraph run in a StyleTextPropAtom, over `length` characters.
/** What a TextPFException (§2.9.20) states, of a paragraph or of a master's level. */
export interface PptParaProps {
  readonly align?: number; // TextAlignmentEnum: 0 left, 1 center, 2 right, 3 justify, 4 distribute
  // §2.9.20 bulletFlags.fHasBullet + bulletChar (the character, often a symbol
  // font's — Wingdings 0x6C is the filled circle).
  readonly hasBullet?: boolean;
  readonly bulletChar?: number;
  /** §2.9.22 fBulletHasFont + §2.9.20 bulletFontRef — the bullet's face, by font collection index. */
  readonly bulletFontRef?: number;
  /** §2.9.20 bulletSize: 25–400 per cent of the first run's size, −4000 to −1 points. */
  readonly bulletSize?: number;
  /** §2.9.20 bulletColor: 6-hex RGB or a scheme slot; with it fBulletHasColor, on. */
  readonly bulletColor?: string | number;
  /** §2.9.22 fBulletHasColor stated by itself, or as off. */
  readonly bulletHasColor?: boolean;
  /** §2.9.20 defaultTabSize, in master units, and §2.9.23 TabStops: places and §2.13.32 kinds. */
  readonly defaultTabSize?: number;
  readonly tabStops?: ReadonlyArray<readonly [at: number, kind: number]>;
  /** §2.9.20 leftMargin / indent, in MASTER UNITS — 576 to the inch, eight to the point. */
  readonly leftMargin?: number;
  readonly indent?: number;
  /** §2.2.20 ParaSpacing — negative is master units, positive a percentage of the line. */
  readonly lineSpacing?: number;
  readonly spaceBefore?: number;
  readonly spaceAfter?: number;
  /** §2.9.20 textDirection: 0 left to right, 1 right to left. */
  readonly textDirection?: number;
}

export interface PptParaStyleRun extends PptParaProps {
  readonly length: number;
  readonly level?: number; // indent level 0–4
}

export interface PptSlideInput {
  /** The flags of a SlideShowSlideInfoAtom (0x04 hides the slide, 0x01 waits for a click). */
  readonly showFlags?: number;
  // Inline drawing text (a TextCharsAtom, UTF-16), paragraphs split by '\r'.
  readonly text?: string;
  /** A TextHeaderAtom before the inline text, stating its §2.13.33 text type. */
  readonly textType?: number;
  // Inline drawing text as a TextBytesAtom (cp1252) instead of UTF-16.
  readonly textBytes?: string;
  // Outline text in the slide list (the fallback when a slide has no inline text).
  readonly outline?: string;
  // Several outline texts, each with its TextHeaderAtom text type — what a shape's
  // OutlineTextRefAtom indexes into.
  // One of no text is its header alone, as PowerPoint writes an empty placeholder's.
  readonly outlineTexts?: ReadonlyArray<{ readonly textType: number; readonly text?: string }>;
  // Wrap the inline text in a PPDrawing container, to exercise recursive descent.
  /** The StyleTextProp9Atoms of the slide's texts in that list, by their place in it. */
  readonly outlineProps9?: Readonly<Record<number, ReadonlyArray<PptProps9>>>;
  readonly nested?: boolean;
  // A StyleTextPropAtom for the inline text: character runs and/or paragraph runs.
  // Lengths sum to the raw text length; the builder adds the phantom terminator.
  readonly charRuns?: ReadonlyArray<PptStyleRun>;
  readonly paraRuns?: ReadonlyArray<PptParaStyleRun>;
  // A TextSpecialInfoAtom for the inline text: language runs over `length`
  // characters, by LCID; the builder adds the phantom terminator.
  readonly langRuns?: ReadonlyArray<{
    readonly length: number;
    readonly lang?: number;
    readonly altLang?: number;
  }>;
  // A picture shape referencing the deck image at this 1-based index (pib).
  readonly imageRef?: number;
  // Positioned shapes: each an SpContainer with an OfficeArtClientAnchor (the
  // rectangle, given in points) and a client text box and/or a picture (PPT-4).
  readonly boxes?: ReadonlyArray<PptBoxInput>;
  // Grouped shapes: an SpgrContainer whose first child is the group shape (PPT-15).
  readonly groups?: ReadonlyArray<PptGroupInput>;
  // The slide's own colour scheme (8 × 6-hex RGB) — a SlideSchemeColorSchemeAtom
  // in the SlideContainer, so a shape's scheme-relative colour resolves (PPT-6).
  readonly colorScheme?: ReadonlyArray<string>;
  // Set slideAtom.slideFlags.fMasterScheme so the slide follows the master at
  // masterIndex (default 0) for its scheme instead of its own (PPT-6).
  readonly followMasterScheme?: boolean;
  // Set slideAtom.slideFlags.fMasterObjects, so the master's shapes are drawn
  // under the slide's own (PPT-14).
  readonly followMasterObjects?: boolean;
  // Set slideAtom.slideFlags.fMasterBackground, so the slide shows the master's
  // background rather than the one it holds of its own (PPT-12).
  readonly followMasterBackground?: boolean;
  readonly masterIndex?: number;
  /** §2.13.25 SlideLayoutType: 0 a title slide, 1 (the default) a title and a body. */
  readonly layout?: number;
}

// A positioned drawing shape for the fixture.
/** A link on words: an InteractiveInfoAtom in its container, and the TextInteractiveInfoAtom after it. */
export interface PptTextLink {
  readonly from: number;
  readonly to: number;
  /** InteractiveInfoActionEnum: 0 nothing, 1 a macro, 3 a jump, 4 (where unstated) a URL. */
  readonly action?: number;
  /** exHyperlinkIdRef, the number of one of `BuildPptOptions.hyperlinks`. */
  readonly id?: number;
  /** InteractiveInfoJumpEnum: 1 the next slide, 2 the one before, 3 the first, 4 the last, 6 the end. */
  readonly jump?: number;
  /** LinkToEnum: 0 the next slide, 1 the one before, 2 the first, 3 the last, 7 a slide, 8 (unstated) a URL. */
  readonly linkTo?: number;
  /** For the mouse over the words, not a click on them. */
  readonly over?: boolean;
}

export interface PptBoxInput {
  readonly anchor?: {
    readonly x: number;
    readonly y: number;
    readonly w: number;
    readonly h: number;
  };
  readonly text?: string; // a client text box (UTF-16), paragraphs split by '\r'
  /**
   * The field atoms after the text: a record type, the character it stands for,
   * and the number of a date's format.
   */
  readonly fields?: ReadonlyArray<{
    readonly type: number;
    readonly at: number;
    readonly format?: number;
  }>;
  /** The links after the text: the words each is on and what its InteractiveInfoAtom says. */
  readonly links?: ReadonlyArray<PptTextLink>;
  /** What a click on the shape itself does, and what the mouse over it does. */
  readonly clicks?: ReadonlyArray<Omit<PptTextLink, 'from' | 'to'>>;
  /** A TextSpecialInfoAtom after the box's text, as for a slide's inline text. */
  readonly langRuns?: PptSlideInput['langRuns'];
  // A StyleTextPropAtom after the box's text, as for a slide's inline text:
  // lengths sum to the text's, the builder adds the phantom terminator.
  readonly charRuns?: ReadonlyArray<PptStyleRun>;
  readonly paraRuns?: ReadonlyArray<PptParaStyleRun>;
  // A TextRulerAtom after the box's text (§2.9.29): by 0-based level, the left
  // margin and the indent it states, in master units.
  readonly ruler?: ReadonlyArray<{
    readonly level: number;
    readonly left?: number;
    readonly indent?: number;
  }>;
  /** What that ruler says of tabs: its defaultTabSize and its TabStops, in master units. */
  readonly rulerTabs?: Pick<PptParaProps, 'defaultTabSize' | 'tabStops'>;
  /** A StyleTextProp9Atom in the shape's own tags. */
  readonly props9?: ReadonlyArray<PptProps9>;
  // A client text box holding only an OutlineTextRefAtom at this 0-based index.
  readonly outlineRef?: number;
  readonly imageRef?: number; // a picture shape (1-based pib index)
  // §2.3.23 cropFrom* — the fraction of each edge of the SOURCE cut away, as a
  // plain fraction here (the builder writes the 16.16 fixed-point the file uses).
  readonly crop?: {
    readonly left?: number;
    readonly top?: number;
    readonly right?: number;
    readonly bottom?: number;
  };
  // §2.3.23 pictureTransparent — the colour the picture is drawn WITHOUT.
  readonly transparentHex?: string;
  readonly shapeType?: number; // an autoshape: the FSP recInstance (MSOSPT)
  // [MS-ODRAW] §2.2.40 FSP flags beyond fBackground (fFlipH 0x40, fFlipV 0x80).
  readonly fspFlags?: number;
  // Further simple FOPT properties, as [id, value] (rotation 0x0004, adjustValue 0x0147, …).
  readonly props?: ReadonlyArray<readonly [number, number]>;
  readonly fillColorHex?: string; // OPT fillColor (6-hex literal RGB)
  // MS-ODRAW §2.3.7.3 fillBackColor — the far end of a shade, and the colour a
  // PATTERN's clear bits show through to.
  readonly backColorHex?: string;
  // §2.3.7.43 / §2.3.8.44 — state fFilled / fLine as OFF, so the colours above
  // are stated but not used.
  readonly noFill?: boolean;
  readonly noLine?: boolean;
  // An OfficeArtClientData holding a PlaceholderAtom: on a master this shape is
  // a prototype, not decoration (PPT-14).
  readonly placeholder?: boolean;
  // §2.9.51 OEPlaceholderAtom.placeholderId — 7 date, 8 slide number, 9 footer.
  readonly placeholderId?: number;
  // MS-ODRAW fBackground: the shape states the SLIDE's background, not content.
  readonly background?: boolean;
  readonly lineColorHex?: string; // OPT lineColor (6-hex literal RGB)
  readonly fillSchemeIndex?: number; // OPT fillColor as a scheme index (0–7), PPT-6
  readonly lineSchemeIndex?: number; // OPT lineColor as a scheme index (0–7), PPT-6
  readonly fillSysColor?: number; // OPT fillColor as a Windows system-colour index, PPT-8
  readonly freeform?: PptFreeformInput; // exact custom geometry (PPT-7)
  // A picture fill: MSOFILLTYPE (2 texture / 3 picture) plus the blip carried
  // INLINE as the fillBlip property's complex data (PPT-15).
  readonly pictureFill?: {
    readonly fillType: number;
    readonly png: Uint8Array;
    // MS-ODRAW §2.3.7.11/.12 `fillWidth` / `fillHeight`, in EMU.
    readonly tileEmu?: readonly [number, number];
  };
  // MS-ODRAW §2.3.7 — a shaded fill: `fillType` 4..8, the far colour, the
  // angle and the focus as they are stated (§2.3.7.14, §2.3.7.15), the point it
  // runs out of, for a type of 5 or 6, and whether it turns with its shape.
  readonly gradientFill?: {
    readonly fillType: number;
    readonly backColorHex: string;
    readonly angleDeg?: number;
    readonly focusPct?: number;
    readonly centre?: { readonly x: number; readonly y: number };
    readonly turnsWithShape?: boolean;
  };
  // A grouped shape's rectangle, in the enclosing group's coordinate space.
  readonly childAnchor?: readonly [number, number, number, number];
  // MS-ODRAW §2.3.22 WordArt: gtextUNICODE / gtextSize / gtextFont.
  readonly wordArt?: { readonly text: string; readonly sizePt?: number; readonly font?: string };
}

/** A group of shapes: where it sits on the slide, and the space its children use. */
export interface PptGroupInput {
  readonly anchor: {
    readonly x: number;
    readonly y: number;
    readonly w: number;
    readonly h: number;
  };
  readonly box: readonly [number, number, number, number]; // x, y, right, bottom
  readonly boxes: ReadonlyArray<PptBoxInput>;
  // Simple FOPT properties of the group's own shape, as [id, value].
  readonly props?: ReadonlyArray<readonly [number, number]>;
  /** What a click on the group does, in the client data of its own shape. */
  readonly clicks?: PptBoxInput['clicks'];
  // A group INSIDE this one. It carries a ChildAnchor in this group's space
  // rather than a client anchor of its own, which is how PowerPoint nests them.
  readonly nested?: PptNestedGroupInput;
}

export interface PptNestedGroupInput {
  readonly clicks?: PptBoxInput['clicks'];
  readonly childAnchor: readonly [number, number, number, number];
  readonly box: readonly [number, number, number, number];
  readonly boxes: ReadonlyArray<PptBoxInput>;
}

// A freeform shape's geometry: the bounds extent (left/top are 0) plus the raw
// pVertices (i16 POINT pairs) and pSegmentInfo (u16 opcodes) arrays (PPT-7).
export interface PptFreeformInput {
  readonly geoRight: number;
  readonly geoBottom: number;
  readonly vertices: ReadonlyArray<readonly [number, number]>;
  readonly segments: ReadonlyArray<number>;
  // State each array's length without its 6-byte header, as some producers do.
  readonly arrayLenExcludesHeader?: boolean;
}

export interface BuildPptOptions {
  readonly encrypted?: boolean;
  readonly slideSizeInches?: { readonly w: number; readonly h: number };
  // §2.9.30 — the deck's typefaces, indexed by a run's `fontRef` (PPT-19).
  readonly fonts?: ReadonlyArray<string>;
  // A TextSpecialInfoDefaultAtom in the document's text info: the deck's
  // language and alternate language, by LCID, for text that states none.
  readonly languages?: { readonly lang?: number; readonly altLang?: number };
  // Drop the Current User stream, to exercise the document-scan fallback.
  readonly omitCurrentUser?: boolean;
  // Deck images, stored in the Pictures stream and referenced by slide imageRef.
  readonly images?: ReadonlyArray<Uint8Array>;
  /** Its ExObjListContainer: each link's number, its name, target and the place in the target. */
  readonly hyperlinks?: ReadonlyArray<{
    readonly id: number;
    readonly name?: string;
    readonly target?: string;
    readonly location?: string;
  }>;
  /** The pictures of its bullets, in its BlipCollection9Container. */
  readonly bulletPictures?: ReadonlyArray<Uint8Array>;
  /** §2.4.2 firstSlideNumber (1) and fOmitTitlePlace. */
  readonly firstSlideNumber?: number;
  readonly omitOnTitleSlide?: boolean;
  // §2.4.15.1 — the deck-wide HeadersFootersContainer for slides (recInstance 3):
  // which parts are shown, plus the date and footer strings.
  readonly headersFooters?: {
    readonly mask: number;
    readonly dateFormat?: number;
    readonly userDate?: string;
    readonly footer?: string;
  };
  // §2.9.3 — the DECK's own text styles, in the document's text info. This is
  // where the style for `Tx_TYPE_OTHER` lives: what a text box drawn on a slide
  // takes, which no master states.
  readonly deckTextStyles?: PptDeckStyles;
  // Slide masters, each persisted as a MainMasterContainer with its own colour
  // scheme — referenced by a slide's followMasterScheme + masterIndex (PPT-6).
  readonly masters?: ReadonlyArray<{
    readonly colorScheme: ReadonlyArray<string>;
    /** Its TextMasterStyle9Atoms: per text type, what each level states. */
    readonly textStyles9?: Readonly<Record<number, ReadonlyArray<PptProps9>>>;
    // Decoration the master draws on every slide that follows it (PPT-14).
    readonly boxes?: ReadonlyArray<PptBoxInput>;
    // TextMasterStyleAtoms: per text type, the font size of each indent level.
    readonly textStyles?: ReadonlyArray<{
      readonly textType: number;
      readonly sizesPt: ReadonlyArray<number>;
      // The font-collection index every level of this style names (PPT-19),
      // or one per level, a level without one naming none.
      readonly fontRef?: number | ReadonlyArray<number | undefined>;
      // A bullet CHARACTER per level, with no fHasBullet flag beside it — which
      // is how a master states its outline bullets (PPT-18).
      readonly bulletChars?: ReadonlyArray<number>;
      /** A §2.9.20 textDirection per level (0 left to right, 1 right to left). */
      readonly textDirections?: ReadonlyArray<number>;
      /** A §2.9.16 CFStyle per level: the bits it states, and those that are on. */
      readonly styleBits?: PptStyleBits;
      /** What each level's TextPFException states besides. */
      readonly paragraphs?: ReadonlyArray<PptParaProps | undefined>;
      /** The colour of each level's text: 6-hex RGB or a scheme slot. */
      readonly colors?: ReadonlyArray<string | number | undefined>;
    }>;
  }>;
}

/** Per level, the CFStyle bits stated and those on: 1 bold, 2 italic, 4 underline. */
type PptStyleBits = ReadonlyArray<{ readonly mask: number; readonly on: number } | undefined>;

/** TextMasterStyleAtoms: per text type, the font size of each indent level. */
type PptDeckStyles = ReadonlyArray<{
  readonly textType: number;
  readonly sizesPt: ReadonlyArray<number>;
  /**
   * The font-collection index every level of this style names (PPT-19), or
   * one per level, a level without one naming none.
   */
  readonly fontRef?: number | ReadonlyArray<number | undefined>;
  /** A bullet CHARACTER per level, with no fHasBullet flag beside it (PPT-18). */
  readonly bulletChars?: ReadonlyArray<number>;
  /** A §2.9.20 textDirection per level (0 left to right, 1 right to left). */
  readonly textDirections?: ReadonlyArray<number>;
  /** A §2.9.16 CFStyle per level: the bits it states, and those that are on. */
  readonly styleBits?: PptStyleBits;
  /** What each level's TextPFException states besides. */
  readonly paragraphs?: ReadonlyArray<PptParaProps | undefined>;
  /** The colour of each level's text: 6-hex RGB or a scheme slot. */
  readonly colors?: ReadonlyArray<string | number | undefined>;
}>;

// Build an 8-byte record header + data. A container uses recVer 0xF (low nibble);
// atoms use recVer 0. recInstance occupies the high 12 bits of the first u16.
function rec(type: number, instance: number, isContainer: boolean, data: Uint8Array): Uint8Array {
  const out = new Uint8Array(8 + data.length);
  const dv = new DataView(out.buffer);
  dv.setUint16(0, ((instance & 0xfff) << 4) | (isContainer ? 0x0f : 0x00), true);
  dv.setUint16(2, type, true);
  dv.setUint32(4, data.length, true);
  out.set(data, 8);
  return out;
}

function concat(parts: ReadonlyArray<Uint8Array>): Uint8Array {
  const total = parts.reduce((n, p) => n + p.length, 0);
  const out = new Uint8Array(total);
  let off = 0;
  for (const p of parts) {
    out.set(p, off);
    off += p.length;
  }
  return out;
}

// A slide's inline text record (TextChars/TextBytes) followed by its optional
// StyleTextPropAtom, or undefined when the slide carries no inline text.
/** The records under the name `___PPT9` in the tags of the document, a master or a shape. */
function pp9Tags(records: ReadonlyArray<Uint8Array>): Uint8Array {
  if (records.length === 0) return new Uint8Array(0);
  const tag = concat([
    rec(RT_CSTRING, 0, false, encodeUtf16('___PPT9')),
    rec(RT_BINARY_TAG_DATA_BLOB, 0, false, concat(records)),
  ]);
  return rec(RT_PROG_TAGS, 0, true, rec(RT_PROG_BINARY_TAG, 0, true, tag));
}

/** TextPFException9, and a TextCFException9 that states nothing. */
function props9(p: PptProps9): Uint8Array {
  const { blipRef, numbered } = p;
  // arabicPeriod from one, where a line is numbered and says no more.
  const scheme = p.scheme ?? (numbered === undefined ? false : [3, 1]);
  const out = new Uint8Array(
    8 + (blipRef === undefined ? 0 : 2) + (numbered === undefined ? 0 : 2) + (scheme ? 4 : 0),
  );
  const dv = new DataView(out.buffer);
  dv.setUint32(
    0,
    (blipRef === undefined ? 0 : 0x00800000) |
      (numbered === undefined ? 0 : 0x02000000) |
      (scheme ? 0x01000000 : 0),
    true,
  );
  let off = 4;
  if (blipRef !== undefined) {
    dv.setUint16(off, blipRef, true);
    off += 2;
  }
  if (numbered !== undefined) {
    dv.setUint16(off, numbered ? 1 : 0, true);
    off += 2;
  }
  if (scheme) {
    dv.setUint16(off, scheme[0], true);
    dv.setUint16(off + 2, scheme[1], true);
  }
  return out;
}

/** A StyleTextProp9Atom, whose entries end in a TextSIException that states nothing. */
const styleTextProp9 = (entries: ReadonlyArray<PptProps9>): Uint8Array =>
  rec(
    RT_STYLE_TEXT_PROP9_ATOM,
    0,
    false,
    concat(entries.flatMap((p) => [props9(p), new Uint8Array(4)])),
  );

function slideTextBlock(slide: PptSlideInput): Uint8Array | undefined {
  let textRec: Uint8Array;
  let textLen: number;
  if (slide.textBytes !== undefined) {
    textRec = rec(RT_TEXT_BYTES_ATOM, 0, false, encodeCp1252(slide.textBytes));
    textLen = slide.textBytes.length;
  } else if (slide.text !== undefined) {
    textRec = rec(RT_TEXT_CHARS_ATOM, 0, false, encodeUtf16(slide.text));
    textLen = slide.text.length;
  } else {
    return undefined;
  }
  if (slide.textType !== undefined) {
    const header = new Uint8Array(4);
    new DataView(header.buffer).setUint32(0, slide.textType, true);
    textRec = concat([rec(RT_TEXT_HEADER_ATOM, 0, false, header), textRec]);
  }
  const special = slide.langRuns
    ? [rec(RT_TEXT_SPECIAL_INFO_ATOM, 0, false, buildSpecialInfo(slide.langRuns))]
    : [];
  if (!slide.charRuns && !slide.paraRuns) return concat([textRec, ...special]);
  const style = rec(
    RT_STYLE_TEXT_PROP_ATOM,
    0,
    false,
    buildStyleTextProp(
      slide.charRuns ?? [{ length: textLen }],
      slide.paraRuns ?? [{ length: textLen }],
    ),
  );
  return concat([textRec, style, ...special]);
}

// A TextSpecialInfoAtom body: per run its character count, then a
// TextSIException stating the spelling flag, lang and altLang it holds (mask
// fSpell 1, fLang 2, fAltLang 4), as LibreOffice writes them. The last run gets
// +1 for the phantom terminator.
function buildSpecialInfo(
  runs: ReadonlyArray<{
    readonly length: number;
    readonly lang?: number;
    readonly altLang?: number;
  }>,
): Uint8Array {
  const out: Array<number> = [];
  const u16 = (v: number): void => void out.push(v & 0xff, (v >> 8) & 0xff);
  const u32 = (v: number): void =>
    void out.push(v & 0xff, (v >> 8) & 0xff, (v >> 16) & 0xff, (v >> 24) & 0xff);
  runs.forEach((run, i) => {
    u32(run.length + (i === runs.length - 1 ? 1 : 0));
    const mask = 1 | (run.lang !== undefined ? 2 : 0) | (run.altLang !== undefined ? 4 : 0);
    u32(mask);
    u16(1);
    if (run.lang !== undefined) u16(run.lang);
    if (run.altLang !== undefined) u16(run.altLang);
  });
  return Uint8Array.from(out);
}

// §2.12.2 ColorIndexStruct: red, green, blue and 0xFE, or a slot of the scheme.
function colorIndex(color: string | number): Array<number> {
  if (typeof color === 'number') return [0, 0, 0, color];
  return [...[0, 2, 4].map((i) => Number.parseInt(color.slice(i, i + 2), 16)), 0xfe];
}

// A TextPFException (§2.9.20): the mask, then its fields in the SPEC's byte
// order, not bit order.
function textPfException(r: PptParaProps): Array<number> {
  const out: Array<number> = [];
  const u16 = (v: number): void => void out.push(v & 0xff, (v >> 8) & 0xff);
  const hasColor = r.bulletHasColor ?? (r.bulletColor !== undefined ? true : undefined);
  const mask =
    (r.align !== undefined ? 0x00000800 : 0) | // textAlignment bit
    (r.hasBullet !== undefined ? 0x00000001 : 0) | // bulletFlags
    (r.bulletFontRef !== undefined ? 0x00000012 : 0) | // bulletFlags.fBulletHasFont, bulletFontRef
    (hasColor !== undefined ? 0x00000004 : 0) | // bulletFlags.fBulletHasColor
    (r.bulletColor !== undefined ? 0x00000020 : 0) | // bulletColor
    (r.bulletChar !== undefined ? 0x00000080 : 0) | // bulletChar
    (r.bulletSize !== undefined ? 0x00000040 : 0) | // bulletSize
    (r.leftMargin !== undefined ? 0x00000100 : 0) |
    (r.indent !== undefined ? 0x00000400 : 0) |
    (r.lineSpacing !== undefined ? 0x00001000 : 0) |
    (r.spaceBefore !== undefined ? 0x00002000 : 0) |
    (r.spaceAfter !== undefined ? 0x00004000 : 0) |
    (r.defaultTabSize !== undefined ? 0x00008000 : 0) |
    (r.tabStops !== undefined ? 0x00100000 : 0) |
    (r.textDirection !== undefined ? 0x00200000 : 0);
  u16(mask & 0xffff);
  u16(mask >>> 16);
  if ((mask & 0x7) !== 0) {
    u16(
      (r.hasBullet === true ? 0x0001 : 0) |
        (r.bulletFontRef !== undefined ? 0x0002 : 0) |
        (hasColor === true ? 0x0004 : 0),
    );
  }
  if (r.bulletChar !== undefined) u16(r.bulletChar);
  if (r.bulletFontRef !== undefined) u16(r.bulletFontRef);
  if (r.bulletSize !== undefined) u16(r.bulletSize);
  if (r.bulletColor !== undefined) out.push(...colorIndex(r.bulletColor));
  if (r.align !== undefined) u16(r.align);
  if (r.lineSpacing !== undefined) u16(r.lineSpacing);
  if (r.spaceBefore !== undefined) u16(r.spaceBefore);
  if (r.spaceAfter !== undefined) u16(r.spaceAfter);
  if (r.leftMargin !== undefined) u16(r.leftMargin);
  if (r.indent !== undefined) u16(r.indent);
  if (r.defaultTabSize !== undefined) u16(r.defaultTabSize);
  if (r.tabStops !== undefined) [r.tabStops.length, ...r.tabStops.flat()].forEach(u16);
  if (r.textDirection !== undefined) u16(r.textDirection);
  return out;
}

// A StyleTextPropAtom body: the paragraph-run section then the character-run
// section, in the on-disk field order ppt-text.ts reads back. The last run of each
// section gets +1 for the phantom paragraph terminator (matching PowerPoint).
function buildStyleTextProp(
  charRuns: ReadonlyArray<PptStyleRun>,
  paraRuns: ReadonlyArray<PptParaStyleRun>,
): Uint8Array {
  const out: Array<number> = [];
  const u16 = (v: number): void => void out.push(v & 0xff, (v >> 8) & 0xff);
  const u32 = (v: number): void =>
    void out.push(v & 0xff, (v >> 8) & 0xff, (v >> 16) & 0xff, (v >> 24) & 0xff);

  paraRuns.forEach((r, i) => {
    u32(r.length + (i === paraRuns.length - 1 ? 1 : 0)); // count (+ phantom terminator)
    u16(r.level ?? 0); // indentLevel
    out.push(...textPfException(r));
  });

  charRuns.forEach((r, i) => {
    u32(r.length + (i === charRuns.length - 1 ? 1 : 0)); // count (+ phantom terminator)
    let mask = 0;
    let style = 0;
    if (r.bold !== undefined) {
      mask |= 0x1;
      if (r.bold) style |= 0x1;
    }
    if (r.italic !== undefined) {
      mask |= 0x2;
      if (r.italic) style |= 0x2;
    }
    if (r.underline !== undefined) {
      mask |= 0x4;
      if (r.underline) style |= 0x4;
    }
    if (r.shadow !== undefined) {
      mask |= 0x10;
      if (r.shadow) style |= 0x10;
    }
    if (r.pp9rt !== undefined) {
      mask |= 0x3c00;
      style |= r.pp9rt << 10;
    }
    const hasStyle = (mask & 0x3eb7) !== 0;
    if (r.sizePt) mask |= 0x00020000; // size bit
    if (r.colorHex || r.colorSchemeIndex !== undefined) mask |= 0x00040000; // color bit
    if (r.fontRef !== undefined) mask |= 0x00010000; // typeface bit
    if (r.eastAsianFontRef !== undefined) mask |= 0x00200000; // oldEATypeface bit
    if (r.symbolFontRef !== undefined) mask |= 0x00800000; // symbolTypeface bit
    if (r.position !== undefined) mask |= 0x00080000; // position bit
    u32(mask);
    if (hasStyle) u16(style); // fontStyle (CFStyle)
    if (r.fontRef !== undefined) u16(r.fontRef); // fontRef, before the size
    if (r.eastAsianFontRef !== undefined) u16(r.eastAsianFontRef); // oldEAFontRef, after it
    if (r.symbolFontRef !== undefined) u16(r.symbolFontRef);
    if (r.sizePt) u16(r.sizePt); // fontSize (points)
    if (r.colorHex) {
      const hex = r.colorHex;
      const rr = parseInt(hex.slice(0, 2), 16);
      const gg = parseInt(hex.slice(2, 4), 16);
      const bb = parseInt(hex.slice(4, 6), 16);
      out.push(rr, gg, bb, 0xfe); // ColorIndexStruct: red, green, blue, index 0xFE = explicit
    } else if (r.colorSchemeIndex !== undefined) {
      out.push(0, 0, 0, r.colorSchemeIndex); // index 0–7 = a scheme slot
    }
    if (r.position !== undefined) u16(r.position & 0xffff); // last of the fields
  });

  return Uint8Array.from(out);
}

export function buildPpt(
  slides: ReadonlyArray<PptSlideInput>,
  opts: BuildPptOptions = {},
): Uint8Array {
  // --- DocumentAtom: slideSize (x, y) in master units, then zero padding -----
  const docAtomData = new Uint8Array(40);
  const dav = new DataView(docAtomData.buffer);
  const inches = opts.slideSizeInches ?? { w: 10, h: 7.5 };
  dav.setInt32(0, Math.round(inches.w * MASTER_UNITS_PER_INCH), true);
  dav.setInt32(4, Math.round(inches.h * MASTER_UNITS_PER_INCH), true);
  dav.setUint16(32, opts.firstSlideNumber ?? 1, true);
  docAtomData[37] = opts.omitOnTitleSlide ? 1 : 0; // fOmitTitlePlace
  const docAtom = rec(RT_DOCUMENT_ATOM, 0, false, docAtomData);

  // --- SlideListWithText (instance 0): per slide, a SlidePersistAtom (its
  //     persist id) followed by the slide's outline text atom (if any) ---------
  const docPersistId = 1;
  const slidePersistIds = slides.map((_, i) => 2 + i);
  const masters = opts.masters ?? [];
  const masterPersistIds = masters.map((_, i) => 2 + slides.length + i);
  const slwtParts: Array<Uint8Array> = [];
  slides.forEach((slide, i) => {
    const spa = new Uint8Array(20);
    const sv = new DataView(spa.buffer);
    sv.setUint32(0, slidePersistIds[i]!, true); // persistIdRef
    sv.setUint32(12, FIRST_SLIDE_ID + i, true); // slideId
    slwtParts.push(rec(RT_SLIDE_PERSIST_ATOM, 0, false, spa));
    if (slide.outline !== undefined) {
      slwtParts.push(rec(RT_TEXT_CHARS_ATOM, 0, false, encodeUtf16(slide.outline)));
    }
    for (const entry of slide.outlineTexts ?? []) {
      const header = new Uint8Array(4);
      new DataView(header.buffer).setUint32(0, entry.textType, true);
      slwtParts.push(rec(RT_TEXT_HEADER_ATOM, 0, false, header));
      if (entry.text !== undefined) {
        slwtParts.push(rec(RT_TEXT_CHARS_ATOM, 0, false, encodeUtf16(entry.text)));
      }
    }
  });
  const slwt = rec(RT_SLIDE_LIST_WITH_TEXT, 0, true, concat(slwtParts));

  // --- Pictures stream + DrawingGroup picture store (PPT-3) -------------------
  const images = opts.images ?? [];
  const blips: Array<Uint8Array> = [];
  const foDelays: Array<number> = [];
  let picOff = 0;
  for (const image of images) {
    foDelays.push(picOff);
    // OfficeArtBlipPNG: 16-byte UID + 1 tag byte, then the raw image bytes.
    const blip = rec(
      FBT_BLIP_PNG,
      0x6e0,
      false,
      concat([new Uint8Array(16), Uint8Array.of(0xff), image]),
    );
    blips.push(blip);
    picOff += blip.length;
  }
  const picturesStream = concat(blips);
  const drawingGroup =
    images.length > 0
      ? rec(RT_DRAWING_GROUP, 0, true, rec(FBT_DGG_CONTAINER, 0, true, buildBStore(foDelays)))
      : new Uint8Array(0);

  const hf = opts.headersFooters;
  const hfRec = hf
    ? rec(
        RT_HEADERS_FOOTERS,
        HF_INSTANCE_SLIDES,
        true,
        concat([
          rec(
            RT_HEADERS_FOOTERS_ATOM,
            0,
            false,
            new Uint8Array([hf.dateFormat ?? 0, 0, hf.mask & 0xff, hf.mask >> 8]),
          ),
          ...(hf.userDate !== undefined
            ? [rec(RT_CSTRING, 0, false, encodeUtf16(hf.userDate))]
            : []),
          ...(hf.footer !== undefined ? [rec(RT_CSTRING, 2, false, encodeUtf16(hf.footer))] : []),
        ]),
      )
    : new Uint8Array(0);
  // BlipEntityAtom: winBlipType (6, a PNG) and a byte unused before the picture's record.
  const bulletBlips = (opts.bulletPictures ?? []).map((png, i) =>
    rec(
      RT_BLIP_ENTITY9_ATOM,
      i,
      false,
      concat([
        Uint8Array.of(6, 0),
        rec(FBT_BLIP_PNG, 0x6e0, false, concat([new Uint8Array(17), png])),
      ]),
    ),
  );
  const outlineProps = slides.flatMap((slide, i) =>
    Object.entries(slide.outlineProps9 ?? {}).flatMap(([at, entries]) => {
      const header = new Uint8Array(8); // slideIdRef, txType
      new DataView(header.buffer).setUint32(0, FIRST_SLIDE_ID + i, true);
      return [
        rec(RT_OUTLINE_TEXT_PROPS_HEADER9_ATOM, Number(at), false, header),
        styleTextProp9(entries),
      ];
    }),
  );
  const documentTags = pp9Tags([
    ...(bulletBlips.length > 0 ? [rec(RT_BLIP_COLLECTION9, 0, true, concat(bulletBlips))] : []),
    ...(outlineProps.length > 0
      ? [rec(RT_OUTLINE_TEXT_PROPS9, 0, true, concat(outlineProps))]
      : []),
  ]);
  const docData = concat([
    docAtom,
    ...(opts.hyperlinks ? [rec(0x0409, 0, true, concat(opts.hyperlinks.map(hyperlink)))] : []),
    environment(opts.fonts ?? [], opts.deckTextStyles ?? [], opts.languages),
    drawingGroup,
    hfRec,
    slwt,
    ...(documentTags.length > 0 ? [rec(RT_DOC_INFO_LIST, 0, true, documentTags)] : []),
  ]);
  const docRec = rec(RT_DOCUMENT, 0, true, docData);

  // --- one SlideContainer per slide, carrying its inline drawing text and any
  //     picture shape (an SpContainer with the pib blip reference) -------------
  const slideRecs = slides.map((slide) => {
    const parts: Array<Uint8Array> = [];
    if (
      slide.followMasterScheme ||
      slide.followMasterObjects ||
      slide.followMasterBackground ||
      slide.masterIndex !== undefined
    ) {
      const flags =
        (slide.followMasterScheme ? SLIDE_FLAG_MASTER_SCHEME : 0) |
        (slide.followMasterObjects ? SLIDE_FLAG_MASTER_OBJECTS : 0) |
        (slide.followMasterBackground ? SLIDE_FLAG_MASTER_BACKGROUND : 0);
      parts.push(slideAtom(masterPersistIds[slide.masterIndex ?? 0] ?? 0, flags, slide.layout));
    }
    if (slide.showFlags !== undefined) {
      const info = new Uint8Array(16);
      info[10] = slide.showFlags;
      parts.push(rec(RT_SLIDE_SHOW_INFO_ATOM, 0, false, info));
    }
    const block = slideTextBlock(slide);
    if (block) parts.push(slide.nested ? rec(RT_PP_DRAWING, 0, true, block) : block);
    if (slide.imageRef !== undefined) parts.push(imageShapeContainer(slide.imageRef));
    for (const box of slide.boxes ?? []) parts.push(buildShapeContainer(box));
    for (const group of slide.groups ?? []) parts.push(buildGroupContainer(group));
    if (slide.colorScheme) parts.push(colorSchemeAtom(slide.colorScheme));
    return rec(RT_SLIDE, 0, true, concat(parts));
  });

  // One MainMasterContainer per master, carrying just its colour scheme (the
  // SlideSchemeColorSchemeAtom) — enough for a slide that follows the master.
  const masterRecs = masters.map((m) =>
    rec(
      RT_MAIN_MASTER,
      0,
      true,
      concat([
        colorSchemeAtom(m.colorScheme),
        ...(m.textStyles ?? []).map((st) =>
          textMasterStyleAtom(
            st.textType,
            st.sizesPt,
            st.fontRef,
            st.bulletChars,
            st.textDirections,
            st.styleBits,
            st.paragraphs,
            st.colors,
          ),
        ),
        ...(m.boxes ?? []).map(buildShapeContainer),
        pp9Tags(
          Object.entries(m.textStyles9 ?? {}).map(([textType, levels]) =>
            rec(
              RT_TEXT_MASTER_STYLE9_ATOM,
              Number(textType),
              false,
              concat([Uint8Array.of(levels.length, 0), ...levels.map(props9)]),
            ),
          ),
        ),
      ]),
    ),
  );

  // --- assign absolute offsets: [doc][slides...][masters...][persistDir][userEdit]
  let cursor = 0;
  const docOffset = cursor;
  cursor += docRec.length;
  const slideOffsets = slideRecs.map((r) => {
    const off = cursor;
    cursor += r.length;
    return off;
  });
  const masterOffsets = masterRecs.map((r) => {
    const off = cursor;
    cursor += r.length;
    return off;
  });

  // PersistDirectoryAtom: one entry (count 1) per persist id → its offset.
  const dirEntries: Array<Uint8Array> = [];
  const addEntry = (persistId: number, offset: number): void => {
    const e = new Uint8Array(8);
    const ev = new DataView(e.buffer);
    ev.setUint32(0, (persistId & 0xfffff) | (1 << 20), true); // persistId + count 1
    ev.setUint32(4, offset, true);
    dirEntries.push(e);
  };
  addEntry(docPersistId, docOffset);
  slidePersistIds.forEach((id, i) => addEntry(id, slideOffsets[i]!));
  masterPersistIds.forEach((id, i) => addEntry(id, masterOffsets[i]!));
  const persistRec = rec(RT_PERSIST_DIRECTORY_ATOM, 0, false, concat(dirEntries));
  const persistOffset = cursor;
  cursor += persistRec.length;

  // UserEditAtom (28-byte data): offsetLastEdit @8, offsetPersistDirectory @12,
  // docPersistIdRef @16, then persistIdSeed / lastView / unused.
  const editData = new Uint8Array(28);
  const ev = new DataView(editData.buffer);
  ev.setUint8(15, 0x03); // majorVersion
  ev.setUint32(8, 0, true); // offsetLastEdit (no prior edit)
  ev.setUint32(12, persistOffset, true); // offsetPersistDirectory
  ev.setUint32(16, docPersistId, true); // docPersistIdRef
  ev.setUint32(20, 2 + slides.length + masters.length, true); // persistIdSeed (> all ids)
  const editRec = rec(RT_USER_EDIT_ATOM, 0, false, editData);
  const editOffset = cursor;
  cursor += editRec.length;

  const powerpointDocument = concat([docRec, ...slideRecs, ...masterRecs, persistRec, editRec]);

  // --- Current User stream: CurrentUserAtom → offsetToCurrentEdit ------------
  const cuData = new Uint8Array(20);
  const cv = new DataView(cuData.buffer);
  cv.setUint32(0, 0x14, true); // size
  cv.setUint32(4, opts.encrypted ? TOKEN_ENCRYPTED : TOKEN_UNENCRYPTED, true); // headerToken
  cv.setUint32(8, editOffset, true); // offsetToCurrentEdit
  cv.setUint16(16, 0x03, true); // docFileVersion fields / major
  const currentUser = rec(RT_CURRENT_USER_ATOM, 0, false, cuData);

  const streams = [{ name: 'PowerPoint Document', data: powerpointDocument }];
  if (!opts.omitCurrentUser) streams.push({ name: 'Current User', data: currentUser });
  if (picturesStream.length > 0) streams.push({ name: 'Pictures', data: picturesStream });
  return buildCfb(streams);
}

// The OfficeArtBStoreContainer: one OfficeArtFBSE per stored image, each carrying
// its foDelay (the blip's byte offset in the Pictures stream) at data offset 28.
function buildBStore(foDelays: ReadonlyArray<number>): Uint8Array {
  const fbses = foDelays.map((foDelay) => {
    const d = new Uint8Array(36);
    new DataView(d.buffer).setUint32(28, foDelay, true); // foDelay
    return rec(FBT_BSE, 2, false, d);
  });
  return rec(FBT_BSTORE_CONTAINER, foDelays.length, true, concat(fbses));
}

// A picture shape: an SpContainer whose OPT table carries the pib blip index.
function imageShapeContainer(pib: number): Uint8Array {
  const opt = new Uint8Array(6);
  const ov = new DataView(opt.buffer);
  ov.setUint16(0, PROP_PIB_ID, true); // property id (pib | fBid)
  ov.setUint32(2, pib, true); // 1-based index into the FBSE store
  return rec(FBT_SP_CONTAINER, 0, true, rec(FBT_OPT, 1, false, opt));
}

// A positioned shape: an SpContainer carrying (in order) an FSP (shape type, for
// an autoshape), an FOPT (pib / fill / line properties), an OfficeArtClientAnchor
// (the rectangle, point coords → master units) and a client text box (PPT-4..5).
const groupClicks = ({ clicks }: Pick<PptGroupInput, 'clicks'>): Array<Uint8Array> =>
  clicks ? [rec(FBT_CLIENT_DATA, 0, true, concat(clicks.map(interactiveInfo)))] : [];

// An SpgrContainer: the group's own SpContainer (FSPGR + client anchor) then its
// children, each carrying a ChildAnchor instead of a client anchor (PPT-15).
function buildGroupContainer(group: PptGroupInput): Uint8Array {
  const box = new Uint8Array(16);
  const bv = new DataView(box.buffer);
  group.box.forEach((v, i) => bv.setInt32(i * 4, v, true));
  const head = rec(
    FBT_SP_CONTAINER,
    0,
    true,
    concat([
      rec(FBT_SPGR, 1, false, box),
      rec(FBT_FSP, 0, false, new Uint8Array(8)),
      ...(group.props ? [simpleOptRec(group.props)] : []),
      clientAnchorRec(group.anchor),
      ...groupClicks(group),
    ]),
  );
  const nested = group.nested ? [buildNestedGroupContainer(group.nested)] : [];
  return rec(
    FBT_SPGR_CONTAINER,
    0,
    true,
    concat([head, ...group.boxes.map(buildShapeContainer), ...nested]),
  );
}

// A group inside a group: its own SpContainer states its coordinate space and a
// ChildAnchor in the ENCLOSING group's space, which is what a client anchor
// would be at the top level.
function buildNestedGroupContainer(group: PptNestedGroupInput): Uint8Array {
  const box = new Uint8Array(16);
  const bv = new DataView(box.buffer);
  group.box.forEach((v, i) => bv.setInt32(i * 4, v, true));
  const anchor = new Uint8Array(16);
  const av = new DataView(anchor.buffer);
  group.childAnchor.forEach((v, i) => av.setInt32(i * 4, v, true));
  const head = rec(
    FBT_SP_CONTAINER,
    0,
    true,
    concat([
      rec(FBT_SPGR, 1, false, box),
      rec(FBT_FSP, 0, false, new Uint8Array(8)),
      rec(FBT_CHILD_ANCHOR, 0, false, anchor),
      ...groupClicks(group),
    ]),
  );
  return rec(FBT_SPGR_CONTAINER, 0, true, concat([head, ...group.boxes.map(buildShapeContainer)]));
}

// An OfficeArtFOPT of simple properties alone.
function simpleOptRec(props: ReadonlyArray<readonly [number, number]>): Uint8Array {
  const opt = new Uint8Array(props.length * 6);
  const v = new DataView(opt.buffer);
  props.forEach(([id, value], i) => {
    v.setUint16(i * 6, id, true);
    v.setUint32(i * 6 + 2, value >>> 0, true);
  });
  return rec(FBT_OPT, props.length, false, opt);
}

// An OfficeArtClientAnchor for a rectangle given in points.
function clientAnchorRec(a: {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}): Uint8Array {
  const d = new Uint8Array(8);
  const v = new DataView(d.buffer);
  v.setInt16(0, Math.round(a.y * MASTER_PER_POINT), true); // top
  v.setInt16(2, Math.round(a.x * MASTER_PER_POINT), true); // left
  v.setInt16(4, Math.round((a.x + a.w) * MASTER_PER_POINT), true); // right
  v.setInt16(6, Math.round((a.y + a.h) * MASTER_PER_POINT), true); // bottom
  return rec(FBT_CLIENT_ANCHOR, 0, false, d);
}

function buildShapeContainer(box: PptBoxInput): Uint8Array {
  const parts: Array<Uint8Array> = [];
  if (box.shapeType !== undefined) {
    const fsp = new Uint8Array(8); // spid + flags
    const flags = (box.background ? FSP_FLAG_BACKGROUND : 0) | (box.fspFlags ?? 0);
    if (flags !== 0) new DataView(fsp.buffer).setUint32(4, flags, true);
    parts.push(rec(FBT_FSP, box.shapeType, false, fsp));
  }
  const props: Array<{ id: number; value: number; blob?: Uint8Array }> = [];
  if (box.imageRef !== undefined) props.push({ id: PROP_PIB_ID, value: box.imageRef });
  for (const [id, value] of box.props ?? []) props.push({ id, value: value >>> 0 });
  if (box.crop) {
    const fixed = (v: number): number => (Math.round(v * 65536) | 0) >>> 0;
    if (box.crop.top !== undefined) props.push({ id: 0x0100, value: fixed(box.crop.top) });
    if (box.crop.bottom !== undefined) props.push({ id: 0x0101, value: fixed(box.crop.bottom) });
    if (box.crop.left !== undefined) props.push({ id: 0x0102, value: fixed(box.crop.left) });
    if (box.crop.right !== undefined) props.push({ id: 0x0103, value: fixed(box.crop.right) });
  }
  if (box.transparentHex !== undefined)
    props.push({ id: 0x0107, value: rgbColorRef(box.transparentHex) });
  if (box.fillColorHex) props.push({ id: PROP_FILL_COLOR, value: rgbColorRef(box.fillColorHex) });
  else if (box.fillSchemeIndex !== undefined)
    props.push({ id: PROP_FILL_COLOR, value: schemeColorRef(box.fillSchemeIndex) });
  else if (box.fillSysColor !== undefined)
    props.push({ id: PROP_FILL_COLOR, value: ((box.fillSysColor & 0xffff) | (0x10 << 24)) >>> 0 });
  if (box.lineColorHex) props.push({ id: PROP_LINE_COLOR, value: rgbColorRef(box.lineColorHex) });
  // The value bit clear, its usage bit set: "this shape states it is not filled".
  if (box.backColorHex) {
    props.push({ id: PROP_FILL_BACK_COLOR, value: rgbColorRef(box.backColorHex) });
  }
  if (box.noFill) props.push({ id: PROP_FILL_BOOLS, value: 0x0010 << 16 });
  if (box.noLine) props.push({ id: PROP_LINE_BOOLS, value: 0x0008 << 16 });
  else if (box.lineSchemeIndex !== undefined)
    props.push({ id: PROP_LINE_COLOR, value: schemeColorRef(box.lineSchemeIndex) });
  if (box.wordArt) {
    const str = (t: string): Uint8Array => {
      const d = new Uint8Array((t.length + 1) * 2);
      const v = new DataView(d.buffer);
      for (let i = 0; i < t.length; i++) v.setUint16(i * 2, t.charCodeAt(i), true);
      return d;
    };
    const textBlob = str(box.wordArt.text);
    props.push({ id: PROP_GTEXT_UNICODE_COMPLEX, value: textBlob.length, blob: textBlob });
    if (box.wordArt.sizePt !== undefined) {
      props.push({ id: PROP_GTEXT_SIZE, value: Math.round(box.wordArt.sizePt * 65536) });
    }
    if (box.wordArt.font !== undefined) {
      const fontBlob = str(box.wordArt.font);
      props.push({ id: PROP_GTEXT_FONT_COMPLEX, value: fontBlob.length, blob: fontBlob });
    }
  }
  if (box.gradientFill) {
    props.push({ id: PROP_FILL_TYPE, value: box.gradientFill.fillType });
    props.push({ id: PROP_FILL_BACK_COLOR, value: rgbColorRef(box.gradientFill.backColorHex) });
    if (box.gradientFill.angleDeg !== undefined) {
      const raw = Math.round(box.gradientFill.angleDeg * 65536);
      props.push({ id: PROP_FILL_ANGLE, value: raw >>> 0 });
    }
    if (box.gradientFill.focusPct !== undefined) {
      props.push({ id: PROP_FILL_FOCUS, value: box.gradientFill.focusPct & 0xffff });
    }
    if (box.gradientFill.centre) {
      const { x, y } = box.gradientFill.centre;
      // fillToLeft, fillToTop, fillToRight, fillToBottom.
      for (const [i, v] of [x, y, x, y].entries()) {
        props.push({ id: 0x018d + i, value: Math.round(v * 65536) });
      }
    }
    if (box.gradientFill.turnsWithShape === true) {
      // fUsefUseShapeAnchor and fUseShapeAnchor, beside a fill that is on.
      props.push({ id: 0x01bf, value: 0x00300030 });
    }
  }
  if (box.pictureFill) {
    props.push({ id: PROP_FILL_TYPE, value: box.pictureFill.fillType });
    if (box.pictureFill.tileEmu) {
      props.push({ id: PROP_FILL_WIDTH, value: box.pictureFill.tileEmu[0] });
      props.push({ id: PROP_FILL_HEIGHT, value: box.pictureFill.tileEmu[1] });
    }
    // The complex data is the OfficeArtBlip record itself: header, UID, tag, PNG.
    const blob = rec(
      FBT_BLIP_PNG_INLINE,
      0x6e0,
      false,
      concat([new Uint8Array(16), Uint8Array.of(0xff), box.pictureFill.png]),
    );
    props.push({ id: PROP_FILL_BLIP_COMPLEX, value: blob.length, blob });
  }
  if (box.freeform) {
    const f = box.freeform;
    // The geometry bounds (simple LONGs; left/top default to 0) then the two
    // complex array properties — their 4-byte value is the trailing blob length.
    props.push({ id: PROP_GEO_LEFT, value: 0 });
    props.push({ id: PROP_GEO_TOP, value: 0 });
    props.push({ id: PROP_GEO_RIGHT, value: f.geoRight });
    props.push({ id: PROP_GEO_BOTTOM, value: f.geoBottom });
    const vBlob = buildVerticesBlob(f.vertices);
    const sBlob = buildSegmentsBlob(f.segments);
    // Some producers state an array property's length WITHOUT its 6-byte header,
    // which shifts every complex blob after it (Apache POI meets the same files).
    const short = f.arrayLenExcludesHeader === true ? ARRAY_HEADER_BYTES : 0;
    props.push({ id: PROP_VERTICES_COMPLEX, value: vBlob.length - short, blob: vBlob });
    props.push({ id: PROP_SEGMENT_INFO_COMPLEX, value: sBlob.length - short, blob: sBlob });
  }
  if (props.length > 0) {
    // The fixed 6-byte entries first, then any complex blobs in entry order.
    const fixed = new Uint8Array(props.length * 6);
    const ov = new DataView(fixed.buffer);
    props.forEach((p, i) => {
      ov.setUint16(i * 6, p.id, true);
      ov.setUint32(i * 6 + 2, p.value, true);
    });
    const blobs = props.filter((p) => p.blob).map((p) => p.blob as Uint8Array);
    parts.push(rec(FBT_OPT, props.length, false, concat([fixed, ...blobs])));
  }
  if (box.childAnchor) {
    const ca = new Uint8Array(16);
    const cv = new DataView(ca.buffer);
    box.childAnchor.forEach((v, i) => cv.setInt32(i * 4, v, true));
    parts.push(rec(FBT_CHILD_ANCHOR, 0, false, ca));
  } else if (box.anchor) {
    parts.push(clientAnchorRec(box.anchor));
  }
  if (box.text !== undefined) {
    const chars = rec(RT_TEXT_CHARS_ATOM, 0, false, encodeUtf16(box.text));
    const style =
      box.charRuns || box.paraRuns
        ? rec(
            RT_STYLE_TEXT_PROP_ATOM,
            0,
            false,
            buildStyleTextProp(
              box.charRuns ?? [{ length: box.text.length }],
              box.paraRuns ?? [{ length: box.text.length }],
            ),
          )
        : undefined;
    const ruler =
      box.ruler || box.rulerTabs ? textRulerAtom(box.ruler ?? [], box.rulerTabs) : undefined;
    parts.push(
      rec(
        FBT_CLIENT_TEXTBOX,
        0,
        true,
        concat([
          chars,
          ...(style ? [style] : []),
          ...(box.langRuns
            ? [rec(RT_TEXT_SPECIAL_INFO_ATOM, 0, false, buildSpecialInfo(box.langRuns))]
            : []),
          ...(box.fields ?? []).map((f) => fieldAtom(f.type, f.at, f.format)),
          ...(box.links ?? []).map(textLink),
          ...(ruler ? [ruler] : []),
        ]),
      ),
    );
  }
  const clientData: Array<Uint8Array> = [];
  if (box.placeholder || box.placeholderId !== undefined) {
    const ph = new Uint8Array(8); // position (4), placeholderId, size, unused
    ph[4] = box.placeholderId ?? 0;
    clientData.push(rec(RT_PLACEHOLDER_ATOM, 0, false, ph));
  }
  clientData.push(...(box.clicks ?? []).map(interactiveInfo));
  if (box.props9) clientData.push(pp9Tags([styleTextProp9(box.props9)]));
  if (clientData.length > 0) parts.push(rec(FBT_CLIENT_DATA, 0, true, concat(clientData)));
  if (box.text === undefined && box.outlineRef !== undefined) {
    const idx = new Uint8Array(4);
    new DataView(idx.buffer).setUint32(0, box.outlineRef, true);
    parts.push(rec(FBT_CLIENT_TEXTBOX, 0, true, rec(RT_OUTLINE_TEXT_REF_ATOM, 0, false, idx)));
  }
  return rec(FBT_SP_CONTAINER, 0, true, concat(parts));
}

// An IMsoArray complex property: a 6-byte header (nElems, nElemsAlloc, cbElem)
// then the element bytes (PPT-7).
function buildArrayProp(cbElem: number, count: number, body: Uint8Array): Uint8Array {
  const out = new Uint8Array(6 + body.length);
  const dv = new DataView(out.buffer);
  dv.setUint16(0, count, true);
  dv.setUint16(2, count, true); // nElemsAlloc
  dv.setUint16(4, cbElem, true);
  out.set(body, 6);
  return out;
}

// pVertices: each POINT a pair of i16 (a 4-byte element).
export function buildVerticesBlob(verts: ReadonlyArray<readonly [number, number]>): Uint8Array {
  const body = new Uint8Array(verts.length * 4);
  const dv = new DataView(body.buffer);
  verts.forEach(([x, y], i) => {
    dv.setInt16(i * 4, x, true);
    dv.setInt16(i * 4 + 2, y, true);
  });
  return buildArrayProp(4, verts.length, body);
}

// pSegmentInfo: each opcode a u16 (a 2-byte element).
export function buildSegmentsBlob(segs: ReadonlyArray<number>): Uint8Array {
  const body = new Uint8Array(segs.length * 2);
  const dv = new DataView(body.buffer);
  segs.forEach((s, i) => dv.setUint16(i * 2, s, true));
  return buildArrayProp(2, segs.length, body);
}

// A 6-hex RGB → an OfficeArtCOLORREF value (red | green<<8 | blue<<16, flags 0 =
// literal sRGB).
function rgbColorRef(hex: string): number {
  const r = parseInt(hex.slice(0, 2), 16);
  const g = parseInt(hex.slice(2, 4), 16);
  const b = parseInt(hex.slice(4, 6), 16);
  return (r | (g << 8) | (b << 16)) >>> 0;
}

// A scheme-relative OfficeArtCOLORREF: the red byte is the scheme index (0–7); the
// flags byte sets fSchemeIndex; green/blue are 0 (PPT-6).
function schemeColorRef(index: number): number {
  return ((index & 0xff) | (COLORREF_FLAG_SCHEME << 24)) >>> 0;
}

// The DocumentTextInfo (RT_Environment): a FontCollectionContainer — one
// FontEntityAtom per typeface, its lfFaceName 32 UTF-16 units NUL-terminated,
// its recInstance the index a run's `fontRef` names (PPT-19) — and the deck-wide
// TextMasterStyleAtoms, which is where §2.9.3 keeps the style for `Tx_TYPE_OTHER`.
function environment(
  fonts: ReadonlyArray<string>,
  deckTextStyles: PptDeckStyles,
  languages?: { readonly lang?: number; readonly altLang?: number },
): Uint8Array {
  const parts: Array<Uint8Array> = [];
  if (fonts.length > 0) {
    const atoms = fonts.map((name, i) => {
      const d = new Uint8Array(68);
      const v = new DataView(d.buffer);
      for (let c = 0; c < Math.min(name.length, 31); c++)
        v.setUint16(c * 2, name.charCodeAt(c), true);
      return rec(RT_FONT_ENTITY_ATOM, i, false, d);
    });
    parts.push(rec(RT_FONT_COLLECTION, 0, true, concat(atoms)));
  }
  for (const st of deckTextStyles)
    parts.push(
      textMasterStyleAtom(
        st.textType,
        st.sizesPt,
        st.fontRef,
        st.bulletChars,
        st.textDirections,
        st.styleBits,
        st.paragraphs,
        st.colors,
      ),
    );
  if (languages) {
    // A TextSIException alone: the mask, spellInfo, then lang and altLang.
    const si = buildSpecialInfo([{ length: 0, ...languages }]).subarray(4);
    parts.push(rec(RT_TEXT_SPECIAL_INFO_DEFAULT_ATOM, 0, false, si));
  }
  if (parts.length === 0) return new Uint8Array(0);
  return rec(RT_ENVIRONMENT, 0, true, concat(parts));
}

// A SlideAtom (§2.4.24): a 24-byte body with masterIdRef at offset 12 and
// slideFlags (fMasterScheme) at offset 20, so the slide follows its master's scheme.
function textMasterStyleAtom(
  textType: number,
  sizesPt: ReadonlyArray<number>,
  fontRefs?: number | ReadonlyArray<number | undefined>,
  bulletChars?: ReadonlyArray<number>,
  textDirections?: ReadonlyArray<number>,
  styleBits?: PptStyleBits,
  paragraphs?: ReadonlyArray<PptParaProps | undefined>,
  colors?: ReadonlyArray<string | number | undefined>,
): Uint8Array {
  const parts: Array<Uint8Array> = [];
  const head = new Uint8Array(2);
  new DataView(head.buffer).setUint16(0, sizesPt.length, true); // cLevels
  parts.push(head);
  for (const size of sizesPt) {
    // A level: its own index (only on the types past `other`), then a
    // TextPFException and a TextCFException stating the size.
    const level = new Uint8Array(textType >= 4 ? 2 : 0);
    const index = parts.length === 1 ? 0 : (parts.length - 1) / 3;
    const bulletChar = bulletChars?.[index];
    const direction = textDirections?.[index];
    const fontRef = typeof fontRefs === 'number' ? fontRefs : fontRefs?.[index];
    // A TextPFException stating the bullet CHARACTER (mask bit 0x80) and no
    // fHasBullet flag, which is what a real master writes, the level's direction
    // when one is given, and whatever else the test asks for.
    const pf = Uint8Array.from(
      textPfException({
        ...(bulletChar !== undefined ? { bulletChar } : {}),
        ...(direction !== undefined ? { textDirection: direction } : {}),
        ...paragraphs?.[index],
      }),
    );
    const bits = styleBits?.[index];
    // TextCFExceptionMask: size, the typeface when one is named, and the style's
    // own bits. The style comes first, then the typeface, then the size.
    const fields = [...(bits ? [bits.on] : []), ...(fontRef === undefined ? [] : [fontRef]), size];
    const color = colors?.[index];
    const cf = new Uint8Array(4 + 2 * fields.length + (color === undefined ? 0 : 4));
    const cv = new DataView(cf.buffer);
    cv.setUint32(
      0,
      0x00020000 |
        (color === undefined ? 0 : 0x00040000) |
        (fontRef === undefined ? 0 : 0x00010000) |
        (bits?.mask ?? 0),
      true,
    );
    fields.forEach((v, i) => cv.setUint16(4 + 2 * i, v, true));
    if (color !== undefined) cf.set(colorIndex(color), cf.length - 4);
    parts.push(level, pf, cf);
  }
  return rec(RT_TEXT_MASTER_STYLE_ATOM, textType, false, concat(parts));
}

// A TextRulerAtom (§2.9.29/§2.9.30): the mask, then defaultTabSize and the
// TabStops, then leftMargin1, indent1, leftMargin2, indent2… for the levels and
// fields given.
function textRulerAtom(
  levels: ReadonlyArray<{
    readonly level: number;
    readonly left?: number;
    readonly indent?: number;
  }>,
  { defaultTabSize, tabStops }: Pick<PptParaProps, 'defaultTabSize' | 'tabStops'> = {},
): Uint8Array {
  let mask = (defaultTabSize !== undefined ? 0x1 : 0) | (tabStops !== undefined ? 0x4 : 0);
  const values: Array<number> = [
    ...(defaultTabSize !== undefined ? [defaultTabSize] : []),
    ...(tabStops !== undefined ? [tabStops.length, ...tabStops.flat()] : []),
  ];
  for (let level = 0; level < 5; level++) {
    const at = levels.find((l) => l.level === level);
    if (at?.left !== undefined) {
      mask |= 0x8 << level;
      values.push(at.left);
    }
    if (at?.indent !== undefined) {
      mask |= 0x100 << level;
      values.push(at.indent);
    }
  }
  const d = new Uint8Array(4 + values.length * 2);
  const dv = new DataView(d.buffer);
  dv.setUint32(0, mask, true);
  values.forEach((v, i) => dv.setInt16(4 + i * 2, v, true));
  return rec(RT_TEXT_RULER_ATOM, 0, false, d);
}

function slideAtom(masterIdRef: number, flags = SLIDE_FLAG_MASTER_SCHEME, layout = 1): Uint8Array {
  const d = new Uint8Array(24);
  const dv = new DataView(d.buffer);
  dv.setUint32(0, layout, true); // geom
  dv.setUint32(12, masterIdRef, true); // masterIdRef
  dv.setUint16(20, flags, true); // slideFlags
  return rec(RT_SLIDE_ATOM, 0, false, d);
}

// A metacharacter atom (§2.9.47 to §2.9.52): its character's place, then for a
// DateTimeMCAtom the format's number and for an RTFDateTimeMCAtom 64 characters.
function interactiveInfo(click: Omit<PptTextLink, 'from' | 'to'>): Uint8Array {
  const { action = 4, id = 0, jump = 0, linkTo = action === 4 ? 8 : 0xff } = click; // LT_Url, or LT_Nil
  const info = new Uint8Array(16); // soundIdRef, exHyperlinkIdRef, action … hyperlinkType
  new DataView(info.buffer).setUint32(4, id, true);
  info[8] = action;
  info[10] = jump;
  info[12] = linkTo;
  return rec(0x0ff2, click.over ? 1 : 0, true, rec(0x0ff3, 0, false, info));
}

function textLink({ from, to, ...click }: PptTextLink): Uint8Array {
  const range = new Uint8Array(8);
  new DataView(range.buffer).setInt32(0, from, true);
  new DataView(range.buffer).setInt32(4, to, true);
  return concat([interactiveInfo(click), rec(0x0fdf, click.over ? 1 : 0, false, range)]);
}

function hyperlink(link: NonNullable<BuildPptOptions['hyperlinks']>[number]): Uint8Array {
  const id = new Uint8Array(4);
  new DataView(id.buffer).setUint32(0, link.id, true);
  const words = [link.name, link.target, undefined, link.location];
  return rec(
    0x0fd7,
    0,
    true,
    concat([
      rec(0x0fd3, 0, false, id),
      ...words.flatMap((w, i) =>
        w === undefined ? [] : [rec(RT_CSTRING, i, false, encodeUtf16(w))],
      ),
    ]),
  );
}

function fieldAtom(type: number, at: number, format = 0): Uint8Array {
  const body = new Uint8Array(type === 0x0ff7 ? 8 : type === 0x1015 ? 132 : 4);
  new DataView(body.buffer).setInt32(0, at, true);
  if (type === 0x0ff7) body[4] = format;
  return rec(type, 0, false, body);
}

// A SlideSchemeColorSchemeAtom (recInstance 1): 8 ColorStruct entries (red, green,
// blue, unused) parsed from 6-hex RGB.
function colorSchemeAtom(scheme: ReadonlyArray<string>): Uint8Array {
  const body = new Uint8Array(32);
  for (let i = 0; i < 8; i++) {
    const hex = scheme[i] ?? '000000';
    body[i * 4] = parseInt(hex.slice(0, 2), 16);
    body[i * 4 + 1] = parseInt(hex.slice(2, 4), 16);
    body[i * 4 + 2] = parseInt(hex.slice(4, 6), 16);
  }
  return rec(RT_COLOR_SCHEME_ATOM, COLOR_SCHEME_INSTANCE, false, body);
}

function encodeUtf16(s: string): Uint8Array {
  const out = new Uint8Array(s.length * 2);
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    out[i * 2] = c & 0xff;
    out[i * 2 + 1] = (c >> 8) & 0xff;
  }
  return out;
}

const CP1252_HIGH = [
  0x20ac, 0x81, 0x201a, 0x192, 0x201e, 0x2026, 0x2020, 0x2021, 0x2c6, 0x2030, 0x160, 0x2039, 0x152,
  0x8d, 0x17d, 0x8f, 0x90, 0x2018, 0x2019, 0x201c, 0x201d, 0x2022, 0x2013, 0x2014, 0x2dc, 0x2122,
  0x161, 0x203a, 0x153, 0x9d, 0x17e, 0x178,
];

function encodeCp1252(s: string): Uint8Array {
  const out = new Uint8Array(s.length);
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    if (c < 0x80 || (c >= 0xa0 && c <= 0xff)) out[i] = c;
    else {
      const idx = CP1252_HIGH.indexOf(c);
      out[i] = idx >= 0 ? 0x80 + idx : 0x3f;
    }
  }
  return out;
}
