// Legacy `.ppt` (PowerPoint 97–2003, [MS-PPT]) record reader + per-slide content
// extraction (PPT-1..7). A `.ppt` is an OLE2/CFB container whose `PowerPoint
// Document` stream is a tree of records sharing the OfficeArt header layout
// (`[recVerInstance:u16][recType:u16][recLen:u32]`, a container when the low
// nibble of recVerInstance is 0xF — the same convention `escher.ts` walks for
// `.xls`). Slides are reached indirectly: the `Current User` stream points at the
// most recent UserEditAtom, whose chain of edits names a PersistDirectoryAtom that
// maps persist-object ids to absolute byte offsets; the DocumentContainer's slide
// list (a SlideListWithText) gives the slide order via per-slide SlidePersistAtoms.
//
// PPT-1 pulls each slide's text: the TextCharsAtom (UTF-16) / TextBytesAtom
// (cp1252) atoms inside the slide's drawing, falling back to the slide list's
// outline text when a slide stores none inline. PPT-2 pairs each text atom with the
// StyleTextPropAtom that follows it, so runs carry bold / italic / underline / size
// / colour and paragraphs carry alignment / indent level. PPT-3 reads embedded
// pictures (Pictures stream). PPT-4 reads each shape's OfficeArtClientAnchor so text
// boxes and pictures carry their slide rectangle; an un-anchored shape (e.g. a
// placeholder inheriting master geometry) falls back to reading-order flow. PPT-5
// reads decorative autoshapes (the FSP shape type + the OPT fill / line colour).
// PPT-6 resolves a shape's scheme-relative fill / line colour through the slide's
// colour scheme (its own SlideSchemeColorSchemeAtom, or the master's when the slide
// follows it), instead of dropping it as it did when only a literal sRGB value read.
// PPT-7 reads a freeform shape's exact custom geometry — the OPT's pVertices and
// pSegmentInfo complex arrays walked into a path (moveTo / lineTo / cubic curveTo /
// close) in its geometry-bounds space. PPT-8 resolves a system colour (fSysIndex)
// through the default Windows scheme. Everything is best-effort and graceful-on-
// failure — structural doubt yields missing content, never wrong content —
// mirroring the `.doc`/`.xls` readers.

import type { PictureLook } from '@/core/drawingml/picture-colors';
import type { OfficeShade } from '@/core/drawingml/office-shade';
import type { OfficeArtGeometry, OfficeArtLine, OfficeArtPathCmd } from '@/core/ole/office-art';
import type { ArtGroup, ArtRect } from '@/core/ole/art-place';
import type { ImageCrop, LinkTarget } from '@/core/document-model';
import type { AutoNumbering } from '@/pptx/auto-numbers';
import type { SlideJump } from '@/pptx/slide-places';

import { ART_GROUP_SHAPE_BOOLS, isHiddenArt } from '@/core/drawingml/hidden-object';
import { decodeBmp, isBmp } from '@/core/bmp';
import { encodePng } from '@/core/png-encode';
import { fromSymbolFont, isSymbolFont } from '@/core/metafile/symbol-fonts';
import { hanFaceOfLang } from '@/core/fonts/scripts';
import { spacingFromLineFraction } from '@/pptx/placeholder-cascade';
import { applyNumberFormat, excelSerialFromUtcParts } from '@/core/number-format';
import { lcidTag } from '@/word/doc/lcid';
import { isCfb, openCfb } from '@/core/ole/cfb';
import { AutoCount, DEFAULT_SCHEME, SCHEMES_BY_NUMBER, autoNumberText } from '@/pptx/auto-numbers';
import { SlidePlaces } from '@/pptx/slide-places';
import { readEscherBlip } from '@/core/ole/escher-blip';
import {
  PROP_ADJUST_VALUE,
  directColor,
  isFilledByDefault,
  isLineShapeType,
  optComplex,
  optProperty,
  pictureCrop,
  pictureTints,
  readFillAlpha,
  readFreeformGeometry,
  readOfficeArtLine,
  readShade,
  readShapeColor,
  signedLong,
} from '@/core/ole/office-art';
import { artGroup, artTransform, childRect, inTurnedGroup } from '@/core/ole/art-place';
import { binaryArc, statedAdjust } from '@/core/ole/legacy-shapes';

// --- [MS-PPT] §2.13.24 record types (the ones the `.ppt` reader needs) --------
const RT_DOCUMENT = 0x03e8;
const RT_DOCUMENT_ATOM = 0x03e9;
const RT_SLIDE_LIST_WITH_TEXT = 0x0ff0;
const RT_SLIDE_PERSIST_ATOM = 0x03f3;
const RT_SLIDE = 0x03ee;
const RT_USER_EDIT_ATOM = 0x0ff5;
const RT_PERSIST_DIRECTORY_ATOM = 0x1772;
const RT_DRAWING_GROUP = 0x040b;
const RT_TEXT_HEADER_ATOM = 0x0f9f;
const RT_TEXT_CHARS_ATOM = 0x0fa0;
const RT_STYLE_TEXT_PROP_ATOM = 0x0fa1;
const RT_TEXT_BYTES_ATOM = 0x0fa8;
const RT_TEXT_SPECIAL_INFO_ATOM = 0x0faa; // TextSpecialInfoAtom — a text's language runs
const RT_TEXT_SPECIAL_INFO_DEFAULT_ATOM = 0x0fa9; // TextSpecialInfoDefaultAtom — the deck's languages
const RT_OUTLINE_TEXT_REF_ATOM = 0x0f9e; // OutlineTextRefAtom — points at the slide list's text
const RT_INTERACTIVE_INFO = 0x0ff2; // MouseClickInteractiveInfoContainer (instance 0), MouseOver… (1)
const RT_INTERACTIVE_INFO_ATOM = 0x0ff3; // InteractiveInfoAtom — what a click does
const RT_TEXT_INTERACTIVE_INFO_ATOM = 0x0fdf; // …TextInteractiveInfoAtom — the words the container before it is of
const RT_EXTERNAL_OBJECT_LIST = 0x0409; // ExObjListContainer — holds the deck's links
const RT_EXTERNAL_HYPERLINK = 0x0fd7; // ExHyperlinkContainer — one of them
const RT_EXTERNAL_HYPERLINK_ATOM = 0x0fd3; // ExHyperlinkAtom — its number
const LINK_TARGET = 1; // the recInstance of a link's TargetAtom, a CString
const LINK_LOCATION = 3; // …and of its LocationAtom, the place in it
const LINK_ACTION_NONE = 0; // InteractiveInfoActionEnum II_NoAction
const LINK_ACTION_JUMP = 3; // …II_JumpAction, by InteractiveInfoJumpEnum
const LINK_ACTION_LINK = 4; // …II_HyperlinkAction, by LinkToEnum
const LINK_TO_SLIDE = 7; // LinkToEnum LT_SlideNumber
const LINK_TO_URL = 8; // …LT_Url
/** The jumps of II_NextSlide (1) to II_LastSlide (4); LT_NextSlide (0) to LT_LastSlide are one lower. */
const SLIDE_JUMPS: ReadonlyArray<SlideJump> = ['next', 'previous', 'first', 'last'];
const RT_TEXT_RULER_ATOM = 0x0fa6; // TextRulerAtom — a text box's own margins by level (§2.9.29)
const RT_TEXT_MASTER_STYLE_ATOM = 0x0fa3; // TextMasterStyleAtom — a master's per-level defaults
const RT_SLIDE_ATOM = 0x03ef; // SlideAtom — carries masterIdRef + slideFlags (PPT-6)
const RT_SLIDE_SHOW_INFO_ATOM = 0x03f9; // SlideShowSlideInfoAtom — how the show runs it
const SHOW_HIDDEN = 0x04; // its fHidden
const RT_MAIN_MASTER = 0x03f8; // MainMasterContainer — its colour scheme is inherited
const RT_ENVIRONMENT = 0x03f2; // DocumentTextInfoContainer — the deck-wide text defaults
const RT_FONT_COLLECTION = 0x07d5; // FontCollectionContainer — the deck's typefaces
const RT_FONT_ENTITY_ATOM = 0x0fb7; // FontEntityAtom — one typeface, by index
const RT_COLOR_SCHEME_ATOM = 0x07f0; // SlideSchemeColorSchemeAtom — the 8-colour scheme

// OfficeArt (Escher) record types for the drawing layer (PPT-3), sharing the same
// header as the PPT records. The DrawingGroupContainer holds the picture store
// (OfficeArtBStoreContainer of OfficeArtFBSE entries); each slide's shapes
// reference a store entry by a 1-based `pib` index in their OPT property table.
const FBT_BSTORE_CONTAINER = 0xf001;
const FBT_BSE = 0xf007;
const FBT_SP_CONTAINER = 0xf004;
const FBT_FSP = 0xf00a; // OfficeArtFSP — recInstance is the shape type, body has the flags
const FBT_OPT = 0xf00b;
const FBT_TERTIARY_OPT = 0xf122;
const FBT_CLIENT_TEXTBOX = 0xf00d; // OfficeArtClientTextbox — holds the PPT text atoms
const FBT_CLIENT_ANCHOR = 0xf010; // OfficeArtClientAnchor — the slide rectangle (PPT-4)
const FBT_CLIENT_DATA = 0xf011; // OfficeArtClientData — holds the PlaceholderAtom
const FBT_SPGR_CONTAINER = 0xf003; // a group: its own shape first, then its children
const FBT_SPGR = 0xf009; // the group's coordinate space, which its children live in
const FBT_CHILD_ANCHOR = 0xf00f; // a grouped shape's rectangle, in that space
const RT_PLACEHOLDER_ATOM = 0x0bc3; // PlaceholderAtom — this shape is a placeholder
const RT_DATE_TIME_MC_ATOM = 0x0ff7;
// The atoms that make one character of the text before them a field ([MS-PPT]
// §2.9.47 to §2.9.52), and what it shows.
const FIELD_ATOMS: ReadonlyMap<number, PptField['shows']> = new Map([
  [0x0fd8, 'slideNumber'], // SlideNumberMCAtom
  [RT_DATE_TIME_MC_ATOM, 'today'], // DateTimeMCAtom
  [0x0ff8, 'date'], // GenericDateMCAtom
  [0x0ff9, 'header'], // HeaderMCAtom
  [0x0ffa, 'footer'], // FooterMCAtom
  [0x1015, 'today'], // RTFDateTimeMCAtom, whose picture of the date is not read
]);
interface PptField {
  readonly shows: 'slideNumber' | 'today' | 'date' | 'header' | 'footer';
  /** The number of the format a day's date is told in (see {@link US_DATES}). */
  readonly format?: number;
  /** The language of its text. */
  readonly lang?: string;
}
// §2.9.50 numbers the formats of a date that follows the day the deck is opened,
// and §2.4.15.2 the deck's own. In US English they are the `datetime1` to
// `datetime13` of a:fld (§21.1.2.2.4), whose examples these write out. Other
// languages have an order of their own there, and forms the document does not say.
const US_DATES: ReadonlyArray<string> = [
  'm/d/yyyy',
  'dddd, mmmm d, yyyy',
  'd mmmm yyyy',
  'mmmm d, yyyy',
  'd-mmm-yy',
  'mmmm yy',
  'mmm-yy',
  'm/d/yyyy h:mm AM/PM',
  'm/d/yyyy h:mm:ss AM/PM',
  'hh:mm',
  'hh:mm:ss',
  'h:mm AM/PM',
  'h:mm:ss AM/PM',
];
const RT_HEADERS_FOOTERS = 0x0fd9; // SlideHeadersFootersContainer (§2.4.15.1)
const RT_HEADERS_FOOTERS_ATOM = 0x0fda; // HeadersFootersAtom — which parts are shown
const RT_CSTRING = 0x0fba; // CString — one of the strings that container holds
// What PowerPoint 2000 added to the format, in the tags of the document, a
// master or a shape under the name `___PPT9` ([MS-PPT] PP9DocBinaryTagExtension).
const RT_DOC_INFO_LIST = 0x07d0; // DocInfoListContainer — where the document has them
const RT_PROG_TAGS = 0x1388;
const RT_PROG_BINARY_TAG = 0x138a;
const RT_BINARY_TAG_DATA_BLOB = 0x138b;
const PP9_TAG = '___PPT9';
const RT_BLIP_COLLECTION9 = 0x07f8; // BlipCollection9Container — the pictures of bullets
const RT_BLIP_ENTITY9_ATOM = 0x07f9; // BlipEntityAtom — one, by its instance
const RT_TEXT_MASTER_STYLE9_ATOM = 0x0fad; // TextMasterStyle9Atom — a master's, by level
const RT_STYLE_TEXT_PROP9_ATOM = 0x0fac; // StyleTextProp9Atom — a text's own
const RT_OUTLINE_TEXT_PROPS9 = 0x0fae; // OutlineTextProps9Container — those of the slide list's texts
const RT_OUTLINE_TEXT_PROPS_HEADER9_ATOM = 0x0faf; // …and which text each is of
// §2.4.15.1 `rh.recInstance`: 0x000 on a slide's own container (§2.5.16), 0x003 on the
// deck-wide one for slides, 0x004 for notes pages.
const HF_INSTANCE_PER_SLIDE = 0x000;
const HF_INSTANCE_SLIDES = 0x003;
// §2.4.15.2 HeadersFootersAtom — its flags.
const HF_HAS_DATE = 0x0001;
const HF_HAS_TODAY_DATE = 0x0002;
const HF_HAS_USER_DATE = 0x0004;
const HF_HAS_SLIDE_NUMBER = 0x0008;
const HF_HAS_FOOTER = 0x0020;
// §2.13.21 PlaceholderEnum — the three a master keeps for the slide's furniture.
const PLACEHOLDER_DATE = 7;
const PLACEHOLDER_SLIDE_NUMBER = 8;
const PLACEHOLDER_FOOTER = 9;
// §2.12.2 SlideSchemeColorSchemeAtom — slot 1 is "text and lines".
const SCHEME_TEXT_AND_LINES = 1;
const SL_TITLE_SLIDE = 0x0000_0000; // §2.13.25 SlideLayoutType
const PROP_PIB = 0x0104; // OPT property (low 14 bits): 1-based index into the FBSE store
// §2.3.23 pictureTransparent — the colour knocked OUT of the picture, as a
// COLORREF. 0xFFFFFFFF is the "none" the default carries.
const PROP_PICTURE_TRANSPARENT = 0x0107;
const PICTURE_TRANSPARENT_NONE = 0xffffffff;
const PROP_FILL_TYPE = 0x0180; // OPT fillType — MSOFILLTYPE (PPT-9)
const PROP_FILL_COLOR = 0x0181; // OPT fillColor (PPT-5)
const PROP_FILL_BACK_COLOR = 0x0183; // OPT fillBackColor — the gradient's far end
const PROP_FILL_BLIP = 0x0186; // OPT fillBlip — a picture fill's store index (PPT-12)
// §2.3.7.11/.12 — the size ONE copy of a tiled fill occupies, in EMU. Zero (the
// default) leaves the tile at the picture's own size.
// §2.3.22 — WordArt: the text the shape IS, the size it is set at and the face
// it is set in. A `.ppt` states these as shape properties, not as a text box.
// The text's distance in from each side of its shape, in EMUs (dxTextLeft,
// dyTextTop, dxTextRight, dyTextBottom), as the .doc reader reads them.
const PROP_TEXT_LEFT = 0x0081;
const PROP_TEXT_TOP = 0x0082;
const PROP_TEXT_RIGHT = 0x0083;
const PROP_TEXT_BOTTOM = 0x0084;
const PROP_WRAP_TEXT = 0x0085; // MSOWRAPMODE — 2: the lines do not wrap
const PROP_ANCHOR_TEXT = 0x0087; // MSOANCHOR — where the lines stand in the box
const PROP_TEXT_FLOW = 0x0088; // MSOTXFL — which way the lines run
const PROP_FONT_TURN = 0x0089; // cdirFont, MSOCDIR — quarter turns of the words, clockwise
const WRAP_TEXT_NONE = 2;
// msotxflTtoBA, and msotxflHorzA, which PowerPoint reads as it; the others it
// reads as level lines (MS-ODRAW, Appendix A, on §2.4.5).
const TEXT_FLOWS_DOWN: ReadonlyArray<number | undefined> = [1, 4];
const PROP_GTEXT_UNICODE = 0x00c0;
const PROP_GTEXT_SIZE = 0x00c3;
const PROP_GTEXT_FONT = 0x00c5;
const PROP_FILL_WIDTH = 0x0189;
const PROP_FILL_HEIGHT = 0x018a;
const EMU_PER_POINT = 12700;
const PROP_LINE_COLOR = 0x01c0; // OPT lineColor (PPT-5)
// §2.3.7.43 / §2.3.8.38 — the boolean sets that say whether the colours above are
// USED. Each holds sixteen flags in its low half and, in its high half, a bit per
// flag saying the shape states it.
const PROP_FILL_BOOLS = 0x01bf;
const PROP_LINE_BOOLS = 0x01ff;
const DEFAULT_FILL_HEX = 'FFFFFF';
const DEFAULT_LINE_HEX = '000000';
// [MS-ODRAW] §2.4.24 MSOSPT msosptPictureFrame. One that states neither has no
// fill and no line: LibreOffice draws the aeroplane of 23884_defense.ppt's third
// slide straight on its blue ground, and the outlines of its sixth, which state theirs.
const PICTURE_FRAME = 75;
// §2.3.2.1 hspMaster: the master's shape a placeholder takes what it leaves out from.
const PROP_MASTER_SHAPE = 0x0301;
const FILL_F_FILLED = 0x0010;
const LINE_F_LINE = 0x0008;
// The colour scheme is the slideSchemeColorSchemeAtom — recInstance 1 (recInstance
// 6 is the alternative SchemeListElement palette, which is not used for resolution).
const COLOR_SCHEME_INSTANCE = 1;
// SlideAtom.slideFlags.fMasterScheme (§2.4.24): set ⇒ follow the master's scheme.
const SLIDE_FLAG_MASTER_SCHEME = 0x0002;
// OfficeArtCOLORREF flags byte (§2.2.2): fSchemeIndex ⇒ the red byte is an index
// (0–7) into the colour scheme; flags 0 ⇒ a literal sRGB value.
const COLORREF_SCHEME_INDEX = 0x08;
const FBSE_FODELAY_OFFSET = 28; // foDelay in the FBSE data (record offset 36 − 8-byte header)
// OfficeArtFSP flags (§2.2.40): skip groups, the patriarch and the background shape.
const FSP_FLAG_GROUP = 0x0001;
const FSP_FLAG_PATRIARCH = 0x0004;
const FSP_FLAG_BACKGROUND = 0x0400;
// §2.3.18.5 `rotation` — clockwise, in 16.16 fixed-point degrees.
const PROP_ROTATION = 0x0004;

// CurrentUserAtom.headerToken (§2.3.2) — the encrypted variant means the document
// streams are obfuscated and the text cannot be read.
const TOKEN_ENCRYPTED = 0xf3d1c4df;

// A SlideListWithText's recInstance distinguishes the three lists it can be
// (§2.4.14.3): 0 = slides, 1 = masters, 2 = notes. PPT-1 reads the slide list.
const SLWT_INSTANCE_SLIDES = 0;
const SLWT_INSTANCE_MASTERS = 1;

// Guard against a crafted edit chain or persist directory looping forever.
const MAX_EDITS = 4096;
const MAX_DEPTH = 24;

/** A run of uniformly-formatted text within a paragraph (PPT-2). */
export interface PptRun {
  readonly text: string;
  /** The typeface the run names, resolved through the deck's font collection. */
  readonly fontFamily?: string;
  /** The typeface the run names for its East Asian text (its `oldEAFontRef`). */
  readonly eastAsianFontFamily?: string;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  /** Whether the letters cast a shadow ([MS-PPT] CFStyle.shadow). */
  readonly shadow?: boolean;
  /** The font size in points, when set on the run. */
  readonly sizePt?: number;
  /** The run colour as 6-hex RGB (no `#`), when an explicit sRGB colour is set. */
  readonly colorHex?: string;
  /** The language the run's East Asian text is in, from its TextSpecialInfoAtom. */
  readonly eastAsianLang?: string;
  /** The face of the run's symbol characters, U+F020 to U+F0FF (its `symbolFontRef`). */
  readonly symbolFontFamily?: string;
  /** How far the run is set above the line, or below it, in hundredths of its size (`position`). */
  readonly positionPct?: number;
  /** The link the run is part of. */
  readonly link?: PptLink;
}

/** A link on words: [MS-PPT] InteractiveInfoAtom. */
export interface PptLink {
  /** The scheme's colour for links, which its words are drawn in. */
  readonly colorHex?: string;
  /** Where it leads; a macro or a program leads nowhere. */
  readonly target?: LinkTarget;
}

/**
 * One slide paragraph: its runs plus the raw PPT alignment enum (0 left, 1
 * center, 2 right, 3 justify, 4 distribute) and indent level (0–4), mapped by the
 * reader.
 */
export interface PptParagraph {
  readonly runs: ReadonlyArray<PptRun>;
  /**
   * The paragraph mark's character properties (its text empty): the run over
   * the paragraph's CR, or over the place one would follow the text, as
   * §2.9.44's runs count a character past it, with its level's size and face
   * where it states none. An empty paragraph's line is as tall as its mark.
   */
  readonly mark?: PptRun;
  /** It holds a field — a slide number, a date, a footer — already in words. */
  readonly hasField?: true;
  /** It holds a date that follows the day the deck is opened, left empty. */
  readonly lacksDate?: true;
  /** The raw PowerPoint TextAlignmentEnum (mapped to a document-model alignment by the reader). */
  readonly align?: number;
  /** The 0-based outline/indent level. */
  readonly level?: number;
  /**
   * §2.9.20 — the bullet character this paragraph is marked with, already
   * translated out of whatever symbol font stated it. Absent when the paragraph
   * carries none.
   */
  readonly bullet?: string;
  /** The picture that leads it in place of that character ([MS-PPT] BlipRef). */
  readonly bulletPicture?: PptImage;
  /** The number `bullet` writes, where the lines are numbered automatically. */
  readonly number?: number;
  /**
   * The face the bullet is drawn in, where its bulletFontRef names one that
   * is not a symbol face (§2.9.22 fBulletHasFont): 41246-2's hyphens are
   * Tahoma's. A symbol face's bullet is read out of it into `bullet`.
   */
  readonly bulletFont?: string;
  /**
   * §2.9.20 bulletSize, as stated (§2.2 BulletSize): 25 to 400 the bullet's size
   * as a percentage of the paragraph's first run's, −4000 to −1 its size in
   * points. Absent where the bullet is its text's size.
   */
  readonly bulletSize?: number;
  /**
   * §2.9.20 bulletColor as 6-hex RGB, where §2.9.22 fBulletHasColor says the
   * bullet has a colour of its own. Absent where it is its text's colour.
   */
  readonly bulletColorHex?: string;
  /**
   * §2.9.20 `leftMargin` — where the paragraph's BODY sits, in points from the
   * text box's own left edge.
   */
  readonly leftMarginPt?: number;
  /** §2.9.20 `indent` — where its FIRST line starts. Left of the body ⇒ hanging. */
  readonly indentPt?: number;
  /**
   * §2.2.20 `lineSpacing` as stated: from 0 a PERCENTAGE of the line's height,
   * 100 being single, and below 0 the line's height itself, in eighths of a
   * point.
   */
  readonly lineSpacing?: number;
  /** §2.9.20 `spaceBefore` / `spaceAfter`, in points. */
  readonly spaceBeforePt?: number;
  readonly spaceAfterPt?: number;
  /** §2.9.20 `defaultTabSize`, in points: how far apart the automatic stops are. */
  readonly defaultTabPt?: number;
  /** §2.9.23 `TabStops`, their places in points from the left of the box's text. */
  readonly tabs?: ReadonlyArray<PptTabStop>;
  /**
   * §2.9.20 `textDirection` — the paragraph reads right to left. Stated by the
   * paragraph or its master's level; neither stating it, it reads left to right.
   */
  readonly rtl?: boolean;
}
/** §2.9.24 TabStop, in points from the left of the box's text. */
export interface PptTabStop {
  readonly positionPt: number;
  readonly alignment: 'left' | 'center' | 'right' | 'decimal';
}
/** §2.13.32 TextTabTypeEnum. */
const TAB_KINDS: ReadonlyArray<PptTabStop['alignment']> = ['left', 'center', 'right', 'decimal'];
/**
 * An embedded picture referenced by a slide shape — the raw image bytes pulled
 * from the Pictures stream (PPT-3).
 */
export interface PptImage {
  readonly bytes: Uint8Array;
  /**
   * §2.3.23 `cropFrom*` — the fraction of each edge of the SOURCE cut away
   * before it is fitted to the shape's box. Absent ⇒ the whole picture.
   */
  readonly crop?: ImageCrop;
  /**
   * §2.3.23 `pictureTransparent` — the colour the picture is drawn WITHOUT,
   * 6-hex and no leading `#`. Clip art of this age states its ground here
   * rather than carrying an alpha channel.
   */
  readonly transparentHex?: string;
  /** The colours it is shown in (see {@link pictureTints}). */
  readonly tints?: PictureLook;
}
/** A shape's rectangle on the slide, in points (from the OfficeArtClientAnchor). */
export type PptRect = ArtRect;
/** A freeform path command (PPT-7) — {@link OfficeArtPathCmd}. */
export type PptPathCmd = OfficeArtPathCmd;
/** A shape's exact custom geometry (PPT-7) — {@link OfficeArtGeometry}. */
export type PptCustomGeometry = OfficeArtGeometry;
/**
 * A decorative autoshape (PPT-5): its preset type plus any literal fill / line
 * colour. Carried only by an anchored shape that has no text and no picture. A
 * freeform additionally carries its exact custom geometry (PPT-7).
 */
export interface PptAutoShape {
  /** The MSOSPT shape type (the FSP `recInstance`). */
  readonly shapeType: number;
  /** The resolved fill colour as 6-hex RGB, when present. */
  readonly fillColorHex?: string;
  /** §2.3.7.3 `fillOpacity` — how opaque the fill is, `0..1`; absent, it is opaque. */
  readonly fillAlpha?: number;
  /** The outline, when the shape has one. */
  readonly line?: OfficeArtLine;
  /**
   * MS-ODRAW §2.3.7.1 — the two-colour shade a `fillType` of 4..8 asks for. Read
   * as its fillColor alone, 41246-2's title slide came out a flat teal where
   * every reader fades it to white.
   */
  readonly gradient?: OfficeShade;
  /**
   * §2.3.7.1 MSOFILLTYPE 3 — a picture stretched over the shape, its blip named
   * by `fillBlip`. A `.ppt` table is a group of cell rectangles, and a cell with
   * a picture background states it exactly this way.
   */
  readonly image?: PptImage;
  /** §2.3.7.1 MSOFILLTYPE 2 — the picture REPEATS at its own size, not stretched. */
  readonly imageTiled?: boolean;
  /**
   * §2.3.7.11/.12 `fillWidth` / `fillHeight` — the size one copy occupies, in
   * points, when the shape states it rather than leaving the tile at the
   * picture's own size.
   */
  readonly tileSizePt?: { readonly widthPt: number; readonly heightPt: number };
  readonly geometry?: PptCustomGeometry;
  /** The adjust values it states, in its type's own order (see {@link statedAdjust}). */
  readonly adjust?: ReadonlyArray<number | undefined>;
  /**
   * §2.2.40 FSP `fFlipH` / `fFlipV` — the shape mirrored in its box. A
   * connector is drawn from one corner of its box to the other, and which
   * corners those are is its flips: 23884's elbow connectors climb where an
   * unflipped one falls.
   */
  readonly flipH?: boolean;
  readonly flipV?: boolean;
  /**
   * §2.3.18.5 `rotation` — clockwise degrees about the box's centre. Turned
   * through a quarter, the anchor is the turned box (`isQuarterTurned`).
   */
  readonly rotationDeg?: number;
}
/**
 * One slide shape (PPT-4..5): its text, picture and/or autoshape geometry, plus
 * its slide rectangle when the shape carries an explicit anchor (else it is laid
 * out in reading order).
 */
export interface PptShape {
  readonly rectPt?: PptRect;
  /**
   * §2.3.22 — the shape IS a piece of WordArt: its text is the shape, centred
   * in its box rather than flowed from the top. Drawn as an autoshape it was a
   * coloured rectangle where the reference has a word.
   */
  readonly wordArt?: boolean;
  /**
   * Whether the shape is a placeholder (§2.9.24). On a MASTER that means it is
   * a prototype, not decoration: drawn on the slides that follow it, every one
   * of them would carry "Click to edit Master title style".
   */
  readonly placeholder?: boolean;
  /**
   * §2.9.51 `OEPlaceholderAtom.placeholderId` — WHICH placeholder it is. The
   * three a master keeps for the slide's furniture — 7 the date, 8 the slide
   * number, 9 the footer — are the only ones whose text does not live in the
   * shape at all (§2.4.15).
   */
  readonly placeholderId?: number;
  /**
   * The text's distance in from each side of the shape, in points, where the
   * shape states it; a side it leaves unstated keeps the default, a tenth of an
   * inch at the sides and a twentieth above and below.
   */
  readonly textInsetsPt?: {
    readonly left?: number;
    readonly top?: number;
    readonly right?: number;
    readonly bottom?: number;
  };
  /**
   * MS-ODRAW `wrapText` is `msowrapNone`: the lines run as far as their words
   * do, whatever the shape's width.
   */
  readonly noWrap?: boolean;
  /**
   * MS-ODRAW `anchorText`, where the shape states it: 0 top, 1 middle, 2
   * bottom; 3 to 9 the same, centred across or on a baseline.
   */
  readonly textAnchor?: number;
  /**
   * How many quarter turns its words are turned by themselves, clockwise: MS-ODRAW
   * `cdirFont`, and one more where the lines run down (`txflTextFlow`).
   */
  readonly textTurns?: 1 | 2 | 3;
  /** The lines run down with the East Asian letters in them upright. */
  readonly runsDown?: boolean;
  /**
   * MS-ODRAW `rotation`, in degrees clockwise: the shape's words turn with it.
   * An axis label is a box turned a quarter, and set level its line ran across
   * the plot it labels.
   */
  readonly rotationDeg?: number;
  /** §2.2.40 — the shape is mirrored, its picture with it. */
  readonly flipH?: boolean;
  readonly flipV?: boolean;
  readonly paragraphs?: ReadonlyArray<PptParagraph>;
  readonly image?: PptImage;
  readonly autoShape?: PptAutoShape;
  /** Where a click on the shape leads; its words may have links of their own. */
  readonly link?: LinkTarget;
}
/**
 * A slide's background (PPT-12) — the fill on the shape MS-ODRAW marks with
 * `fBackground`. A `.ppt` states it as a shape like any other; drawn as one it
 * would be a rectangle among the content, and dropped it leaves a black slide
 * white.
 */
export interface PptBackground {
  /** A solid fill's colour, as 6-hex RGB. */
  readonly fillColorHex?: string;
  /** A shaded fill, in the same terms an autoshape's is (PPT-9). */
  readonly gradient?: PptAutoShape['gradient'];
  /** A picture fill, stretched over the slide (or tiled across it). */
  readonly image?: PptImage;
  readonly imageTiled?: boolean;
}
/** One slide: its shapes in document order, over its background. */
export interface PptSlide {
  readonly shapes: ReadonlyArray<PptShape>;
  /** The bookmark it stands under, where some link leads to it. */
  readonly bookmarks?: ReadonlyArray<string>;
  readonly background?: PptBackground;
}
// The document-level picture store (FBSE offsets into the Pictures stream) plus the
// Pictures stream itself — threaded into the slide walks to resolve shape blips.
interface ImageContext {
  readonly foDelays: ReadonlyArray<number>;
  readonly pictures: Uint8Array;
}
/** The extracted content of a `.ppt`: its slides, deck page size and encryption flag. */
export interface PptContent {
  readonly slides: ReadonlyArray<PptSlide>;
  /** How many slides the deck hides, which are not among them. */
  readonly hiddenSlides?: number;
  /** The deck page size in points, when the DocumentAtom gives a sane slide size. */
  readonly slideWidthPt?: number;
  readonly slideHeightPt?: number;
  /** Whether the document streams are encrypted/obfuscated (so no text can be read). */
  readonly encrypted: boolean;
}

// A record header (§2.3.1) read at an absolute offset in the stream — `data` is
// the bytes after the 8-byte header, bounded to the stream.
interface PptRecord {
  readonly type: number;
  readonly instance: number;
  readonly isContainer: boolean;
  readonly data: Uint8Array;
}

function recordAt(stream: Uint8Array, off: number): PptRecord | undefined {
  if (off < 0 || off + 8 > stream.length) return undefined;
  const verInstance = u16(stream, off);
  const type = u16(stream, off + 2);
  const recLen = u32(stream, off + 4);
  const start = off + 8;
  const end = Math.min(stream.length, start + recLen);
  return {
    type,
    instance: verInstance >> 4,
    isContainer: (verInstance & 0x0f) === 0x0f,
    data: stream.subarray(start, end),
  };
}

// Iterate the records laid out consecutively in one buffer (a container's data,
// or the stream from a given base).
function* records(d: Uint8Array): Generator<PptRecord> {
  let off = 0;
  while (off + 8 <= d.length) {
    const rec = recordAt(d, off);
    if (!rec) break;
    yield rec;
    const consumed = 8 + rec.data.length;
    if (consumed <= 0) break; // zero-length guard
    off += consumed;
  }
}

/**
 * Walk a `.ppt` (CFB) into its {@link PptContent}: reads the `Current User`
 * stream for the latest edit (and the encryption token), walks the edit chain to
 * a persist directory, resolves the DocumentContainer and its slide list, and
 * reads each slide's shapes/text/pictures. Degrades gracefully — when the
 * persist/document structure can't be resolved it falls back to scanning the
 * stream for slide containers directly, and structural doubt yields missing
 * content, never wrong content. An encrypted file returns no slides with
 * `encrypted: true`.
 *
 * @param bytes The raw `.ppt` (CFB) bytes.
 * @param now   The day a date of the deck means by "today" (see `dayText`).
 * @returns The slides, deck size and encryption flag (empty when not a readable `.ppt`).
 */
export function extractPptContent(bytes: Uint8Array, now?: Date): PptContent {
  const empty: PptContent = { slides: [], encrypted: false };
  if (!isCfb(bytes)) return empty;
  let cfb;
  try {
    cfb = openCfb(bytes);
  } catch {
    return empty;
  }
  const stream = cfb.readStream('PowerPoint Document');
  if (!stream) return empty;

  // The Current User stream tells us where the most recent edit is and whether
  // the document is encrypted.
  const currentUser = cfb.readStream('Current User');
  if (currentUser && currentUser.length >= 16) {
    const headerToken = u32(currentUser, 12);
    if (headerToken === TOKEN_ENCRYPTED) return { slides: [], encrypted: true };
  }
  // The current edit is named by the Current User stream; if that is missing or
  // stale, fall back to the last UserEditAtom laid out in the stream.
  let currentEditOffset = currentUser && currentUser.length >= 20 ? u32(currentUser, 16) : 0;
  if (currentEditOffset === 0 || currentEditOffset + 8 > stream.length) {
    currentEditOffset = findLastUserEdit(stream);
  }

  // Resolve persist ids → stream offsets by walking the edit chain (newest first).
  const { persist, docPersistId } = buildPersistDirectory(stream, currentEditOffset);
  const docOffset = docPersistId !== undefined ? persist.get(docPersistId) : undefined;
  const docRec = docOffset !== undefined ? recordAt(stream, docOffset) : findDocument(stream);
  const noImages: ImageContext = { foDelays: [], pictures: new Uint8Array(0) };
  if (!docRec || docRec.type !== RT_DOCUMENT) {
    // No resolvable document container — last resort: every RT_Slide in the stream.
    return { slides: slidesByScan(stream, noImages), encrypted: false };
  }

  // The picture store: the FBSE offsets into the Pictures stream, resolved by a
  // shape's 1-based `pib` index (PPT-3).
  const img: ImageContext = {
    foDelays: parseFbseStore(docRec.data),
    pictures: cfb.readStream('Pictures') ?? new Uint8Array(0),
  };

  // If the slide list resolved no content (an unresolvable persist directory, say),
  // fall back to scanning the stream for slide containers directly.
  const { slides, hidden } = readSlideList(stream, docRec.data, persist, img, now);
  const hasContent = hidden > 0 || slides.some(slideHasContent);
  const size = readSlideSize(docRec.data);
  return {
    slides: hasContent ? slides : slidesByScan(stream, img),
    ...(hidden > 0 ? { hiddenSlides: hidden } : {}),
    ...(size ?? {}),
    encrypted: false,
  };
}

// Whether a slide carries any readable content (text, a picture or an autoshape).
function slideHasContent(s: PptSlide): boolean {
  // A slide that is nothing but a coloured background is a slide, not a failed
  // parse; read otherwise, a deck of them fell to the stream scan, which cannot
  // resolve a master.
  return (
    s.background !== undefined ||
    s.shapes.some((sh) => shapeHasText(sh) || sh.image !== undefined || sh.autoShape !== undefined)
  );
}
function shapeHasText(sh: PptShape): boolean {
  return sh.paragraphs?.some(holdsText) ?? false;
}

// A slide's drawing: the positioned text boxes and pictures, its background, and
// a reading-order text fallback (whole-slide inline text, else the outline) added
// as an un-anchored shape when no shape carries text. `boxDefaults` styles the
// text of a shape that is not a placeholder (see `slideTextBoxDefaults`).
function slideShapes(
  slideData: Uint8Array,
  img: ImageContext,
  outline: ReadonlyArray<ReadonlyArray<PptParagraph>>,
  env: TextEnv,
  defaults?: MasterDefaults,
  boxDefaults?: MasterDefaults,
): DrawingContent {
  const content = collectShapes(slideData, img, env, outline, defaults, boxDefaults);
  if (!content.shapes.some(shapeHasText)) {
    const inline = collectParagraphs(slideData, 0, defaults, env);
    const text = inline.some(holdsText) ? inline : outline.flat();
    if (text.some(holdsText)) content.shapes.push({ paragraphs: text });
  }
  return content;
}

// Build the persist-id → offset map and the document's persist id. The edits form
// a singly linked list newest→oldest (offsetLastEdit); a persist id set by a newer
// edit wins, so we only record an id the first time we see it (§2.3.3, §2.3.6).
function buildPersistDirectory(
  stream: Uint8Array,
  currentEditOffset: number,
): { persist: Map<number, number>; docPersistId: number | undefined } {
  const persist = new Map<number, number>();
  let docPersistId: number | undefined;
  let editOff = currentEditOffset;
  for (let guard = 0; editOff !== 0 && guard < MAX_EDITS; guard++) {
    const edit = recordAt(stream, editOff);
    if (!edit || edit.type !== RT_USER_EDIT_ATOM || edit.data.length < 20) break;
    const offsetLastEdit = u32(edit.data, 8);
    const offsetPersistDir = u32(edit.data, 12);
    if (docPersistId === undefined) docPersistId = u32(edit.data, 16); // the current edit's
    mergePersistDirectory(stream, offsetPersistDir, persist);
    if (offsetLastEdit >= editOff) break; // must point strictly backward
    editOff = offsetLastEdit;
  }
  return { persist, docPersistId };
}

// One PersistDirectoryAtom (§2.3.4) → entries merged into `persist` (first wins).
// Each PersistDirectoryEntry packs a starting persist id (low 20 bits) and a count
// (high 12 bits), then that many absolute stream offsets.
function mergePersistDirectory(
  stream: Uint8Array,
  offset: number,
  persist: Map<number, number>,
): void {
  const dir = recordAt(stream, offset);
  if (!dir || dir.type !== RT_PERSIST_DIRECTORY_ATOM) return;
  const d = dir.data;
  let p = 0;
  while (p + 4 <= d.length) {
    const persistIdAndCnt = u32(d, p);
    p += 4;
    const startId = persistIdAndCnt & 0xfffff;
    const count = (persistIdAndCnt >>> 20) & 0xfff;
    for (let i = 0; i < count && p + 4 <= d.length; i++) {
      const off = u32(d, p);
      p += 4;
      if (!persist.has(startId + i)) persist.set(startId + i, off);
    }
  }
}

// The document container's slide list (SlideListWithText, recInstance 0) → one
// PptSlide per SlidePersistAtom, in document order. Each SlidePersistAtom's
// persistIdRef (its first u32) resolves through the persist directory to a
// SlideContainer; the slide's text is read from there, falling back to the outline
// text that follows the SlidePersistAtom in the list when the slide stores none. A
// hidden slide is left out and counted.
function readSlideList(
  stream: Uint8Array,
  docData: Uint8Array,
  persist: Map<number, number>,
  img: ImageContext,
  now: Date | undefined,
): { readonly slides: ReadonlyArray<PptSlide>; readonly hidden: number } {
  const fonts = parseFontCollection(docData);
  const languages = deckLanguages(docData);
  const slwt = findChild(
    docData,
    (r) => r.type === RT_SLIDE_LIST_WITH_TEXT && r.instance === SLWT_INSTANCE_SLIDES,
  );
  if (!slwt) return { slides: [], hidden: 0 };

  const slides: Array<PptSlide> = [];
  let hidden = 0;
  // One entry per TextHeaderAtom, in list order: an OutlineTextRefAtom on a shape
  // names one of them (§2.9.78), so the entries must stay separate and keep their
  // places, that of an empty text too, whose header no text follows. The type the
  // header states decides the master style its text takes.
  let outline: Array<{
    textType: number;
    text?: {
      rec: PptRecord;
      fields: TextFields | undefined;
      links: TextLinks | undefined;
      style: Uint8Array | undefined;
      special: Uint8Array | undefined;
    };
  }> = [];
  let pendingRef: number | undefined;
  let pendingId = 0;
  const bulletPictures = parseBulletPictures(docData);
  const links = parseHyperlinks(docData);
  const recs = [...records(slwt)];
  const slideIdOf = (rec: PptRecord): number => (rec.data.length >= 16 ? u32(rec.data, 12) : 0);
  const persistIdOf = (rec: PptRecord): number | undefined =>
    rec.data.length >= 4 ? u32(rec.data, 0) : undefined;
  const slideAt = (persistId: number | undefined): PptRecord | undefined => {
    const off = persistId === undefined ? undefined : persist.get(persistId);
    const rec = off === undefined ? undefined : recordAt(stream, off);
    return rec?.type === RT_SLIDE ? rec : undefined;
  };
  const places = new SlidePlaces(
    recs
      .filter((rec) => rec.type === RT_SLIDE_PERSIST_ATOM)
      .filter((rec) => !isHiddenSlide(slideAt(persistIdOf(rec))))
      .map(slideIdOf),
  );
  const outlineProps9 = parseOutlineProps9(docData);
  const masters: MasterContext = {
    persist,
    stream,
    byMasterId: buildMasterIdMap(docData),
    cache: new Map(),
    documentStyles: parseDocumentTextStyles(docData, fonts),
  };

  const deckFurniture = headersFooters(docData, HF_INSTANCE_SLIDES);
  const numbering = readSlideNumbering(docData);

  const flush = (): void => {
    if (pendingRef === undefined) return;
    const slideRec = slideAt(pendingRef);
    if (isHiddenSlide(slideRec)) {
      hidden++;
      outline = [];
      pendingRef = undefined;
      return;
    }
    const isSlide = slideRec !== undefined;
    const scheme = isSlide ? resolveScheme(slideRec.data, masters) : undefined;
    // §2.4.15 — the date, number and footer the slide shows. A slide may state
    // its own; otherwise it takes the deck's, which is the usual case.
    const at = slides.length;
    const number = numbering.first + at + hidden;
    const own = isSlide ? headersFooters(slideRec.data, HF_INSTANCE_PER_SLIDE) : undefined;
    const stated = own ?? deckFurniture;
    const fieldText: SlideFurniture = {
      mask: 0,
      ...stated,
      number,
      ...(now ? { now } : {}),
      ...(languages?.lang !== undefined ? { lang: languages.lang } : {}),
    };
    const env: TextEnv = {
      fieldText,
      ...(scheme ? { scheme } : {}),
      ...(fonts.length > 0 ? { fonts } : {}),
      ...(languages ? { languages } : {}),
      bulletPictures,
      targetOf: (click) => targetOfClick(click, links, places, at),
    };
    const defaults = isSlide ? masterChain(slideRec.data, masters, scheme, fonts) : undefined;
    const boxDefaults = defaults && slideTextBoxDefaults(defaults, masters, scheme);
    const texts = outline.map(({ text, textType }, i) =>
      text
        ? styledParagraphs(
            text.rec,
            text.style,
            levelStyles(defaults, textType),
            env,
            text.special,
            text.fields,
            outlineProps9.get(pendingId)?.get(i),
            text.links,
          )
        : [],
    );
    const flat = texts.flat();
    const content: DrawingContent = isSlide
      ? slideShapes(slideRec.data, img, texts, env, defaults, boxDefaults)
      : { shapes: flat.some(holdsText) ? [{ paragraphs: flat }] : [] };
    // §2.4.24 fMasterBackground: the slide shows the one its MASTER states, and
    // the background shape it keeps of its own is a stale copy — 23884's slides
    // hold a white one under a master that paints them all blue.
    const background = isSlide
      ? (masterBackground(slideRec.data, masters, img) ?? content.background)
      : undefined;
    // The master's decoration goes under everything the slide draws itself.
    const boxesShown = stated !== undefined && !(numbering.notOnTitle && isTitleSlide(slideRec));
    const decoration = isSlide
      ? masterShapes(slideRec.data, masters, img, fieldText, boxesShown, defaults)
      : [];
    // A placeholder that states no anchorText stands its lines where its
    // master's placeholder of the same kind does.
    const anchors = isSlide ? masterPlaceholderAnchors(slideRec.data, masters, img) : undefined;
    const shapes = anchors
      ? content.shapes.map((sh) => {
          if (sh.placeholder !== true || sh.textAnchor !== undefined) return sh;
          const inherited =
            sh.placeholderId === undefined
              ? undefined
              : anchors[isTitlePlaceholder(sh.placeholderId) ? 'title' : 'body'];
          return inherited === undefined ? sh : { ...sh, textAnchor: inherited };
        })
      : content.shapes;
    slides.push({
      shapes: [...decoration, ...shapes],
      ...(background ? { background } : {}),
    });
    outline = [];
    pendingRef = undefined;
  };

  for (let i = 0; i < recs.length; i++) {
    const rec = recs[i]!;
    if (rec.type === RT_SLIDE_PERSIST_ATOM) {
      flush(); // close the previous slide before starting the next
      pendingRef = persistIdOf(rec);
      pendingId = slideIdOf(rec);
    } else if (rec.type === RT_TEXT_HEADER_ATOM) {
      outline.push({ textType: rec.data.length >= 4 ? u32(rec.data, 0) : TEXT_TYPE_OTHER });
    } else if (rec.type === RT_TEXT_CHARS_ATOM || rec.type === RT_TEXT_BYTES_ATOM) {
      const headed = outline.at(-1)?.text === undefined ? outline.pop() : undefined;
      outline.push({
        textType: headed?.textType ?? TEXT_TYPE_OTHER,
        text: {
          rec,
          style: findFollowing(recs, i, RT_STYLE_TEXT_PROP_ATOM),
          special: findFollowing(recs, i, RT_TEXT_SPECIAL_INFO_ATOM),
          fields: fieldsFollowing(recs, i),
          links: linksFollowing(recs, i),
        },
      });
    }
  }
  flush();
  // Which slides are led to is known when all of them are read.
  return { slides: slides.map((slide, i) => ({ ...slide, ...places.bookmarksOf(i) })), hidden };
}

// Recursively gather the text atoms inside a slide container (its drawing's client
// text boxes), in record order, pairing each with the StyleTextPropAtom that
// follows it so runs carry their formatting.
function collectParagraphs(
  d: Uint8Array,
  depth: number,
  defaults?: MasterDefaults,
  env?: TextEnv,
  props9?: Uint8Array,
): Array<PptParagraph> {
  if (depth > MAX_DEPTH) return [];
  const out: Array<PptParagraph> = [];
  const recs = [...records(d)];
  let textType = TEXT_TYPE_OTHER;
  for (let i = 0; i < recs.length; i++) {
    const rec = recs[i]!;
    if (rec.type === RT_TEXT_HEADER_ATOM) {
      textType = rec.data.length >= 4 ? u32(rec.data, 0) : TEXT_TYPE_OTHER;
    } else if (rec.type === RT_TEXT_CHARS_ATOM || rec.type === RT_TEXT_BYTES_ATOM) {
      out.push(
        ...styledParagraphs(
          rec,
          findFollowing(recs, i, RT_STYLE_TEXT_PROP_ATOM),
          levelStyles(defaults, textType),
          env,
          findFollowing(recs, i, RT_TEXT_SPECIAL_INFO_ATOM),
          fieldsFollowing(recs, i),
          props9,
          linksFollowing(recs, i),
        ),
      );
    } else if (rec.isContainer) {
      out.push(...collectParagraphs(rec.data, depth + 1, defaults, env, props9));
    }
  }
  return out;
}

// §2.13.33 TextTypeEnum — a plain text box states no text type, and the style
// PowerPoint gives it is "other". The enum SKIPS 3: it runs 0 title, 1 body,
// 2 notes, then 4 other, 5 centreBody, 6 centreTitle, 7 halfBody, 8 quarterBody.
// 38256.ppt's own master proves the numbering — it carries instances 0, 1, 2, 4,
// 5, 6, 7 and 8, and none for 3.
const TEXT_TYPE_OTHER = 4;

const levelStyles = (
  defaults: MasterDefaults | undefined,
  textType: number,
): ((level: number) => LevelStyle | undefined) | undefined =>
  defaults ? (level) => defaults(textType, level) : undefined;

// The atom of `type` (a StyleTextPropAtom, a TextSpecialInfoAtom) that applies
// to the text atom at index `i`: the first one following it before the next
// text atom / text header begins.
function findFollowing(
  recs: ReadonlyArray<PptRecord>,
  i: number,
  type: number,
): Uint8Array | undefined {
  for (let j = i + 1; j < recs.length; j++) {
    const t = recs[j]!.type;
    if (t === type) return recs[j]!.data;
    if (t === RT_TEXT_CHARS_ATOM || t === RT_TEXT_BYTES_ATOM || t === RT_TEXT_HEADER_ATOM) break;
  }
  return undefined;
}

/** Which characters of a text are fields, by their place in it. */
type TextFields = ReadonlyMap<number, PptField>;

// The fields of the text atom at index `i`: the atoms that follow it before the
// next text begins, each naming the place of its character (§2.2.30 TextPosition).
function fieldsFollowing(recs: ReadonlyArray<PptRecord>, i: number): TextFields | undefined {
  const fields = new Map<number, PptField>();
  for (let j = i + 1; j < recs.length; j++) {
    const { type, data } = recs[j]!;
    if (
      type === RT_TEXT_CHARS_ATOM ||
      type === RT_TEXT_BYTES_ATOM ||
      type === RT_TEXT_HEADER_ATOM
    ) {
      break;
    }
    const shows = FIELD_ATOMS.get(type);
    if (shows === undefined || data.length < 4) continue;
    const format = type === RT_DATE_TIME_MC_ATOM ? data[4] : undefined;
    fields.set(i32(data, 0), { shows, ...(format !== undefined ? { format } : {}) });
  }
  return fields.size > 0 ? fields : undefined;
}

/** The linked words of a text: each link's, from the first character to the one after the last. */
type TextLinks = ReadonlyArray<{
  readonly from: number;
  readonly to: number;
  /** What a click on them does; the mouse over them does nothing here. */
  readonly click?: PptClick;
}>;

/** What a click does: the fields of an InteractiveInfoAtom. */
interface PptClick {
  /** InteractiveInfoActionEnum. */
  readonly action: number;
  /** InteractiveInfoJumpEnum, of a jump. */
  readonly jump: number;
  /** LinkToEnum, of a link. */
  readonly to: number;
  /** The number of a link among the deck's (see `parseHyperlinks`). */
  readonly linkId: number;
}

/** What the InteractiveInfoAtom of a container says, or `undefined` for one that does nothing. */
function clickIn(info: PptRecord): PptClick | undefined {
  const atom = findChild(info.data, (r) => r.type === RT_INTERACTIVE_INFO_ATOM);
  if (!atom || atom.length < 13 || atom[8] === LINK_ACTION_NONE) return undefined;
  return { linkId: u32(atom, 4), action: atom[8]!, jump: atom[10]!, to: atom[12]! };
}

// What a click on a shape does, by its client data, and not what the mouse over it does.
function clickOn(clientData: Uint8Array): PptClick | undefined {
  const info = [...records(clientData)].find(
    (c) => c.type === RT_INTERACTIVE_INFO && c.instance === 0,
  );
  return info && clickIn(info);
}

// …and on a group, which its own shape says, the first in it.
function clickOnGroup(spgrData: Uint8Array): PptClick | undefined {
  const own = findChild(spgrData, (c) => c.type === FBT_SP_CONTAINER);
  const clientData = own && findChild(own, (c) => c.type === FBT_CLIENT_DATA);
  return clientData && clickOn(clientData);
}

// The links of the text atom at index `i`: a container that says what a click
// (or the mouse over it) does, and behind it the atom that says on which words.
// One that does nothing is no link: 23884_defense's, in the text's own look in
// LibreOffice.
function linksFollowing(recs: ReadonlyArray<PptRecord>, i: number): TextLinks | undefined {
  const links: Array<TextLinks[number]> = [];
  let info: PptRecord | undefined;
  for (let j = i + 1; j < recs.length; j++) {
    const rec = recs[j]!;
    const { type, data } = rec;
    if (
      type === RT_TEXT_CHARS_ATOM ||
      type === RT_TEXT_BYTES_ATOM ||
      type === RT_TEXT_HEADER_ATOM
    ) {
      break;
    }
    if (type === RT_INTERACTIVE_INFO) info = rec;
    if (type !== RT_TEXT_INTERACTIVE_INFO_ATOM || data.length < 8 || !info) continue;
    const click = clickIn(info);
    if (!click) continue;
    links.push({
      from: i32(data, 0),
      to: i32(data, 4),
      ...(info.instance === 0 ? { click } : {}),
    });
  }
  return links.length > 0 ? links : undefined;
}

/** A link of the deck's list: a URL, or a slide by its slideId. */
type PptAddress = { readonly url: string } | { readonly slideId: number };

/** [MS-PPT] ExObjListContainer — where the deck's links lead, by their numbers. */
function parseHyperlinks(docData: Uint8Array): Map<number, PptAddress> {
  const out = new Map<number, PptAddress>();
  const list = findChild(docData, (r) => r.type === RT_EXTERNAL_OBJECT_LIST);
  for (const rec of records(list ?? new Uint8Array(0))) {
    if (rec.type !== RT_EXTERNAL_HYPERLINK) continue;
    const id = findChild(rec.data, (r) => r.type === RT_EXTERNAL_HYPERLINK_ATOM);
    const words = (instance: number): string | undefined => {
      const d = findChild(rec.data, (r) => r.type === RT_CSTRING && r.instance === instance);
      return d && d.length > 0 ? decodeUtf16(d) : undefined;
    };
    const [target, location] = [words(LINK_TARGET), words(LINK_LOCATION)];
    if (!id || id.length < 4) continue;
    if (target !== undefined) {
      out.set(u32(id, 0), { url: location === undefined ? target : `${target}#${location}` });
      continue;
    }
    // A slide of the same deck: its slideId, its number and its title, "257,2,Slide 2".
    const slide = /^(\d+),\d+,/.exec(location ?? '');
    if (slide) out.set(u32(id, 0), { slideId: Number(slide[1]) });
  }
  return out;
}

/**
 * Where a click leads.
 *
 * @param click  What it does.
 * @param links  The deck's links.
 * @param places Its slides, by their slideIds.
 * @param from   The place of the slide the click is on, the first 0.
 * @returns The URL or the slide, or `undefined` for a click that leads nowhere in a
 *          document: a macro, a program, a sound, the end of the show.
 */
function targetOfClick(
  click: PptClick,
  links: ReadonlyMap<number, PptAddress>,
  places: SlidePlaces<number>,
  from: number,
): LinkTarget | undefined {
  const { action, to } = click;
  if (action !== LINK_ACTION_JUMP && action !== LINK_ACTION_LINK) return undefined;
  const jump = SLIDE_JUMPS[action === LINK_ACTION_JUMP ? click.jump - 1 : to];
  if (jump) return places.jump(jump, from);
  if (action !== LINK_ACTION_LINK || (to !== LINK_TO_SLIDE && to !== LINK_TO_URL)) return undefined;
  // LibreOffice writes the way to a slide as a URL's, with no address.
  const address = links.get(click.linkId);
  if (!address) return undefined;
  if ('slideId' in address) return places.to(address.slideId);
  return to === LINK_TO_URL ? { href: address.url } : undefined;
}

// What a field shows on a slide, or `undefined` for a date that is not known.
// PowerPoint keeps a "*" in its place, no result; a slide has no header (§2.9.48).
function fieldResult(field: PptField, shown: SlideFurniture): string | undefined {
  switch (field.shows) {
    case 'slideNumber':
      return String(shown.number);
    case 'date':
      return slideDate(shown, field.lang);
    case 'footer':
      return shown.footer ?? '';
    case 'today':
      return dayText(shown, field.format, field.lang);
    case 'header':
      return '';
  }
}

/** §2.4.15.2 — the date a deck shows on its slides: its own words, or the day's. */
function slideDate(shown: SlideFurniture, lang?: string): string | undefined {
  if ((shown.mask & HF_HAS_USER_DATE) !== 0) return shown.userDate ?? '';
  return (shown.mask & HF_HAS_TODAY_DATE) !== 0 ? dayText(shown, shown.dateFormat, lang) : '';
}

/**
 * The day the deck is opened, as its text tells it. That day is not in the file:
 * it is the caller's `now` or nothing, or the same deck would come out different
 * every time. Nor is it told in a language whose formats are not known.
 */
function dayText(
  { now, lang: deckLang }: SlideFurniture,
  format: number | undefined,
  lang: string | undefined = deckLang,
): string | undefined {
  const code = format === undefined ? undefined : US_DATES[format];
  if (now === undefined || code === undefined || lang !== 'en-US') return undefined;
  const midnight = excelSerialFromUtcParts(
    now.getUTCFullYear(),
    now.getUTCMonth(),
    now.getUTCDate(),
    false,
  );
  const seconds = now.getUTCHours() * 3600 + now.getUTCMinutes() * 60 + now.getUTCSeconds();
  return applyNumberFormat(String(midnight + seconds / 86400), 164, new Map([[164, code]]));
}

// A text atom (+ its optional StyleTextPropAtom and TextSpecialInfoAtom, and the
// fields in it) → formatted paragraphs.
function styledParagraphs(
  textRec: PptRecord,
  styleData: Uint8Array | undefined,
  defaults?: (level: number) => LevelStyle | undefined,
  env?: TextEnv,
  specialData?: Uint8Array,
  fields?: TextFields,
  props9?: Uint8Array,
  links?: TextLinks,
): Array<PptParagraph> {
  const text =
    textRec.type === RT_TEXT_CHARS_ATOM ? decodeUtf16(textRec.data) : decodeCp1252(textRec.data);
  const langs =
    specialData !== undefined || env?.languages !== undefined
      ? eastAsianLangs(specialData, text.length + 1, env?.languages)
      : undefined;
  const told =
    fields &&
    new Map(
      [...fields].map(([at, field]) => {
        const lang = languageAt(specialData, at) ?? env?.languages?.lang;
        return [at, { ...field, ...(lang !== undefined ? { lang } : {}) }];
      }),
    );
  return buildStyledParagraphs(text, styleData, defaults, env, langs, told, props9, links);
}

/** The language a text's TextSpecialInfoAtom states for the character at `at`. */
function languageAt(d: Uint8Array | undefined, at: number): string | undefined {
  let o = 0;
  let end = 0;
  while (d !== undefined && o + 8 <= d.length) {
    const count = u32(d, o);
    const si = readTextLanguages(d, o + 4);
    o = si.end;
    end += count;
    if (at < end) return si.lang;
    if (count === 0) break;
  }
  return undefined;
}

// MS-PPT TextSpecialInfoAtom: runs of TextSIRun, each a character count and a
// TextSIException whose mask says which fields follow, in this order: spellInfo
// (fSpell 0x1), lang (fLang 0x2), altLang (fAltLang 0x4), bidi (fBidi 0x40),
// the pp10 word (fPp10ext 0x20), smartTags (fSmartTag 0x200, a count and that
// many 4-byte indices). Its lang and altLang are a pptx run's `@lang` and
// `@altLang`: LibreOffice saves `zh-CN` as 0x0804, `ja-JP` 0x0411, `ko-KR`
// 0x0412. → per character, the East Asian language of the two, `lang` first,
// and `lang` itself when neither is (as `drawingEastAsianLang` reads a pptx).
// A run that states no lang or altLang takes the deck's, its
// TextSpecialInfoDefaultAtom's (`languages`), and so does text past the last
// run or with no atom of its own: MS-PPT 2.9.75 TextSpecialInfoDefaultAtom
// states the language of text that states none.
function eastAsianLangs(
  d: Uint8Array | undefined,
  length: number,
  languages?: TextLanguages,
): Array<string | undefined> {
  const out: Array<string | undefined> = [];
  let o = 0;
  while (d !== undefined && o + 8 <= d.length && out.length < length) {
    const count = u32(d, o);
    const si = readTextLanguages(d, o + 4);
    o = si.end;
    const tag = eastAsianOf(si.lang ?? languages?.lang, si.altLang ?? languages?.altLang);
    for (let k = 0; k < count && out.length < length; k++) out.push(tag);
    if (count === 0) break;
  }
  const rest = languages ? eastAsianOf(languages.lang, languages.altLang) : undefined;
  if (rest !== undefined) while (out.length < length) out.push(rest);
  return out;
}

/** The languages a TextSIException states: its `lang` and its `altLang`. */
interface TextLanguages {
  readonly lang?: string;
  readonly altLang?: string;
}

// One TextSIException from `o`: the mask, then its fields in that order.
function readTextLanguages(d: Uint8Array, o: number): TextLanguages & { end: number } {
  const mask = o + 4 <= d.length ? u32(d, o) : 0;
  o += 4;
  if ((mask & 0x1) !== 0) o += 2;
  const lang = (mask & 0x2) !== 0 && o + 2 <= d.length ? lcidTag(u16(d, o)) : undefined;
  if ((mask & 0x2) !== 0) o += 2;
  const altLang = (mask & 0x4) !== 0 && o + 2 <= d.length ? lcidTag(u16(d, o)) : undefined;
  if ((mask & 0x4) !== 0) o += 2;
  if ((mask & 0x40) !== 0) o += 2;
  if ((mask & 0x20) !== 0) o += 4;
  if ((mask & 0x200) !== 0) o += 4 + (o + 4 <= d.length ? u32(d, o) * 4 : 0);
  return {
    ...(lang !== undefined ? { lang } : {}),
    ...(altLang !== undefined ? { altLang } : {}),
    end: o,
  };
}

// The East Asian language of the two, `lang` first, else `lang`.
function eastAsianOf(lang: string | undefined, altLang: string | undefined): string | undefined {
  if (lang !== undefined && hanFaceOfLang(lang) !== undefined) return lang;
  if (altLang !== undefined && hanFaceOfLang(altLang) !== undefined) return altLang;
  return lang;
}

// MS-PPT 2.9.75 — the deck's TextSpecialInfoDefaultAtom, in its
// DocumentTextInfoContainer: the languages of text that states none.
function deckLanguages(docData: Uint8Array): TextLanguages | undefined {
  const env = findDescendantContainer(docData, RT_ENVIRONMENT, 0);
  const atom = env
    ? findChild(env, (r) => r.type === RT_TEXT_SPECIAL_INFO_DEFAULT_ATOM)
    : undefined;
  if (!atom || atom.length < 4) return undefined;
  const { end: _end, ...languages } = readTextLanguages(atom, 0);
  return languages.lang !== undefined || languages.altLang !== undefined ? languages : undefined;
}

// Last-resort slide discovery: every RT_Slide container in the stream, in stream
// order (usually slide order), with its inline text and images. Used when the
// persist / document structure cannot be resolved.
function slidesByScan(stream: Uint8Array, img: ImageContext): Array<PptSlide> {
  const slides: Array<PptSlide> = [];
  collectSlides(stream, slides, img, 0);
  return slides;
}

function collectSlides(
  d: Uint8Array,
  out: Array<PptSlide>,
  img: ImageContext,
  depth: number,
): void {
  if (depth > MAX_DEPTH) return;
  for (const rec of records(d)) {
    if (rec.type === RT_SLIDE) {
      const scheme = resolveScheme(rec.data);
      const fieldText = { mask: 0, number: out.length + 1 };
      const content = slideShapes(rec.data, img, [], { fieldText, ...(scheme ? { scheme } : {}) });
      out.push({
        shapes: content.shapes,
        ...(content.background ? { background: content.background } : {}),
      });
    } else if (rec.isContainer) collectSlides(rec.data, out, img, depth + 1);
  }
}

// The first matching top-level child of a container's data.
function findChild(d: Uint8Array, pred: (r: PptRecord) => boolean): Uint8Array | undefined {
  for (const rec of records(d)) if (pred(rec)) return rec.data;
  return undefined;
}

// Find the DocumentContainer by scanning top-level records — the fallback when the
// Current User → persist path does not resolve it.
function findDocument(stream: Uint8Array): PptRecord | undefined {
  for (const rec of records(stream)) if (rec.type === RT_DOCUMENT) return rec;
  return undefined;
}

// The offset of the last top-level UserEditAtom — the most recent edit, used when
// the Current User stream is missing or points out of range.
function findLastUserEdit(stream: Uint8Array): number {
  let off = 0;
  let last = 0;
  while (off + 8 <= stream.length) {
    const rec = recordAt(stream, off);
    if (!rec) break;
    if (rec.type === RT_USER_EDIT_ATOM) last = off;
    const consumed = 8 + rec.data.length;
    if (consumed <= 0) break;
    off += consumed;
  }
  return last;
}

// DocumentAtom.slideSize (§2.4.2) → the page size in points. slideSize is a
// PointStruct (x, y as i32) in master units (576 per inch); 1 inch = 72 points, so
// points = units / 8. Out-of-range values fall back to the caller's default.
const MASTER_UNITS_PER_INCH = 576;
const POINTS_PER_INCH = 72;
function readSlideSize(
  docData: Uint8Array,
): { slideWidthPt: number; slideHeightPt: number } | undefined {
  const atom = findChild(docData, (r) => r.type === RT_DOCUMENT_ATOM);
  if (!atom || atom.length < 8) return undefined;
  const cx = i32(atom, 0);
  const cy = i32(atom, 4);
  const toPt = (u: number): number => (u / MASTER_UNITS_PER_INCH) * POINTS_PER_INCH;
  const w = toPt(cx);
  const h = toPt(cy);
  // Sanity-bound to a plausible slide (3"–60") so a misread size can't distort the
  // page; the reader defaults to a standard 10"×7.5" deck otherwise.
  if (w < 216 || w > 4320 || h < 216 || h > 4320) return undefined;
  return { slideWidthPt: w, slideHeightPt: h };
}

// §2.4.2 DocumentAtom — the number the first slide has, and whether the date, the
// number and the footer stay off the title slide.
function readSlideNumbering(docData: Uint8Array): { first: number; notOnTitle: boolean } {
  const atom = findChild(docData, (r) => r.type === RT_DOCUMENT_ATOM);
  if (!atom || atom.length < 38) return { first: 1, notOnTitle: false };
  return { first: u16(atom, 32), notOnTitle: atom[37] !== 0 };
}

// §2.6.6 SlideShowSlideInfoAtom: a slide the show passes over, as `p:sld @show="0"` says it.
function isHiddenSlide(slide: PptRecord | undefined): boolean {
  const atom = slide && findChild(slide.data, (r) => r.type === RT_SLIDE_SHOW_INFO_ATOM);
  return atom !== undefined && atom.length >= 12 && (u16(atom, 10) & SHOW_HIDDEN) !== 0;
}

// §2.5.10 SlideAtom — whether a slide has the title slide's layout (§2.13.25).
function isTitleSlide(slide: PptRecord | undefined): boolean {
  const atom = slide && findChild(slide.data, (r) => r.type === RT_SLIDE_ATOM);
  return atom !== undefined && atom.length >= 4 && u32(atom, 0) === SL_TITLE_SLIDE;
}

// === Shapes: placement + pictures (PPT-3..4) =================================

// The picture store: the DrawingGroupContainer's OfficeArtBStoreContainer holds
// one OfficeArtFBSE per stored image; each FBSE's foDelay is the byte offset into
// the Pictures stream of that image's OfficeArtBlip. A slide shape's 1-based `pib`
// indexes this array.
function parseFbseStore(docData: Uint8Array): Array<number> {
  const group = findChild(docData, (r) => r.type === RT_DRAWING_GROUP);
  if (!group) return [];
  const store = findDescendantContainer(group, FBT_BSTORE_CONTAINER, 0);
  if (!store) return [];
  const foDelays: Array<number> = [];
  for (const r of records(store)) {
    if (r.type === FBT_BSE) {
      foDelays.push(
        r.data.length >= FBSE_FODELAY_OFFSET + 4 ? u32(r.data, FBSE_FODELAY_OFFSET) : 0,
      );
    }
  }
  return foDelays;
}

// Depth-first search for the first container of `type` (the Escher tree nests an
// OfficeArtDggContainer inside the DrawingGroup; the BStoreContainer is within it).
function findDescendantContainer(
  d: Uint8Array,
  type: number,
  depth: number,
): Uint8Array | undefined {
  if (depth > MAX_DEPTH) return undefined;
  for (const r of records(d)) {
    if (r.type === type) return r.data;
    if (r.isContainer) {
      const found = findDescendantContainer(r.data, type, depth + 1);
      if (found) return found;
    }
  }
  return undefined;
}

// Every drawing shape in a slide → a PptShape: its client-anchor rectangle (when
// present), the text in its client text box, and the picture its `pib` references.
// Top-level shapes carry an OfficeArtClientAnchor (0xF010); the recursion descends
// the group/drawing containers but a grouped shape's group-relative ChildAnchor is
// left unpositioned (it falls back to reading-order flow). The text of a shape
// that is not a placeholder takes `boxDefaults` where it is given — a slide's —
// and `defaults` otherwise, as a master's own text does.
function collectShapes(
  slideData: Uint8Array,
  img: ImageContext,
  env: TextEnv,
  outline: ReadonlyArray<ReadonlyArray<PptParagraph>> = [],
  defaults?: MasterDefaults,
  boxDefaults?: MasterDefaults,
): DrawingContent {
  const out: DrawingContent = { shapes: [] };
  collectShapeContainers(slideData, img, out, 0, env, outline, defaults, undefined, boxDefaults);
  return out;
}

/** What one drawing container holds: its shapes, and the slide's background. */
interface DrawingContent {
  shapes: Array<PptShape>;
  background?: PptBackground;
}

function collectShapeContainers(
  d: Uint8Array,
  img: ImageContext,
  out: DrawingContent,
  depth: number,
  env: TextEnv,
  outline: ReadonlyArray<ReadonlyArray<PptParagraph>>,
  defaults?: MasterDefaults,
  group?: ArtGroup,
  boxDefaults?: MasterDefaults,
  // Where a click on a member without a link of its own leads: the group's link.
  groupLink?: LinkTarget,
): void {
  const scheme = env.scheme;
  if (depth > MAX_DEPTH) return;
  for (const r of records(d)) {
    // What its author has hidden is not on the slide, a group with all it holds.
    if (isHiddenContainer(r)) continue;
    if (r.type === FBT_SPGR_CONTAINER) {
      // A grouped shape has no anchor of its own — the GROUP does, and the
      // child's rectangle is in the group's coordinate space. A `.ppt` table IS
      // a group of cell rectangles, so without this the five cells of 119877's
      // tables were five un-anchored words in the corner.
      const click = clickOnGroup(r.data);
      collectShapeContainers(
        r.data,
        img,
        out,
        depth + 1,
        env,
        outline,
        defaults,
        groupFrame(r.data, group) ?? group,
        boxDefaults,
        click ? env.targetOf?.(click) : groupLink,
      );
      continue;
    }
    if (r.type === FBT_SP_CONTAINER) {
      let rectPt: PptRect | undefined;
      let paragraphs: Array<PptParagraph> | undefined;
      let textbox: Uint8Array | undefined;
      let props9: Uint8Array | undefined;
      let pib: number | undefined;
      let shapeType = 0;
      let fspFlags = 0;
      let fillColorHex: string | undefined;
      let backColorHex: string | undefined;
      let fillAlpha: number | undefined;
      let line: OfficeArtLine | undefined;
      let gradient: PptAutoShape['gradient'];
      let geometry: PptCustomGeometry | undefined;
      let adjust: PptAutoShape['adjust'];
      let fillType: number | undefined;
      let fillBlip: number | undefined;
      let inlineFill: Uint8Array | undefined;
      let inlinePic: Uint8Array | undefined;
      let tileSizePt: PptAutoShape['tileSizePt'];
      let gtext: PptParagraph | undefined;
      let placeholder = false;
      let placeholderId: number | undefined;
      let crop: ImageCrop | undefined;
      let tints: PictureLook = {};
      let pictureTransparentHex: string | undefined;
      let rotation: number | undefined;
      let textInsetsPt: PptShape['textInsetsPt'];
      let noWrap = false;
      let textAnchor: number | undefined;
      let textTurns = 0;
      let runsDown = false;
      let link = groupLink;
      for (const child of shapeRecords(r.data)) {
        if (child.type === FBT_FSP) {
          shapeType = child.instance;
          fspFlags = child.data.length >= 8 ? u32(child.data, 4) : 0;
        } else if (child.type === FBT_CLIENT_ANCHOR) rectPt = parseAnchor(child.data);
        else if (child.type === FBT_CHILD_ANCHOR && group) rectPt = memberRect(child.data, group);
        else if (child.type === FBT_CLIENT_DATA) {
          const ph = findChild(child.data, (c) => c.type === RT_PLACEHOLDER_ATOM);
          placeholder = ph !== undefined;
          placeholderId = ph !== undefined && ph.length > 4 ? ph[4] : undefined;
          props9 = findChild(pp9Records(child.data), (c) => c.type === RT_STYLE_TEXT_PROP9_ATOM);
          const click = clickOn(child.data);
          if (click) link = env.targetOf?.(click);
        } else if (child.type === FBT_CLIENT_TEXTBOX) textbox = child.data;
        else if (child.type === FBT_OPT) {
          pib = optProperty(child.data, child.instance, PROP_PIB);
          rotation = optProperty(child.data, child.instance, PROP_ROTATION);
          textInsetsPt = readTextInsets(child.data, child.instance);
          // A table of this age is a grid of single-line boxes, each sized to
          // its words and told not to wrap: 37625's "London (1990)" is a 16 pt
          // label in a box a point narrower than Arial sets it, and wrapped it
          // broke in two where PowerPoint keeps it on its line.
          noWrap = optProperty(child.data, child.instance, PROP_WRAP_TEXT) === WRAP_TEXT_NONE;
          textAnchor = optProperty(child.data, child.instance, PROP_ANCHOR_TEXT);
          runsDown = TEXT_FLOWS_DOWN.includes(
            optProperty(child.data, child.instance, PROP_TEXT_FLOW),
          );
          textTurns =
            ((optProperty(child.data, child.instance, PROP_FONT_TURN) ?? 0) + (runsDown ? 1 : 0)) %
            4;
          // A shape states a fill colour whether or not it is filled, and a line
          // colour whether or not it is drawn — 37625's chart states a red fill
          // on the outline every reader leaves hollow. The boolean set decides.
          const props = shapeProperties(child.data, child.instance, scheme);
          const background = (fspFlags & FSP_FLAG_BACKGROUND) !== 0;
          const isFilled = shapeType !== PICTURE_FRAME && isFilledByDefault(shapeType);
          fillColorHex = props.on(PROP_FILL_BOOLS, FILL_F_FILLED, isFilled)
            ? props.color(PROP_FILL_COLOR, background ? undefined : DEFAULT_FILL_HEX)
            : undefined;
          fillAlpha = readFillAlpha(props.get);
          line = shapeLine(props, shapeType);
          geometry =
            readFreeformGeometry(child.data, child.instance) ??
            binaryArc(shapeType, { data: child.data, count: child.instance });
          adjust = statedAdjust((i) => props.get(PROP_ADJUST_VALUE + i));
          fillType = optProperty(child.data, child.instance, PROP_FILL_TYPE);
          fillBlip = optProperty(child.data, child.instance, PROP_FILL_BLIP);
          // §2.3.7.4 — the OTHER colour: the far end of a shade, and the
          // background a pattern's clear bits show through to. White by default.
          backColorHex = props.color(PROP_FILL_BACK_COLOR, undefined);
          gradient =
            fillColorHex !== undefined
              ? readShade(props.get, shapeType, fillColorHex, backColorHex ?? DEFAULT_FILL_HEX)
              : undefined;
          tileSizePt = parseTileSize(child.data, child.instance);
          // …and WordArt in the colour it states alone: its outline is not drawn, and
          // white words without one are lost on a white slide.
          gtext = parseWordArt(
            child.data,
            child.instance,
            props.get(PROP_FILL_COLOR) !== undefined ? fillColorHex : undefined,
          );
          // A blip property may name a store entry OR carry the picture itself
          // as its complex data. 119877 has no Pictures stream at all: every
          // one of its table cells holds its own 73 KB blip inline.
          inlineFill = optComplex(child.data, child.instance, PROP_FILL_BLIP);
          inlinePic = optComplex(child.data, child.instance, PROP_PIB);
          // §2.3.23 — what the shape shows OF its picture, and the colour it
          // shows the picture without. Clip art of this age is a rectangle of
          // ground with the drawing somewhere inside it: 23884's globe is a
          // ninth of its own file and its satellite sits on a red field, and
          // taken whole they came out a white square and a red block.
          crop = pictureCrop(props.get);
          tints = pictureTints(props.get, true);
          const transparent = optProperty(child.data, child.instance, PROP_PICTURE_TRANSPARENT);
          pictureTransparentHex =
            transparent !== undefined && transparent !== PICTURE_TRANSPARENT_NONE
              ? optColor(child.data, child.instance, PROP_PICTURE_TRANSPARENT, scheme)
              : undefined;
        }
      }
      // Read once the client data has said whether this is a placeholder.
      if (textbox) {
        const styles = placeholder ? defaults : (boxDefaults ?? defaults);
        paragraphs = clientTextboxParagraphs(textbox, outline, styles, env, props9);
      }
      const blip = (index: number | undefined): PptImage | undefined => {
        if (index === undefined || index < 1 || index > img.foDelays.length) return undefined;
        const bytes = readBlipBytes(img.pictures, img.foDelays[index - 1]!);
        return bytes ? { bytes } : undefined;
      };
      // MSOFILLTYPE 2 is the same picture, repeated at its own size instead of
      // stretched; 119877's second slide is the tiled twin of its first.
      // MSOFILLTYPE 1 is a PATTERN, which is also a repeated picture — an 8×8
      // monochrome bitmap whose set bits take `fillColor` and whose clear bits
      // take `fillBackColor`.
      const pattern =
        fillType === 1
          ? patternFill(blip(fillBlip) ?? inlineBlip(inlineFill), fillColorHex, backColorHex)
          : undefined;
      const tiled = fillType === 2 || pattern !== undefined;
      const fillImage =
        pattern ??
        (fillType === 2 || fillType === 3 ? (blip(fillBlip) ?? inlineBlip(inlineFill)) : undefined);
      if (pattern) tileSizePt = PATTERN_TILE_PT;
      if ((fspFlags & FSP_FLAG_BACKGROUND) !== 0) {
        const bg = slideBackground(fillColorHex, gradient, fillType, fillImage, tiled);
        if (bg && !out.background) out.background = bg;
        continue;
      }
      const picture = blip(pib) ?? inlineBlip(inlinePic);
      const image: PptImage | undefined = picture
        ? {
            ...picture,
            ...(crop ? { crop } : {}),
            tints,
            ...(pictureTransparentHex !== undefined
              ? { transparentHex: pictureTransparentHex }
              : {}),
          }
        : undefined;
      const textParas =
        (gtext ?? (paragraphs?.some(holdsText) === true ? paragraphs : undefined))
          ? gtext
            ? [gtext]
            : paragraphs
          : undefined;
      const own = artTransform(rotation, fspFlags);
      const placed = rectPt && group ? inTurnedGroup(rectPt, own, group) : undefined;
      if (placed) rectPt = placed.rect;
      const { flipH = false, flipV = false, rotation60k = 0 } = placed?.transform ?? own;
      const rotationDeg = rotation60k / 60000;
      // A decorative autoshape: an anchored shape with a preset type (or its own
      // freeform geometry — PPT-7), a literal fill or line colour, and no
      // text/picture — and not a group / patriarch / background shape.
      const decorative =
        (fspFlags & (FSP_FLAG_GROUP | FSP_FLAG_PATRIARCH | FSP_FLAG_BACKGROUND)) === 0;
      // A picture FILL is not a picture shape: it paints the shape's own box,
      // and the shape may carry text over it.
      const autoShape =
        !gtext &&
        rectPt &&
        (shapeType > 0 || geometry) &&
        decorative &&
        (fillColorHex || line || fillImage)
          ? {
              shapeType,
              ...(fillColorHex ? { fillColorHex } : {}),
              ...(fillAlpha !== undefined ? { fillAlpha } : {}),
              ...(line ? { line } : {}),
              ...(gradient ? { gradient } : {}),
              ...(fillImage ? { image: fillImage } : {}),
              ...(fillImage && tiled ? { imageTiled: true } : {}),
              ...(fillImage && tiled && tileSizePt ? { tileSizePt } : {}),
              ...(geometry ? { geometry } : {}),
              ...(adjust?.length ? { adjust } : {}),
              ...(flipH ? { flipH } : {}),
              ...(flipV ? { flipV } : {}),
              ...(rotationDeg !== 0 ? { rotationDeg } : {}),
            }
          : undefined;
      // A furniture placeholder is kept even with nothing in it: its words are
      // the DECK's (§2.4.15) and are filled in against the master, so a box
      // dropped here for being empty is a footer that never appears. It draws
      // nothing until it is filled.
      const furnitureBox =
        placeholderId === PLACEHOLDER_DATE ||
        placeholderId === PLACEHOLDER_SLIDE_NUMBER ||
        placeholderId === PLACEHOLDER_FOOTER;
      if (textParas || image || autoShape || furnitureBox) {
        out.shapes.push({
          ...(rectPt ? { rectPt } : {}),
          ...(gtext ? { wordArt: true } : {}),
          ...(placeholder ? { placeholder: true } : {}),
          ...(placeholderId !== undefined ? { placeholderId } : {}),
          ...(textInsetsPt ? { textInsetsPt } : {}),
          ...(noWrap ? { noWrap: true } : {}),
          ...(textAnchor !== undefined ? { textAnchor } : {}),
          ...(textTurns === 1 || textTurns === 2 || textTurns === 3 ? { textTurns } : {}),
          ...(runsDown ? { runsDown } : {}),
          ...(rotationDeg !== 0 ? { rotationDeg } : {}),
          ...(flipH ? { flipH } : {}),
          ...(flipV ? { flipV } : {}),
          ...(textParas ? { paragraphs: textParas } : {}),
          ...(image ? { image } : {}),
          ...(autoShape ? { autoShape } : {}),
          ...(link ? { link } : {}),
        });
      }
    } else if (r.isContainer) {
      collectShapeContainers(
        r.data,
        img,
        out,
        depth + 1,
        env,
        outline,
        defaults,
        group,
        boxDefaults,
        groupLink,
      );
    }
  }
}

// The insets a shape's property table states, in points; none when it states
// none. Unread, every box took the default tenth of an inch at its sides, and a
// box its author had set with less ran its words onto lines PowerPoint fits.
function readTextInsets(data: Uint8Array, count: number): PptShape['textInsetsPt'] {
  const side = (id: number): number | undefined => {
    const emu = optProperty(data, count, id);
    return emu === undefined ? undefined : (emu | 0) / 12700;
  };
  const [left, top, right, bottom] = [
    side(PROP_TEXT_LEFT),
    side(PROP_TEXT_TOP),
    side(PROP_TEXT_RIGHT),
    side(PROP_TEXT_BOTTOM),
  ];
  if (left === undefined && top === undefined && right === undefined && bottom === undefined) {
    return undefined;
  }
  return {
    ...(left !== undefined ? { left } : {}),
    ...(top !== undefined ? { top } : {}),
    ...(right !== undefined ? { right } : {}),
    ...(bottom !== undefined ? { bottom } : {}),
  };
}

/**
 * One indent level of a master's text style: what a run that states nothing
 * inherits. A `.ppt` title is 44pt because its MASTER says so — the slide's own
 * StyleTextPropAtom usually states no size at all.
 */
type LevelStyle = CharProps & ParaProps;
/** A master's defaults, by text type (TextHeaderAtom) and indent level. */
type MasterDefaults = (textType: number, level: number) => LevelStyle | undefined;

// §2.9.30 FontCollectionContainer — the deck's typefaces, by the index a run's
// `fontRef` names. Every `.ppt` used to render in the reader's default face,
// which measures nothing like the Times a deck asks for: 23884's body text ran
// off the bottom of every slide it was laid on.
function parseFontCollection(docData: Uint8Array): Array<string> {
  const out: Array<string> = [];
  // The collection lives inside the DocumentTextInfo (RT_Environment), not at
  // the top of the document container.
  const coll = findDescendantContainer(docData, RT_FONT_COLLECTION, 0);
  if (!coll) return out;
  let ordinal = 0;
  for (const rec of records(coll)) {
    if (rec.type !== RT_FONT_ENTITY_ATOM || rec.data.length < 2) continue;
    const index = rec.instance > 0 || ordinal === 0 ? rec.instance : ordinal;
    // lfFaceName: 32 UTF-16 code units, NUL-terminated.
    let name = '';
    for (let i = 0; i < 32 && i * 2 + 1 < rec.data.length; i++) {
      const cu = u16(rec.data, i * 2);
      if (cu === 0) break;
      name += String.fromCharCode(cu);
    }
    out[index] = name;
    ordinal++;
  }
  return out;
}

// §2.9.35 TextMasterStyleAtom — one per text type (the recInstance), holding a
/**
 * §2.9.3 — the DECK's own text styles, from the document's text info.
 *
 * A master states the styles its placeholders take; the style a TEXT BOX drawn
 * on a slide takes — `Tx_TYPE_OTHER` — is stated once for the whole document
 * and lives here instead. 38256.ppt's four captions are all of that kind, and
 * without it they were set in the outline's 32pt Arial rather than the sizes
 * and faces they were typed in.
 *
 * @param docData The DocumentContainer's body.
 * @param fonts   The deck's typefaces, by the index a run names.
 * @returns The level styles, by text type — in practice the one for `other`.
 */
function parseDocumentTextStyles(
  docData: Uint8Array,
  fonts: ReadonlyArray<string> | undefined,
): Map<number, Array<LevelStyle>> {
  const env = findDescendantContainer(docData, RT_ENVIRONMENT, 0);
  return env ? parseMasterTextStyles(env, fonts) : new Map();
}

// TextPFException + TextCFException per indent level. The later types prefix each
// level with its own 2-byte index; producers disagree on where that starts, so
// both readings are tried and the one that lands on the record's end wins.
function parseMasterTextStyles(
  masterData: Uint8Array,
  fonts: ReadonlyArray<string> | undefined,
): Map<number, Array<LevelStyle>> {
  const out = new Map<number, Array<LevelStyle>>();
  for (const rec of records(masterData)) {
    if (rec.type !== RT_TEXT_MASTER_STYLE_ATOM || rec.data.length < 2) continue;
    const levels = Math.min(u16(rec.data, 0), 5);
    // The variants beyond `other` prefix each level with its own index; a parse
    // that does not end on the record's last byte read the wrong one, so the
    // other reading gets its turn before either is believed.
    const first = readMasterLevels(
      rec.data,
      rec.instance,
      levels,
      rec.instance >= 4 ? 2 : 0,
      fonts,
    );
    const exact = (r: { styles: Array<LevelStyle>; off: number }): boolean =>
      r.styles.length === levels && r.off === rec.data.length;
    let best = first;
    if (!exact(first)) {
      const other = readMasterLevels(
        rec.data,
        rec.instance,
        levels,
        rec.instance >= 4 ? 0 : 2,
        fonts,
      );
      if (exact(other)) best = other;
    }
    if (best.styles.length > 0) out.set(rec.instance, best.styles);
  }
  // [MS-PPT] TextMasterStyle9Atom — the bullets PowerPoint 2000 added to them. A
  // level takes nothing from the one above it: 37625's body names its picture in
  // its first alone, and the others show the characters they name.
  for (const rec of records(pp9Records(masterData))) {
    if (rec.type !== RT_TEXT_MASTER_STYLE9_ATOM || rec.data.length < 2) continue;
    const levels = Math.min(u16(rec.data, 0), 5);
    const styles = [...(out.get(rec.instance) ?? [])];
    let off = 2;
    for (let i = 0; i < levels && off + 8 <= rec.data.length; i++) {
      const { end, ...props } = readTextProps9(rec.data, off);
      off = end;
      if (i <= styles.length) styles[i] = { ...styles[i], ...props };
    }
    out.set(rec.instance, styles);
  }
  return out;
}

/** The records PowerPoint 2000 added to a container, none where it holds none. */
function pp9Records(container: Uint8Array): Uint8Array {
  const tags = findChild(container, (r) => r.type === RT_PROG_TAGS);
  if (tags) {
    for (const tag of records(tags)) {
      if (tag.type !== RT_PROG_BINARY_TAG) continue;
      const name = findChild(tag.data, (r) => r.type === RT_CSTRING);
      const blob = findChild(tag.data, (r) => r.type === RT_BINARY_TAG_DATA_BLOB);
      if (name && blob && decodeUtf16(name) === PP9_TAG) return blob;
    }
  }
  return new Uint8Array(0);
}

/** The document's, which are a list deeper. */
const documentPp9 = (docData: Uint8Array): Uint8Array =>
  pp9Records(findChild(docData, (r) => r.type === RT_DOC_INFO_LIST) ?? new Uint8Array(0));

/** What PowerPoint 2000 states of a paragraph's bullet, past what a TextPFException does. */
interface ParaProps9 {
  /** Its picture's place in the BlipCollection9Container; `null` says it has none. */
  bulletPictureRef?: number | null;
  /** Its lines are numbered automatically (fBulletHasAutoNumber). */
  numbered?: boolean;
  /** …so (bulletAutoNumberScheme). */
  numbering?: AutoNumbering;
}

/**
 * [MS-PPT] TextPFException9 and the TextCFException9 after it: the mask, with the
 * bits of TextPFException's, and its three fields in the order the file has them.
 */
function readTextProps9(d: Uint8Array, at: number): ParaProps9 & { end: number } {
  const mask = u32(d, at);
  let off = at + 4;
  const props: ParaProps9 = {};
  if ((mask & 0x00800000) !== 0) {
    const ref = off + 2 <= d.length ? u16(d, off) : NO_BLIP;
    props.bulletPictureRef = ref === NO_BLIP ? null : ref;
    off += 2;
  }
  if ((mask & 0x02000000) !== 0) {
    props.numbered = off + 2 <= d.length && u16(d, off) !== 0;
    off += 2;
  }
  if ((mask & 0x01000000) !== 0) {
    if (off + 4 <= d.length) {
      const scheme = SCHEMES_BY_NUMBER[u16(d, off)] ?? DEFAULT_SCHEME;
      props.numbering = { scheme, startAt: u16(d, off + 2) };
    }
    off += 4;
  }
  const cfMask = off + 4 <= d.length ? u32(d, off) : 0;
  off += 4;
  if ((cfMask & 0x00100000) !== 0) off += 4; // pp10ext
  return { ...props, end: off };
}

/** [MS-PPT] BlipRef: no picture. */
const NO_BLIP = 0xffff;

/** [MS-PPT] BlipCollection9Container — the pictures of the deck's bullets, by their place in it. */
function parseBulletPictures(docData: Uint8Array): Map<number, PptImage> {
  const out = new Map<number, PptImage>();
  const pictures = findChild(documentPp9(docData), (r) => r.type === RT_BLIP_COLLECTION9);
  for (const rec of records(pictures ?? new Uint8Array(0))) {
    // Its kind and an unused byte stand before the picture's own record.
    const image = rec.type === RT_BLIP_ENTITY9_ATOM ? inlineBlip(rec.data.subarray(2)) : undefined;
    if (image) out.set(rec.instance, image);
  }
  return out;
}

/**
 * [MS-PPT] OutlineTextProps9Container — the StyleTextProp9Atoms of the texts the
 * slide list holds, by the slide's id and the text's place among the slide's.
 */
function parseOutlineProps9(docData: Uint8Array): Map<number, Map<number, Uint8Array>> {
  const out = new Map<number, Map<number, Uint8Array>>();
  const entries = findChild(documentPp9(docData), (r) => r.type === RT_OUTLINE_TEXT_PROPS9);
  let of: { slideId: number; index: number } | undefined;
  for (const rec of records(entries ?? new Uint8Array(0))) {
    if (rec.type === RT_OUTLINE_TEXT_PROPS_HEADER9_ATOM) {
      of = rec.data.length >= 4 ? { slideId: u32(rec.data, 0), index: rec.instance } : undefined;
    } else if (rec.type === RT_STYLE_TEXT_PROP9_ATOM && of) {
      const texts = out.get(of.slideId) ?? new Map<number, Uint8Array>();
      out.set(of.slideId, texts.set(of.index, rec.data));
    }
  }
  return out;
}

/**
 * [MS-PPT] StyleTextProp9Atom — what it states, given to the character runs it
 * is of. An entry is for a stretch of runs with one number, their `pp9rt`; one
 * whose place, counted by sixteens, is not the next stretch's number is for
 * nothing, and passed over.
 */
function withProps9(charRuns: ReadonlyArray<CharRun>, d: Uint8Array): Array<CharRun> {
  const entries: Array<ParaProps9> = [];
  for (let off = 0; off + 12 <= d.length; ) {
    const { end, ...props } = readTextProps9(d, off);
    entries.push(props);
    off = readTextLanguages(d, end).end;
  }
  let next = 0;
  let stretch: number | undefined;
  let props9: ParaProps9 | undefined;
  return charRuns.map((run) => {
    const number = run.pp9rt ?? 0;
    if (number !== stretch) {
      stretch = number;
      while (next < entries.length && next % 16 !== number) next++;
      props9 = entries[next++];
    }
    return props9 ? { ...run, props9 } : run;
  });
}

// How a master's level starts. A title's, body's, notes' or other text's level
// is the level above it, whole, with its own statements on top, as LibreOffice
// 26.8's PPTStyleSheet copies each of their levels into the next before reading
// it: 23884's, 2cade576's and 41246-1's second to fourth levels name no face and
// come out in the first level's Times or Arial, 2cade576's second level names
// its arrow, 0xE4, and no face and is read in the first level's Monotype Sorts,
// and 41246-1's state no line spacing and are set at the first level's 95%,
// where slide 27's sub-points stood 5% too far apart. A centre, half or quarter
// body's or centre title's level starts from nothing: it varies the same level
// of the title or body style (see masterDefaults).
function levelBase(textType: number, above: LevelStyle | undefined): LevelStyle {
  return textType < 5 && above ? above : {};
}

function readMasterLevels(
  d: Uint8Array,
  textType: number,
  levels: number,
  prefix: number,
  fonts: ReadonlyArray<string> | undefined,
): { styles: Array<LevelStyle>; off: number } {
  const styles: Array<LevelStyle> = [];
  let off = 2;
  for (let i = 0; i < levels; i++) {
    off += prefix;
    if (off + 4 > d.length) break;
    // No scheme: the SLIDE's resolves the colours (see masterDefaults).
    const pf = readPfException(d, off, undefined);
    if (pf.off + 4 > d.length) break;
    const cf = readCfException(d, pf.off, undefined, fonts);
    if (cf.off > d.length) break;
    off = cf.off;
    styles.push({
      ...levelBase(textType, styles[styles.length - 1]),
      ...cf.props,
      ...pf.props,
    });
  }
  return { styles, off };
}

// §2.13.33 TextTypeEnum — a type a master may not define falls back to the plain
// title / body style it is a VARIANT of. "Other" is not a variant of anything:
// it is what a text box drawn on the slide gets, and lending it the outline's
// style set 38256's four captions in the body's 32pt where every reader shows
// the sizes they were typed at. A variant takes WHATEVER its own style leaves
// unsaid: colour, bullet, spacing and all. LibreOffice 26.8 reads the subtitles
// and title of 37625, 41246-1 and 42474-2 that way, and gives 42474-2's authors
// the body's bullet once the "no bullet" their own style states is taken out.
const TEXT_TYPE_FALLBACK = new Map([
  [5, 1], // centreBody → body
  [6, 0], // centreTitle → title
  [7, 1], // halfBody → body
  [8, 1], // quarterBody → body
]);

// The lookup a slide uses: its own master first, then the master that one
// follows, and within each the exact text type before the one it varies. Merged
// PROPERTY BY PROPERTY — a centre-title style states its alignment and nothing
// else, and taking it whole would leave the title with no size at all.
function masterDefaults(
  chain: ReadonlyArray<Map<number, Array<LevelStyle>>>,
  scheme: SchemeColors | undefined,
): MasterDefaults {
  return (textType, level) => {
    const types = [textType, TEXT_TYPE_FALLBACK.get(textType)];
    let merged: LevelStyle | undefined;
    for (const styles of chain) {
      for (const t of types) {
        const levels = t === undefined ? undefined : styles.get(t);
        const at = levels?.[Math.min(level, levels.length - 1)];
        if (!at) continue;
        merged = { ...at, ...merged }; // the nearer statement wins
      }
    }
    // The slots its colours name are the SLIDE's scheme's, not the master's.
    return (
      merged && {
        ...merged,
        ...(merged.color !== undefined ? { color: inScheme(merged.color, scheme) } : {}),
        ...(merged.bulletColor !== undefined
          ? { bulletColor: inScheme(merged.bulletColor, scheme) }
          : {}),
      }
    );
  };
}

// §2.4.14.2 — the masters' own SlideListWithText (recInstance 1). A slide names
// its master by SLIDE ID, not by persist id, so this is the map between them:
// each MasterPersistAtom shares the SlidePersistAtom layout, persist id first and
// slide id twelve bytes in.
function buildMasterIdMap(docData: Uint8Array): Map<number, number> {
  const out = new Map<number, number>();
  const slwt = findChild(
    docData,
    (r) => r.type === RT_SLIDE_LIST_WITH_TEXT && r.instance === SLWT_INSTANCE_MASTERS,
  );
  if (!slwt) return out;
  for (const rec of records(slwt)) {
    if (rec.type === RT_SLIDE_PERSIST_ATOM && rec.data.length >= 16) {
      out.set(u32(rec.data, 12), u32(rec.data, 0));
    }
  }
  return out;
}

// §2.4.24 SlideAtom.slideFlags — what a slide takes from the master it follows.
const SLIDE_FLAG_MASTER_OBJECTS = 0x0001;
const SLIDE_FLAG_MASTER_BACKGROUND = 0x0004;

// The container of the master a slide follows, through the slide-id map.
function masterOf(slideData: Uint8Array, ctx: MasterContext): PptRecord | undefined {
  const slideAtom = findChild(slideData, (r) => r.type === RT_SLIDE_ATOM);
  if (!slideAtom || slideAtom.length < 22) return undefined;
  const id = u32(slideAtom, 12);
  const off = ctx.persist.get(ctx.byMasterId.get(id) ?? id);
  const rec = off !== undefined ? recordAt(ctx.stream, off) : undefined;
  return rec && (rec.type === RT_MAIN_MASTER || rec.type === RT_SLIDE) ? rec : undefined;
}

// Whether a slide's flags set `flag`.
function slideFlag(slideData: Uint8Array, flag: number): boolean {
  const slideAtom = findChild(slideData, (r) => r.type === RT_SLIDE_ATOM);
  return slideAtom !== undefined && slideAtom.length >= 22 && (u16(slideAtom, 20) & flag) !== 0;
}

// §2.4.24 fMasterObjects — the decoration the master draws on every slide that
// follows it: rules, logos, the footer band. Its PLACEHOLDERS are prototypes and
// stay behind, or every slide would carry "Click to edit Master title style".
function masterShapes(
  slideData: Uint8Array,
  ctx: MasterContext,
  img: ImageContext,
  fieldText: SlideFurniture,
  boxesShown: boolean,
  defaults?: MasterDefaults,
): Array<PptShape> {
  if (!slideFlag(slideData, SLIDE_FLAG_MASTER_OBJECTS)) return [];
  const master = masterOf(slideData, ctx);
  if (!master) return [];
  const scheme = resolveScheme(master.data, ctx);
  // The master's own text takes the master's own styles — that is what a style
  // IS. Its furniture boxes state a size and an alignment and no colour at all,
  // and left to the default the footer came out black where every reader draws
  // it in the scheme's own text colour.
  const shapes = collectShapes(
    master.data,
    img,
    { fieldText, ...(scheme ? { scheme } : {}) },
    [],
    defaults,
  ).shapes.filter((s) => s.rectPt !== undefined);
  return shapes.flatMap((s) => {
    // A master's placeholder is a PROTOTYPE, not decoration — drawn as it
    // stands, every slide would carry "Click to edit Master title style".
    if (s.placeholder !== true) return [s];
    // …except the three that hold the slide's furniture. Their text is not in
    // the shape at all: the box is the master's and the words are the deck's
    // (§2.4.15), which is why reading one without the other draws nothing.
    const text = boxesShown ? furnitureText(s.placeholderId, fieldText) : undefined;
    return text === undefined
      ? []
      : [{ ...s, paragraphs: furnitureParagraphs(s, text, scheme?.[SCHEME_TEXT_AND_LINES]) }];
  });
}

// §2.13.21 PlaceholderEnum — a slide's title placeholders (PT_Title,
// PT_CenterTitle, PT_VerticalTitle) and a master's (PT_MasterTitle,
// PT_MasterCenterTitle); every other text placeholder is the body's kind.
function isTitlePlaceholder(placementId: number): boolean {
  return (
    placementId === 0x01 ||
    placementId === 0x03 ||
    placementId === 0x0d ||
    placementId === 0x0f ||
    placementId === 0x11
  );
}

// The anchorText of the title and the body placeholder of the master a slide
// follows, as LibreOffice 26.8 reads the 12 decks: 2cade576's slide titles,
// which state none, stand at the foot of their boxes as its master's title
// does, and 23884's in their middle.
const masterAnchorCache = new WeakMap<MasterContext, Map<number, MasterAnchors>>();
interface MasterAnchors {
  readonly title?: number;
  readonly body?: number;
}
function masterPlaceholderAnchors(
  slideData: Uint8Array,
  ctx: MasterContext,
  img: ImageContext,
): MasterAnchors | undefined {
  const slideAtom = findChild(slideData, (r) => r.type === RT_SLIDE_ATOM);
  if (!slideAtom || slideAtom.length < 22) return undefined;
  const id = u32(slideAtom, 12);
  let byMaster = masterAnchorCache.get(ctx);
  if (!byMaster) masterAnchorCache.set(ctx, (byMaster = new Map()));
  const known = byMaster.get(id);
  if (known) return known;
  const master = masterOf(slideData, ctx);
  let title: number | undefined;
  let body: number | undefined;
  if (master) {
    for (const s of collectShapes(master.data, img, {}, []).shapes) {
      if (s.placeholder !== true || s.placeholderId === undefined) continue;
      if (s.placeholderId === 0x01 || s.placeholderId === 0x03) title ??= s.textAnchor;
      else if (s.placeholderId === 0x02 || s.placeholderId === 0x04) body ??= s.textAnchor;
    }
  }
  const out: MasterAnchors = {
    ...(title !== undefined ? { title } : {}),
    ...(body !== undefined ? { body } : {}),
  };
  byMaster.set(id, out);
  return out;
}

/** What a slide shows in its date, number and footer boxes. */
interface SlideFurniture {
  readonly mask: number;
  readonly userDate?: string;
  /** The number of the format the day's date is told in. */
  readonly dateFormat?: number;
  /** The day the caller calls today, and the deck's language it is told in. */
  readonly now?: Date;
  readonly lang?: string;
  readonly footer?: string;
  readonly number: number;
}

/**
 * §2.4.15.1/§2.4.15.2 — the string one furniture placeholder shows, or `undefined`
 * when this deck does not show that one at all.
 *
 * The date is empty where it is the day's and that is not known (see `dayText`).
 */
function furnitureText(id: number | undefined, hf: SlideFurniture): string | undefined {
  if (id === PLACEHOLDER_FOOTER) {
    return (hf.mask & HF_HAS_FOOTER) !== 0 ? (hf.footer ?? '') || undefined : undefined;
  }
  if (id === PLACEHOLDER_SLIDE_NUMBER) {
    return (hf.mask & HF_HAS_SLIDE_NUMBER) !== 0 ? String(hf.number) : undefined;
  }
  if (id === PLACEHOLDER_DATE) {
    if ((hf.mask & HF_HAS_DATE) === 0) return undefined;
    const date = slideDate(hf);
    return date === undefined ? '' : date || undefined;
  }
  return undefined;
}

/**
 * The furniture's words, in the formatting the master's own box carries.
 *
 * The box holds a field, alone or among words ("Page *"), and then its own text is
 * what stands there. Where it holds none, the words take the formatting of what it
 * does hold, or the master's defaults.
 */
function furnitureParagraphs(
  shape: PptShape,
  text: string,
  textColorHex: string | undefined,
): Array<PptParagraph> {
  const colour = textColorHex !== undefined ? { colorHex: textColorHex } : {};
  if (shape.paragraphs?.some((p) => p.hasField)) {
    return shape.paragraphs.map((p) => ({
      ...p,
      runs: p.runs.map((r) => ({ ...colour, ...r })),
    }));
  }
  const model = shape.paragraphs?.find((p) => p.runs.length > 0);
  const first = model?.runs[0];
  const paragraph: PptParagraph = {
    ...(model ? { ...model } : {}),
    // §2.12.2 — slot 1 of a colour scheme IS "text and lines", and it is what
    // text that states no colour of its own is drawn in. The master's furniture
    // boxes state a size and an alignment and stop there, so left to the
    // default they came out black on a deck whose every other word is navy.
    runs: [{ ...colour, ...(first ?? {}), text }],
    ...(text === '' ? { lacksDate: true } : {}),
  };
  return [paragraph];
}

/**
 * §2.4.15.1 `SlideHeadersFootersContainer` — the strings a deck shows on every slide,
 * and which of them it shows.
 *
 * They live nowhere near the boxes that draw them: the geometry is a
 * placeholder on the MASTER and the words are here, so a reader that has one
 * without the other draws an empty band. 37625.ppt's every slide is signed
 * "Transport CDM Workshop" and dated "26 August 2004" this way.
 *
 * @param data     A DocumentContainer's or SlideContainer's records.
 * @param instance Which container to read — the deck's or the slide's own.
 * @returns The mask and the strings, or `undefined` when there is no container.
 */
function headersFooters(
  data: Uint8Array,
  instance: number,
): Omit<SlideFurniture, 'number'> | undefined {
  for (const rec of records(data)) {
    if (rec.type !== RT_HEADERS_FOOTERS || rec.instance !== instance) continue;
    let mask = 0;
    let dateFormat: number | undefined;
    let userDate: string | undefined;
    let footer: string | undefined;
    for (const child of records(rec.data)) {
      if (child.type === RT_HEADERS_FOOTERS_ATOM && child.data.length >= 4) {
        dateFormat = u16(child.data, 0);
        mask = child.data[2]! | (child.data[3]! << 8);
      } else if (child.type === RT_CSTRING) {
        // §2.4.15 — the instance says which string this is: 0 the date the deck
        // states for itself, 1 the header, 2 the footer.
        const s = utf16Property(child.data);
        if (child.instance === 0) userDate = s;
        else if (child.instance === 2) footer = s;
      }
    }
    return {
      mask,
      ...(dateFormat !== undefined ? { dateFormat } : {}),
      ...(userDate !== undefined ? { userDate } : {}),
      ...(footer !== undefined ? { footer } : {}),
    };
  }
  return undefined;
}

// The background of the master a slide follows, when the slide states none of
// its own and its flags say to take it.
function masterBackground(
  slideData: Uint8Array,
  ctx: MasterContext,
  img: ImageContext,
): PptBackground | undefined {
  if (!slideFlag(slideData, SLIDE_FLAG_MASTER_BACKGROUND)) return undefined;
  const master = masterOf(slideData, ctx);
  if (!master) return undefined;
  const scheme = resolveScheme(master.data, ctx);
  return collectShapes(master.data, img, scheme ? { scheme } : {}).background;
}

// The style a text box drawn on a slide takes: the document's own "other"
// style (§2.9.3), and none of its master's. A master's "other" level styles the
// master's own text, as `p:otherStyle` does in a .pptx, where PowerPoint gives a
// slide's text box `p:defaultTextStyle` alone — the default's centring, 14 pt and
// unstated direction, none of the other style's right, 28 pt and right to left,
// even where the default states nothing (probe rd4) — and keeps them through a
// .ppt it writes and reads back. 41246-1.ppt's master sets its "other" text
// right to left and flush right; its code box is in the document's style, left
// to right and flush left, as LibreOffice draws it. Text of any other type —
// a placeholder's — still takes the chain.
function slideTextBoxDefaults(
  defaults: MasterDefaults,
  ctx: MasterContext,
  scheme: SchemeColors | undefined,
): MasterDefaults {
  const deck = masterDefaults(ctx.documentStyles.size > 0 ? [ctx.documentStyles] : [], scheme);
  return (textType, level) =>
    textType === TEXT_TYPE_OTHER ? deck(textType, level) : defaults(textType, level);
}

// The chain of masters a slide inherits from, nearest first: a title master is
// itself a SlideContainer that follows the main master, so the walk is a loop.
function masterChain(
  slideData: Uint8Array,
  ctx: MasterContext | undefined,
  scheme: SchemeColors | undefined,
  fonts: ReadonlyArray<string> | undefined,
): MasterDefaults {
  const chain: Array<Map<number, Array<LevelStyle>>> = [];
  if (!ctx) return masterDefaults(chain, scheme);
  // The deck's own styles sit BEHIND every master's — a master that states the
  // same thing is nearer and wins.
  const behind = ctx.documentStyles;
  let data: Uint8Array | undefined = slideData;
  const seen = new Set<number>();
  for (let hop = 0; hop < 4 && data; hop++) {
    const slideAtom: Uint8Array | undefined = findChild(data, (r) => r.type === RT_SLIDE_ATOM);
    if (!slideAtom || slideAtom.length < 16) break;
    const masterId = u32(slideAtom, 12);
    if (seen.has(masterId)) break;
    seen.add(masterId);
    const cached = ctx.cache.get(masterId);
    // The id is a SLIDE id; a file whose master list does not name it is read as
    // the persist id it would otherwise be.
    const off = ctx.persist.get(ctx.byMasterId.get(masterId) ?? masterId);
    const rec = off !== undefined ? recordAt(ctx.stream, off) : undefined;
    if (!rec || (rec.type !== RT_MAIN_MASTER && rec.type !== RT_SLIDE)) break;
    if (cached) chain.push(cached);
    else {
      const styles = parseMasterTextStyles(rec.data, fonts);
      ctx.cache.set(masterId, styles);
      chain.push(styles);
    }
    data = rec.type === RT_SLIDE ? rec.data : undefined; // a main master ends the walk
  }
  if (behind.size > 0) chain.push(behind);
  return masterDefaults(chain, scheme);
}

// What a slide needs to reach its masters: the persist directory, the stream the
// offsets are into, the slide-id → persist-id map, and the parsed styles so far.
interface MasterContext {
  readonly persist: Map<number, number>;
  readonly stream: Uint8Array;
  readonly byMasterId: Map<number, number>;
  readonly cache: Map<number, Map<number, Array<LevelStyle>>>;
  /** §2.9.3 — the DECK's own text styles, behind every master's. */
  readonly documentStyles: Map<number, Array<LevelStyle>>;
}

// Whether a shape's container, or a group's, hides what it holds: a group's
// first shape is its own, the one that states the space the others are in
// (§2.2.38), and says so for all of them.
function isHiddenContainer(r: PptRecord): boolean {
  if (r.type !== FBT_SPGR_CONTAINER && r.type !== FBT_SP_CONTAINER) return false;
  const ofGroup = r.type === FBT_SPGR_CONTAINER;
  const sp = ofGroup ? findChild(r.data, (c) => c.type === FBT_SP_CONTAINER) : r.data;
  if (!sp || (ofGroup && ![...records(sp)].some((c) => c.type === FBT_SPGR))) return false;
  return [...records(sp)].some(
    (c) =>
      (c.type === FBT_OPT || c.type === FBT_TERTIARY_OPT) &&
      isHiddenArt(optProperty(c.data, c.instance, ART_GROUP_SHAPE_BOOLS)),
  );
}

// A group container's first SpContainer is the group shape itself: its FSPGR
// (§2.2.38) states the coordinate space, its client anchor where that space
// lands on the slide.
function groupFrame(spgrData: Uint8Array, parent?: ArtGroup): ArtGroup | undefined {
  const sp = [...records(spgrData)].find((r) => r.type === FBT_SP_CONTAINER);
  if (!sp) return undefined;
  let space: Uint8Array | undefined;
  let rect: PptRect | undefined;
  let rotation: number | undefined;
  let flags = 0;
  for (const child of records(sp.data)) {
    if (child.type === FBT_SPGR) space = child.data;
    else if (child.type === FBT_CLIENT_ANCHOR) rect = parseAnchor(child.data);
    // A group INSIDE a group is anchored the way any other child is — by a
    // ChildAnchor in the enclosing group's space, not by a client anchor. Read
    // only the client one, a nested group had no frame of its own and its
    // children were measured against their GRANDPARENT's space: the master of
    // 37625.ppt nests its grid two groups deep, and its rules came out at a
    // fraction of their spacing and running off the slide.
    else if (child.type === FBT_CHILD_ANCHOR && parent !== undefined && rect === undefined) {
      rect = memberRect(child.data, parent);
    } else if (child.type === FBT_FSP && child.data.length >= 8) flags = u32(child.data, 4);
    else if (child.type === FBT_OPT) {
      rotation = optProperty(child.data, child.instance, PROP_ROTATION);
    }
  }
  return space && rect ? artGroup(space, rect, artTransform(rotation, flags), parent) : undefined;
}

// A member's place on the slide, nothing for one that is nowhere near it.
function memberRect(d: Uint8Array, group: ArtGroup): PptRect | undefined {
  const rect = childRect(d, group);
  return rect && Math.abs(rect.x) < 5000 && Math.abs(rect.y) < 5000 ? rect : undefined;
}

// The text of an OfficeArtClientTextbox. A placeholder normally holds its text
// right there, but PowerPoint stores TITLE AND BODY TEXT IN THE OUTLINE — the
// document's SlideListWithText — and leaves the shape an OutlineTextRefAtom
// (§2.9.78) whose `index` is the 0-based place of that text among the slide's
// entries in the list. Following it is what puts a title in its own rectangle
// instead of in a heap at the top-left corner: without it every such deck read
// as one un-anchored blob of reading-order text.
function clientTextboxParagraphs(
  d: Uint8Array,
  outline: ReadonlyArray<ReadonlyArray<PptParagraph>>,
  defaults?: MasterDefaults,
  env?: TextEnv,
  props9?: Uint8Array,
): Array<PptParagraph> {
  const own = collectParagraphs(d, 0, ruledDefaults(d, defaults), env, props9);
  if (own.some(holdsText)) return own;
  const ref = findChild(d, (r) => r.type === RT_OUTLINE_TEXT_REF_ATOM);
  if (!ref || ref.length < 4) return own;
  return [...(outline[u32(ref, 0)] ?? [])];
}

/**
 * §2.9.30 TextRuler — the margins and tab stops a text box states for its own
 * levels, in points: by level, the left margin and the first line's indent, and
 * for all of them the stops and the default size, each where the ruler states
 * it.
 *
 * @param d The TextRulerAtom's body.
 * @returns What it states by level, 0 to 4.
 */
function readTextRuler(
  d: Uint8Array,
): Array<Pick<LevelStyle, 'leftMarginPt' | 'indentPt' | 'defaultTabPt' | 'tabs'>> {
  const out: ReturnType<typeof readTextRuler> = [{}, {}, {}, {}, {}];
  if (d.length < 4) return out;
  const mask = u32(d, 0);
  let off = 4;
  if (mask & 0x2) off += 2; // cLevels
  const defaultTabPt = mask & 0x1 && off + 2 <= d.length ? u16(d, off) / 8 : undefined;
  if (mask & 0x1) off += 2;
  const stops = mask & 0x4 ? readTabStops(d, off) : undefined;
  if (stops) off = stops.end;
  // MarginOrIndent: signed, in master units, eight to the point.
  const margin = (): number | undefined => {
    if (off + 2 > d.length) return undefined;
    const v = (u16(d, off) << 16) >> 16;
    off += 2;
    return v / 8;
  };
  for (let level = 0; level < 5; level++) {
    const left = mask & (0x8 << level) ? margin() : undefined;
    const indent = mask & (0x100 << level) ? margin() : undefined;
    out[level] = {
      ...(left !== undefined ? { leftMarginPt: left } : {}),
      ...(indent !== undefined ? { indentPt: indent } : {}),
      ...(defaultTabPt !== undefined ? { defaultTabPt } : {}),
      ...(stops ? { tabs: stops.tabs } : {}),
    };
  }
  return out;
}

/**
 * §2.9.23 TabStops — a count, and for each stop its place in master units,
 * eight to the point, and its §2.13.32 kind.
 *
 * @param d  The bytes.
 * @param at Where the structure begins.
 * @returns The stops from the left, and where the structure ends.
 */
function readTabStops(
  d: Uint8Array,
  at: number,
): { readonly tabs: ReadonlyArray<PptTabStop>; readonly end: number } {
  const count = at + 2 <= d.length ? u16(d, at) : 0;
  const tabs: Array<PptTabStop> = [];
  for (let i = 0; i < count && at + 6 + 4 * i <= d.length; i++) {
    const kind = u16(d, at + 4 + 4 * i);
    tabs.push({
      positionPt: ((u16(d, at + 2 + 4 * i) << 16) >> 16) / 8,
      alignment: TAB_KINDS[kind] ?? 'left',
    });
  }
  return { tabs: tabs.sort((a, b) => a.positionPt - b.positionPt), end: at + 2 + 4 * count };
}

// A text box's own ruler (§2.9.29) over the master's levels: the margins and
// stops it states for a level stand in for the master's, and a paragraph's own still
// win over both. Unread, 42474-2's comparison list set its third level at
// the master's 72 pt where the box's ruler, and LibreOffice, say 18.
function ruledDefaults(d: Uint8Array, defaults?: MasterDefaults): MasterDefaults | undefined {
  const atom = findChild(d, (r) => r.type === RT_TEXT_RULER_ATOM);
  if (!atom) return defaults;
  const ruler = readTextRuler(atom);
  return (textType, level) => {
    const own = ruler[Math.min(level, 4)] ?? {};
    const master = defaults?.(textType, level);
    return Object.keys(own).length === 0 ? master : { ...master, ...own };
  };
}

// §2.3.22 — WordArt as one centred paragraph: the text the shape is, at the
// size and in the face it states, coloured by the shape's own fill. The letters
// carry effects this does not model (a texture through the glyphs, a shadow, a
// warp); a word in the right place at the right size is nearer than the filled
// rectangle it used to be.
function parseWordArt(
  d: Uint8Array,
  count: number,
  colorHex: string | undefined,
): PptParagraph | undefined {
  const text = utf16Property(optComplex(d, count, PROP_GTEXT_UNICODE));
  if (text === undefined || text.trim() === '') return undefined;
  const raw = optProperty(d, count, PROP_GTEXT_SIZE);
  const sizePt = raw === undefined ? undefined : Math.round((raw / 65536) * 10) / 10;
  const font = utf16Property(optComplex(d, count, PROP_GTEXT_FONT));
  return {
    runs: [
      {
        text,
        ...(sizePt !== undefined && sizePt > 0 ? { sizePt } : {}),
        ...(colorHex ? { colorHex } : {}),
        ...(font ? { fontFamily: font } : {}),
      },
    ],
    align: 1, // WordArt is centred in its box
  };
}

// A complex property holding a NUL-terminated UTF-16 string.
function utf16Property(blob: Uint8Array | undefined): string | undefined {
  if (!blob || blob.length < 2) return undefined;
  let out = '';
  for (let i = 0; i * 2 + 1 < blob.length; i++) {
    const cu = u16(blob, i * 2);
    if (cu === 0) break;
    out += String.fromCharCode(cu);
  }
  return out.length > 0 ? out : undefined;
}

// §2.3.7.11/.12 — the tile's own size, when the shape states one. Both must be
// positive to mean anything; zero is the default that leaves the tile at the
// picture's size.
function parseTileSize(d: Uint8Array, count: number): PptAutoShape['tileSizePt'] {
  const w = signedLong(optProperty(d, count, PROP_FILL_WIDTH));
  const h = signedLong(optProperty(d, count, PROP_FILL_HEIGHT));
  if (w === undefined || h === undefined || w <= 0 || h <= 0) return undefined;
  return { widthPt: w / EMU_PER_POINT, heightPt: h / EMU_PER_POINT };
}

// A blip property's complex data is the OfficeArtBlip record itself: an 8-byte
// header and the picture behind it.
function inlineBlip(blob: Uint8Array | undefined): PptImage | undefined {
  if (!blob || blob.length < 8) return undefined;
  const bytes = readEscherBlip(u16(blob, 2), u16(blob, 0) >> 4, blob.subarray(8));
  return bytes ? { bytes } : undefined;
}

// §2.3.7.1 MSOFILLTYPE 1 — a pattern is an 8×8 monochrome bitmap drawn one
// pattern pixel to one DEVICE pixel, which at the 96 dpi every reader assumes
// is three quarters of a point each way.
const PATTERN_TILE_PT = { widthPt: (8 * 72) / 96, heightPt: (8 * 72) / 96 };

/**
 * §2.3.7.1 MSOFILLTYPE 1 — the picture a PATTERN fill repeats.
 *
 * The pattern itself is a one-bit bitmap in the picture store, and it carries
 * no colour of its own: its set bits are the shape's `fillColor` and its clear
 * bits its `fillBackColor`. So it is not a picture to be drawn but a stencil to
 * be painted through, and the two colours are recorded nowhere else. 37625.ppt
 * rules its every slide with a pale blue grid this way, and unread the whole
 * deck came out on white.
 *
 * The result is handed back as an ordinary tiled picture: the tile path is
 * already there and already tested, and a pattern IS a tiled picture once its
 * two colours are in it.
 *
 * @param mono   The pattern bitmap from the store, when it resolves.
 * @param fgHex  The shape's `fillColor` — what the set bits are painted in.
 * @param bgHex  Its `fillBackColor`; white when the shape states none.
 * @returns The recoloured tile as a PNG, or `undefined` when the blip is not a
 *          bitmap this can read.
 */
function patternFill(
  mono: PptImage | undefined,
  fgHex: string | undefined,
  bgHex: string | undefined,
): PptImage | undefined {
  if (!mono || !isBmp(mono.bytes)) return undefined;
  let decoded;
  try {
    decoded = decodeBmp(mono.bytes);
  } catch {
    return undefined;
  }
  const fg = rgb(fgHex ?? '000000');
  const bg = rgb(bgHex ?? 'FFFFFF');
  const { width, height, data } = decoded;
  const out = new Uint8Array(width * height * 3);
  for (let i = 0; i < width * height; i++) {
    // The stencil is monochrome: anything not black is a set bit. Reading the
    // palette back would say the same thing twice — `decodeBmp` has already
    // resolved index 0 and index 1 to their colours.
    const on = data[i * 3]! + data[i * 3 + 1]! + data[i * 3 + 2]! < 384;
    const c = on ? fg : bg;
    out[i * 3] = c[0];
    out[i * 3 + 1] = c[1];
    out[i * 3 + 2] = c[2];
  }
  return { bytes: encodePng(width, height, 'rgb', out) };
}

/** `RRGGBB` → its three bytes. */
function rgb(hex: string): readonly [number, number, number] {
  const n = Number.parseInt(hex, 16);
  return Number.isFinite(n) ? [(n >> 16) & 0xff, (n >> 8) & 0xff, n & 0xff] : [0, 0, 0];
}

// §2.3.7.1 MSOFILLTYPE 3 is a picture stretched over the shape — for the
// background shape, over the slide. Anything else is read as the solid colour or
// the shade already parsed; a background that states none is left to the page.
function slideBackground(
  fillColorHex: string | undefined,
  gradient: PptAutoShape['gradient'],
  fillType: number | undefined,
  image: PptImage | undefined,
  tiled: boolean,
): PptBackground | undefined {
  if (image) return { image, ...(tiled ? { imageTiled: true } : {}) };
  if (gradient) return { gradient };
  if (fillColorHex) return { fillColorHex };
  return undefined;
}

// OfficeArtClientAnchor (§2.7.1/§2.7.2) → the shape's rectangle in points. The
// data is four coordinates in the order top, left, right, bottom — 2-byte i16 in
// the common 8-byte SmallRectStruct form, 4-byte i32 in the 16-byte RectStruct
// form — in master units (576 per inch ⇒ points = units / 8). An implausible
// rectangle yields undefined, so the shape falls back to reading-order flow.
function parseAnchor(data: Uint8Array): PptRect | undefined {
  let top: number;
  let left: number;
  let right: number;
  let bottom: number;
  if (data.length >= 16) {
    top = i32(data, 0);
    left = i32(data, 4);
    right = i32(data, 8);
    bottom = i32(data, 12);
  } else if (data.length >= 8) {
    top = i16(data, 0);
    left = i16(data, 2);
    right = i16(data, 4);
    bottom = i16(data, 6);
  } else {
    return undefined;
  }
  const x = left / 8;
  const y = top / 8;
  const w = (right - left) / 8;
  const h = (bottom - top) / 8;
  // Bound to a plausible on-slide rectangle; a misread can't fling content off-page.
  // An upright line has no width and a level one no height.
  if (w < 0 || h < 0 || (w === 0 && h === 0)) return undefined;
  if (w > 5000 || h > 5000 || Math.abs(x) > 5000 || Math.abs(y) > 5000) return undefined;
  return { x, y, w, h };
}

// A shape's records. One with no property table states nothing, which is not the same
// as being nothing: 42474-2.ppt has such an ellipse. It is given an empty table.
function* shapeRecords(d: Uint8Array): Generator<PptRecord> {
  let table = false;
  for (const child of records(d)) {
    table ||= child.type === FBT_OPT;
    yield child;
  }
  if (!table) yield { type: FBT_OPT, instance: 0, isContainer: false, data: new Uint8Array(0) };
}

// A shape's properties. What it leaves out has the FORMAT's default: a white fill
// and a black line three quarters of a point wide, both of them drawn. The drawing
// group states defaults of its own (§2.2.12 drawingPrimaryOptions), and they are not
// these: they are what a shape drawn next will be given, and it then states them.
// The corpus' nine decks by PowerPoint say so: of the 1603 line colours their shapes
// state, placeholders apart, none is black and of 430 widths none is 9525, for those
// are left out, while the deck's own line colour is stated 1366 times.
interface ShapeProperties {
  readonly get: (id: number) => number | undefined;
  /**
   * Whether a boolean property's flag is on. Absent, or stated as absent by the usage
   * bit in the high half, it is on, but where the shape's type leaves it off.
   */
  readonly on: (id: number, flag: number, byType?: boolean) => boolean;
  /**
   * A colour as 6-hex RGB, `byFormat` where the shape states none. A placeholder has
   * what it leaves out from the master's shape it names, which is not read here.
   */
  readonly color: (id: number, byFormat: string | undefined) => string | undefined;
}

function shapeProperties(
  d: Uint8Array,
  count: number,
  scheme: SchemeColors | undefined,
): ShapeProperties {
  const get = (id: number): number | undefined => optProperty(d, count, id);
  const inherits = get(PROP_MASTER_SHAPE) !== undefined;
  return {
    get,
    on: (id, flag, byType = true) => {
      const flags = get(id) ?? 0;
      return (flags & (flag << 16)) !== 0 ? (flags & flag) !== 0 : byType;
    },
    color: (id, byFormat) => {
      if (get(id) === undefined) return inherits ? undefined : byFormat;
      return readShapeColor(get, id, (v) => colorOf(v, scheme));
    },
  };
}

// The outline a shape is drawn with. A colour we cannot resolve leaves an area
// without one, never in a wrong one; a line is all outline, and is drawn black.
function shapeLine(props: ShapeProperties, shapeType: number): OfficeArtLine | undefined {
  if (!props.on(PROP_LINE_BOOLS, LINE_F_LINE, shapeType !== PICTURE_FRAME)) return undefined;
  const colorHex =
    props.color(PROP_LINE_COLOR, DEFAULT_LINE_HEX) ??
    (isLineShapeType(shapeType) ? DEFAULT_LINE_HEX : undefined);
  return colorHex !== undefined ? readOfficeArtLine(props.get, colorHex) : undefined;
}

// An OPT colour property → 6-hex RGB. A literal sRGB value (flags byte 0) is taken
// directly; a scheme-relative value (fSchemeIndex) resolves through the slide's
// colour scheme (PPT-6); a system colour (fSysIndex) resolves through the default
// Windows scheme (PPT-8). A palette-relative colour, and any index we cannot map,
// are skipped (missing colour, never a wrong one).
function optColor(
  d: Uint8Array,
  count: number,
  wantId: number,
  scheme: SchemeColors | undefined,
): string | undefined {
  return colorOf(optProperty(d, count, wantId), scheme);
}

// An OfficeArtCOLORREF's value → 6-hex RGB, by the rules above.
function colorOf(v: number | undefined, scheme: SchemeColors | undefined): string | undefined {
  if (v === undefined) return undefined;
  return v >>> 24 === COLORREF_SCHEME_INDEX ? scheme?.[v & 0xff] : directColor(v);
}

/**
 * What resolving a run's formatting needs from the document around it: the
 * colour scheme a scheme-indexed colour names, and the typefaces a `fontRef`
 * indexes, and the languages of text that states none. All are document-level
 * and all travel with the text.
 */
interface TextEnv {
  readonly scheme?: SchemeColors;
  readonly fonts?: ReadonlyArray<string>;
  /** What the fields of a slide show: its number, the deck's date and footer. */
  readonly fieldText?: SlideFurniture;
  /** The deck's languages, for text that states none (see `deckLanguages`). */
  readonly languages?: TextLanguages;
  /** The pictures of its bullets (see `parseBulletPictures`). */
  readonly bulletPictures?: ReadonlyMap<number, PptImage>;
  /** Where a click on its words leads (see `targetOfClick`). */
  readonly targetOf?: (click: PptClick) => LinkTarget | undefined;
}

// The eight scheme colours as 6-hex RGB, indexed by COLORREF scheme slot (0 =
// background, 1 = text&lines, 2 = shadows, 3 = title text, 4 = fills, 5 = accent,
// 6 = accent&hyperlink, 7 = accent&followed-hyperlink).
type SchemeColors = ReadonlyArray<string>;

// The colour scheme that applies to a slide's shapes: the slide's own
// SlideSchemeColorSchemeAtom, unless slideAtom.slideFlags.fMasterScheme is set, in
// which case the master's scheme is used (resolved through the persist directory).
// Returns undefined when no scheme can be located, so a scheme colour stays dropped.
function resolveScheme(slideData: Uint8Array, ctx?: MasterContext): SchemeColors | undefined {
  let schemeData = findColorScheme(slideData);
  const slideAtom = findChild(slideData, (r) => r.type === RT_SLIDE_ATOM);
  if (slideAtom && slideAtom.length >= 22 && ctx) {
    const followMaster = (u16(slideAtom, 20) & SLIDE_FLAG_MASTER_SCHEME) !== 0;
    if (followMaster) {
      // masterIdRef names a slide id, which the master list maps to a persist id.
      const id = u32(slideAtom, 12);
      const masterOff = ctx.persist.get(ctx.byMasterId.get(id) ?? id);
      const masterRec = masterOff !== undefined ? recordAt(ctx.stream, masterOff) : undefined;
      if (masterRec && masterRec.type === RT_MAIN_MASTER) {
        const masterScheme = findColorScheme(masterRec.data);
        if (masterScheme) schemeData = masterScheme;
      }
    }
  }
  return schemeData ? parseColorScheme(schemeData) : undefined;
}

// The slide/master colour scheme atom (recInstance 1), skipping the alternative
// SchemeListElement palettes (recInstance 6) that share the record type.
function findColorScheme(containerData: Uint8Array): Uint8Array | undefined {
  return findChild(
    containerData,
    (r) => r.type === RT_COLOR_SCHEME_ATOM && r.instance === COLOR_SCHEME_INSTANCE,
  );
}

// A SlideSchemeColorSchemeAtom body → its eight ColorStruct entries (red, green,
// blue, unused) as 6-hex RGB.
function parseColorScheme(d: Uint8Array): SchemeColors | undefined {
  if (d.length < 32) return undefined;
  const colors: Array<string> = [];
  for (let i = 0; i < 8; i++) {
    const o = i * 4;
    colors.push(`${hex2(d[o]!)}${hex2(d[o + 1]!)}${hex2(d[o + 2]!)}`);
  }
  return colors;
}

// The OfficeArtBlip at `foDelay` in the Pictures stream → its raw image bytes. The
// blip header carries one or two UIDs before the payload; a bounded magic scan
// finds the PNG/JPEG start regardless (mirrors the `.xls` Escher reader).
function readBlipBytes(pictures: Uint8Array, foDelay: number): Uint8Array | undefined {
  if (foDelay < 0 || foDelay + 8 > pictures.length) return undefined;
  const verInstance = u16(pictures, foDelay);
  const type = u16(pictures, foDelay + 2);
  const recLen = u32(pictures, foDelay + 4);
  const start = foDelay + 8;
  const blip = pictures.subarray(start, Math.min(pictures.length, start + recLen));
  return readEscherBlip(type, verInstance >> 4, blip);
}

// === Text + formatting (PPT-2) ===============================================

// One character run / paragraph run parsed out of a StyleTextPropAtom.
/** The character formatting a TextCFException can state (PPT-2). */
interface CharProps {
  /** The index into the deck's font collection this run's typeface came from. */
  fontRef?: number;
  fontFamily?: string;
  /** The face of the run's East Asian text, by its `oldEAFontRef`. */
  eastAsianFontFamily?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  shadow?: boolean;
  sizePt?: number;
  color?: PptColor;
  /** The East Asian language of the run's TextSpecialInfoAtom (see `eastAsianLangs`). */
  eastAsianLang?: string;
  /** The face of the run's symbol characters, by its `symbolFontRef`. */
  symbolFontFamily?: string;
  /** The run's `position`: hundredths of its size above the line, below it where negative. */
  positionPct?: number;
}
interface CharRun extends CharProps {
  count: number;
  /** [MS-PPT] CFStyle.pp9rt — which entry of the StyleTextProp9Atom is its. */
  pp9rt?: number;
  /** …and what that entry states (see `withProps9`). */
  props9?: ParaProps9;
  /** The link the characters are part of. */
  link?: PptLink;
}
/**
 * A colour as a file states it: 6-hex RGB, or the number of the scheme slot it
 * names, until the scheme of a slide says which colour that is.
 */
type PptColor = string | number;
/**
 * What a TextPFException states of a paragraph (§2.9.20). What its mask leaves
 * out is absent, and is the master's to say.
 */
interface ParaProps extends ParaProps9 {
  align?: number;
  rtl?: boolean;
  bullet?: string;
  /** §2.9.22 fHasBullet — true says draw one, false says do not. */
  bulletOn?: boolean;
  /** §2.9.20 bulletChar as stated, before any face reads it. */
  bulletCode?: number;
  /** §2.9.22 fBulletHasFont — the bullet is in bulletFontRef's face. */
  bulletHasFont?: boolean;
  /** §2.9.20 bulletFontRef — an index into the deck's font collection. */
  bulletFontRef?: number;
  /** §2.9.22 fBulletHasColor — the bullet is in bulletColor. */
  bulletHasColor?: boolean;
  bulletColor?: PptColor;
  /** §2.9.22 fBulletHasSize — the bullet is bulletSize's size. */
  bulletHasSize?: boolean;
  /** §2.9.20 bulletSize, as stated (see {@link PptParagraph.bulletSize}). */
  bulletSize?: number;
  /** Where the paragraph's BODY sits, in points from the box's text edge. */
  leftMarginPt?: number;
  /** Where its FIRST line starts — left of the body when the bullet hangs. */
  indentPt?: number;
  /** §2.2.20 ParaSpacing, each as stated (see {@link paraSpacingPt}). */
  lineSpacing?: number;
  spaceBefore?: number;
  spaceAfter?: number;
  defaultTabPt?: number;
  tabs?: ReadonlyArray<PptTabStop>;
}
interface ParaRun extends ParaProps {
  count: number;
  level?: number;
}

/** The concatenated plain text of a paragraph's runs. */
export function paragraphText(p: PptParagraph): string {
  return p.runs.map((r) => r.text).join('');
}

// Whether a paragraph has words, or would have but for a date that is not known:
// a box with nothing else in it stays, so that the date can be missed.
function holdsText(p: PptParagraph): boolean {
  return p.lacksDate === true || paragraphText(p).length > 0;
}

/** A picture the deck names and does not hold. */
const UNREADABLE: PptImage = { bytes: new Uint8Array(0) };

// A decoded text run (+ its StyleTextPropAtom) → paragraphs of formatted runs. The
// text is split at the CR (0x0D) paragraph mark; the StyleTextPropAtom's character
// runs colour each slice. Without a style atom, each paragraph is a single plain
// run.
function buildStyledParagraphs(
  text: string,
  styleData: Uint8Array | undefined,
  defaults?: (level: number) => LevelStyle | undefined,
  env?: TextEnv,
  langs?: ReadonlyArray<string | undefined>,
  fields?: TextFields,
  props9?: Uint8Array,
  links?: TextLinks,
): Array<PptParagraph> {
  const style = styleData ? parseStyleTextProp(styleData, text.length, env) : undefined;
  const stated = style?.charRuns ?? [{ count: text.length + 1 }];
  const charRuns = props9 ? withProps9(stated, props9) : style?.charRuns;
  const styled = charRuns ? expandCharProps(charRuns, text.length + 1) : undefined;
  // Each character's language joins its formatting, so a change of language
  // starts a run as a change of size does. So does the link it is part of.
  const linked = links && linkAt(links, text.length, env);
  const charProps =
    langs || linked
      ? Array.from({ length: text.length + 1 }, (_, i): CharRun => {
          const props = styled?.[i] ?? { count: 0 };
          const [eastAsianLang, link] = [langs?.[i], linked?.[i]];
          return eastAsianLang === undefined && link === undefined
            ? props
            : {
                ...props,
                ...(eastAsianLang !== undefined ? { eastAsianLang } : {}),
                ...(link !== undefined ? { link } : {}),
              };
        })
      : styled;
  // A paragraph run's count is CHARACTERS, not paragraphs: one run routinely
  // covers a whole placeholder's worth of them. Taken as one run per paragraph,
  // every paragraph after the first fell through to the master's level style —
  // 41246-1's body came out flush right because the master says so and the
  // slide's own "left" only ever reached its first paragraph.
  const paraProps = style ? expandParaProps(style.paraRuns, text.length + 1) : undefined;

  const paras: Array<PptParagraph> = [];
  let runs: Array<PptRun> = [];
  let cur = '';
  let curProps: CharRun | undefined;
  let paraStart = 0;
  const counts = new AutoCount();
  let hasField = false;
  let lacksDate = false;

  const pushRun = (): void => {
    if (cur.length > 0) runs.push(toRun(cur, curProps));
    cur = '';
  };
  const endParagraph = (end: number): void => {
    pushRun();
    const meta = paraProps?.[paraStart];
    // What the run did not state, the master's style for this level does.
    const lvl = defaults?.(meta?.level ?? 0);
    const set: ParaProps = { ...lvl, ...meta, ...styled?.[paraStart]?.props9 };
    const { align, rtl, leftMarginPt, indentPt, lineSpacing } = set;
    // The paragraph decides WHETHER it is bulleted; the master decides WITH
    // WHAT when the paragraph names no character of its own.
    // `fHasBullet` decides when it is stated; when nobody states it, a stated
    // CHARACTER is itself the statement — a master's second outline level names
    // its dash and no flag, and 23884's sub-points went unmarked.
    const on = set.bulletOn;
    // §2.9.22 fBulletHasFont — the character is read in the face its
    // bulletFontRef names, as LibreOffice 26.8 reads the 12 decks: Monotype
    // Sorts' 0xE4 is its arrow and Tahoma's 0x2D a hyphen, where we read both
    // as Wingdings' (2cade576, 41246-2).
    const { bulletCode: code, bulletHasFont: hasFont, bulletFontRef: fontRef } = set;
    const bulletFace =
      hasFont === true && fontRef !== undefined ? env?.fonts?.[fontRef] : undefined;
    const char =
      code === undefined ? set.bullet : bulletCharacterIn(code, hasFont, bulletFace || undefined);
    const drawn = on === false ? undefined : on === true ? (char ?? '•') : char;
    // …or a picture stands in the character's place. The picture is the master's
    // where the paragraph names none: 37625's sixty-two name only a character.
    const { bulletPictureRef: ref } = set;
    const bulletPicture =
      on === false || typeof ref !== 'number'
        ? undefined
        : (env?.bulletPictures?.get(ref) ?? UNREADABLE);
    // …or a number, which has the face of the line's first words as a .pptx's has.
    const numbering =
      set.numbered === true && on !== false && !bulletPicture
        ? (set.numbering ?? { scheme: DEFAULT_SCHEME, startAt: 1 })
        : undefined;
    const number = counts.step(meta?.level ?? 0, numbering, runs.length > 0);
    const bullet =
      numbering && number !== undefined ? autoNumberText(numbering.scheme, number) : drawn;
    // …at the size its bulletSize states, unless fBulletHasSize says it has
    // none: 41246-1's dots are 45% of their text and its dashes 75%, as
    // LibreOffice 26.8 draws them, where we drew every one at its text's size.
    const { bulletSize: sizeStated } = set;
    const bulletSize =
      set.bulletHasSize === false ||
      sizeStated === undefined ||
      sizeStated === 100 ||
      !validBulletSize(sizeStated)
        ? undefined
        : sizeStated;
    // …and in its own colour where fBulletHasColor says it has one: 37625's are
    // blue and purple beside black words.
    const bulletColorHex =
      set.bulletHasColor === true && typeof set.bulletColor === 'string'
        ? set.bulletColor
        : undefined;
    // The empty paragraph a final CR leaves takes the last run of the text
    // before it, as LibreOffice reads it, not the run past the text.
    let lastRun: PptRun | undefined;
    for (let k = paras.length - 1; k >= 0 && !lastRun; k--) {
      lastRun = paras[k]!.runs[paras[k]!.runs.length - 1];
    }
    const trailing = end === text.length && runs.length === 0 && lastRun !== undefined;
    const mark: PptRun = trailing ? { ...lastRun, text: '' } : toRun('', charProps?.[end]);
    const full = lvl ? runs.map((r) => inherit(r, lvl)) : runs;
    const fullMark = lvl && !trailing ? inherit(mark, lvl) : mark;
    // A percentage is of the paragraph's own text, whatever size its level names.
    const sizePt = (full[0] ?? fullMark).sizePt;
    const spaceBeforePt = paraSpacingPt(set.spaceBefore, sizePt);
    const spaceAfterPt = paraSpacingPt(set.spaceAfter, sizePt);
    paras.push({
      runs: full,
      mark: fullMark,
      ...(hasField ? { hasField } : {}),
      ...(lacksDate ? { lacksDate } : {}),
      ...(align !== undefined ? { align } : {}),
      ...(rtl !== undefined ? { rtl } : {}),
      ...(meta?.level !== undefined ? { level: meta.level } : {}),
      ...(bullet !== undefined ? { bullet } : {}),
      ...(number !== undefined ? { number } : {}),
      ...(bulletPicture ? { bulletPicture } : {}),
      ...(numbering === undefined && bullet !== undefined && bulletFace && !isSymbolFont(bulletFace)
        ? { bulletFont: bulletFace }
        : {}),
      ...((bullet ?? bulletPicture) !== undefined && bulletSize !== undefined
        ? { bulletSize }
        : {}),
      ...(bullet !== undefined && bulletColorHex !== undefined ? { bulletColorHex } : {}),
      ...(leftMarginPt !== undefined ? { leftMarginPt } : {}),
      ...(indentPt !== undefined ? { indentPt } : {}),
      ...(lineSpacing !== undefined ? { lineSpacing } : {}),
      ...(spaceBeforePt !== undefined ? { spaceBeforePt } : {}),
      ...(spaceAfterPt !== undefined ? { spaceAfterPt } : {}),
      ...(set.defaultTabPt !== undefined ? { defaultTabPt: set.defaultTabPt } : {}),
      ...(set.tabs !== undefined ? { tabs: set.tabs } : {}),
    });
    runs = [];
    hasField = false;
    lacksDate = false;
    paraStart = end + 1;
  };

  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i);
    if (c === 0x0d) {
      endParagraph(i);
      continue;
    }
    const props = charProps?.[i];
    if (cur.length > 0 && !sameProps(props, curProps)) pushRun();
    if (cur.length === 0) curProps = props;
    const field = env?.fieldText && fields?.get(i);
    if (field) {
      const shown = fieldResult(field, env.fieldText);
      cur += shown ?? '';
      hasField = true;
      if (shown === undefined) lacksDate = true;
    } else if (c === 0x09) cur += '\t';
    // A vertical tab is a line broken inside its paragraph, as LibreOffice reads
    // all 27 of 41246-1's and 41246-2's. As a space it ran "}" on after "{".
    else if (c === 0x0b) cur += '\n';
    else if (c === 0x0a) cur += ' ';
    else if (c !== 0xfeff && c >= 0x20) cur += text[i];
  }
  // A CR that ends the text leaves an empty paragraph after it, as PowerPoint
  // and LibreOffice keep one: dropped, 2cade576's and 23884's boxes stood
  // their words a line lower at the foot or in the middle of the box.
  endParagraph(text.length);
  return paras;
}

// The link of each character that is part of one. Its words are in the colour of
// the scheme's seventh slot, "accent and hyperlink".
function linkAt(links: TextLinks, length: number, env: TextEnv | undefined): Array<PptLink> {
  const out: Array<PptLink> = [];
  const colorHex = env?.scheme?.[6];
  for (const { from, to, click } of links) {
    const target = click && env?.targetOf?.(click);
    const link: PptLink = {
      ...(colorHex !== undefined ? { colorHex } : {}),
      ...(target ? { target } : {}),
    };
    for (let i = Math.max(0, from); i < Math.min(to, length); i++) out[i] = link;
  }
  return out;
}

// A run + what its level's master style fills in. Its weight, slant and
// underline too: 23884's titles state none and are bold by their master, as
// LibreOffice 26.8 sets them, and a run that states "off" stays plain.
function inherit(run: PptRun, lvl: LevelStyle): PptRun {
  const bold = run.bold ?? lvl.bold;
  const italic = run.italic ?? lvl.italic;
  const underline = run.underline ?? lvl.underline;
  const shadow = run.shadow ?? lvl.shadow;
  const sizePt = run.sizePt ?? lvl.sizePt;
  const colorHex = run.colorHex ?? (typeof lvl.color === 'string' ? lvl.color : undefined);
  const fontFamily = run.fontFamily ?? lvl.fontFamily;
  const eastAsianFontFamily = run.eastAsianFontFamily ?? lvl.eastAsianFontFamily;
  const symbolFontFamily = run.symbolFontFamily ?? lvl.symbolFontFamily;
  return {
    ...run,
    ...(bold !== undefined ? { bold } : {}),
    ...(italic !== undefined ? { italic } : {}),
    ...(underline !== undefined ? { underline } : {}),
    ...(shadow !== undefined ? { shadow } : {}),
    ...(symbolFontFamily !== undefined ? { symbolFontFamily } : {}),
    ...(sizePt !== undefined ? { sizePt } : {}),
    ...(colorHex !== undefined ? { colorHex } : {}),
    ...(fontFamily !== undefined ? { fontFamily } : {}),
    ...(eastAsianFontFamily !== undefined ? { eastAsianFontFamily } : {}),
  };
}

function toRun(text: string, props: CharRun | undefined): PptRun {
  if (!props) return { text };
  return {
    text,
    ...(props.bold !== undefined ? { bold: props.bold } : {}),
    ...(props.italic !== undefined ? { italic: props.italic } : {}),
    ...(props.underline !== undefined ? { underline: props.underline } : {}),
    ...(props.shadow !== undefined ? { shadow: props.shadow } : {}),
    ...(props.sizePt ? { sizePt: props.sizePt } : {}),
    ...(typeof props.color === 'string' ? { colorHex: props.color } : {}),
    ...(props.fontFamily ? { fontFamily: props.fontFamily } : {}),
    ...(props.eastAsianFontFamily ? { eastAsianFontFamily: props.eastAsianFontFamily } : {}),
    ...(props.eastAsianLang ? { eastAsianLang: props.eastAsianLang } : {}),
    ...(props.symbolFontFamily ? { symbolFontFamily: props.symbolFontFamily } : {}),
    ...(props.positionPct !== undefined ? { positionPct: props.positionPct } : {}),
    ...(props.link ? { link: props.link } : {}),
  };
}

function sameProps(a: CharRun | undefined, b: CharRun | undefined): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  return (
    a.bold === b.bold &&
    a.italic === b.italic &&
    a.underline === b.underline &&
    a.shadow === b.shadow &&
    a.sizePt === b.sizePt &&
    a.color === b.color &&
    a.fontFamily === b.fontFamily &&
    a.eastAsianFontFamily === b.eastAsianFontFamily &&
    a.eastAsianLang === b.eastAsianLang &&
    a.symbolFontFamily === b.symbolFontFamily &&
    (a.positionPct ?? 0) === (b.positionPct ?? 0) &&
    a.link === b.link
  );
}

// Expand the character runs into a per-character props array, so the paragraph
// splitter can group consecutive equal-property characters into runs.
function expandCharProps(charRuns: ReadonlyArray<CharRun>, textLen: number): Array<CharRun> {
  const out: Array<CharRun> = [];
  for (const run of charRuns) {
    for (let i = 0; i < run.count && out.length < textLen; i++) out.push(run);
  }
  while (out.length < textLen) out.push(charRuns[charRuns.length - 1] ?? { count: 0 });
  return out;
}

/** The same, for the paragraph runs: the run that covers each character. */
function expandParaProps(
  paraRuns: ReadonlyArray<ParaRun>,
  textLen: number,
): Array<ParaRun | undefined> {
  const out: Array<ParaRun | undefined> = [];
  for (const run of paraRuns) {
    for (let i = 0; i < run.count && out.length < textLen; i++) out.push(run);
  }
  while (out.length < textLen) out.push(paraRuns[paraRuns.length - 1]);
  return out;
}

// StyleTextPropAtom (§2.9.1): a paragraph-run section then a character-run
// section, each summing to the text length + 1 (the phantom paragraph
// terminator). Within a run, optional fields follow the masks in the spec's byte
// order (NOT bit-ascending); every present field must be read to stay aligned,
// even the ones we drop. We keep the character bold/italic/underline/size/colour
// and the paragraph alignment/indent level.
function parseStyleTextProp(
  data: Uint8Array,
  textLen: number,
  env: TextEnv | undefined,
): { paraRuns: Array<ParaRun>; charRuns: Array<CharRun> } | undefined {
  const target = textLen + 1;
  let off = 0;

  // --- paragraph runs (§2.9.20 TextPFException) ---
  const paraRuns: Array<ParaRun> = [];
  let consumed = 0;
  while (consumed < target && off + 10 <= data.length) {
    const count = u32(data, off);
    const level = u16(data, off + 4);
    const pf = readPfException(data, off + 6, env?.scheme);
    off = pf.off;
    paraRuns.push({
      count,
      level,
      ...pf.props,
    });
    consumed += count;
    if (count <= 0) break;
  }

  // --- character runs (§2.9.14 TextCFException) ---
  const charRuns: Array<CharRun> = [];
  consumed = 0;
  while (consumed < target && off + 8 <= data.length) {
    const count = u32(data, off);
    const cf = readCfException(data, off + 4, env?.scheme, env?.fonts);
    off = cf.off;
    charRuns.push({ count, ...cf.props });
    consumed += count;
    if (count <= 0) break;
  }

  return paraRuns.length > 0 || charRuns.length > 0 ? { paraRuns, charRuns } : undefined;
}

/**
 * §2.2.20 ParaSpacing before or after a paragraph → points. Below 0 it states a
 * DISTANCE in master units, eight to the point; from 0 a percentage of the
 * line's height, which PowerPoint takes of the paragraph's own size, as it does
 * a slide's `a:spcPct` (see `spacingFromLineFraction`).
 *
 * @param value  The spacing as stated, if it is.
 * @param sizePt The size of the paragraph's first run, or of its mark.
 */
function paraSpacingPt(value: number | undefined, sizePt: number | undefined): number | undefined {
  if (value === undefined) return undefined;
  return value < 0 ? -value / 8 : spacingFromLineFraction(value / 100, sizePt);
}

/**
 * §2.12.2 ColorIndexStruct: red, green, blue, index. An index of 0xFE means the
 * three bytes are the colour; 0 to 7 name a slot of the scheme, and read as "no
 * colour" a run that says "the theme's text colour" fell through to whatever was
 * under it — white-on-blue decks came out black on white. 0xFF states none.
 */
function readColorIndex(d: Uint8Array, off: number): PptColor | undefined {
  const index = off + 4 <= d.length ? d[off + 3]! : 0xff;
  if (index === 0xfe) return hex2(d[off]!) + hex2(d[off + 1]!) + hex2(d[off + 2]!);
  return index < 8 ? index : undefined;
}

// The colour a scheme gives a slot; the slot itself where there is no scheme yet.
function inScheme(color: PptColor, scheme: SchemeColors | undefined): PptColor {
  return typeof color === 'number' ? (scheme?.[color] ?? color) : color;
}

// §2.9.20 TextPFException: a 4-byte mask then the fields whose bits it sets, in
// the spec's byte order (NOT bit-ascending). Every present field is stepped over
// even when it is dropped, or the ones after it read from the wrong place.
function readPfException(
  data: Uint8Array,
  start: number,
  scheme: SchemeColors | undefined,
): { off: number; props: ParaProps } {
  const mask = u32(data, start);
  let off = start + 4;
  const props: ParaProps = {};
  const has = (bit: number): boolean => (mask & bit) !== 0;
  const next = (read: (d: Uint8Array, at: number) => number): number => {
    off += 2;
    return read(data, off - 2);
  };
  // §2.9.22 BulletFlags: each flag counts only where its own PFMasks bit
  // (§2.9.21) says the exception states it.
  if (has(0x0000000f)) {
    const flags = next(u16);
    if (has(0x1)) props.bulletOn = (flags & 0x1) !== 0;
    if (has(0x2)) props.bulletHasFont = (flags & 0x2) !== 0;
    if (has(0x4)) props.bulletHasColor = (flags & 0x4) !== 0;
    if (has(0x8)) props.bulletHasSize = (flags & 0x8) !== 0;
  }
  if (has(0x00000080)) {
    props.bulletCode = next(u16);
    const bullet = bulletCharacter(props.bulletCode);
    if (bullet !== undefined) props.bullet = bullet;
  }
  if (has(0x00000010)) props.bulletFontRef = next(u16);
  if (has(0x00000040)) props.bulletSize = next(i16);
  if (has(0x00000020)) {
    const color = readColorIndex(data, off);
    if (color !== undefined) props.bulletColor = inScheme(color, scheme);
    off += 4;
  }
  if (has(0x00000800)) props.align = next(u16); // textAlignment
  // §2.2.20 ParaSpacing — a SIGNED value with two readings. Negative is a
  // distance in master units, eight to the point; positive is a percentage of
  // the line's height. Measured against LibreOffice on 41246-1.ppt: the
  // master's five body levels state -114, -91, -68, -46, -23 and LO writes
  // 14.26, 11.37, 8.50, 5.75 pt after them, and a lineSpacing of 95 becomes
  // 95 %.
  if (has(0x00001000)) props.lineSpacing = next(i16);
  if (has(0x00002000)) props.spaceBefore = next(i16);
  if (has(0x00004000)) props.spaceAfter = next(i16);
  // §2.9.20 — the indents are MASTER UNITS, 576 to the inch, so eight to the
  // point. `leftMargin` is where the paragraph's body sits and `indent` where
  // its FIRST line starts: a bullet hangs when the first line starts left of
  // the body, which is how every outline level in every deck is set.
  if (has(0x00000100)) props.leftMarginPt = next(i16) / 8;
  if (has(0x00000400)) props.indentPt = next(i16) / 8;
  if (has(0x00008000)) props.defaultTabPt = next(u16) / 8;
  if (has(0x00100000)) {
    // §2.9.24 TabStop: beside a leftMargin its place is counted from that
    // margin. No deck of the corpus has a stop here; rulers hold them.
    const { tabs, end } = readTabStops(data, off);
    const from = props.leftMarginPt ?? 0;
    props.tabs = tabs.map((t) => ({ ...t, positionPt: t.positionPt + from }));
    off = end;
  }
  if (has(0x00010000)) off += 2; // fontAlign
  if (has(0x000e0000)) off += 2; // wrapFlags (charWrap/wordWrap/overflow)
  // §2.9.20 textDirection: 1 right to left, 0 left to right (what LibreOffice
  // writes for a:pPr rtl="1" and rtl="0").
  if (has(0x00200000)) props.rtl = next(u16) === 1;
  return { off, props };
}

// A bullet is stated as a CHARACTER, and most often as one from a symbol font:
// Wingdings 0x6C is the filled circle every deck uses. Left untranslated it
// renders as the letter `l`. A codepoint already in Unicode's own ranges is
// taken as it stands.
function bulletCharacter(code: number): string | undefined {
  if (code === 0) return undefined;
  const ch = String.fromCharCode(code);
  return code < 0x2000 || (code >= 0xf000 && code <= 0xf0ff) ? fromSymbolFont(ch, 'Wingdings') : ch;
}

// §2.2 BulletSize: 25 to 400 per cent, or −4000 to −1 points.
function validBulletSize(size: number): boolean {
  return (size >= 25 && size <= 400) || (size >= -4000 && size <= -1);
}

// A bullet character read in the face that states it: a symbol face's through
// its table, any other face's as the character it is (its private-use U+F0xx
// spelling too), and so where fBulletHasFont is stated without naming a face
// the deck has: the text's own face, or 2cade576's bulletFontRef 90 of four,
// whose `l` LibreOffice draws as the letter. Where nothing says which face, it
// is taken as Wingdings, the face nearly every deck's bullets are in.
function bulletCharacterIn(
  code: number,
  hasFont: boolean | undefined,
  face: string | undefined,
): string | undefined {
  if (code === 0) return undefined;
  const ch = String.fromCharCode(code);
  if (face !== undefined && isSymbolFont(face)) return fromSymbolFont(ch, face);
  if (face !== undefined || hasFont !== undefined) {
    return code >= 0xf000 && code <= 0xf0ff ? String.fromCharCode(code - 0xf000) : ch;
  }
  return bulletCharacter(code);
}

// §2.9.14 TextCFException, read the same way: the mask, then its fields in byte
// order. Keeps bold / italic / underline / size / explicit colour, the faces of
// its Latin, East Asian and symbol text, and how far it stands off the line.
function readCfException(
  data: Uint8Array,
  start: number,
  scheme: SchemeColors | undefined,
  fonts?: ReadonlyArray<string>,
): { off: number; props: CharProps & { pp9rt?: number } } {
  const mask = u32(data, start);
  let off = start + 4;
  const props: CharProps & { pp9rt?: number } = {};
  // fontStyle (CFStyle): present if any style bit (bold/italic/underline/
  // shadow/fehint/kumi/emboss) or the fHasStyle group (bits 10–13) is set.
  if ((mask & 0x00003eb7) !== 0) {
    const style = u16(data, off);
    off += 2;
    // A bit of the mask says its bit of the style is stated, off as well as on.
    if ((mask & 0x1) !== 0) props.bold = (style & 0x1) !== 0;
    if ((mask & 0x2) !== 0) props.italic = (style & 0x2) !== 0;
    if ((mask & 0x4) !== 0) props.underline = (style & 0x4) !== 0;
    if ((mask & 0x10) !== 0) props.shadow = (style & 0x10) !== 0;
    if ((mask & 0x3c00) !== 0) props.pp9rt = (style >> 10) & 0xf;
  }
  if ((mask & 0x00010000) !== 0) {
    props.fontRef = u16(data, off); // an index into the deck's font collection
    off += 2;
  }
  // oldEAFontRef, the face of the run's East Asian text: LibreOffice 26.8 saves
  // a pptx run's `a:ea` here and reads it back as that (our probe pptea, whose
  // MS Mincho, SimSun, 바탕 and PMingLiU each come back as the run's ea face
  // beside its Arial or Times New Roman), and as nothing else.
  let eastAsianRef: number | undefined;
  if ((mask & 0x00200000) !== 0) {
    eastAsianRef = u16(data, off);
    off += 2;
  }
  if ((mask & 0x00400000) !== 0) off += 2; // ansiFontRef
  // symbolFontRef, the face of the characters U+F020 to U+F0FF among the run's
  // words. Unread, 42474-2's "ε8 = 4.0" began with an empty box.
  let symbolRef: number | undefined;
  if ((mask & 0x00800000) !== 0) {
    symbolRef = u16(data, off);
    off += 2;
  }
  if ((mask & 0x00020000) !== 0) {
    const sz = u16(data, off); // fontSize (points)
    off += 2;
    if (sz > 0) props.sizePt = sz;
  }
  if ((mask & 0x00040000) !== 0) {
    const color = readColorIndex(data, off);
    if (color !== undefined) props.color = inScheme(color, scheme);
    off += 4;
  }
  if ((mask & 0x00080000) !== 0) {
    // position: hundredths, 30 a superscript and -25 a subscript.
    const position = off + 2 <= data.length ? (u16(data, off) << 16) >> 16 : 0;
    off += 2;
    if (position >= -100 && position <= 100) props.positionPct = position;
  }
  if (props.fontRef !== undefined) {
    const name = fonts?.[props.fontRef];
    if (name !== undefined && name.length > 0) props.fontFamily = name;
  }
  if (eastAsianRef !== undefined) {
    const name = fonts?.[eastAsianRef];
    if (name !== undefined && name.length > 0) props.eastAsianFontFamily = name;
  }
  if (symbolRef !== undefined) {
    const name = fonts?.[symbolRef];
    if (name !== undefined && name.length > 0) props.symbolFontFamily = name;
  }
  return { off, props };
}

function hex2(n: number): string {
  return n.toString(16).padStart(2, '0').toUpperCase();
}

function decodeUtf16(d: Uint8Array): string {
  let out = '';
  for (let i = 0; i + 1 < d.length; i += 2) out += String.fromCharCode(d[i]! | (d[i + 1]! << 8));
  return out;
}

// Windows-1252 high range (0x80–0x9F); the rest is Latin-1 (== Unicode 0–0xFF).
const CP1252_HIGH = [
  0x20ac, 0x81, 0x201a, 0x192, 0x201e, 0x2026, 0x2020, 0x2021, 0x2c6, 0x2030, 0x160, 0x2039, 0x152,
  0x8d, 0x17d, 0x8f, 0x90, 0x2018, 0x2019, 0x201c, 0x201d, 0x2022, 0x2013, 0x2014, 0x2dc, 0x2122,
  0x161, 0x203a, 0x153, 0x9d, 0x17e, 0x178,
];

function decodeCp1252(d: Uint8Array): string {
  let out = '';
  for (let i = 0; i < d.length; i++) {
    const c = d[i]!;
    out += String.fromCharCode(c >= 0x80 && c <= 0x9f ? CP1252_HIGH[c - 0x80]! : c);
  }
  return out;
}

function u16(d: Uint8Array, off: number): number {
  return (d[off] ?? 0) | ((d[off + 1] ?? 0) << 8);
}
function u32(d: Uint8Array, off: number): number {
  return (
    ((d[off] ?? 0) |
      ((d[off + 1] ?? 0) << 8) |
      ((d[off + 2] ?? 0) << 16) |
      ((d[off + 3] ?? 0) << 24)) >>>
    0
  );
}
function i32(d: Uint8Array, off: number): number {
  return u32(d, off) | 0;
}
function i16(d: Uint8Array, off: number): number {
  const v = u16(d, off);
  return v >= 0x8000 ? v - 0x10000 : v;
}
