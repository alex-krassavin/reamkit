// FlowDoc — the semantic IR tree (ir-design §5), v0.
//
// Everything a reader extracts from the document BYTES, format-neutrally:
// the flow content plus its document-scoped companions (styles, numbering,
// headers/footers, charts, binary resources, metadata). Caller-supplied
// conversion options (fonts, PDF/A profile, signature, …) are deliberately
// NOT part of the tree — they parameterize transforms, not the document.
//
// Stage 6 (closing the v0 deviation): `body` carries FINAL effective
// properties — readers materialize list markers (applyNumbering) and resolve
// the style cascade (resolveBodyStyles) while building the tree. `styles` and
// `numbering` remain as raw round-trip material; render projections must not
// re-apply them (resolving over the empty sheet is the identity).

import type {
  BodyElement,
  Chart,
  Comment,
  DocumentInfo,
  NoteSeparatorKind,
  Numbering,
  NumberingFormat,
  Section,
  SectionProperties,
  ShapeFill,
  StyleSheet,
} from '@/core/document-model';
import type { FontRegistry, GlyphSeg } from '@/core/font';
import type { WordFontEntry } from '@/core/fonts/word-substitute';
import type { ResourceStore } from '@/core/ir/resources';
import type { Pt } from '@/core/ir/units';

/**
 * A face's family as a word processor names it (ECMA-376 §17.8.3.9 `w:font`).
 */
export interface FaceFamily {
  /** The family's own name: `Inter` for `Inter-SemiBold`, `Arial` for `ArialMT`. */
  readonly family: string;
  /** §17.8.3.10 `w:family` — the kind of face, for a reader that has to substitute. */
  readonly generic: 'roman' | 'swiss' | 'modern';
}

/**
 * The outlines a face drew a document's characters with — what a writer needs
 * to EMBED the face, so a reader that lacks it sets the text in the face the
 * source was set in instead of a substitute (ECMA-376 §17.8.1).
 */
export interface FaceOutlines {
  /** Each character (one code point) the document shows in the face → its glyph. */
  readonly glyphs: ReadonlyMap<string, FaceGlyph>;
  /**
   * The pairs the source KERNED the face by: two characters → the adjustment
   * to the first one's advance, in thousandths of an em (negative tightens).
   */
  readonly kerning?: ReadonlyMap<string, number>;
  /**
   * The ligatures the source drew in the face: the letters one glyph stands
   * for ("fi", "ffl") → that glyph.
   */
  readonly ligatures?: ReadonlyMap<string, FaceGlyph>;
  /**
   * OS/2 `fsType` — the embedding the face's licence allows, as its program
   * states it; absent where the program states nothing.
   */
  readonly fsType?: number;
  /** The style the face IS, which is the slot a family embeds it in. */
  readonly bold: boolean;
  readonly italic: boolean;
  /** The program's own name for the face, without a subset tag. */
  readonly postScriptName: string;
  /**
   * The line to set the face in, above and below the baseline, in thousandths
   * of an em — `descent` negative. A reader that reconstructs a page gives the
   * line it measured the page against, so a paragraph set in the face's single
   * spacing lands where the page put it.
   */
  readonly ascent: number;
  readonly descent: number;
  readonly capHeight?: number;
  readonly xHeight?: number;
  /** Degrees counterclockwise from the vertical; a face slanted right is negative. */
  readonly italicAngle: number;
  readonly fixedPitch: boolean;
}

/** One glyph of a {@link FaceOutlines}: what it draws and how far it advances. */
export interface FaceGlyph {
  /** Its contours in a one-unit em, y up, filled by the nonzero rule; empty when blank. */
  readonly outline: ReadonlyArray<GlyphSeg>;
  /** How far the pen moves after it, in thousandths of an em. */
  readonly advance: number;
}

/**
 * The semantic IR tree (ir-design §5): everything a reader extracts from the
 * document bytes, format-neutrally — the flow `body` plus its document-scoped
 * companions (styles, numbering, header/footer bands, notes, charts, binary
 * resources, metadata). Caller-supplied conversion options (fonts, PDF/A
 * profile, signature, …) are deliberately NOT part of the tree; they
 * parameterize transforms, not the document.
 *
 * `body` carries FINAL effective properties — readers materialize list markers
 * and resolve the style cascade while building it — so render projections must
 * not re-apply `styles`/`numbering`, which remain only as round-trip material.
 */
export interface FlowDoc {
  /** Discriminant for {@link SourceDoc} (a FlowDoc passes through projection). */
  readonly kind: 'flow';
  /** The document flow content, carrying resolved, effective properties. */
  readonly body: ReadonlyArray<BodyElement>;
  /** Multi-section page geometry (docx). Empty for single-geometry sources. */
  readonly sections: ReadonlyArray<Section>;
  /** Single-section page geometry (xlsx print setup). */
  readonly section?: SectionProperties;
  /** Resolved style sheet, kept as round-trip material (already folded into `body`). */
  readonly styles: StyleSheet;
  /**
   * Raw numbering definitions (round-trip material). `body` already carries the
   * materialized list markers — readers apply numbering as a FlowDoc transform,
   * so render projections must not re-apply it.
   */
  readonly numbering?: Numbering;
  readonly headersFooters?: ReadonlyMap<string, ReadonlyArray<BodyElement>>;
  /** §17.11 footnotes/endnotes content by id (separator stubs excluded). */
  readonly footnotes?: ReadonlyMap<string, ReadonlyArray<BodyElement>>;
  readonly endnotes?: ReadonlyMap<string, ReadonlyArray<BodyElement>>;
  /**
   * §17.11.11 — the paragraphs the footnote band opens with: the separator over
   * the notes a page starts, and the continuation separator over a note the
   * page before could not hold. Word sets each as text of its own, so its
   * formatting is the band's height. Absent, the layout's own: one line of the
   * default font with a rule in it.
   */
  readonly footnoteSeparators?: ReadonlyMap<NoteSeparatorKind, ReadonlyArray<BodyElement>>;
  /**
   * §17.11.11 — the paragraphs the endnotes open with after the body, and the
   * continuation separator over each page they go on to, the same way.
   */
  readonly endnoteSeparators?: ReadonlyMap<NoteSeparatorKind, ReadonlyArray<BodyElement>>;
  /**
   * §17.11.17 the numerals the footnotes and the endnotes print in, where the
   * document states them. Absent, Word's own: footnotes 1, 2, 3 and endnotes
   * i, ii, iii.
   */
  readonly footnoteFormat?: NumberingFormat;
  readonly endnoteFormat?: NumberingFormat;
  /** §17.13.4 review comments by id, anchored from a run's `commentRef`. */
  readonly comments?: ReadonlyMap<string, Comment>;
  /** Parsed charts keyed by relationship id (ChartBlock.chartRelId). */
  readonly charts?: ReadonlyMap<string, Chart>;
  /** Content-addressed binary resources (images). */
  readonly resources: ResourceStore;
  /** Fonts embedded in the source document itself (docx fontTable), by name. */
  readonly embeddedFonts?: ReadonlyMap<string, FontRegistry>;
  /**
   * §17.8.3 — what the document's font table says of each font it lists, by
   * the font's name in lower case: what Word reads to choose a face for a font
   * it does not have (see `wordSubstituteFont`). Set for a `.docx` and a
   * `.doc`, empty when it has no font table; absent for a document that keeps
   * none of its own.
   */
  readonly fontTable?: ReadonlyMap<string, WordFontEntry>;
  /**
   * The family each face a run names belongs to, where the two are not the
   * same name. A PDF names a FACE — `Inter-SemiBold` — where a word processor
   * names a family and states the weight beside it (`Inter`, bold). The layout
   * finds a document's own program by the face; a writer that hands the text
   * to another program names the family, which is the name that program knows.
   */
  readonly faceFamilies?: ReadonlyMap<string, FaceFamily>;
  /**
   * The outlines of the faces a run names, keyed as {@link faceFamilies} is —
   * for a writer that embeds them (see {@link FaceOutlines}).
   */
  readonly faceOutlines?: ReadonlyMap<string, FaceOutlines>;
  /** Document metadata from docProps/core.xml. */
  readonly info?: DocumentInfo;
  /** Document natural language hint (BCP-47), e.g. for tagged-PDF /Lang. */
  readonly language?: string;
  /**
   * ECMA-376 §17.15.1.35 `w:doNotExpandShiftReturn` — a justified line that
   * ends at a soft line break keeps its natural width.
   */
  readonly doNotExpandShiftReturn?: boolean;
  /**
   * ECMA-376 §17.15.3 `w:footnoteLayoutLikeWW8` — footnotes laid out as Word 6
   * to 97 did: a continuous section begun on a page that holds one stays on
   * it, where Word up to 2010 starts it on the next.
   */
  readonly footnoteLayoutLikeWW8?: boolean;
  /**
   * ECMA-376 §17.15.3 `w:adjustLineHeightInTable` — the lines of a table's cells
   * stand on the document grid (§17.6.5) as the body's do. Without it they do not.
   */
  readonly adjustLineHeightInTable?: boolean;
  /**
   * ECMA-376 §17.15.3 `w:splitPgBreakAndParaMark` — the mark of a paragraph
   * that ends in a page break stands on the page after it, a line of its own,
   * in Word up to 2010; without the setting it stays with the break.
   */
  readonly splitPgBreakAndParaMark?: boolean;
  /**
   * ECMA-376 §17.15.3 `w:doNotUseHTMLParagraphAutoSpacing` — the space after a
   * paragraph and the space before the next add up, where HTML takes the
   * larger. An automatic space is none (see `StyleSheet.statesSpacing`).
   */
  readonly doNotUseHTMLParagraphAutoSpacing?: boolean;
  /**
   * ECMA-376 §17.2.1 `w:background` — the colour every page is painted, when
   * the document asks for one AND §17.15.1.28 `w:displayBackgroundShape` says
   * to draw it.
   */
  readonly pageBackgroundColorHex?: string;
  /**
   * ECMA-376 §17.2.1 — the same background as the FILL it is, when that is more
   * than a flat colour: the `v:background`'s gradient or picture. The colour
   * above stays the flat fallback, for writers that paint only colours.
   */
  readonly pageBackgroundFill?: ShapeFill;
  /**
   * ECMA-376 §17.15.1.38 `w:gutterAtTop` — the binding space `w:pgMar
   * @w:gutter` reserves belongs to the TOP margin rather than the left.
   */
  readonly gutterAtTop?: boolean;
  /**
   * [MS-DOCX] `w:compatSetting` `compatibilityMode` — the version of Word
   * whose layout the document asks for: 15 is Word 2013's, which every Word
   * since sets a new document by. Word opens a document that states none in
   * Compatibility Mode, and forms there none of the OpenType ligatures its
   * faces carry.
   */
  readonly compatibilityMode?: number;
  /**
   * ECMA-376 §17.15.1.25 `w:defaultTabStop` (a `.doc`'s `Dop.dxaTab`) — the
   * interval of the automatic tab stops a tab falls to past the paragraph's
   * own. Absent ⇒ the standard's half inch. Word writes 708 twips in a
   * Russian-locale document, not 720, and every tab past the last explicit
   * stop lands by that.
   */
  readonly defaultTabStopPt?: Pt;
  /**
   * The application whose rules the document is set by: `'word'` for one Word
   * sets — lines as tall as the faces on them make them (§17.3.1.33), table
   * rows as tall as their borders make them (§17.4.38); see the layout's
   * `TypesetBy`. Absent, the layout's flat 1.2× lines and borders that take no
   * room. `'powerpoint'` for a deck: a table cell's word wider than its line
   * is cut after as many characters as fit. `'excel'` for a sheet: the text
   * of its shapes stands on Excel's line of each face.
   */
  readonly typesetBy?: 'word' | 'powerpoint' | 'excel';
  /**
   * `false` where a paragraph's bullet stands on no line, as PowerPoint stands
   * none: a .ppt deck's, which is not `typesetBy: 'powerpoint'` (its boxes and
   * cells are narrower than PowerPoint's, and a word cut there came apart a
   * letter a line) but whose bullets PowerPoint sets as a .pptx's. A bullet at
   * 155, 200 or 400 % of its 20 pt text, or in Wingdings, leaves every line
   * 24 pt below the one before, as with none (probe i9m). A deck that is
   * `typesetBy: 'powerpoint'` stands none either way.
   */
  readonly markersStand?: false;
  /**
   * Every paragraph states its direction, and one that states none runs left
   * to right: WordprocessingML's `w:bidi` (ECMA-376 §17.3.1.6) and the .doc
   * sprmPFBiDi ([MS-DOC] 2.6.2) are off unless set, and Word and LibreOffice
   * set a Hebrew paragraph without them at the left margin. Absent, a
   * paragraph that states no direction takes its first strong character's
   * (UAX #9 P2, P3).
   */
  readonly directionStated?: true;
  /**
   * The document's front floats cover the text under them, as a spreadsheet's
   * drawings cover its cells: a note's box hides the value beside its cell,
   * and a chart the figures it sits on. `'drawings'` says so of the drawings
   * alone: a floating table and a text frame belong to the text, and a drawing
   * covers them too, as in Word. Absent, the text is painted over them all.
   */
  readonly floatsOverText?: true | 'drawings';
}
