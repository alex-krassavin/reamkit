// E-PPTX PX2 — the placeholder cascade (slide → slideLayout → slideMaster).
//
// A slide placeholder shape (p:sp with a p:ph) usually omits its own geometry
// and text formatting, inheriting them from the matching prototype in the
// slide's layout, then the master:
//   * geometry   — the layout placeholder's a:xfrm, else the master's;
//   * the anchor — the layout placeholder's a:bodyPr, else the master's;
//   * text       — three sources over PowerPoint's own 18 pt, nearest last:
//     the master's p:txStyles for the placeholder's family (PowerPoint's own
//     family where the master leaves it out), then the master's and the
//     layout's own prototype a:lstStyle. Each states both a paragraph's shape
//     (alignment, indent, spacing) and its runs' (size, colour, face). The
//     presentation's p:defaultTextStyle (§19.2.1.8) is what a plain text box is
//     written in, and no placeholder takes any of it.
//
// This module builds a resolver from the (already parsed) layout and master
// trees; the slide parser consults it whenever a slide shape lacks its own
// transform or formatting.

import type {
  Alignment,
  ParagraphProperties,
  RunProperties,
  TabStop,
  TextColumns,
} from '@/core/document-model';
import type { BulletPicture, BulletPictures } from '@/core/drawingml/picture-bullet';
import type { ColorResolver } from '@/core/drawingml/colors';
import type { ThemeFonts } from '@/core/drawingml/theme-parser';
import type { PoNode } from '@/core/po-helpers';
import type { PlaceholderRef, ShapeBoxEmu } from '@/pptx/sp-helpers';
import type { TextStyleTag } from '@/pptx/powerpoint-text-styles';

import type { Pt } from '@/core/ir';
import { emuToPt, pt } from '@/core/ir';
import { resolveColorNode } from '@/core/drawingml/colors';
import { poAttr, poChildren, poIntAttr, poIs, poPercentAttr } from '@/core/po-helpers';
import { layerRunProps, parsePh, parseXfrmBox, rPrToRunProps } from '@/pptx/sp-helpers';

/**
 * The placeholder cascade (PX2): the resolver a slide parser consults whenever a
 * slide placeholder shape (`p:sp` with a `p:ph`) lacks its own geometry or run
 * formatting, supplying the inherited values from the slide's layout, then its
 * master.
 */
export interface PlaceholderCascade {
  /** The inherited EMU box for a slide placeholder without its own `a:xfrm`. */
  readonly geometryFor: (ph: PlaceholderRef) => ShapeBoxEmu | undefined;
  /**
   * The inherited run formatting for a paragraph at the given 0-based outline
   * level. Without a placeholder this is the presentation's default text style
   * — what an ordinary text box on a slide is written in.
   */
  readonly defaultsFor: (ph: PlaceholderRef | undefined, level: number) => RunProperties;
  /** The inherited paragraph shape at that level: alignment, indent, spacing. */
  readonly paragraphDefaultsFor: (
    ph: PlaceholderRef | undefined,
    level: number,
  ) => ParagraphProperties;
  /** The bullet that level inherits, which a paragraph states only to change. */
  readonly bulletFor: (ph: PlaceholderRef | undefined, level: number) => LevelBullet | undefined;
  /**
   * The space around a paragraph that level states as a FRACTION of a line,
   * unresolved. {@link paragraphDefaultsFor} resolves it against the level's
   * own size; a paragraph whose text is set at another size resolves it
   * against that, as PowerPoint does: 20 % before 18 pt text is 4.32 pt under
   * a body style of 32 pt (probe i8k).
   */
  readonly spacingFractionsFor: (
    ph: PlaceholderRef | undefined,
    level: number,
  ) => { readonly before?: number; readonly after?: number } | undefined;
  /**
   * The vertical anchor the placeholder's prototype states (`a:bodyPr@anchor`),
   * the layout's before the master's, for a shape that states none itself.
   */
  readonly anchorFor: (ph: PlaceholderRef) => 't' | 'ctr' | 'b' | undefined;
  /** What the prototypes state of the columns of its text, each part by the nearest that does. */
  readonly columnsFor: (ph: PlaceholderRef) => StatedColumns;
  /**
   * The prototypes' own `p:spPr`, nearest first — the layout's, then the
   * master's — for the properties a slide placeholder inherits rather than
   * states: its fill, its outline, its geometry.
   *
   * A CHAIN and not one node, because the inheritance is per property. The
   * layout's prototype may state a box and nothing else, and the fill then
   * comes from the master: tdf104015's title is red in every reader and was a
   * bare outline here, because the layout's `p:spPr` existed and stopped the
   * search.
   */
  readonly shapePropsFor: (ph: PlaceholderRef) => ReadonlyArray<PoNode>;
  /**
   * The cascade the text of a table cell takes, whatever placeholder it is
   * asked about: the master's `p:otherStyle` over PowerPoint's own 18 pt, and
   * none of the deck's `p:defaultTextStyle`, which only a text box takes.
   * PowerPoint sets a cell's text at otherStyle's 20 pt where bodyStyle says 24
   * and the deck default 16 (probe i6b), aligned as otherStyle says, and at
   * 18 pt when otherStyle names no size and the deck default says 16 (i6c).
   */
  readonly tableCells: PlaceholderCascade;
  /**
   * This cascade with a shape's own `a:lstStyle` laid over it as the nearest
   * level style, under what the shape's paragraphs and runs state themselves.
   * The run properties the shape's `p:style` or its table's style gives its
   * text come between the two: PowerPoint sets a text box's own list at 28 pt
   * and red over a font reference that says white, a body placeholder's at
   * 14 pt, right and without its bullet, and a table cell's at 28 pt,
   * centred, while a run's own size and colour still win (probes i8l, i8o).
   *
   * @param list     The shape's or the cell's `a:lstStyle`.
   * @param styleRun What the shape's or the table's style gives its text.
   * @param bullets  The pictures of its own part, for its bullets.
   * @returns The cascade its text is set in.
   */
  readonly withOwnList: (
    list: PoNode,
    styleRun?: RunProperties,
    bullets?: BulletPictures,
  ) => PlaceholderCascade;
}

/** One level of a text style: how its paragraphs sit and how their runs read. */
interface LevelStyle {
  readonly run: RunProperties;
  readonly paragraph: ParagraphProperties;
  readonly bullet?: LevelBullet;
  /**
   * §21.1.2.2.9/.10 — the space around the paragraph stated as a FRACTION of a
   * line rather than a distance. A fraction of WHAT is only known once the
   * levels have merged and the size is settled, so it travels this far raw.
   */
  readonly spacingPct?: { readonly before?: number; readonly after?: number };
}

/**
 * §21.1.2.4.4/.5/.6 — the bullet a level declares: none at all, a literal
 * character, a picture, or a number that counts. A slide paragraph states one
 * only where it differs from this: themes.pptx's second slide writes one bare line, and
 * the dot in front of it is the master's body style, nine levels up.
 */
export interface LevelBullet {
  /** What it draws: nothing at all, a character, a picture, or a number that counts. */
  readonly kind?: 'none' | 'char' | 'picture' | 'autoNum';
  /**
   * `a:buChar` — the character as the file writes it (see {@link bulletText}),
   * to be read out of {@link face} where it is drawn.
   */
  readonly char?: string;
  /** §21.1.2.4.5 `a:buFont` — the face the character is stated in. */
  readonly face?: string;
  /** `a:buFontTx` — stated in the face of its text, whatever a level above says. */
  readonly faceFollowsText?: true;
  /**
   * §21.1.2.4.2 `a:buBlip` — the picture it draws, or `undefined` for one that
   * cannot be read. Read where a paragraph is led by it, and not before.
   */
  readonly picture?: () => BulletPicture | undefined;
  /** `a:buAutoNum @type`/`@startAt` — the numbering and where it starts. */
  readonly type?: string;
  readonly startAt?: number;
  /** §21.1.2.4.2/.3 — its size, as a fraction of the text or in points. */
  readonly sizePct?: number;
  readonly sizePts?: number;
  /** §21.1.2.4.1 `a:buClr` — the colour it is drawn in, when it has its own. */
  readonly colorHex?: string;
  /** `a:buClrTx` — drawn in the colour of its text, whatever a level above says. */
  readonly colorFollowsText?: true;
  /** `a:buSzTx` — drawn at the size of its text, whatever a level above says. */
  readonly sizeFollowsText?: true;
}

/**
 * `next` over `base`, part by part. The character, the size and the colour
 * each inherit on their own; but the size is ONE property in three spellings
 * (the text's, a fraction of it, points), the colour one in two (the text's
 * or its own) and so is the face, and the nearer level's spelling replaces
 * whatever it inherits.
 * Kept apart, a paragraph's `a:buClrTx` under a level's yellow bullet left
 * tdf103477's dots yellow, where PowerPoint draws them in the text's colour
 * (probe i8q: `use text color` true). The face the same: a paragraph's
 * `a:buFontTx` under a level's Wingdings "l" draws a letter l in the text's
 * face, and a paragraph's own "n" under it a Wingdings square (probe i9k).
 *
 * @param base The bullet inherited.
 * @param next The bullet the nearer level or the paragraph states.
 * @returns The two merged, or whichever there is.
 */
export function mergeBullet(
  base: LevelBullet | undefined,
  next: LevelBullet | undefined,
): LevelBullet | undefined {
  if (!base || !next) return next ?? base;
  const size =
    next.sizePct !== undefined || next.sizePts !== undefined || next.sizeFollowsText ? next : base;
  const color = next.colorHex !== undefined || next.colorFollowsText ? next : base;
  const face = next.face !== undefined || next.faceFollowsText ? next : base;
  const kind = next.kind !== undefined ? next : base;
  return {
    ...(kind.kind !== undefined ? { kind: kind.kind } : {}),
    ...(kind.char !== undefined ? { char: kind.char } : {}),
    ...(kind.picture !== undefined ? { picture: kind.picture } : {}),
    ...(kind.type !== undefined ? { type: kind.type } : {}),
    ...(kind.startAt !== undefined ? { startAt: kind.startAt } : {}),
    ...(size.sizePct !== undefined ? { sizePct: size.sizePct } : {}),
    ...(size.sizePts !== undefined ? { sizePts: size.sizePts } : {}),
    ...(size.sizeFollowsText ? { sizeFollowsText: true as const } : {}),
    ...(color.colorHex !== undefined ? { colorHex: color.colorHex } : {}),
    ...(color.colorFollowsText ? { colorFollowsText: true as const } : {}),
    ...(face.face !== undefined ? { face: face.face } : {}),
    ...(face.faceFollowsText ? { faceFollowsText: true as const } : {}),
  };
}

/**
 * The characters PowerPoint for Mac knows as bullets, as written in the file:
 * the Unicode bullets and the Wingdings ones (`l` ●, `n` ■, `u` ◆, `v` ❖,
 * `Ø` ➢, `ü` ✓, and `p`), whatever face the bullet names. Measured over every
 * printable ASCII and Latin-1 character and a dozen others (probes i9f, i9i,
 * i9j); none other was found.
 */
const POWERPOINT_BULLETS: ReadonlySet<string> = new Set([
  '\u2022',
  '\u2023',
  '\u2043',
  '\u25e6',
  'l',
  'n',
  'p',
  'u',
  'v',
  '\u00d8',
  '\u00fc',
]);

/**
 * §21.1.2.4.3 `a:buChar @char` as PowerPoint draws it. A string that begins
 * with a bullet PowerPoint knows is that one character, and any other is drawn
 * whole: the text after "••", "•••" and "•A" starts where it starts after "•",
 * and after "AA", "AB" and "A•" where both characters end (probes i9f, i9i,
 * i9j). Kept whole, customGeo's SmartArt led every item with two dots.
 *
 * @param stated The attribute as written.
 * @returns The characters drawn.
 */
function bulletText(stated: string): string {
  const first = Array.from(stated)[0];
  return first !== undefined && POWERPOINT_BULLETS.has(first) ? first : stated;
}

/**
 * What an `a:pPr` (or an `a:lvlNpPr`, the same vocabulary) says about its
 * bullet — each part on its own, because a paragraph may restate the SIZE and
 * leave the character to its level.
 *
 * @param pPr      The paragraph-properties node.
 * @param colors   The colour resolver, for `a:buClr`.
 * @param pictures The pictures of the node's own part, for `a:buBlip`.
 * @returns What it states, or `undefined` when it says nothing about bullets.
 */
export function parseBullet(
  pPr: PoNode | undefined,
  colors?: ColorResolver,
  pictures?: BulletPictures,
): LevelBullet | undefined {
  if (!pPr) return undefined;
  const child = (tag: string): PoNode | undefined => poChildren(pPr).find((c) => poIs(c, tag));
  const pct = poPercentAttr(child('a:buSzPct'), 'val', 1000);
  const pts = poIntAttr(child('a:buSzPts'), 'val');
  const clr = child('a:buClr');
  const colorHex =
    clr && colors
      ? poChildren(clr)
          .map((c) => resolveColorNode(c, colors))
          .find((hex) => hex !== undefined)
      : undefined;
  const face = poAttr(child('a:buFont'), 'typeface');
  const size: LevelBullet = {
    ...(pct !== undefined ? { sizePct: pct / 100000 } : {}),
    ...(pts !== undefined ? { sizePts: pts / 100 } : {}),
    ...(child('a:buSzTx') ? { sizeFollowsText: true as const } : {}),
    ...(colorHex !== undefined ? { colorHex } : {}),
    ...(child('a:buClrTx') ? { colorFollowsText: true as const } : {}),
    ...(face !== undefined ? { face } : {}),
    ...(child('a:buFontTx') ? { faceFollowsText: true as const } : {}),
  };
  const buChar = child('a:buChar');
  const buAuto = child('a:buAutoNum');
  const buBlip = child('a:buBlip');
  const blip = buBlip && poChildren(buBlip).find((c) => poIs(c, 'a:blip'));
  const embed = poAttr(blip, 'embed') ?? '';
  const kind: LevelBullet | undefined = poChildren(pPr).some((c) => poIs(c, 'a:buNone'))
    ? { kind: 'none' }
    : buChar
      ? { kind: 'char', char: bulletText(poAttr(buChar, 'char') ?? '•') }
      : buAuto
        ? {
            kind: 'autoNum',
            type: poAttr(buAuto, 'type') ?? 'arabicPeriod',
            startAt: poIntAttr(buAuto, 'startAt') ?? 1,
          }
        : buBlip
          ? { kind: 'picture', picture: () => pictures?.(embed) }
          : undefined;
  const out = { ...size, ...kind };
  return Object.keys(out).length > 0 ? out : undefined;
}

type StyleCategory = 'title' | 'body' | 'other';

/** What one `a:bodyPr` states of the columns of its text (see `TextColumns`). */
export type StatedColumns = Partial<TextColumns>;

/**
 * Reads §21.1.2.1.1 `a:bodyPr @numCol`, `@spcCol` and `@rtlCol`.
 *
 * @param bodyPr The body's properties.
 * @returns What they state, 1 for text in one column.
 */
export function statedColumns(bodyPr: PoNode | undefined): StatedColumns {
  const count = poIntAttr(bodyPr, 'numCol');
  const gap = poIntAttr(bodyPr, 'spcCol');
  const rtl = poAttr(bodyPr, 'rtlCol');
  return {
    ...(count !== undefined ? { count: Math.min(Math.max(count, 1), MAX_COLUMNS) } : {}),
    ...(gap !== undefined ? { gap: emuToPt(Math.max(gap, 0)) } : {}),
    ...(rtl !== undefined ? { rightToLeft: rtl === '1' || rtl === 'true' } : {}),
  };
}

/** The most ST_TextColumnCount has. */
const MAX_COLUMNS = 16;

interface ParsedPlaceholder {
  readonly ref: PlaceholderRef;
  readonly box?: ShapeBoxEmu;
  /** The prototype's `p:spPr` — its fill, outline and geometry. */
  readonly spPr?: PoNode;
  /** The prototype's own `a:lstStyle`, per level. */
  readonly levels: ReadonlyArray<LevelStyle>;
  /** `a:bodyPr@anchor` — where the text sits vertically in the box. */
  readonly anchor?: 't' | 'ctr' | 'b';
  readonly columns: StatedColumns;
}

// §19.3.1.* — p:ph @type buckets onto one of the master's three text-style
// families. Absent type defaults to 'obj' (a content placeholder → body).
function categoryOf(type: string | undefined): StyleCategory {
  if (type === 'title' || type === 'ctrTitle') return 'title';
  if (type === undefined || type === 'body' || type === 'subTitle' || type === 'obj') return 'body';
  return 'other';
}

/**
 * Build a {@link PlaceholderCascade} from a slide's already-parsed layout and
 * master trees: it resolves a placeholder's inherited geometry (the layout's
 * matching `a:xfrm`, else the master's) and per-level default run formatting (the
 * master's `p:txStyles`).
 *
 * @param layoutTree The parsed `p:sldLayout` part.
 * @param masterTree The parsed `p:sldMaster` part, when present.
 * @param colors     The deck's colour resolver, for scheme colours in the text styles.
 * @param deckDefaults The presentation's own default text style, which a plain text box takes.
 * @param themeFonts The theme's font scheme, for the `+mn-lt` tokens.
 * @param ownStyle   PowerPoint's own definition of a `p:txStyles` family, for
 *                   one the master leaves out.
 * @param pictures   The bullets' pictures, by the relationships of the layout
 *                   and of the master.
 */
export function buildPlaceholderCascade(
  layoutTree: ReadonlyArray<PoNode>,
  masterTree: ReadonlyArray<PoNode> | undefined,
  colors: ColorResolver,
  deckDefaults: ReadonlyArray<LevelStyle> = [],
  themeFonts?: ThemeFonts,
  ownStyle?: (tag: TextStyleTag) => PoNode | undefined,
  pictures?: { readonly layout?: BulletPictures; readonly master?: BulletPictures },
): PlaceholderCascade {
  const layoutPhs = collectPlaceholders(
    layoutTree,
    'p:sldLayout',
    colors,
    themeFonts,
    pictures?.layout,
  );
  const masterPhs = masterTree
    ? collectPlaceholders(masterTree, 'p:sldMaster', colors, themeFonts, pictures?.master)
    : [];
  const txStyles = collectTxStyles(
    masterTree ?? [],
    colors,
    themeFonts,
    ownStyle,
    pictures?.master,
  );
  // A slide placeholder finds its layout's by idx, and the layout's finds the
  // master's by TYPE: the two number their placeholders on their own, and a
  // master numbers its date, footer and slide number 2 to 4, the idx a Two
  // Content or Comparison layout gives its content. Matched by idx, an obj at
  // idx 2 had taken the date's 10 pt, red and right alignment where PowerPoint
  // sets it in the body style (probe i8j; customGeo's slide 42 had lost the
  // body's space between paragraphs to the date's 0 pt).
  const masterOf = (ph: PlaceholderRef): ParsedPlaceholder | undefined =>
    matchByType(masterPhs, matchPlaceholder(layoutPhs, ph)?.ref ?? ph);

  // Both start from PowerPoint's own 18 pt. A plain text box is written in the
  // deck's default over that, and at a level the default leaves empty in 18 pt
  // where its first level says 16 (probe i8c). A placeholder takes none of the
  // deck's default: the master's family style, then the two prototypes' own
  // lists, nearest last, each stating only what it changes. Under a title
  // style that gives its second level no indent, PowerPoint centres a
  // level-two title on its box, where the deck default's 36 pt marL had
  // pushed it half that to the right (probe i8a, the aascu cooper deck's
  // slide 13); with the master's levels empty, a title or body placeholder is
  // left-aligned, 18 pt, black and unindented where the deck default says
  // centred, 16 pt, green, Georgia and 36 pt in, all of which a text box on
  // the same slide takes (i8b).
  const layersAt: LayersAt = (ph, level) =>
    ph
      ? [
          POWERPOINT_TEXT_FLOOR,
          at(txStyles[categoryOf(ph.type)], level),
          at(masterOf(ph)?.levels ?? [], level),
          at(matchPlaceholder(layoutPhs, ph)?.levels ?? [], level),
        ]
      : [POWERPOINT_TEXT_FLOOR, at(deckDefaults, level)];
  const cellLayersAt: LayersAt = (_ph, level) => [POWERPOINT_TEXT_FLOOR, at(txStyles.other, level)];

  const shapes = {
    geometryFor(ph: PlaceholderRef) {
      return matchPlaceholder(layoutPhs, ph)?.box ?? masterOf(ph)?.box;
    },
    anchorFor(ph: PlaceholderRef) {
      return matchPlaceholder(layoutPhs, ph)?.anchor ?? masterOf(ph)?.anchor;
    },
    columnsFor(ph: PlaceholderRef) {
      return { ...masterOf(ph)?.columns, ...matchPlaceholder(layoutPhs, ph)?.columns };
    },
    shapePropsFor(ph: PlaceholderRef) {
      const chain = [matchPlaceholder(layoutPhs, ph)?.spPr, masterOf(ph)?.spPr];
      return chain.filter((n): n is PoNode => n !== undefined);
    },
  };
  // One cascade per way of finding a level's layers. A shape's own list is one
  // more layer on top, with its style's run properties under it.
  const cascadeOf = (layers: LayersAt): PlaceholderCascade => ({
    ...shapes,
    ...textOf((ph, level) => merge(layers(ph, level))),
    get tableCells() {
      return tableCells;
    },
    withOwnList(list, styleRun, bullets) {
      const own = parseLevelStyles(list, colors, themeFonts, bullets);
      const style: ReadonlyArray<LevelStyle> = styleRun ? [{ run: styleRun, paragraph: {} }] : [];
      return cascadeOf((ph, level) => [...layers(ph, level), ...style, at(own, level)]);
    },
  });
  const tableCells: PlaceholderCascade = cascadeOf(cellLayersAt);
  return cascadeOf(layersAt);
}

// The level styles a paragraph's formatting is merged from, farthest first.
type LayersAt = (ph: PlaceholderRef | undefined, level: number) => ReadonlyArray<LevelStyle>;

// The three text questions a cascade answers, from one way of finding a level.
function textOf(
  styleAt: (ph: PlaceholderRef | undefined, level: number) => LevelStyle,
): Pick<
  PlaceholderCascade,
  'defaultsFor' | 'paragraphDefaultsFor' | 'bulletFor' | 'spacingFractionsFor'
> {
  return {
    defaultsFor: (ph, level) => styleAt(ph, level).run,
    paragraphDefaultsFor: (ph, level) => styleAt(ph, level).paragraph,
    bulletFor: (ph, level) => styleAt(ph, level).bullet,
    spacingFractionsFor: (ph, level) => styleAt(ph, level).spacingPct,
  };
}

function merge(layers: ReadonlyArray<LevelStyle>): LevelStyle {
  const merged = layers.reduce(mergeLevels, EMPTY_LEVEL);
  return merged.spacingPct === undefined ? merged : withResolvedSpacing(merged);
}

/**
 * What PowerPoint sets a text box's, a placeholder's or a table cell's text at
 * when nothing above it names a size (probes i6c, i8b, i8c).
 */
const POWERPOINT_TEXT_FLOOR: LevelStyle = { run: { fontSizePt: pt(18) }, paragraph: {} };

const EMPTY_LEVEL: LevelStyle = { run: {}, paragraph: {} };

/**
 * §21.1.2.2.9/.10 — the space a paragraph states as a FRACTION of a line, in
 * points.
 *
 * A "line" here is the paragraph's own text at its natural height, which is the
 * size times the same 1.2 the layout gives an unstated line. A level that
 * states the fraction and leaves the size to another level is resolved once
 * they have merged, which is why this is not read where the fraction is.
 *
 * @param pct      The fraction, `0..n` (20% arrives as 0.2).
 * @param sizePt   The paragraph's resolved font size.
 * @returns The distance, or `undefined` when the size is not known.
 */
export function spacingFromLineFraction(
  pct: number | undefined,
  sizePt: number | undefined,
): Pt | undefined {
  if (pct === undefined || sizePt === undefined) return undefined;
  return pt(pct * sizePt * NATURAL_LINE);
}

/** What the layout gives a line of text with nothing said about its height. */
const NATURAL_LINE = 1.2;

// The merged level with its line-fraction spacing turned into distances. A
// fraction the size cannot resolve is dropped rather than guessed at.
function withResolvedSpacing(level: LevelStyle): LevelStyle {
  const size = level.run.fontSizePt;
  const before = spacingFromLineFraction(level.spacingPct?.before, size);
  const after = spacingFromLineFraction(level.spacingPct?.after, size);
  if (before === undefined && after === undefined) return level;
  return {
    ...level,
    paragraph: {
      ...level.paragraph,
      ...(before !== undefined ? { spacingBefore: before } : {}),
      ...(after !== undefined ? { spacingAfter: after } : {}),
    },
  };
}

/** The style at `level`, clamped to the list — a deeper level keeps the last. */
function at(levels: ReadonlyArray<LevelStyle>, level: number): LevelStyle {
  if (levels.length === 0) return EMPTY_LEVEL;
  return levels[Math.min(Math.max(level, 0), levels.length - 1)] ?? EMPTY_LEVEL;
}

/** `next` over `base` — a layer states only what it changes. */
function mergeLevels(base: LevelStyle, next: LevelStyle): LevelStyle {
  // Each PART of a bullet inherits on its own: a level may restate the size and
  // leave the character to the one above it.
  const bullet = mergeBullet(base.bullet, next.bullet);
  // A side's space is one property in two spellings, and the nearer level's
  // replaces what it inherits in either: points a prototype states over the
  // body style's fraction are what PowerPoint sets (probe i8h2). The fraction
  // keeps a field of its own until the size is known, so points stated here
  // must drop the one from below, or it is resolved over them.
  const pointsBefore = next.paragraph.spacingBefore !== undefined;
  const pointsAfter = next.paragraph.spacingAfter !== undefined;
  const inherited = base.spacingPct && {
    ...(base.spacingPct.before !== undefined && !pointsBefore
      ? { before: base.spacingPct.before }
      : {}),
    ...(base.spacingPct.after !== undefined && !pointsAfter
      ? { after: base.spacingPct.after }
      : {}),
  };
  const spacingPct =
    (inherited && Object.keys(inherited).length > 0) || next.spacingPct
      ? { ...inherited, ...next.spacingPct }
      : undefined;
  return {
    run: layerRunProps(base.run, next.run),
    paragraph: { ...base.paragraph, ...next.paragraph },
    ...(bullet ? { bullet } : {}),
    ...(spacingPct ? { spacingPct } : {}),
  };
}

/**
 * `a:lstStyle` (or a `p:txStyles` family) → its nine levels. Shared by the
 * deck's default text style, the master's families and a prototype's own list,
 * which are the same vocabulary written in different places.
 *
 * @param list   The `a:lstStyle` / `p:titleStyle` / … node.
 * @param colors The deck's colour resolver.
 * @param themeFonts The theme's font scheme, for the `+mn-lt` tokens.
 * @param pictures   The pictures of the part the node stands in, for its bullets.
 * @returns The nine levels, or an empty list when there is no such node.
 */
export function parseLevelStyles(
  list: PoNode | undefined,
  colors: ColorResolver,
  themeFonts?: ThemeFonts,
  pictures?: BulletPictures,
): Array<LevelStyle> {
  if (!list) return [];
  const out: Array<LevelStyle> = [];
  for (let lvl = 1; lvl <= 9; lvl++) {
    const lvlPr = poChildren(list).find((c) => poIs(c, `a:lvl${String(lvl)}pPr`));
    const defRPr = lvlPr ? poChildren(lvlPr).find((c) => poIs(c, 'a:defRPr')) : undefined;
    const bullet = parseBullet(lvlPr, colors, pictures);
    const spacingPct = spacingFractions(lvlPr);
    out.push({
      run: rPrToRunProps(defRPr, colors, themeFonts),
      paragraph: pPrToParagraphProps(lvlPr),
      ...(bullet ? { bullet } : {}),
      ...(spacingPct ? { spacingPct } : {}),
    });
  }
  return out;
}

const ALGN: Readonly<Record<string, Alignment>> = {
  l: 'left',
  ctr: 'center',
  r: 'right',
  just: 'both',
  dist: 'distribute',
};

/**
 * A level's paragraph shape — §21.1.2.2.7 `@algn`, `@marL`/`@indent`, and the
 * space around and between its lines.
 *
 * Both spacings come in two spellings: `a:spcPts` is a distance (hundredths of
 * a point) and `a:spcPct` a FRACTION of a line (thousandths of a percent). Only
 * the distance was read, so a deck that spaces its bullets the usual way — by
 * fraction — set them solid.
 */
export function pPrToParagraphProps(lvlPr: PoNode | undefined): ParagraphProperties {
  if (!lvlPr) return {};
  const algn = poAttr(lvlPr, 'algn');
  const rtl = poAttr(lvlPr, 'rtl');
  const marL = poIntAttr(lvlPr, 'marL');
  const marR = poIntAttr(lvlPr, 'marR');
  const indent = poIntAttr(lvlPr, 'indent');
  return {
    ...tabProps(lvlPr),
    // The side the level names, and (§21.1.2.2.7 `@rtl`) the direction it
    // reads in; slide-parser turns the two into a paragraph's start and end.
    ...(algn !== undefined && ALGN[algn] ? { alignment: ALGN[algn] } : {}),
    ...(rtl !== undefined ? { bidi: rtl === '1' || rtl === 'true' } : {}),
    ...(marL !== undefined ? { indentLeft: emuToPt(marL) } : {}),
    // `@marR` stands in from the paragraph's END: the right of a paragraph
    // read left to right, the left of one read right to left (probes i8o, rd3).
    ...(marR !== undefined ? { indentRight: emuToPt(marR) } : {}),
    ...(indent !== undefined ? { indentFirstLine: emuToPt(indent) } : {}),
    ...spacingPt(lvlPr, 'a:spcBef', 'spacingBefore'),
    ...spacingPt(lvlPr, 'a:spcAft', 'spacingAfter'),
    ...lineSpacing(lvlPr),
  };
}

/** How far apart a slide's automatic tab stops are where nothing says: an inch (probe i10a C1). */
export const DEFAULT_TAB_PT = pt(72);

const TAB_ALIGN: Readonly<Record<string, TabStop['alignment']>> = {
  l: 'left',
  ctr: 'center',
  r: 'right',
  dec: 'decimal',
};

/**
 * §21.1.2.2.14 `a:tabLst` and §21.1.2.2.7 `@defTabSz` — where a paragraph's
 * tabs go: to the stops it lists, counted from the left of the text area and
 * not from its margin, then to every multiple of the default size (probes i10a
 * C1 to C9, i10b F1 to F3).
 *
 * @param pPr The paragraph properties (a level's or a paragraph's own).
 * @returns What the node states of the two. A list, even an empty one, stands
 *          in for an inherited one whole (as LibreOffice has it; not measured).
 */
export function tabProps(pPr: PoNode | undefined): ParagraphProperties {
  if (!pPr) return {};
  const size = poIntAttr(pPr, 'defTabSz');
  const list = poChildren(pPr).find((c) => poIs(c, 'a:tabLst'));
  const tabs = list
    ? poChildren(list)
        .filter((c) => poIs(c, 'a:tab'))
        .map(
          (c): TabStop => ({
            positionPt: emuToPt(poIntAttr(c, 'pos') ?? 0),
            alignment: TAB_ALIGN[poAttr(c, 'algn') ?? 'l'] ?? 'left',
          }),
        )
        .sort((a, b) => a.positionPt - b.positionPt)
    : undefined;
  return {
    ...(size !== undefined && size > 0 ? { defaultTabStopPt: emuToPt(size) } : {}),
    ...(tabs ? { tabs } : {}),
  };
}

/**
 * §21.1.2.2.5 `a:lnSpc` — the height of each line: a fraction of the natural
 * one (`a:spcPct`) or a distance (`a:spcPts`).
 *
 * The model states a multiple the way §17.3.1.33 does — 12pt under the `auto`
 * rule IS single — so a fraction needs no font size to express, which is why
 * this resolves here and the paragraph SPACING has to wait for the size.
 *
 * @param pPr The paragraph properties (a level's or a paragraph's own).
 * @returns The line spacing, or nothing when the node states none.
 */
export function lineSpacing(pPr: PoNode | undefined): ParagraphProperties {
  const holder = pPr ? poChildren(pPr).find((c) => poIs(c, 'a:lnSpc')) : undefined;
  if (!holder) return {};
  const pctVal = poPercentAttr(
    poChildren(holder).find((c) => poIs(c, 'a:spcPct')),
    'val',
    1000,
  );
  if (pctVal !== undefined && pctVal > 0) {
    return { spacingLine: pt((pctVal / 100000) * 12), spacingLineRule: 'auto' };
  }
  const ptsVal = poIntAttr(
    poChildren(holder).find((c) => poIs(c, 'a:spcPts')),
    'val',
  );
  if (ptsVal !== undefined && ptsVal > 0) {
    return { spacingLine: pt(ptsVal / 100), spacingLineRule: 'exact' };
  }
  return {};
}

/**
 * §21.1.2.2.9/.10 — the fraction of a line a paragraph puts before and after
 * itself, when it states one. The distance form is read beside it; this is what
 * the caller must still resolve against the size.
 *
 * @param pPr The paragraph properties.
 * @returns The two fractions (`0..n`), each present only when stated.
 */
export function spacingFractions(
  pPr: PoNode | undefined,
): { readonly before?: number; readonly after?: number } | undefined {
  const frac = (tag: string): number | undefined => {
    const holder = pPr ? poChildren(pPr).find((c) => poIs(c, tag)) : undefined;
    const pctNode = holder ? poChildren(holder).find((c) => poIs(c, 'a:spcPct')) : undefined;
    const val = pctNode ? poPercentAttr(pctNode, 'val', 1000) : undefined;
    return val === undefined || val < 0 ? undefined : val / 100000;
  };
  const [before, after] = [frac('a:spcBef'), frac('a:spcAft')];
  if (before === undefined && after === undefined) return undefined;
  return { ...(before !== undefined ? { before } : {}), ...(after !== undefined ? { after } : {}) };
}

// a:spcBef/a:spcAft → the points it states, when it states points.
function spacingPt(
  lvlPr: PoNode,
  tag: string,
  key: 'spacingBefore' | 'spacingAfter',
): ParagraphProperties {
  const holder = poChildren(lvlPr).find((c) => poIs(c, tag));
  const pts = holder ? poChildren(holder).find((c) => poIs(c, 'a:spcPts')) : undefined;
  const val = pts ? poIntAttr(pts, 'val') : undefined;
  return val === undefined ? {} : { [key]: pt(val / 100) };
}

// Collect every placeholder shape (with its optional geometry) from a layout or
// master shape tree, in document order.
function collectPlaceholders(
  tree: ReadonlyArray<PoNode>,
  root: 'p:sldLayout' | 'p:sldMaster',
  colors: ColorResolver,
  themeFonts?: ThemeFonts,
  pictures?: BulletPictures,
): Array<ParsedPlaceholder> {
  const sld = tree.find((n) => poIs(n, root));
  const cSld = sld ? poChildren(sld).find((c) => poIs(c, 'p:cSld')) : undefined;
  const spTree = cSld ? poChildren(cSld).find((c) => poIs(c, 'p:spTree')) : undefined;
  if (!spTree) return [];
  const out: Array<ParsedPlaceholder> = [];
  for (const sp of poChildren(spTree)) {
    if (!poIs(sp, 'p:sp')) continue;
    const ref = parsePh(sp);
    if (!ref) continue;
    const spPr = poChildren(sp).find((c) => poIs(c, 'p:spPr'));
    const box = parseXfrmBox(spPr);
    const txBody = poChildren(sp).find((c) => poIs(c, 'p:txBody'));
    const lstStyle = txBody ? poChildren(txBody).find((c) => poIs(c, 'a:lstStyle')) : undefined;
    const bodyPr = txBody ? poChildren(txBody).find((c) => poIs(c, 'a:bodyPr')) : undefined;
    const a = bodyPr ? poAttr(bodyPr, 'anchor') : undefined;
    const anchor = a === 'ctr' || a === 'b' || a === 't' ? a : undefined;
    out.push({
      ref,
      ...(box ? { box } : {}),
      ...(spPr ? { spPr } : {}),
      levels: parseLevelStyles(lstStyle, colors, themeFonts, pictures),
      ...(anchor ? { anchor } : {}),
      columns: statedColumns(bodyPr),
    });
  }
  return out;
}

// Match a slide placeholder to a layout/master prototype: by idx when present
// (the canonical join key), else by exact type, else by style category (so a
// title matches the master's single title prototype even if the exact type
// differs, e.g. ctrTitle ↔ title).
function matchPlaceholder(
  list: ReadonlyArray<ParsedPlaceholder>,
  ph: PlaceholderRef,
): ParsedPlaceholder | undefined {
  if (ph.idx !== undefined) {
    const byIdx = list.find((p) => p.ref.idx === ph.idx);
    if (byIdx) return byIdx;
  }
  return matchByType(list, ph);
}

// A master's prototype for a layout's placeholder: by exact type, else by
// style category, and never by idx (see masterOf).
function matchByType(
  list: ReadonlyArray<ParsedPlaceholder>,
  ph: PlaceholderRef,
): ParsedPlaceholder | undefined {
  const byType = list.find((p) => p.ref.type === ph.type);
  if (byType) return byType;
  const cat = categoryOf(ph.type);
  return list.find((p) => categoryOf(p.ref.type) === cat);
}

// The master's p:txStyles → per-level default run properties for each family.
// A family the master leaves out is PowerPoint's own, where the caller has it
// (see powerpoint-text-styles): a body placeholder in a master that states no
// body style is set 28 pt behind a bullet, and a level-two one 54 pt in at
// 24 pt, under a master that states its title style (probes i8d, i8e, i8f).
function collectTxStyles(
  masterTree: ReadonlyArray<PoNode>,
  colors: ColorResolver,
  themeFonts?: ThemeFonts,
  ownStyle?: (tag: TextStyleTag) => PoNode | undefined,
  pictures?: BulletPictures,
): Record<StyleCategory, Array<LevelStyle>> {
  const sld = masterTree.find((n) => poIs(n, 'p:sldMaster'));
  const txStyles = sld ? poChildren(sld).find((c) => poIs(c, 'p:txStyles')) : undefined;
  const family = (tag: TextStyleTag): Array<LevelStyle> =>
    parseLevelStyles(
      (txStyles ? poChildren(txStyles).find((c) => poIs(c, tag)) : undefined) ?? ownStyle?.(tag),
      colors,
      themeFonts,
      pictures,
    );
  return {
    title: family('p:titleStyle'),
    body: family('p:bodyStyle'),
    other: family('p:otherStyle'),
  };
}
