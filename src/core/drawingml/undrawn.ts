// What a DrawingML text, picture or table cell asks for that Ream does not
// draw: each is told of where it is read, once a document (see `tellOnce`).

import type { ColorResolver } from '@/core/drawingml/colors';
import type { Run } from '@/core/document-model';
import type { TellUndrawn } from '@/core/drawingml/shape-losses';
import type { PoNode } from '@/core/po-helpers';
import {
  cameraTurn,
  effectsOfWords,
  shapeEffects,
  undrawn3d,
} from '@/core/drawingml/shape-effects';
import { isHiddenObject } from '@/core/drawingml/hidden-object';
import { KEPT_COLOUR } from '@/core/drawingml/shape-losses';
import { NOT_HELD } from '@/core/web-picture';
import { FEATURES } from '@/core/ir';
import { poAttr, poAttrLocal, poChildren, poIs, poPercentAttr } from '@/core/po-helpers';

const childOf = (node: PoNode | undefined, ...tags: ReadonlyArray<string>): PoNode | undefined =>
  node ? poChildren(node).find((c) => tags.some((tag) => poIs(c, tag))) : undefined;

const STACKED_LETTERS: ReadonlySet<string> = new Set(['wordArtVert', 'wordArtVertRtl']);

const UPRIGHT_LETTERS: ReadonlySet<string> = new Set(['eaVert', 'mongolianVert']);

/**
 * §20.1.10.83 — whether a direction of text leaves East Asian letters upright in
 * lines that run down.
 *
 * @param vert The direction, as `a:bodyPr @vert` names it.
 */
export const isUprightEastAsian = (vert: string | undefined): boolean =>
  UPRIGHT_LETTERS.has(vert ?? '');

const EAST_ASIAN =
  /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Script=Bopomofo}]/u;

/**
 * §20.1.10.83 `@vert` — letters one under another, and East Asian ones that stand
 * upright in lines that run down.
 *
 * @param vert  The direction the text has, its own or an inherited one.
 * @param words Its words.
 * @param tell  Told of each.
 */
export function tellOfDirection(vert: string | undefined, words: string, tell: TellUndrawn): void {
  if (STACKED_LETTERS.has(vert ?? '')) {
    tell('degraded', FEATURES.text, 'letters that stand one under another are set in turned lines');
  }
  if (isUprightEastAsian(vert)) tellOfUpright(words, tell);
}

/**
 * Tells of East Asian letters that stand upright in lines that run down.
 *
 * @param words The words of such lines.
 * @param tell  Told, if there are any.
 */
export function tellOfUpright(words: string, tell: TellUndrawn): void {
  if (!EAST_ASIAN.test(words)) return;
  tell('degraded', FEATURES.text, 'East Asian letters upright in vertical lines lie on their side');
}

/**
 * §20.1.5 `a:scene3d` and `a:sp3d` — a depth or a look from the side for a
 * shape's letters.
 *
 * @param bodyPr The text's `a:bodyPr`.
 * @param tell   Told of each.
 */
export function tellOfBody(bodyPr: PoNode | undefined, tell: TellUndrawn): void {
  const isTurnedOnly = cameraTurn(bodyPr) !== undefined;
  for (const effect of undrawn3d(bodyPr)) {
    if (effect === '3-D camera' && isTurnedOnly) continue;
    tell('dropped', FEATURES.text, `the ${effect} of a shape’s words`);
  }
}

/**
 * §21.1.2.2.7 `@fontAlgn` — where letters of several sizes stand in their line —
 * and the effects of the letters.
 *
 * @param pPr  The paragraph's `a:pPr`.
 * @param runs Its runs.
 * @param tell Told of each.
 */
export function tellOfParagraph(
  pPr: PoNode | undefined,
  runs: ReadonlyArray<Run>,
  tell: TellUndrawn,
): void {
  const seen = runs.filter((run) => run.text.trim() !== '');
  for (const run of seen) {
    for (const effect of run.properties.undrawnEffects ?? []) {
      tell('dropped', FEATURES.text, `the ${effect} of a shape’s words`);
    }
  }
  if (!['t', 'ctr', 'b'].includes(poAttr(pPr, 'fontAlgn') ?? '')) return;
  if (new Set(seen.map((run) => run.properties.fontSizePt)).size > 1) {
    tell('degraded', FEATURES.text, 'letters of several sizes in a line stand on its baseline');
  }
}

const isPainted = (node: PoNode | undefined): boolean =>
  childOf(node, 'a:solidFill', 'a:gradFill', 'a:pattFill', 'a:blipFill') !== undefined;

// The colours of a gradient's stops: one, and the gradient is a plain colour.
const stopsOf = (fill: PoNode): ReadonlySet<string> =>
  new Set(poChildren(childOf(fill, 'a:gsLst') ?? {}).map((gs) => JSON.stringify(poChildren(gs))));

// How opaque each stop of a gradient is: all alike, and it does not fade.
const opacitiesOf = (fill: PoNode | undefined): ReadonlySet<number> =>
  new Set(
    poChildren(childOf(fill, 'a:gsLst') ?? {}).map((gs) => {
      const [alpha] = poChildren(gs).flatMap((color) => {
        const own = childOf(color, 'a:alpha');
        return own ? [own] : [];
      });
      return poPercentAttr(alpha, 'val', 1000) ?? 100;
    }),
  );

/**
 * What the letters of a run are filled, outlined, underlined and struck with
 * where one colour and one line do not do.
 *
 * @param rPr  The run's `a:rPr`.
 * @param tell Told of each.
 */
export function tellOfLetters(rPr: PoNode | undefined, tell: TellUndrawn): void {
  if (childOf(rPr, 'a:pattFill', 'a:blipFill', 'a:grpFill')) {
    tell(
      'degraded',
      FEATURES.text,
      'letters filled with a hatch or a picture are drawn in one colour',
    );
  }
  if (opacitiesOf(childOf(rPr, 'a:gradFill')).size > 1) {
    tell('degraded', FEATURES.text, 'letters that fade out are as see-through all over');
  }
  const line = childOf(rPr, 'a:ln');
  const drawnIn = childOf(line, 'a:gradFill', 'a:pattFill');
  if (drawnIn && (poIs(drawnIn, 'a:pattFill') || stopsOf(drawnIn).size > 1)) {
    tell('degraded', FEATURES.text, 'a line round letters in more than one colour is drawn in one');
  }
  if (isPainted(line) && (poAttr(line, 'cmpd') ?? 'sng') !== 'sng') {
    tell('degraded', FEATURES.text, 'a line of several round letters is drawn as one');
  }
  if (isPainted(childOf(rPr, 'a:uLn'))) {
    tell('degraded', FEATURES.text, 'a line of its own under words is drawn as an underline is');
  }
}

const RECOLOURED: ReadonlyArray<readonly [tag: string, what: string]> = [
  ['a:clrRepl', 'one colour'],
  ['a:tint', 'a tint'],
  ['a:hsl', 'another hue'],
  ['a:blur', 'a blur'],
  ['a:fillOverlay', 'a colour laid over it'],
  ['a:alphaBiLevel', 'an opacity cut in two'],
  ['a:alphaInv', 'its opacity turned round'],
  ['a:alphaRepl', 'an opacity of its own'],
];

/**
 * A picture the file does not hold, and what one is recoloured with that Ream
 * does not draw (§20.1.8.13 `a:blip`).
 *
 * @param blipFill The picture's `p:blipFill`.
 * @param held     Whether the file holds the picture.
 * @param tell     Told of each.
 */
export function tellOfPicture(
  blipFill: PoNode | undefined,
  held: boolean,
  tell: TellUndrawn,
): void {
  const blip = childOf(blipFill, 'a:blip');
  if (blip && !held) {
    const linked = poAttrLocal(blip, 'link') !== undefined;
    tell('dropped', FEATURES.images, linked ? NOT_HELD.linked : NOT_HELD.named);
  }
  for (const [tag, what] of RECOLOURED) {
    if (childOf(blip, tag)) {
      tell('degraded', FEATURES.images, `a picture is drawn without ${what}`);
    }
  }
}

/**
 * A plain picture that its frame repeats (§20.1.8.58 `a:tile`), and the effects
 * round one.
 *
 * @param blipFill The picture's `p:blipFill`.
 * @param spPr     Its `p:spPr`.
 * @param colors   The colours the names of a scheme stand for.
 * @param tell     Told of each.
 */
export function tellOfFrame(
  blipFill: PoNode | undefined,
  spPr: PoNode | undefined,
  colors: ColorResolver,
  tell: TellUndrawn,
): void {
  if (childOf(blipFill, 'a:tile')) {
    tell('degraded', FEATURES.images, 'a picture that repeats in its frame is stretched over it');
  }
  for (const effect of (spPr && shapeEffects(spPr, undefined, colors).undrawnEffects) ?? []) {
    tell('dropped', FEATURES.images, `the ${effect} of a picture`);
  }
}

/**
 * The effects of a group as a whole. In Excel's print all its members cast one shadow, under
 * all of them (our probe dml1).
 *
 * @param grpSpPr The group's properties.
 * @param colors  The colours the names of a scheme stand for.
 * @param tell    Told of each.
 */
export function tellOfGroup(
  grpSpPr: PoNode | undefined,
  colors: ColorResolver,
  tell: TellUndrawn,
): void {
  const { shadow, undrawn = [] } = (grpSpPr && effectsOfWords(grpSpPr, colors)) ?? {};
  for (const effect of [...(shadow ? ['shadow'] : []), ...undrawn, ...undrawn3d(grpSpPr)]) {
    tell('dropped', FEATURES.shapes, `the ${effect} of a group of shapes`);
  }
}

const GROUPS = ['wpg:wgp', 'wpc:wpc', 'lc:lockedCanvas'];

/**
 * What the pictures of a Word drawing ask for that is not drawn: those of a group too,
 * and of a canvas, but not those among the words of its shapes, which are drawings of
 * their own.
 *
 * @param drawing   The `w:drawing`, its alternate content chosen.
 * @param isHeld    Whether the file holds the picture of a relationship.
 * @param colors    The colours the names of a scheme stand for.
 * @param tell      Told of each.
 * @param isInGroup Whether it is within a group, whose pictures are fills.
 */
export function tellOfDrawing(
  drawing: PoNode,
  isHeld: (relId: string) => boolean,
  colors: ColorResolver,
  tell: TellUndrawn,
  isInGroup = false,
): void {
  for (const child of poChildren(drawing)) {
    if (isHiddenObject(child)) continue;
    if (poIs(child, 'pic:pic')) {
      const blipFill = childOf(child, 'pic:blipFill');
      const relId = poAttr(childOf(blipFill, 'a:blip'), 'embed');
      tellOfPicture(blipFill, relId !== undefined && isHeld(relId), tell);
      tellOfFrame(blipFill, childOf(child, 'pic:spPr'), colors, tell);
      if (isInGroup && childOf(childOf(blipFill, 'a:blip'), 'a:clrChange')) {
        tell('degraded', FEATURES.images, KEPT_COLOUR);
      }
    } else if (poIs(child, 'wpg:grpSpPr')) {
      tellOfGroup(child, colors, tell);
    } else if (!poIs(child, 'wps:txbx')) {
      const isGroup = GROUPS.some((tag) => poIs(child, tag));
      tellOfDrawing(child, isHeld, colors, tell, isInGroup || isGroup);
    }
  }
}

/**
 * §21.1.3.17 `a:tcPr` — what a table's cell is filled and ruled with.
 *
 * @param tcPr The cell's properties.
 * @param words The words of the cell.
 * @param tell Told of each.
 */
export function tellOfCell(tcPr: PoNode | undefined, words: string, tell: TellUndrawn): void {
  // The cell's stacked letters are drawn.
  const vert = poAttr(tcPr, 'vert');
  if (vert !== 'wordArtVert') tellOfDirection(vert, words, tell);
  if (childOf(tcPr, 'a:blipFill')) {
    tell('dropped', FEATURES.tables, 'a picture a table’s cell is filled with');
  }
  if (childOf(tcPr, 'a:pattFill')) {
    tell('degraded', FEATURES.tables, 'a hatch in a table’s cell is drawn as the tint it comes to');
  }
  if (['a:lnTlToBr', 'a:lnBlToTr'].some((tag) => isPainted(childOf(tcPr, tag)))) {
    tell('dropped', FEATURES.tables, 'a line across a table’s cell from corner to corner');
  }
  if (childOf(tcPr, 'a:cell3D')) tell('dropped', FEATURES.tables, 'the bevel of a table’s cell');
}

/**
 * The effects of a whole table: those it states itself, or else those of the
 * ground its style stands it on.
 *
 * @param table         What the table is made of.
 * @param table.tblPr   Its properties, `a:tblPr`.
 * @param table.ground  The `a:tblBg` of its style.
 * @param table.effects The theme's effect styles, which an `a:effectRef` names.
 * @param colors        The colours the names of a scheme stand for.
 * @param tell          Told of each.
 */
export function tellOfTable(
  table: {
    readonly tblPr: PoNode | undefined;
    readonly ground: PoNode | undefined;
    readonly effects: ReadonlyArray<PoNode> | undefined;
  },
  colors: ColorResolver,
  tell: TellUndrawn,
): void {
  const { tblPr, ground, effects } = table;
  const stated = childOf(ground, 'a:effect');
  const own =
    (tblPr && effectsOfWords(tblPr, colors)) ?? (stated && effectsOfWords(stated, colors));
  const named = shapeEffects(undefined, ground, colors, effects);
  const { shadow, undrawn = [] } = own ?? { ...named, undrawn: named.undrawnEffects };
  for (const effect of [...(shadow ? ['shadow'] : []), ...undrawn]) {
    tell('dropped', FEATURES.tables, `the ${effect} of a table`);
  }
}
