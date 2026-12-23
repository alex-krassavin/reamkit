// What a DrawingML text, picture or table cell asks for that Ream does not
// draw: each is told of where it is read, once a document (see `tellOnce`).

import type { ColorResolver } from '@/core/drawingml/colors';
import type { Run } from '@/core/document-model';
import type { TellUndrawn } from '@/core/drawingml/shape-losses';
import type { PoNode } from '@/core/po-helpers';
import { effectsOfWords, shapeEffects, undrawn3d } from '@/core/drawingml/shape-effects';
import { FEATURES } from '@/core/ir';
import { poAttr, poAttrLocal, poChildren, poIs, poPercentAttr } from '@/core/po-helpers';

const childOf = (node: PoNode | undefined, ...tags: ReadonlyArray<string>): PoNode | undefined =>
  node ? poChildren(node).find((c) => tags.some((tag) => poIs(c, tag))) : undefined;

const STACKED_LETTERS: ReadonlySet<string> = new Set(['wordArtVert', 'wordArtVertRtl']);

/**
 * §20.1.10.83 `@vert`, §20.1.5 `a:scene3d` and `a:sp3d` — a shape's letters one
 * under another, and a depth or a look from the side for them.
 *
 * @param bodyPr The text's `a:bodyPr`.
 * @param tell   Told of each.
 */
export function tellOfBody(bodyPr: PoNode | undefined, tell: TellUndrawn): void {
  if (STACKED_LETTERS.has(poAttr(bodyPr, 'vert') ?? '')) {
    tell('degraded', FEATURES.text, 'letters that stand one under another are set in turned lines');
  }
  for (const effect of undrawn3d(bodyPr)) {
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

/**
 * What the letters of a run are filled, outlined and struck with.
 *
 * @param rPr  The run's `a:rPr`.
 * @param tell Told of each.
 */
export function tellOfLetters(rPr: PoNode | undefined, tell: TellUndrawn): void {
  if (childOf(rPr, 'a:gradFill', 'a:pattFill', 'a:blipFill', 'a:grpFill')) {
    tell('degraded', FEATURES.text, 'letters painted with more than one colour are drawn in one');
  }
  if (childOf(rPr, 'a:noFill')) {
    tell('degraded', FEATURES.text, 'letters with no fill are drawn filled');
  }
  if (isPainted(childOf(rPr, 'a:ln'))) {
    tell('dropped', FEATURES.text, 'the line round the letters of a shape’s words');
  }
  if (poAttr(rPr, 'u')?.startsWith('wavy') === true) {
    tell('degraded', FEATURES.text, 'a wavy underline is drawn straight');
  }
  if ((poAttr(rPr, 'strike') ?? 'noStrike') !== 'noStrike') {
    tell('dropped', FEATURES.text, 'the line through a shape’s struck words');
  }
}

const RECOLOURED: ReadonlyArray<readonly [tag: string, what: string]> = [
  ['a:lum', 'a brightness or contrast'],
  ['a:grayscl', 'shades of grey'],
  ['a:biLevel', 'black and white'],
  ['a:duotone', 'two colours'],
  ['a:clrRepl', 'one colour'],
  ['a:tint', 'a tint'],
  ['a:hsl', 'another hue'],
  ['a:blur', 'a blur'],
  ['a:fillOverlay', 'a colour laid over it'],
  ['a:alphaBiLevel', 'an opacity cut in two'],
  ['a:alphaInv', 'its opacity turned round'],
  ['a:alphaRepl', 'an opacity of its own'],
];

const sides = (rect: PoNode | undefined): ReadonlyArray<number> =>
  rect ? ['l', 't', 'r', 'b'].map((side) => poPercentAttr(rect, side, 1000) ?? 0) : [];

// §20.1.8.42 `a:lum` changes nothing where it states neither.
const changes = (effect: PoNode): boolean =>
  !poIs(effect, 'a:lum') ||
  ['bright', 'contrast'].some((name) => (poPercentAttr(effect, name, 1000) ?? 0) !== 0);

/**
 * What a plain picture is recoloured, framed and backed with (§20.1.8.13
 * `a:blip`, `p:spPr`), and how it stands in its frame.
 *
 * @param blipFill The picture's `p:blipFill`.
 * @param spPr     Its `p:spPr`.
 * @param held     Whether the file holds the picture.
 * @param colors   The colours the names of a scheme stand for.
 * @param tell     Told of each.
 */
export function tellOfPicture(
  blipFill: PoNode | undefined,
  spPr: PoNode | undefined,
  held: boolean,
  colors: ColorResolver,
  tell: TellUndrawn,
): void {
  const blip = childOf(blipFill, 'a:blip');
  if (blip && !held) {
    const linked = poAttrLocal(blip, 'link') !== undefined;
    const what = linked ? 'links to and does not hold' : 'names and does not hold';
    tell('dropped', FEATURES.images, `a picture the file ${what}`);
  }
  for (const [tag, what] of RECOLOURED) {
    const effect = childOf(blip, tag);
    if (effect && changes(effect)) {
      tell('degraded', FEATURES.images, `a picture is drawn without ${what}`);
    }
  }
  // A negative crop, a rectangle of its own to be stretched over, a tile.
  const inset = childOf(childOf(blipFill, 'a:stretch'), 'a:fillRect');
  if (
    sides(childOf(blipFill, 'a:srcRect')).some((share) => share < 0) ||
    sides(inset).some((share) => share !== 0) ||
    childOf(blipFill, 'a:tile')
  ) {
    tell('degraded', FEATURES.images, 'a picture smaller than its frame is stretched over it');
  }
  if (!spPr) return;
  if (isPainted(spPr)) tell('dropped', FEATURES.images, 'the fill behind a picture');
  if (isPainted(childOf(spPr, 'a:ln'))) {
    tell('dropped', FEATURES.images, 'the line round a picture');
  }
  const { shadow, undrawnEffects } = shapeEffects(spPr, undefined, colors);
  for (const effect of [...(shadow ? ['shadow'] : []), ...(undrawnEffects ?? [])]) {
    tell('dropped', FEATURES.images, `the ${effect} of a picture`);
  }
}

/**
 * §21.1.3.17 `a:tcPr` — what a table's cell is filled and ruled with.
 *
 * @param tcPr The cell's properties.
 * @param tell Told of each.
 */
export function tellOfCell(tcPr: PoNode | undefined, tell: TellUndrawn): void {
  if (childOf(tcPr, 'a:gradFill', 'a:pattFill', 'a:blipFill')) {
    tell('dropped', FEATURES.tables, 'a fill of more than one colour in a table’s cell');
  }
  if (['a:lnTlToBr', 'a:lnBlToTr'].some((tag) => isPainted(childOf(tcPr, tag)))) {
    tell('dropped', FEATURES.tables, 'a line across a table’s cell from corner to corner');
  }
  if (childOf(tcPr, 'a:cell3D')) tell('dropped', FEATURES.tables, 'the bevel of a table’s cell');
}

/**
 * `a:tblPr` — the effects of a whole table.
 *
 * @param tblPr  The table's properties.
 * @param colors The colours the names of a scheme stand for.
 * @param tell   Told of each.
 */
export function tellOfTable(
  tblPr: PoNode | undefined,
  colors: ColorResolver,
  tell: TellUndrawn,
): void {
  for (const effect of (tblPr && effectsOfWords(tblPr, colors)) ?? []) {
    tell('dropped', FEATURES.tables, `the ${effect} of a table`);
  }
}
