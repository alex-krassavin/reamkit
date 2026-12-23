// ECMA-376 Part 1 §22 — OfficeMathML (OMML) parser.
//
// Turns an <m:oMath> subtree into a recursive MathNode. The element coverage
// grows by milestone; this file currently handles runs (m:r/m:t) and fractions
// (m:f). Unrecognised constructs degrade by recursing into their content so any
// literal symbols still appear.

import type { MathFraction, MathNode, MathRun, Run, RunProperties } from '@/core/document-model';
import type { PoNode } from '@/core/po-helpers';
import {
  poChildren,
  poChildrenWith,
  poIs,
  poTag,
  poText,
  poToggle,
  poVal,
} from '@/core/po-helpers';

/**
 * Parse an `<m:oMath>` subtree (ECMA-376 Part 1 §22) into a recursive
 * {@link MathNode}. Coverage grows by milestone; unrecognized constructs degrade
 * by recursing into their content so any literal symbols still surface.
 *
 * @param oMath The `m:oMath` PoNode.
 * @returns A `row` node wrapping the parsed content.
 */
export function parseOMath(oMath: PoNode): MathNode {
  return { type: 'row', children: parseMathSeq(poChildren(oMath)) };
}

/**
 * An `m:oMath` as a run of its paragraph. Each `m:r` in it may state properties
 * of its own (§22.1.2.87); the formula is set as one, so it takes those that all
 * its runs state alike: hidden, a size, a colour. Its face is the one they name,
 * else Cambria Math, which Office sets a formula in that names none.
 *
 * @param oMath   The `m:oMath` PoNode.
 * @param propsOf The properties an `m:r` states, in the part's own markup.
 */
export function parseMathRun(oMath: PoNode, propsOf: (r: PoNode) => RunProperties): Run {
  const stated = poDescendants(oMath, 'm:r').map(propsOf);
  const shared = <T>(of: (props: RunProperties) => T | undefined): T | undefined => {
    const first = stated[0] && of(stated[0]);
    return stated.every((props) => of(props) === first) ? first : undefined;
  };
  const hidden = shared((props) => props.hidden);
  const fontSizePt = shared((props) => props.fontSizePt);
  const colorHex = shared((props) => props.colorHex);
  const face = shared((props) => props.fontFamily?.ascii) ?? 'Cambria Math';
  return {
    text: '',
    properties: {
      fontFamily: { ascii: face, hAnsi: face },
      ...(hidden === true ? { hidden } : {}),
      ...(fontSizePt !== undefined ? { fontSizePt } : {}),
      ...(colorHex !== undefined ? { colorHex } : {}),
    },
    math: parseOMath(oMath),
  };
}

/**
 * The runs an `m:oMath` or an `m:oMathPara` stands for among those of its paragraph: one a
 * formula, and of a paragraph of formulas each says so and at which side it asks to stand.
 * Nothing where the element is neither.
 *
 * @param node    The element.
 * @param propsOf See {@link parseMathRun}.
 */
export function parseMathRuns(
  node: PoNode,
  propsOf: (r: PoNode) => RunProperties,
): ReadonlyArray<Run> {
  if (poIs(node, 'm:oMath')) return [parseMathRun(node, propsOf)];
  if (!poIs(node, 'm:oMathPara')) return [];
  const mathPara = mathParaSide(node);
  return poChildrenWith(node, 'm:oMath').map((om) => ({ ...parseMathRun(om, propsOf), mathPara }));
}

/** The side an `m:oMathPara` states (`m:oMathParaPr`/`m:jc`), centred as a group by default. */
export function mathParaSide(mathPara: PoNode): NonNullable<Run['mathPara']> {
  const paraPr = poChildren(mathPara).find((c) => poIs(c, 'm:oMathParaPr'));
  const jc = paraPr && poChildren(paraPr).find((c) => poIs(c, 'm:jc'));
  const side = jc && poVal(jc);
  return side === 'left' || side === 'right' || side === 'center' ? side : 'centerGroup';
}

/** Every element of a tag under a node, however deep, in document order. */
function poDescendants(node: PoNode, tag: string): Array<PoNode> {
  return poChildren(node).flatMap((c) => [...(poIs(c, tag) ? [c] : []), ...poDescendants(c, tag)]);
}

// Parse a sequence of sibling elements into content nodes (skipping property
// elements and nulls).
function parseMathSeq(children: ReadonlyArray<PoNode>): Array<MathNode> {
  const out: Array<MathNode> = [];
  for (const child of children) {
    const node = parseMathNode(child);
    if (node) out.push(node);
  }
  return out;
}

function parseMathNode(node: PoNode): MathNode | null {
  switch (poTag(node)) {
    case 'm:r':
      return parseSymbols(node);
    case 'm:f':
      return parseFraction(node);
    case 'm:sSup':
      return parseScript(node, false, true);
    case 'm:sSub':
      return parseScript(node, true, false);
    case 'm:sSubSup':
      return parseScript(node, true, true);
    case 'm:sPre':
      return {
        type: 'script',
        base: childRow(node, 'm:e'),
        sub: childRow(node, 'm:sub'),
        sup: childRow(node, 'm:sup'),
        pre: true,
      };
    case 'm:rad':
      return parseRadical(node);
    case 'm:nary':
      return parseNary(node);
    case 'm:func':
      return { type: 'func', name: childRow(node, 'm:fName'), body: childRow(node, 'm:e') };
    case 'm:limLow':
      return {
        type: 'limit',
        base: childRow(node, 'm:e'),
        lim: childRow(node, 'm:lim'),
        pos: 'low',
      };
    case 'm:limUpp':
      return {
        type: 'limit',
        base: childRow(node, 'm:e'),
        lim: childRow(node, 'm:lim'),
        pos: 'upp',
      };
    case 'm:d':
      return parseDelimiter(node);
    case 'm:m':
      return parseMatrix(node);
    case 'm:eqArr':
      return parseEqArray(node);
    case 'm:acc':
      return parseAccent(node);
    case 'm:bar':
      return parseBar(node);
    case 'm:groupChr':
      return parseGroupChr(node);
    case 'm:borderBox':
      return parseBorderBox(node);
    case 'm:phant':
      return parsePhantom(node);
    // Property elements carry no content.
    case 'm:rPr':
    case 'm:fPr':
    case 'm:ctrlPr':
      return null;
    // Generic content wrappers / unknown elements: surface their content.
    default: {
      const kids = parseMathSeq(poChildren(node));
      return kids.length > 0 ? { type: 'row', children: kids } : null;
    }
  }
}

/**
 * Collect a named child element's content as a `row` node (`m:num`, `m:den`,
 * `m:e`, …). Returns an empty row when the child is absent.
 *
 * @param parent The enclosing math element.
 * @param tag    The child element's qualified tag.
 */
export function childRow(parent: PoNode, tag: string): MathNode {
  const el = poChildren(parent).find((c) => poIs(c, tag));
  return { type: 'row', children: el ? parseMathSeq(poChildren(el)) : [] };
}

function parseSymbols(r: PoNode): MathRun {
  let text = '';
  for (const c of poChildren(r)) {
    if (poIs(c, 'm:t')) text += poText(c);
  }
  const rPr = poChildren(r).find((c) => poIs(c, 'm:rPr'));
  // m:sty: p (upright) | b (bold, upright) | i (italic, the default) | bi. What
  // is no letter stands upright in any of them.
  const pr = rPr ? poChildren(rPr) : [];
  const sty = poVal(pr.find((c) => poIs(c, 'm:sty')));
  // m:scr: the alphabet of its letters, roman where none is named.
  const scr = poVal(pr.find((c) => poIs(c, 'm:scr')));
  return {
    type: 'run',
    text,
    ...(sty === 'p' || sty === 'b' ? { italic: false } : {}),
    ...(sty === 'b' || sty === 'bi' ? { bold: true } : {}),
    ...(pr.some((c) => poIs(c, 'm:nor')) ? { nor: true } : {}),
    ...(isMathScript(scr) ? { script: scr } : {}),
  };
}

const isMathScript = (v: string | undefined): v is NonNullable<MathRun['script']> =>
  v === 'script' ||
  v === 'fraktur' ||
  v === 'double-struck' ||
  v === 'sans-serif' ||
  v === 'monospace';

function parseFraction(f: PoNode): MathFraction {
  const num = childRow(f, 'm:num');
  const den = childRow(f, 'm:den');
  const fPr = poChildren(f).find((c) => poIs(c, 'm:fPr'));
  const fType = fPr ? poVal(poChildren(fPr).find((c) => poIs(c, 'm:type'))) : undefined;
  return {
    type: 'fraction',
    num,
    den,
    ...(fType === 'noBar' ? { barless: true } : {}),
    ...(fType === 'lin' || fType === 'skw' ? { slanted: fType } : {}),
  };
}

// m:sSup / m:sSub / m:sSubSup — base (m:e) with sub/sup scripts.
function parseScript(node: PoNode, hasSub: boolean, hasSup: boolean): MathNode {
  return {
    type: 'script',
    base: childRow(node, 'm:e'),
    ...(hasSub ? { sub: childRow(node, 'm:sub') } : {}),
    ...(hasSup ? { sup: childRow(node, 'm:sup') } : {}),
  };
}

// m:nary — n-ary operator. m:naryPr/m:chr is the operator (default ∫);
// m:limLoc places the limits; m:subHide/m:supHide drop a limit.
function parseNary(node: PoNode): MathNode {
  const naryPr = poChildren(node).find((c) => poIs(c, 'm:naryPr'));
  let op = '∫';
  let limLoc: 'undOvr' | 'subSup' | undefined;
  const hidden = (tag: string): boolean => {
    if (!naryPr) return false;
    const el = poChildren(naryPr).find((c) => poIs(c, tag));
    return el !== undefined && poToggle(el) !== false;
  };
  if (naryPr) {
    const chr = poVal(poChildren(naryPr).find((c) => poIs(c, 'm:chr')));
    if (chr) op = chr;
    const ll = poVal(poChildren(naryPr).find((c) => poIs(c, 'm:limLoc')));
    if (ll === 'undOvr' || ll === 'subSup') limLoc = ll;
  }
  return {
    type: 'nary',
    op,
    body: childRow(node, 'm:e'),
    ...(hidden('m:subHide') ? {} : { sub: childRow(node, 'm:sub') }),
    ...(hidden('m:supHide') ? {} : { sup: childRow(node, 'm:sup') }),
    ...(limLoc ? { limLoc } : {}),
  };
}

// m:d — delimiters (m:dPr/m:begChr,m:endChr,m:sepChr) around one or more m:e.
function parseDelimiter(node: PoNode): MathNode {
  const dPr = poChildren(node).find((c) => poIs(c, 'm:dPr'));
  // An element that names no character says there is none.
  const chrVal = (tag: string): string | undefined => {
    const el = dPr && poChildren(dPr).find((c) => poIs(c, tag));
    return el ? (poVal(el) ?? '') : undefined;
  };
  const beg = chrVal('m:begChr');
  const end = chrVal('m:endChr');
  const sep = chrVal('m:sepChr');
  const children = poChildrenWith(node, 'm:e').map(
    (e): MathNode => ({ type: 'row', children: parseMathSeq(poChildren(e)) }),
  );
  return {
    type: 'delimiter',
    begChr: beg ?? '(',
    endChr: end ?? ')',
    children,
    ...(sep !== undefined ? { sepChr: sep } : {}),
  };
}

// m:m — a matrix of m:mr rows, each holding m:e cells.
function parseMatrix(node: PoNode): MathNode {
  const rows = poChildrenWith(node, 'm:mr').map((mr) =>
    poChildrenWith(mr, 'm:e').map(
      (e): MathNode => ({ type: 'row', children: parseMathSeq(poChildren(e)) }),
    ),
  );
  return { type: 'matrix', rows };
}

// m:eqArr — an equation array: each m:e child is one stacked equation row.
function parseEqArray(node: PoNode): MathNode {
  const rows = poChildrenWith(node, 'm:e').map(
    (e): MathNode => ({ type: 'row', children: parseMathSeq(poChildren(e)) }),
  );
  return { type: 'eqArr', rows };
}

// m:acc — accent (m:accPr/m:chr, default combining circumflex) over m:e.
function parseAccent(node: PoNode): MathNode {
  const accPr = poChildren(node).find((c) => poIs(c, 'm:accPr'));
  const chr = accPr ? poVal(poChildren(accPr).find((c) => poIs(c, 'm:chr'))) : undefined;
  return { type: 'accent', char: chr ?? '̂', base: childRow(node, 'm:e') };
}

// m:bar — a bar above (default) or below the base.
function parseBar(node: PoNode): MathNode {
  const barPr = poChildren(node).find((c) => poIs(c, 'm:barPr'));
  const pos = barPr ? poVal(poChildren(barPr).find((c) => poIs(c, 'm:pos'))) : undefined;
  return { type: 'bar', base: childRow(node, 'm:e'), pos: pos === 'bot' ? 'bot' : 'top' };
}

// m:groupChr — a grouping character (default under-brace) above or below.
function parseGroupChr(node: PoNode): MathNode {
  const gPr = poChildren(node).find((c) => poIs(c, 'm:groupChrPr'));
  const chr = gPr ? poVal(poChildren(gPr).find((c) => poIs(c, 'm:chr'))) : undefined;
  const pos = gPr ? poVal(poChildren(gPr).find((c) => poIs(c, 'm:pos'))) : undefined;
  // m:vertJc: 'top' where it is absent, 'bot' where it names no value.
  const vertJc = gPr && poChildren(gPr).find((c) => poIs(c, 'm:vertJc'));
  const side = pos === 'top' ? 'top' : 'bot';
  return {
    type: 'groupChr',
    char: chr ?? '⏟', // ⏟ bottom brace
    base: childRow(node, 'm:e'),
    pos: side,
    ...((vertJc ? (poVal(vertJc) ?? 'bot') : 'top') === side ? { onChar: true } : {}),
  };
}

/** Whether a property of an element's `m:…Pr` is on; its presence alone turns it on. */
function mathFlag(pr: PoNode | undefined, tag: string): boolean | undefined {
  const el = pr && poChildren(pr).find((c) => poIs(c, tag));
  return el && poToggle(el) !== false;
}

// m:borderBox (§22.1.2.12 m:borderBoxPr) — a frame whose sides may each be left
// out, and strokes through what it holds.
function parseBorderBox(node: PoNode): MathNode {
  const pr = poChildren(node).find((c) => poIs(c, 'm:borderBoxPr'));
  const sides = { top: 'm:hideTop', bot: 'm:hideBot', left: 'm:hideLeft', right: 'm:hideRight' };
  const strokes = { h: 'm:strikeH', v: 'm:strikeV', bltr: 'm:strikeBLTR', tlbr: 'm:strikeTLBR' };
  const on = <TKey extends string>(tags: Readonly<Record<TKey, string>>): Array<TKey> =>
    (Object.keys(tags) as Array<TKey>).filter((key) => mathFlag(pr, tags[key]) === true);
  const open = on(sides);
  const strikes = on(strokes);
  return {
    type: 'borderBox',
    base: childRow(node, 'm:e'),
    ...(open.length > 0 ? { open } : {}),
    ...(strikes.length > 0 ? { strikes } : {}),
  };
}

// m:phant (§22.1.2.82 m:phantPr) — room without its text, or text without room.
function parsePhantom(node: PoNode): MathNode {
  const pr = poChildren(node).find((c) => poIs(c, 'm:phantPr'));
  const tags = { width: 'm:zeroWid', ascent: 'm:zeroAsc', descent: 'm:zeroDesc' } as const;
  const zero = (['width', 'ascent', 'descent'] as const).filter((key) => mathFlag(pr, tags[key]));
  return {
    type: 'phantom',
    base: childRow(node, 'm:e'),
    ...(mathFlag(pr, 'm:show') === false ? { hidden: true } : {}),
    ...(zero.length > 0 ? { zero } : {}),
  };
}

// m:rad — radical. The degree (m:deg) is shown only when present and non-empty.
function parseRadical(node: PoNode): MathNode {
  const degEl = poChildren(node).find((c) => poIs(c, 'm:deg'));
  const hasDeg = degEl !== undefined && parseMathSeq(poChildren(degEl)).length > 0;
  return {
    type: 'radical',
    radicand: childRow(node, 'm:e'),
    ...(hasDeg ? { degree: childRow(node, 'm:deg') } : {}),
  };
}
