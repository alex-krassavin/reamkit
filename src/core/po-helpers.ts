// Helpers for navigating fast-xml-parser preserveOrder trees.
//
// Format reminder:
//   { "w:p": [child1, child2, ...], ":@": { "@_w:val": "..." } }
// Each element has exactly one tag-name key (its tag) plus an optional ":@"
// attributes object. Children include leaf text nodes of shape
//   { "#text": "..." }.

/**
 * One element node in a fast-xml-parser `preserveOrder` tree: a record with a
 * single tag-name key (its children) plus an optional `:@` attributes object.
 */
export type PoNode = Record<string, unknown>;

/** An ordered list of sibling {@link PoNode}s (the parser's array form). */
export type PoTree = ReadonlyArray<PoNode>;

const ATTRS_KEY = ':@';
const TEXT_KEY = '#text';

/** The element's tag name (the one key that is neither `:@` nor `#text`), or undefined. */
export function poTag(node: PoNode | undefined): string | undefined {
  if (!node || typeof node !== 'object') return undefined;
  for (const key of Object.keys(node)) {
    if (key !== ATTRS_KEY && key !== TEXT_KEY) return key;
  }
  return undefined;
}

/** Whether the node's tag equals `tag` exactly (prefix-sensitive). */
export function poIs(node: PoNode | undefined, tag: string): boolean {
  return poTag(node) === tag;
}

/** The node's child elements (the value under its tag key), or `[]`. */
export function poChildren(node: PoNode | undefined): ReadonlyArray<PoNode> {
  const tag = poTag(node);
  if (!tag || !node) return [];
  const arr = node[tag];
  return Array.isArray(arr) ? (arr as Array<PoNode>) : [];
}

/** The node's direct children with tag `tag`. */
export function poChildrenWith(node: PoNode | undefined, tag: string): Array<PoNode> {
  return poChildren(node).filter((c) => poIs(c, tag));
}

/** The node's attributes as written, prefixes and all, each with its value. */
export function poAttrs(node: PoNode | undefined): Array<[name: string, value: string]> {
  const attrs = node?.[ATTRS_KEY];
  if (!attrs || typeof attrs !== 'object') return [];
  return Object.entries(attrs).flatMap(
    ([k, v]): Array<[string, string]> =>
      k.startsWith('@_') && (typeof v === 'string' || typeof v === 'number')
        ? [[k.slice(2), String(v)]]
        : [],
  );
}

/** The node's first direct child with tag `tag`, or undefined. */
export function poFirstChild(node: PoNode | undefined, tag: string): PoNode | undefined {
  return poChildren(node).find((c) => poIs(c, tag));
}

/**
 * An attribute value by local `name`, trying the common OOXML namespace prefixes
 * (`w:`/`r:`/`m:`/`xml:`, then bare) in priority order. Returns undefined when
 * absent or non-string.
 */
export function poAttr(node: PoNode | undefined, name: string): string | undefined {
  if (!node || typeof node !== 'object') return undefined;
  const attrs = node[ATTRS_KEY];
  if (!attrs || typeof attrs !== 'object') return undefined;
  const a = attrs as Record<string, unknown>;
  // Try common namespaces in priority: w:, r:, m: (OfficeMath), xml:, then bare.
  // Header/footer references carry the relationship id under r:id; OfficeMath
  // properties carry their value under m:val (e.g. m:chr, m:type, m:sty).
  const v =
    a[`@_w:${name}`] ??
    a[`@_r:${name}`] ??
    a[`@_m:${name}`] ??
    a[`@_xml:${name}`] ??
    a[`@_${name}`];
  return typeof v === 'string' ? v : undefined;
}

/**
 * Like `poAttr` but matches by LOCAL name regardless of the prefix — for vendor
 * extensions whose namespace `poAttr` does not special-case (e.g. `w14:paraId`,
 * `w15:done`, `w15:paraIdParent`).
 */
export function poAttrLocal(node: PoNode | undefined, name: string): string | undefined {
  if (!node || typeof node !== 'object') return undefined;
  const attrs = node[ATTRS_KEY];
  if (!attrs || typeof attrs !== 'object') return undefined;
  for (const [k, v] of Object.entries(attrs as Record<string, unknown>)) {
    if (!k.startsWith('@_')) continue;
    const local = k.slice(2).split(':').pop();
    if (local === name && typeof v === 'string') return v;
  }
  return undefined;
}

/**
 * Like `poIs` but matches a tag by LOCAL name, so an element authored under any
 * prefix (`w15:commentsEx`, `mc:commentsEx`, …) still resolves.
 */
export function poIsLocal(node: PoNode | undefined, name: string): boolean {
  const tag = poTag(node);
  return tag !== undefined && (tag === name || tag.split(':').pop() === name);
}

/** {@link poAttr} parsed as a finite number, or undefined when absent/non-numeric. */
export function poIntAttr(node: PoNode | undefined, name: string): number | undefined {
  const v = poAttr(node, name);
  if (v === undefined) return undefined;
  const n = Number(v);
  if (Number.isFinite(n)) return n;
  // §22.9.2.14 ST_TwipsMeasure — a measurement may also be written as a number
  // with a UNIT ("28.35pt", "1cm"), and producers do: tdf116410.docx states its
  // whole page geometry that way, and read as nothing it fell back to a letter
  // page with inch margins.
  return universalMeasureTwips(v);
}

// The universal measures §22.9.2.15 allows, in twips (1/1440").
const MEASURE_TWIPS: ReadonlyMap<string, number> = new Map([
  ['pt', 20],
  ['pc', 240],
  ['pi', 240],
  ['in', 1440],
  ['cm', 1440 / 2.54],
  ['mm', 144 / 2.54],
]);

/**
 * §22.9.2.15 ST_UniversalMeasure — a number with a UNIT (`"28.35pt"`, `"1cm"`)
 * as twips. Producers write whole page geometries, tab stops and indents this
 * way; read as a plain number they are nothing at all.
 *
 * @param raw The attribute value.
 * @returns The measure in twips, or undefined when it names no unit.
 */
export function universalMeasureTwips(raw: string): number | undefined {
  const m = /^\s*(-?[0-9]+(?:\.[0-9]+)?)(pt|pc|pi|in|cm|mm)\s*$/iu.exec(raw);
  if (!m) return undefined;
  const per = MEASURE_TWIPS.get(m[2]!.toLowerCase());
  return per === undefined ? undefined : Number(m[1]) * per;
}

// §22.9.2.9 ST_Percentage — a percentage spelled WITH its sign. Word takes a
// leading plus and leading zeros ("+50%", "050%" make a half-width table) and
// nothing looser: " 50%", "50 %" and "50%%" each gave no width at all (#145's
// probes, Word 16.114).
const PERCENT_SIGN = /^[+-]?[0-9]+(?:\.[0-9]+)?%$/u;

/**
 * §22.9.2.9 ST_Percentage — the number of percent in a value written with its
 * sign (`"33.3%"`, `"-50%"`). Transitional OOXML lets this spelling stand
 * wherever a percentage may also be a bare number counted in the attribute's
 * own unit: fiftieths of a percent in a WordprocessingML table width,
 * thousandths in DrawingML, whole percents in a chart. Producers use it. The
 * docx package wrote every percentage table width as `"100%"` up to 9.x, and
 * read as a bare number it was nothing (#145).
 *
 * @param raw The attribute value.
 * @returns The percent, or undefined when the value is not spelled this way.
 */
export function percentSignValue(raw: string): number | undefined {
  return PERCENT_SIGN.test(raw) ? Number(raw.slice(0, -1)) : undefined;
}

/**
 * {@link poIntAttr} for an attribute whose type admits the percent-sign form
 * (see {@link percentSignValue}), in the unit its bare-number form counts.
 *
 * @param node The element.
 * @param name The attribute's local name.
 * @param perPercent How many units of the bare-number form make one percent:
 *   1000 for DrawingML's ST_Percentage family (§20.1.10.40), 1 for a chart's
 *   whole percents.
 * @returns The value in bare-number units, or undefined when absent or not a
 *   number in either spelling.
 */
export function poPercentAttr(
  node: PoNode | undefined,
  name: string,
  perPercent: number,
): number | undefined {
  return percentValue(poAttr(node, name), perPercent);
}

/**
 * The value of an attribute {@link poPercentAttr} reads, for a tree of another kind.
 *
 * @param raw The attribute value, or undefined where it is absent.
 * @param perPercent How many units of the bare-number form make one percent.
 * @returns The value in bare-number units, or undefined when it is no number in either spelling.
 */
export function percentValue(raw: string | undefined, perPercent: number): number | undefined {
  if (raw === undefined) return undefined;
  const pct = percentSignValue(raw);
  if (pct !== undefined) return pct * perPercent;
  const n = Number(raw);
  return Number.isFinite(n) ? n : undefined;
}

/** Shorthand for the `val` attribute (`@w:val`/…). */
export function poVal(node: PoNode | undefined): string | undefined {
  return poAttr(node, 'val');
}

/**
 * Read an OOXML boolean toggle property (§17.17.4): a present element with no
 * `val` (or `val` true/1/on) is `true`; `false`/`0`/`off` is `false`; an absent
 * element (`node` undefined) is undefined ("inherit").
 */
export function poToggle(node: PoNode | undefined): boolean | undefined {
  if (!node) return undefined;
  const v = poAttr(node, 'val');
  if (v === undefined) return true;
  return !(v === 'false' || v === '0' || v === 'off');
}

/** Concatenate the node's direct `#text` leaf children into a single string. */
export function poText(node: PoNode | undefined): string {
  if (!node) return '';
  const children = poChildren(node);
  let out = '';
  for (const c of children as ReadonlyArray<unknown>) {
    if (c && typeof c === 'object' && TEXT_KEY in c) {
      const t = (c as Record<string, unknown>)[TEXT_KEY];
      if (typeof t === 'string') out += t;
      else if (typeof t === 'number') out += String(t);
    }
  }
  return out;
}

/**
 * Walk a chain of tags from the tree root, descending into the first child that
 * matches each successive `path` segment. Returns the node at the path end, or
 * undefined if any segment is missing.
 */
export function poFindByPath(tree: PoTree, path: ReadonlyArray<string>): PoNode | undefined {
  let cursor: ReadonlyArray<PoNode> = tree;
  let current: PoNode | undefined;
  for (const seg of path) {
    current = cursor.find((n) => poIs(n, seg));
    if (!current) return undefined;
    cursor = poChildren(current);
  }
  return current;
}

/** Depth-first search for the first descendant with the given `tag`. */
export function poFindDescendant(node: PoNode | undefined, tag: string): PoNode | undefined {
  if (!node) return undefined;
  for (const child of poChildren(node)) {
    if (poIs(child, tag)) return child;
    const found = poFindDescendant(child, tag);
    if (found) return found;
  }
  return undefined;
}
