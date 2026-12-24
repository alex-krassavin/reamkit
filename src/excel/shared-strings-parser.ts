// ECMA-376 Part 1 §18.4.8 — Shared Strings Table.
// xl/sharedStrings.xml stores deduplicated cell strings. Cells with type
// "s" reference a string by index into this table.

import { XMLParser } from 'fast-xml-parser';

import type { SheetRichRun } from '@/core/spreadsheet-model';
import type { WorkbookColors } from '@/excel/styles-parser';

import { resolveInternalEntities } from '@/core/opc/xml-entities';
import { decodeXstring } from '@/excel/escaped-text';
import { DEFAULT_WORKBOOK_COLORS, workbookColorHex, workbookColorRef } from '@/excel/styles-parser';
import { underlineNamed } from '@/excel/underline';

const decoder = new TextDecoder('utf-8');

const parser = new XMLParser({
  // §4.1 of XML 1.0: a numeric character reference is not an entity — `&#10;`
  // IS a line feed and every parser must decode it. fast-xml-parser gates that
  // on `htmlEntities`, which defaults to false, so `&#10;` reached the page as
  // five literal characters (formats.xlsx writes "Hello,&#10;Calc!"). Named
  // HTML entities come along with the switch; in XML they are undefined anyway,
  // and reading `&nbsp;` as a space beats drawing it. Entities a DOCTYPE
  // declares the parser never registers at all, so they are resolved before it
  // sees the text — see resolveInternalEntities.
  htmlEntities: true,
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  textNodeName: '#text',
  parseAttributeValue: false,
  parseTagValue: false,
  trimValues: false,
  // Tolerate an explicit `x:` namespace prefix (<x:sst>, <x:si>, <x:t>) used by
  // some producers — see workbook-parser.ts.
  removeNSPrefix: true,
});

// ECMA-376 Part 1 §3.2.2 / Excel limit: a cell holds at most 32 767 characters.
// Strings longer than this are invalid; capping here is both spec-correct and a
// DoS guard — a crafted ~1 MB shared string referenced by thousands of cells
// would otherwise be shaped/measured per cell and hang the renderer.
const MAX_CELL_CHARS = 32_767;

function capLen(s: string): string {
  return s.length > MAX_CELL_CHARS ? s.slice(0, MAX_CELL_CHARS) : s;
}

/**
 * The flattened text of every shared string (a cell with `t="s"` indexes into it),
 * plus — for the strings that carry per-run formatting — the parsed rich runs
 * (E-SHEET W6). `runs[i]` is undefined unless si `i` has ≥ 2 runs OR a single run
 * that actually sets formatting, so the common plain-text case stays cheap.
 */
export interface SharedStrings {
  /** The flattened text of each shared string, parallel to the `<si>` order. */
  readonly texts: ReadonlyArray<string>;
  /** Per-index rich runs, parallel to {@link SharedStrings.texts}; `undefined` for plain strings. */
  readonly runs: ReadonlyArray<ReadonlyArray<SheetRichRun> | undefined>;
}

/**
 * Parse `xl/sharedStrings.xml` (§18.4.8) into the deduplicated string table plus,
 * for rich strings, their per-run formatting. Each string is capped to the Excel
 * cell limit (32 767 chars).
 *
 * @param data   The part.
 * @param colors What a run's colour can point at: the workbook's own.
 * @returns The strings.
 */
export function parseSharedStrings(
  data: Uint8Array,
  colors: WorkbookColors = DEFAULT_WORKBOOK_COLORS,
): SharedStrings {
  const xml = resolveInternalEntities(decoder.decode(data));
  const tree = parser.parse(xml) as Record<string, unknown>;
  const sst = tree['sst'];
  if (!sst || typeof sst !== 'object') return { texts: [], runs: [] };
  // §18.4.8 names the item `<si>`; the 2006 beta of the format named it
  // `<sstItem>` and is otherwise identical here. sample-beta.xlsx is one of
  // those, and reading only `si` left every one of its labels blank while the
  // numbers beside them printed — half a sheet, silently.
  const siRaw =
    (sst as Record<string, unknown>)['si'] ?? (sst as Record<string, unknown>)['sstItem'];
  const items = Array.isArray(siRaw) ? siRaw : siRaw !== undefined ? [siRaw] : [];
  const texts: Array<string> = [];
  const runs: Array<ReadonlyArray<SheetRichRun> | undefined> = [];
  for (const item of items) {
    const parsed = parseRichText(item, colors);
    texts.push(parsed.text);
    runs.push(parsed.runs);
  }
  return { texts, runs };
}

/** A text and its pieces, which it has only where a run states a font (≥ 1 `<r>` with an `<rPr>`). */
export interface RichText {
  readonly text: string;
  readonly runs: ReadonlyArray<SheetRichRun> | undefined;
}

/**
 * §18.4.8 CT_Rst — a text of the workbook's (`<si>`) or of a cell's own (`<is>`): a bare
 * `<t>`, or a sequence of runs.
 *
 * @param si     The parsed node.
 * @param colors What a run's colour can point at.
 * @returns The text, no more of it than a cell holds, and its pieces.
 */
export function parseRichText(si: unknown, colors: WorkbookColors): RichText {
  const { text, runs } = extractSi(si, colors);
  return { text: capLen(text), runs };
}

/**
 * The pieces a text is shown and written in: those it is stated in, unless a caller has put
 * other words in its place.
 *
 * @param text The text.
 * @param runs Its pieces, where it has any.
 * @returns The pieces; undefined for a text in one font.
 */
export function piecesOf(
  text: string | undefined,
  runs: ReadonlyArray<SheetRichRun> | undefined,
): ReadonlyArray<SheetRichRun> | undefined {
  if (!runs || runs.length === 0) return undefined;
  return runs.map((run) => run.text).join('') === text ? runs : undefined;
}

function extractSi(si: unknown, colors: WorkbookColors): RichText {
  if (typeof si === 'string') return { text: si, runs: undefined };
  if (typeof si === 'number') return { text: String(si), runs: undefined };
  if (!si || typeof si !== 'object') return { text: '', runs: undefined };
  const obj = si as Record<string, unknown>;
  // A plain <si><t>…</t></si> — no per-run formatting.
  const direct = textOf(obj['t']);
  if (direct) return { text: direct, runs: undefined };
  // Rich text: <si><r><rPr>…</rPr><t>…</t></r>…</si>.
  const r = obj['r'];
  const rs = Array.isArray(r) ? r : r && typeof r === 'object' ? [r] : [];
  if (rs.length === 0) return { text: '', runs: undefined };
  const runs: Array<SheetRichRun> = [];
  let anyFormatting = false;
  for (const rr of rs) {
    const ro = rr as Record<string, unknown> | undefined;
    const text = textOf(ro?.['t']);
    if (text.length === 0) continue;
    const run = richRun(text, ro?.['rPr'], colors);
    if (Object.keys(run).length > 1) anyFormatting = true; // more than just `text`
    runs.push(run);
  }
  const text = runs.map((x) => x.text).join('');
  // Only surface runs when at least one carries formatting — otherwise the plain
  // text path is identical and cheaper (and keeps existing snapshots unchanged).
  return { text, runs: anyFormatting && runs.length > 0 ? runs : undefined };
}

/**
 * §18.4.7 `<rPr>` — a run's own font properties (NOT a cellXf index): bold,
 * italic, underline, strike, colour, size, vertical alignment and face.
 * Shared with the comments part, whose `<text>` is the same rich string.
 *
 * @param text The run's text.
 * @param rPr  The parsed `<rPr>` node, if the run has one.
 * @param colors What its colour can point at.
 * @returns The run.
 */
export function richRun(
  text: string,
  rPr: unknown,
  colors: WorkbookColors = DEFAULT_WORKBOOK_COLORS,
): SheetRichRun {
  const p = rPr && typeof rPr === 'object' ? (rPr as Record<string, unknown>) : undefined;
  if (!p) return { text };
  const out: { -readonly [K in keyof SheetRichRun]: SheetRichRun[K] } = { text };
  // An <rPr> states the run's WHOLE font, so a run that omits <b> inside a bold
  // cell is not bold — `false`, not "say nothing". Recording only the positive
  // case printed tdf171828.xlsx's "ohne Sondertilgung" entirely bold where the
  // file bolds "ohne" alone.
  out.bold = has(p, 'b');
  out.italic = has(p, 'i');
  // …and §18.8.22's `<u>` says WHICH underline, not whether: `val="none"` is a
  // name in ST_UnderlineValues, so the boolean reader beside it takes it for a
  // switch nobody turned off.
  const line = 'u' in p ? underlineNamed(attrStr(p['u'], 'val')) : undefined;
  if (line?.underline) Object.assign(out, line);
  // §18.8.37 `<strike/>` — the third of the boolean toggles, and the one this
  // reader skipped: 58315.xlsx crosses out "-338" in the middle of a cell that
  // reads "320-338 350", and we printed all three runs plain.
  out.strike = has(p, 'strike');
  const color = workbookColorHex(p['color'], colors);
  if (color) out.colorHex = color;
  const colorRef = workbookColorRef(p['color']);
  if (colorRef !== undefined) out.colorRef = colorRef;
  const sz = attrNum(p['sz'], 'val');
  if (sz !== undefined) out.sizePt = sz;
  const vert = attrStr(p['vertAlign'], 'val');
  if (vert === 'superscript' || vert === 'subscript') out.vertAlign = vert;
  const face = attrStr(p['rFont'], 'val');
  if (face) out.fontName = face;
  const charset = attrNum(p['charset'], 'val');
  if (charset !== undefined && Number.isInteger(charset)) out.charset = charset;
  const family = attrNum(p['family'], 'val');
  if (family !== undefined && Number.isInteger(family)) out.family = family;
  const scheme = attrStr(p['scheme'], 'val');
  if (scheme === 'minor' || scheme === 'major') out.scheme = scheme;
  return out;
}

// A boolean rPr toggle (<b/>, <i/>, <u/>) is present unless it carries val="0".
function has(p: Record<string, unknown>, key: string): boolean {
  if (!(key in p)) return false;
  const node = p[key];
  const val = attrStr(node, 'val');
  return val !== '0' && val !== 'false';
}

function attrStr(node: unknown, key: string): string | undefined {
  if (!node || typeof node !== 'object') return undefined;
  const v = (node as Record<string, unknown>)[`@_${key}`];
  return typeof v === 'string' ? v : undefined;
}

function attrNum(node: unknown, key: string): number | undefined {
  const s = attrStr(node, key);
  if (s === undefined) return undefined;
  const n = Number(s);
  return Number.isFinite(n) ? n : undefined;
}

function textOf(node: unknown): string {
  if (typeof node === 'string') return decodeXstring(node);
  if (typeof node === 'number') return String(node);
  if (!node || typeof node !== 'object') return '';
  const obj = node as Record<string, unknown>;
  const inner = obj['#text'];
  if (typeof inner === 'string') return decodeXstring(inner);
  if (typeof inner === 'number') return String(inner);
  return '';
}
