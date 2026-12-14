// ECMA-376 Part 1 §17.3.2.26 — a run's font is named per slot (`w:ascii`,
// `w:hAnsi`, `w:cs`, `w:eastAsia`), each slot inherited on its own through the
// document defaults, the style chains and the run's own properties. A slot no
// layer names is left to the application: "any default font which supports
// each type of content". Word's is Times New Roman, measured on our own probes
// in Word for Mac 16 with a styles part that has no `w:rFonts` anywhere:
// - the words report Times New Roman and break where its widths put them;
// - each slot falls to it on its own: a run naming only `w:ascii="Courier
//   New"` sets ten Ж in Times New Roman, the word after them at 179.60 pt as
//   with `w:hAnsi` named Times New Roman, against 144.00 for Courier New.
//
// §17.3.2.38 — a size no layer states (no `w:sz` in the run, its styles, the
// table style or `w:docDefaults`) is the application's too, and Word's is
// 10 pt. The same probe's words report 10 pt, and "Mother’s:" fits on one line
// of a 1080-twip fixed cell, which it overruns at 11 pt. The cascade's root is
// 11 pt; it marks a size it gave (`fontSizeDefault`) for this step to tell from
// a stated 11 pt.
//
// The documents that rely on it are the ones a program writes, such as a
// contract generator or an accounting export that states the size and the
// language in `w:docDefaults` and no font at all (PT-1755), or a package with
// no styles part at all (form_footnotes.docx). Word itself always writes a
// font into the defaults or the styles.
//
// A FlowDoc transform, on a copy, for laying a Word document out as Word does
// (layoutProfile 'word'). Only the ASCII and high-ANSI slots are named here:
// - The complex-script slot is not. The layout sets it, when unnamed, in the
//   run's ASCII face, which is then Times New Roman whenever nothing names that
//   one either. Word does not follow the ASCII face there: a `w:rtl` run whose
//   complex-script slot names no font is set in Times New Roman. So is one
//   whose slot points at the theme (`w:cstheme="minorBidi"`) in a document
//   whose `w:themeFontLang` states no `w:bidi` language, as the theme font then
//   names nothing (`themeFontsForLanguages`, src/word/theme-fonts.ts).
//   tdf87533_bidi.docx is one: it states only `w:val="ru-RU"`, and Word sets
//   its rtl runs in Times New Roman where the layout sets them in Calibri.
// - The East Asian slot follows the language, and the layout already picks the
//   Han face by the run's language.
// The sans face the layout falls back to for a character the run's own face
// lacks stays as it is (₸ is not in Tinos), and so do maths and chart labels,
// which are not text runs of the cascade.

import type {
  BodyElement,
  Comment,
  FontFamilyMap,
  Paragraph,
  ParagraphProperties,
  RunProperties,
  ShapeBlock,
  Table,
} from '@/core/document-model';
import type { Pt } from '@/core/ir';
import { halfPtToPt } from '@/core/ir';

/** The face Word sets a slot in that no layer of the cascade names (§17.3.2.26). */
export const WORD_DEFAULT_FONT = 'Times New Roman';

/** The size Word sets a run in that no layer of the cascade states one for (§17.3.2.38). */
export const WORD_DEFAULT_FONT_SIZE_PT: Pt = halfPtToPt(20);

/** The slots given {@link WORD_DEFAULT_FONT}; the complex-script one follows `ascii`. */
const FILLED_SLOTS = ['ascii', 'hAnsi'] as const;

/**
 * Word's default font made explicit: every run, paragraph mark and list marker
 * of a resolved Word body whose ASCII or high-ANSI slot names no font is given
 * {@link WORD_DEFAULT_FONT} in that slot (§17.3.2.26), and every one whose size
 * no layer stated (`fontSizeDefault`) is set in {@link WORD_DEFAULT_FONT_SIZE_PT}
 * (§17.3.2.38). Recurses into tables and shape text. Returns a new tree where anything
 * changed and the same objects where nothing did; the input is not touched.
 *
 * @param body The body, its properties already resolved by the reader.
 * @returns The body with those slots named and those sizes stated.
 */
export function withWordDefaultFont(body: ReadonlyArray<BodyElement>): ReadonlyArray<BodyElement> {
  return mapShared(body, visitElement);
}

/**
 * {@link withWordDefaultFont} over each body of a set: a document's notes, or
 * its header and footer bands.
 *
 * @param bodies The bodies, by id.
 * @returns The same ids, each body with its unnamed slots named; the map itself
 *          when no body changed.
 */
export function withWordDefaultFontOfEach(
  bodies: ReadonlyMap<string, ReadonlyArray<BodyElement>>,
): ReadonlyMap<string, ReadonlyArray<BodyElement>> {
  let changed = false;
  const out = new Map<string, ReadonlyArray<BodyElement>>();
  for (const [id, body] of bodies) {
    const next = withWordDefaultFont(body);
    if (next !== body) changed = true;
    out.set(id, next);
  }
  return changed ? out : bodies;
}

/**
 * {@link withWordDefaultFont} over a document's review comments, each body of
 * which is Word text like any other.
 *
 * @param comments The comments, by id.
 * @returns The same ids, each comment with its unnamed slots named; the map
 *          itself when no comment changed.
 */
export function withWordDefaultFontInComments(
  comments: ReadonlyMap<string, Comment>,
): ReadonlyMap<string, Comment> {
  let changed = false;
  const out = new Map<string, Comment>();
  for (const [id, comment] of comments) {
    const content = withWordDefaultFont(comment.content);
    if (content !== comment.content) changed = true;
    out.set(id, content === comment.content ? comment : { ...comment, content });
  }
  return changed ? out : comments;
}

// One filled object per distinct input: the reader shares one resolved
// properties object across every run the cascade gave the same result.
const filledRuns = new WeakMap<RunProperties, RunProperties>();
const filledParagraphs = new WeakMap<ParagraphProperties, ParagraphProperties>();

function named(name: string | undefined): boolean {
  return name !== undefined && name.trim() !== '';
}

function filledFamily(family: FontFamilyMap | undefined): FontFamilyMap | undefined {
  if (FILLED_SLOTS.every((slot) => named(family?.[slot]))) return undefined;
  const out: { -readonly [K in keyof FontFamilyMap]: FontFamilyMap[K] } = { ...family };
  for (const slot of FILLED_SLOTS) if (!named(out[slot])) out[slot] = WORD_DEFAULT_FONT;
  return out;
}

function fillRun(props: RunProperties): RunProperties {
  const hit = filledRuns.get(props);
  if (hit) return hit;
  const family = filledFamily(props.fontFamily);
  let out = family ? { ...props, fontFamily: family } : props;
  if (out.fontSizeDefault === true) {
    // The size is Word's now, as if stated: the run is set in it, and a
    // second pass finds nothing left to fill.
    const { fontSizeDefault: _default, ...stated } = out;
    out = { ...stated, fontSizePt: WORD_DEFAULT_FONT_SIZE_PT };
  }
  filledRuns.set(props, out);
  return out;
}

function fillParagraph(props: ParagraphProperties): ParagraphProperties {
  const hit = filledParagraphs.get(props);
  if (hit) return hit;
  // §17.3.1.29 — the mark is a run of the cascade too, and an empty paragraph
  // stands as tall as its face.
  const mark = props.runProperties ? fillRun(props.runProperties) : undefined;
  const out = mark && mark !== props.runProperties ? { ...props, runProperties: mark } : props;
  filledParagraphs.set(props, out);
  return out;
}

function visitElement(el: BodyElement): BodyElement {
  switch (el.kind) {
    case 'paragraph': {
      const paragraph = visitParagraph(el.paragraph);
      return paragraph === el.paragraph ? el : { ...el, paragraph };
    }
    case 'table': {
      const table = visitTable(el.table);
      return table === el.table ? el : { ...el, table };
    }
    case 'shape': {
      const shape = visitShape(el.shape);
      const paragraphProperties = fillParagraph(shape.paragraphProperties);
      if (shape === el.shape && paragraphProperties === shape.paragraphProperties) return el;
      return { ...el, shape: { ...shape, paragraphProperties } };
    }
    case 'image': {
      const paragraphProperties = fillParagraph(el.image.paragraphProperties);
      return paragraphProperties === el.image.paragraphProperties
        ? el
        : { ...el, image: { ...el.image, paragraphProperties } };
    }
    case 'chart': {
      const paragraphProperties = fillParagraph(el.chart.paragraphProperties);
      return paragraphProperties === el.chart.paragraphProperties
        ? el
        : { ...el, chart: { ...el.chart, paragraphProperties } };
    }
  }
}

function visitParagraph(p: Paragraph): Paragraph {
  const runs = mapShared(p.runs, (run) => {
    const properties = fillRun(run.properties);
    return properties === run.properties ? run : { ...run, properties };
  });
  const properties = fillParagraph(p.properties);
  if (runs === p.runs && properties === p.properties) return p;
  return { ...p, runs, properties };
}

function visitTable(table: Table): Table {
  const rows = mapShared(table.rows, (row) => {
    const cells = mapShared(row.cells, (cell) => {
      const content = withWordDefaultFont(cell.content);
      return content === cell.content ? cell : { ...cell, content };
    });
    return cells === row.cells ? row : { ...row, cells };
  });
  return rows === table.rows ? table : { ...table, rows };
}

function visitShape(shape: ShapeBlock): ShapeBlock {
  const text = shape.text;
  const content = text ? withWordDefaultFont(text.content) : undefined;
  const children = shape.children
    ? mapShared(shape.children, (child) => {
        const next = visitShape(child.shape);
        return next === child.shape ? child : { ...child, shape: next };
      })
    : undefined;
  const newText = text && content && content !== text.content ? { ...text, content } : undefined;
  const newChildren = children !== shape.children ? children : undefined;
  if (!newText && !newChildren) return shape;
  return {
    ...shape,
    ...(newText ? { text: newText } : {}),
    ...(newChildren ? { children: newChildren } : {}),
  };
}

/** `items` mapped by `f`, or `items` itself when `f` gave every item back unchanged. */
function mapShared<T>(items: ReadonlyArray<T>, f: (item: T) => T): ReadonlyArray<T> {
  let out: Array<T> | undefined;
  for (const [i, item] of items.entries()) {
    const next = f(item);
    if (next !== item) out ??= items.slice(0, i);
    out?.push(next);
  }
  return out ?? items;
}
