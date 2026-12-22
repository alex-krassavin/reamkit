/**
 * The fields that print a number of the pages: PAGE, NUMPAGES, SECTIONPAGES
 * and SECTION (ECMA-376 §17.16.5). Word works these out afresh wherever they
 * stand, in a header as in the body, a table, a text box and a note, and never
 * prints the result a file stores for them; read as stored, a cover's "Page 1
 * of 1" kept its 1 in a document of 56 pages. What each prints, and in whose
 * formatting, is measured in Word for Mac (our probes pg1 to pg4 and opf,
 * 22.12).
 */
import type {
  BodyElement,
  NumberingFormat,
  PageField,
  Paragraph,
  Run,
} from '@/core/document-model/types';
import { formatCounter } from '@/core/numbering/formats';

const PAGE_FIELDS: ReadonlySet<string> = new Set<PageField>([
  'PAGE',
  'NUMPAGES',
  'SECTIONPAGES',
  'SECTION',
]);

/** A page field's code, read: the field, and its switches as written. */
export interface PageFieldCode {
  readonly field: PageField;
  /** What follows the field's name, trimmed (see `Run.fieldSwitches`). */
  readonly switches?: string;
  /**
   * §17.16.4.3.4 `\* MERGEFORMAT` — the field keeps its stored result's
   * formatting. Without it Word prints the number in the formatting of the
   * code: of the first letter of the field's name for a complex field, and of
   * the paragraph alone for a `w:fldSimple`, whose code has none of its own.
   */
  readonly keepsResultFormat: boolean;
}

/**
 * Read a field's code as a page field's: its first word, in any case.
 *
 * @param code The field's instruction text.
 * @returns The field it is, or `undefined` for any other field.
 */
export function pageFieldCode(code: string | undefined): PageFieldCode | undefined {
  const m = /^\s*([A-Za-z]+)([^]*)$/.exec(code ?? '');
  const name = m?.[1]?.toUpperCase();
  if (name === undefined || !PAGE_FIELDS.has(name)) return undefined;
  const switches = m![2]!.trim();
  return {
    field: name as PageField,
    ...(switches !== '' ? { switches } : {}),
    keepsResultFormat: /\\\*\s*"?mergeformat\b/i.test(switches),
  };
}

// §17.16.4.3.1 — the numerals a `\*` switch names, by its name in lower case.
// Those of two cases take the case of the switch's first letter: `roman` is
// "xii", `ROMAN` and `Roman` "XII".
const SWITCH_FORMATS: ReadonlyMap<string, readonly [NumberingFormat, NumberingFormat]> = new Map([
  ['arabic', ['decimal', 'decimal']],
  ['roman', ['lowerRoman', 'upperRoman']],
  ['alphabetic', ['lowerLetter', 'upperLetter']],
  ['ordinal', ['ordinal', 'ordinal']],
  ['cardtext', ['cardinalText', 'cardinalText']],
  ['ordtext', ['ordinalText', 'ordinalText']],
  ['arabicdash', ['numberInDash', 'numberInDash']],
]);

/** What a page field's switches ask of its number. */
interface FieldFormat {
  readonly format?: NumberingFormat;
  /** `\# 000` — at least so many digits. */
  readonly digits?: number;
  readonly letters?: 'upper' | 'firstCap';
}

function fieldFormat(switches: string | undefined): FieldFormat {
  if (switches === undefined) return {};
  let format: NumberingFormat | undefined;
  let letters: 'upper' | 'firstCap' | undefined;
  for (const [, name] of switches.matchAll(/\\\*\s*"?([A-Za-z]+)/g)) {
    const key = name!.toLowerCase();
    const known = SWITCH_FORMATS.get(key);
    if (known) format = known[name![0] === name![0]!.toLowerCase() ? 0 : 1];
    else if (key === 'upper') letters = 'upper';
    else if (key === 'firstcap') letters = 'firstCap';
  }
  const picture = /\\#\s*"?(0+)(?![^\s"])/.exec(switches)?.[1];
  return {
    ...(format !== undefined ? { format } : {}),
    ...(picture !== undefined ? { digits: picture.length } : {}),
    ...(letters !== undefined ? { letters } : {}),
  };
}

/** The place a page field stands at, as the fields print it. */
export interface PageFieldPlace {
  /** The page's number in its section's count (§17.6.12). */
  readonly pageNumber: number;
  /** The numerals of the section the field stands in (`w:pgNumType w:fmt`). */
  readonly pageNumberFormat?: NumberingFormat | undefined;
  /** How many pages the document has. */
  readonly totalPages: number;
  /** The field's section, the first being 1. */
  readonly section: number;
  /** How many pages the field's section has text on. */
  readonly sectionPages: number;
}

/**
 * What a page field prints at a place: a PAGE in the numerals its section
 * numbers its pages in and the others in digits, each in the numerals a switch
 * of its own names instead. A format with no numeral for the number, a Roman
 * zero, prints it in digits.
 *
 * @param run   The field's run.
 * @param place Where it stands.
 * @param lang  The run's language, which ordinals and spelled numbers take.
 * @returns The text it prints.
 */
export function pageFieldText(
  run: Pick<Run, 'field' | 'fieldSwitches'>,
  place: PageFieldPlace,
  lang?: string,
): string {
  const n =
    run.field === 'PAGE'
      ? place.pageNumber
      : run.field === 'NUMPAGES'
        ? place.totalPages
        : run.field === 'SECTIONPAGES'
          ? place.sectionPages
          : place.section;
  const own = fieldFormat(run.fieldSwitches);
  if (own.digits !== undefined) return String(n).padStart(own.digits, '0');
  const format = own.format ?? (run.field === 'PAGE' ? place.pageNumberFormat : undefined);
  const text = format === undefined ? '' : formatCounter(format, n, lang).trim();
  // A list's spelled number opens with a capital, "Twelve", a field's does not.
  const spelled = format === 'cardinalText' || format === 'ordinalText';
  const lower = spelled ? text.slice(0, 1).toLowerCase() + text.slice(1) : text;
  const shown = lower !== '' ? lower : String(n);
  if (own.letters === 'upper') return shown.toUpperCase();
  if (own.letters === 'firstCap') return shown.slice(0, 1).toUpperCase() + shown.slice(1);
  return shown;
}

/**
 * Every numeral a page field with a switch of its own may print, for the faces
 * that must hold them: none where it prints digits.
 *
 * @param run  The field's run.
 * @param lang The run's language.
 * @returns The characters, repeated as they come.
 */
export function pageFieldNumerals(
  run: Pick<Run, 'field' | 'fieldSwitches'>,
  lang?: string,
): string {
  if (fieldFormat(run.fieldSwitches).format === undefined) return '';
  const at = (n: number): string =>
    pageFieldText(run, { pageNumber: n, totalPages: n, section: n, sectionPages: n }, lang);
  return Array.from({ length: 200 }, (_, i) => at(i + 1)).join('');
}

/**
 * The runs of some content replaced one by one, in tables and text boxes too,
 * however deep.
 *
 * @param content The content.
 * @param replace What stands for each run: the run itself to leave it.
 * @returns The content; `content` itself where no run was replaced.
 */
export function mapRuns(
  content: ReadonlyArray<BodyElement>,
  replace: (run: Run, paragraph: Paragraph) => Run,
): ReadonlyArray<BodyElement> {
  return mapShared(content, (el) => {
    if (el.kind === 'paragraph') {
      const runs = mapShared(el.paragraph.runs, (run) => replace(run, el.paragraph));
      return runs === el.paragraph.runs ? el : { ...el, paragraph: { ...el.paragraph, runs } };
    }
    if (el.kind === 'table') {
      const rows = mapShared(el.table.rows, (row) => {
        const cells = mapShared(row.cells, (cell) => {
          const inner = mapRuns(cell.content, replace);
          return inner === cell.content ? cell : { ...cell, content: inner };
        });
        return cells === row.cells ? row : { ...row, cells };
      });
      return rows === el.table.rows ? el : { ...el, table: { ...el.table, rows } };
    }
    if (el.kind === 'shape' && el.shape.text) {
      const inner = mapRuns(el.shape.text.content, replace);
      if (inner === el.shape.text.content) return el;
      return { ...el, shape: { ...el.shape, text: { ...el.shape.text, content: inner } } };
    }
    return el;
  });
}

/** `items` mapped by `f`: the same array where `f` changed none of them. */
function mapShared<T>(items: ReadonlyArray<T>, f: (item: T) => T): ReadonlyArray<T> {
  let out: Array<T> | undefined;
  items.forEach((item, i) => {
    const next = f(item);
    if (next !== item) out ??= items.slice(0, i);
    out?.push(next);
  });
  return out ?? items;
}

/**
 * Whether some content holds a page field, in a table or a text box too.
 *
 * @param content The content.
 * @returns Whether it does.
 */
export function hasPageField(content: ReadonlyArray<BodyElement>): boolean {
  return content.some((el) =>
    el.kind === 'paragraph'
      ? el.paragraph.runs.some((run) => run.field !== undefined)
      : el.kind === 'table'
        ? el.table.rows.some((row) => row.cells.some((cell) => hasPageField(cell.content)))
        : el.kind === 'shape' && el.shape.text !== undefined && hasPageField(el.shape.text.content),
  );
}
