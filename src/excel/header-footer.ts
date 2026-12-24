// Sheet header/footer expansion (E-SHEET W4). Excel stores a print header/footer
// as a single string in a `&`-code mini-language: `&L`/`&C`/`&R` switch the
// left / centre / right region, field codes (`&P` page, `&N` total, `&A` sheet
// name, …) inject values, and `&B`/`&I` toggle bold/italic. We expand one string
// into header/footer band content, with `&P`/`&N` as dynamic PAGE/NUMPAGES field
// runs the renderer resolves per page. On a page of ours each region is a block of
// lines of its own, as Excel prints them; for a Word document regions that stand
// together stand on ONE line, separated by tab stops at the middle and the far edge
// of the band, the way Word writes the same header. A single region is lines of its
// own, aligned. `&B`/`&I`/`&U`/`&S` toggle bold/italic/underline/
// strike, `&nn` sets the point size, `&Krrggbb` the colour, and
// `&"family,style"` the face, its weight and its slant (`+` and `-` for the
// theme's own faces); what names no face is in the workbook's Normal font. `&F` and `&D`/`&T` are the caller's to supply (a
// file name, a reference date) and are dropped without one; `&Z` paths, `&G`
// pictures and the rarer looks of letters are dropped outright. What is dropped is
// told (`headerGapLosses`).

import type {
  Alignment,
  BodyElement,
  ParagraphProperties,
  Run,
  RunProperties,
  TabStop,
} from '@/core/document-model';
import type { Loss } from '@/core/ir/loss';
import type { SheetThemeFaces } from '@/core/ir/sheet';
import type { XlsxFont } from '@/core/spreadsheet-model';
import { excelLineParts } from '@/core/fonts/excel-face-lines';

import { pt } from '@/core/ir';
import { FEATURES } from '@/core/ir/features';
import { NO_DAY } from '@/excel/formula';
import { runPropsOfFont } from '@/excel/print-model';
import { withSheetSymbolsRead } from '@/excel/symbol-words';

// §18.3.1.55 — the theme-colour order a header/footer's `&K` reference indexes,
// which is the workbook's own (§18.8.3): background first, then text.
const HEADER_THEME_SLOTS: ReadonlyArray<string> = [
  'lt1',
  'dk1',
  'lt2',
  'dk2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hlink',
  'folHlink',
];

/**
 * Lighten or darken a theme colour by a header/footer tint (§18.3.1.55): the
 * value is a fraction of the way to white, or to black when the sign is minus.
 *
 * @param hex     The theme colour, RRGGBB.
 * @param amount  0..1.
 * @param darken  True for a `-` sign.
 * @returns The tinted colour, RRGGBB.
 */
function applyHeaderTint(hex: string, amount: number, darken: boolean): string {
  if (!(amount > 0)) return hex.toUpperCase();
  const n = parseInt(hex, 16);
  const mix = (c: number): number =>
    darken ? Math.round(c * (1 - amount)) : Math.round(c + (255 - c) * amount);
  const r = mix((n >> 16) & 255);
  const g = mix((n >> 8) & 255);
  const b = mix(n & 255);
  return [r, g, b]
    .map((c) => c.toString(16).padStart(2, '0'))
    .join('')
    .toUpperCase();
}

interface Regions {
  readonly left: Array<Run>;
  readonly center: Array<Run>;
  readonly right: Array<Run>;
  /**
   * How many lines of a region end with the last that something was left out of: a date
   * nobody gave has its line all the same.
   */
  readonly heldLines: Map<ReadonlyArray<Run>, number>;
}

/** The three parts of a header or footer. */
type RegionName = 'left' | 'center' | 'right';

/** What a header or footer is printed with beside its own words. */
export interface HeaderFooterContext {
  /** The sheet's print scale; 1 where it is not given. */
  readonly scale?: number;
  /** The workbook's Normal font, which every region starts in. */
  readonly normalFont?: XlsxFont | undefined;
  /**
   * The workbook's file name, substituted for `&F`. A byte-oriented API does not
   * know it, so the caller supplies it; absent, `&F` is dropped.
   */
  readonly fileName?: string | undefined;
  /** The workbook theme, resolving a `&K` theme reference. */
  readonly themePalette?: ReadonlyMap<string, string> | undefined;
  /** Two codes of underlining one after the other are read as LibreOffice does. */
  readonly byLibreOffice?: boolean | undefined;
  /** The faces of the workbook's theme; absent, `-` is the Normal font's, as LibreOffice has it. */
  readonly themeFaces?: SheetThemeFaces | undefined;
  /**
   * The reference date `&D`/`&T` print. An explicit input, never the wall clock;
   * absent, both are dropped.
   */
  readonly now?: Date | undefined;
  /**
   * The band is laid out as a page by us: each part then stands in it on lines of its
   * own (see {@link stackedParts}). A Word document has them on shared ones.
   */
  readonly ofPage?: 'header' | 'footer' | undefined;
  /** Hears of each thing the string asks for and the page does not get. */
  readonly onGap?: ((gap: HeaderGap) => void) | undefined;
}

/** The codes nothing is printed for, each with what goes with it and why. */
const GAPS = {
  D: `the date is left out ${NO_DAY}`,
  T: `the time is left out ${NO_DAY}`,
  F: "the workbook's name is left out without a name set as `fileName`",
  Z: "the workbook's folder is left out: a reader of bytes has none",
  G: 'a picture is left out',
  O: 'letters are not drawn as outlines',
  H: 'the shadow of letters is left out',
} as const;

/** The code (§18.3.1.46) of something a header or footer asks for and does not get. */
export type HeaderGap = keyof typeof GAPS;

/**
 * What the printed headers and footers of a workbook lack, each thing once however many
 * sheets ask for it.
 *
 * @param gaps The sheets by the code of what they do not get.
 * @returns A loss for each code.
 */
export const headerGapLosses = (
  gaps: ReadonlyMap<HeaderGap, ReadonlySet<string>>,
): ReadonlyArray<Loss> =>
  [...gaps].map(([gap, sheets]) => {
    const [first] = sheets;
    return {
      severity: 'dropped',
      feature: FEATURES.headersFooters,
      detail: `in a header or footer ${GAPS[gap]}${sheets.size > 1 ? ` (${sheets.size} sheets)` : ''}`,
      ...(sheets.size === 1 ? { where: `sheet "${first}"` } : {}),
    };
  });

/**
 * Expand a print header/footer `&`-code string (E-SHEET W4) into header/footer band
 * content — one aligned paragraph per non-empty left/centre/right region — or `[]`
 * when every region is empty. `&P`/`&N` become dynamic PAGE/NUMPAGES field runs the
 * renderer resolves per page; non-deterministic or unsupported codes are dropped.
 *
 * @param formatString The raw `&`-code format string.
 * @param sheetName    The worksheet tab name, substituted for `&A`.
 * @param context      What it is printed with.
 */
export function buildHeaderFooterContent(
  formatString: string,
  sheetName: string,
  context: HeaderFooterContext = {},
): Array<BodyElement> {
  const regions = parseHeaderFooterString(formatString, sheetName, context);
  if (context.ofPage) return stackedParts(regions, context.ofPage, context.byLibreOffice === true);
  const out: Array<BodyElement> = [];
  const lines = {
    left: splitLines(regions.left),
    center: splitLines(regions.center),
    right: splitLines(regions.right),
  };
  const filled = (region: keyof typeof lines): number =>
    lines[region].filter((line) => line.length > 0).length;
  // One region is a line of its own, aligned. Two or three share ONE line, the
  // way Excel and every reader draw them: the left flush, the centre on the
  // middle of the band and the right against its far edge (§17.3.1.38 tab
  // stops, which is how Word writes the same header). Stacked as a paragraph
  // apiece, 45540_classic_Header.xlsx came back three lines deep where the
  // sheet has one.
  const alone =
    (filled('left') > 0 ? 1 : 0) + (filled('center') > 0 ? 1 : 0) + (filled('right') > 0 ? 1 : 0) <=
    1;
  if (alone) {
    const para = (runs: ReadonlyArray<Run>, alignment: Alignment): void => {
      for (const line of splitLines(runs)) {
        if (line.length > 0) {
          out.push({ kind: 'paragraph', paragraph: { properties: { alignment }, runs: line } });
        }
      }
    };
    para(regions.left, 'left');
    para(regions.center, 'center');
    para(regions.right, 'right');
    return out;
  }
  // A region may itself be several lines, and the k-th line of each stands with
  // the k-th line of the others.
  const deep = Math.max(lines.left.length, lines.center.length, lines.right.length);
  for (let i = 0; i < deep; i++) {
    const left = lines.left[i] ?? [];
    const center = lines.center[i] ?? [];
    const right = lines.right[i] ?? [];
    if (left.length + center.length + right.length === 0) continue;
    const runs: Array<Run> = [...left];
    if (center.length > 0) runs.push(TAB_RUN, ...center);
    if (right.length > 0) runs.push(TAB_RUN, ...right);
    // One tab goes to the first stop past the words before it: with nothing in the
    // middle the far edge has to be that stop.
    const tabs = center.length > 0 ? HEADER_STOPS : [FAR_STOP];
    out.push({ kind: 'paragraph', paragraph: { properties: { tabs }, runs } });
  }
  return out;
}

/** A line of a part of a header or footer. */
interface PartLine {
  readonly runs: ReadonlyArray<Run>;
  /** Of its largest letters. */
  readonly sizePt: number;
  /** How far under its baseline its faces go. */
  readonly descentPt: number;
}

/** The words of the parts on one line. */
type PartRuns = Partial<Readonly<Record<RegionName, ReadonlyArray<Run>>>>;

/** How high a line of the band is and how far down in it the baseline stands, in its letters' size. */
const LINE_EM = 1.2;
const BASELINE_EM = 1;

/** A line on which nothing is seen; the number of a page is, and so are underlined blanks. */
const isBlank = ({ runs }: Pick<PartLine, 'runs'>): boolean =>
  runs.every(
    ({ text, field, properties }) =>
      field === undefined && text.trim() === '' && properties.underline === undefined,
  );

/**
 * The lines of a part, the empty ones between them and before them too. Those at its end
 * have no height in Excel, neither empty ones nor ones of blanks: in its print of our probe
 * s16 the last words of a footer stand at its foot whatever comes after them.
 *
 * @param runs The part.
 * @param held How many of its lines have a height whatever is on them.
 */
function linesOfPart(runs: ReadonlyArray<Run>, held: number): Array<PartLine> {
  let last: RunProperties = runs[0]?.properties ?? {};
  const lines = splitLines(runs).map((line): PartLine => {
    const looks = line.length > 0 ? line.map(({ properties }) => properties) : [last];
    last = looks.at(-1)!;
    const sizes = looks.map(({ fontSizePt }) => fontSizePt ?? DEFAULT_HEADER_PT);
    const descents = looks.map(({ fontFamily }, i) => {
      const [, , descent] = excelLineParts(fontFamily?.ascii ?? '') ?? excelLineParts('arial')!;
      return (descent / 2048) * sizes[i]!;
    });
    return { runs: line, sizePt: Math.max(...sizes), descentPt: Math.max(...descents) };
  });
  while (lines.length > held && isBlank(lines.at(-1)!)) lines.pop();
  return lines.every(isBlank) ? [] : lines;
}

/**
 * The parts of a header or footer on a page of ours, each a block of its own: in Excel for
 * Mac's print of our probe s15 the left, the middle and the right of a header all begin at
 * its top, each on the lines of its own letters, and those of a footer all end at its foot.
 * Two lines beside three were a whole line too high there while they shared theirs, and
 * small letters beside large ones 9 pt too low in a header. LibreOffice sets each in the
 * middle of the band, which is as high as the highest.
 *
 * A footer's last line has its letters' descent over the margin's edge and, where the part
 * is one line, a point more (s15: Arial at 10, 20 and 24, Times New Roman at 10 and 14,
 * Courier New at 8, 10 and 16, margins of 0.3, 0.5 and 0.9 inch).
 *
 * Lines with the same baseline are one paragraph. Any other is as high as it is under the
 * one before it, however little that is: its letters stand over those of another part.
 *
 * @param regions       The parts.
 * @param band          Which of the two it is.
 * @param byLibreOffice Whether LibreOffice sets it.
 * @returns The band's paragraphs.
 */
function stackedParts(
  regions: Regions,
  band: 'header' | 'footer',
  byLibreOffice: boolean,
): Array<BodyElement> {
  const names = ['left', 'center', 'right'] as const;
  const parts = names.map((name) => {
    const runs = regions[name];
    const held = byLibreOffice ? Infinity : (regions.heldLines.get(runs) ?? 0);
    return { name, lines: linesOfPart(runs, held) };
  });
  const heightOf = (lines: ReadonlyArray<PartLine>): number =>
    lines.reduce((sum, { sizePt }) => sum + LINE_EM * sizePt, 0);
  const whole = Math.max(...parts.map(({ lines }) => heightOf(lines)));
  /** The lines that end so far down in the band, by where they do and by their size. */
  const rows = new Map<string, { footPt: number; sizePt: number; runs: PartRuns }>();
  for (const { name, lines } of parts) {
    const last = lines.at(-1);
    if (!last) continue;
    const spare = whole - heightOf(lines);
    const over =
      last.descentPt + (lines.length === 1 ? 1 : 0) - (LINE_EM - BASELINE_EM) * last.sizePt;
    let footPt = band === 'header' ? 0 : spare - Math.max(0, over);
    if (byLibreOffice) footPt = spare / 2;
    for (const line of lines) {
      const { runs, sizePt } = line;
      footPt += LINE_EM * sizePt;
      if (isBlank(line)) continue;
      const key = `${footPt.toFixed(2)} ${sizePt}`;
      const row = rows.get(key) ?? { footPt, sizePt, runs: {} };
      rows.set(key, { ...row, runs: { ...row.runs, [name]: runs } });
    }
  }
  const sorted = [...rows.values()].sort((a, b) => a.footPt - b.footPt);
  const isAlone = parts.filter(({ lines }) => lines.length > 0).length === 1;
  return sorted.map(({ footPt, sizePt, runs }, i): BodyElement => {
    const height = Math.max(0.01, footPt - (sorted[i - 1]?.footPt ?? 0));
    const left = whole - footPt;
    const properties: ParagraphProperties = {
      ...(isAlone ? { alignment: names.find((name) => runs[name])! } : {}),
      ...(isAlone ? {} : { tabs: runs.center ? HEADER_STOPS : [FAR_STOP] }),
      ...(Math.abs(height - LINE_EM * sizePt) < 0.01
        ? {}
        : { spacingLine: pt(height), spacingLineRule: 'exact' }),
      ...(i === sorted.length - 1 && left > 0.01 ? { spacingAfter: pt(left) } : {}),
    };
    if (isAlone)
      return { kind: 'paragraph', paragraph: { properties, runs: Object.values(runs)[0]! } };
    const across = [...(runs.left ?? [])];
    if (runs.center) across.push(TAB_RUN, ...runs.center);
    if (runs.right) across.push(TAB_RUN, ...runs.right);
    return { kind: 'paragraph', paragraph: { properties, runs: across } };
  });
}

/** The tab a header's regions are separated by. */
const TAB_RUN: Run = { text: '\t', properties: {} };

/**
 * §17.3.1.38 — the two stops a header's regions stand on: the middle of the
 * band and its far edge, both stated against the band itself rather than at a
 * distance, since only the layout knows how wide the band is.
 */
const FAR_STOP: TabStop = { positionPt: pt(0), relativeTo: 'right', alignment: 'right' };
const HEADER_STOPS: ReadonlyArray<TabStop> = [
  { positionPt: pt(0), relativeTo: 'center', alignment: 'center' },
  FAR_STOP,
];

/**
 * Break a region's runs at the line breaks Excel allows inside one — a header
 * region is not necessarily one line.
 *
 * The break is a literal CR/LF in the format string, not a `&`-code, so it
 * arrives as text. Left as text it is drawn: tdf58243.xlsx puts a CR LF in the
 * middle of its centre header and we rendered the carriage return as a missing
 * glyph — a tofu box mid-title — with the rest of the title running on after it
 * where every other reader starts a second line.
 */
function splitLines(runs: ReadonlyArray<Run>): Array<Array<Run>> {
  const lines: Array<Array<Run>> = [[]];
  for (const run of runs) {
    const parts = run.text.split(/\r\n|\r|\n/);
    for (let i = 0; i < parts.length; i++) {
      if (i > 0) lines.push([]);
      const text = parts[i]!;
      if (text.length > 0) lines[lines.length - 1]!.push({ ...run, text });
    }
  }
  return lines.map(withSheetSymbolsRead);
}

// Single-pass scan of the &-code string. The default region (before any &L/&C/&R)
// is the centre, matching Excel.
/** The point size a header run takes when neither it nor the workbook names one — the layout's own. */
const DEFAULT_HEADER_PT = 11;

// §18.3.1.46 — a style may be named in the language of the Excel that wrote the header:
// `&"Arial,Gras"` is bold. These are the beginnings of what Excel for Mac calls bold and
// italic in the languages it speaks, and Arial in its own `name` table; a blank stands
// before one that may be a part of another word.
const BOLD_NAMES =
  'bold| fed| fet|félkövér| gras|halvfet|kalın|krepko|lihavoi| lodi|negre|negri|pogrubion|tebal|tučn| vet|đậm|έντον|полужирн|מודגש|غامق|หนา|粗|太字|ボールド|굵|볼드'.split(
    '|',
  );
const ITALIC_NAMES =
  'itali|itáli|talik|obli| cors| curs|dőlt|etzan| kurs| kurz|miring|nghiêng|poševno|πλάγια|курсив|הטה|נטוי|مائل|เอียง|斜|イタリック|기울|이탤릭'.split(
    '|',
  );

/** Whether a font's style has one of these names in it. */
const isCalled = (style: string, names: ReadonlyArray<string>): boolean => {
  const words = ` ${style.toLowerCase()}`;
  return names.some((name) => words.includes(name));
};

function parseHeaderFooterString(
  s: string,
  sheetName: string,
  context: HeaderFooterContext,
): Regions {
  const { scale = 1, normalFont, fileName, themePalette, themeFaces, now, onGap } = context;
  const { fontFamily: normalFace, eastAsianLang } = normalFont ? runPropsOfFont(normalFont) : {};
  const regions: Regions = { left: [], center: [], right: [], heldLines: new Map() };
  let current: Array<Run> = regions.center;
  let bold = false;
  let italic = false;
  let underline: 'single' | 'double' | undefined;
  let verticalAlign: 'superscript' | 'subscript' | undefined;
  let strike = false;
  let sizePt: number | undefined;
  let colorHex: string | undefined;
  let face = normalFace;
  let buf = '';

  const runProps = (): RunProperties => {
    const effectivePt = (sizePt ?? normalFont?.sizePt ?? DEFAULT_HEADER_PT) * scale;
    return {
      ...(bold ? { bold: true } : {}),
      ...(italic ? { italic: true } : {}),
      ...(underline ? { underline } : {}),
      ...(verticalAlign ? { verticalAlign } : {}),
      ...(strike ? { strike: true } : {}),
      // The print scale shrinks everything printed on the page, headers included:
      // a header left at its literal size over a grid at half scale is twice as
      // tall as it should be — and a header band taller than the gap above the
      // top margin pushes the body down, which costs rows and, on tdf58243.xlsx,
      // a whole third page. A run that names no size takes the sheet's own.
      ...(effectivePt !== DEFAULT_HEADER_PT ? { fontSizePt: pt(effectivePt) } : {}),
      ...(colorHex !== undefined ? { colorHex } : {}),
      ...(face !== undefined ? { fontFamily: face } : {}),
      ...(eastAsianLang !== undefined ? { eastAsianLang } : {}),
    };
  };
  const flush = (): void => {
    if (buf.length > 0) {
      current.push({ text: buf, properties: runProps() });
      buf = '';
    }
  };
  const pushField = (field: 'PAGE' | 'NUMPAGES'): void => {
    flush();
    current.push({ text: '1', properties: runProps(), field });
  };

  let i = 0;
  while (i < s.length) {
    const ch = s[i]!;
    if (ch !== '&') {
      buf += ch;
      i++;
      continue;
    }
    const next = s[i + 1];
    if (next === undefined) {
      buf += '&'; // a trailing, code-less ampersand
      break;
    }
    if (next === '&') {
      buf += '&'; // escaped literal ampersand
      i += 2;
      continue;
    }
    if (next === 'L' || next === 'C' || next === 'R') {
      flush();
      current = next === 'L' ? regions.left : next === 'R' ? regions.right : regions.center;
      // Each region starts from the sheet's own header font. Carrying the state
      // across the switch puts the left region's 16pt bold onto the page number
      // in the right one, which is not what the file means or what LibreOffice
      // prints — tdf171828's footer sets Bold Italic 12pt for its centre and
      // then writes a plain "Seite &P" on the right.
      bold = false;
      italic = false;
      underline = undefined;
      verticalAlign = undefined;
      strike = false;
      sizePt = undefined;
      colorHex = undefined;
      face = normalFace;
      i += 2;
      continue;
    }
    if (next === 'P') {
      pushField('PAGE');
      i += 2;
      continue;
    }
    if (next === 'N') {
      pushField('NUMPAGES');
      i += 2;
      continue;
    }
    if (next === 'A') {
      buf += sheetName; // the worksheet tab name
      i += 2;
      continue;
    }
    if (next === 'B') {
      flush();
      bold = !bold;
      i += 2;
      continue;
    }
    if (next === 'I') {
      flush();
      italic = !italic;
      i += 2;
      continue;
    }
    // §18.3.1.46 — `&U` takes away any line there is, `&E` makes one of two and takes away
    // only two: Excel for Mac prints a part under `&U&E` with two lines, one under `&E&U`
    // or `&U&E&E` with none (our probe s15). LibreOffice puts either in the other's place.
    if (next === 'U' || next === 'E') {
      flush();
      const line = next === 'U' ? 'single' : 'double';
      const isOff = underline === line || (next === 'U' && !context.byLibreOffice);
      underline = isOff && underline ? undefined : line;
      i += 2;
      continue;
    }
    // Letters raised and lowered take each other's place in both (s15); the code again
    // takes it away.
    if (next === 'X' || next === 'Y') {
      flush();
      const place = next === 'X' ? 'superscript' : 'subscript';
      verticalAlign = verticalAlign === place ? undefined : place;
      i += 2;
      continue;
    }
    if (next === 'S') {
      flush();
      strike = !strike;
      i += 2;
      continue;
    }
    if (next === 'K') {
      // §18.3.1.55 — `&K` takes SIX hex digits, or a theme reference written as
      // two digits of theme-colour index, a sign and three of tint: `&K01+000`
      // is the theme's first colour at no tint. Read as hex, that reference
      // consumed the "01" and left "+000" on the page as text — and the colour
      // it was meant to reset never reset, so HeaderFooterComplexFormats.xlsx
      // ran red from its "RedUnderlined" to the end of the line.
      i += 2;
      const themed = /^(\d\d)([+-])(\d\d\d)/.exec(s.slice(i));
      if (themed) {
        i += themed[0].length;
        const slot = HEADER_THEME_SLOTS[Number(themed[1])];
        const base = slot ? themePalette?.get(slot) : undefined;
        flush();
        colorHex = base
          ? applyHeaderTint(base, Number(themed[3]) / 1000, themed[2] === '-')
          : undefined;
        continue;
      }
      let hex = '';
      while (hex.length < 6 && i < s.length && /[0-9A-Fa-f]/.test(s[i]!)) {
        hex += s[i]!;
        i++;
      }
      if (hex.length === 6) {
        flush();
        colorHex = hex.toUpperCase();
      }
      continue;
    }
    if (next === '"') {
      // §18.3.1.46 `&"font,style"` — the face and its style. A hyphen for the face is the
      // one of the theme's body, a plus the one of its headings: Microsoft's page on the
      // codes of headers says so, and Excel for Mac prints it (probe w13).
      i += 2;
      let spec = '';
      while (i < s.length && s[i] !== '"') {
        spec += s[i]!;
        i++;
      }
      if (i < s.length) i++; // closing quote
      const comma = spec.indexOf(',');
      const name = (comma < 0 ? spec : spec.slice(0, comma)).trim();
      const style = comma < 0 ? '' : spec.slice(comma + 1);
      flush();
      if (name === '-') face = themeFaces ? { ascii: themeFaces.body } : normalFace;
      else if (name === '+' && themeFaces) face = { ascii: themeFaces.heading };
      else if (name.length > 0) face = { ascii: name };
      if (style.length > 0) {
        bold = isCalled(style, BOLD_NAMES);
        italic = isCalled(style, ITALIC_NAMES);
      }
      continue;
    }
    if (next >= '0' && next <= '9') {
      // &nn — the point size for what follows. A header written at &16 and
      // rendered at the body size is the wrong size on every page.
      i += 1;
      let digits = '';
      while (i < s.length && s[i]! >= '0' && s[i]! <= '9') {
        digits += s[i]!;
        i++;
      }
      const n = Number(digits);
      if (Number.isFinite(n) && n > 0 && n <= 409) {
        flush();
        sizePt = n;
      }
      continue;
    }
    // §18.3.1.34 `&F` — the workbook's file name. A byte-oriented API does not
    // know it, so it arrives from the caller; without one the code drops, and
    // is told. Five of the first forty POI workbooks head every page with it.
    if (next === 'F' && fileName !== undefined && fileName.length > 0) {
      buf += fileName;
      i += 2;
      continue;
    }
    // §18.3.1.35 `&D` / §18.3.1.48 `&T` — the date and the time the page is
    // printed. The wall clock is not ours to read, so these resolve against the
    // caller's reference date and are dropped without one, exactly as `&F` is.
    // customIndexedColors.xlsx heads every page with `&D - - &T`.
    if ((next === 'D' || next === 'T') && now) {
      buf += next === 'D' ? shortDate(now) : clockTime(now);
      i += 2;
      continue;
    }
    // Any other code of one letter prints nothing; one that would have is told.
    if (isGap(next)) {
      onGap?.(next);
      flush();
      regions.heldLines.set(current, splitLines(current).length);
    }
    i += 2;
  }
  flush();
  return regions;
}

const isGap = (code: string | undefined): code is HeaderGap =>
  code !== undefined && Object.hasOwn(GAPS, code);

// §18.3.1.35 — `&D` prints the date in the system's short form, which for a
// library has to be one fixed spelling; this is the one Excel and Calc write
// under en-US (and the one the reference render prints). Read in UTC so the
// same reference date gives the same header on every host.
function shortDate(d: Date): string {
  const p = (n: number): string => String(n).padStart(2, '0');
  return `${p(d.getUTCMonth() + 1)}/${p(d.getUTCDate())}/${String(d.getUTCFullYear())}`;
}

// §18.3.1.48 — `&T`, the clock time, likewise in UTC and to the second.
function clockTime(d: Date): string {
  const p = (n: number): string => String(n).padStart(2, '0');
  return `${p(d.getUTCHours())}:${p(d.getUTCMinutes())}:${p(d.getUTCSeconds())}`;
}
