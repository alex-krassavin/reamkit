// The conditional formats of a BIFF8 sheet (MS-XLS). They stand in two kinds of
// record, and a workbook of Excel 2007 or later has both:
//
// - CondFmt and up to three CF: a comparison or a formula, with the format a
//   match takes. What such a rule has that Excel 2003 did not know — its place
//   among all the sheet's rules, a colour of the theme, the kind it was made as —
//   follows in a CFEx that names it.
// - CondFmt12 and its CF12: everything else, the scales, bars, icons and top tens
//   among them. A CFEx may also add a CF12 to a CondFmt.
//
// Both write a formula as tokens (biff-formula.ts) and a format as a DXFN.

import type { ColorResolver } from '@/core/drawingml/colors';
import type {
  CfOperator,
  CfRule,
  CfRuleColorScale,
  CfRuleDataBar,
  CfRuleIconSet,
  Cfvo,
  CfvoType,
  ConditionalFormat,
  Dxf,
  MergedRange,
  TimePeriodKind,
  XlsxBorder,
  XlsxBorderEdge,
  XlsxFill,
  XlsxFont,
} from '@/core/spreadsheet-model';
import type { FormulaBook, FormulaCell } from '@/excel/xls/biff-formula';

import { BORDER_STYLES, FILL_PATTERNS } from '@/excel/xls/biff-styles';
import { THEME_SLOTS } from '@/excel/styles-parser';
import { applyTint } from '@/excel/tint';
import { biffFormulaText } from '@/excel/xls/biff-formula';
import { isFormatRule } from '@/excel/conditional-format';
import { underlineNumbered } from '@/excel/underline';
import { numberFormatCode } from '@/core/number-format';

const REC_CONDFMT = 0x01b0;
const REC_CF = 0x01b1;
const REC_CONDFMT12 = 0x0879;
const REC_CF12 = 0x087a;
const REC_CFEX = 0x087b;

/** FrtRefHeaderU, before the records of Excel 2007: rt (2), grbitFrt (2), ref8 (8). */
const FRT_HEADER = 12;

/** What of the workbook its rules are read with. */
export interface RuleBook {
  /** The colour a palette index stands for. */
  readonly color: (icv: number) => string | undefined;
  readonly theme: ColorResolver;
  /** The workbook's own number formats, by id. */
  readonly numFmts: ReadonlyMap<number, string>;
  readonly formulas: FormulaBook;
}

/** A sheet's rules, and why each that is not among them is not. */
export interface SheetRules {
  readonly formats: Array<ConditionalFormat>;
  readonly unread: ReadonlyArray<string>;
}

interface BiffRecord {
  readonly type: number;
  readonly data: Uint8Array;
}

/** A rule as it is read, or why it is not. */
type Read =
  | { readonly rule: CfRule; readonly unread?: undefined }
  | { readonly rule?: undefined; readonly unread: string };

const NO_FORMULA = { unread: 'a formula with parts this reader does not know' };
const NO_COLOR = { unread: 'a colour that is not stated' };
const BROKEN = { unread: 'a record that is cut short' };

/** A CF or CF12 comparison (cp) → the model's operator. */
const OPERATORS: ReadonlyArray<CfOperator | undefined> = [
  undefined,
  'between',
  'notBetween',
  'equal',
  'notEqual',
  'greaterThan',
  'lessThan',
  'greaterThanOrEqual',
  'lessThanOrEqual',
];

// The kinds of a rule (ct). A CF is one of the first two.
const CT_NONE = 0;
const CT_CELL_IS = 1;
const CT_FORMULA = 2;
const CT_COLOR_SCALE = 3;
const CT_DATA_BAR = 4;
const CT_FILTER = 5;
const CT_ICON_SET = 6;

// What a formula rule was made as (icfTemplate), where that says all there is to
// say of it. A rule about text, blanks or errors is read as its formula.
const TEMPLATE_UNIQUE = 0x07;
const TEMPLATE_ABOVE_AVERAGE = 0x19;
const TEMPLATE_BELOW_AVERAGE = 0x1a;
const TEMPLATE_DUPLICATE = 0x1b;
const TEMPLATE_ABOVE_OR_EQUAL = 0x1d;
const TEMPLATE_BELOW_OR_EQUAL = 0x1e;
const TEMPLATE_FIRST_PERIOD = 0x0f;
const PERIODS: ReadonlyArray<TimePeriodKind> = [
  'today',
  'tomorrow',
  'yesterday',
  'last7Days',
  'lastMonth',
  'nextMonth',
  'thisWeek',
  'nextWeek',
  'lastWeek',
  'thisMonth',
];

const ICON_SETS: ReadonlyArray<string> = [
  '3Arrows',
  '3ArrowsGray',
  '3Flags',
  '3TrafficLights1',
  '3TrafficLights2',
  '3Signs',
  '3Symbols',
  '3Symbols2',
  '4Arrows',
  '4ArrowsGray',
  '4RedToBlack',
  '4Rating',
  '4TrafficLights',
  '5Arrows',
  '5ArrowsGray',
  '5Rating',
  '5Quarters',
];

const CFVO_TYPES: ReadonlyArray<CfvoType | undefined> = [
  undefined,
  'num',
  'min',
  'max',
  'percent',
  'percentile',
  undefined,
  'formula',
];

/**
 * The conditional formats of a sheet.
 *
 * @param records The sheet's records, those of its charts not among them.
 * @param book    The workbook's colours, number formats, names and sheets.
 * @param dxfs    The workbook's differential formats, which every rule's own is added to.
 * @returns The formats, the CondFmt's first, and what is not read.
 */
export function parseSheetRules(
  records: ReadonlyArray<BiffRecord>,
  book: RuleBook,
  dxfs: Array<Dxf>,
): SheetRules {
  const unread: Array<string> = [];
  const classic: Array<Group> = [];
  const newer: Array<Group> = [];
  // A rule keeps its place among its group's whether or not it is read: the second
  // of two is still the second.
  let group: Group | undefined;
  let extended: Group | undefined;
  for (const { type, data } of records) {
    const c = new Reader(data);
    if (type === REC_CONDFMT) {
      group = readGroup(c);
      if (group) classic.push(group);
    } else if (type === REC_CF) {
      // LibreOffice leaves a rule the format has no kind for with none at all.
      if (data[0] === CT_NONE) group?.rules.push({ empty: true });
      else group?.rules.push(readCf(c, group.origin, book));
    } else if (type === REC_CONDFMT12) {
      c.at = FRT_HEADER;
      group = readGroup(c);
      if (group) newer.push(group);
    } else if (type === REC_CFEX) {
      c.at = FRT_HEADER;
      const isCf12 = c.u32() !== 0;
      const id = c.u16();
      const named = classic.find((g) => g.id === id);
      if (isCf12) extended = named;
      else if (named) extendRule(c, named, book);
      continue; // the CF12 that comes next is the one it announces
    } else if (type === REC_CF12) {
      const into = extended ?? group;
      if (into) into.rules.push(readCf12(c, into.origin, book));
      else unread.push('a rule that belongs to no cells');
    }
    extended = undefined;
  }

  const formats: Array<ConditionalFormat> = [];
  for (const { ranges, rules } of [...classic, ...newer]) {
    const read: Array<CfRule> = [];
    for (const [i, entry] of rules.entries()) {
      const { rule, dxf = {}, priority, stops, inactive, empty, unread: why } = entry;
      if (empty) continue;
      if (inactive) unread.push('a rule that is switched off');
      else if (rule === undefined) unread.push(why ?? BROKEN.unread);
      else {
        const place = { priority: priority ?? i + 1 };
        if (isFormatRule(rule)) {
          const dxfId = Object.keys(dxf).length > 0 ? dxfs.push(dxf) - 1 : undefined;
          read.push({
            ...rule,
            ...place,
            ...(dxfId !== undefined ? { dxfId } : {}),
            ...(stops ? { stopIfTrue: true } : {}),
          });
        } else read.push({ ...rule, ...place });
      }
    }
    if (read.length > 0) formats.push({ ranges, rules: read });
  }
  return { formats, unread };
}

/** A CondFmt or CondFmt12: the cells, and the rules that follow. */
interface Group {
  readonly id: number;
  readonly ranges: Array<MergedRange>;
  /** The cell the rules' relative references are written for. */
  readonly origin: FormulaCell;
  readonly rules: Array<Entry>;
}

interface Entry {
  rule?: CfRule | undefined;
  unread?: string | undefined;
  /** The format a match takes, where the rule has one. */
  dxf?: Dxf;
  priority?: number;
  inactive?: boolean;
  /** A cell that matches is not asked about the rules after this one (fStopIfTrue). */
  stops?: boolean;
  /** A record that states no condition, and so no rule. */
  empty?: boolean;
}

// CondFmt — ccf (2), a bit and the nID (2), the bounds (8), then the cells
// as a count and a Ref8U each: the first and last row, the first and last column.
function readGroup(c: Reader): Group | undefined {
  c.skip(2);
  const id = c.u16() >> 1;
  c.skip(8);
  const count = c.u16();
  const ranges: Array<MergedRange> = [];
  for (let i = 0; i < count && c.left >= 8; i++) {
    const [startRow, endRow, startColumn, endColumn] = [c.u16(), c.u16(), c.u16(), c.u16()];
    ranges.push({ startRow, endRow, startColumn, endColumn });
  }
  if (ranges.length === 0) return undefined;
  const origin = {
    row: Math.min(...ranges.map((r) => r.startRow)),
    column: Math.min(...ranges.map((r) => r.startColumn)),
  };
  return { id, ranges, origin, rules: [] };
}

// §2.4.42 CF — ct, cp, the two formulas' lengths, a DXFN, the formulas. They are
// taken from the record's end, so that a DXFN with a part this does not know
// costs the rule its format and not its condition. Of its CondFmt's the first
// that holds is the only one Excel 97 to 2003 applies, unless a CFEx says else.
function readCf(c: Reader, origin: FormulaCell, book: RuleBook): Entry {
  const [ct, cp, cce1, cce2] = [c.u8(), c.u8(), c.u16(), c.u16()];
  const formulasAt = c.data.length - cce1 - cce2;
  if (c.over || formulasAt < c.at) return BROKEN;
  const dxf = readDxfn(c.part(formulasAt - c.at), book);
  const read = conditionOf(ct, cp, c.take(cce1), c.take(cce2), origin, book);
  return { ...read, stops: true, ...(dxf ? { dxf } : {}) };
}

/** A comparison's rule or a formula's; its place and its format are set where it is used. */
function conditionOf(
  ct: number,
  cp: number,
  rgce1: Uint8Array,
  rgce2: Uint8Array,
  origin: FormulaCell,
  book: RuleBook,
): Read {
  const first = biffFormulaText(rgce1, book.formulas, origin);
  if (first === undefined) return NO_FORMULA;
  if (ct === CT_FORMULA) {
    return { rule: { type: 'expression', priority: 0, formula: first } };
  }
  const operator = OPERATORS[cp];
  if (ct !== CT_CELL_IS || operator === undefined) return unknownKind(ct);
  if (operator !== 'between' && operator !== 'notBetween') {
    return { rule: { type: 'cellIs', priority: 0, operator, formulas: [first] } };
  }
  const second = biffFormulaText(rgce2, book.formulas, origin);
  if (second === undefined) return NO_FORMULA;
  return { rule: { type: 'cellIs', priority: 0, operator, formulas: [first, second] } };
}

const unknownKind = (ct: number): Read => ({
  unread: `a kind of rule this reader does not know (${ct})`,
});

// §2.4.43 CF12 — ct, cp, the formulas' lengths, a DXFN12, the formulas, the
// formula that says whether the rule is in force, its flags, its place among the
// sheet's rules, what it was made as and with what, and what its kind needs.
function readCf12(c: Reader, origin: FormulaCell, book: RuleBook): Entry {
  c.at = FRT_HEADER;
  const [ct, cp, cce1, cce2] = [c.u8(), c.u8(), c.u16(), c.u16()];
  const dxf = readDxfn12(c, book);
  const [rgce1, rgce2] = [c.take(cce1), c.take(cce2)];
  c.skip(c.u16()); // fmlaActive
  const stops = (c.u8() & 0x02) !== 0;
  const priority = c.u16();
  const template = c.u16();
  const params = new Reader(c.take(c.u8()));
  if (c.over) return BROKEN;
  const read = ((): Read => {
    switch (ct) {
      case CT_COLOR_SCALE:
        return readColorScale(c, book);
      case CT_DATA_BAR:
        return readDataBar(c, book);
      case CT_ICON_SET:
        return readIconSet(c, book);
      case CT_FILTER:
        return readFilter(c);
      default: {
        const stated = conditionOf(ct, cp, rgce1, rgce2, origin, book);
        return templateRule(template, params, stated) ?? stated;
      }
    }
  })();
  return { ...read, priority, stops, ...(dxf ? { dxf } : {}) };
}

// CFEx, of a rule a CF states (CFExNonCF12): which of the CondFmt's, its
// comparison and what it was made as, its place among the sheet's rules, whether
// it is in force, and the format as Excel 2007 writes it.
function extendRule(c: Reader, group: Group, book: RuleBook): void {
  const entry = group.rules[c.u16()];
  c.skip(1);
  const template = c.u8();
  const priority = c.u16();
  const flags = c.u8();
  const dxf = c.u8() !== 0 ? readDxfn12(c, book) : undefined;
  const params = new Reader(c.take(c.u8()));
  if (!entry || c.over) return;
  entry.priority = priority;
  if ((flags & 0x01) === 0) entry.inactive = true;
  entry.stops = (flags & 0x02) !== 0;
  if (dxf) entry.dxf = dxf;
  const rule = templateRule(template, params, entry.rule ? { rule: entry.rule } : NO_FORMULA);
  if (rule) entry.rule = rule.rule;
}

/** The rule its template names, where the template says all of it. */
function templateRule(
  template: number,
  params: Reader,
  read: Read,
): { readonly rule: CfRule } | undefined {
  const common = { priority: 0 };
  switch (template) {
    case TEMPLATE_UNIQUE:
      return { rule: { type: 'uniqueValues', ...common } };
    case TEMPLATE_DUPLICATE:
      return { rule: { type: 'duplicateValues', ...common } };
    case TEMPLATE_ABOVE_AVERAGE:
    case TEMPLATE_BELOW_AVERAGE:
    case TEMPLATE_ABOVE_OR_EQUAL:
    case TEMPLATE_BELOW_OR_EQUAL: {
      const stdDev = params.u16();
      return {
        rule: {
          type: 'aboveAverage',
          ...common,
          aboveAverage: template === TEMPLATE_ABOVE_AVERAGE || template === TEMPLATE_ABOVE_OR_EQUAL,
          equalAverage:
            template === TEMPLATE_ABOVE_OR_EQUAL || template === TEMPLATE_BELOW_OR_EQUAL,
          ...(stdDev > 0 ? { stdDev } : {}),
        },
      };
    }
  }
  const timePeriod = PERIODS[template - TEMPLATE_FIRST_PERIOD];
  if (timePeriod === undefined) return undefined;
  const formula = read.rule?.type === 'expression' ? read.rule.formula : undefined;
  return {
    rule: { type: 'timePeriod', ...common, timePeriod, ...(formula ? { formula } : {}) },
  };
}

// CFFilter — the top or bottom so many, or so many percent.
function readFilter(c: Reader): Read {
  c.skip(3);
  const flags = c.u8();
  const rank = c.u16();
  if (c.over) return BROKEN;
  return {
    rule: {
      type: 'top10',
      priority: 0,
      rank,
      percent: (flags & 0x02) !== 0,
      bottom: (flags & 0x01) === 0,
    },
  };
}

// A threshold (CFVO): its kind, a formula by its length, and a number where there
// is no formula and the kind needs one. `trailer` is what its owner adds: a stop's
// place in a scale (8), an icon's "or equal" and four bytes of nothing (5).
function readCfvo(c: Reader, trailer: number, book: RuleBook): Cfvo | undefined {
  const type = CFVO_TYPES[c.u8()];
  const rgce = c.take(c.u16());
  let val: string | undefined;
  if (rgce.length > 0) val = biffFormulaText(rgce, book.formulas);
  else if (type !== 'min' && type !== 'max') val = String(c.f64());
  c.skip(trailer);
  if (type === undefined || (val === undefined && rgce.length > 0)) return undefined;
  return val !== undefined ? { type, val } : { type };
}

function readCfvos(
  c: Reader,
  count: number,
  trailer: number,
  book: RuleBook,
): Array<Cfvo> | undefined {
  const cfvos: Array<Cfvo> = [];
  for (let i = 0; i < count; i++) {
    const cfvo = readCfvo(c, trailer, book);
    if (!cfvo) return undefined;
    cfvos.push(cfvo);
  }
  return cfvos;
}

// CFGradient — the stops, each a threshold and its place, then the
// colours, each after its place.
function readColorScale(c: Reader, book: RuleBook): Read {
  c.skip(3);
  const [stops, colors] = [c.u8(), c.u8()];
  c.skip(1);
  if (stops < 2 || stops > 3 || stops !== colors) return BROKEN;
  const cfvos = readCfvos(c, stops, 8, book);
  if (!cfvos) return c.over ? BROKEN : NO_FORMULA;
  const colorsHex: Array<string> = [];
  for (let i = 0; i < colors; i++) {
    c.skip(8);
    const hex = readCfColor(c, book);
    if (hex === undefined) return c.over ? BROKEN : NO_COLOR;
    colorsHex.push(hex);
  }
  if (c.over) return BROKEN;
  const rule: CfRuleColorScale = { type: 'colorScale', priority: 0, cfvos, colorsHex };
  return { rule };
}

// CFDatabar — whether the number is shown, how long the shortest and the
// longest bar are in percent of the cell, the colour, the two thresholds.
function readDataBar(c: Reader, book: RuleBook): Read {
  c.skip(3);
  const flags = c.u8();
  const [minLength, maxLength] = [c.u8(), c.u8()];
  const colorHex = readCfColor(c, book);
  const cfvos = readCfvos(c, 2, 0, book);
  if (c.over) return BROKEN;
  if (colorHex === undefined) return NO_COLOR;
  if (!cfvos) return NO_FORMULA;
  const rule: CfRuleDataBar = {
    type: 'dataBar',
    priority: 0,
    cfvos,
    colorHex,
    minLength,
    maxLength,
    ...((flags & 0x02) === 0 ? { showValue: false } : {}),
  };
  return { rule };
}

// CFMultistate — how many icons, of which set, whether the number is
// hidden and the order reversed, and a threshold for each.
function readIconSet(c: Reader, book: RuleBook): Read {
  c.skip(3);
  const [count, set, flags] = [c.u8(), c.u8(), c.u8()];
  const iconSet = ICON_SETS[set];
  if (iconSet === undefined || count < 3 || count > 5) return BROKEN;
  const cfvos: Array<Cfvo> = [];
  for (let i = 0; i < count; i++) {
    // CFMStateItem: the threshold, whether a value that equals it passes, 4 unused.
    const cfvo = readCfvo(c, 0, book);
    const passesEqual = c.u8() !== 0;
    c.skip(4);
    if (!cfvo) return c.over ? BROKEN : NO_FORMULA;
    cfvos.push(passesEqual ? cfvo : { ...cfvo, gte: false });
  }
  if (c.over) return BROKEN;
  const rule: CfRuleIconSet = {
    type: 'iconSet',
    priority: 0,
    iconSet,
    cfvos,
    ...((flags & 0x04) !== 0 ? { reverse: true } : {}),
    ...((flags & 0x01) !== 0 ? { showValue: false } : {}),
  };
  return { rule };
}

// === Colours ==================================================================

// The kinds of a colour that say one: a palette index, a colour, one of the theme's.
const COLOR_INDEXED = 1;
const COLOR_RGB = 2;
const COLOR_THEME = 3;

// CFColor — its kind (4), its value (4), its tint, a fraction (8).
function readCfColor(c: Reader, book: Pick<RuleBook, 'color' | 'theme'>): string | undefined {
  const kind = c.u32();
  const value = c.u32();
  const tint = c.f64();
  return resolved(kind, value, tint, book);
}

/**
 * A colour as Excel 2007 adds it to a record of an .xls: a CFColor on its own.
 *
 * @param data Its sixteen bytes.
 * @param book The workbook's palette and theme.
 * @returns The colour, 6-hex; undefined for "by itself" and for one that says none.
 */
export const cfColorHex = (
  data: Uint8Array,
  book: Pick<RuleBook, 'color' | 'theme'>,
): string | undefined => readCfColor(new Reader(data), book);

// FullColorExt — its kind (2), its tint in 32767ths (2), its value (4),
// eight bytes of nothing.
function readFullColor(c: Reader, book: RuleBook): string | undefined {
  const kind = c.u16();
  const tint = (c.u16() << 16) >> 16;
  const value = c.u32();
  return resolved(kind, value, tint / 0x7fff, book);
}

function resolved(
  kind: number,
  value: number,
  tint: number,
  book: Pick<RuleBook, 'color' | 'theme'>,
): string | undefined {
  let hex: string | undefined;
  if (kind === COLOR_INDEXED) hex = book.color(value);
  else if (kind === COLOR_RGB) {
    hex = [value & 0xff, (value >>> 8) & 0xff, (value >>> 16) & 0xff]
      .map((channel) => channel.toString(16).padStart(2, '0').toUpperCase())
      .join('');
  } else if (kind === COLOR_THEME) {
    // The specification numbers the dark text 0 and the light ground 1; the files
    // Excel writes have it as an .xlsx does, the ground first.
    const scheme = THEME_SLOTS[value];
    hex = scheme === undefined ? undefined : book.theme({ scheme });
  }
  return hex === undefined ? undefined : applyTint(hex, tint);
}

// === The format a match takes ==================================================

// DXFN's flags: what is there (bits 25–30), and what of it is not to be used
// (the "ninch" bits: no input, no change).
const HAS_NUMBER = 1 << 25;
const HAS_FONT = 1 << 26;
const HAS_ALIGNMENT = 1 << 27;
const HAS_BORDER = 1 << 28;
const HAS_PATTERN = 1 << 29;
const HAS_PROTECTION = 1 << 30;
const NO_LEFT = 1 << 10;
const NO_RIGHT = 1 << 11;
const NO_TOP = 1 << 12;
const NO_BOTTOM = 1 << 13;
const NO_PATTERN_STYLE = 1 << 16;
const NO_PATTERN_FORE = 1 << 17;
const NO_PATTERN_BACK = 1 << 18;
const NO_NUMBER = 1 << 19;

const FONT_SIZE = 118;
const ALIGNMENT_SIZE = 8;
const BORDER_SIZE = 8;
const PATTERN_SIZE = 4;
const PROTECTION_SIZE = 2;

/** The colours a DXFN12 adds to its DXFN, by what they colour (ExtProp's extType). */
type ExtColors = ReadonlyMap<number, string>;
const EXT_FILL_FORE = 0x04;
const EXT_FILL_BACK = 0x05;
const EXT_TOP = 0x07;
const EXT_BOTTOM = 0x08;
const EXT_LEFT = 0x09;
const EXT_RIGHT = 0x0a;
const EXT_TEXT = 0x0d;

// DXFN12 — its length, a DXFN, and an XFExtNoFRT with what the palette
// could not say. No length is no format, and two bytes of nothing.
function readDxfn12(c: Reader, book: RuleBook): Dxf | undefined {
  const size = c.u32();
  if (size === 0) {
    c.skip(2);
    return undefined;
  }
  const part = c.part(size);
  // The DXFN is walked once for its end, where the colours it wants stand.
  const start = part.at;
  walkDxfn(part);
  const ext = new Map<number, string>();
  part.skip(6);
  const count = part.left >= 2 ? part.u16() : 0;
  for (let i = 0; i < count && part.left >= 4; i++) {
    const type = part.u16();
    const prop = part.part(Math.max(0, part.u16() - 4)); // it counts its own four bytes
    const hex = type >= EXT_FILL_FORE && type <= EXT_TEXT ? readFullColor(prop, book) : undefined;
    if (hex !== undefined && !prop.over) ext.set(type, hex);
  }
  part.at = start;
  part.over = false;
  return readDxfn(part, book, ext);
}

/** Where the parts of a DXFN stand; the reader is left at its end. */
function walkDxfn(c: Reader): {
  readonly flags: number;
  readonly userNumber: boolean;
  readonly number?: number;
  readonly font?: number;
  readonly border?: number;
  readonly pattern?: number;
} {
  const flags = c.u32();
  const userNumber = (c.u16() & 0x01) !== 0; // fIfmtUser: the code itself and no id
  const at = (present: number, size: number): number | undefined => {
    if ((flags & present) === 0) return undefined;
    c.skip(size);
    return c.at - size;
  };
  let number: number | undefined;
  if ((flags & HAS_NUMBER) !== 0) {
    number = c.at;
    if (userNumber) c.skip(Math.max(0, c.u16() - 2));
    else c.skip(2);
  }
  const font = at(HAS_FONT, FONT_SIZE);
  at(HAS_ALIGNMENT, ALIGNMENT_SIZE);
  const border = at(HAS_BORDER, BORDER_SIZE);
  const pattern = at(HAS_PATTERN, PATTERN_SIZE);
  at(HAS_PROTECTION, PROTECTION_SIZE);
  return {
    flags,
    userNumber,
    ...(number !== undefined ? { number } : {}),
    ...(font !== undefined ? { font } : {}),
    ...(border !== undefined ? { border } : {}),
    ...(pattern !== undefined ? { pattern } : {}),
  };
}

// DXFN — the format, undefined where it states nothing. Its alignment and
// protection change nothing a rule may change.
function readDxfn(c: Reader, book: RuleBook, ext: ExtColors = new Map()): Dxf | undefined {
  const { flags, userNumber, ...parts } = walkDxfn(c);
  if (c.over) return undefined;
  const at = (offset: number): Reader => {
    const reader = new Reader(c.data);
    reader.at = offset;
    return reader;
  };
  const numberFormat =
    parts.number !== undefined && (flags & NO_NUMBER) === 0
      ? readNumberFormat(at(parts.number), userNumber, book)
      : undefined;
  const font = readFont(parts.font === undefined ? undefined : at(parts.font), book, ext);
  const border = parts.border === undefined ? {} : readBorder(at(parts.border), flags, book, ext);
  const fill =
    parts.pattern === undefined ? undefined : readFill(at(parts.pattern), flags, book, ext);
  const dxf: Dxf = {
    ...(numberFormat ? { numberFormat } : {}),
    ...(Object.keys(font).length > 0 ? { font } : {}),
    ...(Object.keys(border).length > 0 ? { border } : {}),
    ...(fill ? { fill } : {}),
  };
  return Object.keys(dxf).length > 0 ? dxf : undefined;
}

// DXFNum — a number format's code after its length, or a byte of nothing
// and its id.
function readNumberFormat(c: Reader, user: boolean, book: RuleBook): string | undefined {
  if (user) {
    c.skip(2);
    return c.text(c.u16());
  }
  c.skip(1);
  const id = c.u8();
  return numberFormatCode(id, book.numFmts) ?? (id === 0 ? 'General' : undefined);
}

// DXFFntD — a name that is not used, then the Stxp at 64: the height, the
// style's bits, the weight, the underline; the colour at 80; and from 88 what of
// them is not to be used.
function readFont(c: Reader | undefined, book: RuleBook, ext: ExtColors): XlsxFont {
  const font: { -readonly [K in keyof XlsxFont]: XlsxFont[K] } = {};
  if (c) {
    c.skip(68);
    const style = c.u32();
    const weight = c.u16();
    c.skip(2);
    const underline = c.u8();
    c.skip(3);
    const color = c.u32();
    c.skip(4);
    const noStyle = c.u32();
    c.skip(4);
    const noUnderline = c.u32() !== 0;
    const noWeight = c.u32() !== 0;
    const posture = (noStyle & 0x02) === 0;
    if (posture) font.italic = (style & 0x02) !== 0;
    if ((noStyle & 0x80) === 0) font.strike = (style & 0x80) !== 0;
    // Excel states a weight with the posture, as its list of font styles has them.
    if (!noWeight && weight !== 0xffff && (weight >= 700 || posture)) font.bold = weight >= 700;
    if (!noUnderline && underline !== 0xff) Object.assign(font, underlineNumbered(underline));
    const hex = color <= 0x7fff ? book.color(color) : undefined;
    if (hex) font.colorHex = hex;
  }
  const themed = ext.get(EXT_TEXT);
  if (themed) font.colorHex = themed;
  return font;
}

// DXFBdr — four line styles of four bits, then the lines' colours, seven
// bits each.
function readBorder(c: Reader, flags: number, book: RuleBook, ext: ExtColors): XlsxBorder {
  const styles = c.u16();
  const sides = c.u16();
  const ends = c.u32();
  const edge = (
    unused: number,
    style: number,
    icv: number,
    themed: number,
  ): XlsxBorderEdge | undefined => {
    const name = (flags & unused) === 0 ? BORDER_STYLES[style & 0x0f] : undefined;
    if (name === undefined || name === 'none') return undefined;
    const hex = ext.get(themed) ?? book.color(icv & 0x7f);
    return { style: name, ...(hex ? { colorHex: hex } : {}) };
  };
  const left = edge(NO_LEFT, styles, sides, EXT_LEFT);
  const right = edge(NO_RIGHT, styles >> 4, sides >> 7, EXT_RIGHT);
  const top = edge(NO_TOP, styles >> 8, ends, EXT_TOP);
  const bottom = edge(NO_BOTTOM, styles >> 12, ends >> 7, EXT_BOTTOM);
  return {
    ...(top ? { top } : {}),
    ...(right ? { right } : {}),
    ...(bottom ? { bottom } : {}),
    ...(left ? { left } : {}),
  };
}

// DXFPat — the pattern in the upper six bits of the first word, its two
// colours in the second. A solid ground has the second colour, the background's,
// the other way round from a cell's own format, as in an .xlsx (§18.8.20); a
// pattern that is not stated is solid.
function readFill(c: Reader, flags: number, book: RuleBook, ext: ExtColors): XlsxFill | undefined {
  const pattern = (c.u16() >> 10) & 0x3f;
  const colors = c.u16();
  const patternType = (flags & NO_PATTERN_STYLE) === 0 ? FILL_PATTERNS[pattern] : 'solid';
  const fore =
    ext.get(EXT_FILL_FORE) ??
    ((flags & NO_PATTERN_FORE) === 0 ? book.color(colors & 0x7f) : undefined);
  const back =
    ext.get(EXT_FILL_BACK) ??
    ((flags & NO_PATTERN_BACK) === 0 ? book.color((colors >> 7) & 0x7f) : undefined);
  if (patternType === undefined || patternType === 'none') return undefined;
  if (patternType === 'solid') return back ? { patternType, bgColorHex: back } : undefined;
  return {
    patternType,
    ...(fore ? { fgColorHex: fore } : {}),
    ...(back ? { bgColorHex: back } : {}),
  };
}

// === Reading ===================================================================

/** A record's bytes and a place in them; reading past the end gives zeros and says so. */
class Reader {
  at = 0;
  over = false;
  private readonly view: DataView;

  constructor(readonly data: Uint8Array) {
    this.view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  }

  get left(): number {
    return this.data.length - this.at;
  }

  skip(bytes: number): void {
    this.at += bytes;
    if (this.at > this.data.length) this.over = true;
  }

  u8(): number {
    this.skip(1);
    return this.over ? 0 : this.view.getUint8(this.at - 1);
  }

  u16(): number {
    this.skip(2);
    return this.over ? 0 : this.view.getUint16(this.at - 2, true);
  }

  u32(): number {
    this.skip(4);
    return this.over ? 0 : this.view.getUint32(this.at - 4, true);
  }

  f64(): number {
    this.skip(8);
    return this.over ? 0 : this.view.getFloat64(this.at - 8, true);
  }

  /** The next bytes, by themselves. */
  take(bytes: number): Uint8Array {
    const from = this.at;
    this.skip(bytes);
    return this.over ? new Uint8Array(0) : this.data.subarray(from, from + bytes);
  }

  /** A reader of the next bytes, which this one goes past. */
  part(bytes: number): Reader {
    return new Reader(this.take(bytes));
  }

  /** An XLUnicodeString's characters: a byte that says how wide they are, then `count`. */
  text(count: number): string | undefined {
    const wide = (this.u8() & 0x01) !== 0;
    const bytes = this.take(count * (wide ? 2 : 1));
    if (this.over) return undefined;
    let text = '';
    for (let i = 0; i < count; i++) {
      text += String.fromCharCode(wide ? bytes[i * 2]! | (bytes[i * 2 + 1]! << 8) : bytes[i]!);
    }
    return text;
  }
}
