// Conditional formatting evaluation (E-SHEET SC1/SC1b/SC1c + W5) — the first Excel
// feature the flat table projection could not express. A sheet's
// <conditionalFormatting> rules plus the workbook's <dxfs> become a per-cell
// lookup; the print model overrides each cell's base format. Handles the
// value-driven families: `cellIs` (compare to a constant → dxf), `colorScale`
// (interpolate a fill across the range's value extent), `dataBar` (an in-cell bar
// whose length encodes the value) and `iconSet`; plus the W5 families that also
// resolve against the range — `top10` (top/bottom N or N%), `aboveAverage`
// (mean ± N·σ), `duplicate/uniqueValues` (value frequency) — and the per-cell
// text tests (`containsText`/`beginsWith`/`endsWith`/`notContainsText`). The
// formats of all the rules a cell matches are put together, up to one that stops
// the others; a dataBar/iconSet applies on top. W9 adds `expression` (an
// arbitrary formula evaluated per cell by the formula engine over the cached grid
// values) and `timePeriod` (a clock-relative date window against an injected
// reference day) — both deterministic, no recalculation, no wall clock.

import type { CellDataBar, CellIcon } from '@/core/document-model';
import type {
  CfOperator,
  CfRule,
  CfRuleAboveAverage,
  CfRuleColorScale,
  CfRuleDataBar,
  CfRuleDupUnique,
  CfRuleIconSet,
  CfRuleText,
  CfRuleTop10,
  CfRuleWithFormat,
  Cfvo,
  ConditionalFormat,
  DefinedName,
  Dxf,
  ExcelTable,
  MergedRange,
  SheetUnderlineStyle,
  WorksheetCell,
  XlsxBorder,
  XlsxStyles,
} from '@/core/spreadsheet-model';
import type { CompiledFormula, EvalContext, FErr, Rect, Scalar, Shift } from '@/excel/formula';
import type { FormulaGrid } from '@/excel/formula/workbook';

import {
  BLANK,
  NO_DAY,
  NO_SHIFT,
  bool,
  compare,
  compileFormula,
  deref,
  err,
  evaluate,
  evaluateToBool,
  num,
  serialFromDate,
  str,
  timePeriodMatches,
  toNumber,
} from '@/excel/formula';
import { formulaContext } from '@/excel/formula/workbook';

type Rgb = readonly [number, number, number];

// A colorScale resolved against its range's value extent: N monotonic
// thresholds paired with N pre-parsed RGB stop colours (N = 2 or 3).
interface ResolvedColorScale {
  readonly thresholds: ReadonlyArray<number>;
  readonly colors: ReadonlyArray<Rgb>;
}

// A dataBar resolved against its range's extent: the lower/upper value the bar
// scale spans, the min/max bar length (0..1 of cell width), and where across the
// cell its axis stands, if it has one.
interface ResolvedDataBar {
  readonly rule: CfRuleDataBar;
  readonly lower: number;
  readonly upper: number;
  readonly minLen: number;
  readonly maxLen: number;
  readonly axisAt?: number;
}

/** A threshold of an icon set, and whether a value that equals it reaches it. */
interface IconThreshold {
  readonly at: number;
  readonly orEqual: boolean;
}

type Mutable<T> = { -readonly [K in keyof T]: T[K] };

/**
 * A resolved per-cell override the print model layers over a cell's base format: a
 * solid highlight fill, font tweaks, an in-cell data bar (fraction of the cell
 * width 0..1 + colour), and/or a leading icon.
 */
export interface CfOverride {
  readonly fillHex?: string;
  /**
   * §18.8.9 — the edges the rule's dxf declares. A rule may format with nothing
   * else, and dropping them made such a rule invisible.
   */
  readonly border?: XlsxBorder;
  /** §18.8.9 — the format the rule renders the cell's value in. */
  readonly numberFormat?: string;
  readonly fontColorHex?: string;
  readonly bold?: boolean;
  readonly italic?: boolean;
  /** §18.8.37 — the rule strikes the cell's text through. */
  readonly strike?: boolean;
  /** §18.4.13 — the rule underlines the cell's text, or takes its line away. */
  readonly underline?: boolean;
  /** Which line it is, where not the plain one. */
  readonly underlineStyle?: SheetUnderlineStyle;
  /** An in-cell data bar: its fraction of the cell width, colour, and optional left offset. */
  readonly dataBar?: CellDataBar;
  readonly icon?: CellIcon;
  /**
   * §18.3.1.28 `<dataBar showValue="0">` — the cell shows its BAR and not its
   * number. Excel's "Show Bar Only": the figure would otherwise sit on top of
   * its own gauge. §18.3.1.49 `<iconSet showValue="0">` is the same for an
   * icon: "Show Icon Only".
   */
  readonly hideValue?: boolean;
}

/**
 * A per-cell lookup returning the {@link CfOverride} for the cell at `(row, col)`,
 * or undefined when no rule applies. `numericValue` is the cell's comparable number
 * (undefined for non-numeric cells); `text` is its resolved string — needed by the
 * text tests and to key duplicate / unique comparisons for non-numeric cells
 * (empty/undefined for a blank cell).
 */
export type CellConditionalFormatter = (
  row: number,
  col: number,
  numericValue: number | undefined,
  text: string | undefined,
  /**
   * The cell holds nothing. It still COMPARES as zero — Excel and Calc both
   * colour an empty cell for a rule written `cellIs equal 0`, which is how
   * 48539.xlsx paints its whole Pass/Fail column red — but it is not a value
   * that can repeat, so duplicate/uniqueValues must pass it over, nor one that
   * has a place among others: no colour of a scale, no bar, no icon, and no part
   * in the top ten or the average.
   */
  blank?: boolean,
) => CfOverride | undefined;

// A resolved top10/aboveAverage threshold: a value matches by comparing against
// `threshold` per the rule's direction (and inclusivity).
interface ResolvedThreshold {
  readonly threshold: number;
  readonly below: boolean; // bottom-N / below-average
  readonly orEqual: boolean; // include values exactly at the threshold
}

interface FlatRule {
  readonly ranges: ReadonlyArray<MergedRange>;
  readonly rule: ConditionalFormat['rules'][number];
  // Present (and possibly undefined, when resolution failed) for colorScale /
  // dataBar / iconSet rules: the extent-derived data computed once from the
  // range values (gradient stops, bar bounds, or icon bucket thresholds).
  readonly scale?: ResolvedColorScale | undefined;
  readonly bar?: ResolvedDataBar | undefined;
  readonly iconThresholds?: ReadonlyArray<IconThreshold> | undefined;
  // top10 / aboveAverage: the value threshold resolved from the range (W5).
  readonly threshold?: ResolvedThreshold | undefined;
  // duplicate/uniqueValues: the set of value keys that qualify (W5).
  readonly dupKeys?: ReadonlySet<string> | undefined;
  // expression (W9): the formula compiled once. undefined when it failed to
  // parse — the rule then never applies (graceful loss).
  readonly compiled?: CompiledFormula | undefined;
  // cellIs: its one or two operands, each a formula as well (§18.3.1.10).
  readonly operands?: ReadonlyArray<CompiledFormula> | undefined;
  // The cell the rule's formulas are written for (see formulaOrigin). A covered
  // cell shifts their unanchored refs by its offset from here, exactly as Excel
  // anchors a conditional-format expression.
  readonly origin?: { readonly row: number; readonly col: number };
}

/**
 * Compile a sheet's `<conditionalFormatting>` rules + the workbook's `<dxfs>` into
 * a per-cell {@link CellConditionalFormatter}. Returns undefined when the sheet has
 * no conditional formats (the common case) so callers skip the work entirely and
 * stay byte-identical.
 *
 * @param conditionalFormats The sheet's rules; undefined/empty ⇒ no formatter.
 * @param styles             The workbook style table (its `dxfs` supply the highlights).
 * @param cells              The range values the extent rules need
 *                           (min/max/percentile/mean/frequency); `cellIs` and the
 *                           text tests ignore it.
 * @param resolveText        Resolves a cell's string value (shared strings / number
 *                           format) for the duplicate/unique frequency map — numeric
 *                           cells key by value without it, so it is only needed for
 *                           text cells.
 * @param date1904           The workbook date epoch (feeds the W9 formula engine).
 * @param now                An injected reference date — never the wall clock —
 *                           driving `TODAY()`/`NOW()` and the `timePeriod` windows;
 *                           absent ⇒ those constructs no-op (deterministic output).
 * @param sheetGrids         The whole workbook, for an `expression` rule that reaches
 *                           another sheet (`Sheet2!A1`), a defined name or a table
 *                           by its columns (`tblIncome[Amount]`); absent ⇒
 *                           same-sheet references only.
 * @param currentSheet       The rule sheet's name, for resolving sheet-local names.
 * @param definedNames       The workbook defined names visible to `expression` rules.
 * @param onUnread           Told of each rule that could not be worked out for some
 *                           cell — once for each reason — because the engine has no
 *                           such function or construct, or no clock was given.
 * @param byLibreOffice      Whether the rules act as LibreOffice's do: the first
 *                           format that matches alone, and none that stops the
 *                           rules after it.
 */
export function buildConditionalFormatter(
  conditionalFormats: ReadonlyArray<ConditionalFormat> | undefined,
  styles: XlsxStyles,
  cells: ReadonlyArray<WorksheetCell>,
  resolveText?: (cell: WorksheetCell) => string,
  date1904 = false,
  now?: Date,
  // The whole workbook, for an `expression` rule that reaches another sheet
  // (Sheet2!A1) or a defined name. Absent ⇒ same-sheet references only (#REF!/
  // #NAME? for those, exactly as before).
  sheetGrids?: ReadonlyMap<
    string,
    { readonly cells: ReadonlyArray<WorksheetCell>; readonly tables?: ReadonlyArray<ExcelTable> }
  >,
  currentSheet?: string,
  definedNames?: ReadonlyArray<DefinedName>,
  onUnread?: (reason: string) => void,
  byLibreOffice = false,
): CellConditionalFormatter | undefined {
  if (!conditionalFormats || conditionalFormats.length === 0) return undefined;
  const dxfs = styles.dxfs ?? [];

  // W9: an `expression` rule can apply to a cell with no value of its own (it may
  // reference neighbours), and so can a `cellIs` one (`equal ""`), so when one is
  // present we cannot take the empty-cell shortcut. The evaluator context (grid
  // lookup) is built only then — or when a stop of a scale, bar or icon set is a
  // formula (§18.3.1.11: a `num` stop's `val` may be a defined name or a cell as
  // well as a number) — keeping every other sheet's path byte-identical.
  // `nowSerial` is the injected day.
  const hasExpr = conditionalFormats.some((cf) =>
    cf.rules.some((r) => r.type === 'expression' || r.type === 'cellIs'),
  );
  const formulaStops = conditionalFormats.some((cf) =>
    cf.rules.some(
      (r) =>
        (r.type === 'colorScale' || r.type === 'dataBar' || r.type === 'iconSet') &&
        r.cfvos.some((c) => c.val !== undefined && !Number.isFinite(Number(c.val))),
    ),
  );
  const nowSerial = now !== undefined ? serialFromDate(now, date1904) : undefined;
  // The cross-sheet / defined-name layer is built only for an expression rule
  // or a formula stop that has the workbook wired in.
  const cross =
    (hasExpr || formulaStops) && sheetGrids
      ? {
          sheets: [...sheetGrids].map(([name, ws]) => ({
            name,
            cells: ws.cells,
            ...(ws.tables ? { tables: ws.tables } : {}),
          })),
          ...(currentSheet !== undefined ? { currentSheet } : {}),
          definedNames: definedNames ?? [],
        }
      : undefined;
  // A reason is told once, however many cells or rules it holds for.
  const told = new Set<string>();
  const unread = (reason: string): void => {
    if (told.has(reason)) return;
    told.add(reason);
    onUnread?.(reason);
  };
  const ctx =
    hasExpr || formulaStops
      ? buildEvalContext(cells, resolveText, nowSerial, date1904, unread, cross)
      : undefined;
  // A formula stop's number: what it evaluates to, where that is a number — a
  // defined name that holds a cell, an expression over the sheet's cells. With
  // no number for a stop the whole rule was dropped, a bar's "bar only" with
  // it, and the figure printed where the gauge belongs. (A name that is itself
  // a formula has none yet, nor does a reference into a table by its columns:
  // simple-monthly-budget.xlsx tops its bar at `SUM(tblIncome[Amount])`.)
  const stop: StopValue | undefined = ctx
    ? (formula) => {
        const compiled = compileRule(formula, unread);
        if (!compiled) return undefined;
        const n = toNumber(evaluate(compiled.ast, ctx, NO_SHIFT), ctx);
        return typeof n === 'number' && Number.isFinite(n) ? n : undefined;
      }
    : undefined;

  const flat: Array<FlatRule> = [];
  for (const cf of conditionalFormats) {
    for (const rule of cf.rules) {
      if (rule.type === 'colorScale') {
        flat.push({
          ranges: cf.ranges,
          rule,
          scale: resolveColorScale(rule, cf.ranges, cells, stop),
        });
      } else if (rule.type === 'dataBar') {
        flat.push({ ranges: cf.ranges, rule, bar: resolveDataBar(rule, cf.ranges, cells, stop) });
      } else if (rule.type === 'iconSet') {
        flat.push({
          ranges: cf.ranges,
          rule,
          iconThresholds: resolveIconThresholds(rule, cf.ranges, cells, stop),
        });
      } else if (rule.type === 'top10') {
        flat.push({ ranges: cf.ranges, rule, threshold: resolveTop10(rule, cf.ranges, cells) });
      } else if (rule.type === 'aboveAverage') {
        flat.push({
          ranges: cf.ranges,
          rule,
          threshold: resolveAboveAverage(rule, cf.ranges, cells),
        });
      } else if (rule.type === 'duplicateValues' || rule.type === 'uniqueValues') {
        flat.push({
          ranges: cf.ranges,
          rule,
          dupKeys: resolveDupUnique(rule, cf.ranges, cells, resolveText),
        });
      } else if (rule.type === 'expression') {
        // W9: compile the formula once; remember the cell it is written for as
        // the relative-reference origin for the per-cell shift.
        const origin = formulaOrigin(cf.ranges);
        flat.push({
          ranges: cf.ranges,
          rule,
          compiled: compileRule(rule.formula, unread),
          ...(origin ? { origin } : {}),
        });
      } else if (rule.type === 'cellIs') {
        const origin = formulaOrigin(cf.ranges);
        const operands = rule.formulas.map((f) => compileRule(f, unread));
        flat.push({
          ranges: cf.ranges,
          rule,
          operands: operands.every((o) => o !== undefined) ? operands : undefined,
          ...(origin ? { origin } : {}),
        });
      } else {
        if (rule.type === 'timePeriod' && nowSerial === undefined) {
          unread(`a rule about ${rule.timePeriod} ${NO_DAY}`);
        }
        // the text tests / timePeriod: matched per-cell, no precompute.
        flat.push({ ranges: cf.ranges, rule });
      }
    }
  }
  // §18.3.1.10 — a lower @priority wins. Evaluate in ascending priority.
  flat.sort((a, b) => a.rule.priority - b.rule.priority);

  return (row, col, value, text, blank) => {
    // A cell with neither a comparable number nor any text matches nothing — skip
    // the loop entirely so number-only sheets stay byte-identical to before W5.
    // (An expression rule may still target an empty cell, so keep going then.)
    if (!hasExpr && value === undefined && (text === undefined || text.length === 0)) {
      return undefined;
    }
    const dupKey = blank === true ? undefined : dupKeyOf(value, text);
    const ranked = blank === true ? undefined : value;
    const format: Mutable<CfOverride> = {};
    let isFormatted = false;
    let bar: CfOverride['dataBar'];
    let hideValue = false;
    let icon: CfOverride['icon'];
    let iconClaimed = false;
    // Office puts the formats of the rules that match together, and of what two of
    // them name the first one's stands; LibreOffice has the first format alone.
    const take = (more: CfOverride | undefined): void => {
      if (more && !(byLibreOffice && isFormatted)) addFormat(format, more);
      isFormatted = true;
    };
    for (const {
      ranges,
      rule,
      scale,
      bar: resolved,
      iconThresholds,
      threshold,
      dupKeys,
      compiled,
      operands,
      origin,
    } of flat) {
      if (!coversCell(ranges, row, col)) continue;
      // How far this cell is from the one the rule's formulas are written for.
      const shift = (from: { readonly row: number; readonly col: number }): Shift => ({
        dRow: row - from.row,
        dCol: col - from.col,
        curRow: row,
        curCol: col,
      });
      let isMatch = false;
      switch (rule.type) {
        case 'cellIs': {
          if (!operands || !ctx || !origin) break;
          const at = shift(origin);
          const [a, b] = operands.map((o) => deref(evaluate(o.ast, ctx, at), ctx));
          isMatch = a !== undefined && cellIsMatches(rule.operator, ctx.getCell(row, col), a, b);
          break;
        }
        case 'colorScale':
          if (ranked !== undefined && scale) {
            take({ fillHex: rgbHex(colorScaleColor(scale, ranked)) });
          }
          break;
        case 'dataBar':
          if (!bar && ranked !== undefined && resolved) {
            bar = dataBarOf(resolved, ranked);
            if (rule.showValue === false) hideValue = true;
          }
          break;
        case 'iconSet':
          if (!iconClaimed && ranked !== undefined && iconThresholds) {
            iconClaimed = true;
            icon = iconOfRule(rule, iconBucket(iconThresholds, ranked));
            if (rule.showValue === false) hideValue = true;
          }
          break;
        case 'top10':
        case 'aboveAverage':
          isMatch =
            ranked !== undefined && threshold !== undefined && thresholdMatches(threshold, ranked);
          break;
        case 'duplicateValues':
        case 'uniqueValues':
          isMatch = dupKey !== undefined && dupKeys?.has(dupKey) === true;
          break;
        case 'containsText':
        case 'notContainsText':
        case 'beginsWith':
        case 'endsWith':
          isMatch = text !== undefined && textRuleMatches(rule, text);
          break;
        case 'expression':
          // W9: evaluate the compiled formula at this cell, shifting unanchored
          // references by the cell's offset from the rule origin.
          if (compiled && ctx && origin) isMatch = evaluateToBool(compiled, ctx, shift(origin));
          break;
        case 'timePeriod':
          // W9: the cell's serial date against the window relative to options.now.
          isMatch =
            value !== undefined &&
            nowSerial !== undefined &&
            timePeriodMatches(rule.timePeriod, value, nowSerial, date1904);
          break;
      }
      if (!isMatch || !isFormatRule(rule)) continue;
      const own = formatOfRule(rule, dxfs);
      if (own) take(dxfToOverride(own));
      if (rule.stopIfTrue && !byLibreOffice) break;
    }
    if (bar) format.dataBar = bar;
    if (icon) format.icon = icon;
    if (hideValue) format.hideValue = true;
    return Object.keys(format).length > 0 ? format : undefined;
  };
}

/** Adds what a format has and those before it do not; of its edges each by itself. */
function addFormat(format: Mutable<CfOverride>, more: CfOverride): void {
  const border = more.border ? { ...more.border, ...format.border } : format.border;
  Object.assign(format, { ...more, ...format }, border ? { border } : {});
}

/** The rules that a cell matches or does not; the others draw each value its own way. */
export type CfFormatRule = Exclude<CfRule, CfRuleColorScale | CfRuleDataBar | CfRuleIconSet>;

/** Whether a rule is one that a cell matches or does not. */
export const isFormatRule = (rule: CfRule): rule is CfFormatRule =>
  rule.type !== 'colorScale' && rule.type !== 'dataBar' && rule.type !== 'iconSet';

/**
 * The format a rule's match takes: the one it carries itself, else the one it
 * names in the workbook's table.
 *
 * @param rule The rule.
 * @param dxfs The workbook's formats.
 * @returns The format, or undefined where the rule has none.
 */
export function formatOfRule(rule: CfRuleWithFormat, dxfs: ReadonlyArray<Dxf>): Dxf | undefined {
  return rule.dxf ?? (rule.dxfId !== undefined ? dxfs[rule.dxfId] : undefined);
}

// --- expression engine context (E-SHEET W9) ---------------------------------

// Build a formula EvalContext over the worksheet's cached cell values. The grid
// is read once into a (row,col) → scalar map (point lookups) plus a flat list of
// the populated cells (range scans for SUM/COUNTIF). It is read-only and pure —
// precisely the cached-value lookup the engine needs, with no recalculation.
interface SheetMap {
  readonly byKey: Map<number, Scalar>;
  readonly populated: Array<{ row: number; col: number; value: Scalar }>;
  /** The last row and the last column that hold a value. */
  readonly last: { readonly row: number; readonly col: number };
}
const COLS = 16384; // key stride: column is 0..16383 (XFD)

// Read a sheet's cached cells into a (row,col)→scalar map plus a populated list.
function indexCells(
  cells: ReadonlyArray<WorksheetCell>,
  resolveText: ((cell: WorksheetCell) => string) | undefined,
): SheetMap {
  const byKey = new Map<number, Scalar>();
  const populated: Array<{ row: number; col: number; value: Scalar }> = [];
  const last = { row: -1, col: -1 };
  for (const cell of cells) {
    const s = cellToScalar(cell, resolveText);
    if (s.t === 'blank') continue;
    byKey.set(cell.row * COLS + cell.column, s);
    populated.push({ row: cell.row, col: cell.column, value: s });
    last.row = Math.max(last.row, cell.row);
    last.col = Math.max(last.col, cell.column);
  }
  return { byKey, populated, last };
}

function eachInMap(
  map: SheetMap,
  rect: Rect,
  visit: (r: number, c: number, v: Scalar) => void,
): void {
  for (const c of map.populated) {
    if (c.row >= rect.r0 && c.row <= rect.r1 && c.col >= rect.c0 && c.col <= rect.c1) {
      visit(c.row, c.col, c.value);
    }
  }
}

function buildEvalContext(
  cells: ReadonlyArray<WorksheetCell>,
  resolveText: ((cell: WorksheetCell) => string) | undefined,
  nowSerial: number | undefined,
  date1904: boolean,
  unread: (what: string) => void,
  cross?: {
    readonly sheets: ReadonlyArray<{
      name: string;
      cells: ReadonlyArray<WorksheetCell>;
      tables?: ReadonlyArray<ExcelTable>;
    }>;
    readonly currentSheet?: string;
    readonly definedNames: ReadonlyArray<DefinedName>;
  },
): EvalContext {
  const grid = (of: ReadonlyArray<WorksheetCell>): FormulaGrid => {
    // Indexed on first use: a workbook has sheets no rule names.
    let map: SheetMap | undefined;
    const get = (): SheetMap => (map ??= indexCells(of, resolveText));
    return {
      last: () => get().last,
      get: (row, col) => get().byKey.get(row * COLS + col) ?? BLANK,
      each: (rect, visit) => {
        eachInMap(get(), rect, visit);
      },
    };
  };
  const name = cross?.currentSheet?.toLowerCase();
  const current = cross?.sheets.findIndex((s) => s.name.toLowerCase() === name) ?? -1;
  return formulaContext({
    self: grid(cells),
    ...(cross
      ? {
          book: {
            sheets: cross.sheets.map((s) => ({
              name: s.name,
              grid: grid(s.cells),
              ...(s.tables ? { tables: s.tables } : {}),
            })),
            ...(current >= 0 ? { current } : {}),
            definedNames: cross.definedNames,
          },
        }
      : {}),
    nowSerial,
    date1904,
    unread,
    compile: (formula) => compileRule(formula, unread)?.ast,
  });
}

/**
 * Compile one of a rule's formulas, and say so where that cannot be done.
 *
 * @param formula The formula, with or without the `=` in front of it.
 * @param unread  Told of a formula that is spelled in a way we do not read.
 * @returns The formula, or undefined.
 */
function compileRule(
  formula: string,
  unread: (reason: string) => void,
): CompiledFormula | undefined {
  const compiled = compileFormula(formula.startsWith('=') ? formula.slice(1) : formula);
  if (!compiled) unread(`the formula ${formula}`);
  return compiled;
}

/**
 * §18.3.1.18 — the cell a rule's formula is written for: the topmost row and the
 * leftmost column of all its areas together, whichever comes first and whether
 * or not any area holds that cell. Workbooks Excel saved say so: for the areas
 * `B3:C6 F1:G2` it wrote a formula about B1 (conditional_fmt_origin.xlsx), for
 * `G17:K17 D8:K8` one about D8 (tdf134769.xlsx). Counted from the first area,
 * `A32:Q210 A19:AC31` had every row read the one thirteen above the one it means.
 *
 * @param ranges The rule's areas.
 * @returns The cell, or undefined where there is no area.
 */
function formulaOrigin(
  ranges: ReadonlyArray<MergedRange>,
): { readonly row: number; readonly col: number } | undefined {
  const first = ranges[0];
  if (!first) return undefined;
  let { startRow: row, startColumn: col } = first;
  for (const range of ranges) {
    row = Math.min(row, range.startRow);
    col = Math.min(col, range.startColumn);
  }
  return { row, col };
}

// A stored worksheet cell → a formula scalar (its cached value). Strings resolve
// through `resolveText` (shared strings / inline / number format); without a
// resolver a shared-string cell falls back to its raw text. A cell that holds
// nothing but its format is blank, whatever type it states: §18.3.1.4 types it
// "n" by default, and as the number 0 it had LEN(B6)>0 strike through every item
// of xssf-enum.xltx.xlsx's list. A formula with no result kept is not blank.
function cellToScalar(
  cell: WorksheetCell,
  resolveText: ((cell: WorksheetCell) => string) | undefined,
): Scalar {
  const holdsNothing =
    cell.rawValue === '' && cell.inlineText === undefined && cell.uncalculated !== true;
  if (holdsNothing && cell.type !== 'str') return BLANK;
  switch (cell.type) {
    case 'n': {
      const n = Number(cell.rawValue);
      return Number.isFinite(n) ? num(n) : BLANK;
    }
    case 'b':
      return bool(cell.rawValue === '1' || cell.rawValue.toUpperCase() === 'TRUE');
    case 'e':
      return err(toFErr(cell.rawValue));
    case 's':
    case 'str':
    case 'inlineStr':
      return str(resolveText ? resolveText(cell) : (cell.inlineText ?? cell.rawValue));
    default:
      // 'd' (ISO date text) and any other type: expose the raw text verbatim.
      return cell.rawValue.length > 0 ? str(cell.rawValue) : BLANK;
  }
}

const FERRS: ReadonlySet<string> = new Set<FErr>([
  '#NULL!',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#N/A',
]);

// Map a stored error cell's raw text to a known error value (default #VALUE!).
function toFErr(raw: string): FErr {
  return (FERRS.has(raw) ? raw : '#VALUE!') as FErr;
}

// The duplicate/unique comparison key for a cell at evaluation time. Numbers key
// by value (`n:`), text case-insensitively (`s:`) — the two are namespaced so a
// numeric 5 and the string "5" never collide (Excel treats them as distinct).
function dupKeyOf(value: number | undefined, text: string | undefined): string | undefined {
  if (value !== undefined) return `n:${value}`;
  if (text === undefined) return undefined;
  const k = text.trim().toLowerCase();
  return k.length > 0 ? `s:${k}` : undefined;
}

// A case-insensitive substring test (W5). containsText / notContainsText match
// anywhere; beginsWith / endsWith anchor to the ends. Excel's SEARCH is
// case-insensitive, so the comparison folds case.
function textRuleMatches(rule: CfRuleText, text: string): boolean {
  const hay = text.toLowerCase();
  const needle = rule.text.toLowerCase();
  switch (rule.type) {
    case 'containsText':
      return hay.includes(needle);
    case 'notContainsText':
      return !hay.includes(needle);
    case 'beginsWith':
      return hay.startsWith(needle);
    case 'endsWith':
      return hay.endsWith(needle);
  }
}

function thresholdMatches(t: ResolvedThreshold, value: number): boolean {
  if (t.below) return t.orEqual ? value <= t.threshold : value < t.threshold;
  return t.orEqual ? value >= t.threshold : value > t.threshold;
}

function coversCell(ranges: ReadonlyArray<MergedRange>, row: number, col: number): boolean {
  for (const r of ranges) {
    if (row >= r.startRow && row <= r.endRow && col >= r.startColumn && col <= r.endColumn) {
      return true;
    }
  }
  return false;
}

/**
 * §18.3.1.10 — whether a cell meets a `cellIs` rule: what `=A1>5` comes to, with
 * the cell for A1 and the operand for 5. So text is more than any number and a
 * logical more than any text, letters compare without their case, an error meets
 * nothing, and a cell that holds nothing is 0 beside a number and `""` beside
 * text: 48539.xlsx paints its whole Pass/Fail column red with `equal 0`, and
 * tdf152581_bordercolorNotExportedToXLSX.xlsx frames with `notEqual ""` every
 * cell that holds something, a number or a word.
 *
 * @param operator The comparison.
 * @param cell     What the cell holds.
 * @param a        The operand.
 * @param b        The second one, for the two that take a span; its ends may come
 *                 in either order.
 * @returns Whether the rule applies.
 */
function cellIsMatches(
  operator: CfOperator,
  cell: Scalar,
  a: Scalar,
  b: Scalar | undefined,
): boolean {
  const vsA = compare(cell, a);
  if (typeof vsA === 'string') return false;
  switch (operator) {
    case 'lessThan':
      return vsA < 0;
    case 'lessThanOrEqual':
      return vsA <= 0;
    case 'equal':
      return vsA === 0;
    case 'notEqual':
      return vsA !== 0;
    case 'greaterThanOrEqual':
      return vsA >= 0;
    case 'greaterThan':
      return vsA > 0;
    case 'between':
    case 'notBetween': {
      const vsB = b === undefined ? '#VALUE!' : compare(cell, b);
      if (typeof vsB === 'string') return false;
      const inside = (vsA >= 0 && vsB <= 0) || (vsA <= 0 && vsB >= 0);
      return operator === 'between' ? inside : !inside;
    }
  }
}

function dxfToOverride(dxf: Dxf | undefined): CfOverride | undefined {
  if (!dxf) return undefined;
  // §18.8.20 — a dxf's solid fill conventionally carries its colour in bgColor.
  const fillHex = dxf.fill?.bgColorHex ?? dxf.fill?.fgColorHex;
  const out: Mutable<CfOverride> = {};
  if (fillHex) out.fillHex = fillHex;
  if (dxf.font?.colorHex) out.fontColorHex = dxf.font.colorHex;
  if (dxf.font?.bold !== undefined) out.bold = dxf.font.bold;
  if (dxf.font?.italic !== undefined) out.italic = dxf.font.italic;
  if (dxf.font?.strike !== undefined) out.strike = dxf.font.strike;
  if (dxf.font?.underline !== undefined) out.underline = dxf.font.underline;
  if (dxf.font?.underlineStyle) out.underlineStyle = dxf.font.underlineStyle;
  if (dxf.border) out.border = dxf.border;
  if (dxf.numberFormat) out.numberFormat = dxf.numberFormat;
  return Object.keys(out).length > 0 ? out : undefined;
}

// --- colorScale (E-SHEET SC1b) ---------------------------------------------

// Gather the numeric values within a colorScale's range(s). Iterates the sheet's
// actual (sparse) cells — bounded by real data — rather than the range box, so a
// whole-column scale (A:A) costs O(cells), not O(rows). Mirrors the cellIs value
// rule: only `n` cells holding a finite number contribute to the extent, and one
// that holds nothing is no number.
function collectRangeValues(
  cells: ReadonlyArray<WorksheetCell>,
  ranges: ReadonlyArray<MergedRange>,
): Array<number> {
  const out: Array<number> = [];
  for (const cell of cells) {
    if (cell.type !== 'n' || cell.rawValue === '') continue;
    const n = Number(cell.rawValue);
    if (!Number.isFinite(n)) continue;
    if (coversCell(ranges, cell.row, cell.column)) out.push(n);
  }
  return out;
}

// Resolve a colorScale's cfvo stops to numeric thresholds (from the range's value
// distribution) and pre-parse its stop colours. Returns undefined — making the
// rule a no-op — when the range holds no numbers or any stop/colour can't resolve.
function resolveColorScale(
  rule: CfRuleColorScale,
  ranges: ReadonlyArray<MergedRange>,
  cells: ReadonlyArray<WorksheetCell>,
  stop?: StopValue,
): ResolvedColorScale | undefined {
  const vals = collectRangeValues(cells, ranges);
  if (vals.length === 0) return undefined;
  const sorted = [...vals].sort((a, b) => a - b);
  const vmin = sorted[0]!;
  const vmax = sorted[sorted.length - 1]!;

  const thresholds: Array<number> = [];
  for (const [i, cfvo] of rule.cfvos.entries()) {
    const t = resolveCfvo(cfvo, vmin, vmax, sorted, i === rule.cfvos.length - 1, stop);
    if (t === undefined) return undefined;
    thresholds.push(t);
  }
  const colors: Array<Rgb> = [];
  for (const hex of rule.colorsHex) {
    const rgb = parseRgb(hex);
    if (!rgb) return undefined;
    colors.push(rgb);
  }
  if (thresholds.length < 2 || thresholds.length !== colors.length) return undefined;
  // Excel sorts the stops; clamp any out-of-order num/formula threshold up to its
  // predecessor so the gradient domain stays monotonic non-decreasing.
  for (let i = 1; i < thresholds.length; i++) {
    if (thresholds[i]! < thresholds[i - 1]!) thresholds[i] = thresholds[i - 1]!;
  }
  return { thresholds, colors };
}

/** A formula stop's number, where it evaluates to one (see buildConditionalFormatter). */
type StopValue = (formula: string) => number | undefined;

// §18.3.1.11 — a cfvo stop's numeric threshold given the range's extent + sorted
// values. min/max take the extent, and a bar's autoMin/autoMax too, but zero where
// all the values are on one side of it ([MS-XLSX] ST_CfvoType: "the smaller of zero
// or the minimum value"); num/formula a literal — or, where `val` is a
// formula rather than a number, what it evaluates to; percent positions
// linearly in [min,max]; percentile interpolates the value distribution.
function resolveCfvo(
  cfvo: Cfvo,
  vmin: number,
  vmax: number,
  sorted: ReadonlyArray<number>,
  isLast = false,
  stop?: StopValue,
): number | undefined {
  // The stop's own number: its `val` as written, or evaluated.
  const given = (): number | undefined => {
    const n = Number(cfvo.val);
    if (Number.isFinite(n)) return n;
    return cfvo.val !== undefined ? stop?.(cfvo.val) : undefined;
  };
  switch (cfvo.type) {
    case 'min':
      return vmin;
    case 'autoMin':
      return Math.min(0, vmin);
    case 'max':
      return vmax;
    case 'autoMax':
      return Math.max(0, vmax);
    case 'num':
      return given();
    // §18.3.1.11 — a `formula` stop is an expression, and one we cannot
    // evaluate is not a reason to drop the whole rule: the stop falls back to
    // the end of the extent it stands for, which is what a reader with no
    // answer paints. colorscale.xlsx sets its third scale's top stop to
    // `2*A1+2` and the column came out with no colour at all where both
    // references paint the full gradient.
    case 'formula':
      return given() ?? (isLast ? vmax : vmin);
    case 'percent': {
      const p = given();
      return p !== undefined ? vmin + (vmax - vmin) * (p / 100) : undefined;
    }
    case 'percentile': {
      const p = given();
      return p !== undefined ? percentile(sorted, p) : undefined;
    }
  }
}

// PERCENTILE.INC over an ascending array: linear interpolation between ranks.
function percentile(sorted: ReadonlyArray<number>, p: number): number {
  const n = sorted.length;
  if (n === 1) return sorted[0]!;
  const rank = (Math.min(100, Math.max(0, p)) / 100) * (n - 1);
  const lo = Math.floor(rank);
  const frac = rank - lo;
  const a = sorted[lo]!;
  const b = sorted[Math.min(lo + 1, n - 1)]!;
  return a + frac * (b - a);
}

// Position `value` in the gradient and interpolate (in RGB) between the two
// bracketing stops. Works for 2- and 3-stop scales alike; clamps to the domain.
function colorScaleColor(scale: ResolvedColorScale, value: number): Rgb {
  const { thresholds: t, colors } = scale;
  const last = t.length - 1;
  if (value <= t[0]!) return colors[0]!;
  if (value >= t[last]!) return colors[last]!;
  let i = 0;
  while (i < last && value > t[i + 1]!) i++;
  const a = t[i]!;
  const b = t[i + 1]!;
  const f = b > a ? (value - a) / (b - a) : 0;
  return lerpRgb(colors[i]!, colors[i + 1]!, f);
}

function lerpRgb(c0: Rgb, c1: Rgb, f: number): Rgb {
  return [c0[0] + (c1[0] - c0[0]) * f, c0[1] + (c1[1] - c0[1]) * f, c0[2] + (c1[2] - c0[2]) * f];
}

function parseRgb(hex: string): Rgb | undefined {
  const h = hex.length === 8 ? hex.slice(2) : hex;
  if (!/^[0-9A-Fa-f]{6}$/.test(h)) return undefined;
  return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)];
}

function rgbHex([r, g, b]: Rgb): string {
  const h = (n: number): string =>
    Math.max(0, Math.min(255, Math.round(n)))
      .toString(16)
      .padStart(2, '0')
      .toUpperCase();
  return `${h(r)}${h(g)}${h(b)}`;
}

// --- dataBar (E-SHEET SC1c) -------------------------------------------------

// Resolve a dataBar's lower/upper cfvo stops against the range extent and read
// its length bounds. Returns undefined (rule becomes a no-op) when the range has
// no numbers or a stop won't resolve. minLength/maxLength are percents; absent →
// 0/100 (modern solid bars span the full cell; ECMA's 10/90 default is dropped).
function resolveDataBar(
  rule: CfRuleDataBar,
  ranges: ReadonlyArray<MergedRange>,
  cells: ReadonlyArray<WorksheetCell>,
  stop?: StopValue,
): ResolvedDataBar | undefined {
  const vals = collectRangeValues(cells, ranges);
  if (vals.length === 0) return undefined;
  const sorted = [...vals].sort((a, b) => a - b);
  const vmin = sorted[0]!;
  const vmax = sorted[sorted.length - 1]!;
  const lower = resolveCfvo(rule.cfvos[0]!, vmin, vmax, sorted, false, stop);
  const upper = resolveCfvo(rule.cfvos[1]!, vmin, vmax, sorted, true, stop);
  if (lower === undefined || upper === undefined) return undefined;
  const axisAt = dataBarAxis(rule.axis, lower, upper);
  return {
    rule,
    lower,
    upper,
    // §18.3.1.28 — a bar is 10% long at its lower stop and 90% at its upper
    // unless the rule says otherwise: Excel draws a quarter of the way up
    // 0…4000 as 30% of the cell, not 25%.
    minLen: (rule.minLength ?? 10) / 100,
    maxLen: (rule.maxLength ?? 90) / 100,
    ...(axisAt !== undefined ? { axisAt } : {}),
  };
}

// Where zero stands across the cell ([MS-XLSX] ST_DataBarAxisPosition). By itself
// it stands between the values below it and those above, in their proportion, and
// at the end of the cell where there are none above; with none below it the bars
// begin where a cell does, and there is no axis.
function dataBarAxis(
  axis: CfRuleDataBar['axis'],
  lower: number,
  upper: number,
): number | undefined {
  if (axis === 'middle') return 0.5;
  if (axis === undefined || lower >= 0) return undefined;
  return upper > 0 ? -lower / (upper - lower) : 1;
}

/** Whether a bar says what only Office 2010 has a place for, the extension's half of the rule. */
export function isBarOf2010(rule: CfRuleDataBar): boolean {
  return (
    rule.gradient === false ||
    rule.axis !== undefined ||
    rule.negativeColorHex !== undefined ||
    rule.borderColorHex !== undefined ||
    rule.direction !== undefined ||
    rule.cfvos.some((c) => c.type === 'autoMin' || c.type === 'autoMax')
  );
}

/** The bar of a value: how long, from where, in which colours. */
function dataBarOf(bar: ResolvedDataBar, value: number): CellDataBar {
  const { rule, axisAt } = bar;
  const isBelow = value < 0;
  const border =
    (isBelow ? rule.negativeBorderColorHex : undefined) ?? rule.borderColorHex ?? undefined;
  const look = {
    colorHex: (isBelow ? rule.negativeColorHex : undefined) ?? rule.colorHex,
    ...(rule.gradient === false ? { solid: true } : {}),
    ...(border !== undefined ? { borderColorHex: border } : {}),
    ...(rule.direction ? { keepsSide: true as const } : {}),
    ...(isBelow && !isBarOf2010(rule) ? { unmarkedBelowZero: true as const } : {}),
  };
  const drawn = axisAt === undefined ? fromTheStart(bar, value) : fromTheAxis(bar, axisAt, value);
  const placed: CellDataBar = { ...look, ...drawn };
  return rule.direction === 'rightToLeft' ? mirroredDataBar(placed) : placed;
}

// No axis: a value's place in [lower,upper], scaled into [minLen,maxLen]. A
// degenerate extent (upper≤lower) → full at/above.
function fromTheStart(bar: ResolvedDataBar, value: number): Pick<CellDataBar, 'fraction'> {
  const { lower, upper, minLen, maxLen } = bar;
  const part = upper > lower ? within01((value - lower) / (upper - lower)) : value >= upper ? 1 : 0;
  return { fraction: minLen + part * (maxLen - minLen) };
}

// An axis: the bars of values above zero run right of it and those below left of
// it (tail TC4), each across its own side of the cell — in the middle both sides
// to one scale, that of the value farthest from zero.
function fromTheAxis(
  { rule, lower, upper, minLen, maxLen }: ResolvedDataBar,
  axisAt: number,
  value: number,
): Pick<CellDataBar, 'fraction' | 'startFraction' | 'negative' | 'axis'> {
  const axis =
    axisAt > 0 && axisAt < 1
      ? { axis: { at: axisAt, colorHex: rule.axisColorHex ?? '000000' } }
      : {};
  const farthest = Math.max(Math.abs(lower), Math.abs(upper));
  const share = (from: number, to: number): number =>
    rule.axis === 'middle'
      ? within01(Math.abs(value) / farthest)
      : within01((value - from) / (to - from));
  if (value < 0) {
    const fraction = share(Math.min(0, upper), lower) * maxLen * axisAt;
    return { fraction, startFraction: axisAt - fraction, negative: true, ...axis };
  }
  const length = minLen + share(Math.max(0, lower), upper) * (maxLen - minLen);
  return { fraction: length * (1 - axisAt), startFraction: axisAt, ...axis };
}

// Not a number is a share of nothing: a scale of no length.
const within01 = (n: number): number => (n > 0 ? Math.min(1, n) : 0);

/**
 * A data bar seen from the other side: it grows from the cell's other edge, and
 * so fades the other way.
 *
 * @param bar The bar.
 * @returns The bar turned over.
 */
export function mirroredDataBar(bar: CellDataBar): CellDataBar {
  const start = bar.startFraction ?? 0;
  return {
    ...bar,
    startFraction: Math.max(0, 1 - start - bar.fraction),
    negative: !bar.negative,
    ...(bar.axis ? { axis: { ...bar.axis, at: 1 - bar.axis.at } } : {}),
  };
}

// --- iconSet (E-SHEET SC1c) -------------------------------------------------

// Resolve an iconSet's cfvo thresholds against the range extent (ascending).
function resolveIconThresholds(
  rule: CfRuleIconSet,
  ranges: ReadonlyArray<MergedRange>,
  cells: ReadonlyArray<WorksheetCell>,
  stop?: StopValue,
): Array<IconThreshold> | undefined {
  const vals = collectRangeValues(cells, ranges);
  if (vals.length === 0) return undefined;
  const sorted = [...vals].sort((a, b) => a - b);
  const vmin = sorted[0]!;
  const vmax = sorted[sorted.length - 1]!;
  const out: Array<IconThreshold> = [];
  for (const cfvo of rule.cfvos) {
    const t = resolveCfvo(cfvo, vmin, vmax, sorted, false, stop);
    if (t === undefined) return undefined;
    out.push({ at: t, orEqual: cfvo.gte !== false });
  }
  return out;
}

// The icon bucket for a value: how many thresholds (past the floor) it reaches.
// thresholds[0] is the floor (bucket 0); each later threshold met bumps the bucket.
function iconBucket(thresholds: ReadonlyArray<IconThreshold>, value: number): number {
  let idx = 0;
  for (const { at, orEqual } of thresholds.slice(1)) {
    if (value > at || (orEqual && value === at)) idx++;
  }
  return idx;
}

/** The icon of a value's bucket: of the rule's set, or the one picked for the bucket. */
function iconOfRule(rule: CfRuleIconSet, bucket: number): CellIcon | undefined {
  if (rule.icons) {
    const own = rule.icons[bucket];
    return own ? iconOf(own.iconSet, own.iconId) : undefined;
  }
  return iconOf(rule.iconSet, rule.reverse ? rule.cfvos.length - 1 - bucket : bucket);
}

const RED = 'FF0000';
const YELLOW = 'FFC000';
const GREEN = '00B050';
const GRAY_HEX = '808080';
const BLACK_HEX = '262626';
// Excel's rating/quarter glyphs are drawn near-black, not on the colour ramp.
const METER_HEX = '595959';
const BOX_HEX = '5B9BD5';

const icons = (
  shapes: ReadonlyArray<CellIcon['shape']>,
  colors: ReadonlyArray<string>,
  on?: CellIcon['on'],
): ReadonlyArray<CellIcon> =>
  shapes.map((shape, i) => ({
    shape,
    colorHex: colors[i] ?? colors[0]!,
    ...(on ? { on } : {}),
  }));
const meters = (
  shape: CellIcon['shape'],
  colorHex: string,
  levels: number,
  from = 0,
): ReadonlyArray<CellIcon> =>
  Array.from({ length: levels + 1 - from }, (_, i) => ({
    shape,
    colorHex,
    fill: { filled: from + i, levels },
  }));

const ARROWS_3 = ['arrowDown', 'arrowRight', 'arrowUp'] as const;
const ARROWS_4 = ['arrowDown', 'arrowDownRight', 'arrowUpRight', 'arrowUp'] as const;
const ARROWS_5 = ['arrowDown', 'arrowDownRight', 'arrowRight', 'arrowUpRight', 'arrowUp'] as const;
const LIGHTS = ['circle', 'circle', 'circle'] as const;

/**
 * The icons of each set ([MS-XLSX] ST_IconSetType, which pictures them; §18.18.42
 * has the names Office 2007 knew), the one of the lowest values first.
 */
const ICON_SETS: ReadonlyMap<string, ReadonlyArray<CellIcon>> = new Map([
  ['3Arrows', icons(ARROWS_3, [RED, YELLOW, GREEN])],
  ['3ArrowsGray', icons(ARROWS_3, [GRAY_HEX])],
  ['3Flags', icons(['flag', 'flag', 'flag'], [RED, YELLOW, GREEN])],
  ['3TrafficLights1', icons(LIGHTS, [RED, YELLOW, GREEN])],
  ['3TrafficLights2', icons(LIGHTS, [RED, YELLOW, GREEN], 'frame')],
  ['3Signs', icons(['diamond', 'triangleUp', 'circle'], [RED, YELLOW, GREEN])],
  ['3Symbols', icons(['cross', 'exclamation', 'check'], [RED, YELLOW, GREEN], 'disc')],
  ['3Symbols2', icons(['cross', 'exclamation', 'check'], [RED, YELLOW, GREEN])],
  ['4Arrows', icons(ARROWS_4, [RED, YELLOW, YELLOW, GREEN])],
  ['4ArrowsGray', icons(ARROWS_4, [GRAY_HEX])],
  ['4RedToBlack', icons([...LIGHTS, 'circle'], [BLACK_HEX, 'A6A6A6', 'F4A09C', RED])],
  ['4Rating', meters('bars', METER_HEX, 4, 1)],
  ['4TrafficLights', icons([...LIGHTS, 'circle'], [BLACK_HEX, RED, YELLOW, GREEN])],
  ['5Arrows', icons(ARROWS_5, [RED, YELLOW, YELLOW, YELLOW, GREEN])],
  ['5ArrowsGray', icons(ARROWS_5, [GRAY_HEX])],
  ['5Rating', meters('bars', METER_HEX, 4)],
  ['5Quarters', meters('pie', METER_HEX, 4)],
  ['3Stars', meters('star', YELLOW, 2)],
  ['3Triangles', icons(['flatTriangleDown', 'dash', 'flatTriangleUp'], [RED, YELLOW, GREEN])],
  ['5Boxes', meters('boxes', BOX_HEX, 4)],
]);

/** An icon of a set; `NoIcons` has none, and neither has a set no one named. */
const iconOf = (iconSet: string, iconId: number): CellIcon | undefined =>
  ICON_SETS.get(iconSet)?.[iconId];

// --- top10 / aboveAverage / duplicate-unique (E-SHEET W5) -------------------

// §18.3.1.10 top10 — resolve the cutoff value for the top (or bottom) N / N% of
// the range. A cell qualifies when it is at or beyond that cutoff, so ties at the
// boundary all match (as in Excel). Returns undefined (rule no-op) on an empty
// range. `rank` 0 clamps to 1; a percent rank floors the count.
function resolveTop10(
  rule: CfRuleTop10,
  ranges: ReadonlyArray<MergedRange>,
  cells: ReadonlyArray<WorksheetCell>,
): ResolvedThreshold | undefined {
  const vals = collectRangeValues(cells, ranges);
  if (vals.length === 0) return undefined;
  const n = vals.length;
  const raw = rule.percent ? Math.floor((n * rule.rank) / 100) : rule.rank;
  const count = Math.max(1, Math.min(n, raw));
  // bottom → ascending so sorted[count-1] is the N-th smallest; top → descending.
  const sorted = [...vals].sort((a, b) => (rule.bottom ? a - b : b - a));
  return { threshold: sorted[count - 1]!, below: rule.bottom, orEqual: true };
}

// §18.3.1.10 aboveAverage — resolve the threshold to the range mean, shifted by
// N population standard deviations when `stdDev` is set. `equalAverage` makes the
// comparison inclusive of the threshold itself.
function resolveAboveAverage(
  rule: CfRuleAboveAverage,
  ranges: ReadonlyArray<MergedRange>,
  cells: ReadonlyArray<WorksheetCell>,
): ResolvedThreshold | undefined {
  const vals = collectRangeValues(cells, ranges);
  if (vals.length === 0) return undefined;
  const mean = vals.reduce((s, v) => s + v, 0) / vals.length;
  let threshold = mean;
  if (rule.stdDev !== undefined && rule.stdDev > 0) {
    const variance = vals.reduce((s, v) => s + (v - mean) * (v - mean), 0) / vals.length;
    const sd = Math.sqrt(variance);
    threshold = rule.aboveAverage ? mean + rule.stdDev * sd : mean - rule.stdDev * sd;
  }
  return { threshold, below: !rule.aboveAverage, orEqual: rule.equalAverage };
}

// §18.3.1.10 duplicate/uniqueValues — the set of value keys that repeat within the
// range (duplicate) or occur exactly once (unique). Numbers key by value, text
// case-insensitively; a blank never qualifies — whether it is absent from the
// sparse cell list or present in it carrying nothing but a style.
function resolveDupUnique(
  rule: CfRuleDupUnique,
  ranges: ReadonlyArray<MergedRange>,
  cells: ReadonlyArray<WorksheetCell>,
  resolveText: ((cell: WorksheetCell) => string) | undefined,
): ReadonlySet<string> | undefined {
  const counts = new Map<string, number>();
  for (const cell of cells) {
    if (!coversCell(ranges, cell.row, cell.column)) continue;
    const key = cellDupKey(cell, resolveText);
    if (key === undefined) continue;
    counts.set(key, (counts.get(key) ?? 0) + 1);
  }
  if (counts.size === 0) return undefined;
  const qualifies =
    rule.type === 'duplicateValues' ? (c: number) => c >= 2 : (c: number) => c === 1;
  const out = new Set<string>();
  for (const [k, c] of counts) if (qualifies(c)) out.add(k);
  return out;
}

// The duplicate/unique key for a stored cell — mirrors dupKeyOf but reads the raw
// cell: numbers from rawValue, text via the supplied resolver (shared strings /
// inline / number format). Without a resolver, only numeric cells get a key.
function cellDupKey(
  cell: WorksheetCell,
  resolveText: ((cell: WorksheetCell) => string) | undefined,
): string | undefined {
  if (cell.type === 'n') {
    // A cell can be present and still hold nothing: `<c r="C49" s="3"/>` is
    // written only to carry a style, and §18.3.1.4 types it "n" by default.
    // Its rawValue is empty, and `Number('')` is 0 — so a row of styled blanks
    // read as five copies of the number zero and coloured each other in as
    // duplicates (invalid_ext_data_validation.xlsx, a page of pink for a row
    // neither reference fills).
    if (cell.rawValue.length === 0) return undefined;
    const n = Number(cell.rawValue);
    return Number.isFinite(n) ? `n:${n}` : undefined;
  }
  if (!resolveText) return undefined;
  const k = resolveText(cell).trim().toLowerCase();
  return k.length > 0 ? `s:${k}` : undefined;
}
