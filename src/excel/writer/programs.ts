// What a written workbook never has: anything that starts a program or asks one for
// data. A link of §18.14 is to another workbook, or by DDE (`ddeLink`) or OLE
// (`oleLink`) to any program at all, which Excel then asks, or starts, to refresh a
// cell; RTD asks a server that runs beside Excel, and CALL a function of any library.
// Macros are not written either, nor names for what only macros can do. Each is told
// of once, wherever its formula stands: in a cell, a name, a rule or a validation. A
// chart needs no look: it is written with the cells its references come to, or without.

import type { Loss } from '@/core/ir';
import type { Sheet, SheetDoc, SheetExternalBook } from '@/core/ir/sheet';
import type {
  ConditionalFormat,
  DefinedName,
  ParsedWorksheet,
  WorksheetCell,
} from '@/core/spreadsheet-model';

import { formulasOfRule } from '@/excel/writer/external-books';
import { FEATURES } from '@/core/ir';
import { keptHref } from '@/core/links';

/** A workbook ready to be written. */
export interface Harmless {
  readonly doc: SheetDoc;
  readonly losses: ReadonlyArray<Loss>;
  /** Whether a formula that the tree does not hold may be written with it. */
  readonly isWritten: (formula: string) => boolean;
}

/** Why a formula is not written: it asks a program, or does what only a macro can. */
type Ground = 'program' | 'macro';

/** How many of a kind were left out, by the ground. */
type Tally = Record<'formula' | 'name' | 'rule' | 'validation' | 'sparkline', number>;

const none = (): Tally => ({ formula: 0, name: 0, rule: 0, validation: 0, sparkline: 0 });

/**
 * Take out of a workbook what would start a program. A formula that asks one for its
 * value leaves the value; a name for such a formula leads nowhere, and a rule or a
 * validation by one is left out.
 *
 * @param doc The workbook as it was read or made.
 * @returns It without those, the same one where it has none, and what was taken out.
 */
export function withoutPrograms(doc: SheetDoc): Harmless {
  const books = doc.externalBooks ?? [];
  const links = new Set<number>();
  books.forEach((book, i) => {
    if (book.xml.length > 0 && !isWorkbookLink(book)) links.add(i + 1);
  });
  const grounds = new Grounds(doc.definedNames, links);

  const left: Record<Ground, Tally> = { program: none(), macro: none() };
  const isKept =
    (kind: keyof Tally) =>
    (...formulas: ReadonlyArray<string | undefined>): boolean => {
      const ground = formulas.map((formula) => grounds.of(formula)).find(Boolean);
      if (ground) left[ground][kind]++;
      return ground === undefined;
    };
  const sheets = doc.sheets.map((sheet): Sheet => {
    const grid = withoutFormulas(sheet.grid, grounds, isKept);
    return grid === sheet.grid ? sheet : { ...sheet, grid };
  });
  const definedNames = doc.definedNames.map((name) => {
    const ground = grounds.ofName(name.value);
    if (!ground) return name;
    left[ground].name++;
    return { ...name, value: '#REF!' };
  });

  const losses = [
    ...(doc.macros ? [macroLoss('the workbook has macros, which are never written')] : []),
    ...lossesOf(links.size, left),
  ];
  const isWritten = (formula: string): boolean => grounds.of(formula) === undefined;
  if (links.size + sum(left.program) + sum(left.macro) === 0) return { doc, losses, isWritten };
  const externalBooks = books.map((book, i) =>
    links.has(i + 1) ? { xml: new Uint8Array(), targets: [] } : book,
  );
  return {
    doc: { ...doc, sheets, definedNames, ...(books.length > 0 ? { externalBooks } : {}) },
    losses,
    isWritten,
  };
}

const sum = (tally: Tally): number => Object.values(tally).reduce((a, b) => a + b, 0);

const macroLoss = (detail: string): Loss => ({
  severity: 'dropped',
  feature: FEATURES.macros,
  detail,
});

function lossesOf(links: number, left: Record<Ground, Tally>): Array<Loss> {
  const told = (tally: Tally): string =>
    [
      [tally.formula, 'formula(s) leave their results'],
      [tally.name, 'name(s) lead nowhere'],
      [tally.rule, 'conditional format(s) are left out'],
      [tally.validation, 'validation(s) are left out'],
      [tally.sparkline, 'sparkline(s) are left out'],
    ]
      .filter(([count]) => count !== 0)
      .map((entry) => entry.join(' '))
      .join(', ');
  const losses: Array<Loss> = [];
  if (links + sum(left.program) > 0) {
    const what = [...(links > 0 ? [`${links} link(s)`] : []), told(left.program)];
    losses.push({
      severity: 'dropped',
      feature: FEATURES.formulas,
      detail: `what asks another program (DDE, OLE, RTD, CALL) is never written: ${what.filter(Boolean).join(', ')}`,
    });
  }
  if (sum(left.macro) > 0) {
    losses.push(
      macroLoss(`functions of Excel 4.0's macros are never written: ${told(left.macro)}`),
    );
  }
  return losses;
}

/** A sheet without the formulas that are not to be written, itself where it has none. */
function withoutFormulas(
  grid: ParsedWorksheet,
  grounds: Grounds,
  isKept: (kind: keyof Tally) => (...formulas: ReadonlyArray<string | undefined>) => boolean,
): ParsedWorksheet {
  const shared = new Map<number | undefined, string | undefined>();
  for (const { formula } of grid.cells) {
    if (formula?.shared !== undefined && grounds.of(formula.text)) {
      shared.set(formula.shared, formula.text);
    }
  }
  const isWritten = isKept('formula');
  const cells = grid.cells.map((cell): WorksheetCell => {
    const { formula, ...rest } = cell;
    if (!formula) return cell;
    const { text, shared: number } = formula;
    return isWritten(text ?? (number === undefined ? undefined : shared.get(number))) ? cell : rest;
  });

  const isRuleWritten = isKept('rule');
  const conditionalFormats = grid.conditionalFormats?.flatMap(
    (format): Array<ConditionalFormat> => {
      const rules = format.rules.filter((rule) => isRuleWritten(...formulasOfRule(rule)));
      if (rules.length === format.rules.length) return [format];
      return rules.length > 0 ? [{ ...format, rules }] : [];
    },
  );
  const isValidationWritten = isKept('validation');
  const dataValidations = grid.dataValidations?.filter(({ formula1, formula2 }) =>
    isValidationWritten(formula1, formula2),
  );
  const isSparklineWritten = isKept('sparkline');
  const sparklines = grid.sparklines?.filter(({ dataRange }) => isSparklineWritten(dataRange));

  const isSame = <T>(now: ReadonlyArray<T> | undefined, was: ReadonlyArray<T> | undefined) =>
    now?.length === was?.length && (now ?? []).every((item, i) => item === was![i]);
  return isSame(cells, grid.cells) &&
    isSame(conditionalFormats, grid.conditionalFormats) &&
    isSame(dataValidations, grid.dataValidations) &&
    isSame(sparklines, grid.sparklines)
    ? grid
    : {
        ...grid,
        cells,
        ...(conditionalFormats ? { conditionalFormats } : {}),
        ...(dataValidations ? { dataValidations } : {}),
        ...(sparklines ? { sparklines } : {}),
      };
}

/** Tells which formulas of a workbook are not to be written, and why. */
class Grounds {
  /** The names whose formulas are not, and those that read such a name, lower-cased. */
  private readonly names = new Map<string, Ground>();
  /** Every name. One can be a function (LAMBDA), and is not a macro's then. */
  private readonly own: ReadonlySet<string>;

  constructor(
    names: ReadonlyArray<DefinedName>,
    private readonly links: ReadonlySet<number>,
  ) {
    this.own = new Set(names.map(({ name }) => name.toLowerCase()));
    for (const { name, value } of names) {
      const ground = this.ofName(value);
      if (ground) this.names.set(name.toLowerCase(), ground);
    }
    if (this.names.size === 0) return;
    const readers = new Map<string, Array<string>>();
    for (const { name, value } of names) {
      for (const word of wordsOf(value)) {
        const known = readers.get(word);
        if (known) known.push(name.toLowerCase());
        else readers.set(word, [name.toLowerCase()]);
      }
    }
    // A Map goes on over what is added to it.
    for (const [name, ground] of this.names) {
      for (const reader of readers.get(name) ?? []) {
        if (!this.names.has(reader)) this.names.set(reader, ground);
      }
    }
  }

  /**
   * @param formula A formula anywhere in the workbook.
   * @returns Why it is not to be written: for what it asks, or a name it reads.
   */
  of(formula: string | undefined): Ground | undefined {
    if (formula === undefined) return undefined;
    if (asksProgram(formula, this.links)) return 'program';
    if (this.names.size === 0) return undefined;
    const word = wordsOf(formula).find((name) => this.names.has(name));
    return word === undefined ? undefined : this.names.get(word);
  }

  /**
   * @param value The formula of a name, which can call what no other formula can.
   * @returns Why it is not to be written.
   */
  ofName(value: string): Ground | undefined {
    const ground = this.of(value);
    if (ground || !value.includes('(')) return ground;
    const calls = [...bare(value).matchAll(MACRO_FUNCTION)];
    return calls.some(([, called]) => !this.own.has(called!.toLowerCase())) ? 'macro' : undefined;
  }
}

/** Whether the part of a link is one to a workbook, at an address a link may have, and nothing else. */
function isWorkbookLink({ xml, targets }: SheetExternalBook): boolean {
  const text = new TextDecoder().decode(xml);
  return (
    /<(?:[\w.-]+:)?externalBook[\s/>]/.test(text) &&
    !/<(?:[\w.-]+:)?(?:ddeLink|oleLink)[\s/>]/.test(text) &&
    // What a part's own entities come to is seen only by who resolves them.
    !text.includes('<!DOCTYPE') &&
    targets.every(({ target }) => keptHref(target) !== undefined)
  );
}

/** A formula without its texts, the sheets it quotes and what stands in brackets. */
const bare = (formula: string): string => formula.replace(/"[^"]*"|'[^']*'|\[[^[\]]*\]/g, ' ');

/** The names and functions in a formula, not its sheets, lower-cased. */
const wordsOf = (formula: string): ReadonlyArray<string> =>
  bare(formula)
    .toLowerCase()
    .match(/(?<![\p{L}\p{N}_.\\?])[\p{L}_\\][\p{L}\p{N}_.\\?]*(?![\p{L}\p{N}_.\\?!])/gu) ?? [];

/** Functions that ask a program: LibreOffice's for DDE, and Excel's for its servers, libraries and databases. */
const ASKING =
  /(?:^|[^\w.])(?:_xl[a-z]{2,4}\.)?(?:DDE|RTD|CALL|REGISTER\.ID|SQL\.REQUEST)\s{0,99}\(/i;

/**
 * Functions of a macro sheet of Excel 4.0, which a name can call and no cell can:
 * they read a cell's look or the names of files, and some start programs.
 */
const MACRO_FUNCTION = new RegExp(
  '(?:^|[^\\w.])(' +
    'GET\\.(?:BAR|CELL|CHART\\.ITEM|DEF|DOCUMENT|FORMULA|LINK\\.INFO|MOVIE|NAME|NOTE|OBJECT|' +
    'PIVOT\\.(?:FIELD|ITEM|TABLE)|TOOL|TOOLBAR|WINDOW|WORKBOOK|WORKSPACE)|' +
    'ABSREF|ACTIVE\\.CELL|CALLER|CREATE\\.DIRECTORY|DELETE\\.DIRECTORY|DEREF|DIRECTORY|DOCUMENTS|' +
    'EVALUATE|EXEC|EXECUTE|FCLOSE|FILES|FOPEN|FORMULA\\.CONVERT|FPOS|FREAD|FREADLN|FSIZE|FWRITE|' +
    'FWRITELN|INITIATE|LAST\\.ERROR|LINKS|NAMES|POKE|REFTEXT|REGISTER|RELREF|REQUEST|RUN|' +
    'SELECTION|SEND\\.KEYS|TERMINATE|TEXTREF|UNREGISTER|WINDOWS' +
    ')\\s{0,99}\\(',
  'gi',
);

/**
 * Whether a formula asks a program: by one of the links, `[2]!'item'`, which it names
 * by its place in the workbook; by itself, `excel|'book.xls'!A1`, with a bar that
 * stands in no text, name or column; or by one of the functions that do.
 */
function asksProgram(formula: string, links: ReadonlySet<number>): boolean {
  if (links.size > 0) {
    const numbers = formula.replace(/"[^"]*"/g, ' ').matchAll(/\[(\d{1,9})\]/g);
    if ([...numbers].some(([, number]) => links.has(Number(number)))) return true;
  }
  if (!formula.includes('|') && !ASKING.test(formula)) return false;
  const rest = bare(formula);
  return rest.includes('|') || ASKING.test(rest);
}
