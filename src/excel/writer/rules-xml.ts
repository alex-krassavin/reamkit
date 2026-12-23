// ECMA-376 Part 1 §18.3.1.18 `<conditionalFormatting>`, and the half of it that
// the standard has no room for: Office 2010 states that in the worksheet's
// `<extLst>` ([MS-XLSX] §2.6.4), and so does what is written here.

import type {
  CfRule,
  CfRuleDataBar,
  CfRuleIconSet,
  Cfvo,
  ConditionalFormat,
  Dxf,
  ParsedSparkline,
} from '@/core/spreadsheet-model';
import type { WorkbookColors } from '@/excel/styles-parser';

import { dxfXml } from '@/excel/writer/styles-xml';
import { X14_NS, XM_NS, escapeAttr, escapeText, rangeRef } from '@/excel/writer/xml';

/** What a sheet's rules leave for the workbook, and what they take from it. */
export interface RuleTables {
  /** The workbook's own formats (§18.8.10), which a rule names by number. */
  readonly dxfs: ReadonlyArray<Dxf>;
  /** The formats rules carry themselves, numbered on from {@link dxfs}. */
  readonly inline: Array<Dxf>;
  readonly colors: WorkbookColors;
  /** The number a rule's number format goes by. */
  readonly formatId: (code: string) => number;
  /** A number no other rule of the workbook has. */
  readonly nextId: () => number;
}

/** A sheet's rules: the elements of the standard, and those of the extension. */
export interface RulesXml {
  readonly main: string;
  readonly extension: string;
}

/**
 * §18.18.42 ST_IconSetType has no name for these, which Office 2010 brought: a
 * rule that names one in the standard's own element makes the workbook one that
 * Excel offers to repair.
 */
const NEWER_ICON_SETS: ReadonlySet<string> = new Set(['3Stars', '3Triangles', '5Boxes', 'NoIcons']);

/** Whether a formula reads another sheet, which a rule of 2007's could not. */
const readsAnotherSheet = (formula: string): boolean =>
  // Neither a text nor an error of its own (`#REF!`) names a sheet.
  formula.replace(/"[^"]*"|#[A-Z0-9/]+!/g, '').includes('!');

/**
 * Write a sheet's conditional formats.
 *
 * @param formats The formats.
 * @param tables  The workbook's formats, to name and to add to.
 * @returns Both halves.
 */
export function rulesXml(
  formats: ReadonlyArray<ConditionalFormat> | undefined,
  tables: RuleTables,
): RulesXml {
  const main: Array<string> = [];
  const newer: Array<string> = [];
  for (const { ranges, rules } of formats ?? []) {
    const sqref = ranges.map(rangeRef).join(' ');
    const own: Array<string> = [];
    const extended: Array<string> = [];
    for (const rule of rules) {
      const id = (): string => ruleId(tables.nextId());
      if (rule.type === 'dataBar') {
        const half = extendedBar(rule) ? id() : undefined;
        own.push(dataBarXml(rule, half));
        if (half) extended.push(extendedBarXml(rule, half));
      } else if (rule.type === 'iconSet') {
        if (NEWER_ICON_SETS.has(rule.iconSet)) extended.push(extendedIconSetXml(rule, id()));
        else own.push(iconSetXml(rule));
      } else if (formulasOf(rule).some(readsAnotherSheet)) {
        extended.push(extendedRuleXml(rule, id(), tables));
      } else {
        own.push(ruleXml(rule, tables));
      }
    }
    if (own.length > 0) {
      main.push(`<conditionalFormatting sqref="${sqref}">${own.join('')}</conditionalFormatting>`);
    }
    if (extended.length > 0) {
      newer.push(
        `<x14:conditionalFormatting xmlns:xm="${XM_NS}">${extended.join('')}` +
          `<xm:sqref>${sqref}</xm:sqref></x14:conditionalFormatting>`,
      );
    }
  }
  return {
    main: main.join(''),
    extension:
      newer.length > 0
        ? `<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14_NS}">` +
          `<x14:conditionalFormattings>${newer.join('')}</x14:conditionalFormattings></ext>`
        : '',
  };
}

const ruleId = (n: number): string =>
  `{00000000-000E-4000-8000-${n.toString(16).toUpperCase().padStart(12, '0')}}`;

function formulasOf(rule: CfRule): ReadonlyArray<string> {
  if ('formulas' in rule) return rule.formulas;
  return 'formula' in rule ? [rule.formula] : [];
}

type FormatRule = Exclude<CfRule, { type: 'colorScale' | 'dataBar' | 'iconSet' }>;

/** The number of a rule's format in the workbook's table, its own added to it. */
function formatOf(rule: FormatRule, { dxfs, inline }: RuleTables): number {
  if (!rule.dxf) return rule.dxfId;
  return dxfs.length + inline.push(rule.dxf) - 1;
}

function ruleXml(rule: Exclude<CfRule, CfRuleDataBar | CfRuleIconSet>, tables: RuleTables): string {
  if (rule.type === 'colorScale') {
    return (
      `<cfRule type="colorScale" priority="${rule.priority}"><colorScale>` +
      rule.cfvos.map(cfvoXml).join('') +
      rule.colorsHex.map((c) => `<color rgb="FF${c}"/>`).join('') +
      '</colorScale></cfRule>'
    );
  }
  const formulas = formulasOf(rule).map((f) => `<formula>${escapeText(f)}</formula>`);
  return (
    `<cfRule type="${rule.type}" priority="${rule.priority}" dxfId="${formatOf(rule, tables)}"` +
    `${conditionXml(rule)}>${formulas.join('')}</cfRule>`
  );
}

/** What a rule asks of a cell, as the attributes both kinds of element have. */
function conditionXml(rule: FormatRule): string {
  switch (rule.type) {
    case 'cellIs':
      return ` operator="${rule.operator}"`;
    case 'top10':
      return (
        ` rank="${rule.rank}"${rule.percent ? ' percent="1"' : ''}` +
        (rule.bottom ? ' bottom="1"' : '')
      );
    case 'aboveAverage':
      // aboveAverage defaults to true; only the false case needs the attribute.
      return (
        (rule.aboveAverage ? '' : ' aboveAverage="0"') +
        (rule.equalAverage ? ' equalAverage="1"' : '') +
        (rule.stdDev !== undefined ? ` stdDev="${rule.stdDev}"` : '')
      );
    case 'containsText':
    case 'notContainsText':
    case 'beginsWith':
    case 'endsWith':
      return (
        ` operator="${rule.type === 'notContainsText' ? 'notContains' : rule.type}"` +
        ` text="${escapeAttr(rule.text)}"`
      );
    case 'timePeriod':
      return ` timePeriod="${rule.timePeriod}"`;
    default:
      return '';
  }
}

/** A rule that reads another sheet, its format written inside it. */
function extendedRuleXml(rule: CfRule, id: string, tables: RuleTables): string {
  if (!('dxfId' in rule)) return '';
  const format = rule.dxf ?? tables.dxfs[rule.dxfId] ?? {};
  return (
    `<x14:cfRule type="${rule.type}" priority="${rule.priority}" id="${id}"${conditionXml(rule)}>` +
    formulasOf(rule)
      .map((f) => `<xm:f>${escapeText(f)}</xm:f>`)
      .join('') +
    `${dxfXml(format, tables.formatId, tables.colors, 'x14:dxf')}</x14:cfRule>`
  );
}

/** A stop of Office 2007's; its bars know no `autoMin`, only the least value itself. */
function cfvoXml(cfvo: Cfvo): string {
  const type = cfvo.type === 'autoMin' ? 'min' : cfvo.type === 'autoMax' ? 'max' : cfvo.type;
  return `<cfvo type="${type}"${cfvo.val !== undefined ? ` val="${escapeAttr(cfvo.val)}"` : ''}/>`;
}

function extendedCfvoXml(cfvo: Cfvo): string {
  return cfvo.val === undefined
    ? `<x14:cfvo type="${cfvo.type}"/>`
    : `<x14:cfvo type="${cfvo.type}"><xm:f>${escapeText(cfvo.val)}</xm:f></x14:cfvo>`;
}

/** Whether a bar says something only Office 2010's half of it can. */
function extendedBar(rule: CfRuleDataBar): boolean {
  return (
    rule.gradient === false || rule.cfvos.some((c) => c.type === 'autoMin' || c.type === 'autoMax')
  );
}

const lengthsXml = (rule: CfRuleDataBar): string =>
  (rule.minLength !== undefined ? ` minLength="${rule.minLength}"` : '') +
  (rule.maxLength !== undefined ? ` maxLength="${rule.maxLength}"` : '') +
  (rule.showValue === false ? ' showValue="0"' : '');

function dataBarXml(rule: CfRuleDataBar, half: string | undefined): string {
  return (
    `<cfRule type="dataBar" priority="${rule.priority}"><dataBar${lengthsXml(rule)}>` +
    rule.cfvos.map(cfvoXml).join('') +
    `<color rgb="FF${rule.colorHex}"/></dataBar>` +
    (half
      ? `<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="${X14_NS}">` +
        `<x14:id>${half}</x14:id></ext></extLst>`
      : '') +
    '</cfRule>'
  );
}

// The colours of the bars below zero and of the axis are Excel's own for a new
// bar: the tree has none for them.
function extendedBarXml(rule: CfRuleDataBar, id: string): string {
  return (
    `<x14:cfRule type="dataBar" id="${id}"><x14:dataBar${lengthsXml(rule)}` +
    `${rule.gradient === false ? ' gradient="0"' : ''}>` +
    rule.cfvos.map(extendedCfvoXml).join('') +
    '<x14:negativeFillColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/>' +
    '</x14:dataBar></x14:cfRule>'
  );
}

const iconsXml = (rule: CfRuleIconSet): string =>
  ` iconSet="${rule.iconSet}"${rule.showValue === false ? ' showValue="0"' : ''}` +
  (rule.reverse ? ' reverse="1"' : '');

function iconSetXml(rule: CfRuleIconSet): string {
  return (
    `<cfRule type="iconSet" priority="${rule.priority}"><iconSet${iconsXml(rule)}>` +
    `${rule.cfvos.map(cfvoXml).join('')}</iconSet></cfRule>`
  );
}

function extendedIconSetXml(rule: CfRuleIconSet, id: string): string {
  return (
    `<x14:cfRule type="iconSet" priority="${rule.priority}" id="${id}">` +
    `<x14:iconSet${iconsXml(rule)}>${rule.cfvos.map(extendedCfvoXml).join('')}</x14:iconSet>` +
    '</x14:cfRule>'
  );
}

/**
 * x14 sparklines back into the worksheet's `<extLst>` (E-SHEET SD3b). Our model is flat
 * (one kind/colour per sparkline), so each round-trips as its own group — the
 * reader recovers the same flat list and the writer stays a byte-stable fixpoint.
 *
 * @param sparklines The sheet's sparklines.
 * @returns The extension, or nothing.
 */
export function sparklinesXml(sparklines: ReadonlyArray<ParsedSparkline> | undefined): string {
  if (!sparklines || sparklines.length === 0) return '';
  const groups = sparklines.map((sp) => {
    const type =
      sp.kind === 'column' ? ' type="column"' : sp.kind === 'winLoss' ? ' type="stacked"' : '';
    const color = sp.colorHex ? `<x14:colorSeries rgb="FF${sp.colorHex}"/>` : '';
    return (
      `<x14:sparklineGroup${type}>${color}<x14:sparklines>` +
      `<x14:sparkline><xm:f>${escapeText(sp.dataRange)}</xm:f>` +
      `<xm:sqref>${escapeText(sp.sqref)}</xm:sqref></x14:sparkline>` +
      '</x14:sparklines></x14:sparklineGroup>'
    );
  });
  return (
    `<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${X14_NS}">` +
    `<x14:sparklineGroups xmlns:xm="${XM_NS}">${groups.join('')}</x14:sparklineGroups></ext>`
  );
}
