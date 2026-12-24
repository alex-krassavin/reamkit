// Which line a workbook's font draws under its letters (ECMA-376 §18.4.13 `u`,
// §18.18.82 ST_UnderlineValues; [MS-XLS] §2.4.122 Font, uls): a plain one, two, or either
// as accounts have it, lower down and as wide as the cell.

import type { SheetUnderlineStyle } from '@/core/spreadsheet-model';

/** What a font says of its underline: whether, and which where it is not the plain one. */
export interface Underlined {
  readonly underline?: boolean;
  readonly underlineStyle?: SheetUnderlineStyle;
}

const PLAIN: Underlined = { underline: true };
const NONE: Underlined = { underline: false };
const styled = (underlineStyle: SheetUnderlineStyle): Underlined => ({
  underline: true,
  underlineStyle,
});

const BY_NAME: Readonly<Record<string, Underlined>> = {
  none: NONE,
  false: NONE,
  '0': NONE,
  double: styled('double'),
  singleAccounting: styled('singleAccounting'),
  doubleAccounting: styled('doubleAccounting'),
};

const BY_ULS: Readonly<Record<number, Underlined>> = {
  0: NONE,
  2: styled('double'),
  0x21: styled('singleAccounting'),
  0x22: styled('doubleAccounting'),
};

/**
 * The underline a `u` element names; without a word it is the plain one.
 *
 * @param val Its `val`.
 * @returns What the font says of its underline.
 */
export const underlineNamed = (val: string | undefined): Underlined =>
  (val !== undefined && Object.hasOwn(BY_NAME, val) ? BY_NAME[val] : undefined) ?? PLAIN;

/**
 * The underline of a font of an .xls.
 *
 * @param uls Its number.
 * @returns What the font says of its underline.
 */
export const underlineNumbered = (uls: number): Underlined => BY_ULS[uls] ?? PLAIN;

/**
 * The `u` element of a font.
 *
 * @param font The font.
 * @returns The element; nothing where the font has no line.
 */
export const underlineXml = ({ underline, underlineStyle }: Underlined): string =>
  underline ? (underlineStyle ? `<u val="${underlineStyle}"/>` : '<u/>') : '';

/**
 * The line a run of the font is drawn with. Those of accounts are drawn as the others,
 * which {@link isForAccounts} is there to tell.
 *
 * @param font The font.
 * @returns The run's underline.
 */
export const drawnUnderline = ({
  underline,
  underlineStyle,
}: Underlined): 'single' | 'double' | undefined =>
  !underline ? undefined : underlineStyle?.startsWith('double') ? 'double' : 'single';

/** Whether a font's line is one of accounts, as wide as the cell. */
export const isForAccounts = ({ underline, underlineStyle }: Underlined): boolean =>
  underline === true && (underlineStyle?.endsWith('Accounting') ?? false);
