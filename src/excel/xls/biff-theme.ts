// The theme an Excel 2007-or-later BIFF8 workbook names in its Theme record: one
// of Office's own by version, or a package of its own that holds the theme part.
// Its charts take from it what they leave automatic, as an xlsx's do.

import type { ColorResolver } from '@/core/drawingml/colors';
import type { SheetThemeFaces } from '@/core/ir/sheet';
import {
  DEFAULT_THEME_PALETTE,
  OFFICE_2023_THEME_PALETTE,
  makeColorResolver,
} from '@/core/drawingml/colors';
import { parseTheme, parseThemeFonts, parseThemeLineWidths } from '@/core/drawingml/theme-parser';
import { OpcPackage } from '@/core/opc/package';

const REC_THEME = 0x0896;
const REC_CONTINUEFRT12 = 0x087f;
const FRT_HEADER = 12;
const THEME_PART = 'theme/theme/theme1.xml';

/** What a chart takes from its workbook's theme, and a header. */
export interface BiffTheme {
  /** The theme's six accents, RRGGBB. */
  readonly accents: ReadonlyArray<string>;
  /** Its `a:lnStyleLst` widths, in points. */
  readonly lineWidths: ReadonlyArray<number>;
  readonly resolveColor: ColorResolver;
  readonly faces: SheetThemeFaces;
}

const OFFICE_2007_PALETTE: ReadonlyMap<string, string> = new Map([
  ['dk1', '000000'],
  ['lt1', 'FFFFFF'],
  ['dk2', '1F497D'],
  ['lt2', 'EEECE1'],
  ['accent1', '4F81BD'],
  ['accent2', 'C0504D'],
  ['accent3', '9BBB59'],
  ['accent4', '8064A2'],
  ['accent5', '4BACC6'],
  ['accent6', 'F79646'],
  ['hlink', '0000FF'],
  ['folHlink', '800080'],
]);

// Office 2013's accents are 2016's with the first and the fifth exchanged.
const OFFICE_2013_PALETTE: ReadonlyMap<string, string> = new Map([
  ...DEFAULT_THEME_PALETTE,
  ['accent1', '5B9BD5'],
  ['accent5', '4472C4'],
]);

const LINES_2007: ReadonlyArray<number> = [0.75, 2, 3];
const LINES_2013: ReadonlyArray<number> = [0.5, 1, 1.5];
const LINES_2023: ReadonlyArray<number> = [1, 1.5, 2];

const FACES_2007: SheetThemeFaces = { heading: 'Cambria', body: 'Calibri' };
const FACES_2013: SheetThemeFaces = { heading: 'Calibri Light', body: 'Calibri' };
const FACES_2023: SheetThemeFaces = { heading: 'Aptos Display', body: 'Aptos Narrow' };

/** The first dwThemeVersion each of Office's own themes is written with, latest first. */
const OFFICE_THEMES: ReadonlyArray<
  readonly [number, ReadonlyMap<string, string>, ReadonlyArray<number>, SheetThemeFaces]
> = [
  [202300, OFFICE_2023_THEME_PALETTE, LINES_2023, FACES_2023],
  [164011, DEFAULT_THEME_PALETTE, LINES_2013, FACES_2013],
  [153222, OFFICE_2013_PALETTE, LINES_2013, FACES_2013],
  [0, OFFICE_2007_PALETTE, LINES_2007, FACES_2007],
];

/**
 * The workbook's theme (MS-XLS Theme): the Office theme its version names, or,
 * where that is 0, the one in the package the record carries on with.
 *
 * @param globals The workbook-globals record stream.
 * @returns The theme, Office 2007's where the workbook names none — a chart
 *          reads it only where an Excel that has themes wrote its formats.
 */
export function parseBiffTheme(
  globals: ReadonlyArray<{ readonly type: number; readonly data: Uint8Array }>,
): BiffTheme {
  const at = globals.findIndex((r) => r.type === REC_THEME);
  const data = globals[at]?.data;
  const version =
    data && data.length >= FRT_HEADER + 4
      ? new DataView(data.buffer, data.byteOffset).getUint32(FRT_HEADER, true)
      : undefined;
  if (data && version === 0) {
    const parts = [data.subarray(FRT_HEADER + 4)];
    for (let i = at + 1; globals[i]?.type === REC_CONTINUEFRT12; i++) {
      parts.push(globals[i]!.data.subarray(FRT_HEADER));
    }
    const own = packagedTheme(joined(parts));
    if (own) return own;
  }
  const [, palette, lineWidths, faces] =
    OFFICE_THEMES.find(([from]) => (version ?? 0) >= from) ?? OFFICE_THEMES.at(-1)!;
  return themeOf(palette, lineWidths, faces);
}

function packagedTheme(zip: Uint8Array): BiffTheme | undefined {
  try {
    const xml = OpcPackage.open(zip).getPart(THEME_PART);
    if (!xml) return undefined;
    const lineWidths = parseThemeLineWidths(xml);
    const { major, minor } = parseThemeFonts(xml);
    return themeOf(
      new Map([...OFFICE_2007_PALETTE, ...parseTheme(xml)]),
      lineWidths.length > 0 ? lineWidths : LINES_2007,
      { heading: major.latin || FACES_2007.heading, body: minor.latin || FACES_2007.body },
    );
  } catch {
    // A theme that does not open leaves the workbook Office's own.
    return undefined;
  }
}

function themeOf(
  palette: ReadonlyMap<string, string>,
  lineWidths: ReadonlyArray<number>,
  faces: SheetThemeFaces,
): BiffTheme {
  return {
    accents: [1, 2, 3, 4, 5, 6].map((n) => palette.get(`accent${n}`) ?? '000000'),
    lineWidths,
    resolveColor: makeColorResolver(palette),
    faces,
  };
}

function joined(parts: ReadonlyArray<Uint8Array>): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of parts) {
    out.set(p, at);
    at += p.length;
  }
  return out;
}
