// The data labels of a .xls chart, [MS-XLS] §2.2.3.11: what a series' and its points'
// labels show, where they stand and what they are set in, as an .xlsx chart's `c:dLbls`
// says it.

import type {
  ChartDataLabels,
  ChartLabelPosition,
  ChartPointLabel,
  ChartSeries,
  ChartTextStyle,
} from '@/core/document-model';
import type { LabelFrame } from '@/excel/xls/biff-chart-places';
import { labelPlace } from '@/excel/xls/biff-chart-places';

interface LabelNode {
  readonly type: number;
  readonly data: Uint8Array;
  readonly kids: ReadonlyArray<LabelNode>;
}

const REC_DATAFORMAT = 0x1006;
const REC_ATTACHEDLABEL = 0x100c;
const REC_SERIESTEXT = 0x100d;
const REC_TEXT = 0x1025;
const REC_OBJECTLINK = 0x1027;
const REC_AI = 0x1051;
const REC_DATALABEXTCONTENTS = 0x086b;
/** §2.4.182 ObjectLink's wLinkObj: a series, or a point of it. */
const LINKED_TO_SERIES = 4;
/** …and its wLinkVar2, as a DataFormat's xi: the series, not one of its points. */
const WHOLE_SERIES = 0xffff;
/** §2.4.29 BRAI's fUnlinkedIfmt: its number format holds. */
const UNLINKED_FORMAT = 1;

/** §2.4.5 AttachedLabel's flags. */
const ATTACHED = {
  value: 0x01,
  percent: 0x02,
  labelAndPercent: 0x04,
  label: 0x10,
  bubbleSize: 0x20,
  seriesName: 0x40,
};
/** §2.4.324 Text's. */
const TEXT = {
  key: 0x0002,
  value: 0x0004,
  autoText: 0x0010,
  deleted: 0x0040,
  labelAndPercent: 0x0800,
  percent: 0x1000,
  bubbleSize: 0x2000,
  label: 0x4000,
};
/** §2.4.76 DataLabExtContents', which hold over either. */
const EXTENDED = { seriesName: 0x01, category: 0x02, value: 0x04, percent: 0x08, bubbleSize: 0x10 };

/** §2.4.324 Text's dlp: where a label stands, but for 0, where its kind of chart has it, and 10, moved from there. */
const POSITIONS: Readonly<Record<number, ChartLabelPosition>> = {
  1: 'outEnd',
  2: 'inEnd',
  3: 'ctr',
  4: 'inBase',
  5: 't',
  6: 'b',
  7: 'l',
  8: 'r',
};

/** The labels of a series, or of one of its points, as its records say them. */
interface LabelRecords {
  readonly attached?: LabelNode;
  readonly text?: LabelNode;
}

/** What a chart's labels are read against. */
export interface LabelReader {
  /** What a Text, or absent one, is set in. */
  readonly styleOf: (text: LabelNode | undefined) => ChartTextStyle;
  /** A number format's code. */
  readonly formatCode: (id: number) => string | undefined;
  readonly seriesText: (data: Uint8Array) => string;
}

const u16 = (d: Uint8Array, at: number): number => (d[at] ?? 0) | ((d[at + 1] ?? 0) << 8);

const kidOf = (node: LabelNode | undefined, type: number): LabelNode | undefined =>
  node?.kids.find((n) => n.type === type);

/** What a label shows; a name is its series' in an area, which has no points to name. */
function shows(
  { attached, text }: LabelRecords,
  ofArea: boolean,
): Pick<
  ChartDataLabels,
  'separator' | 'showBubbleSize' | 'showCatName' | 'showPercent' | 'showSerName' | 'showVal'
> {
  const extended = kidOf(text, REC_DATALABEXTCONTENTS)?.data;
  if (extended && extended.length >= 14) {
    const has = (flag: number): boolean => (u16(extended, 12) & flag) !== 0;
    const separator = separatorOf(extended);
    return {
      showVal: has(EXTENDED.value),
      showCatName: has(EXTENDED.category),
      showSerName: has(EXTENDED.seriesName),
      showPercent: has(EXTENDED.percent),
      ...(has(EXTENDED.bubbleSize) ? { showBubbleSize: true } : {}),
      ...(separator ? { separator } : {}),
    };
  }
  const [flags, bit] = text
    ? ([u16(text.data, 24), TEXT] as const)
    : ([u16(attached?.data ?? new Uint8Array(), 0), ATTACHED] as const);
  const has = (flag: number): boolean => (flags & flag) !== 0;
  const named = has(bit.label) || has(bit.labelAndPercent);
  return {
    showVal: has(bit.value),
    showCatName: named && !ofArea,
    showSerName: (named && ofArea) || (!text && has(ATTACHED.seriesName)),
    showPercent: has(bit.percent) || has(bit.labelAndPercent),
    ...(has(bit.bubbleSize) ? { showBubbleSize: true } : {}),
  };
}

/** §2.4.76 DataLabExtContents' rgchSep, an XLUnicodeStringMin2: empty, the application's own. */
function separatorOf(d: Uint8Array): string {
  const isWide = ((d[16] ?? 0) & 1) !== 0;
  const size = isWide ? 2 : 1;
  const count = Math.min(u16(d, 14), Math.floor((d.length - 17) / size));
  const codes = Array.from({ length: Math.max(0, count) }, (_, i) =>
    isWide ? u16(d, 17 + 2 * i) : (d[17 + i] ?? 0),
  );
  return String.fromCharCode(...codes);
}

/** The words an author typed for a label. */
function typedIn(text: LabelNode | undefined, reader: LabelReader): string | undefined {
  if (!text || (u16(text.data, 24) & TEXT.autoText) !== 0) return undefined;
  const words = kidOf(text, REC_SERIESTEXT);
  return (words && reader.seriesText(words.data)) || undefined;
}

export const NO_LABELS: ChartDataLabels = {
  showVal: false,
  showCatName: false,
  showSerName: false,
  showPercent: false,
};

const isAnyShown = (l: ChartDataLabels): boolean =>
  [l.showVal, l.showCatName, l.showSerName, l.showPercent, l.showBubbleSize].includes(true);

/** What a label's records say of it, its place apart from where it was moved to. */
function labelsIn(records: LabelRecords, ofArea: boolean, reader: LabelReader): ChartDataLabels {
  const { text } = records;
  const shown = shows(records, ofArea);
  if (!isAnyShown(shown) || isGone(text)) return NO_LABELS;
  const link = kidOf(text, REC_AI)?.data;
  const format =
    link && (u16(link, 2) & UNLINKED_FORMAT) !== 0 ? reader.formatCode(u16(link, 4)) : undefined;
  const position = text && POSITIONS[u16(text.data, 28) & 0x0f];
  // §2.4.324 trot: up to 90, counter-clockwise; to 180, clockwise by what is over 90.
  const trot = text ? u16(text.data, 30) : 0;
  const angleDeg = trot <= 90 ? trot : trot <= 180 ? 90 - trot : 0;
  return {
    ...shown,
    ...(text && (u16(text.data, 24) & TEXT.key) !== 0 ? { showLegendKey: true } : {}),
    ...(format !== undefined ? { numberFormat: format } : {}),
    ...(position ? { position } : {}),
    ...(angleDeg !== 0 ? { angleDeg } : {}),
  };
}

/** Whether a chart has labels that show the key of its legend alone, which are not drawn. */
export const hasLoneKeys = (chart: ReadonlyArray<LabelNode>): boolean =>
  chart.some(
    (n) =>
      n.type === REC_TEXT &&
      n.kids.some((k) => k.type === REC_OBJECTLINK && u16(k.data, 0) === LINKED_TO_SERIES) &&
      (u16(n.data, 24) & (TEXT.key | TEXT.deleted)) === TEXT.key &&
      !isAnyShown(shows({ text: n }, false)),
  );

/** Whether a label's author deleted it. */
const isGone = (text: LabelNode | undefined): boolean =>
  text !== undefined && (u16(text.data, 24) & TEXT.deleted) !== 0;

/** The labels of a series and of its points; one says nothing that has none. */
export type SeriesLabels = Pick<
  ChartSeries,
  | 'dataLabels'
  | 'labelText'
  | 'pointDataLabels'
  | 'pointLabelPlacements'
  | 'pointLabels'
  | 'pointLabelText'
>;

/**
 * Reads the data labels of a chart's series. A point's hold over its series', and
 * those over its group's; a label's Text over the AttachedLabel among the formats
 * of what it is of.
 *
 * @param chart       The records of the chart.
 * @param seriesNodes Those of its series.
 * @param reader      What fonts, formats and texts they name.
 * @returns The labels of one series, of the group whose records are given, which may be of areas, and are plotted in that frame.
 */
export function seriesLabels(
  chart: ReadonlyArray<LabelNode>,
  seriesNodes: ReadonlyArray<ReadonlyArray<LabelNode>>,
  reader: LabelReader,
): (
  index: number,
  group: ReadonlyArray<LabelNode> | undefined,
  ofArea: boolean,
  frame: LabelFrame,
) => SeriesLabels {
  const found = new Map<number, Map<number, LabelRecords>>();
  const add = (series: number, point: number, records: LabelRecords): void => {
    const own = found.get(series) ?? new Map<number, LabelRecords>();
    own.set(point, { ...own.get(point), ...records });
    found.set(series, own);
  };
  for (const node of seriesNodes.flat()) {
    const attached = node.type === REC_DATAFORMAT ? kidOf(node, REC_ATTACHEDLABEL) : undefined;
    if (attached) add(u16(node.data, 2), u16(node.data, 0), { attached });
  }
  for (const text of chart) {
    const link = text.type === REC_TEXT ? kidOf(text, REC_OBJECTLINK)?.data : undefined;
    if (link && text.data.length >= 32 && u16(link, 0) === LINKED_TO_SERIES) {
      add(u16(link, 2), u16(link, 4), { text });
    }
  }
  return (index, group, ofArea, frame) => {
    const ofGroup = group?.find((n) => n.type === REC_DATAFORMAT);
    const byDefault = kidOf(ofGroup, REC_ATTACHEDLABEL);
    const own = new Map(found.get(index));
    const whole = own.get(WHOLE_SERIES) ?? (byDefault ? { attached: byDefault } : {});
    own.delete(WHOLE_SERIES);
    const all = labelsIn(whole, ofArea, reader);
    const allSet = JSON.stringify(reader.styleOf(whole.text));
    const { position: usual, ...inherited } = all;
    const pointDataLabels: Array<ChartDataLabels & { readonly idx: number }> = [];
    const pointLabels: Array<ChartPointLabel> = [];
    const pointLabelText: Array<ChartTextStyle & { readonly idx: number }> = [];
    const pointLabelPlacements: Array<NonNullable<ChartSeries['pointLabelPlacements']>[number]> =
      [];
    for (const [idx, records] of own) {
      const { text } = records;
      const words = typedIn(text, reader);
      const said = labelsIn(records, ofArea, reader);
      const { position, ...labels } = text || !isAnyShown(said) ? said : { ...inherited, ...said };
      if (text && isGone(text)) pointLabels.push({ idx, text: '' });
      else if (words !== undefined) pointLabels.push({ idx, text: words });
      else if (JSON.stringify(labels) !== JSON.stringify(inherited)) {
        pointDataLabels.push({ ...labels, idx });
      }
      if (!text) continue;
      const place = labelPlace(text, frame, idx);
      const stands = position === usual ? undefined : position;
      if (stands ?? place) {
        pointLabelPlacements.push({ idx, ...(stands ? { position: stands } : {}), ...place });
      }
      const style = reader.styleOf(text);
      if (JSON.stringify(style) !== allSet) pointLabelText.push({ ...style, idx });
    }
    const isAny = isAnyShown(all) || pointDataLabels.some(isAnyShown);
    return {
      ...(isAny ? { dataLabels: all } : {}),
      ...(whole.text ? { labelText: reader.styleOf(whole.text) } : {}),
      ...(pointDataLabels.length > 0 ? { pointDataLabels } : {}),
      ...(pointLabels.length > 0 ? { pointLabels } : {}),
      ...(pointLabelText.length > 0 ? { pointLabelText } : {}),
      ...(pointLabelPlacements.length > 0 ? { pointLabelPlacements } : {}),
    };
  };
}
