// What a metafile is the picture OF, and how it sets its words: its header's
// Frame and not what is drawn of it, the face it names, spaced as its records
// say, and at the pen where the alignment sends a text there.

import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { describe, expect, it } from 'vitest';

import type { BodyElement, PictureOutline } from '@/core/document-model';
import type { PictureText } from '@/core/metafile/picture';
import type { SubstituteKey } from '@/core/fonts/remote-fonts';
import { FontRegistry } from '@/core/font';
import { familyNamesInFlow } from '@/core/fonts/families';
import { scriptsInFlow } from '@/core/fonts/scripts';
import { ResourceStore, pt } from '@/core/ir';
import { readEmf } from '@/core/metafile/emf';
import { readWmf } from '@/core/metafile/wmf';
import { metafileItems } from '@/layout/page-doc';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { emitStyledPdf } from '@/pdf/styled-page-emitter';
import { writeSvg } from '@/svg/svg-writer';
import { Ream } from '@/core/converter/ream';
import { PdfDocument } from '@/pdf/writer';

const font = (name: string): FontRegistry =>
  FontRegistry.fromBytes({
    regular: new Uint8Array(readFileSync(resolve(__dirname, `fixtures/fonts/${name}.ttf`))),
  });

const i32 = (...values: Array<number>): Array<number> =>
  values.flatMap((v) => [v & 0xff, (v >> 8) & 0xff, (v >> 16) & 0xff, (v >> 24) & 0xff]);
const i16 = (...values: Array<number>): Array<number> =>
  values.flatMap((v) => [v & 0xff, (v >> 8) & 0xff]);
const utf16 = (s: string): Array<number> => i16(...Array.from(s, (c) => c.charCodeAt(0)));
const ascii = (s: string): Array<number> => Array.from(s, (c) => c.charCodeAt(0));
const zeros = (n: number): Array<number> => new Array<number>(n).fill(0);

const emr = (type: number, body: Array<number>): Array<number> => [
  ...i32(type, 8 + body.length),
  ...body,
];
const EOF_RECORD = emr(14, zeros(12));

interface Header {
  readonly bounds?: readonly [number, number, number, number];
  /** Hundredths of a millimetre. */
  readonly frame?: readonly [number, number, number, number];
  /** Pixels, then millimetres. */
  readonly device?: readonly [number, number, number, number];
  readonly micrometres?: readonly [number, number];
}

const emf = (header: Header, ...records: Array<Array<number>>): Uint8Array => {
  const size = header.micrometres ? 108 : 88;
  return new Uint8Array([
    ...i32(1, size, ...(header.bounds ?? [0, 0, 100, 50]), ...(header.frame ?? [0, 0, 0, 0])),
    ...ascii(' EMF'),
    ...zeros(28),
    ...i32(...(header.device ?? [0, 0, 0, 0])),
    ...(header.micrometres ? [...zeros(12), ...i32(...header.micrometres)] : []),
    ...records.flat(),
    ...EOF_RECORD,
  ]);
};

/** EMR_EXTCREATEFONTINDIRECTW and its selection: 20 units tall. */
const emfFont = (face: string): Array<number> => [
  ...emr(82, [...i32(1, -20, 0, 0, 0, 400), ...zeros(8), ...utf16(face.padEnd(32, '\0'))]),
  ...emr(37, i32(1)),
];
/** EMR_EXTTEXTOUTW at a point, with the distances its characters stand apart at. */
const emfText = (
  text: string,
  at: readonly [number, number],
  dx: ReadonlyArray<number> = [],
  options = 0,
): Array<number> => {
  const string = [...utf16(text), ...(text.length % 2 === 1 ? [0, 0] : [])];
  return emr(84, [
    ...zeros(16),
    ...i32(1, 0, 0),
    ...i32(...at, text.length, 76, options),
    ...zeros(16),
    ...i32(dx.length > 0 ? 76 + string.length : 0),
    ...string,
    ...i32(...dx),
  ]);
};

const meta = (fn: number, params: Array<number>): Array<number> => [
  ...i32(3 + params.length / 2),
  ...i16(fn),
  ...params,
];
const wmf = (...records: Array<Array<number>>): Uint8Array =>
  new Uint8Array([
    ...[0xd7, 0xcd, 0xc6, 0x9a],
    ...i16(0, 0, 0, 100, 50, 1440, 0, 0, 0),
    ...i16(1, 9, 0x300, 0, 0, 0, 0, 0, 0),
    ...records.flat(),
    ...meta(0, []),
  ]);
/** META_EXTTEXTOUT at (0, 0). */
const wmfText = (text: string, dx: ReadonlyArray<number>): Array<number> =>
  meta(0x0a32, [
    ...i16(0, 0, text.length, 0),
    ...ascii(text),
    ...(text.length % 2 === 1 ? [0] : []),
    ...i16(...dx),
  ]);

const textsOf = (prims: ReadonlyArray<{ readonly kind: string }>): Array<PictureText> =>
  prims.filter((p): p is PictureText => p.kind === 'text');

const EMPTY_STYLES = {
  defaultRunProperties: {},
  defaultParagraphProperties: {},
  styles: new Map(),
};

describe('the box a metafile fills', () => {
  // 1000 pixels are 250mm of the device: four to a millimetre.
  const device = [1000, 1000, 250, 250] as const;

  it('is its Frame, not the bounds of what is drawn (MS-EMF §2.2.9)', () => {
    const pic = readEmf(emf({ bounds: [30, 0, 70, 40], frame: [0, 0, 2500, 1000], device }));
    expect([pic.left, pic.top, pic.width, pic.height]).toEqual([0, 0, 100, 40]);
  });

  it('is counted by the micrometres where the header has them (§2.2.11)', () => {
    const pic = readEmf(
      emf({ frame: [0, 0, 2500, 1000], device, micrometres: [250_400, 249_600] }),
    );
    expect(pic.width).toBeCloseTo((25 * 1000) / 250.4, 6);
    expect(pic.height).toBeCloseTo((10 * 1000) / 249.6, 6);
  });

  it('is the bounds where the header has no frame, or no size of the device', () => {
    for (const header of [{ device }, { frame: [0, 0, 2500, 1000] as const }]) {
      const pic = readEmf(emf({ bounds: [30, 0, 70, 40], ...header }));
      expect([pic.left, pic.top, pic.width, pic.height]).toEqual([30, 0, 40, 40]);
    }
  });
});

describe('how a metafile spaces its words', () => {
  it('reads the distances an EMF states, one or a pair to a character', () => {
    const pic = readEmf(
      emf(
        {},
        emfFont('Arial'),
        emfText('abc', [0, 0], [10, 12, 9]),
        emfText('abc', [0, 20], [10, 1, 12, 1, 9, 1], 0x2000),
        emfText('abc', [0, 40]),
      ),
    );
    expect(textsOf(pic.prims).map((t) => t.runLu)).toEqual([
      { lastAt: 22, advance: 31 },
      { lastAt: 22, advance: 31 },
      undefined,
    ]);
  });

  it('reads those a WMF writes after its string, filled up to a word', () => {
    const pic = readWmf(
      wmf(wmfText('abc', [10, 12, 9]), wmfText('ab', [10, 12]), wmfText('ab', [])),
    );
    expect(textsOf(pic.prims).map((t) => t.runLu)).toEqual([
      { lastAt: 22, advance: 31 },
      { lastAt: 10, advance: 22 },
      undefined,
    ]);
  });

  it('sets a text at the pen, and carries the pen along, where the alignment says so', () => {
    // TA_UPDATECP with TA_BASELINE. A formula of MathType names (0, 0) in
    // every record: tdf169088.pptx's was one heap of letters in the corner.
    const wmfPic = readWmf(
      wmf(
        meta(0x012e, i16(25)),
        meta(0x0214, i16(30, 5)),
        wmfText('qx', [7, 20]),
        wmfText('y', [9]),
        meta(0x012e, i16(24)),
        wmfText('z', [9]),
      ),
    );
    expect(textsOf(wmfPic.prims).map((t) => [t.text, t.x, t.y])).toEqual([
      ['qx', 5, 30],
      ['y', 32, 30],
      ['z', 0, 0],
    ]);
    const emfPic = readEmf(
      emf(
        {},
        emfFont('Arial'),
        emr(22, i32(25)),
        emr(27, i32(5, 30)),
        emfText('qx', [0, 0], [7, 20]),
        emfText('y', [0, 0], [9]),
      ),
    );
    expect(textsOf(emfPic.prims).map((t) => [t.text, t.x, t.y])).toEqual([
      ['qx', 5, 30],
      ['y', 32, 30],
    ]);
  });
});

describe('a metafile on the page', () => {
  const roboto = font('Roboto-Regular');
  const layout = (
    body: (resource: ReturnType<ResourceStore['put']>) => BodyElement,
    bytes: Uint8Array,
  ) => {
    const resources = new ResourceStore();
    const resource = resources.put(bytes);
    return layoutStyledDocument([body(resource)], {
      registry: roboto,
      registriesByFamily: new Map<SubstituteKey, FontRegistry>([
        ['arimo', roboto],
        ['tinos', font('Arimo-Regular')],
        ['sc', font('NotoSansSC-subset')],
      ]),
      resources,
      styles: EMPTY_STYLES,
    });
  };
  const block =
    (outline?: PictureOutline, heightPt = 100) =>
    (resource: ReturnType<ResourceStore['put']>): BodyElement => ({
      kind: 'image',
      image: {
        resource,
        width: pt(200),
        height: pt(heightPt),
        paragraphProperties: {},
        ...(outline ? { outline } : {}),
      },
    });
  const inline = (resource: ReturnType<ResourceStore['put']>): BodyElement => ({
    kind: 'paragraph',
    paragraph: {
      properties: {},
      runs: [
        { text: '', properties: {}, inlineImage: { resource, width: pt(200), height: pt(100) } },
      ],
    },
  });
  const words = (laid: ReturnType<typeof layoutStyledDocument>) =>
    laid.pages[0]!.commands.flatMap((c) =>
      c.type === 'line' ? c.line.tokens.flatMap((t) => (t.kind === 'text' ? [t] : [])) : [],
    );

  it('begins a text’s last character where the record has it, whatever the filler after it', () => {
    // Drawn twice the size: 100 units of the picture are 200pt.
    const dx = [15, 15, 15, 400];
    const bytes = emf({}, emfFont('Arial'), emfText('nnnn', [0, 0], dx));
    const [token] = words(layout(block(), bytes));
    const each = token!.font.measure.textWidthPt('n', token!.fontSizePt);
    expect(token!.fontSizePt).toBe(40);
    expect(3 * (each + token!.resolvedRun.letterSpacingPt!)).toBeCloseTo(90, 6);
  });

  it('sets a text in the face the metafile names, and asks for that family', () => {
    const bytes = emf({}, emfFont('Times New Roman'), emfText('serif', [0, 0]));
    const [token] = words(layout(block(), bytes));
    expect(token!.font.parsed.postScriptName).toBe('Arimo-Regular');
    const resources = new ResourceStore();
    const body = [block()(resources.put(bytes))];
    expect(
      familyNamesInFlow({
        kind: 'flow',
        sourceFormat: 'docx',
        body,
        styles: EMPTY_STYLES,
        resources,
      } as never),
    ).toContain('Times New Roman');
  });

  it('widens the letters with a picture drawn wider than it is, and those of a turned text across it', () => {
    // 100 × 50 units into 200 × 100pt is even; into 200 × 50pt twice as wide as tall.
    const drawn = (turned: number) => {
      const bytes = emf(
        {},
        [
          ...emr(82, [
            ...i32(1, -20, 0, turned, 0, 400),
            ...zeros(8),
            ...utf16('Arial'.padEnd(32, '\0')),
          ]),
          ...emr(37, i32(1)),
        ],
        emfText('nn', [50, 25]),
      );
      return words(layout(block(undefined, 50), bytes))[0]!;
    };
    const flat = drawn(0);
    expect([flat.fontSizePt, flat.resolvedRun.widthScale]).toEqual([20, 2]);
    expect(flat.widthPt).toBeCloseTo(2 * flat.font.measure.textWidthPt('nn', 20), 6);
    const upright = drawn(900);
    expect(upright.fontSizePt).toBeCloseTo(40, 6);
    expect(upright.resolvedRun.widthScale).toBeCloseTo(0.5, 6);
  });

  it('asks for the script face its words need', () => {
    const resources = new ResourceStore();
    resources.put(emf({}, emfFont('SimSun'), emfText('中文', [0, 0])));
    const flow = { kind: 'flow', sourceFormat: 'docx', body: [], styles: EMPTY_STYLES, resources };
    expect([...scriptsInFlow(flow as never).scripts]).toEqual(['sc']);
  });

  it('draws the picture’s own line round it, over what it draws', () => {
    const bytes = emf({}, emr(43, i32(0, 0, 50, 50)));
    const shapes = layout(
      block({ colorHex: 'FF0000', widthPt: pt(1.25) }),
      bytes,
    ).pages[0]!.commands.flatMap((c) => (c.type === 'shape' ? [c.shape] : []));
    expect(shapes).toHaveLength(2);
    expect(shapes[1]!.stroke).toEqual({ colorHex: 'FF0000', widthPt: 1.25 });
    expect(shapes[1]!.fillColorHex).toBeUndefined();
  });

  it('draws every face of an inline one’s words, not only the first', () => {
    const laid = layout(inline, emf({}, emfFont('Arial'), emfText('ab中文', [0, 0])));
    const pdf = Ream.parse(emitStyledPdf(laid, {}, new PdfDocument())).flow;
    const read = pdf.body.flatMap((e) =>
      e.kind === 'paragraph' ? e.paragraph.runs.map((r) => r.text) : [],
    );
    expect(read.join('')).toBe('ab中文');
    expect(new TextDecoder().decode(writeSvg(laid).bytes)).toContain('>ab中文</text>');
  });

  it('draws an inline one in the metafile’s own order', () => {
    const items = metafileItems({
      shapes: [{ seq: 1, paths: [] }, { paths: [] }],
      texts: [
        { seq: 0, line: {} as never, x: 0, y: 0 },
        { seq: 3, line: {} as never, x: 0, y: 0 },
      ],
      images: [{ seq: 2, resourceName: 'Im1', x: 0, y: 0, width: 1, height: 1 }],
    });
    expect(items.map((item) => Object.keys(item)[0])).toEqual([
      'text',
      'shape',
      'image',
      'text',
      'shape',
    ]);
  });
});
