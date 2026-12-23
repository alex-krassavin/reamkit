import { readFileSync } from 'node:fs';

import { unzlibSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import type {
  MetaPicture,
  PictureImage,
  PicturePath,
  PicturePrim,
  PictureText,
} from '@/core/metafile/picture';
import { FontRegistry } from '@/core/font';
import { ResourceStore, pt } from '@/core/ir';
import { paintPlan } from '@/layout/page-doc';
import { layoutStyledDocument } from '@/layout/styled-layout';
import { isEmf, readEmf } from '@/core/metafile/emf';
import { readDib } from '@/core/metafile/dib';
import { primBounds } from '@/core/metafile/picture';
import { isWmf, readWmf } from '@/core/metafile/wmf';

// A metafile is a list of records over a device context, so the tests build the
// records by hand: a header, the state, the drawing, an end.

class Bytes {
  private readonly parts: Array<Uint8Array> = [];
  u16(v: number): this {
    const b = new Uint8Array(2);
    new DataView(b.buffer).setUint16(0, v, true);
    this.parts.push(b);
    return this;
  }
  i16(v: number): this {
    const b = new Uint8Array(2);
    new DataView(b.buffer).setInt16(0, v, true);
    this.parts.push(b);
    return this;
  }
  u32(v: number): this {
    const b = new Uint8Array(4);
    new DataView(b.buffer).setUint32(0, v >>> 0, true);
    this.parts.push(b);
    return this;
  }
  i32(v: number): this {
    const b = new Uint8Array(4);
    new DataView(b.buffer).setInt32(0, v, true);
    this.parts.push(b);
    return this;
  }
  f32(v: number): this {
    const b = new Uint8Array(4);
    new DataView(b.buffer).setFloat32(0, v, true);
    this.parts.push(b);
    return this;
  }
  ascii(s: string, pad = 0): this {
    const b = new Uint8Array(Math.max(pad, s.length));
    for (let i = 0; i < s.length; i++) b[i] = s.charCodeAt(i);
    this.parts.push(b);
    return this;
  }
  utf16(s: string, padUnits = 0): this {
    const n = Math.max(padUnits, s.length);
    const b = new Uint8Array(n * 2);
    const v = new DataView(b.buffer);
    for (let i = 0; i < s.length; i++) v.setUint16(i * 2, s.charCodeAt(i), true);
    this.parts.push(b);
    return this;
  }
  zeros(n: number): this {
    this.parts.push(new Uint8Array(n));
    return this;
  }
  build(): Uint8Array {
    const total = this.parts.reduce((n, p) => n + p.length, 0);
    const out = new Uint8Array(total);
    let at = 0;
    for (const p of this.parts) {
      out.set(p, at);
      at += p.length;
    }
    return out;
  }
}

/** An EMF record: type, its own size, then the body. */
const emr = (type: number, body: Uint8Array): Uint8Array =>
  concat(
    new Bytes()
      .u32(type)
      .u32(8 + body.length)
      .build(),
    body,
  );

function concat(...parts: Array<Uint8Array>): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of parts) {
    out.set(p, at);
    at += p.length;
  }
  return out;
}

/** An EMF header over the given bounds, followed by `records` and an EOF. */
function emf(
  bounds: { l: number; t: number; r: number; b: number },
  records: Array<Uint8Array>,
): Uint8Array {
  const header = concat(
    new Bytes()
      .u32(1) // EMR_HEADER
      .u32(88)
      .i32(bounds.l)
      .i32(bounds.t)
      .i32(bounds.r)
      .i32(bounds.b)
      .zeros(16) // rclFrame
      .ascii(' EMF') // dSignature at offset 40
      .u32(0x10000)
      .u32(0) // nBytes, filled by nobody: the reader walks records
      .zeros(88 - 52)
      .build(),
  );
  return concat(header, ...records, emr(14, new Bytes().zeros(12).build()));
}

const rect = (l: number, t: number, r: number, b: number) =>
  emr(43, new Bytes().i32(l).i32(t).i32(r).i32(b).build());
const createBrush = (ih: number, colorBgr: number) =>
  emr(39, new Bytes().u32(ih).u32(0).u32(colorBgr).u32(0).build());
const createPen = (ih: number, style: number, width: number, colorBgr: number) =>
  emr(38, new Bytes().u32(ih).u32(style).i32(width).i32(0).u32(colorBgr).build());
const select = (ih: number) => emr(37, new Bytes().u32(ih).build());
// §2.3.5.13/.4/.2 — a box and the two points naming the rays the arc runs between.
const wedge = (
  type: 45 | 46 | 47,
  box: readonly [number, number, number, number],
  from: readonly [number, number],
  to: readonly [number, number],
) =>
  emr(
    type,
    new Bytes()
      .i32(box[0])
      .i32(box[1])
      .i32(box[2])
      .i32(box[3])
      .i32(from[0])
      .i32(from[1])
      .i32(to[0])
      .i32(to[1])
      .build(),
  );

const paths = (prims: MetaPicture['prims']): Array<PicturePath> =>
  prims.filter((p): p is PicturePath => p.kind === 'path');
const texts = (prims: MetaPicture['prims']): Array<PictureText> =>
  prims.filter((p): p is PictureText => p.kind === 'text');

describe('EMF (MS-EMF)', () => {
  it('knows an enhanced metafile by its header', () => {
    expect(isEmf(emf({ l: 0, t: 0, r: 10, b: 10 }, []))).toBe(true);
    expect(isEmf(new Uint8Array(64))).toBe(false);
  });

  it('reads the bounds as the picture’s box', () => {
    const pic = readEmf(emf({ l: 5, t: 7, r: 105, b: 57 }, []));
    expect([pic.left, pic.top, pic.width, pic.height]).toEqual([5, 7, 100, 50]);
  });

  it('draws the wedge a pie record asks for, closed through the centre', () => {
    // §2.3.5.13 EMR_PIE — 37625.ppt's exploded pie chart is four of these and
    // nothing else, and unread the slide had four labels pointing at empty
    // space. The box is 0,0..100,100, so the centre is (50, 50); the rays are
    // due east and due south, and GDI turns ANTICLOCKWISE on the page, so the
    // wedge drawn is the three quarters the long way round.
    const pic = readEmf(
      emf({ l: 0, t: 0, r: 100, b: 100 }, [
        createBrush(1, 0x00ff00),
        select(1),
        wedge(47, [0, 0, 100, 100], [100, 50], [50, 100]),
      ]),
    );
    const [p] = paths(pic.prims);
    expect(p?.fillColorHex).toBe('00FF00');
    const segs = p!.paths[0]!.segments;
    // It opens at the centre, runs out to the first ray, curves round and closes.
    expect(segs[0]).toEqual({ op: 'move', x: 50, y: 50 });
    expect(segs[1]).toEqual({ op: 'line', x: 100, y: 50 });
    expect(segs[segs.length - 1]).toEqual({ op: 'close' });
    // Three quarters of a turn is three cubics, none spanning more than one.
    expect(segs.filter((sg) => sg.op === 'cubic')).toHaveLength(3);
    // …and it ends on the second ray, due south of the centre.
    const last = segs[segs.length - 2] as { x: number; y: number };
    expect(last.x).toBeCloseTo(50, 3);
    expect(last.y).toBeCloseTo(100, 3);
  });

  it('closes a chord across its arc, and leaves an arc open', () => {
    const box = [0, 0, 100, 100] as const;
    const chord = readEmf(
      emf({ l: 0, t: 0, r: 100, b: 100 }, [
        createBrush(1, 0x00ff00),
        select(1),
        wedge(46, box, [100, 50], [50, 100]),
      ]),
    );
    const cs = paths(chord.prims)[0]!.paths[0]!.segments;
    // No centre: a chord starts ON the arc and closes straight back across it.
    expect(cs[0]).toEqual({ op: 'move', x: 100, y: 50 });
    expect(cs[cs.length - 1]).toEqual({ op: 'close' });
    // An arc is a line, not a shape: it is stroked and never filled.
    const arc = readEmf(
      emf({ l: 0, t: 0, r: 100, b: 100 }, [
        createBrush(1, 0x00ff00),
        select(1),
        createPen(2, 0, 1, 0x000000),
        select(2),
        wedge(45, box, [100, 50], [50, 100]),
      ]),
    );
    const a = paths(arc.prims)[0]!;
    expect(a.fillColorHex).toBeUndefined();
    expect(a.paths[0]!.segments.some((sg) => sg.op === 'close')).toBe(false);
  });

  it('fills a rectangle with the selected brush', () => {
    // COLORREF is 0x00bbggrr: 0x0000FF is pure red.
    const pic = readEmf(
      emf({ l: 0, t: 0, r: 100, b: 100 }, [
        createBrush(1, 0x0000ff),
        select(1),
        rect(10, 20, 30, 40),
      ]),
    );
    const [p] = paths(pic.prims);
    expect(p?.fillColorHex).toBe('FF0000');
    expect(p?.paths[0]!.segments).toEqual([
      { op: 'move', x: 10, y: 20 },
      { op: 'line', x: 30, y: 20 },
      { op: 'line', x: 30, y: 40 },
      { op: 'line', x: 10, y: 40 },
      { op: 'close' },
    ]);
  });

  it('draws no outline through a NULL pen (§2.1.25 PS_NULL)', () => {
    const withPen = readEmf(
      emf({ l: 0, t: 0, r: 100, b: 100 }, [createPen(1, 0, 2, 0), select(1), rect(0, 0, 10, 10)]),
    );
    expect(paths(withPen.prims)[0]?.stroke?.widthPt).toBe(2);
    const none = readEmf(
      emf({ l: 0, t: 0, r: 100, b: 100 }, [createPen(1, 5, 2, 0), select(1), rect(0, 0, 10, 10)]),
    );
    expect(paths(none.prims)[0]?.stroke).toBeUndefined();
  });

  it('maps logical units through the window and viewport (§2.3.11)', () => {
    // A 100-unit window shown in a 200-unit viewport doubles every coordinate.
    const pic = readEmf(
      emf({ l: 0, t: 0, r: 200, b: 200 }, [
        emr(9, new Bytes().i32(100).i32(100).build()), // SETWINDOWEXTEX
        emr(11, new Bytes().i32(200).i32(200).build()), // SETVIEWPORTEXTEX
        createBrush(1, 0),
        select(1),
        rect(10, 10, 20, 20),
      ]),
    );
    const seg = paths(pic.prims)[0]!.paths[0]!.segments[0]!;
    expect(seg).toEqual({ op: 'move', x: 20, y: 20 });
  });

  it('restores the state a SAVEDC put away', () => {
    const pic = readEmf(
      emf({ l: 0, t: 0, r: 100, b: 100 }, [
        createBrush(1, 0x0000ff),
        select(1),
        emr(33, new Uint8Array()), // SAVEDC
        createBrush(2, 0x00ff00),
        select(2),
        emr(34, new Bytes().i32(-1).build()), // RESTOREDC
        rect(0, 0, 10, 10),
      ]),
    );
    expect(paths(pic.prims)[0]?.fillColorHex).toBe('FF0000');
  });

  it('reads the text a EMR_EXTTEXTOUTW places, with its font and colour', () => {
    // The string offset is measured from the START of the record: the record's
    // own fields are 76 bytes before it.
    const body = new Bytes()
      .zeros(16) // rclBounds
      .u32(1) // iGraphicsMode
      .f32(1)
      .f32(1)
      .i32(30) // ptlReference.x
      .i32(40) // …y
      .u32(2) // nChars
      .u32(76) // offString, from the record start
      .u32(0)
      .zeros(16) // rcl
      .u32(0) // offDx
      .utf16('hi')
      .build();
    const font = new Bytes()
      .u32(1) // ihFont
      .i32(-24) // lfHeight
      .i32(0)
      .i32(0) // lfEscapement
      .i32(0)
      .i32(700) // lfWeight — bold
      .zeros(8)
      .utf16('Arial', 32)
      .build();
    const pic = readEmf(
      emf({ l: 0, t: 0, r: 100, b: 100 }, [
        emr(82, font),
        select(1),
        emr(24, new Bytes().u32(0x0000ff).build()), // SETTEXTCOLOR — red
        emr(84, body),
      ]),
    );
    const [t] = texts(pic.prims);
    expect(t?.text).toBe('hi');
    expect([t?.x, t?.y]).toEqual([30, 40]);
    expect(t?.colorHex).toBe('FF0000');
    expect(t?.sizeLu).toBe(24);
    expect(t?.bold).toBe(true);
    expect(t?.fontFamily).toBe('Arial');
  });

  it('names what it could not draw instead of drawing it wrong', () => {
    // A blit WITH a source bitmap: 100 bytes of BITMAPINFO it cannot decode.
    const blit = new Bytes()
      .zeros(16)
      .i32(0)
      .i32(0)
      .i32(10)
      .i32(10) // dest x, y, w, h
      .u32(0x00cc0020) // SRCCOPY
      .zeros(44)
      .u32(100) // cbBmiSrc, at offset 88
      .zeros(8)
      .build();
    expect(readEmf(emf({ l: 0, t: 0, r: 10, b: 10 }, [emr(76, blit)])).skipped).toContain('bitmap');
  });
});

// A WMF record: its size in WORDS (itself included), then the function.
const meta = (fn: number, params: Uint8Array): Uint8Array =>
  concat(
    new Bytes()
      .u32(3 + params.length / 2)
      .u16(fn)
      .build(),
    params,
  );

function wmf(records: Array<Uint8Array>, placeableBox?: [number, number, number, number]) {
  const head = placeableBox
    ? new Bytes()
        .u32(0x9ac6cdd7)
        .u16(0)
        .i16(placeableBox[0])
        .i16(placeableBox[1])
        .i16(placeableBox[2])
        .i16(placeableBox[3])
        .u16(1440)
        .u32(0)
        .u16(0)
        .build()
    : new Uint8Array();
  const header = new Bytes()
    .u16(1) // type: memory metafile
    .u16(9) // header size in words
    .u16(0x0300)
    .u32(0)
    .u16(0)
    .u32(0)
    .u16(0)
    .build();
  return concat(head, header, ...records, meta(0x0000, new Uint8Array()));
}

describe('WMF (MS-WMF)', () => {
  it('counts an object it does not model into the handle table', () => {
    // §2.3.4 — a handle is an INDEX into the object table, and a palette takes a
    // slot like anything else. Passed over silently, every object created after
    // it landed one slot low: 23884's chart selects its coloured pens by handle
    // and drew all 736 of its contour lines in the black pen they had displaced.
    const line = new Bytes().i16(30).i16(90).build(); // LINETO y, x
    const palette = new Bytes().u16(0x0300).u16(1).u32(0x00ff0000).build();
    const bytes = wmf(
      [
        meta(0x00f7, palette), // CREATEPALETTE — handle 0
        meta(0x02fa, new Bytes().u16(0).i16(3).i16(0).u32(0x0000ff).build()), // red pen → 1
        meta(0x012d, new Bytes().u16(1).build()), // SELECTOBJECT 1
        meta(0x0214, new Bytes().i16(10).i16(10).build()), // MOVETO
        meta(0x0213, line),
      ],
      [0, 0, 100, 50],
    );
    const drawn = readWmf(bytes).prims.filter((pr): pr is PicturePath => pr.kind === 'path');
    expect(drawn.map((pr) => pr.stroke?.colorHex)).toEqual(['FF0000']);
  });

  it('re-expresses what follows a moved window origin in the first frame', () => {
    // §2.3.5.31 — SETWINDOWORG moves the frame the records AFTER it are drawn
    // in, and a metafile may move it many times. The picture's box can describe
    // only one frame; kept as the LAST origin, 41246-2's coloured bands were
    // laid out against an origin set long after they were drawn and came off
    // the slide's left edge.
    const box = (l: number, t: number, r: number, b: number) =>
      new Bytes().i16(b).i16(r).i16(t).i16(l).build();
    const pic = readWmf(
      wmf([
        meta(0x020c, new Bytes().i16(100).i16(200).build()), // SETWINDOWEXT y,x
        meta(0x020b, new Bytes().i16(0).i16(0).build()), // SETWINDOWORG (0,0)
        meta(0x02fc, new Bytes().u16(0).u32(0x0000ff).u16(0).build()), // red brush
        meta(0x012d, new Bytes().u16(0).build()),
        meta(0x041b, box(10, 10, 20, 20)),
        meta(0x020b, new Bytes().i16(-50).i16(-50).build()), // origin moves to (-50,-50)
        meta(0x041b, box(10, 10, 20, 20)), // …so this one is 50 further along
      ]),
    );
    const boxes = pic.prims
      .filter((pr): pr is PicturePath => pr.kind === 'path')
      .map((pr) => pr.paths[0]!.segments[0]!)
      .map((sg) => ('x' in sg ? [sg.x, sg.y] : []));
    expect(boxes).toEqual([
      [10, 10],
      [60, 60],
    ]);
  });

  // Records of the cases below, in the order a file states their numbers in.
  const words = (...n: Array<number>): Uint8Array =>
    n.reduce((b, value) => b.i16(value), new Bytes()).build();
  const ORG = (x: number, y: number) => meta(0x020b, words(y, x));
  const EXT = (cx: number, cy: number) => meta(0x020c, words(cy, cx));
  const CLIP = (l: number, t: number, r: number, b: number) => meta(0x0416, words(b, r, t, l));
  const RECT = (l: number, t: number, r: number, b: number) => meta(0x041b, words(b, r, t, l));
  const SAVE = meta(0x001e, words());
  const RESTORE = meta(0x0127, words(-1));
  const wordAt = (x: number, y: number, text: string) =>
    meta(
      0x0a32,
      concat(
        words(y, x, text.length, 0),
        new TextEncoder().encode(text.padEnd((text.length + 1) & ~1, ' ')),
      ),
    );
  const boxOf = (prim: PicturePrim): Array<number> => {
    const b = primBounds(prim);
    return [b.left, b.top, b.right, b.bottom].map((n) => Math.round(n * 100) / 100);
  };
  const wordsOf = (pic: MetaPicture): Array<string> =>
    pic.prims.flatMap((pr) => (pr.kind === 'text' ? [pr.text] : []));

  it('keeps a clip where it is on the page when the window moves on', () => {
    // 41246-2.ppt's third slide clips to a coloured band and then states an
    // origin for each line of words in it; three of the four bands were empty.
    const pic = readWmf(
      wmf([
        ORG(0, 0),
        EXT(1000, 1000),
        CLIP(100, 500, 900, 700),
        ORG(-100, -500),
        wordAt(20, 50, 'in the band'),
        wordAt(20, 550, 'under it'),
      ]),
    );
    expect(wordsOf(pic)).toEqual(['in the band']);
  });

  it('lifts a clip when no region is selected in its place', () => {
    // GeomLec1.pptx cuts to an empty rectangle and lifts the cut before each of
    // its labels, and all of its figure but one arc was gone.
    const pic = readWmf(
      wmf([
        ORG(0, 0),
        EXT(100, 100),
        CLIP(0, 0, 0, 0),
        wordAt(20, 50, 'hidden'),
        meta(0x012c, words(0)), // SELECTCLIPREGION of none
        wordAt(20, 50, 'shown'),
      ]),
    );
    expect(wordsOf(pic)).toEqual(['shown']);
  });

  it('draws the pictures inside a picture each in its own share of it', () => {
    // 37625.ppt's sixteenth slide: two charts, each with a window of its own in
    // a viewport scaled to a half, and the old window put back after each. The
    // second one's origin is a whole window to the left, which puts it beside
    // the first.
    const pic = readWmf(
      wmf([
        ORG(492, 1248),
        EXT(4000, 2000),
        SAVE,
        meta(0x0412, words(2000, 1000, 4000, 2000)), // SCALEVIEWPORTEXT, a half each way
        ORG(0, 0),
        EXT(400, 200),
        RECT(100, 50, 200, 100),
        RESTORE,
        SAVE,
        meta(0x0412, words(1, 1, 4000, 2000)), // …and a half of the width alone
        ORG(-200, 0),
        EXT(200, 200),
        meta(0x02fb, concat(words(-20, 0, 0, 0, 400), new Uint8Array(8 + 32))),
        meta(0x012d, words(0)),
        RECT(100, 50, 200, 100),
        wordAt(100, 50, 'Delhi'),
        RESTORE,
      ]),
    );
    // Told in the first chart's units, of which the picture is 800 by 400.
    expect([pic.left, pic.top, pic.width, pic.height]).toEqual([0, 0, 800, 400]);
    expect(boxOf(pic.prims[0]!)).toEqual([100, 50, 200, 100]);
    expect(boxOf(pic.prims[1]!)).toEqual([600, 100, 800, 200]);
    const text = pic.prims[2]!;
    expect(text).toMatchObject({ kind: 'text', x: 600, y: 100, sizeLu: 40 });
  });

  it('takes the window things were drawn through for the box, not the last one', () => {
    // 15556.xls states its window after a SAVEDC and restores at its end.
    const pic = readWmf(wmf([SAVE, ORG(0, 5), EXT(200, 100), RECT(10, 10, 20, 20), RESTORE]));
    expect([pic.left, pic.top, pic.width, pic.height]).toEqual([0, 5, 200, 100]);
    // …and a placeable header's box is in a unit of its own (fdo74792.docx).
    const placed = readWmf(wmf([ORG(0, 0), EXT(1600, 550), RECT(1, 1, 9, 9)], [-90, -28, 86, 32]));
    expect([placed.left, placed.top, placed.width, placed.height]).toEqual([0, 0, 1600, 550]);
  });

  it('draws a pie, a chord and an arc', () => {
    // From the ray to the right to the ray straight up, anticlockwise: a quarter.
    const arc = (fn: number) => meta(fn, words(0, 50, 50, 100, 100, 100, 0, 0));
    const pic = readWmf(
      wmf([
        EXT(100, 100),
        meta(0x02fc, new Bytes().u16(0).u32(0x0000ff).u16(0).build()),
        meta(0x012d, words(0)),
        arc(0x081a),
        arc(0x0830),
        arc(0x0817),
      ]),
    );
    const drawn = pic.prims.filter((pr): pr is PicturePath => pr.kind === 'path');
    expect(drawn.map((pr) => pr.paths[0]!.segments.map((sg) => sg.op).join(' '))).toEqual([
      'move line cubic close',
      'move cubic close',
      'move cubic',
    ]);
    expect(drawn.map((pr) => pr.fillColorHex)).toEqual(['FF0000', 'FF0000', undefined]);
    expect(boxOf(drawn[1]!)).toEqual([50, 0, 100, 50]);
  });

  it('knows a metafile placeable or bare', () => {
    expect(isWmf(wmf([], [0, 0, 100, 50]))).toBe(true);
    expect(isWmf(wmf([]))).toBe(true);
    expect(isWmf(new Uint8Array(32))).toBe(false);
  });

  it('takes its box from the placeable header', () => {
    const pic = readWmf(wmf([], [10, 20, 110, 70]));
    expect([pic.left, pic.top, pic.width, pic.height]).toEqual([10, 20, 100, 50]);
  });

  it('…and from the window it sets when there is no placeable header', () => {
    const pic = readWmf(
      wmf([
        meta(0x020b, new Bytes().i16(5).i16(3).build()), // SETWINDOWORG: y, x
        meta(0x020c, new Bytes().i16(40).i16(80).build()), // SETWINDOWEXT: cy, cx
      ]),
    );
    expect([pic.left, pic.top, pic.width, pic.height]).toEqual([3, 5, 80, 40]);
  });

  it('turns a window whose extent is NEGATIVE the right way up', () => {
    // §2.3.5.30 — a negative extent inverts that axis: the origin then names
    // the far corner and logical y grows UPWARD. 38256.ppt's clipart sets the
    // origin at (-1031, 945) with an extent of (2000, -1838), so its top edge
    // is at -893. Read as a top, the drawing was laid out a full height above
    // its box and hung off the top of the slide.
    const box = (l: number, t: number, r: number, b: number) =>
      new Bytes().i16(b).i16(r).i16(t).i16(l).build();
    const pic = readWmf(
      wmf([
        meta(0x020b, new Bytes().i16(100).i16(0).build()), // SETWINDOWORG y=100, x=0
        meta(0x020c, new Bytes().i16(-100).i16(80).build()), // SETWINDOWEXT cy=-100, cx=80
        meta(0x02fc, new Bytes().u16(0).u32(0x0000ff).u16(0).build()), // red brush
        meta(0x012d, new Bytes().u16(0).build()),
        meta(0x041b, box(10, 90, 20, 80)), // near the origin, i.e. near the BOTTOM
      ]),
    );
    // The box spans y 0…100, and its stated corner is the top one.
    expect([pic.left, pic.top, pic.width, pic.height]).toEqual([0, 0, 80, 100]);
    // …and the rectangle, drawn at y 80…90 in a frame that grows upward, comes
    // back as y 10…20 down from that top.
    const ys = pic.prims
      .filter((pr): pr is PicturePath => pr.kind === 'path')
      .flatMap((pr) => pr.paths[0]!.segments.flatMap((sg) => ('y' in sg ? [sg.y] : [])));
    expect([Math.min(...ys), Math.max(...ys)]).toEqual([10, 20]);
  });

  it('fills the rectangle a PATBLT names with the current brush', () => {
    // The record most used in the corpus: a bar, a rule or a panel.
    const pic = readWmf(
      wmf(
        [
          meta(0x02fc, new Bytes().u16(0).u32(0x0000ff).u16(0).build()), // CREATEBRUSHINDIRECT
          meta(0x012d, new Bytes().u16(0).build()), // SELECTOBJECT 0
          meta(
            0x061d,
            new Bytes().u32(0x00f00021).i16(4).i16(30).i16(3).i16(2).build(), // rop, h, w, y, x
          ),
        ],
        [0, 0, 100, 50],
      ),
    );
    const [p] = paths(pic.prims);
    expect(p?.fillColorHex).toBe('FF0000');
    expect(p?.paths[0]!.segments[0]).toEqual({ op: 'move', x: 2, y: 3 });
    expect(p?.paths[0]!.segments[2]).toEqual({ op: 'line', x: 32, y: 7 });
  });

  it('reuses the slot a deleted object leaves (§3.1.4.1)', () => {
    const pic = readWmf(
      wmf(
        [
          meta(0x02fc, new Bytes().u16(0).u32(0x0000ff).u16(0).build()), // slot 0: red
          meta(0x01f0, new Bytes().u16(0).build()), // delete it
          meta(0x02fc, new Bytes().u16(0).u32(0x00ff00).u16(0).build()), // slot 0 again: green
          meta(0x012d, new Bytes().u16(0).build()),
          meta(0x041b, new Bytes().i16(10).i16(10).i16(0).i16(0).build()), // RECTANGLE
        ],
        [0, 0, 100, 50],
      ),
    );
    expect(paths(pic.prims)[0]?.fillColorHex).toBe('00FF00');
  });

  it('reads a TEXTOUT with the point it stands at', () => {
    const pic = readWmf(
      wmf(
        [
          meta(0x0209, new Bytes().u32(0x0000ff).build()), // SETTEXTCOLOR
          meta(0x0521, new Bytes().u16(2).ascii('hi').i16(9).i16(4).build()), // count, string, y, x
        ],
        [0, 0, 100, 50],
      ),
    );
    const [t] = texts(pic.prims);
    expect(t?.text).toBe('hi');
    expect([t?.x, t?.y]).toEqual([4, 9]);
    expect(t?.colorHex).toBe('FF0000');
  });

  it('draws a symbol font\'s circle rather than spelling it "n"', () => {
    // The bullets in an embedded diagram are Webdings `n`, which is a filled
    // circle — and no substitute font has one either, so it is DRAWN.
    // MS-WMF §2.2.1.2 LogFont: height, width, escapement, orientation, weight,
    // then eight bytes of flags before the 32-byte face name.
    const font = new Bytes()
      .i16(-20) // height
      .i16(0)
      .i16(0) // escapement
      .i16(0)
      .i16(400) // weight
      .ascii('\u0000'.repeat(8))
      .ascii('Webdings', 32)
      .build();
    const pic = readWmf(
      wmf(
        [
          meta(0x02fb, font), // CREATEFONTINDIRECT
          meta(0x012d, new Bytes().u16(0).build()), // SELECTOBJECT
          meta(0x0209, new Bytes().u32(0x800000).build()), // SETTEXTCOLOR — blue
          meta(0x0521, new Bytes().u16(1).ascii('n\u0000').i16(40).i16(10).build()), // TEXTOUT
        ],
        [0, 0, 100, 50],
      ),
    );
    expect(texts(pic.prims)).toEqual([]); // nothing spelled
    const [shape] = paths(pic.prims);
    expect(shape?.fillColorHex).toBe('000080');
    // One em wide, and round: four quadrant curves.
    const segs = shape?.paths[0]?.segments ?? [];
    expect(segs.filter((sg) => sg.op === 'cubic').length).toBe(4);
  });

  it('drops what a picture declares transparent (a:clrChange)', () => {
    // §20.1.8.16 — tdf113163's whole slide is a metafile whose white ground is
    // declared away, so the black slide shows through. Drawn as stored, the
    // slide is a white sheet.
    const white = new Bytes().i16(20).i16(80).i16(0).i16(0).build(); // b,r,t,l
    const red = new Bytes().i16(20).i16(40).i16(0).i16(0).build();
    const bytes = wmf(
      [
        meta(0x02fc, new Bytes().u16(0).u32(0xffffff).u16(0).build()), // white brush
        meta(0x012d, new Bytes().u16(0).build()),
        meta(0x041b, white),
        meta(0x02fc, new Bytes().u16(0).u32(0x0000ff).u16(0).build()), // red brush
        meta(0x012d, new Bytes().u16(1).build()),
        meta(0x041b, red),
      ],
      [0, 0, 100, 50],
    );
    const store = new ResourceStore();
    const resource = store.put(bytes);
    const lay = (colorChange?: { fromHex: string; toHex: string; transparent: boolean }) =>
      layoutStyledDocument(
        [
          {
            kind: 'image',
            image: {
              resource,
              width: pt(100),
              height: pt(50),
              paragraphProperties: {},
              ...(colorChange ? { colorChange } : {}),
            },
          },
        ],
        {
          registry: FontRegistry.fromBytes({
            regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
          }),
          resources: store,
          styles: { defaultRunProperties: {}, defaultParagraphProperties: {}, styles: new Map() },
        },
      );
    const fills = (laid: ReturnType<typeof lay>): Array<string | undefined> =>
      laid.pages[0]!.commands.flatMap((c) => (c.type === 'shape' ? [c.shape.fillColorHex] : []));
    expect(fills(lay())).toEqual(['FFFFFF', 'FF0000']);
    // The white FILL goes; the rectangle's black outline is another colour and
    // stays. The corpus deck draws its ground with a null pen, so there the
    // primitive disappears completely.
    expect(fills(lay({ fromHex: 'FFFFFF', toHex: 'FFFFFF', transparent: true }))).toEqual([
      undefined,
      'FF0000',
    ]);
    // …and a change that names another colour repaints instead of dropping.
    expect(fills(lay({ fromHex: 'FFFFFF', toHex: '00FF00', transparent: false }))).toEqual([
      '00FF00',
      'FF0000',
    ]);
  });

  it('paints as ONE picture, in the order the metafile draws', () => {
    // A metafile writes a label, lays a panel over it and writes it again as a
    // drop shadow; painted as "every shape, then every line" the buried copy
    // would show through — 45541_Footer's rotated headers came out doubled.
    const panel = new Bytes().i16(30).i16(60).i16(0).i16(0).build(); // b,r,t,l
    const bytes = wmf(
      [
        meta(0x0521, new Bytes().u16(2).ascii('hi').i16(20).i16(4).build()), // TEXTOUT
        meta(0x02fc, new Bytes().u16(0).u32(0x00ff00).u16(0).build()), // CREATEBRUSH — green
        meta(0x012d, new Bytes().u16(0).build()), // SELECTOBJECT
        meta(0x041b, panel), // RECTANGLE over it
      ],
      [0, 0, 100, 50],
    );
    const store = new ResourceStore();
    const resource = store.put(bytes);
    const laid = layoutStyledDocument(
      [
        {
          kind: 'image',
          image: { resource, width: pt(100), height: pt(50), paragraphProperties: {} },
        },
      ],
      {
        registry: FontRegistry.fromBytes({
          regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
        }),
        resources: store,
        styles: { defaultRunProperties: {}, defaultParagraphProperties: {}, styles: new Map() },
      },
    );
    const items = laid.pages[0]!.commands.filter((c) => c.pictureId !== undefined);
    expect(items.map((c) => c.type)).toEqual(['line', 'shape']); // the text FIRST
    expect(new Set(items.map((c) => c.pictureId)).size).toBe(1);
    // …and the plan keeps them out of the passes that would reorder them.
    const plan = paintPlan(laid.pages[0]!.commands);
    expect(plan.pictures).toHaveLength(1);
    expect(plan.shapes).toHaveLength(0);
    expect(plan.lines).toHaveLength(0);
  });

  it('keeps a picture’s own words with the picture on a page that states an order', () => {
    // §19.3.1 — a slide states the order its shapes paint in, and a PICTURE on
    // one is still one thing: the words it draws belong to it, not to the page,
    // and paint over the shapes it draws under them. Sent to the page's text
    // pass instead they were painted before every picture on the slide, and
    // activex_picture.pptx's thirteen buttons each covered its own caption with
    // its own face.
    const panel: Uint8Array = new Bytes().i16(50).i16(100).i16(0).i16(0).build();
    const bytes = wmf(
      [
        meta(0x0521, new Bytes().u16(2).ascii('hi').i16(20).i16(4).build()), // TEXTOUT
        meta(0x02fc, new Bytes().u16(0).u32(0x00ff00).u16(0).build()), // CREATEBRUSH
        meta(0x012d, new Bytes().u16(0).build()),
        meta(0x041b, panel), // RECTANGLE over it
      ],
      [0, 0, 100, 50],
    );
    const store = new ResourceStore();
    const resource = store.put(bytes);
    const laid = layoutStyledDocument(
      [
        {
          kind: 'image',
          image: {
            resource,
            width: pt(100),
            height: pt(50),
            // A float with a zOrder is what makes the page state an order.
            float: {
              wrap: 'none',
              zOrder: 3,
              posH: { relativeFrom: 'page', offsetPt: pt(0) },
              posV: { relativeFrom: 'page', offsetPt: pt(0) },
            },
            paragraphProperties: {},
          },
        },
      ],
      {
        registry: FontRegistry.fromBytes({
          regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
        }),
        resources: store,
        styles: { defaultRunProperties: {}, defaultParagraphProperties: {}, styles: new Map() },
      },
    );
    const plan = paintPlan(laid.pages[0]!.commands);
    // The word and the panel travel together, in the metafile's own order …
    expect(plan.ordered.flat().map((c) => c.type)).toEqual(['line', 'shape']);
    // … and neither is left in a pass that would reorder them.
    expect(plan.lines).toHaveLength(0);
    expect(plan.shapes).toHaveLength(0);
  });

  it('draws a polygon closed and a polyline open', () => {
    const pts = new Bytes().u16(3).i16(0).i16(0).i16(10).i16(0).i16(10).i16(10).build();
    const poly = readWmf(wmf([meta(0x0324, pts)], [0, 0, 20, 20]));
    const line = readWmf(wmf([meta(0x0325, pts)], [0, 0, 20, 20]));
    expect(paths(poly.prims)[0]?.paths[0]!.segments.at(-1)).toEqual({ op: 'close' });
    expect(paths(line.prims)[0]?.paths[0]!.segments.at(-1)).not.toEqual({ op: 'close' });
  });
});

// MS-WMF §2.2.2.9 — a packed DIB: a BITMAPINFOHEADER, a colour table, and the
// rows, stored BOTTOM first and padded out to a four-byte boundary.
const bmi = (w: number, h: number, bpp: number, clrUsed = 0): Uint8Array =>
  new Bytes()
    .u32(40)
    .i32(w)
    .i32(h)
    .u16(1)
    .u16(bpp)
    .u32(0) // BI_RGB
    .u32(0)
    .i32(0)
    .i32(0)
    .u32(clrUsed)
    .u32(0)
    .build();

/** A 24-bit DIB over `pixels`, given TOP row first as `[r, g, b]`. */
function dib24(w: number, h: number, pixels: Array<[number, number, number]>): Uint8Array {
  const stride = (w * 3 + 3) & ~3;
  const bits = new Uint8Array(stride * h);
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const [r, g, b] = pixels[(h - 1 - y) * w + x]!;
      bits.set([b, g, r], y * stride + x * 3);
    }
  }
  return concat(bmi(w, h, 24), bits);
}

/** A monochrome DIB over `on` bits, TOP row first: 0 is black, 1 is white. */
function dib1(w: number, h: number, on: Array<number>): Uint8Array {
  const stride = (((w + 7) >> 3) + 3) & ~3;
  const bits = new Uint8Array(stride * h);
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      if (on[(h - 1 - y) * w + x] === 1) bits[y * stride + (x >> 3)]! |= 0x80 >> (x & 7);
    }
  }
  const palette = new Bytes().u32(0x000000).u32(0xffffff).build();
  return concat(bmi(w, h, 1, 2), palette, bits);
}

/** META_STRETCHDIB (MS-WMF §2.3.1.6) — a packed bitmap onto the destination box. */
const stretchDib = (
  dest: [number, number, number, number],
  bitmap: Uint8Array,
  src: [number, number, number, number],
  rop = 0x00cc0020,
): Uint8Array =>
  meta(
    0x0f43,
    concat(
      new Bytes()
        .u32(rop)
        .u16(0) // ColorUsage: DIB_RGB_COLORS
        .i16(src[3])
        .i16(src[2])
        .i16(src[1])
        .i16(src[0])
        .i16(dest[3])
        .i16(dest[2])
        .i16(dest[1])
        .i16(dest[0])
        .build(),
      bitmap,
    ),
  );

/** EMR_STRETCHDIBITS (§2.3.1.7) — the whole bitmap onto the destination box. */
const stretchDibits = (
  dest: [number, number, number, number],
  bitmap: Uint8Array,
  src: [number, number, number, number],
  rop = 0x00cc0020,
  bmiSize = 40,
): Uint8Array =>
  emr(
    81,
    concat(
      new Bytes()
        .zeros(16) // Bounds
        .i32(dest[0])
        .i32(dest[1])
        .i32(src[0])
        .i32(src[1])
        .i32(src[2])
        .i32(src[3])
        .u32(80) // offBmiSrc, from the record's start
        .u32(bmiSize)
        .u32(80 + bmiSize) // offBitsSrc
        .u32(bitmap.length - bmiSize)
        .u32(0) // UsageSrc
        .u32(rop)
        .i32(dest[2])
        .i32(dest[3])
        .build(),
      bitmap,
    ),
  );

/** EMR_BITBLT (§2.3.1.2) with NO source bitmap — the brush over a rectangle. */
const brushBlit = (dest: [number, number, number, number], rop: number): Uint8Array =>
  emr(
    76,
    new Bytes()
      .zeros(16) // Bounds
      .i32(dest[0])
      .i32(dest[1])
      .i32(dest[2])
      .i32(dest[3])
      .u32(rop)
      .i32(0) // xSrc
      .i32(0) // ySrc
      .zeros(24) // XformSrc
      .u32(0) // BkColorSrc
      .u32(0) // UsageSrc
      .u32(0) // offBmiSrc
      .u32(0) // cbBmiSrc — no bitmap behind it
      .u32(0) // offBitsSrc
      .u32(0) // cbBitsSrc
      .build(),
  );

/** EMR_MODIFYWORLDTRANSFORM (§2.3.12.2), MWT_RIGHTMULTIPLY, a uniform scale. */
const modifyWorldTransform = (scale: number): Uint8Array =>
  emr(36, new Bytes().f32(scale).f32(0).f32(0).f32(scale).f32(0).f32(0).u32(2).build());

/** EMR_EXTCREATEPEN (§2.3.7.9) — the EXTLOGPEN past the pen's own bitmap fields. */
const extCreatePen = (ih: number, style: number, width: number, colorBgr: number): Uint8Array =>
  emr(
    95,
    new Bytes()
      .u32(ih)
      .u32(0) // offBmi
      .u32(0) // cbBmi
      .u32(0) // offBits
      .u32(0) // cbBits
      .u32(style)
      .u32(width)
      .u32(0) // elpBrushStyle: BS_SOLID
      .u32(colorBgr)
      .u32(0) // elpHatch
      .u32(0) // elpNumEntries
      .build(),
  );

const moveTo = (x: number, y: number) => emr(27, new Bytes().i32(x).i32(y).build());
const lineTo = (x: number, y: number) => emr(54, new Bytes().i32(x).i32(y).build());
/** EMR_POLYBEZIERTO16 (§2.3.5.20) — control, control, end, from the current point. */
const polyBezierTo16 = (pts: Array<[number, number]>): Uint8Array => {
  const b = new Bytes().zeros(16).u32(pts.length);
  for (const [x, y] of pts) b.i16(x).i16(y);
  return emr(88, b.build());
};

const images = (prims: MetaPicture['prims']): Array<PictureImage> =>
  prims.filter((p): p is PictureImage => p.kind === 'image');

// A PNG's top-left pixel, as RGB: the first row's filter leaves its first
// pixel as it stands, whichever filter it is.
const firstPixel = (png: Uint8Array): [number, number, number] => {
  const v = new DataView(png.buffer, png.byteOffset, png.byteLength);
  const idat: Array<Uint8Array> = [];
  for (let p = 8; p + 8 <= png.length; ) {
    const len = v.getUint32(p);
    const type = String.fromCharCode(...png.subarray(p + 4, p + 8));
    if (type === 'IDAT') idat.push(png.subarray(p + 8, p + 8 + len));
    p += 12 + len;
  }
  const raw = unzlibSync(concat(...idat));
  return [raw[1]!, raw[2]!, raw[3]!];
};

// A PNG's IHDR: its extent, and colour type 2 (RGB) or 6 (RGBA).
const ihdr = (png: Uint8Array): { w: number; h: number; color: number } => {
  const v = new DataView(png.buffer, png.byteOffset, png.byteLength);
  return { w: v.getUint32(16), h: v.getUint32(20), color: png[25]! };
};

describe('a blit (MS-EMF §2.3.1)', () => {
  const red: [number, number, number] = [255, 0, 0];
  const blue: [number, number, number] = [0, 0, 255];

  it('reads a DIB bottom-up, through its padding, into the box it lands in', () => {
    const bitmap = dib24(2, 2, [red, red, blue, blue]);
    const pic = readEmf(
      emf({ l: 0, t: 0, r: 100, b: 50 }, [stretchDibits([10, 20, 30, 40], bitmap, [0, 0, 2, 2])]),
    );
    expect(images(pic.prims)).toHaveLength(1);
    const img = images(pic.prims)[0]!;
    expect([img.x, img.y, img.width, img.height]).toEqual([10, 20, 30, 40]);
    expect(ihdr(img.png)).toEqual({ w: 2, h: 2, color: 2 });
    // The first row of the PICTURE is the LAST row of the file, and it is red.
    const back = readDib(bitmap, 0)!;
    expect([...back.rgba.subarray(0, 4)]).toEqual([255, 0, 0, 255]);
    expect([...back.rgba.subarray(8, 12)]).toEqual([0, 0, 255, 255]);
  });

  it('puts an AND mask and the OR that follows it back into one picture', () => {
    // The idiom every clipart of this age is drawn with: a monochrome mask
    // knocks the ground out, and the picture is ORed into the hole.
    const dest: [number, number, number, number] = [0, 0, 20, 20];
    const src: [number, number, number, number] = [0, 0, 2, 2];
    const pic = readEmf(
      emf({ l: 0, t: 0, r: 100, b: 50 }, [
        stretchDibits(dest, dib1(2, 2, [1, 1, 0, 0]), src, 0x008800c6, 48),
        stretchDibits(dest, dib24(2, 2, [red, red, red, red]), src, 0x00ee0086),
      ]),
    );
    // ONE picture, not two, and — the colour bitmap having no black of its own
    // to key out — an alpha channel it can only have got from the mask.
    expect(images(pic.prims)).toHaveLength(1);
    expect(ihdr(images(pic.prims)[0]!.png).color).toBe(6);
  });

  it('keeps an OR blit’s own black transparent when no mask came with it', () => {
    const black: [number, number, number] = [0, 0, 0];
    const half = dib24(2, 2, [black, black, red, red]);
    const pic = readEmf(
      emf({ l: 0, t: 0, r: 100, b: 50 }, [
        stretchDibits([0, 0, 20, 20], half, [0, 0, 2, 2], 0x00ee0086),
      ]),
    );
    expect(ihdr(images(pic.prims)[0]!.png).color).toBe(6);
    // …while a plain copy of the same bitmap keeps its black.
    const copied = readEmf(
      emf({ l: 0, t: 0, r: 100, b: 50 }, [stretchDibits([0, 0, 20, 20], half, [0, 0, 2, 2])]),
    );
    expect(ihdr(images(copied.prims)[0]!.png).color).toBe(2);
  });

  it('draws a mask with no picture behind it as the AND leaves it: its dark, the ground through its white', () => {
    // 53379.doc's crest is one monochrome SRCAND bitmap and nothing else; GDI
    // and LibreOffice print it black on the page.
    const pic = readEmf(
      emf({ l: 0, t: 0, r: 100, b: 50 }, [
        stretchDibits([0, 0, 20, 20], dib1(2, 2, [1, 1, 0, 0]), [0, 0, 2, 2], 0x008800c6, 48),
      ]),
    );
    expect(images(pic.prims)).toHaveLength(1);
    expect(ihdr(images(pic.prims)[0]!.png).color).toBe(6); // its white see-through
  });

  it('puts an icon back together: an AND mask, then the picture XORed into the hole', () => {
    // WordWithAttachments.docx draws each attachment icon as DrawIcon does —
    // SRCAND with the mask, SRCINVERT with the colour bitmap.
    const dest: [number, number, number, number] = [0, 0, 20, 20];
    const src: [number, number, number, number] = [0, 0, 2, 2];
    const pic = readEmf(
      emf({ l: 0, t: 0, r: 100, b: 50 }, [
        stretchDibits(dest, dib1(2, 2, [1, 1, 0, 0]), src, 0x008800c6, 48),
        stretchDibits(dest, dib24(2, 2, [red, red, red, red]), src, 0x00660046),
      ]),
    );
    expect(images(pic.prims)).toHaveLength(1);
    expect(ihdr(images(pic.prims)[0]!.png).color).toBe(6);
    // …and an XOR on its own is a rubber band, which draws nothing.
    const alone = readEmf(
      emf({ l: 0, t: 0, r: 100, b: 50 }, [
        stretchDibits(dest, dib24(2, 2, [red, red, red, red]), src, 0x00660046),
      ]),
    );
    expect(images(alone.prims)).toHaveLength(0);
  });

  it('puts a WMF mask and its picture back together in the mask’s place', () => {
    const pic = readWmf(
      wmf([
        stretchDib([0, 0, 20, 20], dib1(2, 2, [1, 1, 0, 0]), [0, 0, 2, 2], 0x008800c6),
        stretchDib([0, 0, 20, 20], dib24(2, 2, [red, red, red, red]), [0, 0, 2, 2], 0x00ee0086),
      ]),
    );
    expect(images(pic.prims)).toHaveLength(1);
    expect(ihdr(images(pic.prims)[0]!.png).color).toBe(6);
  });

  it('fills the rectangle with the brush when a WMF blit carries no bitmap', () => {
    // 288 records of the corpus are exactly this: META_DIBBITBLT with PATCOPY
    // and no source at all, which is the brush painting a rule or a panel. The
    // record is then TWELVE words — one more than its fields account for — and
    // read without that reserved word the rectangle comes out of no height.
    const pic = readWmf(
      wmf(
        [
          meta(0x02fc, new Bytes().u16(0).u32(0x00ff00).u16(0).build()), // CREATEBRUSH — green
          meta(0x012d, new Bytes().u16(0).build()), // SELECTOBJECT
          meta(
            0x0940,
            new Bytes()
              .u32(0x00f00021) // PATCOPY
              .i16(0) // reserved
              .i16(0) // YSrc
              .i16(0) // XSrc
              .i16(6) // Height
              .i16(8) // Width
              .i16(2) // YDest
              .i16(3) // XDest
              .build(),
          ),
        ],
        [0, 0, 100, 50],
      ),
    );
    expect(paths(pic.prims)[0]?.fillColorHex).toBe('00FF00');
    expect(paths(pic.prims)[0]?.paths[0]!.segments).toEqual([
      { op: 'move', x: 3, y: 2 },
      { op: 'line', x: 11, y: 2 },
      { op: 'line', x: 11, y: 8 },
      { op: 'line', x: 3, y: 8 },
      { op: 'close' },
    ]);
  });

  it('counts a StretchBlt’s source rows from the top, and a StretchDIBits’ from the bitmap’s first', () => {
    // WordWithAttachments.docx blits the top half of a 32×64 icon mask with
    // META_DIBSTRETCHBLT; counted from the bottom, it took the black half.
    const bitmap = dib24(1, 2, [red, blue]); // red on top
    const stretchBlt = meta(
      0x0b41,
      concat(
        new Bytes()
          .u32(0x00cc0020)
          .i16(1) // SrcHeight
          .i16(1) // SrcWidth
          .i16(0) // YSrc
          .i16(0) // XSrc
          .i16(10) // DestHeight
          .i16(10) // DestWidth
          .i16(0) // YDest
          .i16(0) // XDest
          .build(),
        bitmap,
      ),
    );
    const fromBlt = readWmf(wmf([stretchBlt], [0, 0, 100, 50]));
    expect(firstPixel(images(fromBlt.prims)[0]!.png)).toEqual(red);
    const fromDib = readWmf(
      wmf([stretchDib([0, 0, 10, 10], bitmap, [0, 0, 1, 1])], [0, 0, 100, 50]),
    );
    expect(firstPixel(images(fromDib.prims)[0]!.png)).toEqual(blue);
  });

  it('reads the bitmap a WMF stretches into its destination rectangle', () => {
    const bitmap = dib24(2, 1, [red, blue]);
    const pic = readWmf(
      wmf(
        [
          meta(
            0x0b41,
            concat(
              new Bytes()
                .u32(0x00cc0020)
                .i16(1) // SrcHeight
                .i16(2) // SrcWidth
                .i16(0) // YSrc
                .i16(0) // XSrc
                .i16(30) // DestHeight
                .i16(40) // DestWidth
                .i16(5) // YDest
                .i16(7) // XDest
                .build(),
              bitmap,
            ),
          ),
        ],
        [0, 0, 100, 50],
      ),
    );
    expect(images(pic.prims)).toHaveLength(1);
    const img = images(pic.prims)[0]!;
    expect([img.x, img.y, img.width, img.height]).toEqual([7, 5, 40, 30]);
  });

  it('carries the bitmap on as a resource the page draws', () => {
    const bytes = emf({ l: 0, t: 0, r: 100, b: 50 }, [
      stretchDibits([0, 0, 100, 50], dib24(2, 2, [red, red, blue, blue]), [0, 0, 2, 2]),
    ]);
    const store = new ResourceStore();
    const resource = store.put(bytes);
    const laid = layoutStyledDocument(
      [
        {
          kind: 'image',
          image: { resource, width: pt(100), height: pt(50), paragraphProperties: {} },
        },
      ],
      {
        registry: FontRegistry.fromBytes({
          regular: new Uint8Array(readFileSync('tests/fixtures/fonts/Roboto-Regular.ttf')),
        }),
        resources: store,
        styles: { defaultRunProperties: {}, defaultParagraphProperties: {}, styles: new Map() },
      },
    );
    const item = laid.pages[0]!.commands.find((c) => c.type === 'image');
    expect(item?.imageResourceName).not.toBe('');
    // …and the picture it names is embedded, not left dangling.
    expect(
      [...laid.imageResources.values()].some(
        (r) => r.resourceName === item?.imageResourceName && r.prepared !== undefined,
      ),
    ).toBe(true);
  });

  it('paints the brush for the raster operations that state a colour, and nothing for the rest', () => {
    // §2.3.1.2 — a blit with NO source bitmap is a brush blit, but only for the
    // ternary operations that do not read the source or the destination.
    // 41246-1.ppt's JBOSS diagram ends with a DSTCOPY over the whole picture:
    // a plain no-operation, which taken for a brush blit painted the drawing
    // white and left the slide with nothing on it but its title.
    const painted = (rop: number): Array<PicturePath> =>
      paths(
        readEmf(
          emf({ l: 0, t: 0, r: 100, b: 100 }, [
            createBrush(1, 0x00ff00),
            select(1),
            brushBlit([0, 0, 100, 100], rop),
          ]),
        ).prims,
      );
    expect(painted(0x00f00021)[0]?.fillColorHex).toBe('00FF00'); // PATCOPY: the brush
    expect(painted(0x00ff0062)[0]?.fillColorHex).toBe('FFFFFF'); // WHITENESS
    expect(painted(0x00000042)[0]?.fillColorHex).toBe('000000'); // BLACKNESS
    expect(painted(0x00aa0029)).toEqual([]); // DSTCOPY — the no-operation
    expect(painted(0x00550009)).toEqual([]); // DSTINVERT reads the destination
    expect(painted(0x00cc0020)).toEqual([]); // SRCCOPY has no source to copy
  });

  it('scales a pen’s width by the world transform in force', () => {
    // §2.2.20 — the width is in LOGICAL units. A writer that shrinks the world
    // by sixteen and asks for a sixteen-wide pen means one device unit, and
    // taking the width at face value drew 41246-1's whole diagram in fat rules.
    const stroked = (scale: number, width: number): PicturePath | undefined =>
      paths(
        readEmf(
          emf({ l: 0, t: 0, r: 100, b: 100 }, [
            modifyWorldTransform(scale),
            extCreatePen(1, 0x00010000, width, 0x000000),
            select(1),
            rect(0, 0, 10, 10),
          ]),
        ).prims,
      )[0];
    expect(stroked(1, 8)?.stroke?.widthPt).toBe(8);
    expect(stroked(0.0625, 16)?.stroke?.widthPt).toBe(1);
    expect(stroked(0.125, 8)?.stroke?.widthPt).toBe(1);
    // Half the world and twice the pen is the same line either way round.
    expect(stroked(0.5, 8)?.stroke?.widthPt).toBe(4);
  });
});

describe('a path bracket (MS-EMF §2.3.10)', () => {
  it('keeps one figure whole across the “…To” records that continue it', () => {
    // A `…To` record draws FROM the current point, which standing alone means
    // moving there first. Inside an open figure that point is already the
    // figure's last: moving to it again splits one figure into three, and the
    // even-odd rule then cancels where they overlap. 41246-1.ppt's cylinder
    // came out with a white wedge carved across its face.
    const pic = readEmf(
      emf({ l: 0, t: 0, r: 100, b: 100 }, [
        createBrush(1, 0x00ff00),
        select(1),
        emr(59, new Uint8Array()), // BEGINPATH
        moveTo(50, 10),
        polyBezierTo16([
          [20, 10],
          [10, 20],
          [10, 30],
        ]),
        lineTo(10, 70),
        polyBezierTo16([
          [10, 80],
          [20, 90],
          [50, 90],
        ]),
        emr(61, new Uint8Array()), // CLOSEFIGURE
        emr(60, new Uint8Array()), // ENDPATH
        emr(62, new Uint8Array()), // FILLPATH
      ]),
    );
    const [path] = paths(pic.prims);
    const segs = path?.paths[0]?.segments ?? [];
    // ONE move — the figure's own — then its curves and lines and the close.
    expect(segs.filter((s) => s.op === 'move')).toHaveLength(1);
    expect(segs.map((s) => s.op)).toEqual(['move', 'cubic', 'line', 'cubic', 'close']);
  });

  it('moves again for the record that opens a figure after a close', () => {
    // A closed figure leaves the current point at its start; the next record
    // begins a figure of its own and DOES need the move back.
    const pic = readEmf(
      emf({ l: 0, t: 0, r: 100, b: 100 }, [
        createBrush(1, 0x00ff00),
        select(1),
        emr(59, new Uint8Array()),
        moveTo(10, 10),
        lineTo(20, 10),
        emr(61, new Uint8Array()), // CLOSEFIGURE
        lineTo(30, 30),
        emr(60, new Uint8Array()),
        emr(62, new Uint8Array()),
      ]),
    );
    expect(paths(pic.prims)[0]?.paths[0]?.segments.map((s) => s.op)).toEqual([
      'move',
      'line',
      'close',
      'move',
      'line',
    ]);
  });
});

describe('a clip region (MS-EMF §2.3.2)', () => {
  it('drops what falls wholly outside the rectangle the file states', () => {
    // An embedded object's preview clips its drawing to the part it shows;
    // unclipped, everything the metafile draws around it is painted too.
    const inside = rect(1, 1, 4, 4);
    const outside = rect(50, 50, 60, 60);
    const clipped = readEmf(
      emf({ l: 0, t: 0, r: 100, b: 100 }, [
        createPen(1, 0, 1, 0),
        select(1),
        emr(30, new Bytes().i32(0).i32(0).i32(10).i32(10).build()), // INTERSECTCLIPRECT
        inside,
        outside,
      ]),
    );
    expect(clipped.prims).toHaveLength(1);

    // …and with no clip record, both are drawn.
    const plain = readEmf(
      emf({ l: 0, t: 0, r: 100, b: 100 }, [createPen(1, 0, 1, 0), select(1), inside, outside]),
    );
    expect(plain.prims).toHaveLength(2);
  });

  it('an empty region with RGN_COPY clears the clip again', () => {
    const drawn = readEmf(
      emf({ l: 0, t: 0, r: 100, b: 100 }, [
        createPen(1, 0, 1, 0),
        select(1),
        emr(30, new Bytes().i32(0).i32(0).i32(10).i32(10).build()),
        // EXTSELECTCLIPRGN with no region data and RGN_COPY = back to no clip.
        emr(75, new Bytes().u32(0).u32(5).build()),
        rect(50, 50, 60, 60),
      ]),
    ).prims;
    expect(drawn).toHaveLength(1);
  });
});
