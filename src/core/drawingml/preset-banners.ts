import type { Place, PresetDrawing, PresetPen } from '@/core/drawingml/preset-pen';
import { FACE_ONLY, LINE_ONLY, clamp, crosswise, upsideDown } from '@/core/drawingml/preset-pen';

const HIDDEN = { ...FACE_ONLY, fill: 'darkenLess' } as const;

/**
 * A ribbon whose ends run behind its middle, folded twice on the way: its ends
 * hang from the top of the box, its middle stands on the foot.
 */
const ribbon: PresetDrawing = (box) => {
  const { w, h, hc } = box;
  const drop = h * clamp(box.share('adj1', 16667), 0, 0.33333);
  const half = (w * clamp(box.share('adj2', 50000), 0.25, 0.75)) / 2;
  const [left, right] = [hc - half, hc + half];
  // A fold is a half turn, a quarter of the drop high, whose end is this wide.
  const [round, turn] = [w / 32, drop / 4];
  const [near, far] = [left + w / 8, right - w / 8];
  // From the left end of the box to the right one, along the folds.
  const folds = (pen: PresetPen): PresetPen =>
    pen
      .line([near - round, 0])
      .arc(round, turn, 270, 180)
      .line([left + round, drop / 2])
      .arc(round, turn, 270, -180)
      .line([right - round, drop])
      .arc(round, turn, 90, -180)
      .line([far + round, drop / 2])
      .arc(round, turn, 90, 180)
      .line([w, 0]);
  const whole = (): PresetPen =>
    folds(box.pen().move(0, 0))
      .line([(w * 7) / 8, (h - drop) / 2], [w, h - drop], [right, h - drop], [right, h - turn])
      .arc(round, turn, 0, 90)
      .line([left + round, h])
      .arc(round, turn, 90, 90)
      .line([left, h - drop], [0, h - drop], [w / 8, (h - drop) / 2])
      .close();
  const back = box
    .pen()
    .move(near, turn)
    .arc(round, turn, 0, 90)
    .line([left + round, drop / 2])
    .arc(round, turn, 270, -180)
    .line([near, drop])
    .close()
    .move(far, turn)
    .arc(round, turn, 180, -90)
    .line([right - round, drop / 2])
    .arc(round, turn, 270, 180)
    .line([far, drop])
    .close();
  return {
    paths: [
      whole().path(FACE_ONLY),
      back.path(HIDDEN),
      whole()
        .move(near, turn)
        .line([near, drop])
        .move(far, drop)
        .line([far, turn])
        .move(left, h - drop)
        .line([left, drop - turn])
        .move(right, drop - turn)
        .line([right, h - drop])
        .path(LINE_ONLY),
    ],
    text: { left, top: drop, right, bottom: h },
  };
};

/** The same with every level line bent into a piece of one parabola, lowest in the middle. */
const ellipseRibbon: PresetDrawing = (box) => {
  const { w, h, hc } = box;
  const drop = clamp(box.share('adj1', 25000), 0, 1);
  const half = (w * clamp(box.share('adj2', 50000), 0.25, 0.75)) / 2;
  const least = Math.max(0, drop - (1 - drop) / 2);
  const deep = h * clamp(box.share('adj3', 12500), least, drop);
  const [left, right] = [hc - half, hc + half];
  const [near, far] = [left + w / 8, right - w / 8];
  // How low the bend is at a place, and the handle of its piece between two.
  const bend = (x: number): number => (4 * deep * x * (w - x)) / (w * w);
  const slope = (x: number): number => (4 * deep * (w - 2 * x)) / (w * w);
  const handle = (x1: number, x2: number): Place => [
    (x1 + x2) / 2,
    bend(x1) + (slope(x1) * (x2 - x1)) / 2,
  ];
  const bent = (pen: PresetPen, x1: number, x2: number, down: number): PresetPen => {
    const [x, y] = handle(x1, x2);
    return pen.bow([x, y + down], [x2, bend(x2) + down]);
  };
  const [ends, front, foot] = [h - h * drop, h * drop - deep, h - deep];
  const top = bend(left) + front;
  const whole = (): PresetPen => {
    const pen = bent(box.pen().move(0, 0), 0, near, 0).line([left, top]);
    bent(bent(pen, left, right, front).line([far, bend(far)]), far, w, 0);
    pen.line([(w * 7) / 8, (ends + (deep * 7) / 8) / 2], [w, ends]);
    bent(pen, w, right, ends).line([right, bend(right) + foot]);
    bent(pen, right, left, foot).line([left, bend(left) + ends]);
    return bent(pen, left, 0, ends)
      .line([w / 8, (ends + (deep * 7) / 8) / 2])
      .close();
  };
  const back = box
    .pen()
    .move(near, bend(near) + front)
    .line([near, bend(near)], [left, top]);
  bent(back, left, right, front).line([far, bend(far)], [far, bend(far) + front]);
  bent(back, far, near, front).close();
  return {
    paths: [
      whole().path(FACE_ONLY),
      back.path(HIDDEN),
      whole()
        .move(left, bend(left) + ends)
        .line([left, top])
        .move(right, top)
        .line([right, bend(right) + ends])
        .move(near, bend(near))
        .line([near, bend(near) + front])
        .move(far, bend(far) + front)
        .line([far, bend(far)])
        .path(LINE_ONLY),
    ],
    text: { left, top: h * drop, right, bottom: bend(left) + foot },
  };
};

/** A ribbon folded once, an arrow at each end of it. */
const leftRightRibbon: PresetDrawing = (box) => {
  const { w, h, ss, hc, vc } = box;
  const drop = clamp(box.share('adj3', 16667), 0, 0.33333);
  const thick = h * clamp(box.share('adj1', 50000), 0, 1 - drop);
  const head = ss * clamp(box.share('adj2', 50000), 0, (hc - w / 32) / ss);
  const [round, turn] = [w / 32, (ss * drop) / 4];
  const step = (h * drop) / 2;
  // The left arrow's bar, and where its point is; the right one stands opposite.
  const top = vc - step - thick / 2;
  const tip = top + thick / 2;
  const foot = top + thick;
  const wing = 2 * tip;
  const outline = (): PresetPen =>
    box
      .pen()
      .move(0, tip)
      .line([head, 0], [head, top], [hc, top])
      .arc(round, turn, 270, 180)
      .arc(round, turn, 270, -180)
      .line([w - head, h - foot], [w - head, h - wing], [w, h - tip], [w - head, h])
      .line([w - head, h - top], [hc, h - top])
      .arc(round, turn, 90, 90)
      .line([hc - round, foot], [head, foot], [head, wing])
      .close();
  return {
    paths: [
      outline().path(FACE_ONLY),
      box
        .pen()
        .move(hc + round, top + turn)
        .arc(round, turn, 0, 90)
        .arc(round, turn, 270, -180)
        .line([hc + round, h - foot])
        .close()
        .path(HIDDEN),
      outline()
        .move(hc + round, top + turn)
        .line([hc + round, h - foot])
        .move(hc - round, h - foot - turn)
        .line([hc - round, foot])
        .path(LINE_ONLY),
    ],
    text: { left: head, top, right: w - head, bottom: h - top },
  };
};

/** A sheet that is rolled up to the right at its top and to the left at its foot. */
const verticalScroll: PresetDrawing = (box) => {
  const { w, h, ss } = box;
  const roll = ss * clamp(box.share('adj', 12500), 0, 0.25);
  const [r, q] = [roll / 2, roll / 4];
  // The ends of the sheet inside its rolls, at the top and at the foot.
  const inTop = (pen: PresetPen): PresetPen =>
    pen
      .move(2 * roll, r)
      .arc(r, r, 0, 90)
      .arc(q, q, 90, 180)
      .close();
  const inFoot = (pen: PresetPen): PresetPen =>
    pen
      .move(roll, h - r)
      .arc(r, r, 0, 270)
      .arc(q, q, 270, 180)
      .close();
  // From the roll's top at the left round the sheet to its foot.
  const round = (pen: PresetPen): PresetPen =>
    pen
      .line([roll, r])
      .arc(r, r, 180, 90)
      .line([w - r, 0])
      .arc(r, r, 270, 180)
      .line([w - roll, roll], [w - roll, h - r])
      .arc(r, r, 0, 90);
  const face = round(
    box
      .pen()
      .move(r, h)
      .arc(r, r, 90, -90)
      .line([r, h - r])
      .arc(q, q, 90, -180)
      .line([roll, h - roll]),
  ).close();
  const outline = round(box.pen().move(roll, h - roll))
    .line([r, h])
    .arc(r, r, 90, 180)
    .close()
    .move(roll + r, 0)
    .arc(r, r, 270, 180)
    .arc(q, q, 90, 180)
    .line([2 * roll, r])
    .move(w - roll, roll)
    .line([roll + r, roll])
    .move(r, h - roll)
    .arc(q, q, 270, 180)
    .line([roll, h - r])
    .move(r, h)
    .arc(r, r, 90, -90)
    .line([roll, h - roll]);
  return {
    paths: [
      inTop(face).path(FACE_ONLY),
      inFoot(inTop(box.pen())).path(HIDDEN),
      outline.path(LINE_ONLY),
    ],
    text: { left: roll, top: roll, right: w - roll, bottom: h - r },
  };
};

/** A band whose top and foot go up and down in so many waves, and may lean to a side. */
const waves =
  (count: 1 | 2, otherwise: number, highest: number): PresetDrawing =>
  (box) => {
    const { w, h } = box;
    const high = h * clamp(box.share('adj1', otherwise), 0, highest);
    const lean = 2 * w * clamp(box.share('adj2', 0), -0.1, 0.1);
    const [top, foot] = [Math.max(-lean, 0), Math.max(lean, 0)];
    const long = (w - Math.abs(lean)) / count;
    const swing = (high * 10) / 3;
    const pen = box.pen().move(top, high);
    for (let i = 0; i < count; i++) {
      const x = top + i * long;
      pen.curve([x + long / 3, high - swing], [x + (2 * long) / 3, high + swing], [x + long, high]);
    }
    pen.line([foot + count * long, h - high]);
    for (let i = count; i > 0; i--) {
      const x = foot + i * long;
      pen.curve(
        [x - long / 3, h - high + swing],
        [x - (2 * long) / 3, h - high - swing],
        [x - long, h - high],
      );
    }
    const by = Math.abs(lean);
    return {
      paths: [pen.close().path()],
      text: { left: by, top: 2 * high, right: w - by, bottom: h - 2 * high },
    };
  };

/** §20.1.10.55 — the banners. */
export const BANNERS: Readonly<Record<string, PresetDrawing>> = {
  ribbon,
  ribbon2: upsideDown(ribbon),
  ellipseRibbon,
  ellipseRibbon2: upsideDown(ellipseRibbon),
  leftRightRibbon,
  verticalScroll,
  horizontalScroll: crosswise(verticalScroll),
  wave: waves(1, 12500, 0.2),
  doubleWave: waves(2, 6250, 0.125),
};
