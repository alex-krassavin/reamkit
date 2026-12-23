import type { Way } from '@/core/drawingml/preset-arrows';
import type { Place, PresetDrawing, PresetPen } from '@/core/drawingml/preset-pen';
import { laid } from '@/core/drawingml/preset-arrows';
import { FACE_ONLY, LINE_ONLY, clamp } from '@/core/drawingml/preset-pen';

const inDegrees = (radians: number): number => (radians * 180) / Math.PI;
const inRadians = (angle: number): number => (angle * Math.PI) / 180;

/** The place on an ellipse about `centre` that is seen from there at an angle. */
const onEllipseAt = ([x, y]: Place, rx: number, ry: number, angle: number): Place => {
  const [cos, sin] = [Math.cos(inRadians(angle)), Math.sin(inRadians(angle))];
  const far = 1 / Math.hypot(cos / rx, sin / ry);
  return [x + far * cos, y + far * sin];
};

/**
 * A ribbon that turns round on itself to point back the way it came: two bands,
 * each between an ellipse and the same one a thickness further on, of which the
 * one with the head is in the shape's shade and the other in a darker one. To the
 * right and down the first is in front, to the left and up the second.
 */
const curved =
  (way: Way): PresetDrawing =>
  (box) => {
    const frame = laid(box, way);
    const { length, breadth, at } = frame;
    const { ss } = box;
    const wing = clamp(box.share('adj2', 50000), 0, breadth / 2 / ss) * ss;
    // Only a level one's bands are no thicker than its head.
    const thickest = way === 'right' || way === 'left' ? wing / ss : 1;
    const thick = clamp(box.share('adj1', 25000), 0, thickest) * ss;
    // Half the height of either ellipse; its half width is the arrow's length.
    const deep = breadth / 2 - (thick + wing) / 4;
    // Where the two ellipses cross, back from the middle of both.
    const crossing = length * Math.sqrt(Math.max(1 - (thick / 2 / deep) ** 2, 0));
    const head = Math.min(Math.max(box.share('adj3', 25000), 0) * ss, crossing);
    const drop = deep * Math.sqrt(1 - (head / length) ** 2);
    const toHead = inDegrees(Math.atan2(drop, head));
    const toCrossing = inDegrees(Math.atan2(thick / 2, crossing));

    const [base, near] = [length - head, deep + drop];
    const [far, over] = [near + thick, (wing - thick) / 2];
    const tip = breadth - wing / 2;
    const go = (pen: PresetPen, u: number, v: number): PresetPen => pen.move(...at(u, v));
    const arc = (pen: PresetPen, from: number, sweep: number): PresetPen =>
      frame.arc(pen, length, deep, from, sweep);

    // The band that ends in the head, and the one behind or before it.
    const withHead = (pen: PresetPen): PresetPen =>
      arc(
        arc(go(pen, 0, deep), 180, -toHead).line(
          at(base, near - over),
          at(length, tip),
          at(base, far + over),
          at(base, far),
        ),
        180 - toHead,
        toHead,
      );
    const other = (pen: PresetPen): PresetPen =>
      arc(arc(go(pen, 0, deep + thick), 180, 90).line(at(length, 0)), 270, -90);

    if (way === 'right' || way === 'down') {
      const hidden = arc(go(box.pen(), length, thick), 270, toCrossing - 90);
      const outline = withHead(box.pen()).line(at(0, deep));
      return {
        paths: [
          withHead(box.pen()).close().path(FACE_ONLY),
          arc(hidden, 180 - toCrossing, 90 + toCrossing)
            .close()
            .path({ ...FACE_ONLY, fill: 'darkenLess' }),
          arc(arc(outline, 180, 90).line(at(length, thick)), 270, toCrossing - 90).path(LINE_ONLY),
        ],
      };
    }
    const headFrom = (pen: PresetPen): PresetPen =>
      arc(
        pen.line(at(base, far + over), at(length, tip), at(base, near - over), at(base, near)),
        180 - toHead,
        toHead - toCrossing,
      );
    const outline = arc(other(box.pen()).line(at(0, deep + thick)), 180, -toHead);
    return {
      paths: [
        arc(headFrom(go(box.pen(), base, far)), 180 + toCrossing, -toCrossing - toHead)
          .close()
          .path(FACE_ONLY),
        other(box.pen())
          .close()
          .path({ ...FACE_ONLY, fill: 'darkenLess' }),
        headFrom(outline).path(LINE_ONLY),
      ],
    };
  };

/** Where the line through two places meets an ellipse about the middle, nearest the second. */
const meeting = (
  [cx, cy]: Place,
  rx: number,
  ry: number,
  [x1, y1]: Place,
  [x2, y2]: Place,
): Place => {
  const [ax, ay] = [(x1 - cx) / rx, (y1 - cy) / ry];
  const [bx, by] = [(x2 - cx) / rx, (y2 - cy) / ry];
  const [dx, dy] = [bx - ax, by - ay];
  const square = dx * dx + dy * dy;
  if (square === 0) return [x2, y2];
  // |b + t·d| = 1, the root nearest to nought.
  const half = bx * dx + by * dy;
  const root = Math.sqrt(Math.max(half * half - square * (bx * bx + by * by - 1), 0));
  const [t1, t2] = [(-half + root) / square, (-half - root) / square];
  const t = Math.abs(t1) < Math.abs(t2) ? t1 : t2;
  return [x2 + t * (x2 - x1), y2 + t * (y2 - y1)];
};

/** A head on a band that runs round: its two corners, its tip, and where the band's edges meet it. */
interface RoundHead {
  readonly outer: Place;
  readonly tip: Place;
  readonly inner: Place;
  readonly onOuter: Place;
  readonly onInner: Place;
}

const circular =
  (turn: 1 | -1, both: boolean): PresetDrawing =>
  (box) => {
    const { ss, hc, vc } = box;
    const middle: Place = [hc, vc];
    const wing = clamp(box.share('adj5', 12500), 0, 0.25) * ss;
    const thick = Math.min(Math.max(box.share('adj1', 12500), 0) * ss, 2 * wing);
    // The band's outer edge, its middle and its inner edge, a half thickness apart.
    const ring = (by: number): readonly [number, number] => [
      hc - wing + (by * thick) / 2,
      vc - wing + (by * thick) / 2,
    ];
    const [outer, mid, inner] = [ring(1), ring(0), ring(-1)];
    const seen = ([x, y]: Place): number => inDegrees(Math.atan2(y - vc, x - hc));
    const least = 1 / 60000;
    const end = clamp(box.angle('adj3', turn > 0 ? 340.96135 : 19.03865), least, 360 - least);
    const start = clamp(box.angle('adj4', both ? 199.03865 : 180), 0, 360 - least);
    // How far a head's tip is on from its foot: no further than where the foot,
    // which looks the way of the tip, touches the band's inside.
    const foot = onEllipseAt(middle, ...mid, end);
    const reach = Math.hypot(foot[0] - hc, foot[1] - vc);
    const most = inDegrees(Math.asin(Math.min(Math.min(...inner) / reach, 1)));
    const named = box.angle('adj2', turn * 19.03865);
    const ahead = clamp(turn > 0 ? named : Math.abs(named), 0, most) * turn;

    // A head whose foot stands across the band's middle at one angle, and whose
    // tip is on it at another.
    const headAt = (
      at: Place,
      to: number,
      met?: readonly [onOuter: Place, onInner: Place],
    ): RoundHead => {
      const [dx, dy] = [wing * Math.cos(inRadians(to)), wing * Math.sin(inRadians(to))];
      const [out, back]: [Place, Place] = [
        [at[0] + dx, at[1] + dy],
        [at[0] - dx, at[1] - dy],
      ];
      const onOuter = met?.[0] ?? meeting(middle, ...outer, back, out);
      const onInner = met?.[1] ?? meeting(middle, ...inner, out, back);
      // A head no broader than the band it stands on has no shoulders.
      const across = Math.hypot(onOuter[0] - onInner[0], onOuter[1] - onInner[1]);
      const shoulders = across < 2 * wing;
      return {
        outer: shoulders ? out : onOuter,
        tip: onEllipseAt(middle, ...mid, to),
        inner: shoulders ? back : onInner,
        onOuter,
        onInner,
      };
    };
    const round = (from: number, to: number, way: number): number => {
      const by = ((((to - from) * way) % 360) + 360) % 360;
      return by * way;
    };

    const last = headAt(foot, end + ahead);
    const text = box.insideEllipse(...outer);
    if (!both) {
      const from = onEllipseAt(middle, ...outer, start);
      const back = seen(last.onInner);
      return {
        paths: [
          box
            .pen()
            .move(...from)
            .arc(...outer, start, round(start, seen(last.onOuter), turn))
            .line(last.outer, last.tip, last.inner, last.onInner)
            .arc(...inner, back, -round(start, back, turn))
            .close()
            .path(),
        ],
        text,
      };
    }
    // The other head has the band meet it at as many degrees from its foot.
    const [b, c] = [seen(last.onOuter), seen(last.onInner)];
    const [a, d] = [start + end - b, start + end - c];
    const first = headAt(onEllipseAt(middle, ...mid, start), start - ahead, [
      onEllipseAt(middle, ...outer, a),
      onEllipseAt(middle, ...inner, d),
    ]);
    return {
      paths: [
        box
          .pen()
          .move(...first.tip)
          .line(first.outer, first.onOuter)
          .arc(...outer, a, round(a, b, turn))
          .line(last.outer, last.tip, last.inner, last.onInner)
          .arc(...inner, c, -round(d, c, turn))
          .line(first.onInner, first.inner)
          .close()
          .path(),
      ],
      text,
    };
  };

/** §20.1.10.55 — the arrows that run round. */
export const ROUND_ARROWS: Readonly<Record<string, PresetDrawing>> = {
  curvedRightArrow: curved('right'),
  curvedLeftArrow: curved('left'),
  curvedUpArrow: curved('up'),
  curvedDownArrow: curved('down'),
  circularArrow: circular(1, false),
  leftCircularArrow: circular(-1, false),
  leftRightCircularArrow: circular(1, true),
};
