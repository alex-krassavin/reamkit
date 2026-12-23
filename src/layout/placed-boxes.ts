// §20.4.2.3 `wp:anchor @allowOverlap`, §17.4.56 `w:tblOverlap` and VML's
// `o:allowoverlap` — where a drawing or a floating table stands that may not
// overlap another, or that comes upon one that may not.

/** What stands on a page already, or is about to. */
export interface PlacedBox {
  readonly x0: number;
  readonly x1: number;
  readonly topYUp: number;
  readonly bottomYUp: number;
  /** Whether text goes round it. One in front of or behind the text meets only its like. */
  readonly wrapped: boolean;
  /** Whether it may overlap no other. */
  readonly noOverlap: boolean;
  readonly table: boolean;
  /** The paragraph it hangs off. */
  readonly owner?: unknown;
  /** Whether it stands in the page's header or footer, and what comes on it in the body. */
  readonly ofBand?: true;
}

/** The edges of the paper, y-up. */
export interface Paper {
  readonly leftPt: number;
  readonly rightPt: number;
  readonly topYUp: number;
  readonly bottomYUp: number;
}

/** How far a box is moved: to the right, and up. */
export interface Shift {
  readonly rightPt: number;
  readonly upPt: number;
}

const STAYS: Shift = { rightPt: 0, upPt: 0 };
/** Boxes that share no more than this only touch. */
const TOUCH_PT = 0.01;
/** How far one goes down at a time that is hardly a line high. */
const LEAST_STEP_PT = 1;

/**
 * Where a box goes for those placed before it. Measured in Word for Mac (our
 * probes ovl, ovm, ovn, ovo and ovq in .git/wip-wsym/ovl, 121 cases in modes 14
 * and 15): it is enough that one of the two may not overlap; the later one moves,
 * whichever it is and whatever their z-order, paragraphs or distances. One of the
 * body moves for one of the header too, but up to mode 14 only where it may not
 * overlap itself, or one before it in the body may not.
 *
 * It goes to the right, flush with what is in its way and on past the next, as
 * far as the paper reaches, and from mode 15 on else to the left. Where neither
 * has room it goes down, and looks beside it again: from mode 15 on to the
 * nearest foot of what is in its way, up to mode 14 by its own height, and up
 * again to that foot where it has not gone aside. Up to mode 14 it goes over the
 * paper's foot too; from mode 15 on it goes up instead.
 *
 * LibreOffice (the same files) moves only one that may not overlap itself, only
 * down, a drawing under those of its own paragraph and a table under the tables
 * before it in the body, and holds it on the paper.
 *
 * @param box           The box where its anchor sets it.
 * @param placed        Those placed before it on its page.
 * @param paper         The paper's edges.
 * @param rules         Whose rules.
 * @param rules.upTo2010      Whether the document is of compatibility mode 14 or less.
 * @param rules.byLibreOffice Whether LibreOffice sets it.
 * @returns How far it moves.
 */
export function clearOfPlaced(
  box: PlacedBox,
  placed: ReadonlyArray<PlacedBox>,
  paper: Paper,
  rules: { readonly upTo2010: boolean; readonly byLibreOffice: boolean },
): Shift {
  const { byLibreOffice, upTo2010 } = rules;
  if (byLibreOffice && !(box.noOverlap && box.wrapped)) return STAYS;
  const mindsBand = !upTo2010 || placed.some((o) => o.noOverlap && !o.ofBand);
  const others = placed.filter(
    (o) =>
      o.wrapped === box.wrapped &&
      (byLibreOffice
        ? o.table === box.table && (box.table ? !o.ofBand : o.owner === box.owner)
        : box.noOverlap || (o.noOverlap && (mindsBand || !o.ofBand))),
  );
  if (others.length === 0) return STAYS;
  // By LibreOffice one meets what it touches at its side too.
  const side = byLibreOffice ? -TOUCH_PT : TOUCH_PT;
  const met = ({ rightPt, upPt }: Shift): ReadonlyArray<PlacedBox> =>
    others.filter(
      (o) =>
        box.x0 + rightPt < o.x1 - side &&
        box.x1 + rightPt > o.x0 + side &&
        box.topYUp + upPt > o.bottomYUp + TOUCH_PT &&
        box.bottomYUp + upPt < o.topYUp - TOUCH_PT,
    );
  if (met(STAYS).length === 0) return STAYS;
  if (byLibreOffice) {
    let upPt = 0;
    for (let inWay = met(STAYS); inWay.length > 0; inWay = met({ rightPt: 0, upPt })) {
      upPt = lowest(inWay) - box.topYUp;
    }
    return { rightPt: 0, upPt: Math.min(0, Math.max(upPt, paper.bottomYUp - box.bottomYUp)) };
  }
  // The place beside those in the way at a height, past the next in it too.
  const beside = (upPt: number, toLeft: boolean): Shift | undefined => {
    let rightPt = 0;
    for (;;) {
      const inWay = met({ rightPt, upPt });
      if (inWay.length === 0) return { rightPt, upPt };
      rightPt = toLeft
        ? Math.min(...inWay.map((o) => o.x0)) - box.x1
        : Math.max(...inWay.map((o) => o.x1)) - box.x0;
      if (box.x0 + rightPt < paper.leftPt - TOUCH_PT) return undefined;
      if (box.x1 + rightPt > paper.rightPt + TOUCH_PT) return undefined;
    }
  };
  let upPt = 0;
  let passed: ReadonlyArray<PlacedBox> = [];
  const stepPt = Math.max(box.topYUp - box.bottomYUp, LEAST_STEP_PT);
  for (;;) {
    const inWay = met({ rightPt: 0, upPt });
    // Up again to what it has gone down past.
    if (inWay.length === 0) return { rightPt: 0, upPt: lowest(passed) - box.topYUp };
    const side = beside(upPt, false) ?? (upTo2010 ? undefined : beside(upPt, true));
    if (side) return side;
    upPt = upTo2010 ? upPt - stepPt : Math.max(...inWay.map((o) => o.bottomYUp)) - box.topYUp;
    if (!upTo2010 && box.bottomYUp + upPt < paper.bottomYUp - TOUCH_PT) break;
    passed = inWay;
  }
  upPt = 0;
  for (let inWay = met(STAYS); inWay.length > 0; inWay = met({ rightPt: 0, upPt })) {
    upPt = Math.max(...inWay.map((o) => o.topYUp)) - box.bottomYUp;
    if (box.topYUp + upPt > paper.topYUp + TOUCH_PT) return STAYS;
  }
  return { rightPt: 0, upPt };
}

/** The foot of the lowest of these. */
const lowest = (boxes: ReadonlyArray<PlacedBox>): number =>
  Math.min(...boxes.map((o) => o.bottomYUp));
