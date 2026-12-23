// Arrays in formulas: a range taken whole, and an operator or a function of single
// values worked out for each of its cells. An array formula works so throughout,
// and `SUMPRODUCT` with what it is given.

import type { EvalContext } from '@/excel/formula/context';
import type { FValue, Scalar } from '@/excel/formula/value';

import { MAX_COL, MAX_ROW } from '@/excel/formula/parser';
import { deref, err, refGet } from '@/excel/formula/value';

type Rows = Extract<FValue, { t: 'arr' }>;

/** How many cells an array may be worked out over. */
const MAX_ARRAY = 200_000;

/**
 * Work something out once, or, where one of the values is an array, for each of
 * its elements: a single value, row or column goes with every element of the
 * others along the side it does not have.
 *
 * @param values The operands or arguments.
 * @param ctx    The evaluation context.
 * @param array  Whether a range is an array here, not one cell of it.
 * @param apply  What is worked out of single values.
 * @returns Its result, or the array of them.
 */
export function lifted(
  values: ReadonlyArray<FValue>,
  ctx: EvalContext,
  array: boolean | undefined,
  apply: (values: ReadonlyArray<FValue>) => FValue,
): FValue {
  const given = array ? values.map((v) => arrayOf(v, ctx)) : values;
  const arrays = given.filter((v): v is Rows => v.t === 'arr');
  if (arrays.length === 0) return apply(given);
  const height = Math.max(...arrays.map((v) => v.rows.length));
  const width = Math.max(...arrays.map((v) => v.rows[0]?.length ?? 0));
  if (height * width > MAX_ARRAY) {
    ctx.unread?.(`an array of more than ${MAX_ARRAY} cells`);
    return err('#VALUE!');
  }
  // Two whole columns are as long as their sheets are full, and those may differ.
  if (arrays.some((v) => v.cut && (v.rows.length !== height || v.rows[0]!.length !== width))) {
    ctx.unread?.('whole columns of different sheets');
  }
  const at = (v: FValue, r: number, c: number): FValue => {
    if (v.t !== 'arr') return v;
    const row = v.rows[v.rows.length === 1 ? 0 : r];
    return row?.[row.length === 1 ? 0 : c] ?? err('#N/A');
  };
  const rows: Array<Array<Scalar>> = [];
  for (let r = 0; r < height; r++) {
    const row: Array<Scalar> = [];
    for (let c = 0; c < width; c++) {
      row.push(deref(apply(given.map((v) => at(v, r, c))), ctx));
    }
    rows.push(row);
  }
  return { t: 'arr', rows };
}

/**
 * The cells of a range as an array; any other value as it is. Of whole columns
 * and rows only what the sheet fills.
 *
 * @param v   The value.
 * @param ctx The evaluation context.
 * @returns The array.
 */
export function arrayOf(v: FValue, ctx: EvalContext): FValue {
  if (v.t !== 'ref') return v;
  const { r0, c0, r1, c1 } = v.rect;
  if (r0 === r1 && c0 === c1) return refGet(v.sheet, ctx, r0, c0);
  const last = ctx.lastCell?.(v.sheet);
  const bottom = r0 === 0 && r1 === MAX_ROW ? Math.max(0, last?.row ?? r1) : r1;
  const right = c0 === 0 && c1 === MAX_COL ? Math.max(0, last?.col ?? c1) : c1;
  if ((bottom - r0 + 1) * (right - c0 + 1) > MAX_ARRAY) {
    ctx.unread?.(`an array of more than ${MAX_ARRAY} cells`);
    return err('#VALUE!');
  }
  const rows: Array<Array<Scalar>> = [];
  for (let r = r0; r <= bottom; r++) {
    const row: Array<Scalar> = [];
    for (let c = c0; c <= right; c++) row.push(refGet(v.sheet, ctx, r, c));
    rows.push(row);
  }
  return { t: 'arr', rows, ...(bottom < r1 || right < c1 ? { cut: true as const } : {}) };
}
