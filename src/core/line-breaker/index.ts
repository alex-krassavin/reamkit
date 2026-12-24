export { FORBIDDEN_BREAK, FORCED_BREAK, breakLines } from '@/core/line-breaker/knuth-plass';
export { greedyBreakLines } from '@/core/line-breaker/greedy';
export type { SqueezedBy } from '@/core/line-breaker/greedy';
export { splitCjkSegment, cjkBreakBetween, isCjkWide } from '@/core/line-breaker/cjk';
export type {
  Item,
  BoxItem,
  GlueItem,
  PenaltyItem,
  BreakResult,
  LineMeasure,
} from '@/core/line-breaker/knuth-plass';
