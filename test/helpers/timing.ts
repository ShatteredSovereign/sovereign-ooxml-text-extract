/**
 * Load-tolerant timing for linearity tests.
 *
 * A fixed wall-clock budget (for example "under 1000 ms") fails when the machine
 * is busy with other test workers, even though the code is still linear. So a
 * linearity test compares a large input with a smaller one: a linear algorithm
 * takes roughly the size ratio, a quadratic one takes roughly its square.
 *
 * Other work on the machine does not slow every run equally, so the small and
 * large inputs are timed alternately, several times, and the smallest ratio of a
 * pair is used. A pair in which both runs were slowed by the same amount gives a
 * fair ratio, and quadratic growth makes every pair's ratio large.
 */

/** Milliseconds `fn` takes to run once. */
function timeMs(fn: () => unknown): number {
  const start = performance.now();
  fn();
  return performance.now() - start;
}

/** Milliseconds the fastest of `runs` calls to `fn` takes, after one warm-up call. */
export function fastestMs(fn: () => unknown, runs = 3): number {
  timeMs(fn);
  let best = Number.POSITIVE_INFINITY;
  for (let i = 0; i < runs; i++) best = Math.min(best, timeMs(fn));
  return best;
}

/** The result of timing a small and a large input alternately. */
export interface Scaling {
  /** Fastest time of the small input, in milliseconds. */
  readonly smallMs: number;
  /** Fastest time of the large input, in milliseconds. */
  readonly largeMs: number;
  /** Smallest large/small ratio among the paired runs. */
  readonly ratio: number;
}

/** Times `small` and `large` alternately, `pairs` times, after one warm-up of each. */
export function measureScaling(small: () => unknown, large: () => unknown, pairs = 7): Scaling {
  timeMs(small);
  timeMs(large);
  let smallMs = Number.POSITIVE_INFINITY;
  let largeMs = Number.POSITIVE_INFINITY;
  let ratio = Number.POSITIVE_INFINITY;
  for (let i = 0; i < pairs; i++) {
    const s = timeMs(small);
    const l = timeMs(large);
    smallMs = Math.min(smallMs, s);
    largeMs = Math.min(largeMs, l);
    ratio = Math.min(ratio, l / Math.max(s, 0.01));
  }
  return { smallMs, largeMs, ratio };
}

/**
 * Largest acceptable ratio when the large input does `sizeRatio` times the work:
 * 3x over linear growth. Quadratic growth on a 4x input is about 16x.
 */
export function linearRatioLimit(sizeRatio: number): number {
  return sizeRatio * 3;
}

/** A readable summary of a scaling measurement for assertion messages. */
export function describeScaling(s: Scaling): string {
  return `small ${s.smallMs.toFixed(1)} ms, large ${s.largeMs.toFixed(1)} ms, best ratio ${s.ratio.toFixed(1)}`;
}

/**
 * Generous ceiling for one hostile input, in milliseconds. It only catches a
 * hang or runaway blow-up; the scaling check is what catches quadratic growth.
 */
export const HOSTILE_CEILING_MS = 15_000;

/** Timeout for a linearity test, in milliseconds: generous, because it runs many timed repetitions. */
export const SCALING_TEST_TIMEOUT_MS = 120_000;
