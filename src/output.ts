/**
 * Turning the text of each part into the returned text: joining, tidying blank
 * lines and applying the output limit.
 *
 * Internal module: not exported from the package entry point.
 *
 * @packageDocumentation
 */

/** The final text, and whether the output limit cut it short. */
export interface AssembledText {
  text: string;
  truncated: boolean;
}

/** True when `unit` is the first half of a surrogate pair. */
function isHighSurrogate(unit: number): boolean {
  return unit >= 0xd800 && unit <= 0xdbff;
}

/**
 * The first `limit` UTF-16 code units of `text`, shortened by one more unit when
 * the cut would fall between the halves of a surrogate pair, so the result is
 * always well-formed and never longer than `limit`.
 */
function cutAt(text: string, limit: number): string {
  const cut = limit > 0 && isHighSurrogate(text.charCodeAt(limit - 1)) ? limit - 1 : limit;
  return text.slice(0, cut);
}

/**
 * Join part texts with newlines, collapse runs of blank lines to one, trim blank
 * lines from both ends, and cut the result to `maxChars` UTF-16 code units
 * (`string.length`, the unit `String.prototype.slice` uses) without splitting an emoji
 * or other astral character. A negative limit behaves as zero.
 *
 * @param chunks - The text of each part, in reading order.
 * @param maxChars - The output limit, or `undefined` for none.
 */
export function assembleText(chunks: readonly string[], maxChars: number | undefined): AssembledText {
  const joined = chunks.join("\n").replace(/\n{3,}/g, "\n\n").replace(/^\n+|\n+$/g, "");
  if (maxChars === undefined) return { text: joined, truncated: false };
  const limit = Math.max(0, Math.floor(maxChars));
  return joined.length > limit ? { text: cutAt(joined, limit), truncated: true } : { text: joined, truncated: false };
}
