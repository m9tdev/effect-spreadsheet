/**
 * Strings of their own, for values a reader keeps.
 *
 * V8 makes a slice of a string (`slice`, `substring`, `trim`, a regex match)
 * of 13 characters or more a view into its parent, not a copy. The XML
 * tokenizer takes its values out of the decoded piece of a part (one chunk of
 * the inflated bytes, often 64 KiB), so each value it gives keeps that whole
 * piece alive, markup included, for as long as the value lives: a kept
 * shared-string table holds the whole text of sharedStrings.xml, and an app
 * that keeps a sheet's rows holds the whole text of its part.
 *
 * JavaScript has no call that flattens a string. A JSON round trip of many
 * values at once is the cheapest copy we measured that leaves no link to the
 * parent: `JSON.parse` builds every string anew. Concatenation and
 * `join`/`split` still kept most of the parents alive.
 *
 * @internal
 */

/** Shorter slices are copied by V8 itself: they never keep their parent alive. */
export const SLICE_MIN_LENGTH = 13

/**
 * Copies of `values`, in order, none of them a view into another string. Exact
 * for every string, lone surrogates included (`JSON.stringify` escapes them).
 * Its peak memory is a few times the values' total length: callers copy a
 * bounded batch at a time.
 */
export const ownedCopies = (values: ReadonlyArray<string>): Array<string> =>
  JSON.parse(JSON.stringify(values)) as Array<string>

/**
 * Whether `values`, completed in a piece of `piece` bytes (at least its
 * characters), are worth copying: only when the views among them (values
 * of SLICE_MIN_LENGTH characters or more) cover less than half of it. A
 * copy costs time in proportion to the values' length, and skipping it
 * wastes the part of the piece they don't cover. So when the copy is
 * skipped, the text kept alive is at most twice the views' length. A value
 * that ends where its piece ends is completed only in the next piece, and
 * keeps the earlier piece alive: with pieces of one size (as the zip
 * reader gives them), the bound is then 4 times. Short values in
 * markup-heavy pieces, which pin many times their own size, are still
 * copied, and parts made mostly of long text skip the copy.
 */
export const worthCopying = (values: ReadonlyArray<string>, piece: number): boolean => {
  let views = 0
  // progress: k up to values.length
  for (let k = 0; k < values.length; k++) {
    const length = values[k]!.length
    if (length >= SLICE_MIN_LENGTH) views += length
  }
  return views > 0 && views * 2 < piece
}
