/**
 * The format-neutral layout collector: a sheet's hidden columns, merged
 * ranges and declared dimension (`SheetDetails`), with their limits. A
 * format's details reader decodes its records or elements and hands them
 * over; cost and memory go with the spans and merges given.
 *
 * Limits: column-description records count against `maxColumns` (a sheet
 * has at most that many columns to describe), hidden or not; merges
 * against `maxCellsPerSheet`.
 *
 * @internal
 */
import { LimitExceeded, type SpreadsheetError } from "../../SpreadsheetError.ts"
import type { Limits } from "../../SpreadsheetLimits.ts"
import type { ColumnSpan, Range, SheetDetails } from "../../Workbook.ts"

/** Sorts spans and merges overlapping or adjacent ones. */
export const mergeSpans = (spans: ReadonlyArray<ColumnSpan>): Array<ColumnSpan> => {
  const sorted = [...spans].sort((a, b) => a.first - b.first)
  const out: Array<{ first: number; last: number }> = []
  // progress: one span per iteration
  for (const span of sorted) {
    const last = out[out.length - 1]
    if (last !== undefined && span.first <= last.last + 1) last.last = Math.max(last.last, span.last)
    else out.push({ first: span.first, last: span.last })
  }
  return out
}

export class LayoutBuilder {
  private readonly hidden: Array<ColumnSpan> = []
  private readonly merges: Array<Range> = []
  private columnRecords = 0
  private declared: Range | undefined
  private readonly limits: Limits

  constructor(limits: Limits) {
    this.limits = limits
  }

  /** One column-description record, hidden or not: fails past `maxColumns` of them. */
  columnRecord(): SpreadsheetError | undefined {
    const max = this.limits.maxColumns
    if (++this.columnRecords > max) return new LimitExceeded({ limit: "maxColumns", max, actual: this.columnRecords })
    return undefined
  }

  /** Columns `first`..`last` (0-based) are hidden; the part at or past `maxColumns` is dropped. */
  hideColumns(first: number, last: number): void {
    const end = Math.min(last, this.limits.maxColumns - 1)
    if (first <= end) this.hidden.push({ first, last: end })
  }

  /** A merged range: fails past `maxCellsPerSheet` of them. */
  merge(range: Range): SpreadsheetError | undefined {
    const merges = this.merges
    const max = this.limits.maxCellsPerSheet
    if (merges.length >= max) return new LimitExceeded({ limit: "maxCellsPerSheet", max, actual: merges.length + 1 })
    merges.push(range)
    return undefined
  }

  /** The declared dimension; a later one replaces it. */
  dimension(range: Range): void {
    this.declared = range
  }

  /** The layout: hidden columns as sorted, merged spans; merges in the order given. */
  result(): SheetDetails {
    const dimension = this.declared
    return {
      hiddenColumns: mergeSpans(this.hidden),
      merges: this.merges,
      ...(dimension === undefined ? {} : { dimension })
    }
  }
}

/**
 * The most layout elements a rows pass keeps for a later details call
 * (`LayoutTap`): column records, merges and dimensions, counted together.
 */
export const KEPT_LAYOUT_ELEMENTS = 4096

/**
 * What a rows pass kept of a sheet's layout: the builder that got the
 * details pass's calls (its `result` is what a details pass would give,
 * made when details are asked for), and the elements it took.
 */
export interface KeptLayout {
  readonly builder: LayoutBuilder
  readonly elements: number
}

/**
 * A sheet's layout, collected while a rows pass reads its part, so a later
 * details call with the same limits needn't read the part again.
 *
 * The rows pass hands each layout element it meets to `element`, with the
 * details pass's own code for it (the same function, over the same element,
 * into `layout`, a `LayoutBuilder` with the rows pass's limits). So the
 * builder gets the calls a details pass would make, in document order. The
 * tap gives up, and keeps nothing, at the first element whose code fails:
 * the details pass would stop with that error there, so details read the
 * part again and fail on their own. It gives up as well past
 * `KEPT_LAYOUT_ELEMENTS` elements, so it holds at most that many spans and
 * merges, plus one dimension. Its `result` counts only when the rows pass
 * read the whole part without an error (see package.ts).
 */
export class LayoutTap {
  readonly layout: LayoutBuilder
  private elements = 0
  private keeping = true

  constructor(limits: Limits) {
    this.layout = new LayoutBuilder(limits)
  }

  /** One layout element, `input`: `read` is the details pass's code for it, run into `layout`. */
  element<A>(read: (input: A) => SpreadsheetError | undefined, input: A): undefined {
    if (!this.keeping) return undefined
    if (++this.elements > KEPT_LAYOUT_ELEMENTS || read(input) !== undefined) this.keeping = false
    return undefined
  }

  /** What was kept: the builder and the elements met, or undefined if the tap gave up. The builder gets no more calls. */
  result(): KeptLayout | undefined {
    return this.keeping ? { builder: this.layout, elements: this.elements } : undefined
  }
}
