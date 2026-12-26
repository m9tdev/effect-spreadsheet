/**
 * One pass over a worksheet part for its layout: hidden columns
 * (`<cols><col min max hidden>`), merged ranges (`<mergeCells>`) and the
 * declared dimension. Cell data is tokenized but not collected, so the cost
 * is linear in the part's bytes and the memory in the spans and merges.
 *
 * The part is read through the rows reader's rules table (`sheetRules`),
 * so the layout elements are those outside the sheet data (a `<col>` only
 * inside a `<cols>`), and a nesting
 * the rows reader rejects (a `<row>` inside a row, a `<sheetData>` inside
 * the sheet data) is MalformedFile here too.
 *
 * The layout is collected by the shared `LayoutBuilder`, which holds its
 * limits: `<col>` elements count against `maxColumns` (a sheet has at most
 * that many columns to describe), merges against `maxCellsPerSheet`.
 *
 * @internal
 */
import { Effect, type Stream } from "effect"
import type { SpreadsheetError } from "../../SpreadsheetError.ts"
import type { Limits } from "../../SpreadsheetLimits.ts"
import type { SheetDetails } from "../../Workbook.ts"
import { parseRange } from "../refs.ts"
import { LayoutBuilder } from "../sheet/layout.ts"
import { parse } from "../xml/parse.ts"
import * as Attr from "../xml/attributes.ts"
import { rulesHandler } from "../xml/rules.ts"
import type { XmlAttributes } from "../xml/tokenizer.ts"
import { malformed, NINE_DIGITS } from "./parts.ts"
import { sheetRules } from "./sheetRules.ts"

/** The code for one layout element, given its start tag's attributes: an error stops the details pass there. */
export type LayoutElement = (attributes: XmlAttributes) => SpreadsheetError | undefined

/**
 * The details pass's code for each layout element of worksheet `part`,
 * collecting into `layout`. A rows pass runs the same code over the same
 * elements (`LayoutTap`), so what it keeps is what this pass gives.
 */
export const layoutElements = (part: string, layout: LayoutBuilder): {
  readonly dimension: LayoutElement
  readonly col: LayoutElement
  readonly mergeCell: LayoutElement
} => ({
  dimension: (attributes) => {
    const ref = Attr.string(attributes, "ref")
    const range = ref === undefined ? undefined : parseRange(ref)
    if (range !== undefined) layout.dimension(range)
    return undefined
  },
  col: (attributes) => {
    const counted = layout.columnRecord()
    if (counted !== undefined) return counted
    if (!Attr.bool(attributes, "hidden")) return undefined
    // a hidden span needs both ends: a missing or bad one is MalformedFile
    const min = Attr.uint(attributes, "min", NINE_DIGITS)
    const max = Attr.uint(attributes, "max", NINE_DIGITS)
    if (typeof min !== "number" || typeof max !== "number" || min === 0) return malformed("bad <col> range", part)
    // a reversed span hides nothing; the part at or past maxColumns is dropped
    layout.hideColumns(min - 1, max - 1)
    return undefined
  },
  mergeCell: (attributes) => {
    const ref = Attr.string(attributes, "ref")
    const range = ref === undefined ? undefined : parseRange(ref)
    if (range === undefined) return malformed(`bad merge range ${JSON.stringify((ref ?? "").slice(0, 40))}`, part)
    return layout.merge(range)
  }
})

export const sheetDetails = (
  bytes: Stream.Stream<Uint8Array, SpreadsheetError>,
  part: string,
  limits: Limits
): Effect.Effect<SheetDetails, SpreadsheetError> =>
  Effect.suspend(() => {
    const layout = new LayoutBuilder(limits)
    const elements = layoutElements(part, layout)
    // the rows reader's table, so a part the rows fail on as malformed fails here too
    const handler = rulesHandler(sheetRules(part, {
      // cell data isn't layout
      cell: { open: () => "skip" },
      dimension: { open: elements.dimension },
      col: { open: elements.col },
      mergeCell: { open: elements.mergeCell }
    }))
    return Effect.map(parse(bytes, handler, limits, part), () => layout.result())
  })
