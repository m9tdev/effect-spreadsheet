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
 * The sheet data is most of the part and none of the layout, so runs of
 * rows and cells of the usual shapes are passed over by a pattern
 * (`XmlElement.skipRuns`) rather than tokenized tag by tag: see `RUNS`.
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
import { RUN_WINDOW, type Runs } from "../xml/tokenizer.ts"
import { malformed, NINE_DIGITS } from "./parts.ts"
import { sheetRules } from "./sheetRules.ts"

/** A double-quoted attribute value with no reference (`&`) and no `<`. */
const VALUE = `"[^"<&]*"`
/** Text with no reference and no markup. */
const TEXT = `[^<&]*`
/** Whitespace between elements. */
const SPACE = `[ \\t\\n\\r]*`
/** Each of the attributes at most once, in this order, one space before each. */
const attributes = (names: ReadonlyArray<string>): string => names.map((name) => `(?: ${name}=${VALUE})?`).join("")

/**
 * The characters of a part read tag by tag before the patterns are tried:
 * their first tries compile them (about 0.7 ms for the two in Node 24),
 * as long as reading about half that many characters takes.
 */
const RUNS_FROM = 131_072

/** The most attributes a tag of the patterns has: those of `<row>`. */
const RUN_ATTRIBUTES = 13
/**
 * The most cells of a row the rows pattern takes. A row with more is
 * opened as usual and its cells are passed over at the row level, so a try
 * on a wide row gives up after 16 cells rather than a window.
 */
const ROW_CELLS = 16

const CELL = `<c${attributes(["r", "s", "t", "cm", "vm", "ph"])}(?: ?\\/>|>` +
  `(?:<f${attributes(["t", "ref", "ca", "si"])}(?: ?\\/>|>${TEXT}<\\/f>))?` +
  `(?:<v>${TEXT}<\\/v>|<is><t(?: xml:space="preserve")?>${TEXT}<\\/t><\\/is>)?<\\/c>)`
const ROW = `<row${
  attributes([
    "r", "spans", "s", "customFormat", "ht", "hidden", "customHeight", "outlineLevel", "collapsed", "thickTop",
    "thickBot", "ph", "x14ac:dyDescent"
  ])
}(?: ?\\/>|>(?:${SPACE}${CELL}){0,${ROW_CELLS}}${SPACE}<\\/row>)`

/**
 * Runs of rows (in the sheet data) and of cells (in a row) of the shapes
 * spreadsheet writers use: unprefixed names, double-quoted attributes from
 * a fixed list in schema order, a cell's `<f>`, `<v>` or `<is><t>`, and no
 * references, comments or CDATA. What they match is what `skipRuns`
 * needs:
 * - well-formed, with unique attribute names and nothing to decode; each
 *   value, text and tag lies in the window, so within `maxStringLength`
 *   when that is at least `RUN_WINDOW`; at most 13 attributes a tag; at
 *   most 4 levels below the sheet data (`<row><c><is><t>`), 3 below a row;
 * - elements whose rules here have no effect: rows and the cells this
 *   pass skips; no `<sheetData>` and no `<row>` inside a row (the
 *   forbidden nestings of `sheetRules` are never in a run), no `mc:`
 *   branch and no `<extLst>`.
 * A rule that reads a row or a cell, or forbids something a run can hold,
 * must change the patterns with it (the differential test in
 * test/xlsx-details-runs.test.ts reads runs both ways).
 *
 * Each is linear in what it examines: every quantifier is over a character
 * class that what follows it can't start with (`"`, `<`), or over a group
 * that starts with a literal (`<c`, `<row`, ` name=`) and matches a string
 * one way at most; alternatives differ within their first two characters.
 * So a failed try backtracks over each character a bounded number of
 * times, and a run's earlier items aren't tried again.
 */
export const RUNS: { readonly rows: Runs; readonly cells: Runs } = {
  rows: { lead: "<row", pattern: new RegExp(`(?:${SPACE}${ROW})+`, "y"), depth: 4, from: RUNS_FROM },
  cells: { lead: "<c", pattern: new RegExp(`(?:${SPACE}${CELL})+`, "y"), depth: 3, from: RUNS_FROM }
}

/** Whether the limits leave the patterns room: a run's values and tags within `maxStringLength`, its tags within `maxXmlAttributes`. */
const runsFit = (limits: Limits): boolean =>
  limits.maxStringLength >= RUN_WINDOW && limits.maxXmlAttributes >= RUN_ATTRIBUTES

export const sheetDetails = (
  bytes: Stream.Stream<Uint8Array, SpreadsheetError>,
  part: string,
  limits: Limits
): Effect.Effect<SheetDetails, SpreadsheetError> =>
  Effect.suspend(() => {
    const layout = new LayoutBuilder(limits)
    const runs = runsFit(limits)
    // the rows reader's table, so a part the rows fail on as malformed fails here too
    const handler = rulesHandler(sheetRules(part, {
      // rows and cells aren't layout: runs of them are passed over (see
      // RUNS): a rule on a row or a cell here must be matched there
      ...(runs
        ? {
          sheetData: { open: (_, element) => element.skipRuns(RUNS.rows) },
          row: { open: (_, element) => element.skipRuns(RUNS.cells) }
        }
        : {}),
      // cell data isn't layout
      cell: { open: () => "skip" },
      dimension: {
        open: (attributes) => {
          const ref = Attr.string(attributes, "ref")
          const range = ref === undefined ? undefined : parseRange(ref)
          if (range !== undefined) layout.dimension(range)
        }
      },
      col: {
        open: (attributes) => {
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
        }
      },
      mergeCell: {
        open: (attributes) => {
          const ref = Attr.string(attributes, "ref")
          const range = ref === undefined ? undefined : parseRange(ref)
          if (range === undefined) return malformed(`bad merge range ${JSON.stringify((ref ?? "").slice(0, 40))}`, part)
          return layout.merge(range)
        }
      }
    }))
    return Effect.map(parse(bytes, handler, limits, part), () => layout.result())
  })
