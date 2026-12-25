/**
 * Worksheet part -> rows, streamed: the part is inflated and tokenized
 * piece by piece, and the rows a piece completes are emitted with it. The
 * archive hands the part over in pieces of at most 64 KiB, each after a
 * yield to the event loop, so the work between emissions is bounded.
 *
 * - Rows come in document order; `<row r>` gives the index, else the first
 *   cell's reference, else the previous row + 1. Rows without cells are
 *   emitted too; rows the file leaves out are not (rows are sparse).
 *   Hidden rows (`hidden="1"`) are emitted with `hidden: true`.
 * - Row indexes must go up: a row whose index is the same as or below the
 *   previous row's, or a cell whose reference names another row than its
 *   own, is MalformedFile. Rows are streamed, so a row already emitted
 *   can't be merged with a later one.
 * - Rows and cells are found by the worksheet rules table (`sheetRules`),
 *   which `sheetDetails` shares: a `<row>` anywhere in the sheet data, a
 *   `<c>` anywhere in a row. A `<row>` inside a row, or a `<sheetData>`
 *   inside the sheet data, is MalformedFile: it can't be read without
 *   dropping the open row's cells or the rows after it.
 * - Cells: `<c r>` gives the column, else the previous cell's + 1. A row
 *   whose cells are out of order is sorted, keeping the last of duplicates.
 *   An unsorted row is compacted that way as soon as it holds more than
 *   2 x `maxColumns` cells, so repeated columns don't pile up (a row holds
 *   at most that many cells, and the sorting work is amortized).
 * - Values by type (`t`): shared string (`s`), inline string, formula
 *   string (`str`), boolean, error, ISO date (`d`) and number (default).
 *   A number whose style has a date format becomes a `Date` (1900 or 1904
 *   system), unless it is outside Excel's date range. Cells without a value
 *   are `Empty` (with their formula, if any). The type decides where the
 *   value is: `<is>` for an inline string (else its `<v>`), `<v>` for the
 *   others. Only a cell's first `<v>`, `<f>` and `<is>` count, and only its
 *   direct children: elements nested deeper (in an `<extLst>`) are skipped.
 * - Cells of the usual shape (`<c r="B7" s="3" t="s"><v>12</v></c>`) are
 *   read whole, in place (`CellScan`), when all of one lies within a
 *   piece, short of its last few characters: decoded and added as the
 *   rules would, without the tokenizer's events for them. Any other cell,
 *   or one whose reading would fail or reach a limit, is read through the
 *   rules, which give the error. The rows, errors and work are the same
 *   either way.
 * - Likewise, a row's start tag in the sheet data is read in place
 *   (`RowScan`) when it is of the usual shape, whatever attributes the
 *   rules don't read it has (LibreOffice writes seven on every row): only
 *   its `r` and `hidden` are handed on to the rules.
 * - Nothing is sized by the declared `<dimension>`; cost follows the cells
 *   present. Limits: row and column indexes, rows and cells per sheet,
 *   string lengths, and the XML limits.
 * - On an error (malformed input, a limit), the rows completed before it
 *   come out first, then the stream fails with it. So the rows seen before
 *   the error don't depend on where the input is split into pieces.
 *
 * @internal
 */
import type { Stream } from "effect"
import * as Cell from "../../Cell.ts"
import { LimitExceeded, MalformedFile, type SpreadsheetError } from "../../SpreadsheetError.ts"
import type { Limits } from "../../SpreadsheetLimits.ts"
import type { Row } from "../../Workbook.ts"
import { decoded, step } from "../decode.ts"
import { type CellStyles, numberCell, type NumberFormat, withNumFmt } from "../numFmt.ts"
import { ownedCopies, SLICE_MIN_LENGTH, worthCopying } from "../owned.ts"
import { parseCellRef } from "../refs.ts"
import { RowBuilder } from "../sheet/rows.ts"
import { xmlDecoder } from "../xml/parse.ts"
import * as Attr from "../xml/attributes.ts"
import { type Opened, rulesHandler } from "../xml/rules.ts"
import type { ChildReader, ChildScope, XmlAttributes, XmlHandler } from "../xml/tokenizer.ts"
import { CellScan } from "./cellScan.ts"
import { malformed, NINE_DIGITS, RichString } from "./parts.ts"
import { RowScan } from "./rowScan.ts"
import { sheetRules } from "./sheetRules.ts"

export interface SheetContext {
  readonly part: string
  readonly strings: ReadonlyArray<string> | undefined
  readonly styles: CellStyles
  readonly date1904: boolean
  readonly limits: Limits
}

/** The largest number with at most ten digits: a longer row number is past any row limit. */
const TEN_DIGITS = 9_999_999_999

/** xsd:double as Excel writes it (no hex, no INF/NaN). */
const DOUBLE = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/
/** xsd:dateTime / date, with or without a zone (no zone: taken as UTC wall clock). */
const ISO_DATE = /^\d{4}-\d{2}-\d{2}(?:T\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?(?:Z|[+-]\d{2}:\d{2})?)?$/

/** The cells the cell path may leave to the rules before it stops (see `SheetRows.wholeCellsLeft`). */
const GIVE_UP = 64

/** `piece[from, to)` as a shared string's index, if it is 1 to 9 digits (as `toCell` takes it then); else -1. */
const digitsAt = (piece: string, from: number, to: number): number => {
  if (to - from > 9) return -1
  let index = 0
  // progress: k increases up to to
  for (let k = from; k < to; k++) {
    const d = piece.charCodeAt(k) - 0x30
    if (d < 0 || d > 9) return -1
    index = index * 10 + d
  }
  return to > from ? index : -1
}

/** 10 to the power of each index, exact doubles. */
const POWERS_OF_TEN = [1, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11, 1e12, 1e13, 1e14, 1e15]

/** The most digits whose integer is exact in a double (below 2^53). */
const EXACT_DIGITS = 15

/**
 * `piece[from, to)` as a number, if it is written as Excel usually writes
 * one, `-?\d+(\.\d*)?([eE][+-]?\d+)?` (a number `DOUBLE` takes as it is):
 * the value `Number` gives it. Else NaN.
 *
 * Without an exponent and with at most `EXACT_DIGITS` digits, the digits
 * are an exact integer and the power of ten an exact double, so one
 * division gives the correctly rounded value, as `Number` does; other
 * numbers go through `Number`.
 */
const plainNumber = (piece: string, from: number, to: number): number => {
  let k = from
  const negative = piece.charCodeAt(k) === 0x2D
  if (negative) k++
  const digits = k
  let mantissa = 0
  // progress: k increases up to to
  while (k < to && isDigit(piece.charCodeAt(k))) mantissa = mantissa * 10 + piece.charCodeAt(k++) - 0x30
  if (k === digits) return NaN
  const whole = k - digits
  let fraction = 0
  if (k < to && piece.charCodeAt(k) === 0x2E) {
    const point = ++k
    // progress: k increases up to to
    while (k < to && isDigit(piece.charCodeAt(k))) mantissa = mantissa * 10 + piece.charCodeAt(k++) - 0x30
    fraction = k - point
  }
  if (k === to) {
    if (whole + fraction > EXACT_DIGITS) return Number(piece.slice(from, to))
    const value = mantissa / POWERS_OF_TEN[fraction]!
    return negative ? -value : value
  }
  if ((piece.charCodeAt(k) | 0x20) !== 0x65) return NaN
  k++
  if (k < to && (piece.charCodeAt(k) === 0x2B || piece.charCodeAt(k) === 0x2D)) k++
  const exponent = k
  // progress: k increases up to to
  while (k < to && isDigit(piece.charCodeAt(k))) k++
  return k === exponent || k !== to ? NaN : Number(piece.slice(from, to))
}

const isDigit = (c: number): boolean => c >= 0x30 && c <= 0x39

interface PendingCell {
  column: number
  type: string | undefined
  style: number | undefined
  /** The text of the cell's first `<v>` (a repeated one is ignored). */
  value: string | undefined
  /** The text of the first `<f>`. */
  formula: string | undefined
  /** The first `<is>`'s text, unescaped. Used only by an inline string (or a cell without `t` and `<v>`). */
  inlineValue: string | undefined
}

/**
 * Where a row or cell sits, for errors: a cell's `r` text, if it has one.
 * XLSX errors name the part, not an offset.
 */
type At = string | undefined

/** Collects rows from tokenizer events. Exported for tests. */
export class SheetRows implements XmlHandler {
  /**
   * The rows (only inside the sheet data): in XLSX a cell outside a row is
   * ignored, and a row without `r` is numbered by its first cell.
   */
  readonly rows: RowBuilder<At>

  /**
   * The text cells built since the last `take` whose value is a slice of the
   * part's text (not a shared string, which is a copy already), long enough
   * to keep its piece alive (see owned.ts).
   */
  private sliced: Array<{ value: string }> = []

  /**
   * The completed rows not yet taken, after a piece of `piece` bytes (by
   * default, a length that always copies). First the values of the cells
   * built since the last call are replaced by copies when they cover less
   * than half of the piece (see owned.ts), so rows an app keeps don't keep
   * the part's decoded text alive. Those cells are not handed out yet: each
   * is in a row taken now or in the open row.
   */
  take(piece = Infinity): ReadonlyArray<Row> {
    const cells = this.sliced
    const values = cells.map((cell) => cell.value)
    if (worthCopying(values, piece)) {
      const copies = ownedCopies(values)
      // progress: k up to cells.length
      for (let k = 0; k < cells.length; k++) cells[k]!.value = copies[k]!
    }
    this.sliced = []
    return this.rows.take()
  }

  /** How many row start tags were read in place (see `RowScan`), for tests. */
  get rowTagsReadWhole(): number {
    return this.rowScan.tagsReadWhole
  }

  /** How many cells the cell path read (see `readCell`), for tests. */
  get cellsReadWhole(): number {
    return this.wholeCellsRead
  }

  /**
   * The open cell, if any. Only its first direct `<v>`, `<f>` and `<is>`
   * children give its value: the rules table skips the rest of it, and a
   * repeated one is skipped here.
   */
  private cell: PendingCell | undefined
  private readonly rich = new RichString()

  private readonly context: SheetContext
  /** The cell read whole last (see `readCell`), and how many were (for tests that check the path is taken). */
  private readonly scan = new CellScan()
  private readonly rowScan = new RowScan()
  private wholeCellsRead = 0
  /**
   * The cells the cell path left to the rules, and whether it is still
   * offered the rows' cells: it stops, for the rest of the part, once it
   * left more than `GIVE_UP` cells and more than it read. Leaving a cell
   * costs a scan of part of it, so a part of cells it can't read costs
   * hardly more than without it.
   */
  private wholeCellsLeft = 0
  private wholeCells: boolean
  /** The style the cell path looked up last, and its format (see `styleFormat`). */
  private lastStyle = -1
  private lastFormat: NumberFormat | undefined

  readonly open: XmlHandler["open"]
  readonly close: XmlHandler["close"]

  /**
   * `wholeCells` is for tests, which compare the cell path with the usual
   * reading: off, every cell is read through the rules.
   */
  constructor(context: SheetContext, wholeCells = true) {
    this.context = context
    this.wholeCells = wholeCells
    const part = context.part
    this.rows = new RowBuilder<At>(context.limits, {
      cellOutsideRow: "ignore",
      malformed: (reason) => malformed(reason, part),
      cellInOtherRow: (row, ref) => malformed(`cell ${JSON.stringify((ref ?? "").slice(0, 20))} in row ${row + 1}`, part)
    })
    const handler = rulesHandler(sheetRules(part, {
      // the rows' start tags are read in place where they can be (`RowScan`)
      sheetData: {
        open: (_, element) => {
          if (this.wholeCells) element.readChildTags(this.rowScan)
        }
      },
      row: {
        open: (attributes, element) => {
          const opened = this.openRow(attributes)
          if (opened === undefined && this.wholeCells) element.readChildren(this.readCell)
          return opened
        },
        close: () => this.rows.closeRow()
      },
      cell: {
        open: (attributes) => this.openCell(attributes),
        close: () => this.closeCell()
      },
      value: {
        open: (_, element) => {
          if (this.cell?.value !== undefined) return "skip"
          element.collect()
          return undefined
        },
        close: (text) => {
          if (this.cell !== undefined) this.cell.value = text ?? ""
        }
      },
      formula: {
        open: (_, element) => {
          if (this.cell?.formula !== undefined) return "skip"
          element.collect()
          return undefined
        },
        close: (text) => {
          if (this.cell !== undefined) this.cell.formula = text ?? ""
        }
      },
      inline: {
        open: () => (this.cell?.inlineValue !== undefined ? "skip" : undefined),
        close: () => {
          const value = this.rich.take()
          if (this.cell !== undefined) this.cell.inlineValue = value
        }
      },
      inlinePhonetic: this.rich.phonetic,
      inlineText: this.rich.text
    }))
    this.open = handler.open
    this.close = handler.close
  }

  /** A `<row>`: its `r` gives the index; without one, its first cell or the previous row decides. */
  private openRow(attributes: XmlAttributes): SpreadsheetError | undefined {
    const hidden = Attr.bool(attributes, "hidden")
    const r = Attr.string(attributes, "r")
    if (r === undefined) return this.rows.openRow(undefined, hidden, undefined)
    const number = Attr.parseUint(r, TEN_DIGITS)
    if (number === "bad") {
      // only digits, but too many of them: past any row limit
      if (/^\d+$/.test(r)) return new LimitExceeded({ limit: "maxRows", max: this.context.limits.maxRows, actual: Infinity })
      return malformed(`bad row number ${JSON.stringify(r.slice(0, 20))}`, this.context.part)
    }
    const index = number - 1
    if (index < 0) return malformed("row number 0", this.context.part)
    return this.rows.openRow(index, hidden, undefined)
  }

  /** A `<c>` in a row: its `r` gives the column (and the row), else the previous cell's column + 1. */
  private openCell(attributes: XmlAttributes): Opened {
    const rows = this.rows
    // the table matches cells only inside a row, so one is open: "read"
    const start = rows.beginCell(undefined)
    if (start !== "read") return start
    let column = rows.nextColumn
    let row: number | undefined
    const r = Attr.string(attributes, "r")
    if (r !== undefined) {
      const ref = parseCellRef(r)
      if (ref === undefined || ref.column === undefined) {
        return malformed(`bad cell reference ${JSON.stringify(r.slice(0, 20))}`, this.context.part)
      }
      column = ref.column
      row = ref.row
    }
    const placed = rows.placeCell(column, r, row)
    if (placed !== undefined) return placed
    // a missing or bad style index is no style (General)
    const style = Attr.uint(attributes, "s", NINE_DIGITS)
    this.cell = {
      column,
      type: Attr.string(attributes, "t"),
      style: style === "bad" ? undefined : style,
      value: undefined,
      formula: undefined,
      inlineValue: undefined
    }
    return undefined
  }

  /**
   * The cell path: a row's child read whole, in place (`CellScan`), when it
   * is a cell of the usual shape; it is decoded and added as the rules
   * would (`openCell`, `closeCell`), if that can't fail. Else -1, with
   * nothing changed: the tokenizer and the rules read it, and give the
   * error, if any.
   */
  private readonly readCell: ChildReader = (piece, at, scope) => {
    if (!this.wholeCells) return -1
    const scan = this.scan
    const end = scan.read(piece, at, scope)
    if (end >= 0) {
      const rows = this.rows
      const column = scan.column >= 0 ? scan.column : rows.nextColumn
      const cell = this.wholeCell(piece, column, scope)
      if (cell !== undefined && rows.addWhole(column, scan.row >= 0 ? scan.row : undefined, cell)) {
        scope.tags = scan.tags
        this.wholeCellsRead++
        return end
      }
    }
    if (++this.wholeCellsLeft > GIVE_UP && this.wholeCellsLeft > this.wholeCellsRead) this.wholeCells = false
    return -1
  }

  /**
   * The cell `scan` read, in `column`, as `toCell` decodes it; `undefined`
   * where that is MalformedFile. A shared string's index and a number,
   * as they are usually written, are decoded in place.
   */
  private wholeCell(piece: string, column: number, scope: ChildScope): Cell.Cell | undefined {
    const scan = this.scan
    const from = scan.valueFrom
    const to = scan.valueTo
    const type = scan.type
    // (the <is> doesn't count for these types once there is a <v>)
    if (from < to) {
      if (type === "s") {
        const index = digitsAt(piece, from, to)
        const strings = this.context.strings
        if (index >= 0 && strings !== undefined && index < strings.length) return Cell.text(column, strings[index]!, this.meta(scan.formula))
      } else if (type === undefined || type === "n") {
        const n = plainNumber(piece, from, to)
        if (Number.isFinite(n)) return numberCell(column, n, this.styleFormat(scan.style), this.context.date1904, this.meta(scan.formula))
      }
    }
    // (the readings above take digits, a sign, a point and an exponent
    // only, which need no decoding; any other text is decoded here)
    let value: string | undefined
    if (from >= 0) {
      value = scan.valueOf(piece, scope)
      if (value === undefined) return undefined
    }
    const cell = this.toCell({
      column,
      type,
      style: scan.style < 0 ? undefined : scan.style,
      value,
      formula: scan.formula,
      inlineValue: scan.inline === undefined ? undefined : Attr.unescapeXstring(scan.inline)
    })
    return cell instanceof MalformedFile ? undefined : cell
  }

  /** The number format of style `style` (-1: none), the last one kept. */
  private styleFormat(style: number): NumberFormat | undefined {
    if (style < 0) return undefined
    if (style !== this.lastStyle) {
      this.lastStyle = style
      this.lastFormat = this.context.styles.format(style)
    }
    return this.lastFormat
  }

  /** A cell's formula, as `toCell` gives it. */
  private meta(formula: string | undefined): Cell.Meta | undefined {
    return formula === undefined || formula === "" ? undefined : { formula: Attr.unescapeXstring(formula) }
  }

  private closeCell(): SpreadsheetError | undefined {
    const pending = this.cell
    if (pending === undefined) return undefined
    this.cell = undefined
    const cell = this.toCell(pending)
    if (cell instanceof MalformedFile) return cell
    return this.rows.addCell(cell)
  }

  private toCell(pending: PendingCell): Cell.Cell | MalformedFile {
    const { column } = pending
    const part = this.context.part
    const meta = this.meta(pending.formula)
    // the type decides where the value is: <is> for an inline string (else
    // its <v>), <v> for every other type; a cell without `t` or `<v>` takes <is>
    if (pending.inlineValue !== undefined && (pending.type === "inlineStr" || (pending.type === undefined && pending.value === undefined))) {
      return this.slicedText(Cell.text(column, pending.inlineValue, meta))
    }
    if (pending.value === undefined) return Cell.empty(column, meta)
    const raw = pending.value
    switch (pending.type) {
      case "s": {
        if (raw === "") return Cell.empty(column, meta)
        const strings = this.context.strings
        if (!/^\d{1,9}$/.test(raw.trim())) return malformed(`bad shared string index ${JSON.stringify(raw.slice(0, 20))}`, part)
        const index = Number(raw.trim())
        if (strings === undefined || index >= strings.length) {
          return malformed(`shared string ${index} doesn't exist`, part)
        }
        return Cell.text(column, strings[index]!, meta)
      }
      case "inlineStr":
      case "str":
        // text in <v> (str, or inlineStr written that way)
        return this.slicedText(Cell.text(column, Attr.unescapeXstring(raw), meta))
      case "b": {
        const v = raw.trim()
        if (v === "1" || v === "true") return Cell.boolean(column, true, meta)
        if (v === "0" || v === "false") return Cell.boolean(column, false, meta)
        return malformed(`bad boolean ${JSON.stringify(v.slice(0, 20))}`, part)
      }
      case "e":
        return Cell.error(column, raw.trim(), meta)
      case "d": {
        const v = raw.trim()
        if (v === "") return Cell.empty(column, meta)
        const time = ISO_DATE.test(v) ? Date.parse(/[zZ]|[+-]\d{2}:\d{2}$/.test(v) || !v.includes("T") ? v : `${v}Z`) : NaN
        if (Number.isNaN(time)) return malformed(`bad date ${JSON.stringify(v.slice(0, 40))}`, part)
        return Cell.date(column, new Date(time), withNumFmt(meta, this.format(pending)))
      }
      case undefined:
      case "n": {
        const v = raw.trim()
        if (v === "") return Cell.empty(column, meta)
        if (!DOUBLE.test(v)) return malformed(`bad number ${JSON.stringify(v.slice(0, 40))}`, part)
        const n = Number(v)
        // XLSX's own rule: text out of the double range is a malformed file (not #NUM!)
        if (!Number.isFinite(n)) return malformed(`number out of range ${JSON.stringify(v.slice(0, 40))}`, part)
        return numberCell(column, n, this.format(pending), this.context.date1904, meta)
      }
      default:
        return malformed(`unknown cell type ${JSON.stringify(pending.type.slice(0, 20))}`, part)
    }
  }

  /** `cell`, noted for a copy of its value at the next `take` when that may keep its piece alive. */
  private slicedText(cell: Cell.TextCell): Cell.TextCell {
    if (cell.value.length >= SLICE_MIN_LENGTH) this.sliced.push(cell as { value: string })
    return cell
  }

  private format(pending: PendingCell): NumberFormat | undefined {
    return pending.style === undefined ? undefined : this.context.styles.format(pending.style)
  }
}

/**
 * Rows of a worksheet part, given its byte stream. Re-runnable when the
 * input is. The tokenizer hands its work to the work meter.
 */
export const sheetRows = (
  bytes: Stream.Stream<Uint8Array, SpreadsheetError>,
  context: SheetContext
): Stream.Stream<Row, SpreadsheetError> =>
  decoded(bytes, (meter) => {
    const rows = new SheetRows(context)
    const xml = xmlDecoder(rows, context.limits, context.part, meter)
    return {
      feed: (piece) => {
        const error = xml.feed(piece).error
        return step(rows.take(piece.length), error)
      },
      end: () => {
        const error = xml.end().error
        return step(rows.take(), error)
      }
    }
  })
