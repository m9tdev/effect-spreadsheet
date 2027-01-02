/**
 * Number formats: the built-in codes (ECMA-376 Part 1, §18.8.30), whether a
 * code formats dates or times, the cell-style table shared by the XLSX, XLSB
 * and XLS readers, number cells, and serial dates.
 *
 * @internal
 */
import * as Cell from "../Cell.ts"
import type { Meter } from "./meter.ts"

/** Built-in number formats with a fixed code (ECMA-376 Part 1, §18.8.30). */
export const BUILTIN_FORMATS: ReadonlyMap<number, string> = new Map([
  [0, "General"],
  [1, "0"],
  [2, "0.00"],
  [3, "#,##0"],
  [4, "#,##0.00"],
  [9, "0%"],
  [10, "0.00%"],
  [11, "0.00E+00"],
  [12, "# ?/?"],
  [13, "# ??/??"],
  [14, "mm-dd-yy"],
  [15, "d-mmm-yy"],
  [16, "d-mmm"],
  [17, "mmm-yy"],
  [18, "h:mm AM/PM"],
  [19, "h:mm:ss AM/PM"],
  [20, "h:mm"],
  [21, "h:mm:ss"],
  [22, "m/d/yy h:mm"],
  [37, "#,##0 ;(#,##0)"],
  [38, "#,##0 ;[Red](#,##0)"],
  [39, "#,##0.00;(#,##0.00)"],
  [40, "#,##0.00;[Red](#,##0.00)"],
  [45, "mm:ss"],
  [46, "[h]:mm:ss"],
  [47, "mmss.0"],
  [48, "##0.0E+0"],
  [49, "@"]
])

/**
 * Built-in ids whose code depends on the locale: East Asian (27-36, 50-58)
 * and Thai (71-81) date and time formats. They format dates, but have no
 * fixed code.
 */
const LOCALE_DATE_IDS = new Set([
  27, 28, 29, 30, 31, 32, 33, 34, 35, 36,
  50, 51, 52, 53, 54, 55, 56, 57, 58,
  71, 72, 73, 74, 75, 76, 77, 78, 79, 80, 81
])

/**
 * Whether a format code shows a date or time: after dropping quoted text,
 * escaped characters (`\x`), padding and fill (`_x`, `*x`) and bracketed
 * parts (colors, conditions, locales), it still contains a date/time
 * letter (y, m, d, h, s, AM/PM). An elapsed-time bracket (`[h]`, `[mm]`,
 * `[ss]`) counts as time. `General` and number-only codes don't.
 *
 * Letters are compared by character code with `| 0x20`, which folds an
 * ASCII capital to its small letter. Only that capital and the small
 * letter itself give a small letter's code, so no other character (and no
 * NaN past the end) can pass for one.
 */
export const isDateCode = (code: string): boolean => {
  let i = 0
  const n = code.length
  // progress: every branch moves i forward by at least 1
  while (i < n) {
    const c = code.charCodeAt(i)
    if (c === 0x22) {
      // "quoted text"
      const close = code.indexOf('"', i + 1)
      i = close < 0 ? n : close + 1
    } else if (c === 0x5C || c === 0x5F || c === 0x2A) {
      // \x, _x, *x: the next character is literal
      i += 2
    } else if (c === 0x5B) {
      // [h], [mm], [ss]: elapsed time, one letter repeated in any case; any other [..] is not a date
      const close = code.indexOf("]", i + 1)
      const end = close < 0 ? n : close
      const letter = code.charCodeAt(i + 1) | 0x20
      // "[]" and a "[" at the end have no letter: "]" and NaN fold to no small letter
      if (letter === 0x68 || letter === 0x6D || letter === 0x73) {
        let k = i + 2
        // progress: k increases up to end
        while (k < end && (code.charCodeAt(k) | 0x20) === letter) k++
        if (k === end) return true
      }
      i = close < 0 ? n : close + 1
    } else {
      const letter = c | 0x20
      // y, m, d, h, s; the m of AM/PM counts here too
      if (letter === 0x79 || letter === 0x6D || letter === 0x64 || letter === 0x68 || letter === 0x73) return true
      // A/P, in any case
      if (letter === 0x61 && code.charCodeAt(i + 1) === 0x2F && (code.charCodeAt(i + 2) | 0x20) === 0x70) return true
      // "General" has no date letters; "E+" exponents don't either
      i++
    }
  }
  return false
}

export interface NumberFormat {
  /** The code, when known (custom, or a fixed built-in). */
  readonly code: string | undefined
  readonly date: boolean
}

const GENERAL: NumberFormat = { code: undefined, date: false }

const LOCALE_DATE: NumberFormat = { code: undefined, date: true }

/** The fixed built-in formats, classified once. */
const BUILTIN: ReadonlyMap<number, NumberFormat> = new Map(
  Array.from(BUILTIN_FORMATS, ([id, code]) => [id, { code, date: isDateCode(code) }])
)

/** The format for a numFmtId with no custom code: shared, never classified again. */
const builtinFormat = (id: number): NumberFormat =>
  id === 0 ? GENERAL : BUILTIN.get(id) ?? (LOCALE_DATE_IDS.has(id) ? LOCALE_DATE : GENERAL)

/**
 * A custom format code, classified: the part readers call this where they
 * parse the code (`<numFmt>`, BrtFmt, FORMAT), once per code, so the scan's
 * cost falls in their parse loop, which yields between bounded pieces. A
 * code is at most `maxStringLength` characters.
 */
export const classify = (code: string): NumberFormat => ({ code, date: isDateCode(code) })

/**
 * Adds the custom format `code` with `id` to `formats`, classified: a later
 * code with the same id wins, and the same code again changes nothing (so
 * it isn't scanned again). The scan's work, at most the code's length,
 * goes to `meter`.
 */
export const addFormat = (formats: Map<number, NumberFormat>, id: number, code: string, meter: Meter): void => {
  if (formats.get(id)?.code !== code) {
    formats.set(id, classify(code))
    meter.add("codes", code.length)
  }
}

/**
 * The number formats of a workbook's cell styles: a cell's style index is an
 * index into its cell formats (`cellXfs`, BrtXF, XF), each of which names a
 * number format id. A lookup only, never a scan: custom codes come
 * classified, and built-in ids get a shared format, at constant cost.
 */
export interface CellStyles {
  /** The number format of a cell style; `undefined` past the styles. */
  readonly format: (style: number) => NumberFormat | undefined
  /** Styles kept. */
  readonly count: number
}

/**
 * The styles of `ids` (the number format id of each style, the first `count`
 * of them used), given the workbook's custom formats, already classified;
 * a custom format takes the place of a built-in one with its id.
 */
export const cellStyles = (
  ids: ArrayLike<number>,
  count: number,
  formats: ReadonlyMap<number, NumberFormat>
): CellStyles => ({
  count,
  format: (style) => {
    if (style >= count) return undefined
    const id = ids[style]!
    return formats.get(id) ?? builtinFormat(id)
  }
})

/** No cell styles: a workbook without them. */
export const NO_STYLES: CellStyles = cellStyles([], 0, new Map())

/** `meta` with the code of `format`, when it has one. */
export const withNumFmt = (meta: Cell.Meta | undefined, format: NumberFormat | undefined): Cell.Meta | undefined => {
  const code = format?.code
  return code === undefined ? meta : { ...meta, numFmt: code }
}

/**
 * A number cell, with its format's code: a `Date` when the format shows
 * dates and the serial is in Excel's range, else a number (`-0` as `0`).
 * NaN and the infinities aren't Excel numbers: `#NUM!`, as for a formula
 * result. (The XLSX reader rejects them earlier, while parsing the text.)
 */
export const numberCell = (
  column: number,
  value: number,
  format: NumberFormat | undefined,
  date1904: boolean,
  meta?: Cell.Meta
): Cell.Cell => {
  // no metadata (every binary cell): the cell is built in one literal, with
  // the keys in the constructors' order, without a metadata object per cell
  if (meta === undefined) {
    const code = format?.code
    if (format?.date === true) {
      const date = serialToDate(value, date1904)
      if (date !== undefined) {
        return code === undefined ? { _tag: "Date", column, value: date } : { _tag: "Date", column, value: date, numFmt: code }
      }
    }
    if (!Number.isFinite(value)) {
      return code === undefined ? { _tag: "Error", column, value: "#NUM!" } : { _tag: "Error", column, value: "#NUM!", numFmt: code }
    }
    const number = value === 0 ? 0 : value
    return code === undefined ? { _tag: "Number", column, value: number } : { _tag: "Number", column, value: number, numFmt: code }
  }
  const withFormat = withNumFmt(meta, format)
  if (format?.date === true) {
    const date = serialToDate(value, date1904)
    if (date !== undefined) return Cell.date(column, date, withFormat)
  }
  if (!Number.isFinite(value)) return Cell.error(column, "#NUM!", withFormat)
  return Cell.number(column, value === 0 ? 0 : value, withFormat)
}

const DAY_MS = 86_400_000
const EPOCH_1900 = Date.UTC(1899, 11, 30)
const EPOCH_1900_EARLY = Date.UTC(1899, 11, 31)
const EPOCH_1904 = Date.UTC(1904, 0, 1)
/** Serial of 10000-01-01, the first day past Excel's date range, per system. */
const END_1900 = 2_958_466
const END_1904 = END_1900 - 1462

/**
 * A serial date as a `Date` (wall-clock time as UTC), rounded to the
 * millisecond; `undefined` outside Excel's range (negative, or past
 * 9999-12-31 once rounded).
 *
 * The serial is rounded to the millisecond first, and the range and the
 * missing day below are checked on the rounded value, so a serial just under
 * a boundary that rounds onto it falls on the boundary's side
 * (2958465.999999999 has no `Date`; 60.9999999999 is 1900-03-01). A negative
 * serial has no `Date`, even one that rounds to 0.
 *
 * 1900 system: serial 1 is 1900-01-01. Excel counts a 29 February 1900
 * that never existed (serial 60), so serials from 61 on are one day off a
 * plain day count, and serials below 60 use 1899-12-31 as day 0. Serial 60
 * itself (that day, with any time that doesn't round to the next day) has no
 * `Date`: `undefined`, so the cell stays a number.
 *
 * 1904 system: serial 0 is 1904-01-01.
 */
export const serialToDate = (serial: number, date1904: boolean): Date | undefined => {
  if (!Number.isFinite(serial) || serial < 0) return undefined
  const ms = Math.round(serial * DAY_MS)
  if (date1904) return ms >= END_1904 * DAY_MS ? undefined : new Date(EPOCH_1904 + ms)
  if (ms >= END_1900 * DAY_MS || (ms >= 60 * DAY_MS && ms < 61 * DAY_MS)) return undefined
  return new Date((ms < 60 * DAY_MS ? EPOCH_1900_EARLY : EPOCH_1900) + ms)
}
