/**
 * CSV / TSV / delimited-text reader.
 *
 * ```ts
 * import * as Csv from "effect-spreadsheet/csv"
 *
 * Csv.rows(bytes, { inferTypes: true })   // Stream<Row, SpreadsheetError>
 * Csv.read(bytes)                         // Effect<Workbook, SpreadsheetError>, one sheet
 * ```
 *
 * Behaviour:
 * - Encoding: a BOM (UTF-8, UTF-16LE/BE) always wins, even over a
 *   requested `encoding`, and is dropped. Without one, `"auto"` means
 *   UTF-16 if every other one of the first 4096 bytes is mostly NUL. Else
 *   the first non-ASCII byte, wherever it is, decides: UTF-8 if the 64 KiB
 *   from there on are valid UTF-8, else windows-1252. An invalid byte
 *   after those 64 KiB is read as U+FFFD. Any `TextDecoder` label can be
 *   forced with `encoding`.
 * - Delimiter: `delimiter`, else an Excel `sep=X` first line (consumed),
 *   else sniffed from the first 16 Ki characters among `,` `\t` `;` `|`.
 * - Quoting is RFC 4180 (`""` escapes, delimiters and line breaks inside
 *   quotes). Lenient by default: text after a closing quote is appended,
 *   an unterminated quote runs to end of input. `strict: true` turns both
 *   into `MalformedFile`.
 * - Line breaks LF, CRLF and CR. Rows may have any number of fields.
 *   Empty fields produce no cell. Blank lines are rows without cells.
 * - Values are text unless `inferTypes: true` (see {@link ReadOptions}).
 *
 * @since 0.1.0
 */
import { Effect, Stream } from "effect"
import * as Result from "effect/Result"
import { csvOptions } from "../internal/csv/options.ts"
import { readCsvWorkbook, toStream } from "../internal/csv/read.ts"
import { rowsFromByteStream } from "../internal/csv/reader.ts"
import { accept, resolveLimits } from "../internal/input.ts"
import { boundedRows } from "../internal/rowChunks.ts"
import { type SpreadsheetError } from "../SpreadsheetError.ts"
import * as SpreadsheetLimits from "../SpreadsheetLimits.ts"
import * as Workbook from "../Workbook.ts"

/**
 * `"auto"` (default) or a `TextDecoder` label.
 *
 * @since 0.1.0
 * @category models
 */
export type Encoding = "auto" | "utf-8" | "utf-16le" | "utf-16be" | "windows-1252" | (string & {})

/**
 * @since 0.1.0
 * @category models
 */
export interface ReadOptions {
  /** Used when the input has no BOM. Default `"auto"`. */
  readonly encoding?: Encoding | undefined
  /** One character. Default: `sep=` line, else sniffed. */
  readonly delimiter?: string | undefined
  /**
   * Default `false`: every value is a `Text` cell. With `true`:
   * `TRUE`/`FALSE` (any ASCII case) become `Boolean`; decimal numbers (optional
   * sign, fraction and exponent, e.g. `1.`, `.5`, `1e21`; no extra leading
   * zeros in the integer part (`007` stays text); at most 15 digits before
   * the exponent, not counting zeros before the first non-zero digit
   * (`1000000000000000`, `1.000000000000000` and `1234567890123456e-10`
   * stay text; `123456789012345e10` is a number), finite; `-0` becomes
   * `0`, and so does any value that rounds to 0 as a double (`1e-999`,
   * `-1e-400`); no thousands separators, currency, `%` or hex) become
   * `Number`; the Excel error literals `#NULL!`, `#DIV/0!`, `#VALUE!`,
   * `#REF!`, `#NAME?`, `#NUM!`, `#N/A` and `#GETTING_DATA` become `Error`
   * (case-sensitive: `#n/a` stays text). Values with
   * surrounding whitespace stay text (`" 1"`); quoted
   * values are inferred too (`"1"` gives `1`). Dates and formulas are
   * never inferred (`=SUM(A1)` stays text).
   */
  readonly inferTypes?: boolean | undefined
  /** Default `false`. See the module docs. */
  readonly strict?: boolean | undefined
  /** Name of the single sheet {@link read} reports. Default `"Sheet1"`. */
  readonly sheetName?: string | undefined
  /** Overrides on top of the `SpreadsheetLimits` in context. */
  readonly limits?: SpreadsheetLimits.LimitOverrides | undefined
}

/**
 * Streams the rows of delimited text. A `Uint8Array` is read in 64 KiB
 * pieces; a byte stream may be chunked anyhow (chunk boundaries may split
 * characters, quotes or CRLF). Rows come in bounded chunks, cut by cells
 * where the runtime has no `setImmediate`, as from `Workbook.rows`. The
 * stream is re-runnable when the input is.
 *
 * @since 0.1.0
 * @category readers
 */
export function rows(input: Uint8Array, options?: ReadOptions): Stream.Stream<Workbook.Row, SpreadsheetError>
/**
 * Streams the rows of delimited text from a byte stream, chunked anyhow
 * (chunk boundaries may split characters, quotes or CRLF), keeping the
 * stream's error and context. Re-runnable when the input is.
 *
 * @since 0.1.0
 * @category readers
 */
export function rows<E, R>(
  input: Stream.Stream<Uint8Array, E, R>,
  options?: ReadOptions
): Stream.Stream<Workbook.Row, E | SpreadsheetError, R>
export function rows<E, R>(
  input: Uint8Array | Stream.Stream<Uint8Array, E, R>,
  options?: ReadOptions
): Stream.Stream<Workbook.Row, E | SpreadsheetError, R> {
  return Stream.unwrap(
    Effect.map(SpreadsheetLimits.resolve(options?.limits), (limits) => {
      // the delimiter, then the encoding, as for `read`, before any input is read
      const checked = csvOptions(options)
      if (Result.isFailure(checked)) return Stream.fail(checked.failure)
      return boundedRows(rowsFromByteStream(toStream(input), checked.success, limits))
    })
  )
}

/**
 * Opens delimited text as a one-sheet workbook. The limits are resolved
 * here (context plus `options.limits`) and kept in the workbook; for a
 * `Uint8Array` the size limit is checked here too. The options are
 * checked here and kept: changing the options object later doesn't affect
 * the workbook's rows. Parsing happens when rows are streamed.
 * A byte-stream input is consumed each time the rows are streamed, so it
 * must be re-runnable to stream them more than once, and may only fail
 * with `SpreadsheetError` (map other errors first, or use {@link rows},
 * which keeps the input's error type).
 *
 * @since 0.1.0
 * @category readers
 */
export const read = (
  input: Uint8Array | Stream.Stream<Uint8Array, SpreadsheetError>,
  options?: ReadOptions
): Effect.Effect<Workbook.Workbook, SpreadsheetError> =>
  // suspend: the options are read when the effect runs, each time it runs
  Effect.suspend(() =>
    input instanceof Uint8Array
      ? accept(input, options?.limits, (accepted) => readCsvWorkbook(input, accepted.limits, options))
      : Effect.flatMap(resolveLimits(options?.limits), (limits) => readCsvWorkbook(input, limits, options))
  )
