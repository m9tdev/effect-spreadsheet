/**
 * Incremental delimited-text parser over UTF-16 text that can be fed in
 * pieces of any size (a piece may end anywhere: inside a quoted field,
 * between `""`, or between CR and LF). Fields come from the lexer the
 * delimiter sniffer shares (`lex.ts`); this builds cells and rows.
 *
 * Behaviour (see README / test/csv for the full list):
 * - Records end at LF, CR or CRLF outside quotes. A trailing line break
 *   does not start a new record; blank lines are empty rows.
 * - A field starting with `"` is quoted: `""` is a literal quote, line
 *   breaks and delimiters are literal. Characters after the closing quote
 *   are appended as-is (`"ab"c` -> `abc`), or rejected in strict mode.
 * - A quote inside an unquoted field is literal.
 * - An unterminated quoted field at end of input keeps what it has, or is
 *   rejected in strict mode.
 * - Empty fields are not emitted as cells (rows are sparse).
 *
 * @internal
 */
import { absurd } from "effect/Function"
import * as Result from "effect/Result"
import * as Cell from "../../Cell.ts"
import { LimitExceeded, MalformedFile, type SpreadsheetError } from "../../SpreadsheetError.ts"
import type { Limits } from "../../SpreadsheetLimits.ts"
import type { Row } from "../../Workbook.ts"
import { type FieldEnds, fieldEndsOf, type FieldSink, lexFields, type LexState, Mode } from "./lex.ts"
import { isDelimiter } from "./options.ts"
import { guessDelimiter, SNIFF_CHARS } from "./sniff.ts"

export interface ParserOptions {
  /** The delimiter's character code, or undefined to sniff it. */
  readonly delimiter: number | undefined
  readonly inferTypes: boolean
  readonly strict: boolean
  readonly limits: Limits
}

/**
 * What `CsvParser.push` does with a piece of text: collect text until the
 * delimiter is known, tokenize it, or nothing more (after the final piece,
 * or after an error, which every later call returns).
 */
type Phase =
  | { readonly _tag: "Sniffing"; readonly pending: string }
  | { readonly _tag: "Parsing"; readonly tokenizer: Tokenizer }
  | { readonly _tag: "Done" }
  | { readonly _tag: "Failed"; readonly error: SpreadsheetError }

/**
 * A piece is parsed in steps: the first step of a read is at most 1 Ki
 * characters and 128 rows, and each next one four times the last, up to
 * 64 Ki characters (a whole 64 KiB slice of UTF-8) and 4096 rows. The rows
 * of each step are handed on before the next step is parsed.
 *
 * Why: V8 decides whether a call site's objects (here the cells) are
 * allocated straight in the old generation from a sample of them, the ones
 * made before the code is optimized (the first few thousand cells of a
 * read). If nearly all of the sample is still alive at the next GC, every
 * later cell of the read goes to the old generation, where only full GCs
 * free it. Parsing a whole first piece (a 64 KiB slice, or the 16 Ki
 * characters sniffed for the delimiter) before handing on its rows keeps
 * the whole sample alive, and a consumer that drops each row then reads up
 * to twice as slowly, with several times the heap. Small first steps let
 * those rows go early (the row bound matters for short rows, whose first
 * Ki characters already hold hundreds of cells). The steps reach 64 Ki
 * characters within the first 21 Ki characters of the input, so the first
 * slice takes 4 steps and each later one a single step, unless its rows are
 * short. Fewer, larger steps would let V8 tenure again; more of them cost
 * consumers that yield before each chunk (such as toRecords) one yield
 * each.
 *
 * Rows of a few characters are the other way round: a 64 KiB slice of
 * them is tens of thousands of rows, all alive until the consumer takes
 * the chunk, and they survive the young-generation GCs that run meanwhile,
 * which copy them. Ending a step at 4096 rows lets them die young; rows
 * longer than 16 characters (line break included) never reach it within a
 * step.
 */
const FIRST_STEP_CHARS = 1024
const FIRST_STEP_ROWS = 128
const STEP_GROWTH = 4
const STEP_CHARS = 64 * 1024
const STEP_ROWS = 4096

export class CsvParser {
  private phase: Phase
  private readonly options: ParserOptions
  /**
   * The piece being parsed (no copy: the text `push` was given) and where
   * its next step starts; `backlogFinal` says it ends the input. Empty once
   * the piece is all parsed.
   */
  private backlog = ""
  private backlogAt = 0
  private backlogFinal = false
  /** Characters and rows the next step parses at most. */
  private stepChars = FIRST_STEP_CHARS
  private stepRows = FIRST_STEP_ROWS

  constructor(options: ParserOptions) {
    this.options = options
    this.phase = options.delimiter === undefined
      ? { _tag: "Sniffing", pending: "" }
      : { _tag: "Parsing", tokenizer: new Tokenizer(options, options.delimiter, 0) }
  }

  /** The error that stopped parsing, if any. Once set, it stays. */
  get error(): SpreadsheetError | undefined {
    return this.phase._tag === "Failed" ? this.phase.error : undefined
  }

  /** Whether part of the last piece pushed is still to be parsed, by `drain`. */
  get backlogged(): boolean {
    return this.backlogAt < this.backlog.length
  }

  /**
   * Feeds a whole piece of text: `push`, then `drain` until nothing is
   * backlogged, with the rows of every step together.
   */
  feed(text: string, final: boolean): Result.Result<Array<Row>, SpreadsheetError> {
    let out = this.push(text, final)
    // progress: each drain parses at least one character of the backlog, or empties it
    while (Result.isSuccess(out) && this.backlogged) {
      const more = this.drain()
      if (Result.isFailure(more)) return out.success.length === 0 ? more : out
      out = Result.succeed(out.success.length === 0 ? more.success : out.success.concat(more.success))
    }
    return out
  }

  /**
   * Pushes a piece of text (only when nothing is backlogged) and parses its
   * first step; `final` marks the end of input. Succeeds with the rows
   * completed by that step, or fails with the error that stopped parsing.
   * If the step completed rows before the error, those rows come first; the
   * error is then in `error` and is the failure of the next call. After the
   * final piece is all parsed, later calls give no rows.
   */
  push(text: string, final: boolean): Result.Result<Array<Row>, SpreadsheetError> {
    const phase = this.phase
    switch (phase._tag) {
      case "Failed":
        return Result.fail(phase.error)
      case "Done":
        return Result.succeed([])
      case "Sniffing": {
        const pending = phase.pending + text
        // collect one character past the sample, so that a sample that is
        // the whole text is known to be whole even before the final piece
        if (pending.length <= SNIFF_CHARS && !final) {
          this.phase = { _tag: "Sniffing", pending }
          return Result.succeed([])
        }
        const tokenizer = this.sniff(pending, final && pending.length <= SNIFF_CHARS)
        this.phase = { _tag: "Parsing", tokenizer }
        return this.parseFrom(tokenizer, pending, tokenizer.start, final)
      }
      case "Parsing":
        return this.parseFrom(phase.tokenizer, text, 0, final)
      default:
        return absurd(phase)
    }
  }

  /** Parses the next step of the backlog, with the result `push` gives for a step. */
  drain(): Result.Result<Array<Row>, SpreadsheetError> {
    const phase = this.phase
    // nothing backlogged (only Parsing has a backlog): like pushing nothing
    if (phase._tag !== "Parsing") return this.push("", false)
    return this.nextStep(phase.tokenizer)
  }

  private parseFrom(tokenizer: Tokenizer, text: string, from: number, final: boolean): Result.Result<Array<Row>, SpreadsheetError> {
    this.backlog = text
    this.backlogAt = from
    this.backlogFinal = final
    return this.nextStep(tokenizer)
  }

  /** Parses the backlog's next step (an empty piece is one step). */
  private nextStep(tokenizer: Tokenizer): Result.Result<Array<Row>, SpreadsheetError> {
    const text = this.backlog
    const from = this.backlogAt
    const to = Math.min(text.length, from + this.stepChars)
    // where the step stopped: `to`, or after its last row (so past `from`)
    const at = tokenizer.parse(text, from, to, this.stepRows)
    this.stepChars = Math.min(STEP_CHARS, STEP_GROWTH * this.stepChars)
    this.stepRows = Math.min(STEP_ROWS, STEP_GROWTH * this.stepRows)
    const parsed = tokenizer.failure
    const last = at === text.length
    // the piece is done once all parsed, or stopped by an error
    if (last || parsed !== undefined) this.backlog = ""
    else this.backlogAt = at
    return this.step(tokenizer, parsed, last && this.backlogFinal)
  }

  /**
   * After a step was tokenized (`parsed`: the error that stopped it, if
   * any): ends the input on `final`, takes the completed rows and moves to
   * Done or Failed. The tokenizer is not used again after an error.
   */
  private step(
    tokenizer: Tokenizer,
    parsed: SpreadsheetError | undefined,
    final: boolean
  ): Result.Result<Array<Row>, SpreadsheetError> {
    const error = parsed ?? (final ? tokenizer.finish() : undefined)
    const rows = tokenizer.takeRows()
    if (error !== undefined) {
      this.phase = { _tag: "Failed", error }
      return rows.length === 0 ? Result.fail(error) : Result.succeed(rows)
    }
    if (final) this.phase = { _tag: "Done" }
    return Result.succeed(rows)
  }

  /**
   * Decides the delimiter; an Excel `sep=X` line, if present, sets it and is
   * skipped (the tokenizer's `start`). `complete` says that `text` is the
   * whole input. Returns a tokenizer that has parsed nothing yet.
   */
  private sniff(text: string, complete: boolean): Tokenizer {
    const sep = /^sep=(.)(\r\n|\r|\n|$)/.exec(text)
    const char = sep?.[1]
    if (sep !== null && char !== undefined && isDelimiter(char)) {
      return new Tokenizer(this.options, char.charCodeAt(0), sep[0].length)
    }
    return new Tokenizer(this.options, guessDelimiter(text.slice(0, SNIFF_CHARS), complete), 0)
  }
}

/**
 * Splits text into rows once the delimiter is known: a `FieldSink` that
 * builds cells and rows from the shared lexer. Each step returns the error
 * that stops tokenizing, or undefined to go on; after an error the
 * tokenizer is not used again (the parser keeps the error).
 */
class Tokenizer implements FieldSink, LexState {
  private readonly ends: FieldEnds
  /** Characters skipped before the first piece (a `sep=` line). */
  readonly start: number

  // where the lexer stands (LexState): kept on the tokenizer itself, which
  // saves an object per read
  mode: Mode = Mode.FieldStart
  skipLF = false
  recordStarted = false
  private field = ""
  private column = 0
  private cells: Array<Cell.Cell> = []
  private rowIndex = 0
  private cellCount = 0
  /** Characters of the pieces before the current one (for error offsets). */
  private consumed = 0
  private out: Array<Row> = []
  /** The error that stopped the current piece. */
  private error: SpreadsheetError | undefined = undefined
  /** Rows the current step takes at most. */
  private stepRows = Infinity
  /** Where the current step stopped: its end, or after the row that ended it. */
  private stoppedAt = 0

  private readonly options: ParserOptions

  /** `start`: characters of the first piece to skip (a `sep=` line); error offsets count them. */
  constructor(options: ParserOptions, delimiter: number, start: number) {
    this.options = options
    this.ends = fieldEndsOf(delimiter)
    this.start = start
  }

  /** The rows completed since the last call. */
  takeRows(): Array<Row> {
    const rows = this.out
    this.out = []
    return rows
  }

  /** Stops lexing with `error`. */
  private fail(error: SpreadsheetError): false {
    this.error = error
    return false
  }

  text(s: string, from: number, to: number): boolean {
    this.field += s.slice(from, to)
    const max = this.options.limits.maxStringLength
    return this.field.length > max
      ? this.fail(new LimitExceeded({ limit: "maxStringLength", max, actual: this.field.length }))
      : true
  }

  endField(s: string, from: number, to: number): boolean {
    // the field's text so far, then its last part (most fields are only that)
    let value = this.field
    if (to > from) {
      value = value.length === 0 ? s.slice(from, to) : value + s.slice(from, to)
      const max = this.options.limits.maxStringLength
      if (value.length > max) {
        return this.fail(new LimitExceeded({ limit: "maxStringLength", max, actual: value.length }))
      }
    }
    const column = this.column
    const maxColumns = this.options.limits.maxColumns
    if (column >= maxColumns) {
      return this.fail(new LimitExceeded({ limit: "maxColumns", max: maxColumns, actual: column + 1 }))
    }
    this.column = column + 1
    this.field = ""
    // An empty field emits no cell; every emitted cell counts.
    if (value.length === 0) return true
    const maxCells = this.options.limits.maxCellsPerSheet
    if (++this.cellCount > maxCells) {
      return this.fail(new LimitExceeded({ limit: "maxCellsPerSheet", max: maxCells, actual: this.cellCount }))
    }
    this.cells.push(this.options.inferTypes ? infer(column, value) : Cell.text(column, value))
    return true
  }

  endRecord(_started: boolean, at: number): boolean {
    const index = this.rowIndex
    const maxRows = this.options.limits.maxRows
    if (index >= maxRows) {
      return this.fail(new LimitExceeded({ limit: "maxRows", max: maxRows, actual: index + 1 }))
    }
    this.out.push({ index, hidden: false, cells: this.cells })
    this.rowIndex = index + 1
    this.cells = []
    this.column = 0
    // false ends the step (not an error): its rows go on first
    if (this.out.length < this.stepRows) return true
    this.stoppedAt = at
    return false
  }

  afterQuote(at: number): boolean {
    return this.options.strict
      ? this.fail(
        new MalformedFile({
          format: "csv",
          offset: this.consumed + at,
          reason: `unexpected character after closing quote in row ${this.rowIndex + 1}`
        })
      )
      : true
  }

  /** The error that stopped tokenizing, if any. */
  get failure(): SpreadsheetError | undefined {
    return this.error
  }

  /**
   * Tokenizes a piece from `from` to `to` (the first piece starts after
   * `start`); a piece may take several calls, each going on where the last
   * stopped. Returns where it stopped: `to`, or after `rows` rows. After an
   * error (then in `failure`) it returns `to`; the tokenizer is not used
   * again.
   */
  parse(s: string, from: number, to: number, rows: number): number {
    this.stepRows = rows
    this.stoppedAt = to
    lexFields(s, from, this, this.ends, this, to)
    const at = this.stoppedAt
    // error offsets count from the piece's start until it is all tokenized
    if (at === s.length) this.consumed += s.length
    return at
  }

  /** End of input: ends the last record, if one has started. Returns the error, if any. */
  finish(): SpreadsheetError | undefined {
    if (this.mode === Mode.Quoted && this.options.strict) {
      return new MalformedFile({
        format: "csv",
        offset: this.consumed,
        reason: `unterminated quoted field in row ${this.rowIndex + 1}`
      })
    }
    if (!this.recordStarted) return undefined
    // endRecord's false may only end a step: the error, if any, says
    return this.endField("", 0, 0) && this.endRecord(true, 0) ? undefined : this.error
  }
}

const ERRORS = new Set(["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA"])

/**
 * Decimal numbers: optional sign, no extra leading zeros in the integer part
 * (so `007` and zip codes stay text), optional fraction and exponent, at
 * most 15 digits before the exponent, not counting zeros before the first
 * non-zero digit (so long IDs keep every digit).
 */
const NUMBER = /^[+-]?(?:(?:0|[1-9]\d*)(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/

const significantDigits = (s: string): number => {
  let digits = 0
  let leading = true
  // progress: i increases up to the mantissa end
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i)
    if (c === 0x65 || c === 0x45) break // e / E
    if (c < 0x30 || c > 0x39) continue // sign or dot; the for-loop still advances i
    if (leading && c === 0x30) continue
    leading = false
    digits++
  }
  return digits
}

/** Type inference for `inferTypes: true`. */
export const infer = (column: number, value: string): Cell.Cell => {
  const first = value.charCodeAt(0)
  if ((first >= 0x30 && first <= 0x39) || first === 0x2B || first === 0x2D || first === 0x2E) {
    if (NUMBER.test(value) && significantDigits(value) <= 15) {
      const n = Number(value)
      // `-0`, `-0.0`, `-0e5` are 0 (Excel has no negative zero)
      if (Number.isFinite(n)) return Cell.number(column, n === 0 ? 0 : n)
    }
    return Cell.text(column, value)
  }
  if (value.length === 4 || value.length === 5) {
    // toLowerCase, not toUpperCase: no non-ASCII character lower-cases to a
    // letter of these words, while U+017F (long s) upper-cases to "S"
    const lower = value.toLowerCase()
    if (lower === "true") return Cell.boolean(column, true)
    if (lower === "false") return Cell.boolean(column, false)
  }
  if (first === 0x23 && ERRORS.has(value)) return Cell.error(column, value)
  return Cell.text(column, value)
}
