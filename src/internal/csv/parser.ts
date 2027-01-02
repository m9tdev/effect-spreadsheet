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
 * What `CsvParser.feed` does with a piece of text: collect text until the
 * delimiter is known, tokenize it, or nothing more (after the final piece,
 * or after an error, which every later call returns).
 */
type Phase =
  | {
    readonly _tag: "Sniffing"
    /**
     * The first non-empty piece (or ""), then the later ones, if any: kept
     * apart (see `lexFields`), with their length in all. Most inputs need
     * no second piece, and so no array.
     */
    readonly first: string
    readonly more: Array<string> | undefined
    readonly length: number
  }
  | { readonly _tag: "Parsing"; readonly tokenizer: Tokenizer }
  | { readonly _tag: "Done" }
  | { readonly _tag: "Failed"; readonly error: SpreadsheetError }

export class CsvParser {
  private phase: Phase
  private readonly options: ParserOptions

  constructor(options: ParserOptions) {
    this.options = options
    this.phase = options.delimiter === undefined
      ? { _tag: "Sniffing", first: "", more: undefined, length: 0 }
      : { _tag: "Parsing", tokenizer: new Tokenizer(options, options.delimiter, 0) }
  }

  /** The error that stopped parsing, if any. Once set, it stays. */
  get error(): SpreadsheetError | undefined {
    return this.phase._tag === "Failed" ? this.phase.error : undefined
  }

  /**
   * Feeds a piece of text; `final` marks the end of input. Succeeds with the
   * rows completed by this piece, or fails with the error that stopped
   * parsing. If the piece completed rows before the error, those rows come
   * first; the error is then in `error` and is the failure of the next
   * call. After the final piece, later calls give no rows.
   */
  feed(text: string, final: boolean): Result.Result<Array<Row>, SpreadsheetError> {
    const phase = this.phase
    switch (phase._tag) {
      case "Failed":
        return Result.fail(phase.error)
      case "Done":
        return Result.succeed([])
      case "Sniffing": {
        let first = phase.first
        let more = phase.more
        // bounded: only non-empty pieces are kept, until they pass SNIFF_CHARS
        if (text.length > 0) {
          if (first.length === 0) first = text
          else if (more === undefined) more = [text]
          else more.push(text)
        }
        const length = phase.length + text.length
        // collect one character past the sample, so that a sample that is
        // the whole text is known to be whole even before the final piece
        if (length <= SNIFF_CHARS && !final) {
          this.phase = { _tag: "Sniffing", first, more, length }
          return Result.succeed([])
        }
        // one flat string: `join` copies the pieces, as `+` would on the
        // first character read, but makes a plain string (see `lexFields`)
        const pending = more === undefined ? first : [first, ...more].join("")
        const tokenizer = this.sniff(pending, final && length <= SNIFF_CHARS)
        this.phase = { _tag: "Parsing", tokenizer }
        return this.step(tokenizer, tokenizer.parse(pending, tokenizer.start), final)
      }
      case "Parsing":
        // an empty piece (the end of input, usually) has nothing to lex
        return this.step(phase.tokenizer, text.length === 0 ? undefined : phase.tokenizer.parse(text, 0), final)
      default:
        return absurd(phase)
    }
  }

  /**
   * After a piece was tokenized (`parsed`: the error that stopped it, if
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
    return new Tokenizer(this.options, guessDelimiter(flatPrefix(text, SNIFF_CHARS), complete), 0)
  }
}

/**
 * The first `length` characters of `text`, as a flat string (see
 * `lexFields`): `slice` alone would give a cut string, and a `join` of two
 * parts copies them into a flat one.
 */
const flatPrefix = (text: string, length: number): string =>
  text.length <= length ? text : [text.slice(0, length - 1), text.slice(length - 1, length)].join("")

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
  /**
   * `field.length`, kept as a number: `field` and the values made from it
   * are strings of many internal kinds (cut, joined, one- or two-byte), and
   * a `.length` read that has seen them all is slow for the rest of the
   * process.
   */
  private fieldLength = 0
  private column = 0
  private cells: Array<Cell.Cell> = []
  private rowIndex = 0
  private cellCount = 0
  /** Characters of the pieces before the current one (for error offsets). */
  private consumed = 0
  private out: Array<Row> = []
  /** The error that stopped the current piece. */
  private error: SpreadsheetError | undefined = undefined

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
    const length = this.fieldLength + to - from
    this.fieldLength = length
    const max = this.options.limits.maxStringLength
    return length > max
      ? this.fail(new LimitExceeded({ limit: "maxStringLength", max, actual: length }))
      : true
  }

  endField(s: string, from: number, to: number): boolean {
    // the field's text so far, then its last part (most fields are only that)
    let value = this.field
    let length = this.fieldLength
    if (to > from) {
      value = length === 0 ? s.slice(from, to) : value + s.slice(from, to)
      length += to - from
      const max = this.options.limits.maxStringLength
      if (length > max) {
        return this.fail(new LimitExceeded({ limit: "maxStringLength", max, actual: length }))
      }
    }
    const column = this.column
    const maxColumns = this.options.limits.maxColumns
    if (column >= maxColumns) {
      return this.fail(new LimitExceeded({ limit: "maxColumns", max: maxColumns, actual: column + 1 }))
    }
    this.column = column + 1
    this.field = ""
    this.fieldLength = 0
    // An empty field emits no cell; every emitted cell counts.
    if (length === 0) return true
    const maxCells = this.options.limits.maxCellsPerSheet
    if (++this.cellCount > maxCells) {
      return this.fail(new LimitExceeded({ limit: "maxCellsPerSheet", max: maxCells, actual: this.cellCount }))
    }
    this.cells.push(this.options.inferTypes ? infer(column, value) : Cell.text(column, value))
    return true
  }

  endRecord(): boolean {
    const index = this.rowIndex
    const maxRows = this.options.limits.maxRows
    if (index >= maxRows) {
      return this.fail(new LimitExceeded({ limit: "maxRows", max: maxRows, actual: index + 1 }))
    }
    this.out.push({ index, hidden: false, cells: this.cells })
    this.rowIndex = index + 1
    this.cells = []
    this.column = 0
    return true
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

  /**
   * Tokenizes a piece from `from` (the first piece starts after `start`);
   * stops at the first error and returns it.
   */
  parse(s: string, from: number): SpreadsheetError | undefined {
    lexFields(s, from, this, this.ends, this)
    this.consumed += s.length
    return this.error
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
    return this.endField("", 0, 0) && this.endRecord() ? undefined : this.error
  }
}

const ERRORS = new Set(["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA"])

const PLUS = 0x2B
const MINUS = 0x2D
const DOT = 0x2E
const ZERO = 0x30
const NINE = 0x39

/** 10^0 to 10^22, the powers of ten that are exactly doubles, parsed from their literals. */
const EXACT_POWERS: ReadonlyArray<number> = Array.from({ length: 23 }, (_, k) => Number(`1e${k}`))

/** An exponent's sign and digits at `lastIndex`, ending the text. */
const EXPONENT = /[+-]?\d+$/y

/** What {@link scanDigits} has read of a number's digits so far. */
interface Digits {
  /** Digits from the first non-zero one on. */
  significant: number
  /** Those digits as an integer: exact while there are at most 15. */
  mantissa: number
}

/** Reads the digits of `s` from `i` on into `scan`; returns where they end. */
const scanDigits = (s: string, i: number, scan: Digits): number => {
  const n = s.length
  let significant = scan.significant
  let mantissa = scan.mantissa
  // progress: i increases up to n
  for (; i < n; i++) {
    const d = s.charCodeAt(i) - ZERO
    if (d < 0 || d > NINE - ZERO) break
    if (significant > 0 || d > 0) {
      significant++
      mantissa = mantissa * 10 + d
    }
  }
  scan.significant = significant
  scan.mantissa = mantissa
  return i
}

/**
 * The number `s` spells, or undefined. Decimal numbers: optional sign, no
 * extra leading zeros in the integer part (so `007` and zip codes stay
 * text), optional fraction and exponent, at most 15 digits before the
 * exponent, not counting zeros before the first non-zero digit (so long IDs
 * keep every digit), finite. `-0` and values that round to 0 are 0 (Excel
 * has no negative zero).
 *
 * Without an exponent and with at most 22 digits after the point, the value
 * is the significant digits as an integer (exact: below 10^15) divided by
 * an exact power of ten: one correctly rounded division, so the same double
 * as `Number(s)` gives, without parsing the text again.
 */
const decimal = (s: string): number | undefined => {
  const n = s.length
  const sign = s.charCodeAt(0)
  const intStart = sign === PLUS || sign === MINUS ? 1 : 0
  const scan: Digits = { significant: 0, mantissa: 0 }
  let i = scanDigits(s, intStart, scan)
  const intDigits = i - intStart
  if (intDigits > 1 && s.charCodeAt(intStart) === ZERO) return undefined
  let fraction = 0
  if (i < n && s.charCodeAt(i) === DOT) {
    const fractionStart = i + 1
    i = scanDigits(s, fractionStart, scan)
    fraction = i - fractionStart
  }
  if (intDigits === 0 && fraction === 0) return undefined
  if (scan.significant > 15) return undefined
  if (i === n) {
    // no exponent
    if (fraction < EXACT_POWERS.length) {
      const value = scan.mantissa / EXACT_POWERS[fraction]!
      return sign === MINUS && value !== 0 ? -value : value
    }
  } else {
    // an exponent, and nothing after it (most other text, such as dates, stops at the first test)
    const e = s.charCodeAt(i)
    if (e !== 0x65 && e !== 0x45) return undefined
    EXPONENT.lastIndex = i + 1
    if (!EXPONENT.test(s)) return undefined
  }
  const value = Number(s)
  return Number.isFinite(value) ? (value === 0 ? 0 : value) : undefined
}

/** Type inference for `inferTypes: true`. */
export const infer = (column: number, value: string): Cell.Cell => {
  const first = value.charCodeAt(0)
  if ((first >= ZERO && first <= NINE) || first === PLUS || first === MINUS || first === DOT) {
    const n = decimal(value)
    return n === undefined ? Cell.text(column, value) : Cell.number(column, n)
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
