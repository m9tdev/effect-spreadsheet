/**
 * Field lexing for delimited text, shared by the parser and the delimiter
 * sniffer: one state machine for quotes and line breaks, with the delimiters
 * given as a set (the one delimiter when parsing, every candidate while
 * sniffing). It can be fed in pieces of any size: a piece may end anywhere,
 * inside a quoted field, between `""`, or between CR and LF.
 *
 * - Records end at LF, CR or CRLF outside quotes.
 * - A field starting with `"` is quoted: `""` is a literal quote, line
 *   breaks and delimiters are literal. After the closing quote comes a
 *   delimiter, a line break, or other text (see `FieldSink.afterQuote`).
 * - A quote inside an unquoted field is literal.
 *
 * @internal
 */

const QUOTE = 0x22
const LF = 0x0A
const CR = 0x0D

/**
 * Which characters end a field, as a table indexed by UTF-16 code unit: 1
 * at each delimiter and at CR and LF, 0 elsewhere. Built by `fieldEnds`.
 * A table rather than a predicate function: the lexer's inner loop looks
 * up every character, and a lookup keeps it as fast as comparing with one
 * known delimiter, whether the lexer serves the parser or the sniffer.
 */
export type FieldEnds = Uint8Array

/**
 * The field ends for a set of delimiters: character codes other than a
 * quote, CR or LF (the lexer gives those their own meaning).
 */
export const fieldEnds = (delimiters: ReadonlyArray<number>): FieldEnds => {
  const ends = new Uint8Array(0x10000)
  ends[LF] = 1
  ends[CR] = 1
  // progress: one delimiter per iteration
  for (const d of delimiters) ends[d] = 1
  return ends
}

/**
 * Field-end tables of single delimiters, shared: building one fills 64 KiB,
 * which would dominate the read of a small input. A table is never written
 * after it is built. At most TABLES_KEPT are kept.
 */
const tables = new Map<number, FieldEnds>()
const TABLES_KEPT = 8

/** The field ends for one delimiter, shared with every other user of that delimiter. */
export const fieldEndsOf = (delimiter: number): FieldEnds => {
  let ends = tables.get(delimiter)
  if (ends === undefined) {
    if (tables.size >= TABLES_KEPT) tables.clear()
    ends = fieldEnds([delimiter])
    tables.set(delimiter, ends)
  }
  return ends
}

export const Mode = {
  /** At the start of a field. */
  FieldStart: 0,
  /** Inside an unquoted field. */
  Unquoted: 1,
  /** Inside a quoted field. */
  Quoted: 2,
  /** Just saw a `"` inside a quoted field: `""`, the closing quote, or other text follows. */
  QuoteInQuoted: 3
} as const
export type Mode = typeof Mode[keyof typeof Mode]

/** Where lexing stands between pieces of text. */
export interface LexState {
  mode: Mode
  /** The previous piece ended with a CR record terminator: a LF next belongs to it. */
  skipLF: boolean
  /** The current record has consumed a character other than its line break. */
  recordStarted: boolean
}

export const lexState = (): LexState => ({ mode: Mode.FieldStart, skipLF: false, recordStarted: false })

/**
 * What the lexer reports, in order. A field's characters come in parts:
 * `text` for each part but the last, and the last part (maybe empty) with
 * the field's end, so an unquoted field within one piece is one call.
 * Each method returns true to go on, or false to stop lexing (the sink
 * keeps why); after false the lexer returns at once and the state is not
 * meant to be lexed further.
 */
export interface FieldSink {
  /** Characters `from` to `to` (exclusive, `to > from`) of `s` belong to the current field. */
  text(s: string, from: number, to: number): boolean
  /**
   * Characters `from` to `to` (exclusive, maybe none) of `s` end the
   * current field, and the character at `to` ends it: a delimiter, or a
   * line break (then `endRecord` follows).
   */
  endField(s: string, from: number, to: number): boolean
  /**
   * The record ends at the line break that ended its last field.
   * `started`: the record had a character before its line break.
   */
  endRecord(started: boolean): boolean
  /**
   * The character at `at` of the piece follows a closing quote and is not a
   * quote, delimiter or line break. True reads it leniently: the quoted
   * part has ended and the rest of the field, from `at`, is literal.
   */
  afterQuote(at: number): boolean
}

/**
 * Finds where fields end in one string by `indexOf`, which is many times
 * faster than reading characters one by one once a field is more than a
 * few characters long: the nearest of the next delimiter, LF and CR. Each
 * is searched again only once the lexer has passed it, so all searches in
 * a string read each character at most once per kind. `begin` before each
 * new string.
 */
export class FieldEndSearch {
  protected readonly delimiter: string
  protected nextDelimiter = -1
  protected nextLF = -1
  protected nextCR = -1
  /** `delimiter`: the one character in the lexer's `ends` besides CR and LF. */
  constructor(delimiter: string) {
    this.delimiter = delimiter
  }

  /** Before a new string: forgets the last one's positions. */
  begin(): void {
    this.nextDelimiter = -1
    this.nextLF = -1
    this.nextCR = -1
  }

  /** Where the field at `i` of `s` ends: its delimiter, LF or CR, or `s.length`. */
  end(s: string, i: number): number {
    const n = s.length
    let d = this.nextDelimiter
    if (d < i) {
      d = s.indexOf(this.delimiter, i)
      if (d < 0) d = n
      this.nextDelimiter = d
    }
    let lf = this.nextLF
    if (lf < i) {
      lf = s.indexOf("\n", i)
      if (lf < 0) lf = n
      this.nextLF = lf
    }
    let cr = this.nextCR
    if (cr < i) {
      cr = s.indexOf("\r", i)
      if (cr < 0) cr = n
      this.nextCR = cr
    }
    const j = d < lf ? d : lf
    return cr < j ? cr : j
  }
}

/**
 * `FieldEndSearch`, with the usual delimiters (those the delimiter guess
 * picks from) searched for as literals: JavaScriptCore finds a
 * one-character literal about 3 ns per call sooner than the same character
 * in a variable (5 against 8 ns per field in Bun), a third of a search's
 * cost. Only Bun gets it (see `fieldEndSearch`): with it WebKit read
 * large CSV files no faster and Firefox 2 to 7% slower, so the others keep
 * the plain search.
 */
export class LiteralFieldEndSearch extends FieldEndSearch {
  private readonly code: number
  constructor(delimiter: string) {
    super(delimiter)
    this.code = delimiter.charCodeAt(0)
  }

  override end(s: string, i: number): number {
    const n = s.length
    let d = this.nextDelimiter
    if (d < i) {
      const code = this.code
      d = code === 0x2C
        ? s.indexOf(",", i)
        : code === 0x09
        ? s.indexOf("\t", i)
        : code === 0x3B
        ? s.indexOf(";", i)
        : code === 0x7C
        ? s.indexOf("|", i)
        : s.indexOf(this.delimiter, i)
      if (d < 0) d = n
      this.nextDelimiter = d
    }
    let lf = this.nextLF
    if (lf < i) {
      lf = s.indexOf("\n", i)
      if (lf < 0) lf = n
      this.nextLF = lf
    }
    let cr = this.nextCR
    if (cr < i) {
      cr = s.indexOf("\r", i)
      if (cr < 0) cr = n
      this.nextCR = cr
    }
    const j = d < lf ? d : lf
    return cr < j ? cr : j
  }
}

/** Whether the runtime is Bun, which gets `LiteralFieldEndSearch`. */
const LITERALS = (globalThis as { readonly Bun?: unknown }).Bun !== undefined

/**
 * The field-end search for `delimiter`: `LiteralFieldEndSearch` in Bun,
 * `FieldEndSearch` elsewhere. A runtime makes only one of them, so the
 * lexer's call stays monomorphic.
 */
export const fieldEndSearch = (delimiter: string, literals: boolean = LITERALS): FieldEndSearch =>
  literals ? new LiteralFieldEndSearch(delimiter) : new FieldEndSearch(delimiter)

/**
 * Lexes `s` from `from`, reporting to `sink` and keeping its place in
 * `state` for the next piece. Stops at the end of `s`, or as soon as the
 * sink returns false.
 */
export const lexFields = (s: string, from: number, state: LexState, ends: FieldEnds, sink: FieldSink): void => {
  const n = s.length
  let i = from
  // the state in locals while lexing (the hot loop), written back at the end
  let mode: Mode = state.mode
  let started = state.recordStarted
  let skipLF = state.skipLF
  if (skipLF && i < n) {
    skipLF = false
    if (s.charCodeAt(i) === LF) i++
  }
  // progress: every iteration moves `i` forward by at least 1, or leaves
  // the loop. `i` never decreases.
  while (i < n) {
    if (mode === Mode.Quoted) {
      const j = s.indexOf('"', i)
      if (j < 0) {
        // i < n: the rest of the piece is in the field
        sink.text(s, i, n)
        i = n
        break
      }
      mode = Mode.QuoteInQuoted
      if (j > i && !sink.text(s, i, j)) break
      i = j + 1
      continue // `i` advanced
    }
    // the field's last part starts here
    const last = i
    if (mode === Mode.QuoteInQuoted) {
      const c = s.charCodeAt(i)
      if (c === QUOTE) {
        mode = Mode.Quoted
        if (!sink.text('"', 0, 1)) break
        i++
        continue // `i` advanced
      }
      if (ends[c] === 0) {
        // text after the closing quote: the scan below consumes at least `c`
        if (!sink.afterQuote(i)) break
        mode = Mode.Unquoted
      }
    } else if (mode === Mode.FieldStart && s.charCodeAt(i) === QUOTE) {
      mode = Mode.Quoted
      started = true
      i++
      continue // `i` advanced
    }
    if (mode !== Mode.QuoteInQuoted) {
      mode = Mode.Unquoted
      let j = i
      // progress: j increases up to n
      for (; j < n; j++) {
        if (ends[s.charCodeAt(j)] !== 0) break
      }
      if (j === n) {
        // the field goes on in the next piece
        if (j > i) {
          started = true
          sink.text(s, i, j)
        }
        i = n
        break
      }
      i = j
    }
    // the character at `i` ends the field: a delimiter or a line break
    const c = s.charCodeAt(i)
    mode = Mode.FieldStart
    if (!sink.endField(s, last, i)) break
    if (c !== LF && c !== CR) {
      started = true
      i++
      continue // `i` advanced
    }
    const had = started || i > last
    started = false
    if (!sink.endRecord(had)) break
    i++
    if (c === CR) {
      // a LF right after belongs to this line break, also in the next piece
      if (i === n) skipLF = true
      else if (s.charCodeAt(i) === LF) i++
    }
  }
  state.mode = mode
  state.recordStarted = started
  state.skipLF = skipLF
}

/**
 * `lexFields`, with the ends of fields that aren't empty found by `search`
 * (begun for `s`) instead of by reading their characters: the same events
 * and state for the same input. `ends` must hold only the search's
 * delimiter besides CR and LF. A twin rather than a branch in `lexFields`:
 * in V8 and Firefox, a branch in its hot loop made reads of short fields
 * 2-7% slower, and the delimiter guess (which reads) shares `lexFields`.
 */
export const lexFieldsSearching = (
  s: string,
  from: number,
  state: LexState,
  ends: FieldEnds,
  sink: FieldSink,
  search: FieldEndSearch
): void => {
  const n = s.length
  let i = from
  // the state in locals while lexing (the hot loop), written back at the end
  let mode: Mode = state.mode
  let started = state.recordStarted
  let skipLF = state.skipLF
  if (skipLF && i < n) {
    skipLF = false
    if (s.charCodeAt(i) === LF) i++
  }
  // progress: every iteration moves `i` forward by at least 1, or leaves
  // the loop. `i` never decreases.
  while (i < n) {
    if (mode === Mode.Quoted) {
      const j = s.indexOf('"', i)
      if (j < 0) {
        // i < n: the rest of the piece is in the field
        sink.text(s, i, n)
        i = n
        break
      }
      mode = Mode.QuoteInQuoted
      if (j > i && !sink.text(s, i, j)) break
      i = j + 1
      continue // `i` advanced
    }
    // the field's last part starts here
    const last = i
    if (mode === Mode.QuoteInQuoted) {
      const c = s.charCodeAt(i)
      if (c === QUOTE) {
        mode = Mode.Quoted
        if (!sink.text('"', 0, 1)) break
        i++
        continue // `i` advanced
      }
      if (ends[c] === 0) {
        // text after the closing quote: the scan below consumes at least `c`
        if (!sink.afterQuote(i)) break
        mode = Mode.Unquoted
      }
    } else if (mode === Mode.FieldStart && s.charCodeAt(i) === QUOTE) {
      mode = Mode.Quoted
      started = true
      i++
      continue // `i` advanced
    }
    if (mode !== Mode.QuoteInQuoted) {
      mode = Mode.Unquoted
      let j = i
      if (ends[s.charCodeAt(j)] === 0) {
        // a field that isn't empty: the character at `i` ends no field, so
        // its end is past `i` (progress as in `lexFields`)
        j = search.end(s, i)
      }
      if (j === n) {
        // the field goes on in the next piece
        if (j > i) {
          started = true
          sink.text(s, i, j)
        }
        i = n
        break
      }
      i = j
    }
    // the character at `i` ends the field: a delimiter or a line break
    const c = s.charCodeAt(i)
    mode = Mode.FieldStart
    if (!sink.endField(s, last, i)) break
    if (c !== LF && c !== CR) {
      started = true
      i++
      continue // `i` advanced
    }
    const had = started || i > last
    started = false
    if (!sink.endRecord(had)) break
    i++
    if (c === CR) {
      // a LF right after belongs to this line break, also in the next piece
      if (i === n) skipLF = true
      else if (s.charCodeAt(i) === LF) i++
    }
  }
  state.mode = mode
  state.recordStarted = started
  state.skipLF = skipLF
}
