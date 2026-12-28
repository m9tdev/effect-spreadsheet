import { assert, describe, it } from "@effect/vitest"
import fc from "fast-check"
import {
  fieldEnds,
  fieldEndSearch,
  fieldEndsOf,
  type FieldSink,
  lexFields,
  lexFieldsSearching,
  type LexState,
  lexState,
  Mode
} from "../src/internal/csv/lex.ts"
import { guessDelimiter } from "../src/internal/csv/sniff.ts"

type Event =
  | readonly ["field", string, string]
  | readonly ["record", string, boolean]
  | readonly ["afterQuote", number]

/**
 * Records what the lexer reports, as whole fields: the text parts of a
 * field are joined, and the character that ends it is kept. `afterQuote`
 * offsets count from the start of the whole input (pieces are fed in
 * order). `stopAt`: return false on that event (counted from 0).
 */
class Recorder implements FieldSink {
  readonly events: Array<Event> = []
  field = ""
  offset = 0
  calls = 0
  readonly stopAt: number
  readonly lenient: boolean
  constructor(stopAt = -1, lenient = true) {
    this.stopAt = stopAt
    this.lenient = lenient
  }

  private go(): boolean {
    return this.calls++ !== this.stopAt
  }

  text(s: string, from: number, to: number): boolean {
    assert.isTrue(to > from, "text parts are not empty")
    this.field += s.slice(from, to)
    return this.go()
  }

  endField(s: string, from: number, to: number): boolean {
    assert.isTrue(to >= from)
    const field = this.field + s.slice(from, to)
    this.field = ""
    this.events.push(["field", field, s[to]!])
    return this.go()
  }

  endRecord(started: boolean): boolean {
    const last = this.events[this.events.length - 1]
    assert.isTrue(last !== undefined && last[0] === "field" && (last[2] === "\n" || last[2] === "\r"))
    this.events.push(["record", last![2] as string, started])
    return this.go()
  }

  afterQuote(at: number): boolean {
    this.events.push(["afterQuote", this.offset + at])
    return this.lenient && this.go()
  }
}

/**
 * Lexes the pieces in order with one state; returns the events and the
 * state. `search`: lex with `lexFieldsSearching`, which finds the ends of
 * fields by searching for the first delimiter (`"literal"`: with the
 * search Bun gets, which has the usual delimiters as literals).
 */
const lex = (
  pieces: ReadonlyArray<string>,
  delimiters: ReadonlyArray<string> = [","],
  sink = new Recorder(),
  search: boolean | "literal" = false
) => {
  const state = lexState()
  const ends = fieldEnds(delimiters.map((d) => d.charCodeAt(0)))
  // one search for all pieces, begun before each, as the parser uses it
  const fieldEnd = fieldEndSearch(delimiters[0] ?? ",", search === "literal")
  for (const piece of pieces) {
    fieldEnd.begin()
    if (search) lexFieldsSearching(piece, 0, state, ends, sink, fieldEnd)
    else lexFields(piece, 0, state, ends, sink)
    sink.offset += piece.length
  }
  return { events: sink.events, state, open: sink.field }
}

/** `text` cut at the given points (taken modulo its length + 1). */
const cutAt = (text: string, cuts: ReadonlyArray<number>): Array<string> => {
  const points = [...new Set(cuts.map((c) => c % (text.length + 1)))].sort((a, b) => a - b)
  const pieces: Array<string> = []
  let at = 0
  // progress: one cut point per iteration
  for (const p of points) {
    pieces.push(text.slice(at, p))
    at = p
  }
  pieces.push(text.slice(at))
  return pieces
}

describe("csv lexer", () => {
  it("field ends: the delimiters, CR and LF, and nothing else", () => {
    const ends = fieldEnds([0x3B, 0x2603])
    assert.strictEqual(ends.length, 0x10000)
    const set: Array<number> = []
    ends.forEach((v, c) => {
      if (v !== 0) set.push(c)
    })
    assert.deepStrictEqual(set, [0x0A, 0x0D, 0x3B, 0x2603])
  })

  it("field ends of one delimiter are shared, and only a few are kept", () => {
    const semicolon = fieldEndsOf(0x3B)
    assert.strictEqual(fieldEndsOf(0x3B), semicolon)
    assert.deepStrictEqual(fieldEndsOf(0x3B), fieldEnds([0x3B]))
    assert.notStrictEqual(fieldEndsOf(0x2C), semicolon)
    assert.deepStrictEqual(fieldEndsOf(0x2C), fieldEnds([0x2C]))
    // after 8 other delimiters the table was dropped and is built again
    // progress: d increases up to 0x41 + 8
    for (let d = 0x41; d < 0x41 + 8; d++) fieldEndsOf(d)
    const again = fieldEndsOf(0x3B)
    assert.notStrictEqual(again, semicolon)
    assert.deepStrictEqual(again, semicolon)
  })

  it("reports fields and records, with the character that ends each field", () => {
    const { events, state } = lex(["a,b\r\nc,\"d,\"\"e\"\"\"\n\n,\r"])
    assert.deepStrictEqual(events, [
      ["field", "a", ","],
      ["field", "b", "\r"],
      ["record", "\r", true],
      ["field", "c", ","],
      ["field", 'd,"e"', "\n"],
      ["record", "\n", true],
      // a blank line: a record with one empty field, and nothing before its line break
      ["field", "", "\n"],
      ["record", "\n", false],
      ["field", "", ","],
      ["field", "", "\r"],
      ["record", "\r", true]
    ])
    assert.deepStrictEqual(state, { mode: Mode.FieldStart, skipLF: true, recordStarted: false })
  })

  it("a record started by an empty quoted field or a delimiter has started", () => {
    assert.deepStrictEqual(lex(['""\n']).events, [["field", "", "\n"], ["record", "\n", true]])
    assert.deepStrictEqual(lex([",\n"]).events, [["field", "", ","], ["field", "", "\n"], ["record", "\n", true]])
    assert.deepStrictEqual(lex(["a\n"]).events, [["field", "a", "\n"], ["record", "\n", true]])
  })

  it("every delimiter of the set ends a field; other candidates are text", () => {
    assert.deepStrictEqual(lex(["a;b|c,d\n"], [";", "|"]).events, [
      ["field", "a", ";"],
      ["field", "b", "|"],
      ["field", "c,d", "\n"],
      ["record", "\n", true]
    ])
  })

  it("a quote opens a quoted field only at its start", () => {
    assert.deepStrictEqual(lex(['a"b,"c,d"\n']).events, [
      ["field", 'a"b', ","],
      ["field", "c,d", "\n"],
      ["record", "\n", true]
    ])
  })

  it("text after a closing quote: reported at its offset, then read leniently", () => {
    const { events } = lex(['"ab"c"d,', '"x"', "y\n"])
    assert.deepStrictEqual(events, [
      ["afterQuote", 4],
      ["field", 'abc"d', ","],
      ["afterQuote", 11],
      ["field", "xy", "\n"],
      ["record", "\n", true]
    ])
  })

  it("a delimiter or line break right after a closing quote ends the field: no text after the quote", () => {
    assert.deepStrictEqual(lex(['"a",b']).events, [["field", "a", ","]])
    assert.deepStrictEqual(lex(['"a";"b"\r\n'], [";"]).events, [
      ["field", "a", ";"],
      ["field", "b", "\r"],
      ["record", "\r", true]
    ])
  })

  it("stops at once when the sink says so, at any event, reading or searching for field ends", () => {
    const text = 'a,"b""c"x\r\nd\nlong field,e\n'
    // progress: three passes
    for (const search of [false, true, "literal"] as const) {
      const whole = new Recorder()
      const all = lex([text], [","], whole, search).events
      assert.strictEqual(whole.calls, 12)
      // progress: k increases up to the number of sink calls
      for (let k = 0; k < whole.calls; k++) {
        const sink = new Recorder(k)
        lex([text], [","], sink, search)
        assert.strictEqual(sink.calls, k + 1, `stopped after call ${k}`)
        // what was reported before the stop is a prefix of the full run
        assert.deepStrictEqual(sink.events, all.slice(0, sink.events.length))
      }
    }
    // afterQuote returning false stops too
    const strict = new Recorder(-1, false)
    lex(['"a"b,c\n'], [","], strict)
    assert.deepStrictEqual(strict.events, [["afterQuote", 3]])
  })

  it("an open field and record at the end of the input are left in the state", () => {
    const { events, state, open } = lex(['a,"b\nc'])
    assert.deepStrictEqual(events, [["field", "a", ","]])
    assert.strictEqual(open, "b\nc")
    assert.deepStrictEqual(state, { mode: Mode.Quoted, skipLF: false, recordStarted: true })
    assert.deepStrictEqual(lex(["ab"]).state, { mode: Mode.Unquoted, skipLF: false, recordStarted: true })
    assert.deepStrictEqual(lex([""]).state, { mode: Mode.FieldStart, skipLF: false, recordStarted: false })
  })

  it("a CR at the end of a piece and a LF at the start of the next are one line break", () => {
    const { events } = lex(["a\r", "\nb\r", "", "\n"])
    assert.deepStrictEqual(events, [["field", "a", "\r"], ["record", "\r", true], ["field", "b", "\r"], [
      "record",
      "\r",
      true
    ]])
    // a CR then another CR is two line breaks
    assert.strictEqual(lex(["a\r", "\r"]).events.length, 4)
  })

  it("starts at `from`", () => {
    const state: LexState = lexState()
    const sink = new Recorder()
    lexFields("sep=;\na;b\n", 6, state, fieldEnds([0x3B]), sink)
    assert.deepStrictEqual(sink.events, [["field", "a", ";"], ["field", "b", "\n"], ["record", "\n", true]])
  })

  it("any split into pieces gives the same fields, records and state", () => {
    const alphabet = fc.constantFrom("a", "é", "😀", ",", ";", '"', '"', '""', "\r", "\n", "\r\n", " ")
    fc.assert(
      fc.property(
        fc.array(alphabet, { maxLength: 60 }).map((xs) => xs.join("")),
        fc.array(fc.nat(), { maxLength: 8 }),
        (text, cuts) => {
          assert.deepStrictEqual(lex(cutAt(text, cuts), [",", ";"]), lex([text], [",", ";"]))
        }
      ),
      { numRuns: 2000 }
    )
  })

  it("finding field ends by search gives the same fields, records and state as reading every character", () => {
    // long runs and empty fields, CR, LF and CRLF in any mix; `;` is text here
    const alphabet = fc.constantFrom("a", "é", "😀", "abcdefghijklmnopqrstuvwxyz", ",", ";", '"', '""', "\r", "\n", "\r\n", " ")
    fc.assert(
      fc.property(
        fc.array(alphabet, { maxLength: 200 }).map((xs) => xs.join("")),
        fc.array(fc.nat(), { maxLength: 8 }),
        (text, cuts) => {
          const pieces = cutAt(text, cuts)
          const read = lex(pieces, [","])
          assert.deepStrictEqual(lex(pieces, [","], new Recorder(), true), read)
          assert.deepStrictEqual(lex(pieces, [","], new Recorder(), "literal"), read)
        }
      ),
      { numRuns: 3000 }
    )
  })

  it("both searches find the usual delimiters and any other one, the others being text", () => {
    const long = "x".repeat(40)
    const delimiters = [",", "\t", ";", "|", ":", "é"]
    // progress: one delimiter, then one kind of search, per iteration
    for (const d of delimiters) {
      const others = delimiters.filter((o) => o !== d).join("")
      const row = [long, `${long}${others}${long}`, "", "a", long].join(d)
      const text = `${row}\n${row}\r\n${row}`
      const read = lex([text], [d])
      for (const search of [true, "literal"] as const) {
        const searched = lex([text], [d], new Recorder(), search)
        assert.deepStrictEqual(searched, read)
        const fields = searched.events.filter((e) => e[0] === "field")
        // three rows of 5 fields; the last field is still open
        assert.strictEqual(fields.length, 14)
        assert.deepStrictEqual(fields[1], ["field", `${long}${others}${long}`, d])
        assert.strictEqual(searched.open, long)
      }
    }
  })

  it("searches find each delimiter, CR and LF after long and short fields alike", () => {
    // long fields, short ones and empty ones, after CRLF, CR and LF
    const long = "x".repeat(40)
    const text = `${Array(16).fill(long).join(",")}\r\n${"a,".repeat(20)}b\r${long};${long}\n,,${long}`
    const searched = lex([text], [","], new Recorder(), true)
    assert.deepStrictEqual(searched, lex([text], [","]))
    const fields = searched.events.filter((e) => e[0] === "field")
    assert.strictEqual(fields.length, 16 + 21 + 1 + 2)
    assert.deepStrictEqual(fields[15], ["field", long, "\r"])
    assert.deepStrictEqual(fields[37], ["field", `${long};${long}`, "\n"])
    assert.strictEqual(searched.open, long)
  })
})

describe("csv delimiter guess", () => {
  it("a guess doesn't depend on the guesses before it", () => {
    // `;` once, then a line without it, cut off: `,` counts only in the cut-off line
    const sample = "a;b\nc\n"
    assert.strictEqual(guessDelimiter(sample, false), 0x3B)
    // a guess that counted 4 `,` in the line it was reading when the sample ended
    assert.strictEqual(guessDelimiter("a;b\nc;d\nx,y,z,w,v", false), 0x3B)
    assert.strictEqual(guessDelimiter(sample, false), 0x3B)
    // and after a guess that stopped at 64 lines
    assert.strictEqual(guessDelimiter("a,b,c\n".repeat(70), false), 0x2C)
    assert.strictEqual(guessDelimiter(sample, false), 0x3B)
    assert.strictEqual(guessDelimiter("", true), 0x2C)
  })

  it("any order of guesses gives the same guesses", () => {
    const samples = fc.array(fc.constantFrom("a", ",", ";", "\t", "|", '"', "\n", "\r\n"), { maxLength: 40 }).map((xs) =>
      xs.join("")
    )
    fc.assert(
      fc.property(fc.array(fc.tuple(samples, fc.boolean()), { minLength: 1, maxLength: 6 }), (cases) => {
        const forward = cases.map(([s, complete]) => guessDelimiter(s, complete))
        const backward = [...cases].reverse().map(([s, complete]) => guessDelimiter(s, complete)).reverse()
        assert.deepStrictEqual(forward, backward)
      }),
      { numRuns: 1000 }
    )
  })
})
