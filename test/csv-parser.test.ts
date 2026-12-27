import { assert, describe, it } from "@effect/vitest"
import * as Result from "effect/Result"
import * as Cell from "../src/Cell.ts"
import { CsvParser } from "../src/internal/csv/parser.ts"
import { SNIFF_CHARS } from "../src/internal/csv/sniff.ts"
import type { SpreadsheetError } from "../src/SpreadsheetError.ts"
import * as SpreadsheetLimits from "../src/SpreadsheetLimits.ts"
import type { Row } from "../src/Workbook.ts"

const parser = (options: { delimiter?: string; strict?: boolean } = {}) =>
  new CsvParser({
    delimiter: options.delimiter?.charCodeAt(0),
    inferTypes: false,
    strict: options.strict ?? false,
    limits: SpreadsheetLimits.defaults
  })

const aoa = (rows: ReadonlyArray<Row>): Array<Array<unknown>> =>
  rows.map((row) => {
    const out: Array<unknown> = []
    for (const cell of row.cells) out[cell.column] = Cell.value(cell)
    return Array.from(out)
  })

type Fed = Result.Result<Array<Row>, SpreadsheetError>

/** The rows of a feed that must not fail. */
const rowsOf = (r: Fed): Array<Row> => {
  if (Result.isFailure(r)) return assert.fail(`unexpected ${r.failure._tag}`)
  return r.success
}

/** The error of a feed that must fail. */
const errorOf = (r: Fed): SpreadsheetError => {
  if (Result.isSuccess(r)) return assert.fail("expected an error")
  return r.failure
}

/** The offset of a MalformedFile error, from a feed that must fail. */
const malformedOffset = (r: Fed): number | undefined => {
  const error = errorOf(r)
  if (error._tag !== "MalformedFile") return assert.fail("expected a MalformedFile error")
  return error.offset
}

/**
 * Feeds the pieces in order (the last one as final) the way the reader does:
 * stop at the first error, after taking any rows that came before it.
 */
const feedAll = (pieces: ReadonlyArray<string>, options: { delimiter?: string; strict?: boolean } = {}) => {
  const p = parser(options)
  const rows: Array<Row> = []
  for (let k = 0; k < pieces.length; k++) {
    const r = p.feed(pieces[k]!, k === pieces.length - 1)
    if (Result.isFailure(r)) return { rows: aoa(rows), error: r.failure._tag }
    rows.push(...r.success)
    if (p.error !== undefined) return { rows: aoa(rows), error: p.error._tag }
  }
  return { rows: aoa(rows), error: undefined }
}

describe("csv parser: tokenizer states across pieces", () => {
  // Each prefix, fed as one piece, leaves the tokenizer in the named state.
  const prefixes: ReadonlyArray<[string, string]> = [
    ["start of input", ""],
    ["start of a record after LF", "a\n"],
    ["start of a record after CR", "a\r"],
    ["start of a field after a delimiter", "a,"],
    ["inside an unquoted field", "a,b"],
    ["inside a quoted field", 'a,"b'],
    ["after a quote inside a quoted field", 'a,"b"']
  ]
  const nexts: ReadonlyArray<[string, string | undefined]> = [
    ["a quote", '"'],
    ["the delimiter", ","],
    ["CR", "\r"],
    ["LF", "\n"],
    ["another character", "x"],
    ["end of input", undefined]
  ]

  for (const strict of [false, true]) {
    for (const [state, prefix] of prefixes) {
      for (const [kind, next] of nexts) {
        it(`${strict ? "strict" : "lenient"}: ${state}, then ${kind} in the next piece`, () => {
          const pieces = next === undefined ? [prefix] : [prefix, next, "z\n"]
          const whole = feedAll([pieces.join("")], { delimiter: ",", strict })
          assert.deepStrictEqual(feedAll(pieces, { delimiter: ",", strict }), whole)
          // every other split point gives the same result too
          const text = pieces.join("")
          for (let cut = 0; cut <= text.length; cut++) {
            assert.deepStrictEqual(feedAll([text.slice(0, cut), text.slice(cut)], { delimiter: ",", strict }), whole)
          }
        })
      }
    }
  }

  it("CR and LF split across pieces are one line break", () => {
    const expected = { rows: [["a"], ["b"]], error: undefined }
    assert.deepStrictEqual(feedAll(["a\r", "\nb\r\n"], { delimiter: "," }), expected)
    assert.deepStrictEqual(feedAll(["a\r", "\n", "b\r", "\n"], { delimiter: "," }), expected)
    // two CRs are two line breaks, with a blank row between them
    assert.deepStrictEqual(feedAll(["a\r", "\r", "\nb"], { delimiter: "," }), { rows: [["a"], [], ["b"]], error: undefined })
  })

  it("a quote right after a CR line break opens a quoted field", () => {
    for (const pieces of [['a\r"b,c"\r'], ["a\r", '"b,c"\r'], ["a\r", '"', 'b,c"\r']]) {
      assert.deepStrictEqual(feedAll(pieces, { delimiter: ",", strict: true }), { rows: [["a"], ["b,c"]], error: undefined })
    }
  })

  it("a closing quote at end of input ends the field and the record", () => {
    for (const strict of [false, true]) {
      assert.deepStrictEqual(feedAll(['"a"'], { delimiter: ",", strict }), { rows: [["a"]], error: undefined })
      assert.deepStrictEqual(feedAll(['x,"a', '"'], { delimiter: ",", strict }), { rows: [["x", "a"]], error: undefined })
    }
  })

  it("an unterminated quoted field at end of input keeps its text (lenient) or fails (strict)", () => {
    assert.deepStrictEqual(feedAll(["a\n", '"b'], { delimiter: "," }), { rows: [["a"], ["b"]], error: undefined })
    assert.deepStrictEqual(feedAll(["a\n", '"b'], { delimiter: ",", strict: true }), { rows: [["a"]], error: "MalformedFile" })
  })

  it("a line break at end of input adds no row; a delimiter at end of input ends a record", () => {
    for (const end of ["\n", "\r", "\r\n"]) {
      assert.deepStrictEqual(feedAll(["a" + end], { delimiter: "," }), { rows: [["a"]], error: undefined })
    }
    assert.deepStrictEqual(feedAll(["a", ","], { delimiter: "," }), { rows: [["a"]], error: undefined })
    assert.deepStrictEqual(feedAll(["a\n", ","], { delimiter: "," }), { rows: [["a"], []], error: undefined })
  })
})

describe("csv parser: steps", () => {
  const lines = (n: number) => "ab\n".repeat(n)

  /** The rows of each step of a piece: `push`, then `drain` until nothing is backlogged. */
  const stepsOf = (p: CsvParser, text: string): Array<Array<Row>> => {
    const steps = [rowsOf(p.push(text, false))]
    // progress: each drain parses at least one character of the backlog
    while (p.backlogged) steps.push(rowsOf(p.drain()))
    return steps
  }

  it("push parses only a first step of a big piece, and drain the rest in growing steps of at most 64 Ki characters", () => {
    // rows of 100 characters: the steps are bounded by characters, not rows
    const long = (n: number) => `${"x".repeat(99)}\n`.repeat(n)
    const p = parser({ delimiter: "," })
    const steps = stepsOf(p, long(2000)).map((rows) => rows.length)
    // the first step is 1 Ki characters, the next ones grow
    assert.isAtMost(steps[0]!, Math.ceil(1024 / 100))
    assert.isAbove(steps[1]!, steps[0]!)
    assert.isAbove(steps[2]!, steps[1]!)
    assert.isAtMost(Math.max(...steps), Math.ceil(65536 / 100))
    assert.isAtMost(steps.length, 10)
    assert.strictEqual(steps.reduce((a, b) => a + b, 0), 2000)
    // a later piece of 64 Ki characters is one step
    assert.strictEqual(rowsOf(p.push(long(655), false)).length, 655)
    assert.isFalse(p.backlogged)
    // and feed gives the same rows in one go
    assert.strictEqual(rowsOf(parser({ delimiter: "," }).feed(long(2000), false)).length, 2000)
  })

  it("a step also ends after a number of rows (128 at first, 4096 at most), and the next one goes on right after the last row: LF, CRLF, CR, blank lines", () => {
    for (const line of ["ab\n", "a\r\n", "a\r", "\n", "\r\n"]) {
      const p = parser({ delimiter: "," })
      const steps = stepsOf(p, line.repeat(30_000))
      assert.isAtMost(steps[0]!.length, 128, JSON.stringify(line))
      assert.isAtMost(Math.max(...steps.map((rows) => rows.length)), 4096, JSON.stringify(line))
      const rows = steps.flat()
      assert.deepStrictEqual(rows.map((r) => r.index), Array.from({ length: 30_000 }, (_, k) => k), JSON.stringify(line))
      const value = line.replace(/[\r\n]/g, "")
      assert.isTrue(aoa(rows).every((row) => row.join() === value), JSON.stringify(line))
    }
  })

  it("error offsets count from the start of the input in every step", () => {
    // `x` after the closing quote: in a later step of the first piece, and in a second piece
    const head = lines(1000)
    const fed = parser({ delimiter: ",", strict: true }).feed(head + '"a"x\n', true)
    assert.strictEqual(rowsOf(fed).length, 1000)
    const one = parser({ delimiter: ",", strict: true })
    one.feed(head + '"a"x\n', true)
    assert.strictEqual(one.error?._tag === "MalformedFile" && one.error.offset, 3003)
    const two = parser({ delimiter: ",", strict: true })
    assert.strictEqual(rowsOf(two.feed(head, false)).length, 1000)
    assert.strictEqual(malformedOffset(two.feed('"a"x\n', true)), 3003)
    // an unterminated quote at the end of a multi-step piece
    const open = parser({ delimiter: ",", strict: true })
    assert.strictEqual(rowsOf(open.feed(head + '"a', true)).length, 1000)
    assert.strictEqual(open.error?._tag === "MalformedFile" && open.error.offset, 3002)
  })
})

describe("csv parser: steps and errors", () => {
  it("an error in a later step with no rows of its own: feed gives the rows before it, then the error", () => {
    // the first step (1 Ki characters) ends inside the long field, the error is in the next one
    const alone = parser({ delimiter: ",", strict: true })
    assert.strictEqual(malformedOffset(alone.feed(`${"x".repeat(1100)},"a"x\n`, true)), 1104)
    const after = parser({ delimiter: ",", strict: true })
    assert.strictEqual(rowsOf(after.feed(`${"ab\n".repeat(50)}${"x".repeat(1000)},"a"x\n`, true)).length, 50)
    assert.strictEqual(after.error?._tag === "MalformedFile" && after.error.offset, 1154)
  })

  it("after an error in the middle of a piece nothing is backlogged, so a drain loop ends", () => {
    const p = parser({ delimiter: ",", strict: true })
    const r = p.push(`${"ab\n".repeat(50)}${"x".repeat(1000)},"a"x\n${"ab\n".repeat(1000)}`, true)
    assert.strictEqual(rowsOf(r).length, 50)
    assert.isTrue(p.backlogged)
    assert.strictEqual(malformedOffset(p.drain()), 1154)
    assert.isFalse(p.backlogged)
  })

  it("drain with nothing backlogged changes nothing: no rows while sniffing, none once done, the error after one", () => {
    const sniffing = parser()
    assert.deepStrictEqual(rowsOf(sniffing.push("a;b\n", false)), [])
    assert.deepStrictEqual(rowsOf(sniffing.drain()), [])
    // the input did not end: the next piece still comes in the same rows
    assert.deepStrictEqual(aoa(rowsOf(sniffing.push("c;d\n", true))), [["a", "b"], ["c", "d"]])
    assert.deepStrictEqual(rowsOf(sniffing.drain()), [])
    const failed = parser({ delimiter: ",", strict: true })
    errorOf(failed.push('"a"x', true))
    assert.strictEqual(malformedOffset(failed.drain()), 3)
  })
})

describe("csv parser: lifecycle", () => {
  it("a sep= line split across pieces sets the delimiter and is not a row", () => {
    const p = parser()
    assert.deepStrictEqual(rowsOf(p.feed("se", false)), [])
    assert.deepStrictEqual(rowsOf(p.feed("p=;\r", false)), [])
    assert.deepStrictEqual(aoa(rowsOf(p.feed("\na;b,c\n", true))), [["a", "b,c"]])
  })

  it("error offsets count the sep= line", () => {
    // `x` follows the closing quote at index 9: 6 chars of `sep=;\n`, then `"a"`
    for (const pieces of [['sep=;\n"a"x'], ["sep=;\n", '"a"x'], ["sep", '=;\n"a"', "x"]]) {
      const p = parser({ strict: true })
      const results = pieces.map((piece, k) => p.feed(piece, k === pieces.length - 1))
      assert.strictEqual(malformedOffset(results[results.length - 1]!), 9)
    }
    // an unterminated quote is reported at the end of input: 6 + 2 chars
    assert.strictEqual(malformedOffset(parser({ strict: true }).feed('sep=;\n"a', true)), 8)
    // without a sep= line the offsets start at the first character
    assert.strictEqual(malformedOffset(parser({ strict: true }).feed('"a"x', true)), 3)
  })

  it("a sep= line whose CR and LF are split, before a sample of more than 16 Ki chars", () => {
    const body = "a;b\n".repeat(SNIFF_CHARS / 4)
    const p = parser()
    assert.deepStrictEqual(rowsOf(p.feed("sep=|\r", false)), [])
    const rows = rowsOf(p.feed("\n" + body, false))
    assert.strictEqual(rows.length, SNIFF_CHARS / 4)
    assert.deepStrictEqual(aoa(rows)[0], ["a;b"])
  })

  it("with fewer than 16 Ki chars, sniffing waits for the final piece", () => {
    const p = parser()
    assert.deepStrictEqual(rowsOf(p.feed("a;b\n", false)), [])
    assert.deepStrictEqual(rowsOf(p.feed("c;d", false)), [])
    assert.deepStrictEqual(aoa(rowsOf(p.feed("", true))), [["a", "b"], ["c", "d"]])
  })

  it("sniffing starts once more than 16 Ki chars are collected", () => {
    const text = "a;b\n".repeat(SNIFF_CHARS / 4) + "c"
    const p = parser()
    assert.deepStrictEqual(rowsOf(p.feed(text.slice(0, -1), false)), [])
    const rows = rowsOf(p.feed(text.slice(-1), false))
    assert.strictEqual(rows.length, SNIFF_CHARS / 4)
    assert.deepStrictEqual(aoa(rows)[0], ["a", "b"])
  })

  it("a text of exactly 16 Ki chars is sniffed whole, its unterminated last line included", () => {
    // `;` is consistent only without the last line, which holds only `,`
    const text = ("a;b\nc;d\n" + "x,".repeat(SNIFF_CHARS)).slice(0, SNIFF_CHARS)
    const cellsPerRow = (rows: Array<Row>) => aoa(rows).map((row) => row.length)
    // the trailing `,` ends the last field, which adds no cell
    const expected = [1, 1, SNIFF_CHARS / 2 - 4]
    // in one final piece
    assert.deepStrictEqual(cellsPerRow(rowsOf(parser().feed(text, true))), expected)
    // or with the end of input in a later, empty piece, as the reader does
    const p = parser()
    assert.deepStrictEqual(rowsOf(p.feed(text, false)), [])
    assert.deepStrictEqual(cellsPerRow(rowsOf(p.feed("", true))), expected)
  })

  it("after an error, every feed returns that same error", () => {
    const p = parser({ delimiter: ",", strict: true })
    assert.deepStrictEqual(aoa(rowsOf(p.feed('a\n"b"x\nc\n', false))), [["a"]])
    const error = p.error
    assert.strictEqual(error?._tag, "MalformedFile")
    assert.strictEqual(errorOf(p.feed("d\n", false)), error)
    assert.strictEqual(errorOf(p.feed("e\n", true)), error)
    assert.strictEqual(p.error, error)
  })

  it("an error with no rows before it is returned at once", () => {
    const p = parser({ delimiter: ",", strict: true })
    const error = errorOf(p.feed('"b"x', false))
    assert.strictEqual(error._tag, "MalformedFile")
    assert.strictEqual(p.error, error)
    assert.strictEqual(errorOf(p.feed("", true)), error)
  })

  it("after the final piece, later feeds give no rows", () => {
    const p = parser({ delimiter: "," })
    assert.deepStrictEqual(aoa(rowsOf(p.feed("a\nb", true))), [["a"], ["b"]])
    assert.deepStrictEqual(rowsOf(p.feed("c\n", false)), [])
    assert.deepStrictEqual(rowsOf(p.feed("d\n", true)), [])
    assert.strictEqual(p.error, undefined)
  })
})
