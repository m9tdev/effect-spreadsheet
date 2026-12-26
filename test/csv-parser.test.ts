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

  it("the delimiter is guessed from the first 16 Ki chars only, in one piece or several", () => {
    // two lines with `;`, then a line cut off at 16 Ki chars (left out of the
    // guess); its 3 `,` come after the cut and would outvote the 2 `;`
    const text = "a;b\nc;d\n" + "x".repeat(SNIFF_CHARS) + ",,,\n"
    const firstRows = (rows: Array<Row>) => aoa(rows).slice(0, 2)
    assert.deepStrictEqual(firstRows(rowsOf(parser().feed(text, true))), [["a", "b"], ["c", "d"]])
    const p = parser()
    assert.deepStrictEqual(rowsOf(p.feed(text.slice(0, 100), false)), [])
    assert.deepStrictEqual(firstRows(rowsOf(p.feed(text.slice(100), true))), [["a", "b"], ["c", "d"]])
  })

  it("the last of the first 16 Ki chars counts in the guess, once", () => {
    const firstRows = (text: string) => aoa(rowsOf(parser().feed(text, true))).slice(0, 2)
    // a line break as that char ends a third line, with no `;` and 3 `,`:
    // `;` is no longer on every line, and `,` is more frequent
    const lineBreak = "a;b\nc;d\n" + "x".repeat(SNIFF_CHARS - 12) + ",,,\n" + "e;f\n"
    assert.deepStrictEqual(firstRows(lineBreak), [["a;b"], ["c;d"]])
    // a `,` as that char makes 2 in the line being read, against 3 `;` in all
    // (counted twice, it would tie and win the tie-break)
    const comma = "a;b\na;b;c\n" + "x".repeat(SNIFF_CHARS - 12) + ",," + "y\n"
    assert.deepStrictEqual(firstRows(comma), [["a", "b"], ["a", "b", "c"]])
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
