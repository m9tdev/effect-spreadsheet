import { Effect, Stream } from "effect"
import { describe, expect, it } from "vitest"
import * as Cell from "../src/Cell.ts"
import { ownedCopies, worthCopying } from "../src/internal/owned.ts"
import * as Workbook from "../src/Workbook.ts"
import * as Xlsx from "../src/xlsx/index.ts"
import { xlsx } from "./helpers/xlsx.ts"

// The reader copies the strings it keeps, a batch per decoded piece of the
// part, unless they cover half of the piece or more. These parts are
// megabytes long, so the values come in many batches, some copied (pieces
// of short values) and some not (pieces of 3000+ character values), and a
// string can span two pieces.

/**
 * String k, with markup to escape: in each run of 1000, 950 with lengths
 * around the 13-character mark (their pieces are copied), then 50 of 3000+
 * characters (their pieces are not).
 */
const text = (k: number): string =>
  k % 1000 >= 950 ? `${k}<&>é€😀 ${"y".repeat(3000 + (k % 500))}` : `${k}<&>é ${"x".repeat(20)}`.slice(0, 10 + (k % 6))

const escape = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")

const values = (rows: ReadonlyArray<Workbook.Row>) => rows.map((row) => row.cells.map((cell) => Cell.value(cell)))

describe("xlsx: kept strings are copies of the part's text", () => {
  it("copies are exact and in order, lone surrogates and every character class included", () => {
    const inputs = ["", "a", "\ud800", "x\udfffy", "😀".repeat(20), "\u0000\u001f\"\\/\n\t", "é€".repeat(40), text(7)]
    expect(ownedCopies(inputs)).toEqual(inputs)
  })

  it("a piece's values are copied only when the views among them (13+ characters) cover less than half of it", () => {
    const view = "v".repeat(13)
    const short = "s".repeat(12)
    expect(worthCopying([view], 27)).toBe(true)
    expect(worthCopying([view], 26)).toBe(false)
    // a 12-character value is no view: it neither counts nor needs a copy
    expect(worthCopying([short, view], 27)).toBe(true)
    expect(worthCopying([short, view], 26)).toBe(false)
    // the views' lengths add up
    expect(worthCopying([view, view], 53)).toBe(true)
    expect(worthCopying([view, view], 52)).toBe(false)
    expect(worthCopying([short, short], 1000)).toBe(false)
    expect(worthCopying([], 1000)).toBe(false)
    // the end of a part has no piece length: its values are always copied
    expect(worthCopying([view.repeat(1000)], Infinity)).toBe(true)
  })

  it("every shared string, across many pieces, comes out unchanged at its index", async () => {
    const strings = Array.from({ length: 10_000 }, (_, k) => text(k))
    // each string once, in reverse order, so an index off by one or a
    // batch put back at the wrong place shows
    const data = strings.map((_, k) => `<row r="${k + 1}"><c r="A${k + 1}" t="s"><v>${strings.length - 1 - k}</v></c></row>`)
    const bytes = await xlsx({ sharedStrings: strings, sheets: [{ name: "S", data: data.join("") }] })
    const rows = await Effect.runPromise(Effect.gen(function*() {
      const wb = yield* Xlsx.read(bytes)
      return Array.from(yield* Stream.runCollect(Workbook.rows(wb, 0)))
    }))
    expect(values(rows)).toEqual(strings.map((_, k) => [strings[strings.length - 1 - k]]))
  })

  it("inline and str text cells, across many pieces, keep their values, columns and rows", async () => {
    const count = 10_000
    const data = Array.from({ length: count }, (_, k) =>
      `<row r="${k + 1}">` +
      `<c r="A${k + 1}" t="inlineStr"><is><t>${escape(text(k))}</t></is></c>` +
      `<c r="B${k + 1}" t="str"><v>${escape(text(k + 1))}</v></c>` +
      `<c r="C${k + 1}" t="s"><v>${k % 2}</v></c>` +
      `<c r="D${k + 1}"><v>${k}</v></c>` +
      `</row>`)
    const shared = ["shared string zero", "one"]
    const bytes = await xlsx({ sharedStrings: shared, sheets: [{ name: "S", data: data.join("") }] })
    const rows = await Effect.runPromise(Effect.gen(function*() {
      const wb = yield* Xlsx.read(bytes)
      return Array.from(yield* Stream.runCollect(Workbook.rows(wb, 0)))
    }))
    expect(rows.map((row) => row.index)).toEqual(Array.from({ length: count }, (_, k) => k))
    expect(rows.map((row) => row.cells.map((cell) => cell.column))).toEqual(Array.from({ length: count }, () => [0, 1, 2, 3]))
    expect(values(rows)).toEqual(Array.from({ length: count }, (_, k) => [text(k), text(k + 1), shared[k % 2], k]))
  })
})
