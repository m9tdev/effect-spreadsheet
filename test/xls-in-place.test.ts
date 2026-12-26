/**
 * XLS records whose fixed fields are read in place, from the stream at the
 * record's offsets: a field past the record's own end is never read from
 * the bytes after it (the next record's header, a CONTINUE), whatever they
 * hold. And the index's chains of out-of-place records, made at their
 * first entry, take rows of any slot, before or after the index grew.
 * Synthetic records only.
 */
import { Effect, Exit, Stream } from "effect"
import { describe, expect, it } from "vitest"
import * as Cell from "../src/Cell.ts"
import * as Workbook from "../src/Workbook.ts"
import * as Xls from "../src/xls/index.ts"
import { failureOf } from "./helpers/run.ts"
import * as X from "./helpers/xls.ts"

const readExit = (book: X.TestBook) =>
  Effect.runPromise(Effect.exit(Effect.gen(function*() {
    const wb = yield* Xls.read(X.xls(book))
    const rows = Array.from(yield* Stream.runCollect(Workbook.rows(wb, 0)))
    const details = yield* Workbook.sheetDetails(wb, 0)
    return { wb, rows, details }
  })))
const readOk = async (book: X.TestBook) => {
  const exit = await readExit(book)
  if (Exit.isFailure(exit)) throw new Error(`read failed: ${JSON.stringify(failureOf(exit))}`)
  return exit.value
}
const one = (records: ReadonlyArray<Uint8Array>, globals: ReadonlyArray<Uint8Array> = [], biff: 5 | 8 = 8): X.TestBook => ({ biff, globals, sheets: [{ name: "S", records }] })
/** `record` with its data cut to `length` bytes. */
const cutTo = (record: Uint8Array, length: number) => X.record(record[0]! | (record[1]! << 8), Array.from(record.subarray(4)).slice(0, length))
/** A record of an unknown type, which the reader skips: its header (type, length) is what a field read past the record before it would see. */
const unknown = (type: number, length = 0) => X.record(type, new Array(length).fill(0))
const CONTINUE = 0x003C
const SHRFMLA = 0x04BC
const cellsOf = (rows: ReadonlyArray<Workbook.Row>) => rows.flatMap((r) => r.cells.map((c) => [r.index, c.column, Cell.value(c)]))

describe("xls: fixed fields read in place stop at the record's end", () => {
  const dateCell = [X.row(0), X.number(0, 0, 1, 1)]
  const value = async (globals: ReadonlyArray<Uint8Array>) => cellsOf((await readOk(one(dateCell, globals))).rows)[0]![2]

  it("a cut XF takes the General format, even before a record whose header reads as a date format", async () => {
    expect(await value([X.xf(0), X.xf(14)])).toEqual(new Date(Date.UTC(1900, 0, 1)))
    // cut to its font index: a read past it would take the next header's type (14) as the format
    expect(await value([X.xf(0), cutTo(X.xf(14), 2), unknown(14)])).toBe(1)
    // cut to nothing, before a CONTINUE of 14 bytes: a read past it would take that length (14)
    expect(await value([X.xf(0), cutTo(X.xf(14), 0), X.record(CONTINUE, new Array(14).fill(0))])).toBe(1)
  })

  it("a cut DATEMODE is the 1900 system and a cut CODEPAGE windows-1252, whatever comes next", async () => {
    expect(await value([X.datemode1904(), X.xf(0), X.xf(14)])).toEqual(new Date(Date.UTC(1904, 0, 2)))
    // a read past the cut record would take the next header's type: 1 (1904), then 1251 (Cyrillic)
    expect(await value([cutTo(X.datemode1904(), 0), unknown(1), X.xf(0), X.xf(14)])).toEqual(new Date(Date.UTC(1900, 0, 1)))
    const nameWith = async (globals: ReadonlyArray<Uint8Array>) =>
      (await readOk({ biff: 5, globals, sheets: [{ name: "", name5: [0xC0], records: [] }] })).wb.sheets[0]!.name
    expect(await nameWith([X.codepage(1251)])).toBe("\u0410")
    expect(await nameWith([cutTo(X.codepage(1251), 0), unknown(1251)])).toBe("\u00C0")
    expect(await nameWith([cutTo(X.codepage(1251), 1), unknown(0x04E3 >> 8)])).toBe("\u00C0")
  })

  it("a DIMENSIONS one byte short gives no dimension, and a COLINFO one byte short fails, before any record", async () => {
    for (const [biff, min] of [[8, 12], [5, 8]] as const) {
      // the last column's high byte would come from the next header's type (0x0203): a dimension
      const short = cutTo(X.dimensions(0, 3, 0, 2, biff), min - 1)
      expect((await readOk(one([short, X.number(0, 0, 0, 1)], [], biff))).details.dimension, `BIFF${biff}`).toBeUndefined()
      expect((await readOk(one([X.dimensions(0, 3, 0, 2, biff), X.number(0, 0, 0, 1)], [], biff))).details.dimension)
        .toEqual({ firstRow: 0, firstColumn: 0, lastRow: 2, lastColumn: 1 })
    }
    // cut in its flags: a read past it would not fail
    expect(failureOf(await readExit(one([cutTo(X.colInfo(1, 2, false), 9), unknown(1)]))))
      .toMatchObject({ _tag: "MalformedFile", reason: "truncated COLINFO" })
    expect((await readOk(one([X.colInfo(1, 2, true), unknown(0)]))).details.hiddenColumns).toEqual([{ first: 1, last: 2 }])
  })
})

describe("xls: chains of out-of-place records, made at their first entry", () => {
  /** 100 rows in order: the index has grown past its first 64 slots. */
  const inOrder = Array.from({ length: 100 }, (_, r) => X.number(r, 0, 0, r))

  it("a record out of place, and a late STRING, of a row past the 64th slot, noted after the index grew", async () => {
    const { rows } = await readOk(one([
      ...inOrder,
      // back in row 90, after row 99's cells: out of place
      X.number(90, 1, 0, 9001),
      // a formula of row 95 whose STRING comes after a SHRFMLA: noted
      X.formula(95, 2, 0, { kind: 0 }),
      X.record(SHRFMLA, new Array(14).fill(0)),
      X.string("late")
    ]))
    const cells = cellsOf(rows)
    expect(cells).toContainEqual([90, 1, 9001])
    expect(cells).toContainEqual([95, 2, "late"])
    expect(rows.find((r) => r.index === 90)!.cells.map((c) => c.column)).toEqual([0, 1])
    expect(cells).toHaveLength(102)
  })

  it("chains begun before the index grows keep their entries through the growth", async () => {
    const { rows } = await readOk(one([
      X.number(0, 0, 0, 0),
      X.number(1, 0, 0, 1),
      X.number(0, 1, 0, 2),
      X.formula(1, 1, 0, { kind: 0 }),
      X.record(SHRFMLA, new Array(14).fill(0)),
      X.string("early"),
      ...inOrder.slice(2),
      X.number(1, 2, 0, 3),
      // and a row past the slots there were before the growth
      X.number(80, 1, 0, 8001)
    ]))
    const cells = cellsOf(rows)
    expect(cells.slice(0, 5)).toEqual([[0, 0, 0], [0, 1, 2], [1, 0, 1], [1, 1, "early"], [1, 2, 3]])
    expect(cells).toContainEqual([80, 1, 8001])
    expect(cells).toHaveLength(104)
  })
})
