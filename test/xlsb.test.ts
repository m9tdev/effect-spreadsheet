import { readFileSync } from "node:fs"
import { Effect, Exit, Stream } from "effect"
import * as Result from "effect/Result"
import { describe, expect, it } from "vitest"
import * as Cell from "../src/Cell.ts"
import { RecordSplitter } from "../src/internal/biff12/records.ts"
import { partRels } from "../src/internal/opc.ts"
import { NO_STYLES } from "../src/internal/numFmt.ts"
import { readStyles } from "../src/internal/xlsb/parts.ts"
import { SheetRows } from "../src/internal/xlsb/sheet.ts"
import { definedNames, MAX_BOOKS, MAX_XTIS, readExternalBooks, readWorkbookBin } from "../src/internal/xlsb/workbook.ts"
import { open } from "../src/internal/zip/archive.ts"
import * as Spreadsheet from "../src/Spreadsheet.ts"
import type { LimitOverrides } from "../src/SpreadsheetLimits.ts"
import * as SpreadsheetLimits from "../src/SpreadsheetLimits.ts"
import * as Workbook from "../src/Workbook.ts"
import * as Xlsb from "../src/xlsb/index.ts"
import { counter, metered } from "./helpers/meter.ts"
import { failureOf } from "./helpers/run.ts"
import * as B from "./helpers/xlsb.ts"

const readExit = (bytes: Uint8Array, limits?: LimitOverrides) =>
  Effect.runPromise(Effect.exit(Effect.gen(function*() {
    const wb = yield* Xlsb.read(bytes, { limits })
    const sheets: Array<Array<Workbook.Row>> = []
    const details: Array<Workbook.SheetDetails> = []
    for (const sheet of wb.sheets) {
      sheets.push(Array.from(yield* Stream.runCollect(Workbook.rows(wb, sheet.index))))
      details.push(yield* Workbook.sheetDetails(wb, sheet.index))
    }
    return { wb, sheets, details }
  })))

const readOk = async (book: B.TestBook, limits?: LimitOverrides) => {
  const exit = await readExit(await B.xlsb(book), limits)
  if (Exit.isFailure(exit)) throw new Error(`read failed: ${JSON.stringify(failureOf(exit))}`)
  return exit.value
}
const errorOf = async (book: B.TestBook, limits?: LimitOverrides) => failureOf(await readExit(await B.xlsb(book), limits))
const one = (body: ReadonlyArray<Uint8Array>, book: Omit<B.TestBook, "sheets"> = {}): B.TestBook => ({ ...book, sheets: [{ name: "S", part: B.sheetBin(body) }] })

const values = (rows: ReadonlyArray<Workbook.Row>) =>
  rows.map((r) => [r.index, r.hidden, r.cells.map((c) => [c.column, c._tag, Cell.value(c) instanceof Date ? (Cell.value(c) as Date).toISOString() : Cell.value(c)])])

/** Cell styles for the tests: 0 General, 1 built-in date (14), 2 custom "0.000", 3 custom date. */
const STYLES = { xfs: [0, 14, 164, 165], formats: { 164: "0.000", 165: "yyyy-mm-dd hh:mm" } }

describe("xlsb reader", () => {
  it("reads a sheet state code other than 1 (hidden) or 2 (very hidden) as visible", async () => {
    const { wb } = await readOk({ sheets: [{ name: "Three", state: 3 }, { name: "Big", state: 0x102 }] })
    expect(wb.sheets.map((s) => s.visibility)).toEqual(["visible", "visible"])
  })

  it("reads sheets in order with their visibility, through Spreadsheet.read too", async () => {
    const book: B.TestBook = { sheets: [{ name: "Data" }, { name: "Hidden", state: 1 }, { name: "Very", state: 2 }] }
    const { wb } = await readOk(book)
    expect(wb.format).toBe("xlsb")
    expect(wb.sheets).toEqual([
      { name: "Data", index: 0, visibility: "visible" },
      { name: "Hidden", index: 1, visibility: "hidden" },
      { name: "Very", index: 2, visibility: "veryHidden" }
    ])
    const bytes = await B.xlsb(book)
    expect(await Effect.runPromise(Spreadsheet.detectFormat(bytes))).toBe("xlsb")
    const viaRead = await Effect.runPromise(Spreadsheet.read(bytes))
    expect(viaRead.format).toBe("xlsb")
    expect(viaRead.sheets.map((s) => s.name)).toEqual(["Data", "Hidden", "Very"])
  })

  it("reads every cell type, with numFmt on numbers and dates from date formats", async () => {
    const { sheets } = await readOk(one([
      B.rowHdr(0),
      B.rk(0, B.rkInt(42)),
      B.rk(1, B.rkInt(1234) | 1),
      B.rk(2, B.rkDouble(1.5)),
      B.real(3, 3.25, 2),
      B.cellSt(4, "inline"),
      B.isst(5, 1),
      B.cellBool(6, true),
      B.cellError(7, 0x07),
      B.blank(8),
      B.rstring(9, "rich"),
      B.rowHdr(1),
      B.fmlaNum(0, 7),
      B.fmlaString(1, "result"),
      B.fmlaBool(2, false),
      B.fmlaError(3, 0x2A),
      B.real(4, 45000.5, 1),
      B.rk(5, B.rkInt(45000), 3),
      B.cellError(6, 0x99),
      B.real(7, NaN),
      B.real(8, -0)
    ], { strings: ["zero", "one"], ...STYLES }))
    expect(values(sheets[0]!)).toEqual([
      [0, false, [
        [0, "Number", 42], [1, "Number", 12.34], [2, "Number", 1.5], [3, "Number", 3.25], [4, "Text", "inline"], [5, "Text", "one"],
        [6, "Boolean", true], [7, "Error", "#DIV/0!"], [8, "Empty", undefined], [9, "Text", "rich"]
      ]],
      [1, false, [
        [0, "Number", 7], [1, "Text", "result"], [2, "Boolean", false], [3, "Error", "#N/A"],
        [4, "Date", "2023-03-15T12:00:00.000Z"], [5, "Date", "2023-03-15T00:00:00.000Z"], [6, "Error", "#N/A"], [7, "Error", "#NUM!"], [8, "Number", 0]
      ]]
    ])
    const cells = sheets[0]![0]!.cells
    expect(cells[3]!.numFmt).toBe("0.000")
    expect(cells[0]!.numFmt).toBeUndefined()
    expect(sheets[0]![1]!.cells[4]!.numFmt).toBe("mm-dd-yy")
    expect(sheets[0]![1]!.cells[5]!.numFmt).toBe("yyyy-mm-dd hh:mm")
    expect(Object.is((sheets[0]![1]!.cells[8] as Cell.NumberCell).value, -0)).toBe(false)
    // formulas aren't decompiled
    expect(sheets[0]![1]!.cells.every((c) => c.formula === undefined)).toBe(true)
  })

  it("a cell's style is its low 24 bits: the flags byte above (fPhShow) doesn't change it", async () => {
    const { sheets } = await readOk(one([B.rowHdr(0), B.real(0, 45000, 1 | 0x01000000)], STYLES))
    expect(values(sheets[0]!)).toEqual([[0, false, [[0, "Date", "2023-03-15T00:00:00.000Z"]]]])
  })

  it("cell styles: one number format per format id, shared; styles past maxCellXfs aren't kept", async () => {
    const bytes = await B.xlsb({ sheets: [{ name: "S" }], xfs: [0, 14, 164, 14, 164], formats: { 164: "0.000" }, method: "store" })
    const limits = SpreadsheetLimits.defaults
    const archive = Result.getOrThrow(open(bytes, limits))
    const read = (max?: number) => Effect.runPromise(readStyles(archive, archive.find("xl/styles.bin")!, limits, max))
    const styles = await read()
    expect(styles.count).toBe(5)
    expect(styles.format(1)).toBe(styles.format(3))
    expect(styles.format(2)).toBe(styles.format(4))
    expect([styles.format(1)?.date, styles.format(2)?.code, styles.format(5)]).toEqual([true, "0.000", undefined])
    const capped = await read(2)
    expect([capped.count, capped.format(1)?.date, capped.format(2)]).toEqual([2, true, undefined])
  })

  it("a custom number format given twice with the same id: the last one wins", async () => {
    const stylesPart = B.concat([
      B.record(0x116),
      B.record(0x267, B.u32(2)),
      B.fmt(164, "0.00"),
      B.fmt(164, "yyyy-mm-dd"),
      B.record(0x268),
      B.record(0x269, B.u32(2)),
      B.xf(0),
      B.xf(164),
      B.record(0x26A),
      B.record(0x117)
    ])
    const { sheets } = await readOk(one([B.rowHdr(0), B.real(0, 45000, 1)], { stylesPart }))
    expect(sheets[0]![0]!.cells[0]).toEqual(Cell.date(0, new Date("2023-03-15T00:00:00.000Z"), { numFmt: "yyyy-mm-dd" }))
  })

  it("dates in the 1904 system; serials outside Excel's dates stay numbers", async () => {
    const { sheets } = await readOk(one([B.rowHdr(0), B.real(0, 0, 1), B.real(1, -1, 1), B.real(2, 1e9, 1)], { ...STYLES, date1904: true }))
    expect(values(sheets[0]!)).toEqual([[0, false, [[0, "Date", "1904-01-01T00:00:00.000Z"], [1, "Number", -1], [2, "Number", 1e9]]]])
  })

  it("short cells (no column field) follow the previous cell's column", async () => {
    const { sheets } = await readOk(one([
      B.rowHdr(3),
      B.shortRk(B.rkInt(1)),
      B.shortReal(2.5),
      B.cellSt(5, "five"),
      B.shortSt("six"),
      B.shortIsst(0),
      B.shortBool(true),
      B.shortError(0x17),
      B.shortBlank(),
      B.rowHdr(4),
      B.shortBlank()
    ], { strings: ["s0"] }))
    expect(values(sheets[0]!)).toEqual([
      [3, false, [[0, "Number", 1], [1, "Number", 2.5], [5, "Text", "five"], [6, "Text", "six"], [7, "Text", "s0"], [8, "Boolean", true], [9, "Error", "#REF!"], [10, "Empty", undefined]]],
      [4, false, [[0, "Empty", undefined]]]
    ])
  })

  it("record 0x003F isn't a cell (no short rich string): it adds nothing and doesn't move the short cells' column", async () => {
    // laid out as a short rich string would be: style u32, flags byte, wide string
    const r3f = B.record(0x3F, [...B.u32(0), 1, ...B.wide("not a cell")])
    const { sheets } = await readOk(one([B.rowHdr(0), B.rk(2, B.rkInt(1)), r3f, B.shortRk(B.rkInt(2)), B.rowHdr(1), r3f]))
    expect(values(sheets[0]!)).toEqual([[0, false, [[2, "Number", 1], [3, "Number", 2]]], [1, false, []]])
  })

  it("rows are sparse: rows left out aren't emitted, rows without cells are; far cells cost one cell", async () => {
    const { sheets, details } = await readOk({
      sheets: [{ name: "S", part: B.sheetBin([B.rowHdr(0), B.rk(0, B.rkInt(1)), B.rowHdr(5), B.rowHdr(1048575), B.rk(16383, B.rkInt(2))], { before: [B.wsDim(0, 1048575, 0, 16383)] }) }]
    })
    expect(values(sheets[0]!)).toEqual([[0, false, [[0, "Number", 1]]], [5, false, []], [1048575, false, [[16383, "Number", 2]]]])
    expect(details[0]!.dimension).toEqual({ firstRow: 0, firstColumn: 0, lastRow: 1048575, lastColumn: 16383 })
  })

  it("cells out of order are sorted, keeping the last of a column", async () => {
    const { sheets } = await readOk(one([B.rowHdr(0), B.rk(3, B.rkInt(3)), B.rk(1, B.rkInt(1)), B.rk(3, B.rkInt(33)), B.rk(0, B.rkInt(0))]))
    expect(values(sheets[0]!)).toEqual([[0, false, [[0, "Number", 0], [1, "Number", 1], [3, "Number", 33]]]])
  })

  it("the same column twice in a row gives one cell, the last", async () => {
    const { sheets } = await readOk(one([B.rowHdr(0), B.rk(0, B.rkInt(1)), B.rk(0, B.rkInt(2))]))
    expect(values(sheets[0]!)).toEqual([[0, false, [[0, "Number", 2]]]])
  })

  describe("the open row", () => {
    it("a row closed by the end of the sheet data stays closed when the sheet data starts again", async () => {
      expect(await errorOf(one([B.rowHdr(0), B.rk(0, B.rkInt(1)), B.endSheetData(), B.beginSheetData(), B.blank(1)]))).toMatchObject({
        _tag: "MalformedFile",
        reason: "cell record 0x1 outside a row"
      })
    })

    it("a row still open at the end of the part, with no end of the sheet data, is emitted once", async () => {
      const part = B.concat([B.beginSheet(), B.beginSheetData(), B.rowHdr(0), B.rk(0, B.rkInt(1)), B.rowHdr(2), B.rk(1, B.rkInt(2))])
      const { sheets } = await readOk({ sheets: [{ name: "S", part }] })
      expect(values(sheets[0]!)).toEqual([[0, false, [[0, "Number", 1]]], [2, false, [[1, "Number", 2]]]])
    })
  })

  /** Cells the reader holds for its open row. */
  const heldCells = (rows: SheetRows): number => rows.rows.held

  it("a row repeating its columns holds at most 2 x maxColumns cells", () => {
    const limits = { ...SpreadsheetLimits.defaults, maxColumns: 8 }
    const rows = new SheetRows({ part: "t.bin", strings: undefined, styles: NO_STYLES, date1904: false, limits })
    const splitter = new RecordSplitter("t.bin", limits.maxRecordBytes)
    const feed = (bytes: Uint8Array) => expect(splitter.feed(bytes, rows.handle)).toBeUndefined()
    feed(B.beginSheetData())
    feed(B.rowHdr(0))
    let most = 0
    // progress: k up to 1000
    for (let k = 0; k < 1000; k++) {
      feed(B.rk(7 - (k % 8), B.rkInt(k)))
      most = Math.max(most, heldCells(rows))
    }
    expect(most).toBeLessThanOrEqual(16)
    // more than one pass over the columns is held before a compaction
    expect(most).toBeGreaterThan(8)
    expect(rows.end()).toBeUndefined()
    const out = rows.take()
    expect(out[0]!.cells.map((c) => c.column)).toEqual([0, 1, 2, 3, 4, 5, 6, 7])
    expect(out[0]!.cells.map((c) => Cell.value(c))).toEqual([999, 998, 997, 996, 995, 994, 993, 992])
  })

  it("chart sheets have no rows; macro-enabled packages read the same", async () => {
    const { wb, sheets } = await readOk({
      sheets: [{ name: "S", part: B.sheetBin([B.rowHdr(0), B.rk(0, B.rkInt(1))]) }, { name: "Chart", kind: "chartsheet" }],
      extra: [{ name: "xl/vbaProject.bin", data: new Uint8Array([0xD0, 0xCF, 0x11, 0xE0, 1, 2, 3]) }]
    })
    expect(wb.sheets.map((s) => s.name)).toEqual(["S", "Chart"])
    expect(sheets[1]).toEqual([])
    expect(values(sheets[0]!)).toEqual([[0, false, [[0, "Number", 1]]]])
  })

  it("record numbers inside future-record blocks, and cell numbers outside the sheet data, aren't cells", async () => {
    const frt = [B.record(0x23, [2, 0x0E, 1, 0]), B.record(0x01, [0, 0, 0, 0, 8, 0, 0, 0, 0]), B.record(0x00, [1]), B.record(0x24)]
    const { sheets, details } = await readOk({
      sheets: [{ name: "S", part: B.sheetBin([B.rowHdr(0), B.rk(0, B.rkInt(1)), ...frt, B.rk(1, B.rkInt(2))], { before: frt, after: [...frt, B.blank(3), B.record(0x00, [1])] }) }]
    })
    expect(values(sheets[0]!)).toEqual([[0, false, [[0, "Number", 1], [1, "Number", 2]]]])
    expect(details[0]).toEqual({ hiddenColumns: [], merges: [] })
  })

  it("a future-record block left open at the end of the sheet is MalformedFile, for rows and for details", async () => {
    const begin = B.record(0x23, B.u32(0))
    // the block opens after row 0 and swallows row 1, the end of the sheet data and the merge
    const part = B.concat([
      B.beginSheet(),
      B.beginSheetData(),
      B.rowHdr(0),
      B.rk(0, B.rkInt(1)),
      begin,
      B.rowHdr(1, true),
      B.rk(0, B.rkInt(2)),
      B.endSheetData(),
      B.mergeCell(0, 1, 0, 1),
      B.endSheet()
    ])
    const at = B.concat([B.beginSheet(), B.beginSheetData(), B.rowHdr(0), B.rk(0, B.rkInt(1))]).length
    const wb = await Effect.runPromise(Xlsb.read(await B.xlsb({ sheets: [{ name: "S", part }] })))
    const expected = { _tag: "MalformedFile", reason: "future-record block not closed", part: "xl/worksheets/sheet1.bin", offset: at }
    expect(failureOf(await Effect.runPromiseExit(Stream.runCollect(Workbook.rows(wb, 0))))).toMatchObject(expected)
    expect(failureOf(await Effect.runPromiseExit(Workbook.sheetDetails(wb, 0)))).toMatchObject(expected)
  })

  it("a row index given again, or going back, is MalformedFile at its row header, not a second row", async () => {
    const malformed = (reason: string, offset: number) => ({ _tag: "MalformedFile", format: "xlsb", reason, offset })
    const rows = [B.rowHdr(0), B.rk(0, B.rkInt(1)), B.rowHdr(1), B.rk(0, B.rkInt(2))]
    const at = B.sheetBin(rows).length - B.concat([B.endSheetData(), B.endSheet()]).length
    // rows 0, 1, 0 (the second 0 hidden): not a second row 0 with its own hidden flag
    expect(await errorOf(one([...rows, B.rowHdr(0, true), B.rk(1, B.rkInt(3))]))).toMatchObject(malformed("row 1 after row 2", at))
    expect(await errorOf(one([...rows, B.rowHdr(1)]))).toMatchObject(malformed("row 2 after row 2", at))
  })

  it("a bad row header past the rows taken doesn't fail an early stop", async () => {
    // enough rows before the bad one that it comes in a later slice
    const rows: Array<Uint8Array> = []
    for (let r = 0; r < 10_000; r++) rows.push(B.rowHdr(r), B.rk(0, B.rkInt(r)))
    rows.push(B.rowHdr(0))
    const wb = await Effect.runPromise(Xlsb.read(await B.xlsb(one(rows))))
    expect(failureOf(await Effect.runPromiseExit(Stream.runCollect(Workbook.rows(wb, 0))))).toMatchObject({ _tag: "MalformedFile", reason: "row 1 after row 10000" })
    const first = Array.from(await Effect.runPromise(Stream.runCollect(Stream.take(Workbook.rows(wb, 0), 2))))
    expect(values(first)).toEqual([[0, false, [[0, "Number", 0]]], [1, false, [[0, "Number", 1]]]])
  })

  describe("rows completed before an error", () => {
    /** The rows a consumer sees before the stream ends or fails, and the error. */
    const untilError = async (bytes: Uint8Array, limits?: LimitOverrides) => {
      const wb = await Effect.runPromise(Xlsb.read(bytes))
      const seen: Array<Workbook.Row> = []
      const exit = await Effect.runPromiseExit(Stream.runForEach(Workbook.rows(wb, 0, { limits }), (row) => Effect.sync(() => seen.push(row))))
      return { indexes: seen.map((row) => row.index), error: failureOf(exit) }
    }
    const tenRows = Array.from({ length: 10 }, (_, r) => [B.rowHdr(r), B.rk(0, B.rkInt(r))]).flat()

    it("come out before the error when they share its slice", async () => {
      const bad = await untilError(await B.xlsb(one([...tenRows, B.rowHdr(3)])))
      expect(bad.indexes).toEqual([0, 1, 2, 3, 4, 5, 6, 7, 8, 9])
      expect(bad.error).toMatchObject({ _tag: "MalformedFile", reason: "row 4 after row 10" })
      const limited = await untilError(await B.xlsb(one(tenRows)), { maxRows: 5 })
      expect(limited.indexes).toEqual([0, 1, 2, 3, 4])
      expect(limited.error).toMatchObject({ _tag: "LimitExceeded", limit: "maxRows" })
    })

    it("don't depend on where the part is split into slices", async () => {
      // the same rows and bad row header, in one slice, or with a row of
      // 7000 blank cells (about 70 KB) that puts rows 0-4 in an earlier slice
      const filler = Array.from({ length: 7000 }, (_, k) => B.blank(k))
      const rows = (r: number) => r === 5 ? [B.rowHdr(5), ...filler] : [B.rowHdr(r)]
      const small = await untilError(await B.xlsb(one([...Array.from({ length: 10 }, (_, r) => B.rowHdr(r)), B.rowHdr(3)])))
      const big = await untilError(await B.xlsb(one([...Array.from({ length: 10 }, (_, r) => rows(r)).flat(), B.rowHdr(3)])))
      for (const read of [small, big]) {
        expect(read.indexes).toEqual([0, 1, 2, 3, 4, 5, 6, 7, 8, 9])
        expect(read.error).toMatchObject({ _tag: "MalformedFile", reason: "row 4 after row 10" })
      }
    })

    it("a part cut inside a record ends with the rows before the open row, then MalformedFile; the open row is not emitted", async () => {
      const part = B.concat([B.beginSheet(), B.beginSheetData(), B.rowHdr(0), B.rk(0, B.rkInt(1)), B.rowHdr(1), B.rk(0, B.rkInt(2)), B.real(1, 3.5)])
      const cut = await untilError(await B.xlsb({ sheets: [{ name: "S", part: part.subarray(0, part.length - 4) }] }))
      expect(cut.indexes).toEqual([0])
      expect(cut.error).toMatchObject({ _tag: "MalformedFile", reason: expect.stringContaining("runs past the end of the part") })
    })

    it("can be taken without the error when it is in their slice", async () => {
      const wb = await Effect.runPromise(Xlsb.read(await B.xlsb(one([...tenRows, B.rowHdr(3)]))))
      const first = Array.from(await Effect.runPromise(Stream.runCollect(Stream.take(Workbook.rows(wb, 0), 3))))
      expect(values(first)).toEqual([[0, false, [[0, "Number", 0]]], [1, false, [[0, "Number", 1]]], [2, false, [[0, "Number", 2]]]])
    })
  })

  it("stored (uncompressed) parts read the same as deflated ones", async () => {
    const book = one([B.rowHdr(2, true), B.isst(1, 0)], { strings: ["x"], method: "store" })
    const { sheets } = await readOk(book)
    expect(values(sheets[0]!)).toEqual([[2, true, [[1, "Text", "x"]]]])
  })

  it("a leading U+FEFF is kept in shared strings, inline strings and sheet names", async () => {
    const { wb, sheets } = await readOk({
      sheets: [{ name: "\uFEFFSheet", part: B.sheetBin([B.rowHdr(0), B.isst(0, 0), B.cellSt(1, "\uFEFFinline")]) }],
      strings: ["\uFEFFshared"]
    })
    expect(wb.sheets[0]!.name).toBe("\uFEFFSheet")
    expect(values(sheets[0]!)).toEqual([[0, false, [[0, "Text", "\uFEFFshared"], [1, "Text", "\uFEFFinline"]]]])
  })

  it("rows can be streamed again, with other limits", async () => {
    const wb = await Effect.runPromise(Xlsb.read(await B.xlsb(one([B.rowHdr(0), B.rk(0, B.rkInt(1)), B.rowHdr(1), B.rk(0, B.rkInt(2))]))))
    const twice = await Effect.runPromise(Effect.zip(Stream.runCollect(Workbook.rows(wb, 0)), Stream.runCollect(Workbook.rows(wb, "s"))))
    expect(twice[0]).toEqual(twice[1])
    const exit = await Effect.runPromiseExit(Stream.runCollect(Workbook.rows(wb, 0, { limits: { maxRows: 1 } })))
    expect(failureOf(exit)).toMatchObject({ _tag: "LimitExceeded", limit: "maxRows" })
  })
})

describe("xlsb hidden rows (SheetJS 0.20.3's stream reader never ends on these)", () => {
  const sheet = (hidden: ReadonlyArray<number>, rows = 5) =>
    one(Array.from({ length: rows }, (_, r) => [B.rowHdr(r, hidden.includes(r)), B.rk(0, B.rkInt(r))]).flat())
  for (const [label, hidden] of [["first", [0]], ["middle", [2]], ["last", [4]], ["consecutive", [1, 2, 3]], ["all", [0, 1, 2, 3, 4]]] as const) {
    it(`${label}: every row, the hidden ones flagged`, async () => {
      const { sheets } = await readOk(sheet(hidden))
      expect(sheets[0]!.map((r) => [r.index, r.hidden, Cell.value(r.cells[0]!)])).toEqual(
        [0, 1, 2, 3, 4].map((r) => [r, hidden.includes(r as never), r])
      )
    })
  }

  it("a hidden row without cells is emitted too", async () => {
    const { sheets } = await readOk(one([B.rowHdr(0, true), B.rowHdr(1), B.rk(0, B.rkInt(1))]))
    expect(values(sheets[0]!)).toEqual([[0, true, []], [1, false, [[0, "Number", 1]]]])
  })

  it("the committed hidden-row fixtures read with every row", async () => {
    for (const path of ["test/corpus/hidden-rows/hidden-row.xlsb", "test/corpus/generated/hidden_rows.xlsb"]) {
      const exit = await readExit(new Uint8Array(readFileSync(path)))
      if (Exit.isFailure(exit)) throw new Error(`${path}: ${JSON.stringify(failureOf(exit))}`)
      const rows = exit.value.sheets[0]!
      expect(rows.some((r) => r.hidden), path).toBe(true)
      expect(rows.map((r) => r.index), path).toEqual(rows.map((_, k) => rows[0]!.index + k))
    }
  })
})

describe("xlsb sheet details", () => {
  it("hidden columns as merged spans, merges as listed, the declared dimension", async () => {
    const { details } = await readOk({
      sheets: [{
        name: "S",
        part: B.sheetBin([B.rowHdr(0), B.rk(0, B.rkInt(1))], {
          before: [B.wsDim(0, 9, 0, 4), B.beginColInfos(), B.colInfo(1, 1, true), B.colInfo(2, 3, true), B.colInfo(4, 4, false), B.colInfo(6, 20000, true), B.endColInfos()],
          after: [B.beginMergeCells(2), B.mergeCell(0, 1, 0, 1), B.mergeCell(5, 5, 2, 4), B.endMergeCells()]
        })
      }]
    })
    expect(details[0]).toEqual({
      hiddenColumns: [{ first: 1, last: 3 }, { first: 6, last: 16383 }],
      merges: [{ firstRow: 0, lastRow: 1, firstColumn: 0, lastColumn: 1 }, { firstRow: 5, lastRow: 5, firstColumn: 2, lastColumn: 4 }],
      dimension: { firstRow: 0, firstColumn: 0, lastRow: 9, lastColumn: 4 }
    })
  })

  it("no BrtWsDim: no dimension; a reversed one is ignored", async () => {
    const plain = await readOk(one([B.rowHdr(0)]))
    expect(plain.details[0]).toEqual({ hiddenColumns: [], merges: [] })
    const reversed = await readOk({ sheets: [{ name: "S", part: B.sheetBin([], { before: [B.wsDim(5, 1, 0, 0)] }) }] })
    expect(reversed.details[0]!.dimension).toBeUndefined()
  })

  it("column infos past maxColumns, and a bad merge, fail", async () => {
    const flood = { sheets: [{ name: "S", part: B.sheetBin([], { before: Array.from({ length: 9 }, (_, k) => B.colInfo(k, k, true)) }) }] }
    expect(await errorOf(flood, { maxColumns: 8 })).toMatchObject({ _tag: "LimitExceeded", limit: "maxColumns", actual: 9 })
    const bad = { sheets: [{ name: "S", part: B.sheetBin([], { after: [B.mergeCell(3, 1, 0, 0)] }) }] }
    expect(await errorOf(bad)).toMatchObject({ _tag: "MalformedFile", format: "xlsb", reason: "bad merge range" })
  })
})

describe("xlsb defined names", () => {
  const sheets = [{ name: "Data" }, { name: "My Sheet" }, { name: "Jan" }, { name: "Mar" }]
  const globals = [
    B.record(0x161),
    B.supSelf(),
    B.supBookSrc("rIdX1"),
    B.supAddin(),
    B.supBookSrc("rIdMissing"),
    // XTIs: 0 Data, 1 My Sheet, 2 Jan:Mar, 3 deleted sheet, 4 external sheet 1, 5 add-in, 6 external without a part, 7 out of range
    B.externSheet([[0, 0, 0], [0, 1, 1], [0, 2, 3], [0, -1, -1], [1, 1, 1], [2, 0, 0], [3, 0, 0], [0, 9, 9]]),
    B.record(0x162)
  ]
  const external = B.concat([B.record(0x168, [...B.u16(0), ...B.wide("rId1"), ...B.u32(0xFFFFFFFF)]), B.supTabs(["Ext0", "Rates"])])

  it("names are UTF-16 text: _xHHHH_ (an XML escape only) stays as written in sheet names, defined names and their formula text", async () => {
    const { wb } = await readOk({
      sheets: [{ name: "A_x0042_C" }],
      globals: [
        B.record(0x161),
        B.supSelf(),
        B.externSheet([[0, 0, 0]]),
        B.record(0x162),
        B.name("N_x0042_", B.ref3d(0, 0, 0))
      ]
    })
    expect(wb.sheets.map((s) => s.name)).toEqual(["A_x0042_C"])
    expect(wb.definedNames.map((n) => [n.name, n.formula])).toEqual([["N_x0042_", "A_x0042_C!$A$1"]])
  })

  it("single 3-D references and areas are written as Excel writes them in XLSX", async () => {
    const { wb } = await readOk({
      sheets,
      externalLinks: [external],
      globals: [
        ...globals,
        B.name("Cell", B.ref3d(0, 1, 2)),
        B.name("Relative", B.ref3d(0, 1, 2 | 0xC000)),
        B.name("Area", B.area3d(1, 0, 9, 0, 2)),
        B.name("Rows", B.area3d(0, 0, 1, 0, 0x3FFF)),
        B.name("Columns", B.area3d(0, 0, 0xFFFFF, 0, 2)),
        B.name("Span", B.area3d(2, 0, 9, 0, 0)),
        B.name("Deleted", B.ref3d(3, 0, 0)),
        B.name("Rate", B.ref3d(4, 0, 0)),
        B.name("AddIn", B.ref3d(5, 0, 0)),
        B.name("NoLink", B.ref3d(6, 0, 0)),
        B.name("Outside", B.ref3d(7, 0, 0)),
        B.name("NoXti", B.ref3d(99, 0, 0)),
        B.name("Lost", B.refErr3d(0)),
        B.name("LostArea", B.areaErr3d(3)),
        B.name("Calc", [0x1E, 42, 0]),
        B.name("Empty", []),
        B.name("Print_Area", B.area3d(0, 0, 4, 0, 3), { builtin: true, itab: 0 }),
        B.name("Scoped", B.ref3d(0, 0, 0), { itab: 1, hidden: true }),
        B.name("BadScope", B.ref3d(0, 0, 0), { itab: 7 })
      ]
    })
    expect(wb.definedNames).toEqual([
      { name: "Cell", formula: "Data!$C$2", hidden: false },
      { name: "Relative", formula: "Data!C2", hidden: false },
      { name: "Area", formula: "'My Sheet'!$A$1:$C$10", hidden: false },
      { name: "Rows", formula: "Data!$1:$2", hidden: false },
      { name: "Columns", formula: "Data!$A:$C", hidden: false },
      { name: "Span", formula: "Jan:Mar!$A$1:$A$10", hidden: false },
      { name: "Deleted", formula: "#REF!$A$1", hidden: false },
      { name: "Rate", formula: "[1]Rates!$A$1", hidden: false },
      { name: "AddIn", formula: "#REF!$A$1", hidden: false },
      { name: "NoLink", formula: "#REF!$A$1", hidden: false },
      { name: "Outside", formula: "#REF!$A$1", hidden: false },
      { name: "NoXti", formula: "", hidden: false },
      { name: "Lost", formula: "Data!#REF!", hidden: false },
      { name: "LostArea", formula: "#REF!", hidden: false },
      { name: "Calc", formula: "", hidden: false },
      { name: "Empty", formula: "", hidden: false },
      { name: "_xlnm.Print_Area", formula: "Data!$A$1:$D$5", scope: 0, hidden: false },
      { name: "Scoped", formula: "Data!$A$1", scope: 1, hidden: true },
      { name: "BadScope", formula: "Data!$A$1", hidden: false }
    ])
  })

  it("a name scoped to the last sheet keeps its scope; one scoped at or past the sheet count is workbook-wide", async () => {
    const itabs = [0, 3, 4, 5, 0xFFFFFFFE]
    const { wb } = await readOk({
      sheets,
      globals: [B.supSelf(), B.externSheet([[0, 0, 0]]), ...itabs.map((itab) => B.name(`N${itab}`, B.ref3d(0, 0, 0), { itab }))]
    })
    expect(wb.definedNames).toEqual([
      { name: "N0", formula: "Data!$A$1", scope: 0, hidden: false },
      { name: "N3", formula: "Data!$A$1", scope: 3, hidden: false },
      { name: "N4", formula: "Data!$A$1", hidden: false },
      { name: "N5", formula: "Data!$A$1", hidden: false },
      { name: "N4294967294", formula: "Data!$A$1", hidden: false }
    ])
  })

  it("a union of two areas (print titles' form) isn't decompiled: \"\"", async () => {
    const union = [...B.area3d(0, 0, 0xFFFFF, 0, 1), ...B.area3d(0, 0, 1, 0, 0x3FFF), 0x10]
    const { wb } = await readOk({ sheets, globals: [B.supSelf(), B.externSheet([[0, 0, 0]]), B.name("Print_Titles", union, { itab: 0, builtin: true })] })
    expect(wb.definedNames).toEqual([{ name: "_xlnm.Print_Titles", formula: "", scope: 0, hidden: false }])
  })

  it("without supporting books, XTIs of book 0 mean this workbook", async () => {
    const { wb } = await readOk({ sheets, globals: [B.externSheet([[0, 1, 1]]), B.name("N", B.ref3d(0, 0, 0))] })
    expect(wb.definedNames).toEqual([{ name: "N", formula: "'My Sheet'!$A$1", hidden: false }])
  })

  it("names over maxDefinedNames, a truncated name or external sheet record fail", async () => {
    const names = Array.from({ length: 4 }, (_, k) => B.name(`N${k}`, []))
    expect(await errorOf({ sheets, globals: names }, { maxDefinedNames: 3 })).toMatchObject({ _tag: "LimitExceeded", limit: "maxDefinedNames", actual: 4 })
    expect(await errorOf({ sheets, globals: [B.record(0x27, [0, 0, 0, 0, 0, 0xFF, 0xFF, 0xFF, 0xFF, ...B.u32(5), 65, 0])] })).toMatchObject({ _tag: "MalformedFile", reason: "truncated defined name" })
    const formulaPast = B.record(0x27, [0, 0, 0, 0, 0, 0xFF, 0xFF, 0xFF, 0xFF, ...B.wide("N"), ...B.u32(100), 0x3A])
    expect(await errorOf({ sheets, globals: [formulaPast] })).toMatchObject({ _tag: "MalformedFile", reason: "defined name formula past its record" })
    expect(await errorOf({ sheets, globals: [B.record(0x16A, [...B.u32(2), ...B.u32(0), ...B.u32(0), ...B.u32(0)])] })).toMatchObject({ _tag: "MalformedFile", reason: "truncated external sheet record" })
  })

  it("an empty or truncated external book record fails instead of turning its references into #REF!", async () => {
    const withBook = (book: Uint8Array) => ({
      sheets,
      externalLinks: [external],
      globals: [B.supSelf(), book, B.externSheet([[1, 1, 1]]), B.name("Rate", B.ref3d(0, 0, 0))]
    })
    const { wb } = await readOk(withBook(B.supBookSrc("rIdX1")))
    expect(wb.definedNames).toEqual([{ name: "Rate", formula: "[1]Rates!$A$1", hidden: false }])
    // a null id is a complete record: a book with no link part, so #REF!
    const nullId = await readOk(withBook(B.record(0x163, B.nullableWide(undefined))))
    expect(nullId.wb.definedNames).toEqual([{ name: "Rate", formula: "#REF!$A$1", hidden: false }])
    const empty = B.record(0x163, [])
    // a relationship id of 5 characters with only 4 present
    const truncated = B.record(0x163, [...B.u32(5), ...B.wide("rIdX").slice(4)])
    // both start at byte 171 of the workbook part, after the book header, the four sheets and the self book
    for (const book of [empty, truncated]) {
      expect(await errorOf(withBook(book))).toMatchObject({ _tag: "MalformedFile", reason: "truncated external book record", part: "xl/workbook.bin", offset: 171 })
    }
  })

  it("an external link part shared by many books is read once, and only up to its sheet list", async () => {
    const books = 200
    // a sheet list, then 1 MiB of other records the reader has no need of
    const tail = B.record(0x16B, new Uint8Array(1 << 20))
    const link = B.concat([B.record(0x168, [...B.u16(0), ...B.wide("rId1"), ...B.u32(0xFFFFFFFF)]), B.supTabs(["Rates"]), tail])
    const globals = [
      B.supSelf(),
      ...Array.from({ length: books }, () => B.supBookSrc("rIdX1")),
      B.externSheet(Array.from({ length: books }, (_, k) => [k + 1, 0, 0] as const)),
      ...Array.from({ length: books }, (_, k) => B.name(`N${k}`, B.ref3d(k, 0, 0)))
    ]
    const bytes = await B.xlsb({ sheets: [{ name: "S" }], externalLinks: [link], globals, method: "store" })
    const limits = SpreadsheetLimits.defaults
    const archive = Result.getOrThrow(open(bytes, limits))
    const workbook = await Effect.runPromise(readWorkbookBin(archive, archive.find("xl/workbook.bin")!, limits))
    const rels = await Effect.runPromise(partRels(archive, archive.find("xl/workbook.bin")!, limits))
    const inflated = counter("bytes")
    const partOf = (id: string) => {
      const target = rels.byId(id)?.target
      return target?._tag === "Part" ? target.entry : undefined
    }
    const sheets = await Effect.runPromise(metered(inflated, readExternalBooks(archive, workbook, partOf, limits)))
    expect(sheets.size).toBe(books)
    expect([...sheets.values()].every((names) => names[0] === "Rates")).toBe(true)
    // one read of the part's first slice (64 KiB), not 200 reads of 1 MiB
    expect(inflated.total()).toBeLessThanOrEqual(64 * 1024)
    const { wb } = await readOk({ sheets: [{ name: "S" }], externalLinks: [link], globals })
    expect(wb.definedNames.slice(0, 2).map((n) => n.formula)).toEqual(["[1]Rates!$A$1", "[2]Rates!$A$1"])
  })

  it("supporting books and XTIs past 65 536 aren't kept; self and add-in books share one object", async () => {
    // self, add-in and external books in turn, past the cap (externals among those past it too)
    const floods = B.concat([
      ...Array.from({ length: MAX_BOOKS + 10 }, (_, k) => (k % 3 === 0 ? B.supSelf() : k % 3 === 1 ? B.supAddin() : B.supBookSrc("rIdX1"))),
      B.externSheet(Array.from({ length: 40_000 }, () => [0, 0, 0] as const)),
      B.externSheet(Array.from({ length: 40_000 }, () => [0, 0, 0] as const))
    ])
    const bytes = await B.xlsb({ sheets: [{ name: "S" }], globals: [floods, B.name("N", B.ref3d(65_535, 0, 0))], method: "store" })
    const limits = SpreadsheetLimits.defaults
    const archive = Result.getOrThrow(open(bytes, limits))
    const workbook = await Effect.runPromise(readWorkbookBin(archive, archive.find("xl/workbook.bin")!, limits))
    expect(workbook.books.length).toBe(MAX_BOOKS)
    expect(workbook.books[0]).toBe(workbook.books[3])
    expect(workbook.books[1]).toBe(workbook.books[4])
    // external books are numbered in record order: the last one kept (book 65 534) is the 21 845th
    expect(workbook.books[2]).toEqual({ kind: "external", link: 1, relationshipId: "rIdX1" })
    expect(workbook.books[MAX_BOOKS - 2]).toEqual({ kind: "external", link: (MAX_BOOKS - 2 - 2) / 3 + 1, relationshipId: "rIdX1" })
    expect(workbook.xtis).toHaveLength(3 * MAX_XTIS)
    // the last XTI kept still resolves
    expect(definedNames(workbook, new Map())).toEqual([{ name: "N", formula: "S!$A$1", hidden: false }])
  })

  it("each external book's references use that book's sheets, whatever its position among the books", async () => {
    // books: this workbook, an add-in, then two external ones; their positions (2, 3) differ from their link numbers (1, 2)
    const other = B.concat([B.record(0x168, [...B.u16(0), ...B.wide("rId1"), ...B.u32(0xFFFFFFFF)]), B.supTabs(["Other"])])
    const { wb } = await readOk({
      sheets,
      externalLinks: [external, other],
      globals: [
        B.supSelf(),
        B.supAddin(),
        B.supBookSrc("rIdX1"),
        B.supBookSrc("rIdX2"),
        B.externSheet([[3, 0, 0], [2, 1, 1], [0, 1, 1]]),
        B.name("Second", B.ref3d(0, 0, 0)),
        B.name("First", B.ref3d(1, 0, 0)),
        B.name("Own", B.ref3d(2, 0, 0))
      ]
    })
    expect(wb.definedNames).toEqual([
      { name: "Second", formula: "[2]Other!$A$1", hidden: false },
      { name: "First", formula: "[1]Rates!$A$1", hidden: false },
      { name: "Own", formula: "'My Sheet'!$A$1", hidden: false }
    ])
  })

  it("with two broken external link parts, the error is the one of the book the first name points into", async () => {
    // both link parts end inside their sheet list's count; the first name points into the second book
    const broken = B.record(0x167, [1, 0])
    expect(await errorOf({
      sheets,
      externalLinks: [broken, broken],
      globals: [
        B.supSelf(),
        B.supBookSrc("rIdX1"),
        B.supBookSrc("rIdX2"),
        B.externSheet([[2, 0, 0], [1, 0, 0]]),
        B.name("Second", B.ref3d(0, 0, 0)),
        B.name("First", B.ref3d(1, 0, 0))
      ]
    })).toMatchObject({ _tag: "MalformedFile", reason: "truncated external sheet list", part: "xl/externalLinks/externalLink2.bin" })
  })

  it("an external link's sheet list over maxSheets fails", async () => {
    const big = B.concat([B.supTabs(["a", "b", "c", "d", "e"])])
    expect(await errorOf({ sheets: [{ name: "S" }], externalLinks: [big], globals: [B.supSelf(), B.supBookSrc("rIdX1"), B.externSheet([[1, 0, 0]]), B.name("N", B.ref3d(0, 0, 0))] }, { maxSheets: 4 }))
      .toMatchObject({ _tag: "LimitExceeded", limit: "maxSheets", actual: 5 })
  })
})

describe("xlsb duplicate sheet names", () => {
  it("a later sheet with the same name, in any case, gets a suffix; rows, details and defined names stay with their sheet", async () => {
    const part = (v: number, hiddenColumn = false) =>
      B.sheetBin([B.rowHdr(0), B.real(0, v)], { before: hiddenColumn ? [B.beginColInfos(), B.colInfo(1, 1, true), B.endColInfos()] : [] })
    const { wb, sheets, details } = await readOk({
      sheets: [{ name: "A", part: part(1) }, { name: "A", part: part(2, true), state: 1 }, { name: "Data", part: part(3) }, { name: "DATA", part: part(4) }],
      globals: [
        B.supSelf(),
        B.externSheet([[0, 1, 1], [0, 3, 3]]),
        B.name("First", B.ref3d(0, 0, 0), { itab: 1 }),
        B.name("Second", B.ref3d(1, 0, 0))
      ]
    })
    expect(wb.sheets).toEqual([
      { name: "A", index: 0, visibility: "visible" },
      { name: "A (2)", index: 1, visibility: "hidden" },
      { name: "Data", index: 2, visibility: "visible" },
      { name: "DATA (2)", index: 3, visibility: "visible" }
    ])
    expect(wb.definedNames).toEqual([
      { name: "First", formula: "'A (2)'!$A$1", scope: 1, hidden: false },
      { name: "Second", formula: "'DATA (2)'!$A$1", hidden: false }
    ])
    expect(sheets.map(values)).toEqual([1, 2, 3, 4].map((v) => [[0, false, [[0, "Number", v]]]]))
    expect(details[1]!.hiddenColumns).toEqual([{ first: 1, last: 1 }])
    for (const [k, s] of wb.sheets.entries()) {
      expect(values(Array.from(await Effect.runPromise(Stream.runCollect(Workbook.rows(wb, s.name))))), s.name)
        .toEqual([[0, false, [[0, "Number", k + 1]]]])
    }
    expect((await Effect.runPromise(Workbook.sheetDetails(wb, "A (2)"))).hiddenColumns).toEqual([{ first: 1, last: 1 }])
  })
})

describe("xlsb limits and malformed input", () => {
  it("row and column indexes, rows, cells and strings are limited", async () => {
    expect(await errorOf(one([B.rowHdr(10)]), { maxRows: 10 })).toMatchObject({ _tag: "LimitExceeded", limit: "maxRows", actual: 11 })
    // rows repeating an index don't pile up: the first repeat fails
    expect(await errorOf(one([B.rowHdr(0), B.rowHdr(0), B.rowHdr(0)]), { maxRows: 2 })).toMatchObject({ _tag: "MalformedFile", reason: "row 1 after row 1" })
    expect(await errorOf(one([B.rowHdr(0), B.rk(8, 0)]), { maxColumns: 8 })).toMatchObject({ _tag: "LimitExceeded", limit: "maxColumns", actual: 9 })
    expect(await errorOf(one([B.rowHdr(0), B.blank(0), B.blank(1), B.blank(2)]), { maxCellsPerSheet: 2 })).toMatchObject({ _tag: "LimitExceeded", limit: "maxCellsPerSheet", actual: 3 })
    // a string's real length is reported (the limit is over the package's XML attribute lengths)
    const L = 200
    const x = "x".repeat(L + 7)
    const long = { _tag: "LimitExceeded", limit: "maxStringLength", max: L, actual: L + 7 }
    const at = { maxStringLength: L }
    expect(await errorOf(one([B.rowHdr(0), B.cellSt(0, x)]), at)).toMatchObject(long)
    expect(await errorOf(one([B.rowHdr(0), B.rstring(0, x)]), at)).toMatchObject(long)
    expect(await errorOf(one([B.rowHdr(0), B.fmlaString(0, x)]), at)).toMatchObject(long)
    expect(await errorOf(one([], { strings: [x] }), at)).toMatchObject(long)
    expect(await errorOf(one([], { xfs: [0], formats: { 164: x } }), at)).toMatchObject(long)
    expect(await errorOf({ sheets: [{ name: "S" }, { name: x }] }, at)).toMatchObject(long)
    expect(await errorOf({ sheets: [], workbookPart: B.concat([B.beginBook(), B.bundleSh("S", x)]) }, at)).toMatchObject(long)
    expect(await errorOf({ sheets: [{ name: "S" }], globals: [B.name(x, [])] }, at)).toMatchObject(long)
    expect(await errorOf({ sheets: [{ name: "S" }], globals: [B.supBookSrc(x)] }, at)).toMatchObject(long)
    const link = B.concat([B.supTabs([x])])
    expect(await errorOf({ sheets: [{ name: "S" }], externalLinks: [link], globals: [B.supSelf(), B.supBookSrc("rIdX1"), B.externSheet([[1, 0, 0]]), B.name("N", B.ref3d(0, 0, 0))] }, at)).toMatchObject(long)
    expect(await errorOf(one([], { strings: ["a", "b", "c"] }), { maxSharedStrings: 2 })).toMatchObject({ _tag: "LimitExceeded", limit: "maxSharedStrings", actual: 3 })
    expect(await errorOf({ sheets: [{ name: "a" }, { name: "b" }, { name: "c" }] }, { maxSheets: 2 })).toMatchObject({ _tag: "LimitExceeded", limit: "maxSheets", actual: 3 })
    expect(await errorOf(one([B.rowHdr(0), B.cellSt(0, "x".repeat(100))]), { maxRecordBytes: 64 })).toMatchObject({ _tag: "LimitExceeded", limit: "maxRecordBytes" })
  })

  it("a sheet part that inflates past the archive's inflate budget fails when its rows are read (zip bomb)", async () => {
    // 3.3 MB of rows deflates to about 210 KB; a 1 MiB floor and a ratio of 2 make the budget 1 MiB
    const body = Array.from({ length: 100_000 }, (_, r) => [B.rowHdr(r), B.rk(0, B.rkInt(1))]).flat()
    const bytes = await B.xlsb({ sheets: [{ name: "S", part: B.sheetBin(body) }] })
    expect(bytes.length).toBeLessThan(500_000)
    const exit = await readExit(bytes, { inflateFloorBytes: 1 << 20, maxInflateRatio: 2 })
    expect(failureOf(exit)).toMatchObject({ _tag: "LimitExceeded", limit: "maxInflateRatio", max: 2 })
    // and the default budget reads it
    expect(Exit.isSuccess(await readExit(bytes))).toBe(true)
  })

  it("broken records are MalformedFile at their offset", async () => {
    expect(await errorOf(one([B.rk(0, 1)]))).toMatchObject({ _tag: "MalformedFile", format: "xlsb", part: "xl/worksheets/sheet1.bin", reason: "cell record 0x2 outside a row" })
    expect(await errorOf(one([B.record(0, [1, 0, 0, 0])]))).toMatchObject({ _tag: "MalformedFile", reason: "truncated row header" })
    // one byte short of the 12 a row header needs, with more records after it: its flags are never read from the next one
    expect(await errorOf(one([B.record(0, new Array(11).fill(0)), B.rowHdr(1)]))).toMatchObject({ _tag: "MalformedFile", reason: "truncated row header" })
    expect(await errorOf(one([B.rowHdr(0), B.record(5, [0, 0, 0, 0, 0, 0, 0, 0, 1, 2])]))).toMatchObject({ _tag: "MalformedFile", reason: "truncated cell record 0x5" })
    expect(await errorOf(one([B.rowHdr(0), B.isst(0, 2)], { strings: ["a"] }))).toMatchObject({ _tag: "MalformedFile", reason: "shared string 2 doesn't exist" })
    expect(await errorOf(one([B.rowHdr(0), B.isst(0, 0)]))).toMatchObject({ _tag: "MalformedFile", reason: "shared string 0 doesn't exist" })
    const cut = B.sheetBin([B.rowHdr(0), B.rk(0, 1)])
    expect(await errorOf({ sheets: [{ name: "S", part: cut.subarray(0, cut.length - 8) }] })).toMatchObject({ _tag: "MalformedFile", reason: expect.stringContaining("runs past the end of the part") })
  })

  it("a cell past maxColumns whose value is also cut fails on its column: the cell is placed before its value is checked", async () => {
    const tooFar = { _tag: "LimitExceeded", limit: "maxColumns", max: 8, actual: 9 }
    // a cut record is its body cut, under a new header (these types and sizes take 1 byte each)
    const body = (record: Uint8Array) => record.subarray(2)
    const real = body(B.real(8, 2.5))
    expect(await errorOf(one([B.rowHdr(0), B.record(0x05, real.subarray(0, 10))]), { maxColumns: 8 })).toMatchObject(tooFar)
    const text = body(B.cellSt(8, "abc"))
    expect(await errorOf(one([B.rowHdr(0), B.record(0x06, text.subarray(0, 13))]), { maxColumns: 8 })).toMatchObject(tooFar)
    // the short forms take the column after the previous cell's
    const shortRk = body(B.shortRk(B.rkInt(1)))
    expect(await errorOf(one([B.rowHdr(0), B.blank(7), B.record(0x0D, shortRk.subarray(0, 6))]), { maxColumns: 8 })).toMatchObject(tooFar)
    // within maxColumns, the same records are truncated
    expect(await errorOf(one([B.rowHdr(0), B.record(0x05, real.subarray(0, 10))]))).toMatchObject({ _tag: "MalformedFile", reason: "truncated cell record 0x5" })
  })

  it("every cell kind cut below its declared minimum, or inside its string, is a truncated cell record", () => {
    const head = (short: boolean) => (short ? B.u32(0) : [...B.u32(2), ...B.u32(0)])
    // type, short form, value bytes (MS-XLSB: the value's fixed part, or a string)
    const kinds: ReadonlyArray<readonly [number, boolean, ReadonlyArray<number>]> = [
      [0x01, false, []],
      [0x02, false, B.u32(B.rkInt(7))],
      [0x03, false, [0x07]],
      [0x04, false, [1]],
      [0x05, false, B.f64(2.5)],
      [0x06, false, B.wide("st")],
      [0x07, false, B.u32(0)],
      [0x08, false, B.wide("fs")],
      [0x09, false, B.f64(3.5)],
      [0x0A, false, [1]],
      [0x0B, false, [0x2A]],
      [0x0C, true, []],
      [0x0D, true, B.u32(B.rkInt(9))],
      [0x0E, true, [0x24]],
      [0x0F, true, [0]],
      [0x10, true, B.f64(4.5)],
      [0x11, true, B.wide("s")],
      [0x12, true, B.u32(0)],
      [0x3E, false, [1, ...B.wide("rich")]]
    ]
    const handled = (record: Uint8Array) => {
      const rows = new SheetRows({ part: "t.bin", strings: ["a"], styles: NO_STYLES, date1904: false, limits: SpreadsheetLimits.defaults })
      return new RecordSplitter("t.bin", SpreadsheetLimits.defaults.maxRecordBytes).feed(B.concat([B.beginSheetData(), B.rowHdr(0), record]), rows.handle)
    }
    // progress: one kind per iteration
    for (const [type, short, value] of kinds) {
      const full = [...head(short), ...value]
      expect(handled(B.record(type, full)), `whole record 0x${type.toString(16)}`).toBeUndefined()
      // progress: k up to the record's length
      for (let k = 0; k < full.length; k++) {
        expect(handled(B.record(type, full.slice(0, k))), `record 0x${type.toString(16)} cut to ${k} bytes`)
          .toMatchObject({ _tag: "MalformedFile", reason: `truncated cell record 0x${type.toString(16)}` })
      }
    }
  })

  it("a BrtWbProp too short for its flags means the 1900 date system", async () => {
    // flags u32 (f1904 bit 0), brtcalcprops u32, strName
    const wbProp = new Uint8Array([...B.u32(1), ...B.u32(0), ...B.wide("")])
    const serial1 = async (workbookProps: Uint8Array) => {
      const workbookPart = B.concat([B.beginBook(), B.record(0x99, workbookProps), B.record(0x8F), B.bundleSh("S", "rId1"), B.record(0x90), B.endBook()])
      const { sheets } = await readOk({ sheets: [{ name: "S", part: B.sheetBin([B.rowHdr(0), B.real(0, 1, 1)]) }], workbookPart, xfs: [0, 14] })
      return (Cell.value(sheets[0]![0]!.cells[0]!) as Date).toISOString()
    }
    expect(await serial1(wbProp)).toBe("1904-01-02T00:00:00.000Z")
    expect(await serial1(wbProp.subarray(0, 4))).toBe("1904-01-02T00:00:00.000Z")
    // progress: k up to 3
    for (let k = 0; k < 4; k++) expect(await serial1(wbProp.subarray(0, k)), `cut to ${k} bytes`).toBe("1900-01-01T00:00:00.000Z")
  })

  it("a broken package: no workbook part, a part that isn't a workbook, a missing sheet part", async () => {
    expect(await errorOf({ sheets: [], workbookPart: new Uint8Array(0) })).toMatchObject({ _tag: "MalformedFile", reason: "empty workbook part" })
    expect(await errorOf({ sheets: [], workbookPart: B.concat([B.record(0x81)]) })).toMatchObject({ _tag: "MalformedFile", reason: "not a workbook part: it starts with record 0x81" })
    expect(await errorOf({ sheets: [{ name: "S" }], workbookPart: B.concat([B.beginBook(), B.bundleSh("S", "rId9")]) })).toMatchObject({ _tag: "MalformedFile", reason: "sheet \"S\" has no part" })
    const truncatedSheet = B.concat([B.beginBook(), B.record(0x9C, [0, 0, 0, 0, 1, 0, 0, 0, 0xFF, 0xFF, 0xFF, 0xFF, 5, 0, 0, 0, 65, 0])])
    expect(await errorOf({ sheets: [], workbookPart: truncatedSheet })).toMatchObject({ _tag: "MalformedFile", reason: "truncated sheet record" })
  })
})

describe("xlsb inflate budget across reads of one workbook", () => {
  // "Big" inflates to about 70 KB; "Small" to a few dozen bytes
  const big = B.sheetBin(Array.from({ length: 2000 }, (_, r) => [B.rowHdr(r), B.rk(0, B.rkInt(r)), B.rk(1, B.rkInt(12345))]).flat())
  const book = () => B.xlsb({ sheets: [{ name: "Small", part: B.sheetBin([B.rowHdr(0), B.rk(0, B.rkInt(1))]) }, { name: "Big", part: big }] })
  const rowsExit = (wb: Workbook.Workbook, sheet: string, limits?: LimitOverrides) =>
    Effect.runPromise(Effect.exit(Stream.runCollect(Workbook.rows(wb, sheet, limits === undefined ? undefined : { limits }))))
  const detailsExit = (wb: Workbook.Workbook, sheet: string, limits?: LimitOverrides) =>
    Effect.runPromise(Effect.exit(Workbook.sheetDetails(wb, sheet, limits === undefined ? undefined : { limits })))

  it("two sheets on one part open, and each reads it", async () => {
    const shared = B.concat([B.beginBook(), B.bundleSh("A", "rId1"), B.bundleSh("B", "rId1")])
    const { wb, sheets } = await readOk({ sheets: [{ name: "A", part: B.sheetBin([B.rowHdr(0), B.rk(0, B.rkInt(7))]) }], workbookPart: shared })
    expect(wb.sheets.map((s) => s.name)).toEqual(["A", "B"])
    expect(sheets.map(values)).toEqual([[[0, false, [[0, "Number", 7]]]], [[0, false, [[0, "Number", 7]]]]])
  })

  it("sheets on one part each pay for what they read; a sheet's rows and details are one reader", async () => {
    // 20 sheets on Big's part; a budget for the open-time reads and two and a half reads of it
    const sheets = Array.from({ length: 20 }, (_, i) => B.bundleSh(`S${i}`, "rId1"))
    const workbookPart = B.concat([B.beginBook(), B.record(0x8F), ...sheets, B.record(0x90), B.endBook()])
    const bytes = await B.xlsb({ sheets: [{ name: "S0", part: big }], workbookPart })
    const size = Result.getOrThrow(open(bytes, SpreadsheetLimits.defaults)).find("xl/worksheets/sheet1.bin")!.uncompressedSize
    const max = Math.floor(2.5 * size)
    const wb = await Effect.runPromise(Xlsb.read(bytes, { limits: { maxDecompressedBytes: max } }))
    const outcomes: Array<string> = []
    for (let i = 0; i < 20; i++) {
      const exit = await rowsExit(wb, `S${i}`)
      outcomes.push(Exit.isSuccess(exit) ? "read" : (failureOf(exit) as { limit: string }).limit)
    }
    expect(outcomes).toEqual([...Array(2).fill("read"), ...Array(18).fill("maxDecompressedBytes")])
    // the sheets already read read again, rows and details, for nothing new
    for (const sheet of ["S0", "S1"]) {
      expect(Exit.isSuccess(await rowsExit(wb, sheet)), sheet).toBe(true)
      expect(Exit.isSuccess(await detailsExit(wb, sheet)), sheet).toBe(true)
    }
    // the others still can't, for details too
    expect(failureOf(await detailsExit(wb, "S2"))).toMatchObject({ _tag: "LimitExceeded", limit: "maxDecompressedBytes", max })
  })

  it("a sheet already read can be read again after another sheet went over the budget", async () => {
    const wb = await Effect.runPromise(Xlsb.read(await book(), { limits: { maxDecompressedBytes: 4000 } }))
    expect(Exit.isSuccess(await rowsExit(wb, "Small"))).toBe(true)
    expect(failureOf(await rowsExit(wb, "Big"))).toMatchObject({ _tag: "LimitExceeded", limit: "maxDecompressedBytes", max: 4000 })
    // re-reading Small spends nothing new
    expect(Exit.isSuccess(await rowsExit(wb, "Small"))).toBe(true)
    expect(Exit.isSuccess(await detailsExit(wb, "Small"))).toBe(true)
    // Big still can't go past the budget
    expect(failureOf(await rowsExit(wb, "Big"))).toMatchObject({ _tag: "LimitExceeded", limit: "maxDecompressedBytes", max: 4000 })
  })

  it("inflate limits given to rows and sheetDetails apply, lower or higher than at read time", async () => {
    const bytes = await book()
    // lower: the workbook was read with the defaults
    const wb = await Effect.runPromise(Xlsb.read(bytes))
    const low = { maxDecompressedBytes: 20_000 }
    expect(Exit.isSuccess(await rowsExit(wb, "Small", low))).toBe(true)
    expect(failureOf(await rowsExit(wb, "Big", low))).toMatchObject({ _tag: "LimitExceeded", limit: "maxDecompressedBytes", max: 20_000 })
    expect(failureOf(await detailsExit(wb, "Big", low))).toMatchObject({ _tag: "LimitExceeded", limit: "maxDecompressedBytes", max: 20_000 })
    const ratio = { maxInflateRatio: 1, inflateFloorBytes: 0 }
    expect(failureOf(await rowsExit(wb, "Big", ratio))).toMatchObject({ _tag: "LimitExceeded", limit: "maxInflateRatio", max: 1 })
    // without overrides the read-time limits apply
    const all = await rowsExit(wb, "Big")
    expect(Exit.isSuccess(all) && all.value.length).toBe(2000)
    // higher: the workbook was read with a budget too small for Big
    const tight = await Effect.runPromise(Xlsb.read(bytes, { limits: { maxDecompressedBytes: 4000 } }))
    expect(failureOf(await detailsExit(tight, "Big"))).toMatchObject({ _tag: "LimitExceeded", limit: "maxDecompressedBytes", max: 4000 })
    const raised = await rowsExit(tight, "Big", { maxDecompressedBytes: Infinity })
    expect(Exit.isSuccess(raised) && raised.value.length).toBe(2000)
    expect(Exit.isSuccess(await detailsExit(tight, "Big", { maxDecompressedBytes: Infinity }))).toBe(true)
  })
})
