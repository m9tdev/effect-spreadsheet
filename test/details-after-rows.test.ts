import { Cause, Effect, Exit, Stream } from "effect"
import * as fc from "fast-check"
import { describe, expect, it } from "vitest"
import { KEPT_WORKBOOK_ELEMENTS } from "../src/internal/package.ts"
import { KEPT_LAYOUT_ELEMENTS, LayoutTap } from "../src/internal/sheet/layout.ts"
import { LimitExceeded } from "../src/SpreadsheetError.ts"
import * as SpreadsheetLimits from "../src/SpreadsheetLimits.ts"
import type { LimitOverrides } from "../src/SpreadsheetLimits.ts"
import * as Workbook from "../src/Workbook.ts"
import * as Xlsb from "../src/xlsb/index.ts"
import * as Xlsx from "../src/xlsx/index.ts"
import { counter, metered } from "./helpers/meter.ts"
import * as B from "./helpers/xlsb.ts"
import { xlsx } from "./helpers/xlsx.ts"
import { buildZip } from "./helpers/zip.ts"

/**
 * After a rows read that went through the whole part without an error,
 * `sheetDetails` with the same limits gives what the rows read kept
 * instead of reading the part again. It must give what a details read of
 * the part gives, value or error; and the part is read again whenever the
 * rows read stopped early, failed, ran with other limits, or met too many
 * layout elements to keep.
 */

/** An exit as plain data: the value, or the error's tag and fields. */
const outcome = (exit: Exit.Exit<Workbook.SheetDetails, unknown>) => {
  if (Exit.isSuccess(exit)) return { value: exit.value }
  const error = Cause.findErrorOption(exit.cause)
  if (error._tag === "None") return { cause: String(exit.cause) }
  const e = error.value as { readonly _tag: string }
  return { error: { tag: e._tag, ...e } }
}

interface Read {
  readonly read: (bytes: Uint8Array, options: { readonly limits?: LimitOverrides }) => Effect.Effect<Workbook.Workbook, unknown>
}
const XLSX: Read = { read: (bytes, options) => Xlsx.read(bytes, options) }
const XLSB: Read = { read: (bytes, options) => Xlsb.read(bytes, options) }

interface Case {
  /** Limits of the open (both workbooks). */
  readonly limits?: LimitOverrides
  /** Rows read overrides. */
  readonly rowsLimits?: LimitOverrides
  /** Details call overrides (after rows, and alone). */
  readonly detailsLimits?: LimitOverrides
  /** Read only this many rows. */
  readonly take?: number
}

/**
 * Details of sheet `sheet` on a fresh workbook (`alone`), and on one whose
 * rows were read first (`after`), with the bytes that details call
 * inflated (0: it gave what the rows read kept).
 */
const both = async (format: Read, bytes: Uint8Array, c: Case = {}, sheet = 0) => {
  const open = format.read(bytes, c.limits === undefined ? {} : { limits: c.limits })
  const options = c.detailsLimits === undefined ? undefined : { limits: c.detailsLimits }
  const alone = await Effect.runPromise(Effect.exit(Effect.flatMap(open, (wb) => Workbook.sheetDetails(wb, sheet, options))))
  const wb = await Effect.runPromise(open)
  const all = Workbook.rows(wb, sheet, c.rowsLimits === undefined ? undefined : { limits: c.rowsLimits })
  const rows = await Effect.runPromise(Effect.exit(Stream.runDrain(c.take === undefined ? all : Stream.take(all, c.take))))
  const bytesRead = counter("bytes")
  const after = await Effect.runPromise(Effect.exit(metered(bytesRead, Workbook.sheetDetails(wb, sheet, options))))
  return { alone: outcome(alone), after: outcome(after), rowsOk: Exit.isSuccess(rows), detailsBytes: bytesRead.total() }
}

const ONE_ROW = `<row r="1"><c r="A1"><v>1</v></c></row>`
const sheetXml = (cols: string, merges: string, data = ONE_ROW, dimension = `<dimension ref="B2:D9"/>`) =>
  `<worksheet xmlns="x">${dimension}${cols === "" ? "" : `<cols>${cols}</cols>`}<sheetData>${data}</sheetData>${
    merges === "" ? "" : `<mergeCells>${merges}</mergeCells>`
  }</worksheet>`
const book = (raw: string) => xlsx({ sheets: [{ name: "S", raw }] })
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
const enc = (s: string) => new TextEncoder().encode(s)
/** A one-sheet XLSX package whose worksheet part is `part`, whatever its bytes. */
const xlsxWith = (part: Uint8Array) =>
  buildZip([
    { name: "_rels/.rels", data: enc(`<Relationships xmlns="x"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`) },
    { name: "xl/workbook.xml", data: enc(`<workbook xmlns="x" xmlns:r="${REL}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`) },
    { name: "xl/_rels/workbook.xml.rels", data: enc(`<Relationships xmlns="x"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`) },
    { name: "xl/worksheets/sheet1.xml", data: part }
  ])
const merges = (n: number, from = 0) => Array.from({ length: n }, (_, k) => `<mergeCell ref="A${from + k + 2}:B${from + k + 2}"/>`).join("")

describe("xlsx: sheet details after a rows read", () => {
  it("give what the rows read kept, without reading the part, the same as a details read", async () => {
    const r = await both(XLSX, await book(sheetXml(
      `<col min="12" max="12" hidden="1"/><col min="2" max="3" hidden="1"/><col min="6" max="6" width="9"/><col min="9" max="7" hidden="1"/>`,
      `<mergeCell ref="A1:C1"/><mergeCell ref="B4:B3"/>`,
      ONE_ROW,
      `<dimension ref="B2:D9"/><dimension ref="nope"/><dimension ref="A1:E5"/><dimension ref="bad"/>`
    )))
    expect(r.alone).toEqual({
      value: {
        hiddenColumns: [{ first: 1, last: 2 }, { first: 11, last: 11 }],
        merges: [{ firstRow: 0, firstColumn: 0, lastRow: 0, lastColumn: 2 }, { firstRow: 2, firstColumn: 1, lastRow: 3, lastColumn: 1 }],
        dimension: { firstRow: 0, firstColumn: 0, lastRow: 4, lastColumn: 4 }
      }
    })
    expect(r.after).toEqual(r.alone)
    expect(r.detailsBytes).toBe(0)
  })

  it("read the part again on a layout error the rows don't see, and fail the same way", async () => {
    const cases: ReadonlyArray<readonly [string, string, LimitOverrides | undefined]> = [
      [`<col min="2" max="3" hidden="1"/>`, `<mergeCell ref="A1:C1"/><mergeCell ref="nope"/><mergeCell ref="also bad"/>`, undefined],
      [`<col min="0" max="3" hidden="1"/>`, `<mergeCell ref="nope"/>`, undefined],
      [`<col max="3" hidden="1"/>`, ``, undefined],
      [`<col min="1" max="1"/><col min="2" max="2"/><col min="3" max="3"/>`, `<mergeCell ref="nope"/>`, { maxColumns: 2 }],
      [`<col min="1" max="1"/>`, merges(3), { maxCellsPerSheet: 2 }]
    ]
    for (const [cols, merged, limits] of cases) {
      const r = await both(XLSX, await book(sheetXml(cols, merged)), limits === undefined ? {} : { limits })
      expect(r.rowsOk, cols + merged).toBe(true)
      expect(r.alone.error, cols + merged).toBeDefined()
      expect(r.after, cols + merged).toEqual(r.alone)
      expect(r.detailsBytes, cols + merged).toBeGreaterThan(0)
    }
  })

  it("read the part again after a rows read stopped early or failed after the layout, or with other limits", async () => {
    const two = `<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row>`
    const bytes = await book(sheetXml(`<col min="1" max="1"/><col min="2" max="2" hidden="1"/><col min="3" max="3"/>`, `<mergeCell ref="A1:C1"/>`, two))
    const broken = await book(sheetXml(`<col min="2" max="2" hidden="1"/>`, `<mergeCell ref="A1:C1"/>`, `${ONE_ROW}<row r="2"><c r="A2" t="b"><v>x</v></c></row>`))
    const runs = [
      await both(XLSX, bytes, { take: 1 }),
      await both(XLSX, broken),
      await both(XLSX, bytes, { detailsLimits: { maxColumns: 2 } }),
      await both(XLSX, bytes, { rowsLimits: { maxRows: 5 } }),
      await both(XLSX, bytes, { limits: { maxRows: 5 }, detailsLimits: { maxRows: 6 } })
    ]
    expect(runs.map((r) => r.rowsOk)).toEqual([true, false, true, true, true])
    for (const r of runs) {
      expect(r.after).toEqual(r.alone)
      expect(r.detailsBytes).toBeGreaterThan(0)
    }
    expect(runs[2]!.alone.error).toBeDefined()
    // a part that ends before its root element does: the rows fail only at the end, and keep nothing
    const cut = await both(XLSX, await book(sheetXml(`<col min="2" max="2" hidden="1"/>`, `<mergeCell ref="A1:C1"/>`).replace("</worksheet>", "")))
    expect(cut.rowsOk).toBe(false)
    expect(cut.alone.error).toBeDefined()
    expect(cut.after).toEqual(cut.alone)
    // the same overrides on the rows and the details: kept
    const same = await both(XLSX, bytes, { rowsLimits: { maxRows: 5 }, detailsLimits: { maxRows: 5 } })
    expect(same.after).toEqual(same.alone)
    expect(same.detailsBytes).toBe(0)
  })

  it(`keep at most ${KEPT_LAYOUT_ELEMENTS} layout elements of a sheet; past that, read the part again`, async () => {
    // one dimension, one column record, and merges up to the count
    const at = await both(XLSX, await book(sheetXml(`<col min="2" max="3" hidden="1"/>`, merges(KEPT_LAYOUT_ELEMENTS - 2))))
    const past = await both(XLSX, await book(sheetXml(`<col min="2" max="3" hidden="1"/>`, merges(KEPT_LAYOUT_ELEMENTS - 1))))
    expect("value" in at.alone && at.alone.value.merges.length).toBe(KEPT_LAYOUT_ELEMENTS - 2)
    expect("value" in past.alone && past.alone.value.merges.length).toBe(KEPT_LAYOUT_ELEMENTS - 1)
    expect([at.after, past.after]).toEqual([at.alone, past.alone])
    expect([at.detailsBytes === 0, past.detailsBytes > 0]).toEqual([true, true])
  })

  it(`keep at most ${KEPT_WORKBOOK_ELEMENTS} layout elements over a workbook's sheets`, async () => {
    const per = KEPT_LAYOUT_ELEMENTS
    const count = KEPT_WORKBOOK_ELEMENTS / per + 1
    const raw = sheetXml("", merges(per - 1))
    const bytes = await xlsx({ sheets: Array.from({ length: count }, (_, k) => ({ name: `S${k}`, raw })) })
    const wb = await Effect.runPromise(Xlsx.read(bytes))
    // a sheet read again replaces what it kept, and isn't counted twice
    await Effect.runPromise(Stream.runDrain(Workbook.rows(wb, 0)))
    const detailsBytes: Array<number> = []
    // progress: s up to count
    for (let s = 0; s < count; s++) {
      await Effect.runPromise(Stream.runDrain(Workbook.rows(wb, s)))
      const bytesRead = counter("bytes")
      const details = await Effect.runPromise(metered(bytesRead, Workbook.sheetDetails(wb, s)))
      expect(details.merges).toHaveLength(per - 1)
      detailsBytes.push(bytesRead.total())
    }
    expect(detailsBytes.map((b) => b > 0)).toEqual([...new Array(count - 1).fill(false), true])
  })

  it("give each call its own arrays and ranges", async () => {
    const bytes = await book(sheetXml(`<col min="2" max="3" hidden="1"/>`, `<mergeCell ref="A1:C1"/>`))
    const wb = await Effect.runPromise(Xlsx.read(bytes))
    await Effect.runPromise(Stream.runDrain(Workbook.rows(wb, 0)))
    const first = await Effect.runPromise(Workbook.sheetDetails(wb, 0))
    ;(first.merges[0] as { firstRow: number }).firstRow = 99
    ;(first.hiddenColumns[0] as { first: number }).first = 99
    ;(first.merges as Array<unknown>).length = 0
    ;(first.hiddenColumns as Array<unknown>).length = 0
    ;(first.dimension as { firstRow: number }).firstRow = 99
    const second = await Effect.runPromise(Workbook.sheetDetails(wb, 0))
    expect(second).toEqual({
      hiddenColumns: [{ first: 1, last: 2 }],
      merges: [{ firstRow: 0, firstColumn: 0, lastRow: 0, lastColumn: 2 }],
      dimension: { firstRow: 1, firstColumn: 1, lastRow: 8, lastColumn: 3 }
    })
  })
})

describe("xlsb: sheet details after a rows read", () => {
  const bookBin = (part: Uint8Array) => B.xlsb({ sheets: [{ name: "S", part }] })
  const LAYOUT = {
    before: [B.wsDim(0, 9, 0, 4), B.beginColInfos(), B.colInfo(1, 1, true), B.colInfo(2, 3, true), B.colInfo(4, 4, false), B.endColInfos()],
    after: [B.beginMergeCells(2), B.mergeCell(0, 1, 0, 1), B.mergeCell(5, 5, 2, 4), B.endMergeCells()]
  }

  it("give what the rows read kept, without reading the part, the same as a details read", async () => {
    const r = await both(XLSB, await bookBin(B.sheetBin([B.rowHdr(0), B.rk(0, B.rkInt(1))], LAYOUT)))
    expect(r.alone).toEqual({
      value: {
        hiddenColumns: [{ first: 1, last: 3 }],
        merges: [{ firstRow: 0, firstColumn: 0, lastRow: 1, lastColumn: 1 }, { firstRow: 5, firstColumn: 2, lastRow: 5, lastColumn: 4 }],
        dimension: { firstRow: 0, firstColumn: 0, lastRow: 9, lastColumn: 4 }
      }
    })
    expect(r.after).toEqual(r.alone)
    expect(r.detailsBytes).toBe(0)
  })

  it("read the part again on a layout error the rows don't see, and fail the same way", async () => {
    const cases: ReadonlyArray<readonly [Uint8Array, LimitOverrides | undefined]> = [
      [B.sheetBin([B.rowHdr(0)], { before: Array.from({ length: 9 }, (_, k) => B.colInfo(k, k, true)) }), { maxColumns: 8 }],
      [B.sheetBin([B.rowHdr(0)], { after: [B.mergeCell(0, 0, 0, 1), B.mergeCell(3, 1, 0, 0)] }), undefined],
      [B.sheetBin([B.rowHdr(0)], { before: [B.record(0x3C, [1, 2, 3])] }), undefined],
      [B.sheetBin([], { after: [B.mergeCell(0, 0, 0, 1), B.mergeCell(1, 1, 0, 1), B.mergeCell(2, 2, 0, 1)] }), { maxCellsPerSheet: 2 }]
    ]
    for (const [part, limits] of cases) {
      const r = await both(XLSB, await bookBin(part), limits === undefined ? {} : { limits })
      expect(r.rowsOk).toBe(true)
      expect(r.alone.error).toBeDefined()
      expect(r.after).toEqual(r.alone)
      expect(r.detailsBytes).toBeGreaterThan(0)
    }
  })

  it("read the part again after a rows read that failed after the layout, or stopped early", async () => {
    const broken = await bookBin(B.sheetBin([B.rowHdr(0), B.rk(0, B.rkInt(1)), B.record(0x05, [0, 0, 0, 0])], LAYOUT))
    const two = await bookBin(B.sheetBin([B.rowHdr(0), B.rk(0, B.rkInt(1)), B.rowHdr(1), B.rk(0, B.rkInt(2))], LAYOUT))
    // a future-record block still open, and a record cut off, at the end of the part: the rows fail only there
    const open = await bookBin(B.concat([B.sheetBin([B.rowHdr(0)], LAYOUT), B.record(0x23)]))
    const cut = await bookBin(B.concat([B.sheetBin([B.rowHdr(0)], LAYOUT), B.record(0x05, [0, 0, 0, 0]).slice(0, 3)]))
    const runs = [await both(XLSB, broken), await both(XLSB, two, { take: 1 }), await both(XLSB, open), await both(XLSB, cut)]
    expect(runs.map((r) => r.rowsOk)).toEqual([false, true, false, false])
    expect(runs.map((r) => "error" in r.alone)).toEqual([false, false, true, true])
    for (const r of runs) {
      expect(r.after).toEqual(r.alone)
      expect(r.detailsBytes).toBeGreaterThan(0)
    }
  })

  it(`keep at most ${KEPT_LAYOUT_ELEMENTS} layout records of a sheet; past that, read the part again`, async () => {
    const part = (n: number) => B.sheetBin([B.rowHdr(0)], { before: [B.wsDim(0, 9, 0, 4)], after: Array.from({ length: n }, (_, k) => B.mergeCell(k, k, 0, 1)) })
    const at = await both(XLSB, await bookBin(part(KEPT_LAYOUT_ELEMENTS - 1)))
    const past = await both(XLSB, await bookBin(part(KEPT_LAYOUT_ELEMENTS)))
    expect([at.after, past.after]).toEqual([at.alone, past.alone])
    expect("value" in past.alone && past.alone.value.merges.length).toBe(KEPT_LAYOUT_ELEMENTS)
    expect([at.detailsBytes === 0, past.detailsBytes > 0]).toEqual([true, true])
  })
})

describe("the layout tap", () => {
  it("stops running the layout code once it gave up, past the kept elements or at a failed one", () => {
    const run = (failAt: number) => {
      const tap = new LayoutTap(SpreadsheetLimits.defaults)
      let calls = 0
      const read = (k: number) => {
        calls++
        return k === failAt ? new LimitExceeded({ limit: "maxColumns", max: 1, actual: 2 }) : undefined
      }
      // progress: k up to twice the kept elements
      for (let k = 0; k < 2 * KEPT_LAYOUT_ELEMENTS; k++) tap.element(read, k)
      return { calls, kept: tap.result() !== undefined }
    }
    expect(run(-1)).toEqual({ calls: KEPT_LAYOUT_ELEMENTS, kept: false })
    expect(run(10)).toEqual({ calls: 11, kept: false })
  })
})

/**
 * Differential fuzzing: random worksheet parts, with layout elements good
 * and bad, cells good and bad, limits hit in the layout, rows reads cut
 * short, and parts truncated or with a byte changed. After a rows read,
 * details must give what a fresh details read gives; and when the rows
 * read went through and the layout is good, it must not read the part.
 */
describe("sheet details after a rows read: differential fuzzing", () => {
  const limitsArb = fc.option(fc.record({ maxColumns: fc.integer({ min: 1, max: 6 }), maxCellsPerSheet: fc.integer({ min: 1, max: 8 }) }), { nil: undefined })
  const takeArb = fc.option(fc.integer({ min: 0, max: 3 }), { nil: undefined })
  const damageArb = fc.option(fc.tuple(fc.constantFrom("truncate", "byte"), fc.nat(), fc.integer({ min: 0, max: 255 })), { nil: undefined, freq: 2 })
  /** The part with `damage` done: cut at a point, or one byte replaced. */
  const damaged = (part: Uint8Array, damage: readonly [string, number, number] | undefined): Uint8Array => {
    if (damage === undefined || part.length === 0) return part
    const [kind, at, value] = damage
    const i = at % part.length
    if (kind === "truncate") return part.slice(0, i)
    const out = part.slice()
    out[i] = value
    return out
  }
  /** A dimension or merge reference: often good, sometimes not, sometimes reversed. */
  const refArb = fc.oneof(
    fc.tuple(fc.integer({ min: 1, max: 9 }), fc.integer({ min: 0, max: 5 }), fc.integer({ min: 1, max: 9 }), fc.integer({ min: 0, max: 5 })).map(
      ([r1, c1, r2, c2]) => `${"ABCDEF"[c1]}${r1}:${"ABCDEF"[c2]}${r2}`
    ),
    fc.constantFrom("A1", "nope", "", "A0:B2", "XFD1048576", "A1:B")
  )
  const colArb = fc.record({
    min: fc.option(fc.integer({ min: 0, max: 8 }), { nil: undefined }),
    max: fc.option(fc.oneof(fc.integer({ min: 0, max: 8 }), fc.constant(99999)), { nil: undefined }),
    hidden: fc.constantFrom(undefined, "1", "0", "true")
  }).map(({ hidden, max, min }) =>
    `<col${min === undefined ? "" : ` min="${min}"`}${max === undefined ? "" : ` max="${max}"`}${hidden === undefined ? "" : ` hidden="${hidden}"`}/>`
  )
  const cellArb = fc.constantFrom(`<c><v>1</v></c>`, `<c t="b"><v>1</v></c>`, `<c t="b"><v>x</v></c>`, `<c t="str"><v>a</v></c>`, `<c r="Q1"><v>2</v></c>`)
  const rowsArb = fc.array(fc.array(cellArb, { maxLength: 3 }), { maxLength: 4 }).map((rows) =>
    rows.map((cells, r) => `<row r="${r + 1}">${cells.join("").replace(`r="Q1"`, `r="Q${r + 1}"`)}</row>`).join("")
  )
  const xmlArb = fc.record({
    dimensions: fc.array(refArb, { maxLength: 3 }),
    cols: fc.option(fc.array(colArb, { maxLength: 8 }), { nil: undefined }),
    rows: rowsArb,
    merges: fc.option(fc.array(refArb, { maxLength: 9 }), { nil: undefined }),
    tail: fc.constantFrom("", `<dimension ref="C3:D4"/>`, `<cols><col min="5" max="5" hidden="1"/></cols>`)
  }).map(({ cols, dimensions, merges, rows, tail }) =>
    `<worksheet xmlns="x">${dimensions.map((d) => `<dimension ref="${d}"/>`).join("")}${cols === undefined ? "" : `<cols>${cols.join("")}</cols>`}<sheetData>${rows}</sheetData>${
      merges === undefined ? "" : `<mergeCells>${merges.map((m) => `<mergeCell ref="${m}"/>`).join("")}</mergeCells>`
    }${tail}</worksheet>`
  )

  it("xlsx: the same details, value or error", async () => {
    await fc.assert(
      fc.asyncProperty(xmlArb, limitsArb, takeArb, damageArb, async (xml, limits, take, damage) => {
        const part = damaged(new TextEncoder().encode(xml), damage)
        const bytes = await xlsxWith(part)
        const r = await both(XLSX, bytes, { ...(limits === undefined ? {} : { limits }), ...(take === undefined ? {} : { take }) })
        expect(r.after).toEqual(r.alone)
        if (r.rowsOk && take === undefined && "value" in r.alone) expect(r.detailsBytes).toBe(0)
      }),
      { numRuns: 400 }
    )
  })

  const rangeArb = fc.tuple(fc.integer({ min: 0, max: 9 }), fc.integer({ min: 0, max: 9 }), fc.integer({ min: 0, max: 5 }), fc.integer({ min: 0, max: 5 }))
  const recordArb = fc.oneof(
    rangeArb.map(([r1, r2, c1, c2]) => B.wsDim(r1, r2, c1, c2)),
    rangeArb.map(([r1, r2, c1, c2]) => B.mergeCell(r1, r2, c1, c2)),
    fc.tuple(fc.integer({ min: 0, max: 8 }), fc.integer({ min: 0, max: 8 }), fc.boolean()).map(([a, b, h]) => B.colInfo(a, b, h)),
    fc.constantFrom(B.record(0x3C, [1, 2, 3]), B.record(0xB0, [1, 2]), B.record(0x94, [0]))
  )
  const cellRecordArb = fc.constantFrom(B.rk(0, B.rkInt(1)), B.rk(1, B.rkInt(2)), B.cellBool(2, true), B.record(0x05, [0, 0, 0, 0]), B.shortRk(B.rkInt(3)))
  const binArb = fc.record({
    before: fc.array(recordArb, { maxLength: 8 }),
    rows: fc.array(fc.array(cellRecordArb, { maxLength: 3 }), { maxLength: 4 }),
    after: fc.array(recordArb, { maxLength: 10 })
  }).map(({ after, before, rows }) => B.sheetBin(rows.flatMap((cells, r) => [B.rowHdr(r), ...cells]), { before, after }))

  it("xlsb: the same details, value or error", async () => {
    await fc.assert(
      fc.asyncProperty(binArb, limitsArb, takeArb, damageArb, async (bin, limits, take, damage) => {
        const bytes = await B.xlsb({ sheets: [{ name: "S", part: damaged(bin, damage) }] })
        const r = await both(XLSB, bytes, { ...(limits === undefined ? {} : { limits }), ...(take === undefined ? {} : { take }) })
        expect(r.after).toEqual(r.alone)
        if (r.rowsOk && take === undefined && "value" in r.alone) expect(r.detailsBytes).toBe(0)
      }),
      { numRuns: 400 }
    )
  })
})
