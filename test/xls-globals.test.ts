/** XLS workbook globals: defined-name text (SUPBOOK/EXTERNSHEET), BOF versions, sheet visibility, SST, text decoding, containers. */
import { readFileSync } from "node:fs"
import { Deferred, Effect, Exit, Fiber, Stream } from "effect"
import { afterEach, describe, expect, it, vi } from "vitest"
import * as Cell from "../src/Cell.ts"
import { readString, type Text, textDecoder } from "../src/internal/xls/fields.ts"
import { BATCH_BYTES, decodeSst, readGlobals } from "../src/internal/xls/globals.ts"
import { BATCH_RECORDS } from "../src/internal/xls/sheet.ts"
import * as Spreadsheet from "../src/Spreadsheet.ts"
import type { LimitOverrides } from "../src/SpreadsheetLimits.ts"
import * as SpreadsheetLimits from "../src/SpreadsheetLimits.ts"
import * as Workbook from "../src/Workbook.ts"
import * as Xls from "../src/xls/index.ts"
import { writeCfb } from "./helpers/cfb.ts"
import { counter, metered } from "./helpers/meter.ts"
import { failureOf } from "./helpers/run.ts"
import { countYields } from "./helpers/yields.ts"
import * as X from "./helpers/xls.ts"

const run = (bytes: Uint8Array, limits?: LimitOverrides) => Effect.runPromise(Effect.exit(Xls.read(bytes, { limits })))
const read = async (book: X.TestBook, limits?: LimitOverrides) => {
  const exit = await run(X.xls(book), limits)
  if (Exit.isFailure(exit)) throw new Error(`read failed: ${JSON.stringify(failureOf(exit))}`)
  return exit.value
}
const errorOf = async (book: X.TestBook, limits?: LimitOverrides) => failureOf(await run(X.xls(book), limits))
const texts = async (wb: Workbook.Workbook, sheet = 0) =>
  Array.from(await Effect.runPromise(Stream.runCollect(Workbook.rows(wb, sheet)))).flatMap((r) => r.cells.map((c) => Cell.value(c)))

// SUPBOOK records: this workbook (ctab, 0x0401), an add-in (0x3A01), an external workbook (ctab, path, sheet names)
const SUPBOOK = 0x01AE
const selfBook = (sheets: number) => X.record(SUPBOOK, [...X.u16(sheets), 0x01, 0x04])
const addinBook = () => X.record(SUPBOOK, [...X.u16(1), 0x01, 0x3A])
const externalBook = (path: string, sheets: ReadonlyArray<string>) => X.record(SUPBOOK, [...X.u16(sheets.length), ...X.xlString(path), ...sheets.flatMap(X.xlString)])
/** EXTERNSHEET with explicit XTIs: [supbook, itabFirst, itabLast]. */
const xtis = (entries: ReadonlyArray<readonly [number, number, number]>) =>
  X.record(0x0017, [...X.u16(entries.length), ...entries.flatMap(([b, f, l]) => [...X.u16(b), ...X.u16(f), ...X.u16(l)])])
const CONTINUE = 0x003C

/** PtgRef3d / PtgArea3d in a given class (0x3A/0x3B reference, 0x5A/0x5B value, 0x7A/0x7B array). */
const ref3d = (ptg: number, ixti: number, r: number, c: number) => [ptg, ...X.u16(ixti), ...X.u16(r), ...X.u16(c)]
const area3d = (ptg: number, ixti: number, r1: number, r2: number, c1: number, c2: number) => [ptg, ...X.u16(ixti), ...X.u16(r1), ...X.u16(r2), ...X.u16(c1), ...X.u16(c2)]
const COL_REL = 0x4000
const ROW_REL = 0x8000

const formulas = (wb: Workbook.Workbook) => Object.fromEntries(wb.definedNames.map((d) => [d.name, d.formula]))
const sheets = (...names: ReadonlyArray<string>) => names.map((name) => ({ name, records: [] }))

describe("xls defined names: which workbook a reference points at", () => {
  it("only XTIs of the self SUPBOOK resolve to local sheets; external ones name the link, deleted sheets are #REF!", async () => {
    const wb = await read({
      globals: [
        selfBook(2),
        externalBook("\u0001other.xls", ["Ext One", "Data"]),
        xtis([[0, 1, 1], [1, 0, 0], [1, 1, 1], [0, 0xFFFF, 0xFFFF], [1, 0xFFFE, 0xFFFE], [0, 5, 5], [1, 0, 1]]),
        X.name("Local", ref3d(0x3A, 0, 0, 0)),
        X.name("ExtQuoted", ref3d(0x3A, 1, 1, 1)),
        X.name("ExtPlain", area3d(0x3B, 2, 0, 1, 0, 1)),
        X.name("Deleted", ref3d(0x3A, 3, 2, 0)),
        X.name("ExtBookLevel", ref3d(0x3A, 4, 0, 0)),
        X.name("OutOfRange", ref3d(0x3A, 5, 0, 0)),
        X.name("ExtSpan", ref3d(0x3A, 6, 0, 0))
      ],
      sheets: sheets("Data", "Mine")
    })
    expect(formulas(wb)).toEqual({
      Local: "Mine!$A$1",
      ExtQuoted: "'[1]Ext One'!$B$2",
      ExtPlain: "[1]Data!$A$1:$B$2",
      Deleted: "#REF!$A$3",
      ExtBookLevel: "#REF!$A$1",
      OutOfRange: "#REF!$A$1",
      ExtSpan: "'[1]Ext One:Data'!$A$1"
    })
  })

  it("the self SUPBOOK need not come first; external links are numbered in record order, add-ins skipped", async () => {
    const wb = await read({
      globals: [
        externalBook("\u0001a.xls", ["A"]),
        addinBook(),
        externalBook("\u0001b.xls", ["B"]),
        selfBook(1),
        xtis([[3, 0, 0], [0, 0, 0], [2, 0, 0], [1, 0, 0]]),
        X.name("Here", ref3d(0x3A, 0, 0, 0)),
        X.name("InA", ref3d(0x3A, 1, 0, 0)),
        X.name("InB", ref3d(0x3A, 2, 0, 0)),
        X.name("AddIn", ref3d(0x3A, 3, 0, 0))
      ],
      sheets: sheets("Local")
    })
    expect(formulas(wb)).toEqual({ Here: "Local!$A$1", InA: "[1]A!$A$1", InB: "[2]B!$A$1", AddIn: "#REF!$A$1" })
  })

  it("a 3-D span of local sheets (itabFirst ≠ itabLast) names both ends; a reversed span is #REF!", async () => {
    const wb = await read({
      globals: [
        selfBook(3),
        xtis([[0, 0, 2], [0, 1, 2], [0, 2, 0]]),
        X.name("Span", area3d(0x3B, 0, 0, 0, 0, 0)),
        X.name("SpanQuoted", ref3d(0x3A, 1, 0, 0)),
        X.name("Reversed", ref3d(0x3A, 2, 0, 0))
      ],
      sheets: sheets("Jan", "Feb", "Mar 2")
    })
    expect(formulas(wb)).toEqual({ Span: "'Jan:Mar 2'!$A$1:$A$1", SpanQuoted: "'Feb:Mar 2'!$A$1", Reversed: "#REF!$A$1" })
  })

  it("an external path whose length reads like the self or add-in marker (0x0401, 0x3A01) stays external", async () => {
    // 1025 characters: one record
    const near = externalBook(`\u0001${"p".repeat(1024)}`, ["Far"])
    // 0x3A01 = 14 849 characters: more than one record holds, the rest in a CONTINUE (its own option byte first)
    const path = [...X.u16(0x3A01), 0x00, ...new Array(0x3A01).fill(0x71)]
    const addinLike = [...X.u16(1), ...path, ...X.xlString("Away")]
    const cut = 2 + 3 + 8000
    const wb = await read({
      globals: [
        selfBook(1),
        near,
        X.record(SUPBOOK, addinLike.slice(0, cut)),
        X.record(CONTINUE, [0x00, ...addinLike.slice(cut)]),
        xtis([[1, 0, 0], [2, 0, 0]]),
        X.name("Near", ref3d(0x3A, 0, 0, 0)),
        X.name("AddinLike", ref3d(0x3A, 1, 0, 0))
      ],
      sheets: sheets("S")
    })
    expect(formulas(wb)).toEqual({ Near: "[1]Far!$A$1", AddinLike: "[2]Away!$A$1" })
  })

  it("external sheet names continued in a CONTINUE record are read", async () => {
    const all = Array.from(externalBook("\u0001x.xls", ["First", "Second"]))
    const data = all.slice(4)
    const cut = 2 + X.xlString("\u0001x.xls").length + X.xlString("First").length
    const wb = await read({
      globals: [
        selfBook(1),
        X.record(SUPBOOK, data.slice(0, cut)),
        X.record(CONTINUE, data.slice(cut)),
        xtis([[1, 1, 1]]),
        X.name("Far", ref3d(0x3A, 0, 0, 0))
      ],
      sheets: sheets("S")
    })
    expect(formulas(wb)).toEqual({ Far: "[1]Second!$A$1" })
  })

  it("EXTERNSHEET entries continued in a CONTINUE record are read", async () => {
    // 1 400 XTIs: one record holds 1 370 (2 + 6 * 1 370 = 8 222 bytes), the rest go in a CONTINUE
    const count = 1400
    const data = Array.from(xtis(Array.from({ length: count }, (_, k) => [0, k % 3, k % 3] as const))).slice(4)
    const cut = 2 + 6 * 1370
    const names = [X.name("InFirst", ref3d(0x3A, 1369, 0, 0)), X.name("InNext", ref3d(0x3A, 1370, 0, 0)), X.name("Last", ref3d(0x3A, count - 1, 0, 0))]
    const wb = await read({
      globals: [selfBook(3), X.record(0x0017, data.slice(0, cut)), X.record(CONTINUE, data.slice(cut)), ...names],
      sheets: sheets("One", "Two", "Three")
    })
    expect(formulas(wb)).toEqual({ InFirst: "Two!$A$1", InNext: "Three!$A$1", Last: "Two!$A$1" })
    // an entry split between the record and its CONTINUE is joined
    const split = await read({
      globals: [selfBook(3), X.record(0x0017, data.slice(0, cut + 3)), X.record(CONTINUE, data.slice(cut + 3)), ...names],
      sheets: sheets("One", "Two", "Three")
    })
    expect(formulas(split)).toEqual({ InFirst: "Two!$A$1", InNext: "Three!$A$1", Last: "Two!$A$1" })
    // the record and its CONTINUEs together are bounded by maxDecompressedBytes
    const book = { globals: [selfBook(3), X.record(0x0017, data.slice(0, cut)), X.record(CONTINUE, data.slice(cut))], sheets: sheets("One", "Two", "Three") }
    expect(await errorOf(book, { maxDecompressedBytes: 8300 })).toMatchObject({ _tag: "LimitExceeded", limit: "maxDecompressedBytes" })
  })

  it("a NAME continued in a CONTINUE record is read whole", async () => {
    // the formula split between the NAME and its CONTINUE
    const data = Array.from(X.name("Split", ref3d(0x3A, 0, 0, 0))).slice(4)
    const wb = await read({
      globals: [selfBook(1), xtis([[0, 0, 0]]), X.record(0x0018, data.slice(0, -3)), X.record(CONTINUE, data.slice(-3))],
      sheets: sheets("S")
    })
    expect(wb.definedNames).toEqual([{ name: "Split", formula: "S!$A$1", hidden: false }])
    // the name's characters split: the CONTINUE starts with their option byte
    const chars = Array.from(X.name("Name", ref3d(0x3A, 0, 0, 0))).slice(4)
    const cut = 15 + 2
    const named = await read({
      globals: [selfBook(1), xtis([[0, 0, 0]]), X.record(0x0018, chars.slice(0, cut)), X.record(CONTINUE, [0x00, ...chars.slice(cut)])],
      sheets: sheets("S")
    })
    expect(named.definedNames).toEqual([{ name: "Name", formula: "S!$A$1", hidden: false }])
  })

  it("with no SUPBOOK at all, SUPBOOK 0 is this workbook; a missing XTI gives an empty formula", async () => {
    const wb = await read({
      globals: [xtis([[0, 0, 0], [1, 0, 0]]), X.name("A", ref3d(0x3A, 0, 0, 0)), X.name("B", ref3d(0x3A, 1, 0, 0)), X.name("C", ref3d(0x3A, 9, 0, 0))],
      sheets: sheets("S")
    })
    expect(formulas(wb)).toEqual({ A: "S!$A$1", B: "#REF!$A$1", C: "" })
  })

  it("SUPBOOK strings and sizes are limited", async () => {
    const long = { globals: [selfBook(1), externalBook("\u0001p.xls", ["x".repeat(40)])], sheets: sheets("S") }
    expect(await errorOf(long, { maxStringLength: 20 })).toMatchObject({ _tag: "LimitExceeded", limit: "maxStringLength", max: 20, actual: 40 })
    // the path too: a book with no sheet names, so only the path can be too long
    const longPath = { globals: [selfBook(1), externalBook(`\u0001${"p".repeat(40)}.xls`, [])], sheets: sheets("S") }
    expect(await errorOf(longPath, { maxStringLength: 20 })).toMatchObject({ _tag: "LimitExceeded", limit: "maxStringLength", max: 20, actual: 45 })
    const names = Array.from({ length: 100 }, (_, k) => `Sheet${k}`)
    const big = { globals: [X.record(SUPBOOK, [...X.u16(100), ...X.xlString("\u0001p.xls")]), X.record(CONTINUE, names.flatMap(X.xlString))], sheets: sheets("S") }
    expect(await errorOf(big, { maxDecompressedBytes: 200 })).toMatchObject({ _tag: "LimitExceeded", limit: "maxDecompressedBytes" })
    // a SUPBOOK declaring more sheets than it holds keeps those present
    const short = X.record(SUPBOOK, [...X.u16(1000), ...X.xlString("\u0001p.xls"), ...X.xlString("Only")])
    const wb = await read({ globals: [short, xtis([[0, 0, 0], [0, 1, 1]]), X.name("A", ref3d(0x3A, 0, 0, 0)), X.name("B", ref3d(0x3A, 1, 0, 0))], sheets: sheets("S") })
    expect(formulas(wb)).toEqual({ A: "[1]Only!$A$1", B: "#REF!$A$1" })
  })
})

describe("xls defined names: reference text", () => {
  it("references to deleted cells (PtgRefErr3d, PtgAreaErr3d, every class) are Sheet!#REF!, or #REF! with no sheet", async () => {
    const err = (ptg: number, ixti: number) => [ptg, ...X.u16(ixti), ...new Array(ptg % 16 === 0x0C ? 4 : 8).fill(0)]
    const wb = await read({
      globals: [
        selfBook(2),
        externalBook("\u0001x.xls", ["Ext"]),
        xtis([[0, 0, 0], [0, 1, 1], [0, 0xFFFF, 0xFFFF], [1, 0, 0]]),
        ...[0x3C, 0x5C, 0x7C, 0x3D, 0x5D, 0x7D].map((ptg) => X.name(`P${ptg.toString(16)}`, err(ptg, 0))),
        X.name("Quoted", err(0x3C, 1)),
        X.name("NoSheet", err(0x3D, 2)),
        X.name("External", err(0x3C, 3)),
        X.name("NoXti", err(0x3C, 9)),
        X.name("Trailing", [...err(0x3C, 0), 0x03])
      ],
      sheets: sheets("Data", "My Sheet")
    })
    expect(formulas(wb)).toEqual({
      P3c: "Data!#REF!", P5c: "Data!#REF!", P7c: "Data!#REF!", P3d: "Data!#REF!", P5d: "Data!#REF!", P7d: "Data!#REF!",
      Quoted: "'My Sheet'!#REF!",
      NoSheet: "#REF!",
      External: "[1]Ext!#REF!",
      NoXti: "",
      Trailing: ""
    })
  })

  it("relative flags, every token class, whole rows and columns", async () => {
    const wb = await read({
      globals: [
        selfBook(2),
        xtis([[0, 0, 0], [0, 1, 1]]),
        X.name("Abs", ref3d(0x3A, 1, 4, 1)),
        X.name("RelCol", ref3d(0x5A, 1, 4, 1 | COL_REL)),
        X.name("RelRow", ref3d(0x7A, 1, 4, 1 | ROW_REL)),
        X.name("RelBoth", ref3d(0x3A, 1, 4, 1 | COL_REL | ROW_REL)),
        X.name("Area", area3d(0x3B, 0, 0, 9, 2 | COL_REL, 27 | ROW_REL)),
        X.name("AreaV", area3d(0x5B, 0, 0, 1, 0, 1)),
        X.name("AreaA", area3d(0x7B, 0, 0, 1, 0, 1)),
        X.name("Cols", area3d(0x3B, 0, 0, 0xFFFF, 0, 2)),
        X.name("ColsRel", area3d(0x3B, 0, 0, 0xFFFF, 1 | COL_REL | ROW_REL, 1 | COL_REL)),
        X.name("Rows", area3d(0x3B, 1, 0, 1, 0, 0xFF)),
        X.name("RowsRel", area3d(0x3B, 1, 4, 4, ROW_REL, 0xFF | ROW_REL)),
        X.name("All", area3d(0x3B, 0, 0, 0xFFFF, 0, 0xFF)),
        X.name("NotWhole", area3d(0x3B, 0, 1, 0xFFFF, 0, 0xFE)),
        X.name("LastCol", ref3d(0x3A, 0, 65535, 255)),
        X.name("Trailing", [...ref3d(0x3A, 0, 0, 0), 0x03])
      ],
      sheets: sheets("Data", "My Sheet")
    })
    expect(formulas(wb)).toEqual({
      Abs: "'My Sheet'!$B$5",
      RelCol: "'My Sheet'!B$5",
      RelRow: "'My Sheet'!$B5",
      RelBoth: "'My Sheet'!B5",
      Area: "Data!C$1:$AB10",
      AreaV: "Data!$A$1:$B$2",
      AreaA: "Data!$A$1:$B$2",
      Cols: "Data!$A:$C",
      ColsRel: "Data!B:B",
      Rows: "'My Sheet'!$1:$2",
      RowsRel: "'My Sheet'!5:5",
      All: "Data!$1:$65536",
      NotWhole: "Data!$A$2:$IU$65536",
      LastCol: "Data!$IV$65536",
      Trailing: ""
    })
  })

  it("sheet names are quoted as Excel quotes them, with '' for '", async () => {
    const names = ["Bob's", "Sheet1", "_x.y", "A1", "XFD9", "XFE9", "R", "C3", "R1C1", "RC", "Rate", "1st", "Données", "日本語", "a-b", "x y", ".a"]
    const wb = await read({
      globals: [selfBook(names.length), xtis(names.map((_, k) => [0, k, k] as const)), ...names.map((_, k) => X.name(`N${k}`, ref3d(0x3A, k, 0, 0)))],
      sheets: sheets(...names)
    })
    expect(wb.definedNames.map((d) => d.formula.replace(/!\$A\$1$/, ""))).toEqual([
      "'Bob''s'", "Sheet1", "_x.y", "'A1'", "'XFD9'", "XFE9", "'R'", "'C3'", "'R1C1'", "'RC'", "Rate", "'1st'", "Données", "日本語", "'a-b'", "'x y'", "'.a'"
    ])
  })

  it("an XTI further down the EXTERNSHEET list picks its own sheet; a scope beyond the sheets is dropped", async () => {
    const wb = await read({
      globals: [
        selfBook(3),
        xtis([[0, 2, 2], [0, 0, 0], [0, 1, 1]]),
        X.name("Second", ref3d(0x3A, 2, 0, 0), { itab: 2 }),
        X.name("First", ref3d(0x3A, 1, 0, 0), { itab: 3 }),
        X.name("Lost", ref3d(0x3A, 0, 0, 0), { itab: 4 })
      ],
      sheets: sheets("One", "Two", "Three")
    })
    expect(wb.definedNames).toEqual([
      { name: "Second", formula: "Two!$A$1", hidden: false, scope: 1 },
      { name: "First", formula: "One!$A$1", hidden: false, scope: 2 },
      { name: "Lost", formula: "Three!$A$1", hidden: false }
    ])
  })
})

/** The workbook stream with the globals BOF's version word replaced. */
const withVersion = (book: X.TestBook, version: number) => {
  const stream = X.workbookStream(book)
  stream.set(X.u16(version), 4)
  return stream
}

describe("xls globals: BOF version, sheets, SST", () => {
  it("BOF versions 0x0500-0x05FF are BIFF5, in a compound file or bare; others are UnsupportedFormat", async () => {
    const book: X.TestBook = { biff: 5, sheets: [{ name: "Five", records: [X.label5(0, 0, 0, [0x68, 0x69])] }] }
    for (const version of [0x0500, 0x0580, 0x05FF]) {
      const stream = withVersion(book, version)
      for (const bytes of [writeCfb([{ name: "Book", data: stream }]).bytes, stream]) {
        const exit = await Effect.runPromise(Effect.exit(Spreadsheet.read(bytes)))
        expect(Exit.isSuccess(exit) && exit.value.sheets.map((s) => s.name)).toEqual(["Five"])
        if (Exit.isSuccess(exit)) expect(await texts(exit.value)).toEqual(["hi"])
      }
    }
    for (const version of [0x0400, 0x04FF, 0x0601, 0x0700, 0x0000]) {
      const later = writeCfb([{ name: "Book", data: withVersion(book, version) }]).bytes
      expect(failureOf(await run(later))).toMatchObject({ _tag: "UnsupportedFormat", format: "xls", reason: `BIFF version 0x${version.toString(16)} in a BIFF5/8 BOF` })
    }
  })

  it("visibility comes from the low 2 bits of hsState only", async () => {
    const wb = await read({
      sheets: [0x00, 0x01, 0x02, 0x04, 0x05, 0x06, 0xFC, 0xFD, 0xFE].map((state, k) => ({ name: `S${k}`, records: [], state }))
    })
    expect(wb.sheets.map((s) => s.visibility)).toEqual(["visible", "hidden", "veryHidden", "visible", "hidden", "veryHidden", "visible", "hidden", "veryHidden"])
  })

  it("an SST in a BIFF5 workbook is skipped, whatever it holds", async () => {
    const bogus = X.record(0x00FC, [...X.u32(1e9), ...X.u32(1e9), 0xFF])
    const wb = await read({ biff: 5, globals: [bogus], sheets: [{ name: "x", records: [X.label5(0, 0, 0, [0x6F, 0x6B])] }] }, { maxSharedStrings: 10 })
    expect(await texts(wb)).toEqual(["ok"])
  })

  it("a short SST is MalformedFile; an SST with fewer strings than declared keeps those present", async () => {
    expect(await errorOf({ globals: [X.record(0x00FC, X.u32(1))], sheets: sheets("S") })).toMatchObject({ _tag: "MalformedFile", reason: "truncated SST" })
    const partial = X.record(0x00FC, [...X.u32(5), ...X.u32(5), ...X.xlString("one"), ...X.xlString("two"), 0x09])
    const wb = await read({ globals: [partial], sheets: [{ name: "S", records: [X.labelSst(0, 0, 0, 0), X.labelSst(0, 1, 0, 1)] }] })
    expect(await texts(wb)).toEqual(["one", "two"])
  })

  it("an SST cut inside a string stops there: its work goes with the strings present, not the declared count", async () => {
    // the second string is cut after its header and 2 of its 5 characters
    const cut = (declared: number) => X.record(0x00FC, [...X.u32(declared), ...X.u32(declared), ...X.xlString("one"), ...X.xlString("two12").slice(0, 5)])
    const batchesFor = async (declared: number) => {
      const batches = counter("batches")
      const book = { globals: [cut(declared)], sheets: [{ name: "S", records: [X.labelSst(0, 0, 0, 0), X.labelSst(0, 1, 0, 1)] }] }
      const wb = await Effect.runPromise(metered(batches, Xls.read(X.xls(book))))
      const exit = await Effect.runPromise(Effect.exit(Stream.runCollect(Workbook.rows(wb, 0))))
      expect(JSON.stringify(failureOf(exit))).toContain("shared string 1 doesn't exist")
      return batches.total()
    }
    expect(await batchesFor(1_000_000)).toBe(await batchesFor(2))
  })

  it("an SST with more strings than its unique count keeps only the first `unique`: a later index doesn't exist", async () => {
    const extra = X.record(0x00FC, [...X.u32(3), ...X.u32(2), ...X.xlString("one"), ...X.xlString("two"), ...X.xlString("three")])
    const cells = (index: number) => [{ name: "S", records: [X.labelSst(0, 0, 0, 0), X.labelSst(0, 1, 0, index)] }]
    expect(await texts(await read({ globals: [extra], sheets: cells(1) }))).toEqual(["one", "two"])
    const wb = await read({ globals: [extra], sheets: cells(2) })
    const exit = await Effect.runPromise(Effect.exit(Stream.runCollect(Workbook.rows(wb, 0))))
    expect(failureOf(exit)).toMatchObject({ _tag: "MalformedFile" })
    expect(JSON.stringify(failureOf(exit))).toContain("shared string 2 doesn't exist")
  })

  it("compressed (8-bit) BIFF8 characters 0x80-0x9F are Latin-1 code points, not windows-1252", async () => {
    const text = "A\u0080\u008A\u009F\u00E9" // all below 0x100: stored compressed, one byte each
    const wb = await read({ globals: [X.codepage(1252), X.sst([text])], sheets: [{ name: text, records: [X.labelSst(0, 0, 0, 0)] }] })
    expect(wb.sheets[0]!.name).toBe(text)
    expect(await texts(wb)).toEqual([text])
  })
})

describe("xls globals: text decoders and containers", () => {
  afterEach(() => {
    vi.unstubAllGlobals()
  })

  it("an encoding the runtime lacks falls back to windows-1252", async () => {
    expect(textDecoder("x-no-such-encoding").encoding).toBe("windows-1252")
    expect(textDecoder("windows-1251").encoding).toBe("windows-1251")
    // a runtime without Shift-JIS (small ICU): CODEPAGE 932 still reads, as windows-1252
    const Real = globalThis.TextDecoder
    vi.stubGlobal("TextDecoder", class extends Real {
      constructor(label?: string, options?: TextDecoderOptions) {
        if (label === "shift_jis") throw new RangeError(`unknown encoding ${label}`)
        super(label, options)
      }
    })
    const wb = await read({ biff: 5, globals: [X.codepage(932)], sheets: [{ name: "x", name5: [0x82, 0xA0], records: [] }] })
    expect(wb.sheets[0]!.name).toBe("\u201A\u00A0")
  })

  it("CODEPAGE 28602 (no such ISO-8859 part) reads as windows-1252", async () => {
    const wb = await read({ biff: 5, globals: [X.codepage(28602)], sheets: [{ name: "x", name5: [0x80, 0x41], records: [X.label5(0, 0, 0, [0x80])] }] })
    expect(wb.sheets[0]!.name).toBe("\u20ACA")
    expect(await texts(wb)).toEqual(["\u20AC"])
  })

  it("a compound file whose workbook stream is BIFF2-4 is UnsupportedFormat naming the version", async () => {
    for (const v of [2, 3, 4]) {
      const biff = new Uint8Array(readFileSync(`test/corpus/generated/basic.biff${v}.xls`))
      for (const stream of ["Book", "Workbook"]) {
        const bytes = writeCfb([{ name: stream, data: biff }]).bytes
        for (const exit of [await run(bytes), await Effect.runPromise(Effect.exit(Spreadsheet.read(bytes)))]) {
          expect(failureOf(exit)).toMatchObject({ _tag: "UnsupportedFormat", format: `biff${v}` })
        }
      }
    }
  })
})

describe("xls globals: limits and string bounds", () => {
  it("Xls.read checks maxInputBytes before anything else", async () => {
    const bytes = X.xls({ sheets: sheets("S") })
    expect(failureOf(await run(bytes, { maxInputBytes: bytes.length - 1 }))).toMatchObject({ _tag: "LimitExceeded", limit: "maxInputBytes", max: bytes.length - 1, actual: bytes.length })
    expect(Exit.isSuccess(await run(bytes, { maxInputBytes: bytes.length }))).toBe(true)
  })

  it("an SST joined from CONTINUEs past maxDecompressedBytes is LimitExceeded", async () => {
    const strings = Array.from({ length: 60 }, (_, k) => `string ${k}`)
    const data = [...X.u32(60), ...X.u32(60), ...strings.flatMap(X.xlString)]
    const cut = 8 + strings.slice(0, 10).flatMap(X.xlString).length // at a string boundary
    const globals = [X.record(0x00FC, data.slice(0, cut)), X.record(CONTINUE, data.slice(cut))]
    const stream = X.workbookStream({ globals, sheets: [{ name: "S", records: [X.labelSst(0, 0, 0, 59)] }] })
    const total = data.length + 8
    expect(failureOf(await run(stream, { maxDecompressedBytes: total - 1 }))).toMatchObject({ _tag: "LimitExceeded", limit: "maxDecompressedBytes", max: total - 1 })
    const exit = await run(stream, { maxDecompressedBytes: total })
    expect(Exit.isSuccess(exit) && await texts(exit.value)).toEqual(["string 59"])
  })

  it("FORMAT codes and NAME names longer than maxStringLength are LimitExceeded", async () => {
    const limits = { maxStringLength: 20 }
    expect(await errorOf({ globals: [X.format(164, "0".repeat(21))], sheets: sheets("S") }, limits)).toMatchObject({ _tag: "LimitExceeded", limit: "maxStringLength", actual: 21 })
    expect(await errorOf({ biff: 5, globals: [X.format(164, "0".repeat(23), 5)], sheets: sheets("S") }, limits)).toMatchObject({ _tag: "LimitExceeded", limit: "maxStringLength", actual: 23 })
    // exactly at the limit is read
    const atLimit = await read({ globals: [X.format(164, "0".repeat(20)), X.format(165, "0".repeat(20), 8)], sheets: sheets("S") }, limits)
    expect(atLimit.sheets.map((s) => s.name)).toEqual(["S"])
    expect(await errorOf({ globals: [X.name("N".repeat(21), ref3d(0x3A, 0, 0, 0))], sheets: sheets("S") }, limits)).toMatchObject({ _tag: "LimitExceeded", limit: "maxStringLength", max: 20, actual: 21 })
    const wb = await read({ globals: [X.format(164, "0".repeat(20)), X.xf(164), X.name("N".repeat(20), ref3d(0x3A, 0, 0, 0))], sheets: sheets("S") }, limits)
    expect(wb.definedNames.map((d) => d.name)).toEqual(["N".repeat(20)])
  })

  it("readString: strings end where their characters end, and running past the data is Truncated", () => {
    const biff8: Text = { biff8: true, decoder: new TextDecoder("windows-1252"), maxLength: 100 }
    const biff5: Text = { ...biff8, biff8: false }
    const bytes = (...parts: ReadonlyArray<ReadonlyArray<number>>) => new Uint8Array(parts.flat())
    const pad = [9, 9, 9]
    const TRUNCATED = { _tag: "Truncated" }
    // BIFF8 XLUnicodeString: u16 count, flags, characters
    expect(readString(bytes(pad, X.xlString("abc"), [7, 7]), 3, biff8, 2)).toEqual({ _tag: "Ok", value: "abc", end: 9 })
    expect(readString(bytes(pad, X.xlString("añ\u0101")), 3, biff8, 2)).toEqual({ _tag: "Ok", value: "añ\u0101", end: 12 })
    expect(readString(bytes(pad, X.xlString("abc").slice(0, 5)), 3, biff8, 2)).toEqual(TRUNCATED)
    // BIFF8 ShortXLUnicodeString: u8 count, flags, characters
    expect(readString(bytes(pad, X.shortString("abc"), [7]), 3, biff8, 1)).toEqual({ _tag: "Ok", value: "abc", end: 8 })
    expect(readString(bytes(pad, X.shortString("abc").slice(0, 4)), 3, biff8, 1)).toEqual(TRUNCATED)
    expect(readString(bytes(pad, X.shortString("\u0101b").slice(0, 5)), 3, biff8, 1)).toEqual(TRUNCATED)
    expect(readString(bytes(pad, [3]), 3, biff8, 1)).toEqual(TRUNCATED)
    // BIFF5: u8 or u16 count, code-page bytes
    expect(readString(bytes(pad, X.string5([0x61, 0x80], 1), [7]), 3, biff5, 1)).toEqual({ _tag: "Ok", value: "a\u20AC", end: 6 })
    expect(readString(bytes(pad, X.string5([0x61, 0x80], 2), [7]), 3, biff5, 2)).toEqual({ _tag: "Ok", value: "a\u20AC", end: 7 })
    expect(readString(bytes(pad, X.string5([0x61, 0x80], 1).slice(0, 2)), 3, biff5, 1)).toEqual(TRUNCATED)
    expect(readString(bytes(pad, X.string5([0x61, 0x80], 2).slice(0, 3)), 3, biff5, 2)).toEqual(TRUNCATED)
    expect(readString(bytes(pad, [1]), 3, biff5, 2)).toEqual(TRUNCATED)
    // past the data, and over the limit
    expect(readString(bytes(pad), 4, biff8, 2)).toEqual(TRUNCATED)
    expect(readString(bytes(X.string5([0x61, 0x62], 1)), 0, { ...biff5, maxLength: 1 }, 1)).toEqual({ _tag: "TooLong", count: 2 })
  })
})

describe("xls globals: long work yields", () => {
  const SST = 0x00FC
  const sstHead = (count: number) => X.record(SST, [...X.u32(count), ...X.u32(count)])
  /**
   * Opens a bare workbook stream (globals, then one empty sheet) and counts
   * event-loop turns and globals batches; `maxPerTurn` is the most batches
   * run between two turns (1 when every batch yields).
   */
  const turns = async (globals: ReadonlyArray<Uint8Array>, records: ReadonlyArray<Uint8Array> = []) => {
    const bytes = X.workbookStream({ globals, sheets: [{ name: "S", records }] })
    const batches = counter("batches")
    const result = await countYields(() => Effect.runPromise(metered(batches, Xls.read(bytes))), batches.total)
    return { ...result, batches: batches.total() }
  }

  it("a flood of small records (XF) is read in batches of BATCH_RECORDS, yielding between them", async () => {
    const records = 8 * BATCH_RECORDS
    const run = await turns(Array.from({ length: records }, () => X.xf(14)))
    expect(run.value.sheets).toHaveLength(1)
    expect(run.batches).toBeGreaterThanOrEqual(records / BATCH_RECORDS)
    // and not far fewer records per batch: an XF's 24 bytes add under a tenth to its cost
    expect(run.batches).toBeLessThanOrEqual(1.2 * (records / BATCH_RECORDS) + 1)
    expect(run.yields).toBeGreaterThanOrEqual(records / BATCH_RECORDS / 2)
    expect(run.maxPerTurn).toBeLessThanOrEqual(2)
  })

  it("an SST of many short strings in a few CONTINUEs yields within it (strings count towards a batch)", async () => {
    // "s" + 4 digits: 8 bytes each, 1 000 per CONTINUE: 24 records, 3 * BATCH_RECORDS strings and more
    const strings = Array.from({ length: 24_000 }, (_, k) => `s${String(k).padStart(4, "0")}`)
    const continues = Array.from({ length: 24 }, (_, c) => X.record(CONTINUE, strings.slice(1000 * c, 1000 * c + 1000).flatMap(X.xlString)))
    const picks = [0, 12_345, strings.length - 1]
    const run = await turns([sstHead(strings.length), ...continues], picks.map((index, r) => X.labelSst(r, 0, 0, index)))
    expect(run.batches).toBeGreaterThanOrEqual(strings.length / BATCH_RECORDS)
    expect(run.yields).toBeGreaterThanOrEqual(strings.length / BATCH_RECORDS / 2)
    expect(run.maxPerTurn).toBeLessThanOrEqual(2)
    expect(await texts(run.value)).toEqual(["s0000", "s12345", "s23999"])
  })

  it("an SST in more CONTINUEs than a batch holds is gathered across batches, then read whole", async () => {
    // 2 strings per CONTINUE: the CONTINUEs alone take two batches before any string is read
    const records = BATCH_RECORDS + 1000
    const strings = Array.from({ length: 2 * records }, (_, k) => `t${k}`)
    const continues = Array.from({ length: records }, (_, c) => X.record(CONTINUE, strings.slice(2 * c, 2 * c + 2).flatMap(X.xlString)))
    const picks = [0, records, strings.length - 1]
    const run = await turns([sstHead(strings.length), ...continues], picks.map((index, r) => X.labelSst(r, 0, 0, index)))
    expect(run.batches).toBeGreaterThanOrEqual(records / BATCH_RECORDS + 1)
    expect(run.maxPerTurn).toBeLessThanOrEqual(2)
    expect(await texts(run.value)).toEqual(picks.map((k) => `t${k}`))
  })

  it("an SST of long strings is read in batches of about BATCH_BYTES, not BATCH_RECORDS strings", async () => {
    // 4 * BATCH_BYTES of 8 000-character strings, one per CONTINUE: a few hundred strings, a few batches
    const count = Math.ceil((4 * BATCH_BYTES) / 8000)
    const strings = Array.from({ length: count }, (_, k) => String(k).padStart(8000, "x"))
    const run = await turns([sstHead(count), ...strings.map((s) => X.record(CONTINUE, X.xlString(s)))], [X.labelSst(0, 0, 0, count - 1)])
    expect(count).toBeLessThan(BATCH_RECORDS)
    expect(run.batches).toBeGreaterThanOrEqual(4)
    expect(run.maxPerTurn).toBeLessThanOrEqual(2)
    expect(await texts(run.value)).toEqual([strings.at(-1)])
  })

  it("a run of empty CONTINUEs after an SST yields within it", async () => {
    const records = 8 * BATCH_RECORDS
    const run = await turns([sstHead(0), ...Array.from({ length: records }, () => X.record(CONTINUE, []))])
    expect(run.batches).toBeGreaterThanOrEqual(records / BATCH_RECORDS)
    expect(run.yields).toBeGreaterThanOrEqual(records / BATCH_RECORDS / 2)
    expect(run.maxPerTurn).toBeLessThanOrEqual(2)
  })

  it("a record's CONTINUEs count by their bytes too, even where the record doesn't read them", async () => {
    // each block: a NAME with more than BATCH_BYTES of CONTINUEs (which end the batch), then half a batch of XFs
    const blocks = 8
    const continues = Math.ceil(BATCH_BYTES / 8000) + 1
    const block = [
      X.name("N", X.ref3d(0, 0, 0)),
      ...Array.from({ length: continues }, () => X.record(CONTINUE, new Array(8000).fill(0))),
      ...Array.from({ length: BATCH_RECORDS / 2 }, () => X.xf(14))
    ]
    const run = await turns(Array.from({ length: blocks }, () => block).flat())
    expect(run.batches).toBeGreaterThanOrEqual(blocks)
    expect(run.maxPerTurn).toBeLessThanOrEqual(2)
  })

  it("a run of CONTINUEs takes only what is left of a batch: small records and CONTINUEs share it", async () => {
    // each block: half a batch of XFs, then a whole batch of empty CONTINUEs (after an SST of no strings)
    const blocks = 8
    const block = [
      ...Array.from({ length: BATCH_RECORDS / 2 }, () => X.xf(14)),
      sstHead(0),
      ...Array.from({ length: BATCH_RECORDS }, () => X.record(CONTINUE, []))
    ]
    const run = await turns(Array.from({ length: blocks }, () => block).flat())
    // one and a half batches of records per block
    expect(run.batches).toBeGreaterThanOrEqual(1.5 * blocks)
    expect(run.maxPerTurn).toBeLessThanOrEqual(2)
  })

  it("large records count by their bytes: a batch holds about BATCH_BYTES of them", async () => {
    // FORMAT records with 8 000-character codes: 4 * BATCH_BYTES bytes in a few hundred records
    const records = Math.ceil((4 * BATCH_BYTES) / 8000)
    const run = await turns(Array.from({ length: records }, (_, k) => X.format(164 + k, "0".repeat(8000))))
    expect(records).toBeLessThan(BATCH_RECORDS)
    expect(run.batches).toBeGreaterThanOrEqual(4)
    expect(run.yields).toBeGreaterThanOrEqual(2)
    expect(run.maxPerTurn).toBeLessThanOrEqual(2)
  })

  it("FORMAT codes are classified as they are read, their length counted in the batch: the XFs using them add no scan", async () => {
    // 4 * BATCH_BYTES of codes, counted once as bytes read and once as characters classified
    const ids = Math.ceil((4 * BATCH_BYTES) / 8000)
    const formats = Array.from({ length: ids }, (_, k) => X.format(164 + k, "0".repeat(8000)))
    const alone = await turns(formats)
    const run = await turns([...formats, ...Array.from({ length: ids }, (_, k) => X.xf(164 + k))])
    expect(ids).toBeLessThan(BATCH_RECORDS)
    expect(alone.batches).toBeGreaterThanOrEqual(8)
    // fewer XFs than a batch holds: at most one more batch, whatever their codes' length
    expect(run.batches - alone.batches).toBeLessThanOrEqual(1)
    expect(run.maxPerTurn).toBeLessThanOrEqual(2)
  })

  it("an SST, SUPBOOK, EXTERNSHEET and NAME each gathered across batches go on to their strings, sheet names or entries", async () => {
    // each record split in two, with more empty CONTINUEs than a batch holds between the parts
    const empties = Array.from({ length: BATCH_RECORDS + 1 }, () => X.record(CONTINUE, []))
    const split = (whole: Uint8Array, cut: number) => {
      const data = Array.from(whole)
      return [X.record(whole[0] | (whole[1] << 8), data.slice(4, 4 + cut)), ...empties, X.record(CONTINUE, data.slice(4 + cut))]
    }
    const sst = X.record(SST, [...X.u32(2), ...X.u32(2), ...X.xlString("first"), ...X.xlString("second")])
    const external = externalBook("\u0001far.xls", ["Away", "There"])
    const externSheet = xtis([[0, 0, 0], [1, 1, 1]])
    const name = X.name("Far", ref3d(0x3A, 1, 0, 0))
    const run = await turns(
      [
        ...split(sst, 8 + X.xlString("first").length),
        selfBook(1),
        ...split(external, 2 + X.xlString("\u0001far.xls").length),
        ...split(externSheet, 2 + 6),
        ...split(name, name.length - 4 - 3),
        X.name("Near", ref3d(0x3A, 0, 0, 0))
      ],
      [X.labelSst(0, 0, 0, 0), X.labelSst(1, 0, 0, 1)]
    )
    expect(run.batches).toBeGreaterThanOrEqual(4)
    expect(await texts(run.value)).toEqual(["first", "second"])
    expect(formulas(run.value)).toEqual({ Far: "[1]There!$A$1", Near: "S!$A$1" })
  })

  it("a long walk can be interrupted between batches, and reads nothing after it", async () => {
    const records = 32 * BATCH_RECORDS
    const bytes = X.workbookStream({ globals: Array.from({ length: records }, () => X.xf(14)), sheets: [{ name: "S", records: [] }] })
    const batches = counter("batches")
    const exit = await Effect.runPromise(Effect.gen(function*() {
      const fiber = yield* Effect.forkChild(metered(batches, Xls.read(bytes)))
      // progress: i up to 4; the walk runs about one batch per turn meanwhile
      for (let i = 0; i < 4; i++) yield* Effect.promise(() => new Promise((resolve) => setImmediate(resolve)))
      return yield* Fiber.interrupt(fiber).pipe(Effect.andThen(Fiber.await(fiber)))
    }))
    expect(Exit.hasInterrupts(exit)).toBe(true)
    const at = batches.total()
    expect(at).toBeGreaterThanOrEqual(2)
    expect(at).toBeLessThan(records / BATCH_RECORDS)
    await new Promise((resolve) => setTimeout(resolve, 50))
    expect(batches.total()).toBe(at)
  })

  it("many defined names are read and resolved with yields", async () => {
    const records = 8 * BATCH_RECORDS
    const run = await turns([X.externSheet([0]), ...Array.from({ length: records }, (_, k) => X.name(`N${k}`, X.ref3d(0, k % 65536, 0)))])
    expect(run.value.definedNames).toHaveLength(records)
    expect(run.value.definedNames[5]).toEqual({ name: "N5", formula: "S!$A$6", hidden: false })
    // a batch reads BATCH_RECORDS NAMEs, and another one resolves their formulas
    expect(run.batches).toBeGreaterThanOrEqual(2 * (records / BATCH_RECORDS))
    expect(run.yields).toBeGreaterThanOrEqual(records / BATCH_RECORDS)
    expect(run.maxPerTurn).toBeLessThanOrEqual(2)
  })
})

describe("xls globals: shared strings", () => {
  it("of two SST records, the last one wins (the first one's strings are dropped)", async () => {
    const stream = X.workbookStream({ globals: [X.sst(["a", "b"]), X.sst(["c"])], sheets: [{ name: "S", records: [] }] })
    const limits = SpreadsheetLimits.defaults
    const globals = await Effect.runPromise(readGlobals(stream, limits))
    expect(globals.sst?.count).toBe(1)
    expect(await Effect.runPromise(decodeSst(stream, globals.sst!, limits))).toEqual(["c"])
  })
})

describe("xls globals: shared strings are checked at open and decoded with the first rows", () => {
  const SST = 0x00FC
  /** An SST of `strings`, 1 000 strings per CONTINUE. */
  const sstOf = (strings: ReadonlyArray<string>) => [
    X.record(SST, [...X.u32(strings.length), ...X.u32(strings.length)]),
    ...Array.from({ length: Math.ceil(strings.length / 1000) }, (_, c) => X.record(CONTINUE, strings.slice(1000 * c, 1000 * c + 1000).flatMap(X.xlString)))
  ]
  const list = Array.from({ length: 24_000 }, (_, k) => `s${String(k).padStart(5, "0")}`)
  /** Sheets: A refers to the first string, B to the last, C has no shared-string cell. */
  const bytes = X.workbookStream({
    globals: sstOf(list),
    sheets: [
      { name: "A", records: [X.labelSst(0, 0, 0, 0)] },
      { name: "B", records: [X.labelSst(0, 0, 0, list.length - 1)] },
      { name: "C", records: [X.number(0, 0, 0, 7)] }
    ]
  })
  const rowsOf = (wb: Workbook.Workbook, sheet: number) =>
    Effect.map(Stream.runCollect(Workbook.rows(wb, sheet)), (rows) => Array.from(rows).flatMap((r) => r.cells.map((c) => Cell.value(c))))
  /** Runs `effect` and the globals batches it took. */
  const batchesOf = async <A>(effect: Effect.Effect<A, unknown>) => {
    const batches = counter("batches")
    const value = await Effect.runPromise(metered(batches, effect))
    return { value, batches: batches.total() }
  }

  it("a string over maxStringLength at the end of a large SST fails the open, not the first rows", async () => {
    const long = [...list.slice(0, 2999), "x".repeat(20)]
    const book = { globals: sstOf(long), sheets: [{ name: "S", records: [X.number(0, 0, 0, 1)] }] }
    expect(failureOf(await run(X.xls(book), { maxStringLength: 19 }))).toMatchObject({ _tag: "LimitExceeded", limit: "maxStringLength", max: 19, actual: 20 })
    expect(await texts(await read(book, { maxStringLength: 20 }))).toEqual([1])
  })

  it("an SST cut in the middle of a 16-bit character keeps the strings before it, and no string after it", async () => {
    // "two" then a 16-bit string of 2 characters whose first one ends the SST record half-way;
    // the CONTINUE after it holds a whole string that is never read
    const sst = X.record(SST, [...X.u32(4), ...X.u32(4), ...X.xlString("one"), ...X.xlString("two"), ...X.u16(2), 0x01, 0x41])
    const after = X.record(CONTINUE, [0x01, 0x00, 0x42, 0x00, ...X.xlString("four")])
    const cells = (index: number) => [{ name: "S", records: [X.labelSst(0, 0, 0, 0), X.labelSst(0, 1, 0, index)] }]
    expect(await texts(await read({ globals: [sst, after], sheets: cells(1) }))).toEqual(["one", "two"])
    const wb = await read({ globals: [sst, after], sheets: cells(2) })
    const exit = await Effect.runPromise(Effect.exit(Stream.runCollect(Workbook.rows(wb, 0))))
    expect(failureOf(exit)).toMatchObject({ _tag: "MalformedFile", reason: "shared string 2 doesn't exist" })
  })

  it("are decoded once: on the first rows read of a sheet with shared-string cells, not by details or other sheets", async () => {
    const opened = await batchesOf(Xls.read(bytes))
    const wb = opened.value
    // the open walks the whole SST
    expect(opened.batches).toBeGreaterThanOrEqual(list.length / BATCH_RECORDS)
    expect((await batchesOf(Effect.all([0, 1, 2].map((k) => Workbook.sheetDetails(wb, k))))).batches).toBe(0)
    expect(await batchesOf(rowsOf(wb, 2))).toEqual({ value: [7], batches: 0 })
    const first = await batchesOf(rowsOf(wb, 0))
    expect(first.value).toEqual(["s00000"])
    expect(first.batches).toBeGreaterThanOrEqual(list.length / BATCH_RECORDS)
    expect(await batchesOf(rowsOf(wb, 1))).toEqual({ value: ["s23999"], batches: 0 })
    expect(await batchesOf(rowsOf(wb, 0))).toEqual({ value: ["s00000"], batches: 0 })
  })

  it("decode only the strings the open checked: an SST holding far more than it declares decodes the declared ones", async () => {
    // the SST's head says 1 string; its CONTINUEs hold all of `list`
    const continues = sstOf(list).slice(1)
    const one = X.record(SST, [...X.u32(1), ...X.u32(1)])
    const stream = X.workbookStream({ globals: [one, ...continues], sheets: [{ name: "S", records: [X.labelSst(0, 0, 0, 0)] }] })
    // deferred, however small it is
    const globals = await Effect.runPromise(readGlobals(stream, SpreadsheetLimits.defaults, 0))
    expect(globals.sst?.decoded).toBeUndefined()
    expect(await Effect.runPromise(decodeSst(stream, globals.sst!, SpreadsheetLimits.defaults))).toEqual(["s00000"])
    expect(await texts(await Effect.runPromise(Xls.read(stream)))).toEqual(["s00000"])
  })

  it("decodes strings in one run and strings over CONTINUEs alike: width switches, runs, phonetic data, empty ones", async () => {
    const ascii = (t: string) => Array.from(t, (c) => c.charCodeAt(0))
    const globals = [
      // "ab", then "cdef" whose last 2 characters go on, 16-bit, in the CONTINUE
      X.record(SST, [...X.u32(8), ...X.u32(8), ...X.xlString("ab"), ...X.u16(4), 0x00, ...ascii("cd")]),
      X.record(CONTINUE, [
        0x01, ...X.u16(0x65), ...X.u16(0x66),
        ...X.xlString("\u00E9\u20AC"), // 16-bit
        ...X.u16(2), 0x08, ...X.u16(1), ...ascii("gh"), 0, 0, 0, 0, // one rich-text run
        ...X.u16(1), 0x04, ...X.u32(3), ...ascii("i"), 7, 7, 7, // 3 bytes of phonetic data
        ...X.u16(0), 0x00 // empty
      ]),
      // a string whose header starts a CONTINUE, then one whose header ends it
      X.record(CONTINUE, [...X.xlString("jk"), ...X.u16(2), 0x00]),
      X.record(CONTINUE, [0x00, ...ascii("lm")])
    ]
    const wb = await read({ globals, sheets: [{ name: "S", records: Array.from({ length: 8 }, (_, k) => X.labelSst(0, k, 0, k)) }] })
    expect(await texts(wb)).toEqual(["ab", "cdef", "\u00E9\u20AC", "gh", "i", "", "jk", "lm"])
  })

  it("a shared-string index one past the last string fails where the index pass reads it: rows after it in the stream don't go out", async () => {
    // row 1's cell comes first in the stream, and refers to string 2 of 2
    const wb = await read({ globals: [X.sst(["a", "b"])], sheets: [{ name: "S", records: [X.labelSst(1, 0, 0, 2), X.labelSst(0, 0, 0, 1)] }] })
    const rows: Array<number> = []
    const exit = await Effect.runPromise(Effect.exit(Stream.runForEach(Workbook.rows(wb, 0), (row) => Effect.sync(() => void rows.push(row.index)))))
    expect(failureOf(exit)).toMatchObject({ _tag: "MalformedFile", reason: "shared string 2 doesn't exist" })
    expect(rows).toEqual([])
  })

  it("a small SST is decoded at open, as it is checked: no rows read decodes it again", async () => {
    const small = X.workbookStream({
      globals: [X.sst(["a", "b", "c"])],
      sheets: [{ name: "A", records: [X.labelSst(0, 0, 0, 0)] }, { name: "B", records: [X.labelSst(0, 0, 0, 2)] }]
    })
    const globals = await Effect.runPromise(readGlobals(small, SpreadsheetLimits.defaults))
    expect(globals.sst?.decoded).toEqual(["a", "b", "c"])
    const wb = (await batchesOf(Xls.read(small))).value
    expect(await batchesOf(rowsOf(wb, 1))).toEqual({ value: ["c"], batches: 0 })
    expect(await batchesOf(rowsOf(wb, 0))).toEqual({ value: ["a"], batches: 0 })
    // the large one of these tests is not
    expect((await Effect.runPromise(readGlobals(bytes, SpreadsheetLimits.defaults))).sst?.decoded).toBeUndefined()
  })

  it("the decode yields to the event loop as the open's walk does", async () => {
    const wb = await Effect.runPromise(Xls.read(bytes))
    const batches = counter("batches")
    const decoded = await countYields(() => Effect.runPromise(metered(batches, rowsOf(wb, 1))), batches.total)
    expect(decoded.value).toEqual(["s23999"])
    expect(decoded.yields).toBeGreaterThanOrEqual(list.length / BATCH_RECORDS / 2)
    expect(decoded.maxPerTurn).toBeLessThanOrEqual(2)
  })

  /** The globals batches of the first rows read of sheet 0, and the most of them between two event-loop turns. */
  const decodeTurns = async (globals: ReadonlyArray<Uint8Array>, records: ReadonlyArray<Uint8Array>) => {
    const wb = await Effect.runPromise(Xls.read(X.workbookStream({ globals, sheets: [{ name: "S", records }] })))
    const batches = counter("batches")
    const run = await countYields(() => Effect.runPromise(metered(batches, rowsOf(wb, 0))), batches.total)
    return { ...run, batches: batches.total() }
  }

  it("empty strings are checked at open, a step each, and decoded at 64 to a step, yielding", async () => {
    // 2^20 empty strings: 3 bytes each (no characters), 2 666 to a CONTINUE, headers crossing them too
    const count = 4 * 64 * BATCH_RECORDS
    const data = new Array<number>(3 * count).fill(0)
    const records = [X.record(SST, [...X.u32(count), ...X.u32(count)])]
    // progress: at up to data.length, 7 999 bytes a CONTINUE
    for (let at = 0; at < data.length; at += 7999) records.push(X.record(CONTINUE, data.slice(at, at + 7999)))
    const stream = X.workbookStream({ globals: records, sheets: [{ name: "S", records: [X.labelSst(0, 0, 0, count - 1), X.labelSst(1, 0, 0, 0)] }] })
    const opened = await batchesOf(Xls.read(stream))
    expect(opened.batches).toBeGreaterThanOrEqual(count / BATCH_RECORDS)
    const batches = counter("batches")
    const decoded = await countYields(() => Effect.runPromise(metered(batches, rowsOf(opened.value, 0))), batches.total)
    expect(decoded.value).toEqual(["", ""])
    // count / 64 steps, BATCH_RECORDS to a batch
    expect(batches.total()).toBeGreaterThanOrEqual(4)
    expect(batches.total()).toBeLessThanOrEqual(6)
    expect(decoded.maxPerTurn).toBeLessThanOrEqual(2)
    // a reference one past the last empty string still fails
    const wb = await Effect.runPromise(Xls.read(X.workbookStream({ globals: records, sheets: [{ name: "S", records: [X.labelSst(0, 0, 0, count)] }] })))
    const exit = await Effect.runPromise(Effect.exit(Stream.runCollect(Workbook.rows(wb, 0))))
    expect(failureOf(exit)).toMatchObject({ _tag: "MalformedFile", reason: `shared string ${count} doesn't exist` })
  })

  it("empty strings among others keep their places: around strings over CONTINUEs, at a CONTINUE's start and end", async () => {
    const ascii = (t: string) => Array.from(t, (c) => c.charCodeAt(0))
    const empty = [...X.u16(0), 0x00]
    const strings = 11
    const records = [
      // "", "ab", "" (its header ends the SST record)
      X.record(SST, [...X.u32(strings), ...X.u32(strings), ...empty, ...X.xlString("ab"), ...empty]),
      // "", then "cdef" going on 16-bit in the next CONTINUE, its header split
      X.record(CONTINUE, [...empty, ...X.u16(4), 0x00, ...ascii("cd")]),
      // ..."ef", "", then an empty string whose header goes on in the next CONTINUE
      X.record(CONTINUE, [0x01, ...X.u16(0x65), ...X.u16(0x66), ...empty, 0x00]),
      // the rest of that empty string's header, an empty 16-bit one with a run, "g", ""
      X.record(CONTINUE, [0x00, 0x00, ...X.u16(0), 0x09, ...X.u16(1), 1, 2, 3, 4, ...X.xlString("g"), ...empty]),
      X.record(CONTINUE, [...empty])
    ]
    const wb = await read({ globals: records, sheets: [{ name: "S", records: Array.from({ length: strings }, (_, k) => X.labelSst(0, k, 0, k)) }] })
    expect(await texts(wb)).toEqual(["", "ab", "", "", "cdef", "", "", "", "g", "", ""])
  })

  it("decoding long strings over CONTINUEs counts their bytes towards a batch", async () => {
    // 8 000-character strings, each begun in one CONTINUE and ended in the next: none is one run
    const count = Math.ceil((4 * BATCH_BYTES) / 8000)
    const text = (k: number) => String(k).padStart(8000, "x")
    const records = [X.record(SST, [...X.u32(count), ...X.u32(count), ...X.u16(8000), 0, ...Array.from(text(0).slice(0, 4000), (c) => c.charCodeAt(0))])]
    // progress: k up to count
    for (let k = 0; k < count; k++) {
      const rest = Array.from(text(k).slice(4000), (c) => c.charCodeAt(0))
      const next = k + 1 < count ? [...X.u16(8000), 0, ...Array.from(text(k + 1).slice(0, 4000), (c) => c.charCodeAt(0))] : []
      records.push(X.record(CONTINUE, [0, ...rest]), ...(next.length > 0 ? [X.record(CONTINUE, next)] : []))
    }
    const run = await decodeTurns(records, [X.labelSst(0, 0, 0, count - 1)])
    expect(run.value).toEqual([text(count - 1)])
    expect(run.batches).toBeGreaterThanOrEqual(4)
    expect(run.maxPerTurn).toBeLessThanOrEqual(2)
  })

  it("a rows read interrupted while it decodes them leaves the next read whole", async () => {
    const full = (await batchesOf(Effect.flatMap(Xls.read(bytes), (wb) => rowsOf(wb, 1)))).batches
    const wb = await Effect.runPromise(Xls.read(bytes))
    const done = await Effect.runPromise(Effect.gen(function*() {
      const midway = Deferred.makeUnsafe<void>()
      const batches = counter("batches")
      // the first yield after the decode started
      const meter = { ...batches, turn: () => {
        batches.turn()
        if (batches.total() > 0) Deferred.doneUnsafe(midway, Effect.void)
      } }
      const fiber = yield* Effect.forkChild(metered(meter, rowsOf(wb, 1)))
      yield* Deferred.await(midway)
      yield* Fiber.interrupt(fiber)
      return batches.total()
    }))
    expect(done).toBeGreaterThan(0)
    expect(done).toBeLessThan(full)
    expect(await batchesOf(rowsOf(wb, 1))).toMatchObject({ value: ["s23999"] })
    expect(await batchesOf(rowsOf(wb, 0))).toEqual({ value: ["s00000"], batches: 0 })
  })
})

describe("xls globals: 16-bit text", () => {
  it("a shared string's surrogate pair split by a CONTINUE is the one character", async () => {
    const data = [...X.u32(1), ...X.u32(1), ...X.xlString("a\u{1F600}b")]
    // SST header 8 bytes, string header 3, "a" and the lead 4: the CONTINUE starts with the trail
    const cut = 8 + 3 + 4
    const wb = await read({
      globals: [X.record(0x00FC, data.slice(0, cut)), X.record(CONTINUE, [0x01, ...data.slice(cut)])],
      sheets: [{ name: "S", records: [X.labelSst(0, 0, 0, 0)] }]
    })
    expect(await texts(wb)).toEqual(["a\u{1F600}b"])
  })

  it("a leading U+FEFF is kept in shared strings, LABEL cells and sheet names", async () => {
    const wb = await read({
      globals: [X.sst(["\uFEFFshared"])],
      sheets: [{ name: "\uFEFFSheet", records: [X.labelSst(0, 0, 0, 0), X.label(0, 1, 0, "\uFEFFlabel")] }]
    })
    expect(wb.sheets[0]!.name).toBe("\uFEFFSheet")
    expect(await texts(wb)).toEqual(["\uFEFFshared", "\uFEFFlabel"])
  })
})

describe("xls globals: VB module BOUNDSHEETs", () => {
  const module = (k: number) => ({ name: `Module${k}`, dt: 6, kind: 0x0006, records: [] })
  const sheet = (k: number) => ({ name: `Sheet${k}`, records: [] })

  it("count against their own maxSheets bound (each may start a substream to check), apart from the sheets", async () => {
    const wb = await read({ sheets: [sheet(1), module(1), sheet(2), module(2)] }, { maxSheets: 2 })
    expect(wb.sheets.map((s) => s.name)).toEqual(["Sheet1", "Sheet2"])
    expect(await errorOf({ sheets: [sheet(1), module(1), module(2), module(3)] }, { maxSheets: 2 })).toMatchObject({
      _tag: "LimitExceeded",
      limit: "maxSheets",
      max: 2,
      actual: 3
    })
  })
})

describe("xls globals: number formats of cell styles", () => {
  it("are worked out once per format id, not once per XF (a long code isn't rescanned for each of many XFs)", async () => {
    const stream = X.workbookStream({
      globals: [X.format(164, `${"0".repeat(4000)};yyyy-mm-dd`), ...Array.from({ length: 1000 }, (_, k) => X.xf(k % 2 === 0 ? 164 : 14))],
      sheets: [{ name: "S", records: [] }]
    })
    const globals = await Effect.runPromise(readGlobals(stream, SpreadsheetLimits.defaults))
    expect(globals.styles.count).toBe(1000)
    expect(globals.styles.format(0)).toMatchObject({ date: true })
    expect(new Set(Array.from({ length: 1000 }, (_, k) => globals.styles.format(k))).size).toBe(2)
  })
})
