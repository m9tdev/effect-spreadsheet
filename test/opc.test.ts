import { Deferred, Effect, Exit, Fiber, Stream } from "effect"
import * as Result from "effect/Result"
import { describe, expect, it } from "vitest"
import { SLICE_BYTES } from "../src/internal/bytes.ts"
import { packageRels, partRels, resolveName } from "../src/internal/opc.ts"
import { open } from "../src/internal/zip/archive.ts"
import * as SpreadsheetLimits from "../src/SpreadsheetLimits.ts"
import * as Workbook from "../src/Workbook.ts"
import * as Xlsb from "../src/xlsb/index.ts"
import * as Xlsx from "../src/xlsx/index.ts"
import { relsXml, type TestPackage, type TestRel, worksheet, xlsbPackage, xlsxPackage } from "./helpers/opc.ts"
import { counter, counters, metered } from "./helpers/meter.ts"
import { failureOf, toAoa } from "./helpers/run.ts"
import * as B from "./helpers/xlsb.ts"
import { xlsb } from "./helpers/xlsb.ts"
import { xlsx } from "./helpers/xlsx.ts"
import { buildZip } from "./helpers/zip.ts"

const limits = SpreadsheetLimits.defaults

const openArchive = async (entries: ReadonlyArray<{ name: string; data: Uint8Array }>) => {
  const archive = Result.getOrThrow(open(await buildZip(entries), limits))
  return archive
}

describe("opc: resolving relationship targets", () => {
  it("resolves like OPC part names", () => {
    const xl = ["xl"]
    expect(resolveName(xl, "worksheets/sheet1.xml")).toBe("xl/worksheets/sheet1.xml")
    expect(resolveName(xl, "/xl/worksheets/sheet1.xml")).toBe("xl/worksheets/sheet1.xml")
    expect(resolveName(xl, "../docProps/app.xml")).toBe("docProps/app.xml")
    expect(resolveName(xl, "./a%20b.xml")).toBe("xl/a b.xml")
    expect(resolveName(xl, "a//./b.xml")).toBe("xl/a/b.xml")
    // a backslash is an ordinary character in a part name
    expect(resolveName(xl, "worksheets\\sheet1.xml")).toBe("xl/worksheets\\sheet1.xml")
    expect(resolveName([], "xl/workbook.xml")).toBe("xl/workbook.xml")
    expect(resolveName([], "/xl/workbook.xml")).toBe("xl/workbook.xml")
  })

  it("says why a target names no part", () => {
    expect(resolveName(["xl"], "../../escape.xml")).toEqual({ _tag: "Invalid", reason: `"../../escape.xml" climbs above the package root` })
    expect(resolveName([], "../workbook.xml")).toEqual({ _tag: "Invalid", reason: `"../workbook.xml" climbs above the package root` })
    expect(resolveName(["xl"], "%E0%A4%A.xml")).toEqual({ _tag: "Invalid", reason: `"%E0%A4%A.xml" has a bad %-escape` })
    expect(resolveName(["xl"], "a%zz.xml")).toEqual({ _tag: "Invalid", reason: `"a%zz.xml" has a bad %-escape` })
    expect(resolveName(["xl"], "..")).toEqual({ _tag: "Invalid", reason: `".." names no part` })
    expect(resolveName([], "")).toEqual({ _tag: "Invalid", reason: `"" names no part` })
  })
})

describe("opc: package and part relationships", () => {
  const rels: ReadonlyArray<TestRel> = [
    { id: "rPart", kind: "worksheet", target: "worksheets/sheet1.xml" },
    { id: "rMissing", kind: "worksheet", target: "worksheets/nope.xml" },
    { id: "rExternal", kind: "worksheet", target: "worksheets/sheet1.xml", external: true },
    { id: "rClimb", kind: "worksheet", target: "../../x.xml" },
    { id: "rEscape", kind: "worksheet", target: "%E0%A4%A.xml" },
    { id: "rAbsolute", kind: "worksheet", target: "/XL/Worksheets/Sheet1.xml" }
  ]
  const entries = [
    { name: "xl/workbook.xml", data: new Uint8Array() },
    { name: "xl/_rels/workbook.xml.rels", data: relsXml(rels) },
    { name: "xl/worksheets/sheet1.xml", data: new Uint8Array() }
  ]

  it("gives each target its case", async () => {
    const archive = await openArchive(entries)
    const sheet1 = archive.find("xl/worksheets/sheet1.xml")!
    const r = await Effect.runPromise(partRels(archive, archive.find("xl/workbook.xml")!, limits))
    expect(r.byId("rPart")).toEqual({ id: "rPart", kind: "worksheet", target: { _tag: "Part", entry: sheet1 } })
    const part = r.byId("rPart")!.target
    expect(part._tag === "Part" && part.entry === sheet1).toBe(true)
    expect(r.byId("rMissing")!.target).toEqual({ _tag: "Missing", name: "xl/worksheets/nope.xml" })
    expect(r.byId("rExternal")!.target).toEqual({ _tag: "External" })
    expect(r.byId("rClimb")!.target).toEqual({ _tag: "Invalid", reason: `"../../x.xml" climbs above the package root` })
    expect(r.byId("rEscape")!.target).toEqual({ _tag: "Invalid", reason: `"%E0%A4%A.xml" has a bad %-escape` })
    // absolute, and matched case-insensitively: the same entry
    expect(r.byId("rAbsolute")!.target).toEqual({ _tag: "Part", entry: sheet1 })
    expect(r.byId("nope")).toBeUndefined()
  })

  it("byId takes the last of a repeated id; part(kind) the first relationship that names a part", async () => {
    const archive = await openArchive([
      { name: "xl/workbook.xml", data: new Uint8Array() },
      {
        name: "xl/_rels/workbook.xml.rels",
        data: relsXml([
          { id: "r1", kind: "styles", target: "styles.xml", external: true },
          { id: "r1", kind: "styles", target: "../../x.xml" },
          { id: "r1", kind: "styles", target: "missing.xml" },
          { id: "r2", kind: "styles", target: "styles.xml" },
          { id: "r3", kind: "sharedStrings", target: "strings.xml" }
        ])
      },
      { name: "xl/styles.xml", data: new Uint8Array() },
      { name: "xl/strings.xml", data: new Uint8Array() }
    ])
    const r = await Effect.runPromise(partRels(archive, archive.find("xl/workbook.xml")!, limits))
    expect(r.byId("r1")!.target).toEqual({ _tag: "Missing", name: "xl/missing.xml" })
    // external and invalid targets are passed over; a missing one is not, so no styles part
    expect(r.named("styles")).toEqual({ _tag: "Missing", name: "xl/missing.xml" })
    expect(r.part("styles")).toBeUndefined()
    expect(r.part("sharedStrings")).toBe(archive.find("xl/strings.xml"))
    expect(r.named("worksheet")).toBeUndefined()
  })

  it("resolves package relationships from the root; no rels part means no relationships", async () => {
    const archive = await openArchive([
      { name: "_rels/.rels", data: relsXml([{ id: "r", kind: "officeDocument", target: "xl/workbook.xml" }]) },
      { name: "xl/workbook.xml", data: new Uint8Array() }
    ])
    const r = await Effect.runPromise(packageRels(archive, limits))
    expect(r.part("officeDocument")).toBe(archive.find("xl/workbook.xml"))
    const none = await Effect.runPromise(partRels(archive, archive.find("xl/workbook.xml")!, limits))
    expect([none.byId("r"), none.named("worksheet"), none.part("worksheet")]).toEqual([undefined, undefined, undefined])
  })
})

/** Opens the package and reads every sheet; per sheet, its rows' first value or its error reason. */
const readAll = async (format: "xlsx" | "xlsb", p: TestPackage) => {
  const bytes = await (format === "xlsx" ? xlsxPackage(p) : xlsbPackage(p))
  const read = format === "xlsx" ? Xlsx.read : Xlsb.read
  return Effect.runPromise(Effect.exit(Effect.gen(function*() {
    const wb = yield* read(bytes)
    const out: Array<unknown> = []
    for (const sheet of wb.sheets) {
      const rows = yield* Effect.exit(Stream.runCollect(Workbook.rows(wb, sheet.index)))
      out.push(rows._tag === "Success" ? Array.from(rows.value).map((r) => r.cells.length) : (failureOf(rows) as { reason: string }).reason)
    }
    return out
  })))
}

describe.each(["xlsx", "xlsb"] as const)("%s: relationship targets of sheets", (format) => {
  const workbookPath = format === "xlsx" ? "xl/workbook.xml" : "xl/workbook.bin"
  const ext = format === "xlsx" ? "xml" : "bin"
  const office: ReadonlyArray<TestRel> = [{ id: "rId1", kind: "officeDocument", target: workbookPath }]
  const sheetPart = { name: `xl/worksheets/sheet1.${ext}`, data: worksheet(format, 1) }

  it("fails a sheet's read with what is wrong with its target", async () => {
    const targets: ReadonlyArray<TestRel> = [
      { id: "a", kind: "worksheet", target: `worksheets/sheet1.${ext}` },
      { id: "b", kind: "worksheet", target: `worksheets/missing.${ext}` },
      { id: "c", kind: "worksheet", target: "https://example.com/sheet", external: true },
      { id: "d", kind: "worksheet", target: `../../sheet.${ext}` },
      { id: "e", kind: "worksheet", target: `worksheets/%E0%A4%A.${ext}` },
      { id: "f", kind: "chartsheet", target: "https://example.com/chart", external: true },
      { id: "g", kind: "chartsheet", target: "chartsheets/sheet1.xml" }
    ]
    const sheets = [...targets.map((t) => ({ name: t.id, relationshipId: t.id })), { name: "h", relationshipId: "rNone" }]
    const exit = await readAll(format, { sheets, workbookPath, packageRels: office, workbookRels: targets, parts: [sheetPart] })
    expect(exit).toMatchObject({
      _tag: "Success",
      value: [
        [1],
        `sheet part xl/worksheets/missing.${ext} is missing`,
        `sheet "c" has an external target`,
        `sheet "d" has a bad target: "../../sheet.${ext}" climbs above the package root`,
        `sheet "e" has a bad target: "worksheets/%E0%A4%A.${ext}" has a bad %-escape`,
        // a target's error comes before the sheet kind is looked at
        `sheet "f" has an external target`,
        [],
        `sheet "h" has no part`
      ]
    })
    // each of these errors names the workbook part, whose relationships lead nowhere
    const wb = await Effect.runPromise((format === "xlsx" ? Xlsx.read : Xlsb.read)(
      await (format === "xlsx" ? xlsxPackage : xlsbPackage)({ sheets, workbookPath, packageRels: office, workbookRels: targets, parts: [sheetPart] })
    ))
    for (const name of ["b", "c", "d", "e", "f", "h"]) {
      const rows = failureOf(await Effect.runPromiseExit(Stream.runCollect(Workbook.rows(wb, name))))
      const details = failureOf(await Effect.runPromiseExit(Workbook.sheetDetails(wb, name)))
      expect(rows).toMatchObject({ _tag: "MalformedFile", format, part: workbookPath })
      expect(details).toMatchObject({ _tag: "MalformedFile", format, part: workbookPath })
    }
  })

  it("finds the workbook part through the package relationships, or at its usual name", async () => {
    const sheets = [{ name: "S", relationshipId: "a" }]
    const workbookRels: ReadonlyArray<TestRel> = [{ id: "a", kind: "worksheet", target: `worksheets/sheet1.${ext}` }]
    const parts = [sheetPart]
    // external and invalid officeDocument targets are passed over: the usual name is used
    const passedOver: ReadonlyArray<TestRel> = [
      { id: "x", kind: "officeDocument", target: "https://example.com/book", external: true },
      { id: "y", kind: "officeDocument", target: "../book" }
    ]
    expect(await readAll(format, { sheets, workbookPath, packageRels: passedOver, workbookRels, parts })).toMatchObject({ _tag: "Success", value: [[1]] })
    expect(await readAll(format, { sheets, workbookPath, workbookRels, parts })).toMatchObject({ _tag: "Success", value: [[1]] })
    // a missing one fails at open, with its name
    const missing = await readAll(format, { sheets, workbookPath, packageRels: [{ id: "z", kind: "officeDocument", target: "/book/main.part" }], workbookRels, parts })
    expect(failureOf(missing)).toMatchObject({ _tag: "MalformedFile", reason: "workbook part book/main.part is missing" })
    // elsewhere, with sheet targets relative to it
    const moved = `book/inner/workbook.${ext}`
    const movedRels: ReadonlyArray<TestRel> = [{ id: "a", kind: "worksheet", target: `../../xl/worksheets/sheet1.${ext}` }]
    expect(await readAll(format, { sheets, workbookPath: moved, packageRels: [{ id: "r", kind: "officeDocument", target: moved }], workbookRels: movedRels, parts }))
      .toMatchObject({ _tag: "Success", value: [[1]] })
  })

  it("sheets that share a part each read it, present or missing", async () => {
    const twoSheets = [{ name: "A", relationshipId: "a" }, { name: "B", relationshipId: "b" }]
    const present: ReadonlyArray<TestRel> = [
      { id: "a", kind: "worksheet", target: `worksheets/sheet1.${ext}` },
      { id: "b", kind: "worksheet", target: `/XL/worksheets/SHEET1.${ext}` }
    ]
    const shared = await readAll(format, { sheets: twoSheets, workbookPath, packageRels: office, workbookRels: present, parts: [sheetPart] })
    expect(shared).toMatchObject({ _tag: "Success", value: [[1], [1]] })
    const missing: ReadonlyArray<TestRel> = [
      { id: "a", kind: "worksheet", target: "worksheets/gone.bin" },
      { id: "b", kind: "worksheet", target: "WORKSHEETS/GONE.BIN" }
    ]
    const sharedMissing = await readAll(format, { sheets: twoSheets, workbookPath, packageRels: office, workbookRels: missing })
    expect(sharedMissing).toMatchObject({ _tag: "Success", value: ["sheet part xl/worksheets/gone.bin is missing", "sheet part xl/WORKSHEETS/GONE.BIN is missing"] })
    // external and invalid targets own nothing
    const bad: ReadonlyArray<TestRel> = [
      { id: "a", kind: "worksheet", target: "same", external: true },
      { id: "b", kind: "worksheet", target: "same", external: true }
    ]
    expect(await readAll(format, { sheets: twoSheets, workbookPath, packageRels: office, workbookRels: bad }))
      .toMatchObject({ _tag: "Success", value: [`sheet "A" has an external target`, `sheet "B" has an external target`] })
  })
})

describe("xlsb: external books by relationship target", () => {
  it("reads only an external book whose link part is present; the others give #REF!", async () => {
    const B = await import("./helpers/xlsb.ts")
    const link = B.concat([B.record(0x168, [...B.u16(0), ...B.wide("rId1"), ...B.u32(0xFFFFFFFF)]), B.supTabs(["Rates"])])
    const books = ["x1", "x2", "x3", "x4", "x5"]
    const globals = [
      B.supSelf(),
      ...books.map((id) => B.supBookSrc(id)),
      B.externSheet(books.map((_, k) => [k + 1, 0, 0] as const)),
      ...books.map((_, k) => B.name(`N${k}`, B.ref3d(k, 0, 0)))
    ]
    const workbookRels: ReadonlyArray<TestRel> = [
      { id: "a", kind: "worksheet", target: "worksheets/sheet1.bin" },
      { id: "x1", kind: "externalLink", target: "externalLinks/externalLink1.bin" },
      { id: "x2", kind: "externalLink", target: "externalLinks/missing.bin" },
      { id: "x3", kind: "externalLink", target: "externalLinks/externalLink1.bin", external: true },
      { id: "x4", kind: "externalLink", target: "../../externalLink1.bin" },
      // the same part as x1, by another spelling: read once, used by both
      { id: "x5", kind: "externalLink", target: "/XL/externalLinks/externalLink1.bin" }
    ]
    const bytes = await xlsbPackage({
      sheets: [{ name: "S", relationshipId: "a" }],
      workbookPath: "xl/workbook.bin",
      packageRels: [{ id: "r", kind: "officeDocument", target: "xl/workbook.bin" }],
      workbookRels,
      parts: [{ name: "xl/worksheets/sheet1.bin", data: worksheet("xlsb", 1) }, { name: "xl/externalLinks/externalLink1.bin", data: link }],
      globals
    })
    const wb = await Effect.runPromise(Xlsb.read(bytes))
    expect(wb.definedNames.map((n) => n.formula)).toEqual(["[1]Rates!$A$1", "#REF!$A$1", "#REF!$A$1", "#REF!$A$1", "[5]Rates!$A$1"])
  })

  it("an external book reads its link part as its own reader: a part the open already read is charged again", async () => {
    const B = await import("./helpers/xlsb.ts")
    // the book's link part is the workbook part itself, padded with 100 KB of a record no reader keeps
    const padding = 100_000
    const globals = [B.supSelf(), B.supBookSrc("x1"), B.externSheet([[1, 0, 0]]), B.name("N", B.ref3d(0, 0, 0)), B.record(0x16B, new Uint8Array(padding))]
    const book = await xlsbPackage({
      sheets: [{ name: "S", relationshipId: "a" }],
      workbookPath: "xl/workbook.bin",
      packageRels: [{ id: "r", kind: "officeDocument", target: "xl/workbook.bin" }],
      workbookRels: [{ id: "a", kind: "worksheet", target: "worksheets/sheet1.bin" }, { id: "x1", kind: "externalLink", target: "workbook.bin" }],
      parts: [{ name: "xl/worksheets/sheet1.bin", data: worksheet("xlsb", 1) }],
      globals
    })
    const read = (max: number) => Effect.runPromiseExit(Xlsb.read(book, { limits: { maxDecompressedBytes: max } }))
    // room for the workbook part twice: it opens, and the name finds no sheet list there
    const twice = await read(2.5 * padding)
    expect(Exit.isSuccess(twice) && twice.value.definedNames.map((n) => n.formula)).toEqual(["#REF!$A$1"])
    // room for it once only: the book's read of it goes over
    expect(failureOf(await read(1.5 * padding))).toMatchObject({ _tag: "LimitExceeded", limit: "maxDecompressedBytes" })
  })

  it("reads each external link part for its own books", async () => {
    const B = await import("./helpers/xlsb.ts")
    const link = (sheet: string) => B.concat([B.record(0x168, [...B.u16(0), ...B.wide("rId1"), ...B.u32(0xFFFFFFFF)]), B.supTabs([sheet])])
    const books = ["x1", "x2", "x3"]
    const globals = [
      B.supSelf(),
      ...books.map((id) => B.supBookSrc(id)),
      B.externSheet(books.map((_, k) => [k + 1, 0, 0] as const)),
      ...books.map((_, k) => B.name(`N${k}`, B.ref3d(k, 0, 0)))
    ]
    const bytes = await xlsbPackage({
      sheets: [{ name: "S", relationshipId: "a" }],
      workbookPath: "xl/workbook.bin",
      packageRels: [{ id: "r", kind: "officeDocument", target: "xl/workbook.bin" }],
      workbookRels: [
        { id: "a", kind: "worksheet", target: "worksheets/sheet1.bin" },
        { id: "x1", kind: "externalLink", target: "externalLinks/externalLink1.bin" },
        { id: "x2", kind: "externalLink", target: "externalLinks/externalLink2.bin" },
        { id: "x3", kind: "externalLink", target: "externalLinks/externalLink1.bin" }
      ],
      parts: [
        { name: "xl/worksheets/sheet1.bin", data: worksheet("xlsb", 1) },
        { name: "xl/externalLinks/externalLink1.bin", data: link("Rates") },
        { name: "xl/externalLinks/externalLink2.bin", data: link("Prices") }
      ],
      globals
    })
    const wb = await Effect.runPromise(Xlsb.read(bytes))
    expect(wb.definedNames.map((n) => n.formula)).toEqual(["[1]Rates!$A$1", "[2]Prices!$A$1", "[3]Rates!$A$1"])
  })

  it("reads the external link parts at open and the shared strings only with the rows, so a broken one of each fails the open with the link", async () => {
    const B = await import("./helpers/xlsb.ts")
    // a sheet list that says one name follows, and ends
    const brokenLink = B.record(0x167, B.u32(1))
    const brokenStrings = B.concat([B.beginSst(1), B.record(0x13, [0])])
    const bytes = await xlsbPackage({
      sheets: [{ name: "S", relationshipId: "a" }],
      workbookPath: "xl/workbook.bin",
      packageRels: [{ id: "r", kind: "officeDocument", target: "xl/workbook.bin" }],
      workbookRels: [
        { id: "a", kind: "worksheet", target: "worksheets/sheet1.bin" },
        { id: "s", kind: "sharedStrings", target: "sharedStrings.bin" },
        { id: "x1", kind: "externalLink", target: "externalLinks/externalLink1.bin" }
      ],
      parts: [
        { name: "xl/worksheets/sheet1.bin", data: worksheet("xlsb", 1) },
        { name: "xl/sharedStrings.bin", data: brokenStrings },
        { name: "xl/externalLinks/externalLink1.bin", data: brokenLink }
      ],
      globals: [B.supSelf(), B.supBookSrc("x1"), B.externSheet([[1, 0, 0]]), B.name("N", B.ref3d(0, 0, 0))]
    })
    expect(failureOf(await Effect.runPromiseExit(Xlsb.read(bytes)))).toMatchObject({
      _tag: "MalformedFile",
      reason: "truncated external sheet list",
      part: "xl/externalLinks/externalLink1.bin"
    })
  })
})

describe("package: the shared strings are read with the first rows", () => {
  /** Two sheets of one cell each: sheet 1 holds shared string 0, sheet 2 shared string `last`. */
  const book = (format: "xlsx" | "xlsb", strings: { readonly list: ReadonlyArray<string> } | { readonly broken: true }, last = 0) =>
    format === "xlsx"
      ? xlsx({
        sheets: [
          { name: "A", data: `<row r="1"><c r="A1" t="s"><v>0</v></c></row>` },
          { name: "B", data: `<row r="1"><c r="A1" t="s"><v>${last}</v></c></row>` }
        ],
        ...("broken" in strings ? { sharedStringsXml: `<sst xmlns="x"><si><t>a<si><t>b</t></si></t></si></sst>` } : { sharedStrings: strings.list })
      })
      : xlsb({
        sheets: [
          { name: "A", part: B.sheetBin([B.rowHdr(0), B.isst(0, 0)]) },
          { name: "B", part: B.sheetBin([B.rowHdr(0), B.isst(0, last)]) }
        ],
        ...("broken" in strings ? { stringsPart: B.concat([B.beginSst(1), B.record(0x13, [0])]) } : { strings: strings.list })
      })
  const readBook = (format: "xlsx" | "xlsb", bytes: Uint8Array) => (format === "xlsx" ? Xlsx.read(bytes) : Xlsb.read(bytes))
  const values = (wb: Workbook.Workbook, sheet: number) =>
    Effect.map(Stream.runCollect(Workbook.rows(wb, sheet)), (rows) => toAoa(Array.from(rows)))
  const stringsPart = { xlsx: "xl/sharedStrings.xml", xlsb: "xl/sharedStrings.bin" } as const
  const brokenReason = { xlsx: "<si> inside an <si>", xlsb: "truncated shared string" } as const

  for (const format of ["xlsx", "xlsb"] as const) {
    it(`${format}: a broken shared-strings part opens, lists and details its sheets, and fails every rows read the same way`, async () => {
      const wb = await Effect.runPromise(readBook(format, await book(format, { broken: true })))
      expect(wb.sheets.map((s) => s.name)).toEqual(["A", "B"])
      const details = await Effect.runPromise(Effect.all([Workbook.sheetDetails(wb, 0), Workbook.sheetDetails(wb, 1)]))
      expect(details).toHaveLength(2)
      const first = failureOf(await Effect.runPromiseExit(values(wb, 0)))
      expect(first).toMatchObject({ _tag: "MalformedFile", reason: brokenReason[format], part: stringsPart[format] })
      // the failure is kept: later reads, of any sheet, fail with it without reading the part again
      for (const sheet of [1, 0]) {
        const bytes = counter("bytes")
        expect(failureOf(await Effect.runPromiseExit(metered(bytes, values(wb, sheet))))).toEqual(first)
        expect(bytes.total()).toBe(0)
      }
    })

    it(`${format}: the shared strings are read once, by the first rows read, never by the open or the details`, async () => {
      // a part well over the sheets' size, so whether it was read shows in the bytes inflated
      const list = Array.from({ length: 20_000 }, (_, i) => `string number ${i}`)
      const bytes = await book(format, { list }, list.length - 1)
      const archive = Result.getOrThrow(open(bytes, limits))
      const size = archive.find(stringsPart[format])!.uncompressedSize
      const atOpen = counter("bytes")
      const wb = await Effect.runPromise(metered(atOpen, Effect.tap(readBook(format, bytes), (wb) => Workbook.sheetDetails(wb, 1))))
      expect(atOpen.total()).toBeLessThan(size)
      const firstRows = counter("bytes")
      expect(await Effect.runPromise(metered(firstRows, values(wb, 0)))).toEqual([["string number 0"]])
      expect(firstRows.total()).toBeGreaterThanOrEqual(size)
      const secondRows = counter("bytes")
      expect(await Effect.runPromise(metered(secondRows, values(wb, 1)))).toEqual([[`string number ${list.length - 1}`]])
      expect(secondRows.total()).toBeLessThan(size)
    })

    it(`${format}: a rows read interrupted while it reads the shared strings leaves the next read whole`, async () => {
      // many slices of shared strings, so the interruption lands inside the part
      const list = Array.from({ length: 40_000 }, (_, i) => `string number ${i}`)
      const bytes = await book(format, { list }, list.length - 1)
      const wb = await Effect.runPromise(readBook(format, bytes))
      const size = Result.getOrThrow(open(bytes, limits)).find(stringsPart[format])!.uncompressedSize
      expect(size).toBeGreaterThan(8 * SLICE_BYTES)
      const inflated = await Effect.runPromise(Effect.gen(function*() {
        const midway = Deferred.makeUnsafe<void>()
        const read = counters("bytes", "characters", "records")
        // the first yield after the parser took in some of the part: some strings are in
        const meter = { ...read, turn: () => {
          read.turn()
          if (read.characters.total() + read.records.total() > 0) Deferred.doneUnsafe(midway, Effect.void)
        } }
        const fiber = yield* Effect.forkChild(metered(meter, values(wb, 1)))
        yield* Deferred.await(midway)
        yield* Fiber.interrupt(fiber)
        return read.bytes.total()
      }))
      expect(inflated).toBeLessThan(size)
      expect(await Effect.runPromise(values(wb, 1))).toEqual([[`string number ${list.length - 1}`]])
      expect(await Effect.runPromise(values(wb, 0))).toEqual([["string number 0"]])
    })
  }
})

describe("package: a small sheet part is inflated once for all its reads", () => {
  /** Runs `body` with every DecompressionStream made counted; the global is restored after. */
  const countingStreams = async <A>(body: () => Promise<A>): Promise<{ value: A; streams: number }> => {
    const Original = globalThis.DecompressionStream
    let streams = 0
    globalThis.DecompressionStream = class extends Original {
      constructor(format: CompressionFormat) {
        super(format)
        streams++
      }
    }
    try {
      return { value: await body(), streams }
    } finally {
      globalThis.DecompressionStream = Original
    }
  }
  const book = (format: "xlsx" | "xlsb") =>
    format === "xlsx"
      ? xlsx({ sheets: [{ name: "A", data: `<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row>` }] })
      : xlsb({ sheets: [{ name: "A", part: B.sheetBin([B.rowHdr(0), B.rk(0, B.rkInt(1)), B.rk(1, B.rkInt(2))]) }] })
  const readBook = (format: "xlsx" | "xlsb", bytes: Uint8Array) => (format === "xlsx" ? Xlsx.read(bytes) : Xlsb.read(bytes))
  const values = (wb: Workbook.Workbook) => Effect.map(Stream.runCollect(Workbook.rows(wb, 0)), (rows) => toAoa(Array.from(rows)))

  for (const format of ["xlsx", "xlsb"] as const) {
    it(`${format}: details, rows and rows again inflate the sheet part once, and read the same rows`, async () => {
      const wb = await Effect.runPromise(readBook(format, await book(format)))
      const { value, streams } = await countingStreams(() =>
        Effect.runPromise(Effect.gen(function*() {
          yield* Workbook.sheetDetails(wb, 0)
          return [yield* values(wb), yield* values(wb)]
        }))
      )
      expect(value).toEqual([[[1, 2]], [[1, 2]]])
      expect(streams).toBe(1)
    })
  }
})
