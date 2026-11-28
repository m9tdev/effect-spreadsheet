import { assert, describe, it } from "@effect/vitest"
import { Cause, Effect, Exit, Layer, Schema, Stream } from "effect"
import * as Csv from "../src/csv/index.ts"
import * as Cell from "../src/Cell.ts"
import { fromSources, toDefinedNames } from "../src/internal/workbook.ts"
import * as SpreadsheetError from "../src/SpreadsheetError.ts"
import * as SpreadsheetLimits from "../src/SpreadsheetLimits.ts"
import * as Workbook from "../src/Workbook.ts"

describe("Cell", () => {
  it("constructors build plain tagged objects that the schema accepts", () => {
    const cells: Array<Cell.Cell> = [
      Cell.empty(0, { numFmt: "0.00" }),
      Cell.text(1, "a"),
      Cell.number(2, 1.5, { formula: "A1*2" }),
      Cell.boolean(3, true),
      Cell.date(4, new Date(Date.UTC(2024, 0, 2))),
      Cell.error(5, "#N/A")
    ]
    for (const cell of cells) assert.deepStrictEqual(Schema.decodeUnknownSync(Cell.Cell)(cell), cell)
    assert.deepStrictEqual(cells.map((c) => c._tag), ["Empty", "Text", "Number", "Boolean", "Date", "Error"])
    assert.isFalse("formula" in cells[1]!)
    assert.strictEqual(cells[2]!.formula, "A1*2")
    assert.strictEqual(Cell.value(cells[0]!), undefined)
    assert.strictEqual(Cell.value(cells[5]!), "#N/A")
    assert.isTrue(Cell.isEmpty(cells[0]!))
  })

  it("schema rejects bad cells", () => {
    assert.throws(() => Schema.decodeUnknownSync(Cell.Cell)({ _tag: "Number", column: 0, value: "x" }))
    assert.throws(() => Schema.decodeUnknownSync(Cell.Cell)({ _tag: "Text", column: 0.5, value: "x" }))
  })
})

describe("SpreadsheetError", () => {
  it.effect("errors are tagged, yieldable and in the union schema", () =>
    Effect.gen(function*() {
      const errors = [
        new SpreadsheetError.UnsupportedFormat({ format: "xls", reason: "later" }),
        new SpreadsheetError.MalformedFile({ format: "zip", part: "xl/workbook.xml", offset: 12, reason: "bad" }),
        new SpreadsheetError.LimitExceeded({ limit: "maxRows", max: 1, actual: 2 }),
        new SpreadsheetError.Encrypted({ format: "xlsx" }),
        new SpreadsheetError.SheetNotFound({ sheet: "x" }),
        new SpreadsheetError.InvalidOption({ option: "delimiter", reason: "too long" })
      ]
      for (const e of errors) {
        const flipped = yield* Effect.flip(Effect.fail(e))
        assert.strictEqual(flipped, e)
        assert.isTrue(SpreadsheetError.isSpreadsheetError(e))
        assert.isTrue(Schema.is(SpreadsheetError.SpreadsheetError)(e))
        assert.isTrue(e.message.length > 0)
      }
      assert.strictEqual(errors[1]!.message, "Malformed zip file in xl/workbook.xml at offset 12: bad")
      assert.isFalse(SpreadsheetError.isSpreadsheetError(new Error("x")))
      const caught = yield* Effect.fail(errors[2]!).pipe(Effect.catchTag("LimitExceeded", (e) => Effect.succeed(e.limit)))
      assert.strictEqual(caught, "maxRows")
    }))
})

describe("SpreadsheetLimits", () => {
  it.effect("defaults without a layer", () =>
    Effect.gen(function*() {
      const limits = yield* SpreadsheetLimits.SpreadsheetLimits
      assert.deepStrictEqual(limits, SpreadsheetLimits.defaults)
      assert.strictEqual(limits.maxColumns, 16_384)
      assert.strictEqual(limits.maxRows, 1_048_576)
    }))

  it.effect("layer overrides some keys, call overrides win", () =>
    Effect.gen(function*() {
      const fromLayer = yield* SpreadsheetLimits.resolve()
      assert.strictEqual(fromLayer.maxRows, 10)
      assert.strictEqual(fromLayer.maxColumns, 16_384)
      const perCall = yield* SpreadsheetLimits.resolve({ maxRows: 5, maxColumns: undefined })
      assert.strictEqual(perCall.maxRows, 5)
      assert.strictEqual(perCall.maxColumns, 16_384)
    }).pipe(Effect.provide(SpreadsheetLimits.layer({ maxRows: 10 }))))

  const dies = <A, E>(effect: Effect.Effect<A, E>) =>
    Effect.gen(function*() {
      const exit = yield* Effect.exit(effect)
      assert.isTrue(Exit.isFailure(exit) && Cause.hasDies(exit.cause), `expected a defect, got ${exit}`)
      return Exit.isFailure(exit) ? String(Cause.squash(exit.cause)) : ""
    })

  it.effect("invalid limit values are defects, never a disabled limit", () =>
    Effect.gen(function*() {
      for (const bad of [NaN, -1, 1.5, -Infinity, "3" as unknown as number]) {
        // layer construction
        const message = yield* dies(SpreadsheetLimits.resolve().pipe(Effect.provide(SpreadsheetLimits.layer({ maxRows: bad }))))
        assert.match(message, /maxRows must be a non-negative integer or Infinity/)
        // per-call overrides
        yield* dies(SpreadsheetLimits.resolve({ maxColumns: bad }))
        yield* dies(Stream.runCollect(Csv.rows(new TextEncoder().encode("a\nb\n"), { limits: { maxRows: bad } })))
        // a hand-made Layer.succeed bypassing layer()
        yield* dies(SpreadsheetLimits.resolve().pipe(
          Effect.provide(Layer.succeed(SpreadsheetLimits.SpreadsheetLimits, { ...SpreadsheetLimits.defaults, maxSheets: bad }))
        ))
        assert.throws(() => SpreadsheetLimits.merge(SpreadsheetLimits.defaults, { maxStringLength: bad }), TypeError)
        // every key is checked, the XLS one on records out of place included
        for (const key of Object.keys(SpreadsheetLimits.defaults)) {
          assert.throws(() => SpreadsheetLimits.merge(SpreadsheetLimits.defaults, { [key]: bad }), new RegExp(`${key} must be`))
        }
        assert.throws(() => SpreadsheetLimits.merge(SpreadsheetLimits.defaults, { maxDisplacedRecords: bad }), /maxDisplacedRecords must be/)
      }
      // Infinity and 0 are valid
      const limits = yield* SpreadsheetLimits.resolve({ maxRows: Infinity, maxColumns: 0 })
      assert.deepStrictEqual([limits.maxRows, limits.maxColumns], [Infinity, 0])
    }))

  it.effect("Workbook.rows with an invalid override dies", () =>
    Effect.gen(function*() {
      const wb = yield* Csv.read(new TextEncoder().encode("a\nb\n"))
      yield* dies(Stream.runCollect(Workbook.rows(wb, 0, { limits: { maxRows: NaN } })))
    }))

  it.effect("bad options are typed InvalidOption errors, bad limits are defects (as documented)", () =>
    Effect.gen(function*() {
      const bytes = new TextEncoder().encode("a\n")
      const option = yield* Effect.flip(Stream.runCollect(Csv.rows(bytes, { delimiter: "ab" })))
      assert.strictEqual(option._tag, "InvalidOption")
      yield* dies(Stream.runCollect(Csv.rows(bytes, { limits: { maxRows: NaN } })))
    }))

  it("mergePartial keeps defined values", () => {
    assert.deepStrictEqual(SpreadsheetLimits.mergePartial({ maxRows: 1 }, { maxRows: undefined, maxColumns: 2 }), {
      maxRows: 1,
      maxColumns: 2
    })
    assert.deepStrictEqual(SpreadsheetLimits.mergePartial(undefined, { maxRows: 3 }), { maxRows: 3 })
  })

  it.effect("Layer.succeed with a full object works too", () =>
    Effect.gen(function*() {
      const limits = yield* SpreadsheetLimits.SpreadsheetLimits
      assert.strictEqual(limits.maxSheets, 1)
    }).pipe(Effect.provide(Layer.succeed(SpreadsheetLimits.SpreadsheetLimits, { ...SpreadsheetLimits.defaults, maxSheets: 1 }))))
})

describe("Workbook", () => {
  const wb = Workbook.make({
    format: "csv",
    limits: SpreadsheetLimits.defaults,
    sheets: [
      { name: "Data", index: 0, visibility: "visible" },
      { name: "Hidden", index: 1, visibility: "hidden", dimension: { firstRow: 0, firstColumn: 0, lastRow: 1048575, lastColumn: 16383 } }
    ],
    rows: (sheet) => Stream.make({ index: 0, hidden: sheet.index === 1, cells: [Cell.text(0, sheet.name)] })
  })

  it.effect("streams rows by name (case-insensitive fallback) or index", () =>
    Effect.gen(function*() {
      const byName = yield* Stream.runCollect(Workbook.rows(wb, "Data"))
      assert.strictEqual(Cell.value(Array.from(byName)[0]!.cells[0]!), "Data")
      const byLower = yield* Stream.runCollect(Workbook.rows(wb, "hidden"))
      assert.isTrue(Array.from(byLower)[0]!.hidden)
      const byIndex = yield* Stream.runCollect(Workbook.rows(wb, 1))
      assert.strictEqual(Cell.value(Array.from(byIndex)[0]!.cells[0]!), "Hidden")
      assert.strictEqual((yield* Workbook.sheet(wb, 0)).name, "Data")
    }))

  it.effect("a sheet number is looked up by index, not by position", () =>
    Effect.gen(function*() {
      const offset = Workbook.make({
        format: "csv",
        limits: SpreadsheetLimits.defaults,
        sheets: [{ name: "One", index: 1, visibility: "visible" }, { name: "Two", index: 2, visibility: "visible" }],
        rows: (sheet) => Stream.make({ index: 0, hidden: false, cells: [Cell.text(0, sheet.name)] })
      })
      assert.strictEqual(Workbook.findSheet(offset, 1)?.name, "One")
      assert.strictEqual(Workbook.findSheet(offset, 2)?.name, "Two")
      assert.isUndefined(Workbook.findSheet(offset, 0))
      const rows = yield* Stream.runCollect(Workbook.rows(offset, 1))
      assert.strictEqual(Cell.value(Array.from(rows)[0]!.cells[0]!), "One")
      // a copy of a workbook with its first sheet dropped keeps the others' indexes
      const dropped: Workbook.Workbook = { ...wb, sheets: wb.sheets.slice(1) }
      assert.strictEqual(Workbook.findSheet(dropped, 1)?.name, "Hidden")
      assert.isUndefined(Workbook.findSheet(dropped, 0))
    }))

  it.effect("missing sheet fails with SheetNotFound", () =>
    Effect.gen(function*() {
      const e1 = yield* Effect.flip(Stream.runCollect(Workbook.rows(wb, "Nope")))
      assert.strictEqual(e1._tag, "SheetNotFound")
      const e2 = yield* Effect.flip(Workbook.sheet(wb, 7))
      assert.deepStrictEqual(e2.sheet, 7)
    }))

  it("SheetInfo and Row schemas validate", () => {
    for (const s of wb.sheets) Schema.decodeUnknownSync(Workbook.SheetInfo)(s)
    Schema.decodeUnknownSync(Workbook.Row)({ index: 3, hidden: true, cells: [Cell.number(16383, 1)] })
    assert.throws(() => Schema.decodeUnknownSync(Workbook.SheetInfo)({ name: "x", index: 0, visibility: "gone" }))
  })
})

describe("Workbook from sheet sources", () => {
  const broken = new SpreadsheetError.MalformedFile({ format: "xlsx", part: "xl/worksheets/sheet3.xml", reason: "missing" })
  const seen: Array<number> = []
  const wb = fromSources({
    format: "xlsx",
    limits: SpreadsheetLimits.defaults,
    sheets: [
      {
        name: "Data",
        visibility: "visible",
        source: {
          _tag: "Cells",
          rows: (limits) => {
            seen.push(limits.maxRows)
            return Stream.make({ index: 0, hidden: false, cells: [Cell.text(0, "x")] })
          },
          details: (limits) => Effect.succeed({ hiddenColumns: [{ first: 0, last: limits.maxColumns }], merges: [] })
        }
      },
      { name: "Chart", visibility: "hidden", source: { _tag: "NoCells" } },
      { name: "Gone", visibility: "veryHidden", source: { _tag: "Broken", error: broken } }
    ]
  })

  it("lists the sheets in order, each index its position", () => {
    assert.deepStrictEqual(wb.sheets, [
      { name: "Data", index: 0, visibility: "visible" },
      { name: "Chart", index: 1, visibility: "hidden" },
      { name: "Gone", index: 2, visibility: "veryHidden" }
    ])
    assert.deepStrictEqual(wb.definedNames, [])
  })

  it.effect("reads a sheet with cells with the effective limits", () =>
    Effect.gen(function*() {
      const rows = yield* Stream.runCollect(Workbook.rows(wb, "Data", { limits: { maxRows: 7 } }))
      assert.strictEqual(Array.from(rows).length, 1)
      assert.deepStrictEqual(seen.slice(-1), [7])
      const details = yield* Workbook.sheetDetails(wb, 0, { limits: { maxColumns: 5 } })
      assert.deepStrictEqual(details, { hiddenColumns: [{ first: 0, last: 5 }], merges: [] })
    }))

  it.effect("a sheet without cells has no rows and no details", () =>
    Effect.gen(function*() {
      assert.strictEqual(Array.from(yield* Stream.runCollect(Workbook.rows(wb, 1))).length, 0)
      assert.deepStrictEqual(yield* Workbook.sheetDetails(wb, "chart"), { hiddenColumns: [], merges: [] })
    }))

  it.effect("a sheet number that matches no sheet's index fails with SheetNotFound", () =>
    Effect.gen(function*() {
      for (const index of [-1, 0.5, wb.sheets.length]) {
        assert.isUndefined(Workbook.findSheet(wb, index))
        assert.deepStrictEqual((yield* Effect.flip(Workbook.sheet(wb, index))).sheet, index)
        assert.strictEqual((yield* Effect.flip(Stream.runCollect(Workbook.rows(wb, index))))._tag, "SheetNotFound")
        assert.strictEqual((yield* Effect.flip(Workbook.sheetDetails(wb, index)))._tag, "SheetNotFound")
      }
    }))

  it.effect("a sheet added to a copy of the sheet list has no source: reading it fails with SheetNotFound", () =>
    Effect.gen(function*() {
      const extra: Workbook.SheetInfo = { name: "Extra", index: 3, visibility: "visible" }
      const spread: Workbook.Workbook = { ...wb, sheets: [...wb.sheets, extra] }
      const rows = yield* Effect.flip(Stream.runCollect(Workbook.rows(spread, "Extra")))
      assert.deepStrictEqual([rows._tag, (rows as SpreadsheetError.SheetNotFound).sheet], ["SheetNotFound", "Extra"])
      assert.strictEqual((yield* Effect.flip(Workbook.sheetDetails(spread, 3)))._tag, "SheetNotFound")
    }))

  it.effect("each read of a sheet without cells gets its own details", () =>
    Effect.gen(function*() {
      const first = yield* Workbook.sheetDetails(wb, 1)
      const second = yield* Workbook.sheetDetails(wb, 1)
      assert.notStrictEqual(first, second)
      assert.notStrictEqual(first.hiddenColumns, second.hiddenColumns)
      assert.notStrictEqual(first.merges, second.merges)
    }))

  it.effect("a broken sheet fails only when read", () =>
    Effect.gen(function*() {
      assert.strictEqual(yield* Effect.flip(Stream.runCollect(Workbook.rows(wb, 2))), broken)
      assert.strictEqual(yield* Effect.flip(Workbook.sheetDetails(wb, "Gone")), broken)
      assert.strictEqual(Array.from(yield* Stream.runCollect(Workbook.rows(wb, 0))).length, 1)
    }))
})

describe("defined names from a reader's entries", () => {
  const entry = (name: string, scope: number | undefined) => ({ name, formula: `${name}!$A$1`, hidden: name === "H", scope })

  it("keeps scopes below the sheet count, makes the rest workbook-wide, and keeps the order", () => {
    const names = toDefinedNames(
      [entry("Last", 2), entry("Wide", undefined), entry("First", 0), entry("Count", 3), entry("Past", 4), entry("H", 0xFFFFFFFF)],
      3
    )
    assert.deepStrictEqual(names, [
      { name: "Last", formula: "Last!$A$1", hidden: false, scope: 2 },
      { name: "Wide", formula: "Wide!$A$1", hidden: false },
      { name: "First", formula: "First!$A$1", hidden: false, scope: 0 },
      { name: "Count", formula: "Count!$A$1", hidden: false },
      { name: "Past", formula: "Past!$A$1", hidden: false },
      { name: "H", formula: "H!$A$1", hidden: true }
    ])
    // a workbook-wide name has no scope key at all, not an undefined one
    assert.isFalse(Object.hasOwn(names[1]!, "scope"))
    assert.isFalse(Object.hasOwn(names[3]!, "scope"))
  })

  it("without sheets every name is workbook-wide", () => {
    assert.deepStrictEqual(toDefinedNames([entry("A", 0), entry("B", undefined)], 0), [
      { name: "A", formula: "A!$A$1", hidden: false },
      { name: "B", formula: "B!$A$1", hidden: false }
    ])
  })
})
