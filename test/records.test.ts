import { assert, describe, expect, expectTypeOf, it } from "@effect/vitest"
import type { InvalidOption, LimitExceeded } from "../src/SpreadsheetError.ts"
import { Cause, Effect, Stream } from "effect"
import fc from "fast-check"
import * as Cell from "../src/Cell.ts"
import * as Csv from "../src/csv/index.ts"
import * as Spreadsheet from "../src/Spreadsheet.ts"
import * as SpreadsheetLimits from "../src/SpreadsheetLimits.ts"
import type { Row } from "../src/Workbook.ts"
import * as Workbook from "../src/Workbook.ts"
import * as Xlsx from "../src/xlsx/index.ts"
import { counter, metered } from "./helpers/meter.ts"
import { csvRows, enc } from "./helpers/run.ts"
import { xlsx as buildXlsx } from "./helpers/xlsx.ts"
import { countYields } from "./helpers/yields.ts"

const rowsOf = (text: string) => Effect.runPromise(csvRows(text, { inferTypes: true }))
const recs = <D = never>(rows: Iterable<Row>, options: Spreadsheet.RecordsOptions<D>) =>
  Effect.runSync(Spreadsheet.toRecords(rows, options))

describe("toRecords", () => {
  it("first-row header", async () => {
    const rows = await rowsOf("name,age\nann,31\nbob,\n")
    assert.deepStrictEqual(recs(rows, { header: "first-row" }), [
      { name: "ann", age: 31 },
      { name: "bob" }
    ])
  })

  it("defval fills missing header columns; blank rows skipped unless blankRows", async () => {
    const rows = await rowsOf("a,b\n1\n\n,2\n")
    assert.deepStrictEqual(recs(rows, { header: "first-row", defval: null }), [
      { a: 1, b: null },
      { a: null, b: 2 }
    ])
    assert.deepStrictEqual(recs(rows, { header: "first-row", blankRows: true }), [{ a: 1 }, {}, { b: 2 }])
  })

  it("duplicate and empty header names are made unique like SheetJS", async () => {
    const rows = await rowsOf("a,a,,a,,a_1\n1,2,3,4,5,6\n")
    assert.deepStrictEqual(recs(rows, { header: "first-row" }), [
      { a: 1, a_1: 2, __EMPTY: 3, a_2: 4, __EMPTY_1: 5, a_1_1: 6 }
    ])
  })

  it("unnamed columns get __EMPTY, then __EMPTY_1, __EMPTY_2, in order of first data", async () => {
    const rows = await rowsOf("a\n,,,1\n,2,3\n")
    assert.deepStrictEqual(recs(rows, { header: "first-row" }), [{ __EMPTY: 1 }, { __EMPTY_1: 2, __EMPTY_2: 3 }])
  })

  it("columns past the header get __EMPTY names", async () => {
    const rows = await rowsOf("a\n1,2,3\n")
    assert.deepStrictEqual(recs(rows, { header: "first-row" }), [{ a: 1, __EMPTY: 2, __EMPTY_1: 3 }])
  })

  it("header by row index skips earlier rows", async () => {
    const rows = await rowsOf("title\n\nx,y\n1,2\n")
    assert.deepStrictEqual(recs(rows, { header: 2 }), [{ x: 1, y: 2 }])
  })

  it("header row missing from sparse rows: columns get __EMPTY names", () => {
    const rows: Array<Row> = [{ index: 5, hidden: false, cells: [Cell.text(1, "v")] }]
    assert.deepStrictEqual(recs(rows, { header: 2 }), [{ __EMPTY: "v" }])
  })

  it("explicit header names; extra columns dropped", async () => {
    const rows = await rowsOf("1,2,3\n4,5\n")
    assert.deepStrictEqual(recs(rows, { header: ["x", "y"] }), [{ x: 1, y: 2 }, { x: 4, y: 5 }])
  })

  it("explicit header with a hole, undefined or null drops that column", async () => {
    const rows = await rowsOf("1,2,3\n")
    const sparse: Array<string> = new Array(3)
    sparse[0] = "x"
    sparse[2] = "y"
    assert.deepStrictEqual(recs(rows, { header: sparse }), [{ x: 1, y: 3 }])
    assert.deepStrictEqual(recs(rows, { header: ["x", , "y"] }), [{ x: 1, y: 3 }])
    assert.deepStrictEqual(recs(rows, { header: ["x", undefined, "y"] }), [{ x: 1, y: 3 }])
    assert.deepStrictEqual(recs(rows, { header: ["x", null, "y"] }), [{ x: 1, y: 3 }])
    // dropped columns get no defval either
    assert.deepStrictEqual(recs(await rowsOf("1\n"), { header: sparse, defval: 0 }), [{ x: 1, y: 0 }])
  })

  it("header: any value the docs don't allow fails with InvalidOption before any row is read", async () => {
    // the edges of the documented values still work
    const valid = await rowsOf("x,y\n1,2\n")
    assert.deepStrictEqual(recs(valid, { header: 0 }), [{ x: 1, y: 2 }])
    assert.deepStrictEqual(recs(valid, { header: -0 }), [{ x: 1, y: 2 }])
    assert.deepStrictEqual(recs(valid, { header: Number.MAX_SAFE_INTEGER }), [])
    assert.deepStrictEqual(recs(valid, { header: [] }), [])
    const invalid: ReadonlyArray<unknown> = [
      1.5,
      0.5,
      -1,
      NaN,
      Infinity,
      2 ** 53,
      "firstrow",
      "2",
      "",
      null,
      undefined,
      true,
      {},
      ["x", 1, "y"],
      ["x", {}]
    ]
    for (const header of invalid) {
      let pulled = 0
      const rows = Stream.fromIterable([{ index: 0, hidden: false, cells: [Cell.text(0, "a")] }]).pipe(
        Stream.tap(() => Effect.sync(() => pulled++))
      )
      const options = { header } as unknown as Spreadsheet.RecordsOptions
      const fromStream = await Effect.runPromise(Effect.flip(Stream.runCollect(Spreadsheet.toRecords(rows, options))))
      const fromIterable = await Effect.runPromise(Effect.flip(Spreadsheet.toRecords([], options)))
      for (const error of [fromStream, fromIterable]) {
        assert.strictEqual(error._tag, "InvalidOption", String(header))
        assert.strictEqual(error._tag === "InvalidOption" && error.option, "header")
      }
      assert.strictEqual(pulled, 0, String(header))
    }
  })

  it("header: a number past the safe integers is rejected with a reason that says so", async () => {
    const error = await Effect.runPromise(Effect.flip(Spreadsheet.toRecords([], { header: 2 ** 53 })))
    assert.strictEqual(error._tag, "InvalidOption")
    assert.include(error._tag === "InvalidOption" ? error.reason : "", "a safe integer, 0 or more")
  })

  it("an explicit \"\" entry is like a blank header cell: __EMPTY key, no defval fill", async () => {
    assert.deepStrictEqual(recs(await rowsOf("1\n"), { header: ["x", "", "y"], defval: 0 }), [{ x: 1, y: 0 }])
    assert.deepStrictEqual(recs(await rowsOf("1,2\n"), { header: ["x", "", "y"], defval: 0 }), [{ x: 1, __EMPTY: 2, y: 0 }])
  })

  it("explicit header names are de-duplicated too, so no column is lost", async () => {
    const rows = await rowsOf("1,2,3,4\n")
    assert.deepStrictEqual(recs(rows, { header: ["x", "x", "", "x_1"] }), [{ x: 1, x_1: 2, __EMPTY: 3, x_1_1: 4 }])
  })

  it("a TRUE/FALSE header with inferTypes keeps the keys TRUE and FALSE", async () => {
    const rows = await rowsOf("TRUE,FALSE,x\n1,2,3\n")
    assert.strictEqual(rows[0]!.cells[0]!._tag, "Boolean")
    assert.deepStrictEqual(recs(rows, { header: "first-row" }), [{ TRUE: 1, FALSE: 2, x: 3 }])
  })

  it("header cells of every type become names; an Empty header cell is unnamed", () => {
    const rows: Array<Row> = [
      { index: 0, hidden: false, cells: [Cell.boolean(0, true), Cell.error(1, "#N/A"), Cell.empty(2), Cell.number(3, 1.5)] },
      { index: 1, hidden: false, cells: [Cell.text(0, "a"), Cell.text(1, "b"), Cell.text(2, "c"), Cell.text(3, "d")] }
    ]
    assert.deepStrictEqual(recs(rows, { header: "first-row", defval: null }), [
      { TRUE: "a", "#N/A": "b", "1.5": "d", __EMPTY: "c" }
    ])
  })

  it("__proto__ header becomes an own key, not the prototype", async () => {
    const rows = await rowsOf("__proto__,b\n1,2\n")
    const [record] = recs(rows, { header: "first-row" })
    assert.strictEqual(Object.getPrototypeOf(record), Object.prototype)
    assert.deepStrictEqual(Object.keys(record!), ["__proto__", "b"])
    assert.strictEqual(Object.getOwnPropertyDescriptor(record, "__proto__")?.value, 1)
  })

  it("dates in header become ISO text; values are cell values", () => {
    const d = new Date(Date.UTC(2024, 0, 2))
    const rows: Array<Row> = [
      { index: 0, hidden: false, cells: [Cell.date(0, d), Cell.number(1, 1)] },
      { index: 1, hidden: true, cells: [Cell.boolean(0, true), Cell.error(1, "#N/A"), Cell.empty(2)] }
    ]
    assert.deepStrictEqual(recs(rows, { header: "first-row" }), [
      { "2024-01-02T00:00:00.000Z": true, "1": "#N/A" }
    ])
  })

  it("defval fills only header-named columns; far cells don't widen every record", async () => {
    // header `a`, one row with a cell at column 16383, then 5000 rows of `y`
    const text = "a\n" + ",".repeat(16383) + "far\n" + "y\n".repeat(5000)
    expect(text.length).toBeLessThan(30_000)
    const rows = await Effect.runPromise(csvRows(text))
    // The key count below is the cost check (it was 81.9M before the fix);
    // the clock only has a generous ceiling against a gross blowup.
    const start = performance.now()
    const records = recs(rows, { header: "first-row", defval: null })
    expect(performance.now() - start).toBeLessThan(10_000)
    expect(records.length).toBe(5001)
    expect(records[0]).toEqual({ a: null, __EMPTY: "far" })
    expect(records[1]).toEqual({ a: "y" })
    const keys = records.reduce((n, r) => n + Object.keys(r).length, 0)
    expect(keys).toBe(5002)
  })

  it("gap columns inside the header get no defval and are named when data appears", async () => {
    const rows = await rowsOf("a,,c\n1\n,2\n")
    assert.deepStrictEqual(recs(rows, { header: "first-row", defval: 0 }), [
      { a: 1, c: 0 },
      { a: 0, c: 0, __EMPTY: 2 }
    ])
  })

  it("an Empty cell is not data: it takes no __EMPTY key and gets no defval outside header-named columns", () => {
    // header `a,,c`; row 1 has an Empty cell in the unnamed column 1 and in
    // the named column 2; row 2 has data in column 3, past the header.
    const rows: Array<Row> = [
      { index: 0, hidden: false, cells: [Cell.text(0, "a"), Cell.text(2, "c")] },
      { index: 1, hidden: false, cells: [Cell.text(0, "1"), Cell.empty(1), Cell.empty(2)] },
      { index: 2, hidden: false, cells: [Cell.text(0, "2"), Cell.text(3, "x")] }
    ]
    assert.deepStrictEqual(recs(rows, { header: "first-row" }), [{ a: "1" }, { a: "2", __EMPTY: "x" }])
    assert.deepStrictEqual(recs(rows, { header: "first-row", defval: null }), [
      { a: "1", c: null },
      { a: "2", c: null, __EMPTY: "x" }
    ])
    // An explicit "" entry is a blank header name too.
    assert.deepStrictEqual(recs(rows.slice(1), { header: ["a", "", "c", "d"], defval: 0 }), [
      { a: "1", c: 0, d: 0 },
      { a: "2", c: 0, d: "x" }
    ])
    // A row of only Empty cells under unnamed columns is blank.
    const blank: Array<Row> = [rows[0]!, { index: 1, hidden: false, cells: [Cell.empty(1), Cell.empty(5)] }]
    assert.deepStrictEqual(recs(blank, { header: "first-row", defval: null }), [])
    assert.deepStrictEqual(recs(blank, { header: "first-row", blankRows: true }), [{}])
  })

  it.effect("cells count against maxCellsPerSheet, defval fills against maxRecordFields", () =>
    Effect.gen(function*() {
      const rows = yield* csvRows("a,b,c\n1\n2\n3\n")
      // 3 records x (1 value in "a" + 2 fills for "b", "c"): 6 fills;
      // 3 header cells + 3 data cells: 6 cells
      const ok = yield* Spreadsheet.toRecords(rows, {
        header: "first-row",
        defval: null,
        limits: { maxCellsPerSheet: 6, maxRecordFields: 6 }
      })
      assert.strictEqual(ok.length, 3)
      assert.deepStrictEqual(ok[0], { a: "1", b: null, c: null })
      const fills = yield* Effect.flip(
        Spreadsheet.toRecords(rows, { header: "first-row", defval: null, limits: { maxRecordFields: 5 } })
      )
      assert(fills._tag === "LimitExceeded")
      assert.deepStrictEqual([fills.limit, fills.max, fills.actual], ["maxRecordFields", 5, 6])
      const cells = yield* Effect.flip(
        Spreadsheet.toRecords(rows, { header: "first-row", limits: { maxCellsPerSheet: 2 } })
      )
      assert(cells._tag === "LimitExceeded")
      assert.deepStrictEqual([cells.limit, cells.max], ["maxCellsPerSheet", 2])
      // the stream variant fails the same way, and the layer applies
      const streamError = yield* Effect.flip(
        Stream.runCollect(Spreadsheet.toRecords(Stream.fromIterable(rows), { header: "first-row", defval: null }))
      ).pipe(Effect.provide(SpreadsheetLimits.layer({ maxRecordFields: 5 })))
      assert.strictEqual(streamError._tag === "LimitExceeded" && streamError.limit, "maxRecordFields")
    }))

  it.effect("a dense file with defval needs no fills: 60 000 x 20 values stay under maxRecordFields", () =>
    Effect.gen(function*() {
      const header = Array.from({ length: 20 }, (_, i) => `h${i}`).join(",")
      const row = Array.from({ length: 20 }, (_, i) => `v${i}`).join(",")
      const bytes = enc(header + "\n" + (row + "\n").repeat(60_000))
      const count = yield* Stream.runCount(Spreadsheet.toRecords(Csv.rows(bytes), { header: "first-row", defval: "" }))
      assert.strictEqual(count, 60_000)
      // Empty cells and missing columns are fills: 1 value + 1 Empty + 1 missing = 2 fills per record
      const sparse: Array<Row> = [
        { index: 0, hidden: false, cells: [Cell.text(0, "a"), Cell.text(1, "b"), Cell.text(2, "c")] },
        { index: 1, hidden: false, cells: [Cell.text(0, "x"), Cell.empty(1)] },
        { index: 2, hidden: false, cells: [Cell.text(0, "y"), Cell.empty(1)] }
      ]
      const ok = yield* Spreadsheet.toRecords(sparse, { header: "first-row", defval: 0, limits: { maxRecordFields: 4 } })
      assert.deepStrictEqual(ok, [{ a: "x", b: 0, c: 0 }, { a: "y", b: 0, c: 0 }])
      const over = yield* Effect.flip(
        Spreadsheet.toRecords(sparse, { header: "first-row", defval: 0, limits: { maxRecordFields: 3 } })
      )
      assert.strictEqual(over._tag === "LimitExceeded" && over.limit, "maxRecordFields")
    }), 30_000)

  it("many rows that give no record (blank, before the header) finish fast and keep yielding", async () => {
    // ~600 KB: the reader hands over ~10 pieces with a yield before each, and
    // the records stream yields once more per piece it gets: ~20 turns. At
    // least 12 needs both; either one alone gives about 10.
    const bytes = enc("\n".repeat(300_000) + "h\n" + "\n".repeat(300_000) + "v\n")
    const { value: records, yields, ms } = await countYields(() =>
      Effect.runPromise(Stream.runCollect(Spreadsheet.toRecords(Csv.rows(bytes), { header: 300_000 })))
    )
    expect(Array.from(records)).toEqual([{ h: "v" }])
    expect(yields).toBeGreaterThanOrEqual(12)
    expect(ms).toBeLessThan(10_000)
  }, 30_000)

  it.effect("Empty cells count against maxCellsPerSheet", () =>
    Effect.gen(function*() {
      const rows: Array<Row> = [
        { index: 0, hidden: false, cells: [Cell.text(0, "h")] },
        { index: 1, hidden: false, cells: [Cell.empty(0), Cell.empty(1)] },
        { index: 2, hidden: false, cells: [Cell.empty(0)] }
      ]
      const error = yield* Effect.flip(Spreadsheet.toRecords(rows, { header: "first-row", limits: { maxCellsPerSheet: 2 } }))
      assert(error._tag === "LimitExceeded")
      assert.deepStrictEqual([error.limit, error.actual], ["maxCellsPerSheet", 3])
    }))

  it.effect("the header row and the rows before it count against maxCellsPerSheet", () =>
    Effect.gen(function*() {
      const wide: Array<Row> = [
        { index: 0, hidden: false, cells: [0, 1, 2, 3, 4].map((c) => Cell.text(c, `h${c}`)) },
        { index: 1, hidden: false, cells: [Cell.text(0, "x")] }
      ]
      const header = yield* Effect.flip(Spreadsheet.toRecords(wide, { header: "first-row", limits: { maxCellsPerSheet: 3 } }))
      assert(header._tag === "LimitExceeded")
      assert.deepStrictEqual([header.limit, header.actual], ["maxCellsPerSheet", 5])
      assert.deepStrictEqual(yield* Spreadsheet.toRecords(wide, { header: "first-row", limits: { maxCellsPerSheet: 6 } }), [{ h0: "x" }])
      // 5 one-cell rows before the header at row 5, then the header and one data row
      const skipped: Array<Row> = [
        ...[0, 1, 2, 3, 4].map((index) => ({ index, hidden: false, cells: [Cell.text(0, "skip")] })),
        { index: 5, hidden: false, cells: [Cell.text(0, "h")] },
        { index: 6, hidden: false, cells: [Cell.text(0, "v")] }
      ]
      const before = yield* Effect.flip(Spreadsheet.toRecords(skipped, { header: 5, limits: { maxCellsPerSheet: 3 } }))
      assert(before._tag === "LimitExceeded")
      assert.deepStrictEqual([before.limit, before.actual], ["maxCellsPerSheet", 4])
      assert.deepStrictEqual(yield* Spreadsheet.toRecords(skipped, { header: 5, limits: { maxCellsPerSheet: 7 } }), [{ h: "v" }])
    }))

  it.effect("records built before a limit hit in the same chunk are emitted first", () =>
    Effect.gen(function*() {
      const got: Array<unknown> = []
      // the header cell and two data cells fit in 3
      const stream = Spreadsheet.toRecords(Csv.rows(enc("h\n1\n2\n3\n4"), { inferTypes: true }), {
        header: "first-row",
        limits: { maxCellsPerSheet: 3 }
      })
      const error = yield* Effect.flip(Stream.runForEach(stream, (r) => Effect.sync(() => got.push(r))))
      assert.deepStrictEqual(got, [{ h: 1 }, { h: 2 }])
      assert.strictEqual(error._tag === "LimitExceeded" && error.limit, "maxCellsPerSheet")
    }))

  it("a 16384-column header times 130 rows with defval stays bounded and yielding", async () => {
    const header = Array.from({ length: 16384 }, (_, i) => `c${i}`).join(",")
    const bytes = enc(header + "\n" + "y\n".repeat(130))
    expect(bytes.length).toBeLessThan(110_000)
    // Cost: the fill budget stops it after 64 records. Responsiveness: the
    // number of event-loop turns, not a wall-clock gap, so load doesn't
    // matter. Records come in batches of ~64 Ki keys (4 records here) with a
    // yield before each: ~19 turns for 64 records, ~35 for 130; one big
    // synchronous batch gives 2-3. The longest stretch is bounded by the
    // records emitted between two turns: 4 per batch here, at most 8 allowed
    // (one oversized batch anywhere in the run fails it). The clock only has
    // generous ceilings.
    let emitted = 0
    const first = await countYields(
      () =>
        Effect.runPromise(Effect.exit(Stream.runForEach(
          Spreadsheet.toRecords(Csv.rows(bytes), { header: "first-row", defval: null }),
          () => Effect.sync(() => emitted++)
        ))),
      () => emitted
    )
    // 1 048 576 fills / 16383 per record: 64 records, then maxRecordFields
    expect(first.value._tag).toBe("Failure")
    const error = first.value._tag === "Failure" ? Cause.squash(first.value.cause) : undefined
    expect(error).toMatchObject({ _tag: "LimitExceeded", limit: "maxRecordFields", max: 1_048_576 })
    expect(emitted).toBe(64)
    expect(first.yields).toBeGreaterThanOrEqual(64 / 8)
    expect(first.maxPerTurn).toBeLessThanOrEqual(8)
    expect(first.ms).toBeLessThan(10_000)
    // with the fill budget raised, all 130 records come out, still yielding
    let all = 0
    const run = await countYields(
      () =>
        Effect.runPromise(Stream.runForEach(
          Spreadsheet.toRecords(Csv.rows(bytes), { header: "first-row", defval: null, limits: { maxRecordFields: Infinity } }),
          () => Effect.sync(() => all++)
        )),
      () => all
    )
    expect(all).toBe(130)
    expect(run.yields).toBeGreaterThanOrEqual(130 / 8)
    expect(run.maxPerTurn).toBeLessThanOrEqual(8)
  }, 60_000)

  // The stream yields by work, not per upstream chunk: these rows come
  // `chunkSize` per chunk (default one) from a source that never yields, so
  // every yield the meter sees is the records stream's own.
  const recordTurns = async (rows: ReadonlyArray<Row>, options: Spreadsheet.RecordsOptions, chunkSize = 1) => {
    let emitted = 0
    let sinceTurn = 0
    let maxPerTurn = 0
    let turns = 0
    const meter = {
      add: () => {},
      turn: () => {
        turns++
        maxPerTurn = Math.max(maxPerTurn, sinceTurn)
        sinceTurn = 0
      }
    }
    const stream = Spreadsheet.toRecords(Stream.rechunk(Stream.fromIterable(rows), chunkSize), options)
    await Effect.runPromise(metered(meter, Stream.runForEach(stream, () =>
      Effect.sync(() => {
        emitted++
        sinceTurn++
      }))))
    return { emitted, turns, maxPerTurn: Math.max(maxPerTurn, sinceTurn) }
  }

  it("a wide header times many rows yields every ~64 Ki keys, across upstream chunks", async () => {
    const width = 1000
    const row = (index: number): Row => ({
      index,
      hidden: false,
      cells: Array.from({ length: width }, (_, column) => Cell.number(column, index))
    })
    const rows = Array.from({ length: 1001 }, (_, i) => row(i))
    const run = await recordTurns(rows, { header: "first-row" })
    expect(run.emitted).toBe(1000)
    // 1001 units per record: a yield every 66 records, about 15 in all
    expect(run.maxPerTurn).toBeLessThanOrEqual(66)
    expect(run.turns).toBeGreaterThanOrEqual(14)
    expect(run.turns).toBeLessThanOrEqual(16)
  })

  it("many small upstream chunks share a yield; rows without keys still count", async () => {
    const oneCell = Array.from({ length: 100_000 }, (_, index): Row => ({ index, hidden: false, cells: [Cell.number(0, index)] }))
    const small = await recordTurns(oneCell, { header: "first-row" })
    expect(small.emitted).toBe(99_999)
    // 2 units per row (a key and the row): 200 000 units, about 3 yields,
    // not one per chunk
    expect(small.turns).toBeGreaterThanOrEqual(2)
    expect(small.turns).toBeLessThanOrEqual(4)
    // in one big chunk, a step ends once 64 Ki units are spent: 32 768 rows
    // of 2 units each
    const whole = await recordTurns(oneCell, { header: ["a"] }, oneCell.length)
    expect(whole.emitted).toBe(100_000)
    expect(whole.maxPerTurn).toBe(32_768)
    expect(whole.turns).toBe(3)
    // blank rows write no key, but each row is work: 200 000 rows, 3 yields
    const blank = Array.from({ length: 200_000 }, (_, index): Row => ({ index, hidden: false, cells: [] }))
    const blanks = await recordTurns(blank, { header: ["a"] })
    expect(blanks.emitted).toBe(0)
    expect(blanks.turns).toBeGreaterThanOrEqual(2)
    expect(blanks.turns).toBeLessThanOrEqual(4)
  })

  it("record values are typed: cell values, plus the defval type", () => {
    const rows: Array<Row> = [{ index: 0, hidden: false, cells: [Cell.text(0, "a")] }]
    expectTypeOf(Spreadsheet.toRecords(rows, { header: "first-row" })).toEqualTypeOf<
      Effect.Effect<Array<Record<string, Cell.Value>>, LimitExceeded | InvalidOption>
    >()
    expectTypeOf(Spreadsheet.toRecords(rows, { header: "first-row", defval: null })).toEqualTypeOf<
      Effect.Effect<Array<Record<string, Cell.Value | null>>, LimitExceeded | InvalidOption>
    >()
    expectTypeOf(Spreadsheet.toRecords(Stream.fromIterable(rows), { header: "first-row", defval: "" })).toEqualTypeOf<
      Stream.Stream<Record<string, Cell.Value>, LimitExceeded | InvalidOption>
    >()
  })

  it("an explicit header array may hold null, undefined and holes, as documented", () => {
    expectTypeOf<readonly ["x", null, undefined, "y"]>().toExtend<Spreadsheet.RecordsOptions["header"]>()
    expectTypeOf<Array<string | null | undefined>>().toExtend<Spreadsheet.RecordsOptions["header"]>()
    const rows: Array<Row> = []
    expectTypeOf(Spreadsheet.toRecords(rows, { header: ["x", , null, undefined, "y"] })).toEqualTypeOf<
      Effect.Effect<Array<Record<string, Cell.Value>>, LimitExceeded | InvalidOption>
    >()
  })

  it.effect("works lazily on streams", () =>
    Effect.gen(function*() {
      const stream = Spreadsheet.toRecords(Csv.rows(enc("k,v\na,1\nb,2\n"), { inferTypes: true }), { header: "first-row" })
      const records = yield* Stream.runCollect(stream)
      assert.deepStrictEqual(Array.from(records), [{ k: "a", v: 1 }, { k: "b", v: 2 }])
      // re-runnable: the header state is per run
      const again = yield* Stream.runCollect(stream)
      assert.deepStrictEqual(Array.from(again), Array.from(records))
    }))
})

describe("toRecords header phase", () => {
  const row = (index: number, ...values: Array<string>): Row => ({
    index,
    hidden: false,
    cells: values.map((v, column) => Cell.text(column, v))
  })

  it("first-row: the first row is the header even when it has no cells; the next row is data", () => {
    const rows: Array<Row> = [{ index: 0, hidden: false, cells: [] }, row(1, "a", "b"), row(2, "c")]
    assert.deepStrictEqual(recs(rows, { header: "first-row" }), [{ __EMPTY: "a", __EMPTY_1: "b" }, { __EMPTY: "c" }])
  })

  it("first-row: the first row present is the header, whatever its index", () => {
    const rows: Array<Row> = [row(4, "k"), row(9, "v")]
    assert.deepStrictEqual(recs(rows, { header: "first-row" }), [{ k: "v" }])
  })

  it("row index: rows before it are skipped, the row is the header, later rows are data", () => {
    const rows: Array<Row> = [row(0, "title"), row(1, "note"), row(2, "k"), row(3, "v")]
    assert.deepStrictEqual(recs(rows, { header: 2 }), [{ k: "v" }])
  })

  it("row index absent: the first row past it is data, and so are the rows after", () => {
    const rows: Array<Row> = [row(0, "skipped"), row(5, "a"), row(6, "b", "c")]
    assert.deepStrictEqual(recs(rows, { header: 2 }), [{ __EMPTY: "a" }, { __EMPTY: "b", __EMPTY_1: "c" }])
  })

  it("row index past the last row: no records", () => {
    const rows: Array<Row> = [row(0, "a"), row(1, "b")]
    assert.deepStrictEqual(recs(rows, { header: 7 }), [])
  })

  it("once the header is known, a later row with the header's index is data", () => {
    // Indexes are not checked to increase; a repeated index is just another row.
    assert.deepStrictEqual(recs([row(1, "k"), row(2, "v"), row(1, "w")], { header: 1 }), [{ k: "v" }, { k: "w" }])
    // The header row was absent, so names were settled without it.
    assert.deepStrictEqual(recs([row(3, "a"), row(1, "b")], { header: 1 }), [{ __EMPTY: "a" }, { __EMPTY: "b" }])
  })

  it("explicit array: names are known before any row; every row is data", () => {
    const sparse: Array<string> = new Array(3)
    sparse[0] = "x"
    sparse[2] = "z"
    const rows: Array<Row> = [row(0, "1", "2", "3", "4"), row(1, "5")]
    assert.deepStrictEqual(recs(rows, { header: sparse }), [{ x: "1", z: "3" }, { x: "5" }])
    assert.deepStrictEqual(recs(rows, { header: [] }), [])
  })

  it("a header row with two cells in one column takes the last, like the data and the readers' rows", async () => {
    const rows: Array<Row> = [
      { index: 0, hidden: false, cells: [Cell.text(0, "x"), Cell.text(0, "y")] },
      { index: 1, hidden: false, cells: [Cell.number(0, 1), Cell.number(0, 2)] }
    ]
    assert.deepStrictEqual(recs(rows, { header: "first-row" }), [{ y: 2 }])
    assert.deepStrictEqual(recs(rows, { header: 0 }), [{ y: 2 }])
    // the XLSX reader keeps the last cell of a column, so its rows give the same records
    const bytes = await buildXlsx({
      sheets: [{
        name: "S",
        data: `<row r="1"><c r="A1" t="inlineStr"><is><t>x</t></is></c><c r="A1" t="inlineStr"><is><t>y</t></is></c></row>` +
          `<row r="2"><c r="A2"><v>1</v></c><c r="A2"><v>2</v></c></row>`
      }]
    })
    const fromFile = await Effect.runPromise(Effect.gen(function*() {
      const wb = yield* Xlsx.read(bytes)
      return Array.from(yield* Stream.runCollect(Spreadsheet.toRecords(Workbook.rows(wb, 0), { header: "first-row" })))
    }))
    assert.deepStrictEqual(fromFile, [{ y: 2 }])
  })

  it("a header row out of column order, with repeated columns or columns that aren't indexes, names like its compacted cells", () => {
    const data: Row = { index: 1, hidden: false, cells: [0, 1, 2].map((c) => Cell.number(c, c)) }
    const named = (cells: Array<Cell.Cell>) => recs([{ index: 0, hidden: false, cells }, data], { header: "first-row", defval: null })
    // repeated: the last cell of a column names it, also an Empty one
    expect(named([Cell.text(0, "a"), Cell.text(0, "b"), Cell.text(1, "a")])).toEqual([{ b: 0, a: 1, __EMPTY: 2 }])
    expect(named([Cell.text(0, "a"), Cell.empty(0), Cell.text(1, "a")])).toEqual([{ a: 1, __EMPTY: 0, __EMPTY_1: 2 }])
    expect(named([Cell.text(0, "x"), Cell.text(0, "y"), Cell.text(1, "x")])).toEqual([{ y: 0, x: 1, __EMPTY: 2 }])
    // descending: put in column order before names are made unique
    expect(named([Cell.text(2, "a"), Cell.text(0, "a"), Cell.text(1, "b")])).toEqual([{ a: 0, b: 1, a_1: 2 }])
    // columns that aren't non-negative safe integers name nothing
    const bad = [-1, Number.NaN, 1.5, Infinity].map((c) => Cell.text(c, "a"))
    expect(named([...bad, Cell.text(0, "a")])).toEqual([{ a: 0, __EMPTY: 1, __EMPTY_1: 2 }])
  })

  it("any header row names its columns like the header row sorted by column with the last cell of each column kept", () => {
    const column = fc.oneof(
      { weight: 8, arbitrary: fc.nat(12) },
      { weight: 1, arbitrary: fc.constantFrom(-1, -0, Number.NaN, 1.5, Infinity, 2 ** 53) }
    )
    const name = fc.constantFrom<string | undefined>("a", "a_1", "b", "", "__EMPTY", undefined)
    fc.assert(
      fc.property(
        fc.array(fc.tuple(column, name), { maxLength: 30 }),
        fc.array(fc.nat(16), { maxLength: 20 }),
        fc.boolean(),
        (header, dataColumns, fill) => {
          const cell = ([c, n]: readonly [number, string | undefined]) => n === undefined ? Cell.empty(c) : Cell.text(c, n)
          // independent reference: valid columns, a stable sort, then the last cell of each run of one column
          const sorted = header.filter(([c]) => Number.isSafeInteger(c) && c >= 0).sort((x, y) => x[0] - y[0])
          const compacted = sorted.filter(([c], i) => sorted[i + 1]?.[0] !== c)
          const data: Row = { index: 1, hidden: false, cells: dataColumns.map((c, i) => Cell.number(c, i)) }
          const options = fill ? { header: "first-row" as const, defval: null } : { header: "first-row" as const }
          const got = recs([{ index: 0, hidden: false, cells: header.map(cell) }, data], options)
          const want = recs([{ index: 0, hidden: false, cells: compacted.map(cell) }, data], options)
          expect(got.map((r) => Object.entries(r))).toEqual(want.map((r) => Object.entries(r)))
        }
      ),
      { numRuns: 1000 }
    )
  })

  it("a data row with two cells in one column takes the last, also an empty one, like the readers' rows", async () => {
    const rows: Array<Row> = [
      { index: 0, hidden: false, cells: [Cell.text(0, "x")] },
      { index: 1, hidden: false, cells: [Cell.number(0, 1), Cell.empty(0)] },
      { index: 2, hidden: false, cells: [Cell.number(0, 9)] }
    ]
    assert.deepStrictEqual(recs(rows, { header: "first-row" }), [{ x: 9 }])
    assert.deepStrictEqual(recs(rows, { header: 0 }), [{ x: 9 }])
    assert.deepStrictEqual(recs(rows.slice(1), { header: ["x"] }), [{ x: 9 }])
    assert.deepStrictEqual(recs(rows, { header: "first-row", defval: null }), [{ x: 9 }])
    assert.deepStrictEqual(recs(rows, { header: "first-row", defval: null, blankRows: true }), [{ x: null }, { x: 9 }])
    assert.deepStrictEqual(recs(rows, { header: "first-row", blankRows: true }), [{}, { x: 9 }])
    // a later value still replaces an earlier one, and an earlier empty cell
    const later: Array<Row> = [rows[0]!, { index: 1, hidden: false, cells: [Cell.empty(0), Cell.number(0, 2)] }]
    assert.deepStrictEqual(recs(later, { header: "first-row" }), [{ x: 2 }])
    // the XLSX reader keeps the last cell of a column, so its rows give the same records
    const bytes = await buildXlsx({
      sheets: [{
        name: "S",
        data: `<row r="1"><c r="A1" t="inlineStr"><is><t>x</t></is></c></row>` +
          `<row r="2"><c r="A2"><v>1</v></c><c r="A2"/></row>` +
          `<row r="3"><c r="A3"><v>9</v></c></row>`
      }]
    })
    const fromFile = await Effect.runPromise(Effect.gen(function*() {
      const wb = yield* Xlsx.read(bytes)
      return Array.from(yield* Stream.runCollect(Spreadsheet.toRecords(Workbook.rows(wb, 0), { header: "first-row" })))
    }))
    assert.deepStrictEqual(fromFile, [{ x: 9 }])
  })

  it("an unnamed column whose last cell in a row is empty takes no __EMPTY key in that row", () => {
    const rows: Array<Row> = [
      { index: 0, hidden: false, cells: [Cell.text(0, "x")] },
      { index: 1, hidden: false, cells: [Cell.text(1, "a"), Cell.empty(1), Cell.number(0, 1)] },
      { index: 2, hidden: false, cells: [Cell.text(2, "b")] }
    ]
    const records = recs(rows, { header: "first-row" })
    assert.deepStrictEqual(records, [{ x: 1 }, { __EMPTY: "b" }])
    // key order stays the order in which the row's columns first appear
    const order: Array<Row> = [
      { index: 0, hidden: false, cells: [Cell.text(0, "x"), Cell.text(1, "y")] },
      { index: 1, hidden: false, cells: [Cell.text(1, "v"), Cell.number(0, 1), Cell.text(1, "w")] }
    ]
    expect(Object.entries(recs(order, { header: "first-row" })[0]!)).toEqual([["y", "w"], ["x", 1]])
  })

  it.effect("defval fills of a row that repeats a named column count against maxRecordFields", () =>
    Effect.gen(function*() {
      // header a, b; the row has two values in column a and none in b: one fill
      const rows: Array<Row> = [
        { index: 0, hidden: false, cells: [Cell.text(0, "a"), Cell.text(1, "b")] },
        { index: 1, hidden: false, cells: [Cell.text(0, "1"), Cell.text(0, "2")] }
      ]
      const ok = yield* Spreadsheet.toRecords(rows, { header: "first-row", defval: 0, limits: { maxRecordFields: 1 } })
      assert.deepStrictEqual(ok, [{ a: "2", b: 0 }])
      const over = yield* Effect.flip(
        Spreadsheet.toRecords(rows, { header: "first-row", defval: 0, limits: { maxRecordFields: 0 } })
      )
      assert(over._tag === "LimitExceeded")
      assert.deepStrictEqual([over.limit, over.max, over.actual], ["maxRecordFields", 0, 1])
      // a value then an empty cell in column a leaves a filled too: two fills
      const emptied: Array<Row> = [rows[0]!, { index: 1, hidden: false, cells: [Cell.text(0, "1"), Cell.empty(0)] }]
      const both = yield* Effect.flip(
        Spreadsheet.toRecords(emptied, { header: "first-row", defval: 0, limits: { maxRecordFields: 1 } })
      )
      assert(both._tag === "LimitExceeded")
      assert.deepStrictEqual([both.limit, both.actual], ["maxRecordFields", 2])
    }))
})

describe("toRecords: work meter", () => {
  it("the namer's key probes go to the work meter in context", async () => {
    const rows = await rowsOf("a,a,a,\n1,2,3,4\n")
    const probes = counter("probes")
    const records = await Effect.runPromise(metered(probes, Stream.runCollect(Spreadsheet.toRecords(Stream.fromIterable(rows), { header: "first-row" }))))
    expect(Array.from(records)).toEqual([{ a: 1, a_1: 2, a_2: 3, __EMPTY: 4 }])
    // a: 1 check; a_1: the check of a and one suffix probe; a_2: the same; __EMPTY: 1 check
    expect(probes.total()).toBe(1 + 2 + 2 + 1)
  })
})
