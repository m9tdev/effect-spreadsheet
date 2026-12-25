/** Rows in chunks of a bounded number of cells, with a yield between the pieces of a cut chunk. */
import { Effect, Stream } from "effect"
import { afterEach, describe, expect, it, vi } from "vitest"
import * as Csv from "../src/csv/index.ts"
import { boundedRows, CHUNK_CELLS, cutsRowsFor } from "../src/internal/rowChunks.ts"
import type { Row } from "../src/Workbook.ts"
import { counter, metered } from "./helpers/meter.ts"

/** A row with `cells` number cells. */
const row = (index: number, cells: number): Row => ({
  index,
  hidden: index % 7 === 3,
  cells: Array.from({ length: cells }, (_, column) => ({ _tag: "Number" as const, column, value: index * 1000 + column }))
})

/** What a row costs in a chunk: its cells, at least 1. */
const cost = (r: Row) => Math.max(1, r.cells.length)

/** The chunks of `stream` as they come out, and the yields to the event loop taken while it ran. */
const chunksOf = (stream: Stream.Stream<Row>) =>
  Effect.runPromise(Effect.gen(function*() {
    const meter = counter("bytes")
    const chunks = yield* metered(meter, Stream.runCollect(Stream.chunks(stream)))
    return { chunks: Array.from(chunks), turns: meter.turns() }
  }))

describe("boundedRows", () => {
  it("cuts big chunks at the cell bound, keeps every row in order, and yields before each later piece", async () => {
    // upstream chunks: one under the bound, one far over it (with empty rows,
    // which count 1 each), one that is a single row wider than the bound
    let index = 0
    const next = (cells: number) => row(index++, cells)
    const small = [next(3), next(4)]
    const big = [...Array.from({ length: 40 }, (_, k) => next(k % 5 === 0 ? 0 : 9))]
    const wide = [next(250)]
    const tail = [next(30), next(30), next(30), next(30)]
    const upstream = [small, big, wide, tail]
    const { chunks, turns } = await chunksOf(boundedRows(Stream.fromArrays(...upstream), 100, true))

    // the same rows, same order, nothing lost or repeated at a cut
    expect(chunks.flat()).toEqual(upstream.flat())
    // each chunk holds at most 100 cells, or a single row
    for (const chunk of chunks) {
      expect(chunk.length === 1 || chunk.reduce((n, r) => n + cost(r), 0) <= 100).toBe(true)
    }
    // the pieces are as full as the bound allows: a piece and the next row of its upstream chunk exceed it
    let at = 0
    for (const rows of upstream) {
      let left = rows.length
      while (left > 0) {
        const chunk = chunks[at++]!
        left -= chunk.length
        if (left > 0) expect(chunk.reduce((n, r) => n + cost(r), 0) + cost(rows[rows.length - left]!)).toBeGreaterThan(100)
      }
      expect(left).toBe(0)
    }
    expect(chunks.length).toBe(at)
    // an upstream chunk within the bound comes out as is
    expect(chunks[0]).toBe(small)
    // one yield before each piece after the first of its upstream chunk (this upstream yields never)
    expect(turns).toBe(chunks.length - upstream.length)
  })

  it("a piece may hold exactly the bound", async () => {
    const exact = [row(0, 25), row(1, 25), row(2, 25), row(3, 25)]
    const over = [row(4, 50), row(5, 50), row(6, 50)]
    const { chunks } = await chunksOf(boundedRows(Stream.fromArrays(exact, over), 100, true))
    expect(chunks.map((chunk) => chunk.map((r) => r.index))).toEqual([[0, 1, 2, 3], [4, 5], [6]])
  })

    it("passes an upstream error on after the rows before it", async () => {
    const before = Array.from({ length: 30 }, (_, k) => row(k, 10))
    const failing = Stream.concat(Stream.fromArrays(before), Stream.fail("boom" as const))
    const seen: Array<Row> = []
    const exit = await Effect.runPromise(Effect.exit(Stream.runForEach(boundedRows(failing, 64, true), (r) => Effect.sync(() => void seen.push(r)))))
    expect(exit._tag).toBe("Failure")
    expect(seen).toEqual(before)
  })
})

describe("where rows are cut", () => {
  it("only where the runtime has no setImmediate", () => {
    expect(cutsRowsFor({})).toBe(true)
    expect(cutsRowsFor({ setImmediate: undefined })).toBe(true)
    expect(cutsRowsFor({ setImmediate: () => {} })).toBe(false)
    // Node has it: its rows come as the readers make them
    expect(cutsRowsFor(globalThis)).toBe(false)
  })

  it("with cut off, the stream is passed on as it is", () => {
    const rows = Stream.fromArrays([row(0, 5000)], [row(1, 5000)])
    expect(boundedRows(rows, 100, false)).toBe(rows)
  })
})

describe("rows of the readers come in bounded chunks where there is no setImmediate", () => {
  // 20 000 lines of 6 fields: a 64 KiB slice completes about 2 000 rows (12 000 cells)
  const line = (i: number) => `${i},b${i},c,${i * 2},e,f\n`
  const bytes = new TextEncoder().encode(Array.from({ length: 20_000 }, (_, i) => line(i)).join(""))
  const bounded = (chunks: ReadonlyArray<ReadonlyArray<Row>>) =>
    chunks.every((chunk) => chunk.length === 1 || chunk.reduce((n, r) => n + cost(r), 0) <= CHUNK_CELLS)

  /** The library loaded afresh in a runtime without setImmediate, as in a browser. */
  const withoutSetImmediate = async () => {
    vi.stubGlobal("setImmediate", undefined)
    vi.resetModules()
    return {
      Csv: await import("../src/csv/index.ts"),
      Spreadsheet: await import("../src/Spreadsheet.ts"),
      Workbook: await import("../src/Workbook.ts")
    }
  }
  afterEach(() => {
    vi.unstubAllGlobals()
    vi.resetModules()
  })

  it("Csv.rows and Workbook.rows", async () => {
    const lib = await withoutSetImmediate()
    const run = <A>(effect: Effect.Effect<A, unknown>) => Effect.runPromise(effect)
    const fromCsv = Array.from(await run(Stream.runCollect(Stream.chunks(lib.Csv.rows(bytes)))))
    const workbook = await run(lib.Spreadsheet.read(bytes))
    const fromWorkbook = Array.from(await run(Stream.runCollect(Stream.chunks(lib.Workbook.rows(workbook, 0)))))
    for (const chunks of [fromCsv, fromWorkbook]) {
      expect(chunks.flat().map((r) => r.index)).toEqual(Array.from({ length: 20_000 }, (_, i) => i))
      expect(bounded(chunks)).toBe(true)
      // cut: far more chunks than the 64 KiB slices (about 6)
      expect(chunks.length).toBeGreaterThan(100)
    }
  })

  it("in Node they come as the reader makes them: one chunk per 64 KiB slice", async () => {
    const chunks = Array.from(await Effect.runPromise(Stream.runCollect(Stream.chunks(Csv.rows(bytes)))))
    expect(chunks.flat().length).toBe(20_000)
    expect(chunks.length).toBeLessThan(20)
  })
})
