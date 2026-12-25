/** Rows in chunks of a bounded number of cells, with a yield between the pieces of a cut chunk. */
import { Effect, Stream } from "effect"
import { describe, expect, it } from "vitest"
import * as Csv from "../src/csv/index.ts"
import { boundedRows, CHUNK_CELLS } from "../src/internal/rowChunks.ts"
import * as Spreadsheet from "../src/Spreadsheet.ts"
import type { Row } from "../src/Workbook.ts"
import * as Workbook from "../src/Workbook.ts"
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
    const { chunks, turns } = await chunksOf(boundedRows(Stream.fromArrays(...upstream), 100))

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

  it("passes an upstream error on after the rows before it", async () => {
    const before = Array.from({ length: 30 }, (_, k) => row(k, 10))
    const failing = Stream.concat(Stream.fromArrays(before), Stream.fail("boom" as const))
    const seen: Array<Row> = []
    const exit = await Effect.runPromise(Effect.exit(Stream.runForEach(boundedRows(failing, 64), (r) => Effect.sync(() => void seen.push(r)))))
    expect(exit._tag).toBe("Failure")
    expect(seen).toEqual(before)
  })
})

describe("rows of the readers come in bounded chunks", () => {
  // 20 000 lines of 6 fields: a 64 KiB slice completes about 2 000 rows (12 000 cells)
  const line = (i: number) => `${i},b${i},c,${i * 2},e,f\n`
  const text = Array.from({ length: 20_000 }, (_, i) => line(i)).join("")
  const bytes = new TextEncoder().encode(text)
  const bounded = (chunks: ReadonlyArray<ReadonlyArray<Row>>) =>
    chunks.every((chunk) => chunk.length === 1 || chunk.reduce((n, r) => n + cost(r), 0) <= CHUNK_CELLS)

  it("Csv.rows", async () => {
    const { chunks } = await chunksOf(Csv.rows(bytes) as Stream.Stream<Row>)
    expect(chunks.flat().length).toBe(20_000)
    expect(chunks.flat().map((r) => r.index)).toEqual(Array.from({ length: 20_000 }, (_, i) => i))
    expect(bounded(chunks)).toBe(true)
  })

  it("Workbook.rows", async () => {
    const workbook = await Effect.runPromise(Spreadsheet.read(bytes))
    const { chunks } = await chunksOf(Workbook.rows(workbook, 0) as Stream.Stream<Row>)
    expect(chunks.flat().length).toBe(20_000)
    expect(bounded(chunks)).toBe(true)
  })
})
