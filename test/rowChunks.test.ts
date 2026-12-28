/** Rows in chunks of a bounded number of cells, with a yield between the pieces of a cut chunk. */
import { Cause, Effect, Stream } from "effect"
import * as Scheduler from "effect/Scheduler"
import { afterEach, describe, expect, it, vi } from "vitest"
import * as Csv from "../src/csv/index.ts"
import { boundedRows, CHUNK_CELLS, cutsRowsFor, MAX_CELLS, PROBE_CELLS } from "../src/internal/rowChunks.ts"
import type { Row } from "../src/Workbook.ts"
import { yieldNow, yieldsTaken } from "../src/internal/yield.ts"
import { counter, metered } from "./helpers/meter.ts"

/** A row with `cells` number cells. */
const row = (index: number, cells: number): Row => ({
  index,
  hidden: index % 7 === 3,
  cells: Array.from({ length: cells }, (_, column) => ({ _tag: "Number" as const, column, value: index * 1000 + column }))
})

/** What a row costs in a chunk: its cells, at least 1. */
const cost = (r: Row) => Math.max(1, r.cells.length)

/**
 * The chunks of `stream` as they come out, and the yields to the event loop
 * taken while it ran. With `fixed`, under a budget too small to share, where
 * the pieces only follow the bound in cells (see the tests of the
 * consumer's budget below).
 */
const chunksOf = (stream: Stream.Stream<Row>, fixed = false) =>
  Effect.runPromise(Effect.gen(function*() {
    const meter = counter("bytes")
    const collect = Stream.runCollect(Stream.chunks(stream))
    const chunks = yield* metered(meter, fixed ? Effect.provideService(collect, Scheduler.MaxOpsBeforeYield, 64) : collect)
    return { chunks: Array.from(chunks), turns: meter.turns() }
  }))

/**
 * The library's yields seen by a consumer that runs `perRow` on each row,
 * and the times its fiber yielded on its own between two of them (its
 * operation count started over): without setImmediate, each of those is a
 * setTimeout that a hidden tab holds for about a second.
 */
const ownYields = async (stream: Stream.Stream<Row>, perRow: (r: Row) => Effect.Effect<unknown>) => {
  const seen: Array<readonly [ops: number, yields: number]> = []
  const out = await Effect.runPromise(Stream.runCollect(Stream.mapEffect(stream, (r) =>
    Effect.andThen(
      perRow(r),
      Effect.withFiber((fiber) => Effect.sync(() => void seen.push([fiber.currentOpCount, yieldsTaken()])))
    ).pipe(Effect.as(r)))))
  let resets = 0
  for (let k = 1; k < seen.length; k++) {
    if (seen[k]![1] === seen[k - 1]![1] && seen[k]![0] < seen[k - 1]![0]) resets++
  }
  return { rows: Array.from(out), resets, yields: seen[seen.length - 1]![1] - seen[0]![1], seen }
}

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
    const { chunks, turns } = await chunksOf(boundedRows(Stream.fromArrays(...upstream), 100, true), true)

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
    // one yield before each piece after the first of its upstream chunk, and
    // before the first piece of an upstream chunk when it and the pieces
    // handed out since the last yield exceed the bound (this upstream yields never)
    let expected = 0
    let since = 0
    at = 0
    for (const rows of upstream) {
      let left = rows.length
      let first = true
      while (left > 0) {
        const chunk = chunks[at++]!
        const cells = chunk.reduce((n, r) => n + cost(r), 0)
        if (!first || since + cells > 100) {
          expected++
          since = 0
        }
        since += cells
        left -= chunk.length
        first = false
      }
    }
    expect(turns).toBe(expected)
    expect(turns).toBeGreaterThan(chunks.length - upstream.length)
  })

  it("yields between small upstream chunks once they add up past the bound in one turn", async () => {
    // 12 chunks of 30 cells, handed out without a yield between them (as the
    // XLS reader hands out its growing chunks within a turn)
    const upstream = Array.from({ length: 12 }, (_, k) => [row(2 * k, 15), row(2 * k + 1, 15)])
    const seen: Array<number> = []
    let cells = 0
    const { turns } = await Effect.runPromise(Effect.gen(function*() {
      const meter = counter("bytes")
      yield* metered(meter, Stream.runForEachArray(boundedRows(Stream.fromArrays(...upstream), 100, true), (chunk) =>
        Effect.sync(() => {
          // the cells handed out since the last yield, chunk by chunk
          if (meter.turns() !== seen.length) {
            seen.push(cells)
            cells = 0
          }
          cells += chunk.reduce((n, r) => n + cost(r), 0)
        })).pipe(Effect.provideService(Scheduler.MaxOpsBeforeYield, 64)))
      return { turns: meter.turns() }
    }))
    seen.push(cells)
    // 3 chunks (90 cells) fit between two yields, a 4th would pass 100
    expect(seen).toEqual([90, 90, 90, 90])
    expect(turns).toBe(3)
  })

  it("adds no yield when the upstream yields between its chunks", async () => {
    const upstream = Array.from({ length: 12 }, (_, k): readonly [Row, ...Array<Row>] => [row(2 * k, 15), row(2 * k + 1, 15)])
    let i = 0
    // yields through the readers' yield before every chunk after the first
    const pull = Effect.suspend(() => {
      if (i >= upstream.length) return Cause.done()
      const chunk = upstream[i++]!
      return i === 1 ? Effect.succeed(chunk) : Effect.as(yieldNow, chunk)
    })
    const { chunks, turns } = await chunksOf(boundedRows(Stream.fromPull(Effect.succeed(pull)), 100, true))
    expect(chunks).toEqual(upstream)
    expect(turns).toBe(upstream.length - 1)
  })

  it("a piece may hold exactly the bound", async () => {
    const exact = [row(0, 25), row(1, 25), row(2, 25), row(3, 25)]
    const over = [row(4, 50), row(5, 50), row(6, 50)]
    // no probe (see the tests of the consumer's budget below), so the pieces are as big as the bound allows
    const { chunks } = await chunksOf(boundedRows(Stream.fromArrays(exact, over), 100, true, Infinity), true)
    expect(chunks.map((chunk) => chunk.map((r) => r.index))).toEqual([[0, 1, 2, 3], [4, 5], [6]])
  })

  it("hands a row of exactly the bound out without a yield before it", async () => {
    // single-row upstream chunks that each fill the bound: a yield between two of them, none before the first
    const upstream = Array.from({ length: 4 }, (_, k) => [row(k, 100)])
    const { chunks, turns } = await chunksOf(boundedRows(Stream.fromArrays(...upstream), 100, true), true)
    expect(chunks).toEqual(upstream)
    expect(turns).toBe(3)
  })

  it("cuts pieces so that a consumer running Effects per row stays within the fiber's budget between two yields", async () => {
    // one upstream chunk of 20 000 rows (empty or one cell): pieces of up to 1024 rows, more than a consumer
    // spending several operations per row can take before Effect's own yield (2048 operations)
    const rows = Array.from({ length: 20_000 }, (_, k) => row(k, k % 2))
    // the fiber's operation count and the library's yield count, seen at each row
    const seen: Array<readonly [ops: number, yields: number]> = []
    const perRow = (r: Row) =>
      Effect.andThen(
        Effect.andThen(Effect.void, Effect.void),
        Effect.withFiber((fiber) => Effect.sync(() => void seen.push([fiber.currentOpCount, yieldsTaken()])))
      ).pipe(Effect.as(r))
    const out = await Effect.runPromise(Stream.runCollect(Stream.mapEffect(boundedRows(Stream.fromArrays(rows), CHUNK_CELLS, true), perRow)))
    expect(Array.from(out)).toEqual(rows)
    // between two of the library's yields the count only grows: the fiber never passed its budget and yielded on
    // its own (which, without setImmediate, is a setTimeout that a hidden tab holds for about a second)
    let resets = 0
    for (let k = 1; k < seen.length; k++) {
      if (seen[k]![1] === seen[k - 1]![1] && seen[k]![0] < seen[k - 1]![0]) resets++
    }
    expect(resets).toBe(0)
    // and the library yielded more often than once per 1024 rows to keep it so
    expect(seen[seen.length - 1]![1] - seen[0]![1]).toBeGreaterThan(rows.length / CHUNK_CELLS)
  })

  it("hands a consumer that drains the rows pieces up to the grown bound, after a first probe", async () => {
    // 2 000 rows of 32 cells (64 000 cells) in one upstream chunk: draining costs a few operations per piece,
    // whatever its size
    const rows = Array.from({ length: 2_000 }, (_, k) => row(k, 32))
    const { chunks, turns } = await chunksOf(boundedRows(Stream.fromArrays(rows), CHUNK_CELLS, true))
    expect(chunks.flat()).toEqual(rows)
    const sizes = chunks.map((chunk) => chunk.reduce((n, r) => n + cost(r), 0))
    // the probe first (one row: it holds at least one), then pieces as big as MAX_CELLS allows, never more
    expect(sizes[0]).toBe(PROBE_CELLS)
    expect(Math.max(...sizes)).toBe(MAX_CELLS)
    // a piece reads fewer operations per cell than the probe (its own operations spread over more cells):
    // that is not taken for a yield of the fiber's own, so after at most one more probe the pieces stay whole
    // (and the last piece, the rest)
    expect(sizes.slice(1, -1).filter((n) => n < MAX_CELLS).length).toBeLessThanOrEqual(3)
    expect(turns).toBeLessThanOrEqual(Math.ceil((rows.length * 32) / MAX_CELLS) + 1)
  })

  it("counts each row as wide as the rows it measured the consumer on, so narrower rows don't overrun the budget", async () => {
    // a consumer of a few operations per row, measured on rows of 16 cells, then 20 000 empty rows in the same
    // upstream chunk: at its cost per cell on the wide rows, a piece of empty rows as big in cells would pass
    // the fiber's budget several times
    const rows = Array.from({ length: 24_000 }, (_, k) => row(k, k < 4_000 ? 16 : 0))
    const { rows: out, resets, seen } = await ownYields(boundedRows(Stream.fromArrays(rows), CHUNK_CELLS, true), () => Effect.void)
    expect(out).toEqual(rows)
    expect(resets).toBe(0)
    // and the wide rows still came in pieces of more than twice CHUNK_CELLS cells
    expect(seen[3_999]![1] - seen[0]![1]).toBeLessThan((4_000 * 16) / CHUNK_CELLS / 2)
  })

  it("counts each row of a later upstream chunk as wide as the rows the consumer was measured on", async () => {
    // a draining consumer measured on rows of 32 cells, then an upstream chunk of empty rows: its first piece
    // holds as many rows as MAX_CELLS cells of 32-cell rows, then the measure on the empty rows lets it grow
    const wide = Array.from({ length: 2_000 }, (_, k) => row(k, 32))
    const empty = Array.from({ length: 5_000 }, (_, k) => row(2_000 + k, 0))
    const { chunks } = await chunksOf(boundedRows(Stream.fromArrays(wide, empty), CHUNK_CELLS, true))
    expect(chunks.flat()).toEqual([...wide, ...empty])
    const after = chunks.filter((chunk) => chunk[0]!.index >= 2_000).map((chunk) => chunk.length)
    expect(after).toEqual([MAX_CELLS / 32, 5_000 - MAX_CELLS / 32])
  })

  it("keeps the pieces within 75% of the budget once the measure catches up with a consumer that got costlier", async () => {
    // 3 operations per row of 4 cells, then 4: not enough for the fiber to pass its budget on the piece of the
    // change, so only the measure of whole pieces can shrink the pieces
    const rows = Array.from({ length: 30_000 }, (_, k) => row(k, 4))
    const perRow = (r: Row) => r.index < 10_000 ? Effect.void : Effect.andThen(Effect.void, Effect.void)
    const { rows: out, resets, seen } = await ownYields(boundedRows(Stream.fromArrays(rows), CHUNK_CELLS, true), perRow)
    expect(out).toEqual(rows)
    expect(resets).toBe(0)
    // the fiber's count between two library yields, from a few pieces after the change on
    const counts = seen.slice(12_000).map(([ops]) => ops)
    expect(Math.max(...counts)).toBeLessThan(0.75 * 2048)
  })

  it("after one costly row made the fiber yield on its own, measures the consumer again", async () => {
    // an Effect per cell on rows of 8 cells, and one row that runs about 3 000 operations: the fiber yields on
    // its own there once, and the probe after it reads the consumer's cost again
    const rows = Array.from({ length: 6_000 }, (_, k) => row(k, 8))
    const perRow = (r: Row) =>
      r.index === 3_000
        ? Effect.forEach(Array.from({ length: 1_000 }), () => Effect.void, { discard: true })
        : Effect.forEach(r.cells, () => Effect.void, { discard: true })
    const { rows: out, resets } = await ownYields(boundedRows(Stream.fromArrays(rows), CHUNK_CELLS, true), perRow)
    expect(out).toEqual(rows)
    expect(resets).toBe(1)
  })

  it("takes a probe that reads far more than a piece before as a sign of the fiber's own yield, not of a cheaper consumer", async () => {
    // a consumer cheap on the first rows (about 3 operations per row of 16 cells), then 6 times as costly: the
    // piece that holds the change passes the budget, and its count, started over, reads low
    const rows = Array.from({ length: 8_000 }, (_, k) => row(k, 16))
    const costly = Effect.andThen(Effect.andThen(Effect.void, Effect.void), Effect.andThen(Effect.void, Effect.void))
    const perRow = (r: Row) => r.index < 2_000 ? Effect.void : Effect.andThen(costly, costly)
    const { rows: out, resets } = await ownYields(boundedRows(Stream.fromArrays(rows), CHUNK_CELLS, true), perRow)
    expect(out).toEqual(rows)
    // the change costs the one piece that holds it; after the probe, pieces fit the new cost
    expect(resets).toBeLessThanOrEqual(3)
  })

  it("hands bigger pieces once the consumer spends fewer operations per row", async () => {
    // 10 000 rows at a cost of about 13 operations each, then 10 000 at about 9: pieces grow by the measure,
    // so the second half takes fewer yields than the first
    const rows = Array.from({ length: 20_000 }, (_, k) => row(k, k % 2))
    const marks: Array<number> = []
    const perRow = (r: Row) => {
      if (r.index === 0 || r.index === 10_000 || r.index === 19_999) marks.push(yieldsTaken())
      const work = r.index < 10_000 ? Effect.andThen(Effect.andThen(Effect.void, Effect.void), Effect.void) : Effect.void
      return Effect.as(work, r)
    }
    await Effect.runPromise(Stream.runDrain(Stream.mapEffect(boundedRows(Stream.fromArrays(rows), CHUNK_CELLS, true), perRow)))
    const [first, second] = [marks[1]! - marks[0]!, marks[2]! - marks[1]!]
    expect(second).toBeLessThan(0.85 * first)
  })

  it("leaves the pieces as big as the bound under a budget too small to share", async () => {
    // a consumer of several operations per row, under a budget of 64 operations (the fiber yields every few rows)
    const rows = Array.from({ length: 5_000 }, (_, k) => row(k, 1))
    const perRow = (r: Row) => Effect.andThen(Effect.andThen(Effect.void, Effect.void), Effect.succeed(r))
    const before = yieldsTaken()
    const out = await Effect.runPromise(
      Stream.runCollect(Stream.mapEffect(boundedRows(Stream.fromArrays(rows), CHUNK_CELLS, true), perRow)).pipe(
        Effect.provideService(Scheduler.MaxOpsBeforeYield, 64)
      )
    )
    expect(Array.from(out)).toEqual(rows)
    // one yield before each piece after the first, as without a budget to share: pieces of 1024 cells
    expect(yieldsTaken() - before).toBe(Math.ceil(rows.length / CHUNK_CELLS) - 1)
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
  const bounded = (chunks: ReadonlyArray<ReadonlyArray<Row>>, most: number) =>
    chunks.every((chunk) => chunk.length === 1 || chunk.reduce((n, r) => n + cost(r), 0) <= most)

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
    /** The chunks as a consumer with an Effect per cell gets them. */
    const perCell = (rows: Stream.Stream<Row, unknown>) => {
      const chunks: Array<ReadonlyArray<Row>> = []
      return Effect.as(
        Stream.runForEachArray(rows, (chunk) => {
          chunks.push(chunk)
          return Effect.forEach(chunk, (r) => Effect.forEach(r.cells, () => Effect.void, { discard: true }), { discard: true })
        }),
        chunks
      )
    }
    const workbook = await run(lib.Spreadsheet.read(bytes))
    const drained = [
      Array.from(await run(Stream.runCollect(Stream.chunks(lib.Csv.rows(bytes))))),
      Array.from(await run(Stream.runCollect(Stream.chunks(lib.Workbook.rows(workbook, 0)))))
    ]
    const costly = [await run(perCell(lib.Csv.rows(bytes))), await run(perCell(lib.Workbook.rows(workbook, 0)))]
    for (const chunks of [...drained, ...costly]) {
      expect(chunks.flat().map((r) => r.index)).toEqual(Array.from({ length: 20_000 }, (_, i) => i))
      expect(bounded(chunks, MAX_CELLS)).toBe(true)
    }
    // drained: about one chunk per 64 KiB slice (about 6), as in Node, plus the first probe's
    for (const chunks of drained) expect(chunks.length).toBeLessThan(20)
    // an Effect per cell: cut to the budget, far more chunks than slices
    for (const chunks of costly) {
      expect(bounded(chunks, CHUNK_CELLS * 2)).toBe(true)
      expect(chunks.length).toBeGreaterThan(100)
    }
  })

  it("in Node they come as the reader makes them: one chunk per 64 KiB slice", async () => {
    const chunks = Array.from(await Effect.runPromise(Stream.runCollect(Stream.chunks(Csv.rows(bytes)))))
    expect(chunks.flat().length).toBe(20_000)
    expect(chunks.length).toBeLessThan(20)
  })
})
