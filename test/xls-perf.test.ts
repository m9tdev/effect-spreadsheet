/**
 * A 65 536-row XLS (BIFF8's maximum) streams with bounded work between
 * event-loop turns, in work linear in its size. Checked without wall-clock
 * limits: the rows and cells per turn as counts; linearity as the work
 * meter's counts (exact whatever the load) from n to 16n rows: the reader's
 * own steps, and the compound-file sectors and globals batches of the read.
 * Work the meter doesn't see has a coarse guard on the CPU time from n to
 * 16n rows; scripts/bench/xls-rows.ts measures the actual time.
 */
import { Effect, Stream } from "effect"
import { describe, expect, it } from "vitest"
import { BATCH_CELLS, BATCH_RECORDS } from "../src/internal/xls/sheet.ts"
import * as Workbook from "../src/Workbook.ts"
import * as Xls from "../src/xls/index.ts"
import { bigXls } from "./helpers/big-xls.ts"
import { counter, counters, metered } from "./helpers/meter.ts"
import * as X from "./helpers/xls.ts"
import { countYields } from "./helpers/yields.ts"

const ROWS = 65_536
const SMALL = ROWS / 16
/** Work for 16n rows over 16 x the work for n rows: exact, so only rounding room. */
const MAX_STEP_SCALING = 1.01
/** 16n rows may take less than this many times 16 x the CPU time of n rows: a coarse guard (see its test). */
const MAX_CPU_SCALING = 4
/** Rounds of interleaved CPU-time measurements at most (the best of each size counts). */
const CPU_ROUNDS = 8

/** Drains a sheet's rows: event-loop turns, and the most reader steps between two of them. */
const drainSteps = (wb: Workbook.Workbook, sheet: number) => {
  const steps = counter("steps")
  return countYields(() => Effect.runPromise(metered(steps, Stream.runDrain(Workbook.rows(wb, sheet)))), steps.total)
}

/** One RK cell per row, no ROW records: the least work per row, so extra work per row shows most. */
const leanXls = (rows: number) => X.xls({ sheets: [{ name: "Lean", records: Array.from({ length: rows }, (_, r) => X.rk(r, 0, 0, X.rkInt(r))) }] })

/**
 * Rows of every kind: ROW records (every 10th hidden) with one cell, every
 * 7th row ROW-only, every 32nd row's cells continued after a later row
 * (merged rows), a few wide rows of repeated columns (compacted).
 */
const mixedXls = (rows: number) => {
  const records: Array<Uint8Array> = []
  // progress: r up to rows
  for (let r = 0; r < rows; r++) {
    records.push(X.row(r, r % 10 === 9))
    if (r % 7 !== 3) records.push(X.rk(r, 1, 0, X.rkInt(r)))
    if (r % 32 === 31) records.push(X.number(r - 16, 0, 0, r))
    if (r % 1024 === 512) records.push(X.mulBlank(r, 10, new Array(300).fill(0)), X.mulBlank(r, 5, new Array(300).fill(0)))
  }
  return X.xls({ sheets: [{ name: "Mixed", records }] })
}

/** CPU time of this process for `repeat` runs, in ms (other processes' load doesn't count, unlike wall time). */
const cpuMs = async (run: () => Promise<unknown>, repeat: number): Promise<number> => {
  const start = process.cpuUsage()
  // progress: k up to repeat
  for (let k = 0; k < repeat; k++) await run()
  const used = process.cpuUsage(start)
  return (used.user + used.system) / 1000
}

describe("xls: 65 536 rows", () => {
  it("stream with bounded rows between event-loop turns", async () => {
    const wb = await Effect.runPromise(Xls.read(bigXls(ROWS)))
    let rows = 0
    let hidden = 0
    let cells = 0
    const run = await countYields(
      () =>
        Effect.runPromise(Stream.runForEach(Workbook.rows(wb, 0), (row) =>
          Effect.sync(() => {
            rows++
            cells += row.cells.length
            if (row.hidden) hidden++
          }))),
      () => rows
    )
    expect(rows).toBe(ROWS)
    expect(hidden).toBe(Math.floor(ROWS / 10))
    expect(cells).toBe(4 * ROWS)
    // a chunk of rows has at most BATCH_RECORDS rows (and the turn that
    // takes it may follow one that took the previous chunk's last rows)
    expect(run.maxPerTurn).toBeLessThanOrEqual(2 * BATCH_RECORDS)
    expect(run.yields).toBeGreaterThanOrEqual((5 * ROWS) / BATCH_RECORDS / 2)
    expect((await Effect.runPromise(Workbook.sheetDetails(wb, 0))).merges).toEqual([])
  }, 300_000)

  it("stream wide rows (MULBLANK) with bounded cells between event-loop turns", async () => {
    // 64 rows of 16 384 empty cells, 4 MULBLANK records each: few records, many cells
    const xfs = new Array<number>(4096).fill(0)
    const records = Array.from({ length: 64 }, (_, r) => [0, 1, 2, 3].map((k) => X.mulBlank(r, 4096 * k, xfs))).flat()
    // and 48 of them all waiting for a last cell of row 0 at the end (one
    // record out of place): they come out in chunks
    const wb = await Effect.runPromise(Xls.read(X.xls({
      sheets: [{ name: "Wide", records }, { name: "Waiting", records: [...records.slice(0, 4 * 48), X.number(0, 0, 0, 1)] }]
    })))
    for (const [sheet, rows] of [[0, 64], [1, 48]] as const) {
      let cells = 0
      const run = await countYields(
        () => Effect.runPromise(Stream.runForEach(Workbook.rows(wb, sheet), (row) => Effect.sync(() => void (cells += row.cells.length)))),
        () => cells
      )
      expect(cells).toBe(rows * 16_384)
      // a chunk ends once it passes BATCH_CELLS; a row has at most 16 384 cells
      expect(run.maxPerTurn, `sheet ${sheet}`).toBeLessThanOrEqual(BATCH_CELLS + 16_384)
      expect(run.yields).toBeGreaterThanOrEqual((rows * 16_384) / (BATCH_CELLS + 16_384))
    }
    // and so does reading: a batch ends once its cells pass BATCH_CELLS (a
    // MULBLANK adds at most 4 109), a step per cell plus a few per record and row
    const steps = await drainSteps(wb, 0)
    expect(steps.maxPerTurn).toBeLessThanOrEqual(BATCH_CELLS + 4109 + 4 * BATCH_RECORDS)
  }, 300_000)

  it("sorting unsorted rows counts towards a batch: bounded steps per turn", async () => {
    // rows of 32 768 cells in two passes over 16 384 columns (unsorted, not
    // compacted while read), each sorted when it ends: one sheet with each
    // row closed in turn, one with 30 rows all ending at once (row 0 last);
    // and one row of 16 passes, compacted while read every 16 384 cells
    const xfs = new Array<number>(4096).fill(0)
    const wideRow = (r: number) => [0, 1, 2, 3, 0, 1, 2, 3].map((k) => X.mulBlank(r, 4096 * k, xfs))
    const oneByOne = Array.from({ length: 40 }, (_, r) => wideRow(r)).flat()
    const together = [X.blank(0, 0, 0), ...Array.from({ length: 30 }, (_, r) => wideRow(r + 1)).flat(), X.blank(0, 1, 0)]
    const repeated = Array.from({ length: 8 }, () => wideRow(0)).flat()
    const wb = await Effect.runPromise(Xls.read(X.xls({
      sheets: [{ name: "One by one", records: oneByOne }, { name: "Together", records: together }, { name: "Repeated", records: repeated }]
    })))
    for (const sheet of [0, 1, 2]) {
      const steps = await drainSteps(wb, sheet)
      // a batch: BATCH_CELLS of reading and sorting, then at most one more
      // record (4 109 cells) or one more row sorted (32 768), plus a few
      // steps per record and row
      expect(steps.maxPerTurn, `sheet ${sheet}`).toBeLessThanOrEqual(BATCH_CELLS + 32_768 + 4109 + 4 * BATCH_RECORDS)
    }
  }, 300_000)

  it("ROW records without cells count towards a batch: bounded steps per turn, each row queued once", async () => {
    // a flood of ROW records only (rows 0-65 535, 16 times over), one blob of 20-byte records
    const size = X.row(0).length
    const flood = new Uint8Array(16 * ROWS * size)
    // progress: r up to 16 x ROWS
    for (let r = 0; r < 16 * ROWS; r++) flood.set(X.row(r % ROWS, r % 10 === 9), r * size)
    // every row declared by a ROW record, then the cells of the last two
    // rows (16 384 each): the 65 534 ROW-only rows before them come out
    // when the first is complete, after a batch of its cells
    const xfs = new Array<number>(4096).fill(0)
    const waiting = [
      ...Array.from({ length: ROWS }, (_, r) => X.row(r)),
      ...[ROWS - 2, ROWS - 1].flatMap((r) => [0, 1, 2, 3].map((k) => X.mulBlank(r, 4096 * k, xfs)))
    ]
    const wb = await Effect.runPromise(Xls.read(X.xls({ sheets: [{ name: "Flood", records: [flood] }, { name: "Waiting", records: waiting }] })))
    for (const sheet of [0, 1]) {
      let rows = 0
      let inOrder = 0
      const counted = counter("steps")
      const steps = await countYields(
        () =>
          Effect.runPromise(metered(
            counted,
            Stream.runForEach(Workbook.rows(wb, sheet), (row) =>
              Effect.sync(() => {
                if (row.index === rows++) inOrder++
              }))
          )),
        counted.total
      )
      expect([rows, inOrder], `sheet ${sheet}`).toEqual([ROWS, ROWS])
      // a batch: BATCH_CELLS of cells read and rows emitted, then at most
      // one more record (4 109 cells), plus a few steps per record and row
      expect(steps.maxPerTurn, `sheet ${sheet}`).toBeLessThanOrEqual(BATCH_CELLS + 4109 + 4 * BATCH_RECORDS)
      // the flood: a step to index each record, about two per row out
      if (sheet === 0) expect(counted.total()).toBeLessThan(2 * 16 * ROWS + 3 * ROWS)
    }
  }, 300_000)

  it("read in linear work: 16x the rows take 16x the reader's steps", async () => {
    const steps = async (rows: number) => {
      const wb = await Effect.runPromise(Xls.read(mixedXls(rows)))
      const counted = counter("steps")
      const out = Array.from(await Effect.runPromise(metered(counted, Stream.runCollect(Workbook.rows(wb, 0)))))
      expect(out.map((r) => r.index)).toEqual(Array.from({ length: rows }, (_, r) => r))
      return counted.total()
    }
    const small = await steps(SMALL)
    const big = await steps(ROWS)
    // a few steps per record: scan, read, cell, row, queue
    expect(small / (SMALL * 2.2)).toBeLessThan(8)
    expect(big / (16 * small), `16n rows ${big} steps, n rows ${small} steps`).toBeLessThan(MAX_STEP_SCALING)
  }, 300_000)

  it("read in linear work in every unit: 16x the rows take 16x the work, at most a batch of steps per turn", async () => {
    const work = async (rows: number) => {
      const meter = counters("sectors", "batches", "steps", "codes")
      const wb = await Effect.runPromise(metered(meter, Xls.read(leanXls(rows))))
      await Effect.runPromise(metered(meter, Stream.runDrain(Workbook.rows(wb, 0))))
      return meter
    }
    const small = await work(SMALL)
    const big = await work(ROWS)
    // progress: one unit per iteration
    for (const unit of ["sectors", "batches", "steps", "codes"] as const) {
      expect(big[unit].total(), unit).toBeLessThanOrEqual(16 * small[unit].total() * MAX_STEP_SCALING)
    }
    // a sector per 512 bytes of the file, and a few steps per record
    expect(small.sectors.total()).toBeGreaterThan((14 * SMALL) / 512)
    expect(big.steps.total()).toBeGreaterThan(ROWS)
    expect(big.steps.total()).toBeLessThan(8 * ROWS)
    expect(big.steps.maxPerTurn()).toBeLessThanOrEqual(BATCH_CELLS + 4109 + 4 * BATCH_RECORDS)
  }, 300_000)

  // a coarse guard for work the meter doesn't see (a scan that doesn't
  // report to it): the reader's CPU time from n to 16n rows, best of
  // interleaved rounds. Linear code measures about 1.0-1.25 alone and up
  // to 1.8 under load; a reader that walks every row emitted so far every
  // 64 rows 5-5.8, a fully quadratic one about 12. Smaller excesses are
  // scripts/bench/xls-rows.ts's to show.
  it(`read in roughly linear time: 16x the rows take less than ${MAX_CPU_SCALING} x 16x the CPU time`, async () => {
    const small = await Effect.runPromise(Xls.read(leanXls(SMALL)))
    const big = await Effect.runPromise(Xls.read(leanXls(ROWS)))
    const reading = (wb: Workbook.Workbook) => () => Effect.runPromise(Stream.runDrain(Workbook.rows(wb, 0)))
    let smallMs = Infinity
    let bigMs = Infinity
    // progress: r increases up to CPU_ROUNDS; best of each size, interleaved,
    // until the ratio is under the limit (load only makes a run slower)
    for (let r = 0; r < CPU_ROUNDS; r++) {
      // 16 small runs read as many rows as one big run
      if (r % 2 === 0) {
        smallMs = Math.min(smallMs, await cpuMs(reading(small), 64))
        bigMs = Math.min(bigMs, await cpuMs(reading(big), 4))
      } else {
        bigMs = Math.min(bigMs, await cpuMs(reading(big), 4))
        smallMs = Math.min(smallMs, await cpuMs(reading(small), 64))
      }
      if (r >= 2 && bigMs / smallMs < MAX_CPU_SCALING) break
    }
    expect(bigMs / smallMs, `16n rows ${bigMs.toFixed(0)} ms, 16 x n rows ${smallMs.toFixed(0)} ms (CPU)`).toBeLessThan(MAX_CPU_SCALING)
  }, 300_000)
})
