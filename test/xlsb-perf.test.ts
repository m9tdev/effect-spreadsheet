/**
 * A 200 000-row XLSB streams with bounded work between event-loop turns,
 * in work linear in its size. Checked without wall-clock limits: records
 * and rows per turn as counts; linearity as the work meter's counts (exact
 * whatever the load) from n to 16n rows, in every unit: records read,
 * bytes inflated, characters of the XML parts tokenized. Work the meter
 * doesn't see has a coarse guard on the CPU time from n to 16n rows;
 * scripts/bench/xlsb-rows.ts measures the actual time.
 */
import { Effect, Stream } from "effect"
import * as Result from "effect/Result"
import { describe, expect, it } from "vitest"
import { SLICE_BYTES } from "../src/internal/bytes.ts"
import { NO_STYLES } from "../src/internal/numFmt.ts"
import { sheetDetails, sheetRows } from "../src/internal/xlsb/sheet.ts"
import { open } from "../src/internal/zip/archive.ts"
import type { InflateRaw } from "../src/internal/zip/inflate.ts"
import * as SpreadsheetLimits from "../src/SpreadsheetLimits.ts"
import * as Workbook from "../src/Workbook.ts"
import * as Xlsb from "../src/xlsb/index.ts"
import { counter, counters, metered } from "./helpers/meter.ts"
import * as B from "./helpers/xlsb.ts"
import { countYields } from "./helpers/yields.ts"
import { buildZip } from "./helpers/zip.ts"

const ROWS = 200_000
const SMALL = ROWS / 16
/** 16n rows may take less than this many times 16 x the CPU time of n rows: a coarse guard (see its test). */
const MAX_CPU_SCALING = 4
/** Rounds of interleaved CPU-time measurements at most (the best of each size counts). */
const CPU_ROUNDS = 8
/**
 * Records between two event-loop turns at most: those of two slices (a turn
 * may see the end of one slice's rows and the next slice), of records of
 * at least `MIN_RECORD_BYTES`. The smallest records in these sheets are RK
 * cells (14 bytes with their header; the 300 blanks of every 1024th row are
 * 10, too few to matter): 9 364 records, where a 1 MiB slice would give
 * about 60 000.
 */
const MIN_RECORD_BYTES = 14
/** The reader's slice, 64 KiB: written out, so a reader cutting bigger slices fails here. */
const SLICE = 64 * 1024
const MAX_RECORDS_PER_TURN = 2 * Math.ceil(SLICE / MIN_RECORD_BYTES)

/**
 * Rows of every kind, every 10th hidden: a shared string, an RK number, a
 * real with a date style, an inline string, every 7th row without cells,
 * every 1024th a row of 300 repeated blanks (sorted at its end).
 */
const buildBigXlsb = (rows: number, method: "store" | "deflate") => {
  const body: Array<Uint8Array> = []
  // progress: r up to rows
  for (let r = 0; r < rows; r++) {
    body.push(B.rowHdr(r, r % 10 === 9))
    if (r % 7 === 3) continue
    body.push(B.isst(0, r % 3), B.rk(1, B.rkInt(r)), B.real(2, 46000 + (r % 1000), 1), B.cellSt(3, `row ${r}`))
    if (r % 1024 === 512) body.push(...Array.from({ length: 300 }, (_, k) => B.blank(300 - k)))
  }
  return B.xlsb({ strings: ["alpha", "beta", "gamma"], xfs: [0, 14], method, sheets: [{ name: "Big", part: B.sheetBin(body, { after: [B.mergeCell(0, 1, 0, 1)] }) }] })
}

/**
 * Each size and method is built once per file: building the 200 000-row
 * workbook takes seconds, and the tests only read it. Readers never write to
 * their input, so the tests can share the bytes.
 */
const built = new Map<string, Promise<Uint8Array>>()
const bigXlsb = (rows: number, method: "store" | "deflate" = "deflate"): Promise<Uint8Array> => {
  const key = `${rows} ${method}`
  let bytes = built.get(key)
  if (bytes === undefined) {
    bytes = buildBigXlsb(rows, method)
    built.set(key, bytes)
  }
  return bytes
}

/** CPU time of this process for `repeat` runs, in ms (other processes' load doesn't count, unlike wall time). */
const cpuMs = async (run: () => Promise<unknown>, repeat: number): Promise<number> => {
  const start = process.cpuUsage()
  // progress: k up to repeat
  for (let k = 0; k < repeat; k++) await run()
  const used = process.cpuUsage(start)
  return (used.user + used.system) / 1000
}

describe("xlsb: 200 000 rows", () => {
  for (const method of ["deflate", "store"] as const) {
    it(`stream (${method}) with at most one slice of records between event-loop turns, every hidden row included`, async () => {
      const bytes = await bigXlsb(ROWS, method)
      const wb = await Effect.runPromise(Xlsb.read(bytes))
      let rows = 0
      let hidden = 0
      const records = counter("records")
      const run = await countYields(
        () =>
          Effect.runPromise(metered(
            records,
            Stream.runForEach(Workbook.rows(wb, 0), (row) =>
              Effect.sync(() => {
                rows++
                if (row.hidden) hidden++
              }))
          )),
        records.total
      )
      expect([rows, hidden]).toEqual([ROWS, ROWS / 10])
      expect([B.rk(0, 0).length, SLICE_BYTES]).toEqual([MIN_RECORD_BYTES, SLICE])
      expect(run.maxPerTurn).toBeLessThanOrEqual(MAX_RECORDS_PER_TURN)
      expect(run.yields).toBeGreaterThanOrEqual(ROWS / (SLICE_BYTES / 2))
      // the details pass, on a fresh workbook: after the complete rows read, details give what it kept
      const fresh = await Effect.runPromise(Xlsb.read(bytes))
      const detailRecords = counter("records")
      const details = await countYields(() => Effect.runPromise(metered(detailRecords, Workbook.sheetDetails(fresh, 0))), detailRecords.total)
      expect(details.value.merges).toHaveLength(1)
      expect(detailRecords.total()).toBeGreaterThanOrEqual(ROWS)
      expect(details.maxPerTurn).toBeLessThanOrEqual(MAX_RECORDS_PER_TURN)
    }, 300_000)
  }

  it("a part the decompressor hands over in one piece is still read a slice per turn", async () => {
    const body: Array<Uint8Array> = []
    // progress: r up to ROWS
    for (let r = 0; r < ROWS; r++) body.push(B.rowHdr(r), B.rk(0, B.rkInt(r)))
    const part = B.sheetBin(body)
    const onePiece: InflateRaw = () => {
      let given = false
      return {
        next: async () => {
          if (given) return undefined
          given = true
          return part.slice()
        },
        cancel: () => {}
      }
    }
    const limits = SpreadsheetLimits.defaults
    const archive = Result.getOrThrow(open(await buildZip([{ name: "one.bin", data: part }]), limits, onePiece))
    const entry = archive.find("one.bin")!
    const context = { part: "one.bin", strings: undefined, styles: NO_STYLES, date1904: false, limits }
    let rows = 0
    const records = counter("records")
    const run = await countYields(
      () => Effect.runPromise(metered(records, Stream.runForEach(sheetRows(archive.read(entry, "test"), context), () => Effect.sync(() => void rows++)))),
      records.total
    )
    expect(rows).toBe(ROWS)
    expect(run.maxPerTurn).toBeLessThanOrEqual(MAX_RECORDS_PER_TURN)
    const detailRecords = counter("records")
    const details = await countYields(() => Effect.runPromise(metered(detailRecords, sheetDetails(archive.read(entry, "test"), "one.bin", limits))), detailRecords.total)
    expect(details.maxPerTurn).toBeLessThanOrEqual(MAX_RECORDS_PER_TURN)
  }, 300_000)

  it("read in linear work: 16x the rows take 16x the records", async () => {
    const records = async (rows: number) => {
      const wb = await Effect.runPromise(Xlsb.read(await bigXlsb(rows)))
      const counted = counter("records")
      const out = Array.from(await Effect.runPromise(metered(counted, Stream.runCollect(Workbook.rows(wb, 0)))))
      expect(out.map((r) => r.index)).toEqual(Array.from({ length: rows }, (_, r) => r))
      return counted.total()
    }
    const small = await records(SMALL)
    const big = await records(ROWS)
    expect(big / (16 * small), `16n rows ${big} records, n rows ${small} records`).toBeLessThan(1.01)
  }, 300_000)

  it("read in linear work in every unit: 16x the rows take 16x the work, at most two slices of records per turn", async () => {
    const units = ["bytes", "characters", "records", "codes"] as const
    const work = async (rows: number) => {
      const bytes = await bigXlsb(rows)
      const meter = counters(...units)
      const wb = await Effect.runPromise(metered(meter, Xlsb.read(bytes)))
      await Effect.runPromise(metered(meter, Stream.runDrain(Workbook.rows(wb, 0))))
      // every part inflated at most once, the sheet's included
      const entries = Result.getOrThrow(open(bytes, SpreadsheetLimits.defaults)).entries
      const sheet = entries.find((e) => e.name.endsWith("sheet1.bin"))!.uncompressedSize
      expect(meter.bytes.total()).toBeGreaterThanOrEqual(sheet)
      expect(meter.bytes.total()).toBeLessThanOrEqual(entries.reduce((n, e) => n + e.uncompressedSize, 0))
      // the XML parts (content types, relationships) tokenized about once
      expect(meter.characters.total()).toBeLessThanOrEqual(2 * (meter.bytes.total() - sheet))
      return meter
    }
    const small = await work(SMALL)
    const big = await work(ROWS)
    // the same parts and the same records per row: the rows' text grows
    // with their numbers' digits, the rest stays the same
    expect(big.records.total()).toBeLessThanOrEqual(16 * small.records.total() * 1.01)
    expect([big.characters.total(), big.codes.total()]).toEqual([small.characters.total(), small.codes.total()])
    // every record of the sheet read once: at least 2 per row on average
    expect(big.records.total()).toBeGreaterThan(2 * ROWS)
    expect(big.records.maxPerTurn()).toBeLessThanOrEqual(MAX_RECORDS_PER_TURN)
  }, 300_000)

  // a coarse guard for work the meter doesn't see (a scan that doesn't
  // report to it): the reader's CPU time from n to 16n rows, best of
  // interleaved rounds. Linear code measures about 1.0-1.25 alone and up
  // to 1.8 under load; a reader that walks every row emitted so far every
  // 64 rows 5-5.8, a fully quadratic one about 12. Smaller excesses are
  // scripts/bench/xlsb-rows.ts's to show.
  it(`read in roughly linear time: 16x the rows take less than ${MAX_CPU_SCALING} x 16x the CPU time`, async () => {
    const small = await Effect.runPromise(Xlsb.read(await bigXlsb(SMALL)))
    const big = await Effect.runPromise(Xlsb.read(await bigXlsb(ROWS)))
    const reading = (wb: Workbook.Workbook) => () => Effect.runPromise(Stream.runDrain(Workbook.rows(wb, 0)))
    let smallMs = Infinity
    let bigMs = Infinity
    // progress: r increases up to CPU_ROUNDS; best of each size, interleaved,
    // until the ratio is under the limit (load only makes a run slower)
    for (let r = 0; r < CPU_ROUNDS; r++) {
      // 16 small runs read as many rows as one big run
      if (r % 2 === 0) {
        smallMs = Math.min(smallMs, await cpuMs(reading(small), 32))
        bigMs = Math.min(bigMs, await cpuMs(reading(big), 2))
      } else {
        bigMs = Math.min(bigMs, await cpuMs(reading(big), 2))
        smallMs = Math.min(smallMs, await cpuMs(reading(small), 32))
      }
      if (r >= 2 && bigMs / smallMs < MAX_CPU_SCALING) break
    }
    expect(bigMs / smallMs, `16n rows ${bigMs.toFixed(0)} ms, 16 x n rows ${smallMs.toFixed(0)} ms (CPU)`).toBeLessThan(MAX_CPU_SCALING)
  }, 300_000)
})
