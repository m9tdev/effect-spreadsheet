/**
 * PLAN.md performance check: a 200 000-row XLSX streams with bounded work
 * between event-loop turns, in work linear in its size. Both are checked
 * on counts, never on the clock: rows between turns of the event loop, and
 * the work meter's counts (bytes inflated and characters tokenized, in
 * total and between two of the reader's yields). scripts/bench/xlsx-rows.ts
 * measures the actual time and pauses.
 */
import { Effect, Stream } from "effect"
import * as Result from "effect/Result"
import { describe, expect, it } from "vitest"
import * as Cell from "../src/Cell.ts"
import { SLICE_BYTES } from "../src/internal/bytes.ts"
import { NO_STYLES } from "../src/internal/numFmt.ts"
import { sheetRows } from "../src/internal/xlsx/sheet.ts"
import { open } from "../src/internal/zip/archive.ts"
import type { InflateRaw } from "../src/internal/zip/inflate.ts"
import * as SpreadsheetLimits from "../src/SpreadsheetLimits.ts"
import * as Workbook from "../src/Workbook.ts"
import * as Xlsx from "../src/xlsx/index.ts"
import { bigXlsx, MIN_ROW_BYTES } from "./helpers/big-xlsx.ts"
import { counters, metered } from "./helpers/meter.ts"
import { countYields, longestGap } from "./helpers/yields.ts"
import { xlsx } from "./helpers/xlsx.ts"
import { buildZip } from "./helpers/zip.ts"

/** The most bytes of sheet XML one pull handles: one inflated or stored piece. */
const PIECE_BYTES = 64 * 1024
const ROWS = 200_000
/**
 * Characters the XML tokenizer examines per byte of the part at most: it
 * looks at each character once, and at those of a tag's name and
 * attributes once more (1.78 on this sheet).
 */
const CHARACTERS_PER_BYTE = 2

/** The bytes of a part, as the archive hands them out. */
const partBytes = async (stream: Stream.Stream<Uint8Array, unknown>): Promise<number> =>
  Array.from(await Effect.runPromise(Stream.runCollect(stream))).reduce((n, piece) => n + piece.length, 0)

describe("xlsx: 200 000 rows", () => {
  it("stream with at most one piece of rows between event-loop turns, in linear work", async () => {
    const bytes = await bigXlsx(ROWS)
    const wb = await Effect.runPromise(Xlsx.read(bytes))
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
    expect(hidden).toBe(ROWS / 10)
    expect(cells).toBe(4 * ROWS)
    // the work between two turns is at most one piece of XML worth of rows
    const perPiece = Math.ceil(PIECE_BYTES / MIN_ROW_BYTES) + 1
    expect(run.maxPerTurn).toBeLessThanOrEqual(perPiece)
    expect(run.yields).toBeGreaterThanOrEqual(ROWS / perPiece)

    // linear, on the work meter: every byte of the part inflated once and
    // tokenized about once; and at most one piece of it between two yields
    const archive = Result.getOrThrow(open(bytes, SpreadsheetLimits.defaults))
    const size = await partBytes(archive.read(archive.find("xl/worksheets/sheet1.xml")!, "test"))
    const work = counters("bytes", "characters")
    await Effect.runPromise(metered(work, Stream.runDrain(Workbook.rows(wb, 0))))
    expect(work.bytes.total()).toBe(size)
    expect(work.characters.total()).toBeGreaterThanOrEqual(size)
    expect(work.characters.total()).toBeLessThanOrEqual(CHARACTERS_PER_BYTE * size)
    expect(work.bytes.maxPerTurn()).toBeLessThanOrEqual(PIECE_BYTES)
    expect(work.characters.maxPerTurn()).toBeLessThanOrEqual(CHARACTERS_PER_BYTE * PIECE_BYTES)
    expect(work.characters.turns()).toBeGreaterThanOrEqual(size / PIECE_BYTES)

    // and the details pass over the same sheet, alike (it passes over runs
    // of rows by a pattern, each character of them counted once)
    const detailsWork = counters("bytes", "characters")
    const details = await Effect.runPromise(metered(detailsWork, Workbook.sheetDetails(wb, 0)))
    expect(details.merges).toEqual([])
    expect(detailsWork.bytes.total()).toBe(size)
    expect(detailsWork.characters.total()).toBeGreaterThanOrEqual(size)
    expect(detailsWork.characters.total()).toBeLessThanOrEqual(CHARACTERS_PER_BYTE * size)
    expect(detailsWork.characters.maxPerTurn()).toBeLessThanOrEqual(CHARACTERS_PER_BYTE * PIECE_BYTES)
    expect(detailsWork.characters.turns()).toBeGreaterThanOrEqual(size / PIECE_BYTES)
  }, 300_000)
})

describe("xlsx: a sheet part in one piece", () => {
  it("is still read one piece of rows per pull, after a yield, when the decompressor hands it over whole", async () => {
    const xml = `<worksheet><sheetData>${
      Array.from({ length: ROWS }, (_, r) => `<row r="${r + 1}"><c r="A${r + 1}"><v>${r}</v></c></row>`).join("")
    }</sheetData></worksheet>`
    const part = new TextEncoder().encode(xml)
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
    const archive = Result.getOrThrow(open(await buildZip([{ name: "sheet1.xml", data: part }]), limits, onePiece))
    const context = { part: "sheet1.xml", strings: undefined, styles: NO_STYLES, date1904: false, limits }
    let rows = 0
    let maxPerPull = 0
    const work = counters("bytes", "characters")
    const run = await countYields(() =>
      Effect.runPromise(metered(
        work,
        Stream.runForEachArray(sheetRows(archive.read(archive.find("sheet1.xml")!, "test"), context), (pulled) =>
          Effect.sync(() => {
            rows += pulled.length
            maxPerPull = Math.max(maxPerPull, pulled.length)
          }))
      ))
    )
    expect(rows).toBe(ROWS)
    // each pull tokenizes one piece and emits its rows, after a yield; the
    // shortest row here is 39 bytes of XML
    const perPiece = Math.ceil(PIECE_BYTES / 39) + 1
    expect(maxPerPull).toBeLessThanOrEqual(perPiece)
    expect(run.yields).toBeGreaterThanOrEqual(ROWS / perPiece)
    // on the work meter: the whole part inflated in one go, but tokenized a
    // slice per yield
    expect(SLICE_BYTES).toBe(PIECE_BYTES)
    expect([work.bytes.total(), work.bytes.maxPerTurn()]).toEqual([part.length, part.length])
    expect(work.characters.total()).toBeLessThanOrEqual(CHARACTERS_PER_BYTE * part.length)
    expect(work.characters.maxPerTurn()).toBeLessThanOrEqual(CHARACTERS_PER_BYTE * PIECE_BYTES)
    expect(work.characters.turns()).toBeGreaterThanOrEqual(part.length / PIECE_BYTES)
  }, 300_000)
})

/**
 * Styles read before any row is out: classifying number-format codes must
 * not block the event loop for long, whatever the number of cell styles or
 * the length of the codes. Without a per-format bound this work grew with
 * the cell styles times the code length, or came in one stretch after the
 * parse, with the total length of the codes. Checked on the work meter:
 * each custom code is scanned once, as the parse reads it (its length in
 * total, at most one code between two yields), and none while the rows
 * stream.
 *
 * The meter only sees the scans that report to it: one that bypasses
 * `addFormat` (a scan on each style lookup, or one per cell style when the
 * styles are built) doesn't show there. So the cases with long codes also
 * keep a coarse wall-clock guard: the longest gap between two event-loop
 * turns, read and rows together. Such a scan takes 4-11 s in one stretch
 * here (measured), a healthy read under 10 ms per stretch; the bound sits
 * far above the latter, so machine load doesn't flip it.
 */
const SERIAL = 45_000 // 2023-03-15
const MAX_GAP_MS = 2000

/** The cells' date types, the work of the read (styles included) and that of streaming the rows, and the longest gap. */
const styledCells = async (bytes: Uint8Array) => {
  const read = counters("codes", "characters")
  const streaming = counters("codes", "characters")
  const { value: rows, gapMs } = await longestGap(async () => {
    const wb = await Effect.runPromise(metered(read, Xlsx.read(bytes)))
    return Array.from(await Effect.runPromise(metered(streaming, Stream.runCollect(Workbook.rows(wb, 0)))))
  })
  return { dates: rows.flatMap((row) => row.cells.map((c) => Cell.value(c) instanceof Date)), read, streaming, gapMs }
}

describe("xlsx: number formats in the styles part", () => {
  it("many cell styles sharing one long custom code: the code is scanned once", async () => {
    // a scan per cell style would be 400 M characters
    const XFS = 40_000
    const long = "a".repeat(10_000)
    // xf 0..XFS-1 use the long code; then a custom date, a built-in date and a built-in number
    const xfs = [...Array.from({ length: XFS }, () => 164), 165, 14, 4]
    const bytes = await xlsx({
      sheets: [{
        name: "S",
        data: `<row r="1"><c r="A1" s="0"><v>${SERIAL}</v></c><c r="B1" s="${XFS - 1}"><v>${SERIAL}</v></c>` +
          `<c r="C1" s="${XFS}"><v>${SERIAL}</v></c><c r="D1" s="${XFS + 1}"><v>${SERIAL}</v></c>` +
          `<c r="E1" s="${XFS + 2}"><v>${SERIAL}</v></c></row>`
      }],
      numFmts: { 164: long, 165: "yyyy-mm-dd" },
      xfs
    })
    const { dates, read, streaming, gapMs } = await styledCells(bytes)
    expect(dates).toEqual([false, false, true, true, false])
    // the two custom codes, once each: not once per cell style
    expect(read.codes.total()).toBe(long.length + "yyyy-mm-dd".length)
    expect(streaming.codes.total()).toBe(0)
    expect(gapMs, `longest gap ${gapMs.toFixed(0)} ms`).toBeLessThan(MAX_GAP_MS)
  }, 120_000)

  it("many distinct long custom codes: each is scanned once, at most one between two yields", async () => {
    // 256 codes of 250 000 characters: 64 MB of codes, under the inflate
    // budget of a small file; even ids end in a date letter
    const IDS = 256
    const CODE_LENGTH = 250_000
    const numFmts: Record<number, string> = {}
    const filler = "a".repeat(CODE_LENGTH - 1)
    for (let k = 0; k < IDS; k++) numFmts[164 + k] = filler + (k % 2 === 0 ? "d" : "0")
    const xfs = Array.from({ length: IDS }, (_, k) => 164 + k)
    // 8 rows using every style: a scan per style lookup would be 64 M
    // characters per row, a few rows per slice of the part
    const cells = xfs.map((_, k) => `<c s="${k}"><v>${SERIAL}</v></c>`).join("")
    const data = [1, 2, 3, 4, 5, 6, 7, 8].map((r) => `<row r="${r}">${cells}</row>`).join("")
    const bytes = await xlsx({ sheets: [{ name: "S", data }], numFmts, xfs })
    const { dates, read, streaming, gapMs } = await styledCells(bytes)
    expect(dates).toEqual([1, 2, 3, 4, 5, 6, 7, 8].flatMap(() => xfs.map((_, k) => k % 2 === 0)))
    expect(read.codes.total()).toBe(IDS * CODE_LENGTH)
    // a code is longer than a slice of the part, so at most one ends in a slice
    expect(CODE_LENGTH).toBeGreaterThan(SLICE_BYTES)
    expect(read.codes.maxPerTurn()).toBe(CODE_LENGTH)
    expect(read.codes.turns()).toBeGreaterThanOrEqual(IDS)
    expect(streaming.codes.total()).toBe(0)
    expect(gapMs, `longest gap ${gapMs.toFixed(0)} ms`).toBeLessThan(MAX_GAP_MS)
  }, 120_000)

  it("many cell styles with distinct ids: no code scanned for them, the part tokenized a slice per yield", async () => {
    // 2 500 000 cell styles, each with its own id that has no code (neither
    // custom nor built-in): about 60 MB of styles, under the inflate budget
    // of a small file; then a custom date code and built-in date and number ids
    const XFS = 2_500_000
    const xfs = [...Array.from({ length: XFS }, (_, k) => 1000 + k), 165, 14, 4]
    const bytes = await xlsx({
      sheets: [{
        name: "S",
        data: `<row r="1"><c r="A1" s="0"><v>${SERIAL}</v></c><c r="B1" s="${XFS - 1}"><v>${SERIAL}</v></c>` +
          `<c r="C1" s="${XFS}"><v>${SERIAL}</v></c><c r="D1" s="${XFS + 1}"><v>${SERIAL}</v></c>` +
          `<c r="E1" s="${XFS + 2}"><v>${SERIAL}</v></c></row>`
      }],
      numFmts: { 165: "yyyy-mm-dd" },
      xfs
    })
    const { dates, read, streaming } = await styledCells(bytes)
    expect(dates).toEqual([false, false, true, true, false])
    // the one custom code; the built-in ids and those without a code are never scanned
    expect(read.codes.total()).toBe("yyyy-mm-dd".length)
    expect(read.characters.total()).toBeGreaterThan(20 * XFS)
    expect(read.characters.maxPerTurn()).toBeLessThanOrEqual(CHARACTERS_PER_BYTE * SLICE_BYTES)
    expect(streaming.codes.total()).toBe(0)
  }, 120_000)
})
