/**
 * The shared strings of random SSTs, decoded from the places the open noted
 * and by one walk that decodes each string as it reads it
 * (test/helpers/sst.ts), must be the same strings. The SSTs mix empty,
 * 8-bit and 16-bit strings (some all empty), rich-text runs and phonetic blocks, surrogate pairs and
 * lone surrogates, and are split into CONTINUE records at random places:
 * in a header, between two characters (a new option byte, maybe of the
 * other width), in the middle of a 16-bit character, in the runs or
 * phonetic data, several times at the same place; some declare more
 * strings than they hold, or are cut short.
 */
import { Effect, Stream } from "effect"
import fc from "fast-check"
import { describe, expect, it } from "vitest"
import * as Cell from "../src/Cell.ts"
import * as SpreadsheetLimits from "../src/SpreadsheetLimits.ts"
import * as Workbook from "../src/Workbook.ts"
import * as Xls from "../src/xls/index.ts"
import { compareSst } from "./helpers/sst.ts"
import * as X from "./helpers/xls.ts"

const SST = 0x00FC
const CONTINUE = 0x003C

interface Entry {
  /** UTF-16 code units. */
  readonly units: ReadonlyArray<number>
  /** 16-bit characters at the start (forced when a unit is over 0xFF). */
  readonly wide: boolean
  /** Rich-text runs (4 bytes each), or none. */
  readonly runs: number | undefined
  /** Phonetic data, or none. */
  readonly ext: ReadonlyArray<number> | undefined
}

const unit = fc.oneof(
  { arbitrary: fc.integer({ min: 0x00, max: 0xFF }).map((u) => [u]), weight: 4 },
  { arbitrary: fc.integer({ min: 0x100, max: 0xD7FF }).map((u) => [u]), weight: 2 },
  // a surrogate pair, then a lone lead and a lone trail
  { arbitrary: fc.tuple(fc.integer({ min: 0xD800, max: 0xDBFF }), fc.integer({ min: 0xDC00, max: 0xDFFF })), weight: 2 },
  { arbitrary: fc.integer({ min: 0xD800, max: 0xDFFF }).map((u) => [u]), weight: 1 }
)

const entry: fc.Arbitrary<Entry> = fc.record({
  // empty strings often, among the others
  units: fc.oneof(
    { arbitrary: fc.constant([]), weight: 2 },
    { arbitrary: fc.array(unit, { minLength: 1, maxLength: 10 }).map((us) => us.flat()), weight: 3 }
  ),
  wide: fc.boolean(),
  runs: fc.option(fc.integer({ min: 0, max: 3 }), { nil: undefined }),
  ext: fc.option(fc.array(fc.integer({ min: 0, max: 255 }), { maxLength: 6 }), { nil: undefined })
})

interface SstCase {
  readonly entries: ReadonlyArray<Entry>
  readonly cuts: ReadonlyArray<number>
  readonly widths: ReadonlyArray<boolean>
  readonly extra: number
  readonly cutEnd: number | undefined
}

const sstCase: fc.Arbitrary<SstCase> = fc.record({
  // now and then all empty: nothing for the decode to do
  entries: fc.oneof(
    { arbitrary: fc.array(entry, { maxLength: 12 }), weight: 9 },
    { arbitrary: fc.array(entry.map((e) => ({ ...e, units: [] })), { minLength: 1, maxLength: 12 }), weight: 1 }
  ),
  /** Places to split at, in steps (see `build`): past the end, none. */
  cuts: fc.array(fc.nat(160), { maxLength: 12 }),
  /** The width each option byte after a split gives the rest of a string's characters, when it may be 8-bit. */
  widths: fc.array(fc.boolean(), { minLength: 16, maxLength: 16 }),
  /** Strings declared but not there (in a quarter of the cases). */
  extra: fc.oneof({ arbitrary: fc.constant(0), weight: 3 }, { arbitrary: fc.integer({ min: 1, max: 2 }), weight: 1 }),
  /** Bytes cut off the end of the last record (in a quarter of the cases). */
  cutEnd: fc.oneof({ arbitrary: fc.constant(undefined), weight: 3 }, { arbitrary: fc.integer({ min: 1, max: 40 }), weight: 1 })
})

/**
 * The SST as records: the SST, then a CONTINUE at each split. Each byte
 * written is a step, but a 16-bit character is two (a split between them
 * cuts the character); before each step the splits at it are made. A split
 * before a character (not before a string's first, when its header ends
 * the segment, too) starts the new segment with an option byte.
 */
const build = ({ entries, cuts, widths, extra, cutEnd }: SstCase) => {
  const segments: Array<Array<number>> = [[]]
  let step = 0
  let widthPick = 0
  const at = (char: () => void) => {
    // progress: one split per iteration, over the cuts at this step
    for (const cut of cuts) {
      if (cut !== step) continue
      segments.push([])
      char()
    }
    step++
  }
  const byte = (b: number) => {
    at(() => {})
    segments.at(-1)!.push(b & 0xFF)
  }
  const bytes = (bs: ReadonlyArray<number>) => bs.forEach(byte)
  bytes([...X.u32(entries.length + extra), ...X.u32(entries.length + extra)])
  let midChar = false
  // progress: one entry per iteration
  for (const e of entries) {
    const anyWide = e.units.some((u) => u > 0xFF)
    let wide = e.wide || anyWide
    const flags = (wide ? 0x01 : 0) | (e.runs !== undefined ? 0x08 : 0) | (e.ext !== undefined ? 0x04 : 0)
    bytes([...X.u16(e.units.length), flags])
    if (e.runs !== undefined) bytes(X.u16(e.runs))
    if (e.ext !== undefined) bytes(X.u32(e.ext.length))
    // progress: k up to units.length
    for (let k = 0; k < e.units.length; k++) {
      const u = e.units[k]!
      // a split before this character: an option byte, maybe 8-bit if the rest allows
      at(() => {
        const rest = e.units.slice(k)
        wide = rest.some((r) => r > 0xFF) || widths[widthPick++ % widths.length]!
        segments.at(-1)!.push(wide ? 0x01 : 0x00)
      })
      if (wide) {
        segments.at(-1)!.push(u & 0xFF)
        // a split here cuts the character: the reader stops at it
        at(() => {
          midChar = true
        })
        segments.at(-1)!.push(u >> 8)
      } else segments.at(-1)!.push(u)
    }
    bytes(new Array((e.runs ?? 0) * 4).fill(0x07))
    if (e.ext !== undefined) bytes(e.ext)
  }
  if (cutEnd !== undefined) {
    const last = segments.at(-1)!
    last.length = Math.max(0, last.length - cutEnd)
  }
  const records = segments.map((data, k) => X.record(k === 0 ? SST : CONTINUE, data))
  const texts = entries.map((e) => new TextDecoder("utf-16le").decode(Uint16Array.from(e.units)))
  return { records, texts, whole: extra === 0 && cutEnd === undefined && !midChar }
}

const limits = SpreadsheetLimits.defaults

describe("xls shared strings: decoded from the noted places, as one decoding walk reads them", () => {
  it("random SSTs split into CONTINUEs anywhere give the same strings both ways", async () => {
    let compared = 0
    let whole = 0
    let empty = 0
    let runs = 0
    let continued = 0
    let allEmpty = 0
    await fc.assert(
      fc.asyncProperty(sstCase, async (c) => {
        const built = build(c)
        const stream = X.workbookStream({ globals: built.records, sheets: [{ name: "S", records: [] }] })
        const result = await compareSst(stream, limits)
        // a cut header fails the open (both ways it did before)
        if (result._tag !== "Compared") return
        compared++
        empty += result.empty
        if (result.empty > 0 && result.runs + result.continued === 0) allEmpty++
        runs += result.runs
        continued += result.continued
        expect(result.deferred).toEqual(result.walked)
        expect(result.decoded).toEqual(result.walked)
        if (built.whole) {
          whole++
          // an SST read whole is its strings
          expect(result.deferred).toEqual(built.texts)
        }
      }),
      { numRuns: 3000 }
    )
    // most cases are read, many whole, and both ways of decoding are taken often
    expect(compared).toBeGreaterThan(2000)
    expect(whole).toBeGreaterThan(500)
    expect(runs).toBeGreaterThan(3000)
    expect(continued).toBeGreaterThan(300)
    expect(empty).toBeGreaterThan(3000)
    expect(allEmpty).toBeGreaterThan(100)
  })

  it("the rows show the same strings", async () => {
    // steps: the SST's counts 0-7, the first string's header 8-16, its 16-bit
    // characters 17-26 (two steps each), its run 27-30 and phonetic data
    // 31-32, the second string 33-36. Splits: in the first header, between
    // the two halves of the surrogate pair, before "B", in the run, before
    // the second string
    const e = { units: [0x41, 0xD83D, 0xDE00, 0x42, 0x20AC], wide: false, runs: 1, ext: [1, 2] }
    const built = build({ entries: [e, { units: [0x43], wide: false, runs: undefined, ext: undefined }], cuts: [12, 21, 23, 28, 33], widths: new Array(16).fill(false), extra: 0, cutEnd: undefined })
    const wb = await Effect.runPromise(Xls.read(X.xls({ globals: built.records, sheets: [{ name: "S", records: [X.labelSst(0, 0, 0, 0), X.labelSst(0, 1, 0, 1)] }] })))
    const rows = await Effect.runPromise(Stream.runCollect(Workbook.rows(wb, 0)))
    expect(Array.from(rows).flatMap((r) => r.cells.map((cell) => Cell.value(cell)))).toEqual(["A\u{1F600}B\u20AC", "C"])
    expect(built.records.length).toBe(6)
  })
})
