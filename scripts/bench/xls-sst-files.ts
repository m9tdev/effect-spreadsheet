/**
 * Writes two synthetic XLS files whose shared-string table (SST) is all
 * 8-bit ("compressed") characters, for timing their decoding with
 * read-file.ts. Made-up content; not a test.
 *
 * - sst-short.xls: 524 288 short strings (6 to 13 characters), one cell each
 *   (65 536 rows of 8 cells).
 * - sst-long.xls: 1 600 strings of 32 767 characters (BIFF8's longest), one
 *   cell each, so most of them run over several CONTINUE records.
 *
 * Characters cycle through bytes 0x20-0xFF, so the bytes 0x80-0xFF are there.
 * The SST is split over CONTINUE records the way Excel writes it: a string
 * header never splits, and characters that go on in a CONTINUE start it with
 * an option byte (0: still 8-bit).
 *
 * Run: node scripts/bench/xls-sst-files.ts DIR
 */
import { writeFileSync } from "node:fs"
import { join } from "node:path"
import * as X from "../../test/helpers/xls.ts"

const MAX = 8224 // most data bytes in one record

/** An SST record and its CONTINUEs holding `strings` (8-bit characters, as byte arrays). */
const sstRecords = (strings: ReadonlyArray<Uint8Array>): Array<Uint8Array> => {
  const records: Array<Uint8Array> = []
  let type = 0x00FC
  let seg = new Uint8Array(MAX)
  let at = 0
  const flush = () => {
    const out = new Uint8Array(4 + at)
    out.set([type & 0xFF, type >> 8, at & 0xFF, at >> 8])
    out.set(seg.subarray(0, at), 4)
    records.push(out)
    type = 0x003C
    seg = new Uint8Array(MAX)
    at = 0
  }
  const put = (bytes: ArrayLike<number>) => {
    seg.set(bytes, at)
    at += bytes.length
  }
  put([...X.u32(strings.length), ...X.u32(strings.length)])
  // progress: s up to strings.length
  for (let s = 0; s < strings.length; s++) {
    const chars = strings[s]!
    if (MAX - at < 4) flush() // the header and at least one character
    put([...X.u16(chars.length), 0])
    let k = 0
    // progress: each pass writes at least one character (a fresh segment has room)
    while (k < chars.length) {
      if (at === MAX) {
        flush()
        put([0]) // option byte: the characters go on 8-bit
      }
      const take = Math.min(chars.length - k, MAX - at)
      put(chars.subarray(k, k + take))
      k += take
    }
  }
  flush()
  return records
}

/** The `n`th made-up string of `length` characters, bytes cycling through 0x20-0xFF. */
const text = (n: number, length: number): Uint8Array => {
  const out = new Uint8Array(length)
  // progress: k up to length
  for (let k = 0; k < length; k++) out[k] = 0x20 + ((n * 7 + k * 13) % 0xE0)
  return out
}

/** A workbook of `strings` as its SST, each in one cell, 8 cells a row. */
const book = (strings: ReadonlyArray<Uint8Array>): Uint8Array => {
  const records: Array<Uint8Array> = []
  // progress: s increases by 1 up to strings.length
  for (let s = 0; s < strings.length; s++) records.push(X.labelSst(s >> 3, s & 7, 0, s))
  return X.xls({ globals: [X.xf(0), ...sstRecords(strings)], sheets: [{ name: "Strings", records }] })
}

const dir = process.argv[2]
if (dir === undefined) throw new Error("usage: node scripts/bench/xls-sst-files.ts DIR")
const short = Array.from({ length: 524_288 }, (_, n) => text(n, 6 + (n % 8)))
writeFileSync(join(dir, "sst-short.xls"), book(short))
const long = Array.from({ length: 1600 }, (_, n) => text(n, 32_767))
writeFileSync(join(dir, "sst-long.xls"), book(long))
