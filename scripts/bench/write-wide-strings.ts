/**
 * Writes synthetic workbooks whose text is many distinct short strings of
 * 16-bit characters, the shape where each string is decoded on its own: an
 * XLSB's shared strings (all XLSB text is UTF-16) and an XLS shared-string
 * table of non-Latin text (BIFF8 keeps it 16-bit). For whole-file reads with
 * read-file.ts and browser-read.ts. Made-up content only. Not a test.
 *
 * - sst-names.xlsb: 300 000 rows of a distinct shared string (8 to 22
 *   characters, like names or ids), a number, and one of 50 repeated
 *   shared strings; deflated.
 * - sst-cyrillic.xls: 65 536 rows of 8 cells, each a distinct shared string
 *   of 6 to 13 Cyrillic characters (524 288 strings), the SST split over
 *   CONTINUE records the way Excel writes it.
 *
 * Run: node scripts/bench/write-wide-strings.ts DIR
 */
import { mkdirSync, writeFileSync } from "node:fs"
import { join } from "node:path"
import * as X from "../../test/helpers/xls.ts"
import * as B from "../../test/helpers/xlsb.ts"

const dir = process.argv[2]
if (dir === undefined) throw new Error("usage: write-wide-strings.ts DIR")
mkdirSync(dir, { recursive: true })

// ---- XLSB ----
const rows = 300_000
const first = ["Anna", "Bert", "Clara", "Dmitri", "Eve", "Farid", "Greta", "Hugo", "Ines", "Jonas"]
const last = ["Meyer", "Rossi", "Novak", "Dubois", "Lindqvist", "Okafor", "Silva", "Tanaka"]
const names: Array<string> = []
// progress: r up to rows
for (let r = 0; r < rows; r++) names.push(`${first[r % 10]} ${last[(r >> 3) % 8]} ${r}`)
const groups = Array.from({ length: 50 }, (_, g) => `Group ${g}`)
const body: Array<Uint8Array> = []
// progress: r up to rows
for (let r = 0; r < rows; r++) body.push(B.rowHdr(r, false), B.isst(0, r), B.real(1, r * 1.25), B.isst(2, rows + (r % 50)))
writeFileSync(
  join(dir, "sst-names.xlsb"),
  await B.xlsb({
    strings: [...names, ...groups],
    method: "deflate",
    sheets: [{ name: "Names", part: B.sheetBin(body, { before: [B.wsDim(0, rows - 1, 0, 2)] }) }]
  })
)

// ---- XLS ----
const MAX = 8224 // most data bytes in one record

/** An SST record and its CONTINUEs holding `strings` (16-bit characters, as UTF-16LE bytes). */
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
    if (MAX - at < 5) flush() // the header and at least one character
    put([...X.u16(chars.length / 2), 1])
    let k = 0
    // progress: each pass writes at least one character (a fresh segment has room)
    while (k < chars.length) {
      if (MAX - at < 2) {
        flush()
        put([1]) // option byte: the characters go on 16-bit
      }
      const take = Math.min(chars.length - k, (MAX - at) & ~1)
      put(chars.subarray(k, k + take))
      k += take
    }
  }
  flush()
  return records
}

/** The `n`th made-up string of `length` Cyrillic characters (U+0410-U+044F), as UTF-16LE. */
const cyrillic = (n: number, length: number): Uint8Array => {
  const out = new Uint8Array(2 * length)
  // progress: k up to length
  for (let k = 0; k < length; k++) {
    const unit = 0x0410 + ((n * 7 + k * 13) % 0x40)
    out[2 * k] = unit & 0xFF
    out[2 * k + 1] = unit >> 8
  }
  return out
}
const strings = Array.from({ length: 524_288 }, (_, n) => cyrillic(n, 6 + (n % 8)))
const records: Array<Uint8Array> = []
// progress: s increases by 1 up to strings.length
for (let s = 0; s < strings.length; s++) records.push(X.labelSst(s >> 3, s & 7, 0, s))
writeFileSync(join(dir, "sst-cyrillic.xls"), X.xls({ globals: [X.xf(0), ...sstRecords(strings)], sheets: [{ name: "Strings", records }] }))
