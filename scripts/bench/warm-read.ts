/**
 * Reads one file many times in this process (Spreadsheet.read, every row of
 * each sheet, then its sheetDetails) and prints the median ms of open and of
 * each sheet's rows and details, then their sum. The reads after the first
 * few run on warm (optimized) code, so this shows the steady per-read and
 * per-sheet cost, which a fresh process (read-file.ts) hides behind start-up
 * and compilation on small files. Not a test: the numbers depend on the
 * machine and its load.
 *
 * The last line is the same numbers as JSON (openMs, rowsMs, detailsMs,
 * totalMs), so compare.ts can run it on two checkouts.
 *
 * Run: node scripts/bench/warm-read.ts FILE [READS]   (default 100 reads)
 * e.g. node scripts/bench/compare.ts scripts/bench/warm-read.ts "$PWD/book.xlsx"
 */
import { Effect, Stream } from "effect"
import { readFileSync } from "node:fs"
import * as Spreadsheet from "../../src/Spreadsheet.ts"
import * as Workbook from "../../src/Workbook.ts"

const file = process.argv[2]
if (file === undefined) throw new Error("usage: node scripts/bench/warm-read.ts FILE [READS]")
const bytes = new Uint8Array(readFileSync(file))
const reads = Number(process.argv[3] ?? 100)
const open: Array<number> = []
const rows: Array<Array<number>> = []
const details: Array<Array<number>> = []
// progress: i up to reads
for (let i = 0; i < reads; i++) {
  const t0 = performance.now()
  const workbook = await Effect.runPromise(Spreadsheet.read(bytes))
  open.push(performance.now() - t0)
  // progress: s up to the sheet count
  for (let s = 0; s < workbook.sheets.length; s++) {
    const a = performance.now()
    await Effect.runPromise(Stream.runForEachArray(Workbook.rows(workbook, s), () => Effect.void))
    const b = performance.now()
    await Effect.runPromise(Workbook.sheetDetails(workbook, s))
    ;(rows[s] ??= []).push(b - a)
    ;(details[s] ??= []).push(performance.now() - b)
  }
}
const median = (values: ReadonlyArray<number>) => [...values].sort((a, b) => a - b)[values.length >> 1]!
let total = median(open)
console.log(`open ${median(open).toFixed(3)}`)
rows.forEach((sheet, s) => {
  total += median(sheet) + median(details[s]!)
  if (rows.length <= 20) console.log(`sheet ${s} rows ${median(sheet).toFixed(3)} details ${median(details[s]!).toFixed(3)}`)
})
const sum = (lists: ReadonlyArray<ReadonlyArray<number>>) => lists.reduce((a, list) => a + median(list), 0)
console.log(`sheets ${rows.length} rows ${sum(rows).toFixed(3)} details ${sum(details).toFixed(3)} total ${total.toFixed(3)}`)
const round = (ms: number) => Number(ms.toFixed(3))
console.log(JSON.stringify({ openMs: round(median(open)), rowsMs: round(sum(rows)), detailsMs: round(sum(details)), totalMs: round(total) }))
