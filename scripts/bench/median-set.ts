/**
 * Reads a set of files many times in this process, the way a server reads
 * many small uploads: each round reads every file once (Spreadsheet.read,
 * every row of each sheet, its sheetDetails, then toRecords with the first
 * row as header), so the code is warm and the files interleave. Prints the
 * median ms per file and phase, the sums per format, and a last JSON line of
 * the sums (for compare.ts). Not a test: the numbers depend on the machine.
 *
 * Run: node scripts/bench/median-set.ts LIST [ROUNDS] [--root DIR] [--phases open,rows,details,records] [--quiet]
 *   LIST: a text file of paths, one per line, relative to --root
 *   (default test/corpus/.cache/sheetjs/test_files).
 *   --phases: run only these phases after the open (for profiles of one phase).
 * e.g. node scripts/bench/compare.ts --base ../main scripts/bench/median-set.ts "$PWD/files.txt" 200
 */
import { Effect, Stream } from "effect"
import { readFileSync } from "node:fs"
import { join } from "node:path"
import * as Spreadsheet from "../../src/Spreadsheet.ts"
import * as Workbook from "../../src/Workbook.ts"

const args = process.argv.slice(2)
let root = "test/corpus/.cache/sheetjs/test_files"
let quiet = false
let only = new Set(["rows", "details", "records"])
const positional: Array<string> = []
// progress: i increases each turn
for (let i = 0; i < args.length; i++) {
  if (args[i] === "--root") root = args[++i]!
  else if (args[i] === "--quiet") quiet = true
  else if (args[i] === "--phases") only = new Set(args[++i]!.split(","))
  else positional.push(args[i]!)
}
const [list, roundsArg] = positional
if (list === undefined) throw new Error("usage: node scripts/bench/median-set.ts LIST [ROUNDS] [--root DIR]")
const rounds = Number(roundsArg ?? 100)
const files = readFileSync(list, "utf8").split("\n").map((l) => l.trim()).filter((l) => l !== "")
/** The format group of a file, by extension (.xlsm counts as xlsx, .et as xls). */
const format = (f: string) => {
  const ext = f.split(".").at(-1)!.toLowerCase()
  return ext === "xlsm" ? "xlsx" : ext === "et" ? "xls" : ext
}
const inputs = files.map((f) => ({ name: f, ext: format(f), bytes: new Uint8Array(readFileSync(join(root, f))) }))
const phases = ["open", "rows", "details", "records"] as const
const times = inputs.map(() => ({ open: [] as Array<number>, rows: [] as Array<number>, details: [] as Array<number>, records: [] as Array<number> }))
let sink = 0
// progress: r up to rounds
for (let r = 0; r < rounds; r++) {
  // progress: i up to inputs.length
  for (let i = 0; i < inputs.length; i++) {
    const t = times[i]!
    const t0 = performance.now()
    const workbook = await Effect.runPromise(Spreadsheet.read(inputs[i]!.bytes))
    const t1 = performance.now()
    let rowsMs = 0
    let detailsMs = 0
    let recordsMs = 0
    // progress: s up to the sheet count
    for (let s = 0; s < workbook.sheets.length; s++) {
      const a = performance.now()
      if (only.has("rows")) {
        await Effect.runPromise(Stream.runForEachArray(Workbook.rows(workbook, s), (rows) => Effect.sync(() => { sink += rows.length })))
      }
      const b = performance.now()
      if (only.has("details")) sink += (await Effect.runPromise(Workbook.sheetDetails(workbook, s))).merges.length
      const c = performance.now()
      if (only.has("records")) {
        await Effect.runPromise(Stream.runForEachArray(
        Spreadsheet.toRecords(Workbook.rows(workbook, s), { header: "first-row" }),
          (records) => Effect.sync(() => { sink += records.length })
        ))
      }
      rowsMs += b - a
      detailsMs += c - b
      recordsMs += performance.now() - c
    }
    t.open.push(t1 - t0)
    t.rows.push(rowsMs)
    t.details.push(detailsMs)
    t.records.push(recordsMs)
  }
}
const median = (values: ReadonlyArray<number>) => [...values].sort((a, b) => a - b)[values.length >> 1]!
const sums: Record<string, number> = {}
inputs.forEach((input, i) => {
  let total = 0
  for (const p of phases) {
    const m = median(times[i]![p])
    total += m
    sums[`${input.ext}_${p}Ms`] = (sums[`${input.ext}_${p}Ms`] ?? 0) + m
    sums[`${p}Ms`] = (sums[`${p}Ms`] ?? 0) + m
  }
  sums[`${input.ext}Ms`] = (sums[`${input.ext}Ms`] ?? 0) + total
  sums.totalMs = (sums.totalMs ?? 0) + total
  if (!quiet) {
    console.log(`${total.toFixed(3).padStart(8)} ${phases.map((p) => `${p} ${median(times[i]![p]).toFixed(3)}`).join(" ")} ${input.name}`)
  }
})
if (sink < 0) console.log("unreachable")
const out: Record<string, number> = {}
for (const [k, v] of Object.entries(sums).sort()) out[k] = Number(v.toFixed(3))
console.log(JSON.stringify(out))
