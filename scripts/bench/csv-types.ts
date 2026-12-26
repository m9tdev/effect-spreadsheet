/**
 * Streams the rows of synthetic CSVs with `inferTypes: true`, one shape at
 * a time, and prints one JSON line with the median milliseconds of each:
 * - numbers: integers, decimals, negatives and booleans;
 * - wide: 100 decimal columns per row;
 * - mixed: numbers and text side by side;
 * - dates: ISO dates and times, which start with a digit but stay text;
 * - text: words only, which no number check reaches past the first character.
 * Files given on the command line are read the same way, after the shapes
 * (`file1Ms`, ...), e.g. CSVs from the corpus cache. With `--files-only`
 * only the files are read: what V8 compiled for the shapes read before
 * them in the same process can move a file's time by several percent.
 * Not a test: the numbers depend on the machine and its load. Compare two
 * builds with compare.ts. Run: node scripts/bench/csv-types.ts [--files-only] [file...]
 */
import { Effect, Stream } from "effect"
import { readFileSync } from "node:fs"
import * as Csv from "../../src/csv/index.ts"

const lines = (count: number, line: (i: number) => string): Uint8Array => {
  const out: Array<string> = []
  // progress: i increases up to count
  for (let i = 0; i < count; i++) out.push(line(i))
  return new TextEncoder().encode(out.join("\r\n") + "\r\n")
}

const args = process.argv.slice(2)
const filesOnly = args[0] === "--files-only"
const files = filesOnly ? args.slice(1) : args

const shapes: Record<string, Uint8Array> = filesOnly ? {} : {
  numbers: lines(100_000, (i) => `${i},${(i * 1.25).toFixed(2)},${-i * 3},${(i / 7).toFixed(6)},${i % 2 === 0 ? "TRUE" : "FALSE"},${i * 1000}`),
  wide: lines(5_000, (i) => Array.from({ length: 100 }, (_, c) => `${i}.${c}`).join(",")),
  mixed: lines(100_000, (i) => `${i},name ${i % 997},${(i * 1.25).toFixed(2)},"city, ${i % 31}",${i % 100},note`),
  dates: lines(100_000, (i) => `2024-0${1 + i % 9}-1${i % 10},${10 + i % 14}:${10 + i % 50}:00,2024-0${1 + i % 9}-1${i % 10}T08:00:00Z`),
  text: lines(100_000, (i) => `name ${i % 997},city ${i % 31},"some, text",note`)
}
const inputs: Record<string, Uint8Array> = { ...shapes }
files.forEach((file, k) => {
  inputs[`file${k + 1}`] = new Uint8Array(readFileSync(file))
})

const TIMES = 5

const read = (bytes: Uint8Array): Promise<number> => {
  let cells = 0
  return Effect.runPromise(
    Stream.runForEachArray(Csv.rows(bytes, { inferTypes: true }), (rows) =>
      Effect.sync(() => {
        // progress: one row per iteration
        for (const row of rows) cells += row.cells.length
      }))
  ).then(() => cells)
}

const result: Record<string, number> = {}
for (const [name, bytes] of Object.entries(inputs)) {
  await read(bytes) // warm up
  const ms: Array<number> = []
  // progress: k increases up to TIMES
  for (let k = 0; k < TIMES; k++) {
    const start = performance.now()
    await read(bytes)
    ms.push(performance.now() - start)
  }
  ms.sort((a, b) => a - b)
  result[`${name}Ms`] = Math.round(ms[TIMES >> 1]! * 10) / 10
}
console.log(JSON.stringify(result))
