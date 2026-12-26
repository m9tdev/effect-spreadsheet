/**
 * Times what an app does with the records `Spreadsheet.toRecords` gives:
 * a `for...in` over every record, `Object.keys` of each, a spread of each
 * with one more key, `JSON.stringify` of them all, reading 3 fields of each,
 * and sorting them by a field. The records come from a synthetic CSV
 * (numbers, short texts, two-decimal numbers and dates in turn, read with
 * `inferTypes`) of 12, 25, 40 and 256 columns: 100 000 rows, 10 000 for 256
 * columns. Prints one JSON line: `c<columns><Operation>Ms` for each, and
 * `c<columns>MakeMs` for reading the CSV and making the records. Not a
 * test: the numbers depend on the machine and its load.
 *
 * Run: node scripts/bench/records-use.ts [scale]   (default 1; the row counts are multiplied by it)
 * Compare with main: node scripts/bench/compare.ts scripts/bench/records-use.ts
 */
import { Effect, Stream } from "effect"
import * as Csv from "../../src/csv/index.ts"
import * as Spreadsheet from "../../src/Spreadsheet.ts"

const scale = Number(process.argv[2] ?? 1)

/** A CSV of `columns` columns and `rows` data rows, the header `Field 0`, `Field 1`, ... */
const csv = (columns: number, rows: number): Uint8Array => {
  const lines = [Array.from({ length: columns }, (_, c) => `Field ${c}`).join(",")]
  // progress: r up to rows
  for (let r = 0; r < rows; r++) {
    const fields: Array<string> = []
    // progress: c up to columns
    for (let c = 0; c < columns; c++) {
      const k = c % 4
      fields.push(
        k === 0
          ? String(r + 1)
          : k === 1
          ? `name ${(r * 7 + c) % 1000}`
          : k === 2
          ? ((r * 31 + c) % 100_000 / 100).toFixed(2)
          : `2024-0${1 + ((r + c) % 9)}-1${(r + c) % 9}`
      )
    }
    lines.push(fields.join(","))
  }
  return new TextEncoder().encode(lines.join("\n") + "\n")
}

const timed = (f: () => unknown): number => {
  const start = performance.now()
  f()
  return Math.round((performance.now() - start) * 10) / 10
}

const result: Record<string, number> = {}
// progress: one width per iteration
for (const columns of [12, 25, 40, 256]) {
  const bytes = csv(columns, Math.round((columns === 256 ? 10_000 : 100_000) * scale))
  const p = `c${columns}`
  const start = performance.now()
  const records = await Effect.runPromise(
    Stream.runCollect(Spreadsheet.toRecords(Csv.rows(bytes, { inferTypes: true }), { header: "first-row" }))
  ).then((chunk) => Array.from(chunk) as Array<Record<string, unknown>>)
  result[`${p}MakeMs`] = Math.round(performance.now() - start)
  let sink = 0
  result[`${p}ForInMs`] = timed(() => {
    // progress: one record, then one key, per iteration
    for (const record of records) for (const key in record) sink += record[key] === undefined ? 0 : 1
  })
  result[`${p}KeysMs`] = timed(() => {
    // progress: one record per iteration
    for (const record of records) sink += Object.keys(record).length
  })
  result[`${p}SpreadMs`] = timed(() => {
    // progress: one record per iteration
    for (const record of records) sink += ({ ...record, extra: 1 }).extra
  })
  result[`${p}JsonMs`] = timed(() => {
    sink += JSON.stringify(records).length
  })
  result[`${p}FieldsMs`] = timed(() => {
    // progress: one record per iteration
    for (const record of records) {
      sink += (record["Field 0"] as number) + String(record["Field 1"]).length + (record["Field 2"] as number)
    }
  })
  result[`${p}SortMs`] = timed(() => {
    const sorted = [...records].sort((a, b) => (a["Field 2"] as number) - (b["Field 2"] as number))
    sink += sorted.length
  })
  if (sink === 0) throw new Error("nothing read")
}
console.log(JSON.stringify(result))
