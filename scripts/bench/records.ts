/**
 * Times `Spreadsheet.toRecords` over rows built in memory, in several
 * shapes: 8, 20, 60 and 256 columns with a value in every column, 20
 * columns with some cells missing or Empty, with and without `defval`, many
 * tiny tables (the per-run set-up) and one 16 384-column header with
 * `defval`. For each shape it reports the ms to make the records
 * (`<shape>Ms`) and the ms to read every key and value of them once
 * (`<shape>ReadMs`), on one JSON line. Not a test: the numbers depend on
 * the machine and its load.
 *
 * Run: node scripts/bench/records.ts [scale] [shape...]   (default 1: about 1 M cells per shape; all shapes)
 * Compare with main: node scripts/bench/compare.ts scripts/bench/records.ts
 */
import { Effect } from "effect"
import * as Cell from "../../src/Cell.ts"
import * as Spreadsheet from "../../src/Spreadsheet.ts"
import type { Row } from "../../src/Workbook.ts"

const scale = Number(process.argv[2] ?? 1)
const only = new Set(process.argv.slice(3))

/** A cell of column `c` in row `r`: numbers, text and dates in turn. */
const cellAt = (r: number, c: number): Cell.Cell =>
  c % 3 === 0
    ? Cell.number(c, r * 1.5 + c)
    : c % 3 === 1
    ? Cell.text(c, `text ${(r * 7 + c) % 1000}`)
    : Cell.date(c, new Date(Date.UTC(2024, r % 12, 1 + (c % 28))))

/**
 * A header row of `columns` names (starting with `name`: shapes in one
 * process don't share keys, which would share V8's layouts between them),
 * then `rows` data rows whose cells `keep` says to have.
 */
const table = (
  name: string,
  columns: number,
  rows: number,
  keep: (r: number, c: number) => "value" | "empty" | "none" = () => "value"
): ReadonlyArray<Row> => {
  const out: Array<Row> = [{ index: 0, hidden: false, cells: Array.from({ length: columns }, (_, c) => Cell.text(c, `${name} ${c}`)) }]
  // progress: r up to rows
  for (let r = 1; r <= rows; r++) {
    const cells: Array<Cell.Cell> = []
    // progress: c up to columns
    for (let c = 0; c < columns; c++) {
      const kind = keep(r, c)
      if (kind === "value") cells.push(cellAt(r, c))
      else if (kind === "empty") cells.push(Cell.empty(c, { numFmt: "0.00" }))
    }
    out.push({ index: r, hidden: false, cells })
  }
  return out
}

const cells = Math.round(1_000_000 * scale)
const SHAPES: Record<string, { rows: ReadonlyArray<Row>; options: Spreadsheet.RecordsOptions<unknown>; times?: number }> = {
  w8: { rows: table("w8", 8, cells / 8), options: { header: "first-row" } },
  w20: { rows: table("w20", 20, cells / 20), options: { header: "first-row" } },
  w60: { rows: table("w60", 60, cells / 60), options: { header: "first-row" } },
  w256: { rows: table("w256", 256, Math.round(cells / 256)), options: { header: "first-row" } },
  // every 7th row misses a column, every 5th has an Empty cell
  w20sparse: {
    rows: table("w20sparse", 20, cells / 20, (r, c) => (r % 7 === 0 && c === r % 20 ? "none" : r % 5 === 0 && c === 3 ? "empty" : "value")),
    options: { header: "first-row" }
  },
  w20defval: {
    rows: table("w20defval", 20, cells / 20, (r, c) => (r % 7 === 0 && c === r % 20 ? "none" : "value")),
    options: { header: "first-row", defval: null }
  },
  tiny: { rows: table("tiny", 5, 3), options: { header: "first-row" }, times: Math.round(20_000 * scale) },
  wideDefval: {
    rows: table("wideDefval", 16_384, 0).concat([{ index: 1, hidden: false, cells: [Cell.number(9, 1)] }]),
    options: { header: "first-row", defval: null },
    times: Math.max(1, Math.round(20 * scale))
  }
}

const result: Record<string, number> = {}
// progress: one shape per iteration
for (const [name, shape] of Object.entries(SHAPES)) {
  if (only.size > 0 && !only.has(name)) continue
  const times = shape.times ?? 1
  let records: ReadonlyArray<Record<string, unknown>> = []
  const start = performance.now()
  // progress: t up to times
  for (let t = 0; t < times; t++) records = await Effect.runPromise(Spreadsheet.toRecords(shape.rows, shape.options))
  result[`${name}Ms`] = Math.round(performance.now() - start)
  const readStart = performance.now()
  let n = 0
  // progress: one record, then one key, per iteration
  for (const record of records) for (const key in record) n += record[key] === undefined ? 0 : 1
  result[`${name}ReadMs`] = Math.round((performance.now() - readStart) * 10) / 10
  if (n === 0 && records.length > 0 && name !== "wideDefval") throw new Error(`${name}: no values read`)
}
console.log(JSON.stringify(result))
