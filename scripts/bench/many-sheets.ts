/**
 * Writes an XLSX with N sheets (made-up content: one row of 3 numbers each),
 * for timing the cost each sheet adds to reading its rows and its details.
 * N defaults to 1024, the default maxSheets.
 *
 * Run: node scripts/bench/many-sheets.ts OUT.xlsx [N]
 * then: node scripts/bench/warm-read.ts OUT.xlsx, or read-file.ts OUT.xlsx
 */
import { writeFileSync } from "node:fs"
import { xlsx } from "../../test/helpers/xlsx.ts"

const out = process.argv[2]
if (out === undefined) throw new Error("usage: node scripts/bench/many-sheets.ts OUT.xlsx [N]")
const n = Number(process.argv[3] ?? 1024)
const sheets = Array.from({ length: n }, (_, i) => ({
  name: `S${i}`,
  data: `<row r="1"><c r="A1"><v>${i}</v></c><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c></row>`
}))
writeFileSync(out, await xlsx({ sheets }))
