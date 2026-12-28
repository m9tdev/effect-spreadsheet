/**
 * Writes the synthetic benchmark workbooks to a folder, so whole-file
 * benchmarks (read-file.ts in Node, browser-read.ts in browsers) read the
 * very same bytes. Made-up content only. Not a test.
 *
 * Run: node scripts/bench/write-synthetic.ts DIR
 *
 * - big.xlsx: 200 000 rows of `test/helpers/big-xlsx.ts` (deflated).
 * - big.xlsb: 200 000 rows of every cell record kind, as `xlsb-rows.ts`, deflated.
 * - big.xls: 65 536 rows (BIFF8's limit) of `test/helpers/big-xls.ts`.
 * - big.csv: 200 000 rows of `csv-rows.ts` (UTF-8, quoted fields, CRLF).
 * - narrow.csv: 1 000 000 rows of two numbers (`123456,7890.12`).
 * - narrow.xlsx, narrow.xlsb: 1 000 000 rows of one number cell (deflated).
 * - narrow.xls: 65 536 rows of one number cell.
 * Narrow rows are where a consumer's few Effect operations per row add up
 * the most per cell read.
 */
import { mkdirSync, writeFileSync } from "node:fs"
import { join } from "node:path"
import { bigXls } from "../../test/helpers/big-xls.ts"
import { bigXlsx } from "../../test/helpers/big-xlsx.ts"
import * as X from "../../test/helpers/xls.ts"
import * as B from "../../test/helpers/xlsb.ts"
import { xlsx } from "../../test/helpers/xlsx.ts"

const dir = process.argv[2]
if (dir === undefined) throw new Error("usage: write-synthetic.ts DIR")
mkdirSync(dir, { recursive: true })

const rows = 200_000

const xlsbBody: Array<Uint8Array> = []
// progress: r up to rows
for (let r = 0; r < rows; r++) {
  xlsbBody.push(
    B.rowHdr(r, r % 10 === 9),
    B.isst(0, r % 3),
    B.rk(1, B.rkInt(r)),
    B.real(2, 46000 + (r % 1000), 1),
    B.cellSt(3, `row ${r}`),
    B.cellBool(4, r % 2 === 0),
    B.cellError(5, 0x07),
    B.fmlaNum(6, r / 3),
    B.shortRk(B.rkDouble(r + 0.5)),
    B.shortReal(r * 1.25),
    B.shortSt("short"),
    B.rstring(10, "rich"),
    B.blank(11)
  )
}
const xlsb = await B.xlsb({
  strings: ["alpha", "beta", "gamma"],
  xfs: [0, 14],
  method: "deflate",
  sheets: [{ name: "Big", part: B.sheetBin(xlsbBody, { before: [B.wsDim(0, rows, 0, 11)], after: [B.mergeCell(0, 1, 0, 1)] }) }]
})

const lines: Array<string> = ["id,name,city,amount,note,date"]
// progress: i up to rows
for (let i = 0; i < rows; i++) {
  lines.push(`${i},"Name ${i % 997}, Jr.",Zürich ${i % 31},${(i * 1.25).toFixed(2)},"said ""hi"" ${i % 7}",2024-0${1 + i % 9}-1${i % 10}`)
}

const narrowRows = 1_000_000
const narrowCsv: Array<string> = []
const narrowXml: Array<string> = []
const narrowBin: Array<Uint8Array> = []
// progress: i up to narrowRows
for (let i = 0; i < narrowRows; i++) {
  narrowCsv.push(`${100_000 + (i % 900_000)},${((i * 37) % 10_000) + 0.12}`)
  narrowXml.push(`<row r="${i + 1}"><c r="A${i + 1}"><v>${i * 1.5}</v></c></row>`)
  narrowBin.push(B.rowHdr(i, false), B.real(0, i * 1.5))
}
const xlsRecords: Array<Uint8Array> = []
// progress: block up to 65 536 by 32, r within the block
for (let block = 0; block < 65_536; block += 32) {
  for (let r = block; r < block + 32; r++) xlsRecords.push(X.row(r))
  for (let r = block; r < block + 32; r++) xlsRecords.push(X.number(r, 0, 0, r * 1.5))
}

const files: Array<readonly [string, Uint8Array]> = [
  ["narrow.csv", new TextEncoder().encode(narrowCsv.join("\n") + "\n")],
  ["narrow.xlsx", await xlsx({ sheets: [{ name: "Narrow", data: narrowXml.join("") }] })],
  ["narrow.xlsb", await B.xlsb({ method: "deflate", sheets: [{ name: "Narrow", part: B.sheetBin(narrowBin) }] })],
  ["narrow.xls", X.xls({ globals: [X.xf(0)], sheets: [{ name: "Narrow", records: xlsRecords }] })],
  ["big.xlsx", await bigXlsx(rows)],
  ["big.xlsb", xlsb],
  ["big.xls", bigXls(65_536)],
  ["big.csv", new TextEncoder().encode(lines.join("\r\n") + "\r\n")]
]
for (const [name, bytes] of files) {
  writeFileSync(join(dir, name), bytes)
  console.log(`${name}: ${bytes.length} bytes`)
}
