/**
 * Reads tiny files many times: a 3-row CSV, XLSX, XLS and XLSB, format
 * detection, and a CSV read that fails on an unknown encoding. Per-call
 * set-up work (tables, caches, extra streams or generators, option checks)
 * is hidden in the big-file benches but shows here, where each read is only
 * a few microseconds of parsing. Prints one JSON line with the CPU
 * microseconds per call of each case, from as many calls as fit in the
 * CPU budget. Not a test: compare main and a branch
 * with scripts/bench/compare.ts.
 * Run: node scripts/bench/tiny-reads.ts [CPU ms per case]   (default 300)
 */
import { Effect, Stream } from "effect"
import * as Csv from "../../src/csv/index.ts"
import * as Spreadsheet from "../../src/Spreadsheet.ts"
import * as Workbook from "../../src/Workbook.ts"
import { bigXls } from "../../test/helpers/big-xls.ts"
import { bigXlsx } from "../../test/helpers/big-xlsx.ts"
import * as B from "../../test/helpers/xlsb.ts"

const budgetMs = Number(process.argv[2] ?? 300)

const csv = new TextEncoder().encode("id,name,amount\r\n1,\"Ann, Jr.\",1.5\r\n2,Bob,2\r\n")
const xlsx = await bigXlsx(3)
const xls = bigXls(3)
const xlsb = await B.xlsb({
  strings: ["alpha"],
  xfs: [0],
  sheets: [{ name: "S", part: B.sheetBin([B.rowHdr(0, false), B.isst(0, 0), B.rk(1, B.rkInt(1)), B.rowHdr(1, false), B.real(0, 2.5, 0)]) }]
})

const readAll = (bytes: Uint8Array) =>
  Effect.flatMap(Spreadsheet.read(bytes), (wb) => Stream.runDrain(Workbook.rows(wb, 0)))

const cases: Record<string, () => Effect.Effect<unknown, unknown>> = {
  "csv read": () => readAll(csv),
  "csv rows": () => Stream.runDrain(Csv.rows(csv)),
  "csv unknown encoding": () => Effect.exit(Stream.runDrain(Csv.rows(csv, { encoding: "no-such-encoding" }))),
  "xlsx read": () => readAll(xlsx),
  "xls read": () => readAll(xls),
  "xlsb read": () => readAll(xlsb),
  "detect xlsx": () => Spreadsheet.detectFormat(xlsx),
  "detect csv": () => Spreadsheet.detectFormat(csv)
}

const cpuUs = () => {
  const used = process.cpuUsage()
  return used.user + used.system
}
const out: Record<string, number> = {}
for (const [name, make] of Object.entries(cases)) {
  // warm up, then run batches of 50 calls until budgetMs of CPU time is
  // spent; progress: calls grows by 50 each batch, and CPU time with it
  for (let i = 0; i < 200; i++) await Effect.runPromise(make())
  const start = cpuUs()
  let calls = 0
  while (cpuUs() - start < budgetMs * 1000) {
    for (let i = 0; i < 50; i++) await Effect.runPromise(make())
    calls += 50
  }
  out[`${name} cpuUs`] = Math.round(((cpuUs() - start) / calls) * 10) / 10
}
console.log(JSON.stringify(out))
