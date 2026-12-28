/**
 * Reads the layout (`Workbook.sheetDetails`) of synthetic XLSX sheets and
 * reports, for each, the time and the longest event-loop pause. `big` is
 * the 200 000-row sheet of xlsx-rows.ts; the others are hostile: rows and
 * cells that look like the usual shapes up to a late point and then
 * differ, so a reader that recognises those shapes tries and fails on
 * every one of them. `small` reads a 20-row sheet 500 times (the cost of
 * each call). Not a test: the numbers depend on the machine and its load.
 * Run: node [--expose-gc] scripts/bench/xlsx-details.ts [shape...]
 * With --expose-gc, the garbage of building each shape's input is collected
 * before it is timed: without it, a full collection of that garbage (a few
 * ms with the 200 000-row sheet's) can land in a timed call and be its
 * longest pause.
 */
import { Effect } from "effect"
import * as Workbook from "../../src/Workbook.ts"
import * as Xlsx from "../../src/xlsx/index.ts"
import { bigXlsx } from "../../test/helpers/big-xlsx.ts"
import { xlsx } from "../../test/helpers/xlsx.ts"

/** About this many characters of sheet data per hostile shape. */
const SIZE = 8_000_000
const long = (n: number): string => "a".repeat(n)

/** `item(k)` repeated to about SIZE characters. */
const repeated = (item: (k: number) => string): string => {
  const parts: Array<string> = []
  let length = 0
  // progress: length grows by each item's length (at least 1)
  for (let k = 1; length < SIZE; k++) {
    const s = item(k)
    parts.push(s)
    length += s.length
  }
  return parts.join("")
}

const cells = (n: number, r: number): string =>
  Array.from({ length: n }, (_, c) => `<c r="${String.fromCharCode(65 + c)}${r}" s="1"><v>${c}</v></c>`).join("")

const SHAPES: Record<string, () => string> = {
  // 17 cells: one more than a row the rows pattern takes
  wideRows: () => repeated((r) => `<row r="${r}">${cells(17, r)}</row>`),
  // 16 usual cells, the last with an attribute off the list
  lateMiss: () => repeated((r) => `<row r="${r}">${cells(15, r)}<c r="P${r}" x="1"/></row>`),
  // every attribute of the list, then one more
  manyAttributes: () =>
    repeated((r) =>
      `<row r="${r}" spans="1:1" s="1" customFormat="1" ht="15" hidden="0" customHeight="1" outlineLevel="1" ` +
      `collapsed="0" thickTop="0" thickBot="0" ph="0" x14ac:dyDescent="0.25" extra="1">` +
      `<c r="A${r}" s="1" t="n" cm="1" vm="1" ph="0" extra="1"><v>1</v></c></row>`
    ),
  // a value of almost a window, cut by an element before </v>
  longText: () => repeated((r) => `<row r="${r}"><c r="A${r}"><v>${long(16_300)}<x/></v></c></row>`),
  // an attribute value of almost a window, ending in a reference
  longValue: () => repeated((r) => `<row r="${r}"><c r="A${r}" s="${long(16_300)}&amp;"/></row>`),
  // whitespace of almost a window between rows, each row with an attribute off the list
  longSpace: () => repeated((r) => `<row r="${r}" x="1"/>${" ".repeat(16_300)}`),
  // a cell of every part the cell pattern has, then a second <v>
  nearCells: () =>
    repeated((r) =>
      `<row r="${r}"><c r="A${r}" s="1" t="str" cm="1" vm="1" ph="0"><f t="shared" ref="A1:A9" ca="1" si="0">B1</f>` +
      `<v>1</v><v>2</v></c></row>`
    ),
  // rows full of short elements that aren't cells: a failed try at every '<'
  notCells: () => repeated((r) => `<row r="${r}">${"<x/>".repeat(1000)}</row>`)
}

/** Calls of `sheetDetails` timed per shape. */
const calls = (shape: string): number => (shape === "small" ? 500 : 1)

const build = (shape: string): Promise<Uint8Array> => {
  if (shape === "big") return bigXlsx(200_000)
  if (shape === "small") return bigXlsx(20)
  const data = SHAPES[shape]
  if (data === undefined) throw new Error(`unknown shape ${shape}: big, ${Object.keys(SHAPES).join(", ")}`)
  const ns = `xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"`
  return xlsx({
    sheets: [{
      name: "S",
      raw: `<worksheet ${ns}><dimension ref="A1:Q9"/><sheetData>${data()}</sheetData>` +
        `<mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells></worksheet>`
    }]
  })
}

const shapes = process.argv.length > 2 ? process.argv.slice(2) : ["small", "big", ...Object.keys(SHAPES)]
const result: Record<string, number> = {}
// progress: one shape per iteration
for (const shape of shapes) {
  const wb = await Effect.runPromise(Xlsx.read(await build(shape)))
  // only there with --expose-gc (see above)
  globalThis.gc?.()
  let maxGap = 0
  let last = performance.now()
  const timer = setInterval(() => {
    const now = performance.now()
    maxGap = Math.max(maxGap, now - last)
    last = now
  }, 1)
  const start = performance.now()
  let details = await Effect.runPromise(Workbook.sheetDetails(wb, 0))
  // progress: k up to the calls of the shape
  for (let k = 1; k < calls(shape); k++) details = await Effect.runPromise(Workbook.sheetDetails(wb, 0))
  const elapsed = performance.now() - start
  maxGap = Math.max(maxGap, performance.now() - last)
  clearInterval(timer)
  if (details.merges.length !== (shape === "big" || shape === "small" ? 0 : 1)) throw new Error(`${shape}: expected 1 merge, got ${details.merges.length}`)
  result[`${shape}Ms`] = Math.round(elapsed)
  result[`${shape}PauseMs`] = Math.round(maxGap)
}
result["maxRssMb"] = Math.round(process.resourceUsage().maxRSS / 1024)
console.log(JSON.stringify(result))
