/**
 * Checks that `Workbook.sheetDetails` gives the same result, value or
 * error, after a complete rows read of the sheet as on a workbook whose
 * rows were never read, for every sheet of every XLSX and XLSB file given
 * (other formats are passed over). Errors are compared by tag and every
 * field. Also counts the details calls after rows that inflated no bytes
 * (the rows read kept the layout, or the sheet has no part) and those that
 * read the part again. Prints one line per
 * difference and a last JSON line of counts. Not a test: a check to run
 * over the corpus.
 *
 * Run: node scripts/bench/details-parity.ts [--list FILE] [--root DIR] [PATH...]
 *   --list: a text file of paths, one per line, relative to --root
 *   (default test/corpus/.cache/sheetjs/test_files).
 *   PATH: files or directories (searched for .xlsx, .xlsm and .xlsb).
 * e.g. node scripts/bench/details-parity.ts test/corpus/.cache
 */
import { Cause, Effect, Exit, Stream } from "effect"
import { readdirSync, readFileSync, statSync } from "node:fs"
import { join } from "node:path"
import { WorkMeter } from "../../src/internal/meter.ts"
import * as Spreadsheet from "../../src/Spreadsheet.ts"
import * as Workbook from "../../src/Workbook.ts"

const args = process.argv.slice(2)
let root = "test/corpus/.cache/sheetjs/test_files"
let list: string | undefined
const paths: Array<string> = []
// progress: i increases each turn
for (let i = 0; i < args.length; i++) {
  if (args[i] === "--root") root = args[++i]!
  else if (args[i] === "--list") list = args[++i]!
  else paths.push(args[i]!)
}

const PACKAGE = /\.(xlsx|xlsm|xlsb)$/i
/** The package files under `path`, sorted. */
const walk = (path: string): Array<string> => {
  if (!statSync(path).isDirectory()) return [path]
  const out: Array<string> = []
  // progress: one directory entry per iteration; the tree is finite
  for (const name of readdirSync(path).sort()) {
    const child = join(path, name)
    if (statSync(child).isDirectory()) out.push(...walk(child))
    else if (PACKAGE.test(name)) out.push(child)
  }
  return out
}
const files = [
  ...(list === undefined ? [] : readFileSync(list, "utf8").split("\n").map((l) => l.trim()).filter((l) => l !== "").map((f) => join(root, f))),
  ...paths.flatMap(walk)
]

/** An exit as text: the value, or the error's tag and fields (or the whole cause, if it isn't one error). */
const show = (exit: Exit.Exit<unknown, unknown>): string => {
  if (Exit.isSuccess(exit)) return JSON.stringify(exit.value)
  const error = Cause.findErrorOption(exit.cause)
  if (error._tag === "None") return `cause ${String(exit.cause)}`
  const e = error.value as { readonly _tag?: string }
  return `error ${e._tag} ${JSON.stringify({ ...e })}`
}

/** Bytes inflated while `effect` runs. */
const bytesOf = <A, E>(effect: Effect.Effect<A, E>) => {
  let bytes = 0
  const meter = { add: (unit: string, count: number) => void (unit === "bytes" && (bytes += count)), turn: () => {} }
  return Effect.map(Effect.exit(Effect.provideService(effect, WorkMeter, meter)), (exit) => ({ exit, bytes }))
}

let checked = 0
let sheets = 0
let rowsFailed = 0
let noBytes = 0
let reread = 0
let detailsErrors = 0
let differences = 0
// progress: one file per iteration
for (const file of files) {
  const bytes = new Uint8Array(readFileSync(file))
  const opened = await Effect.runPromiseExit(Spreadsheet.read(bytes))
  if (Exit.isFailure(opened) || (opened.value.format !== "xlsx" && opened.value.format !== "xlsb")) continue
  const fresh = await Effect.runPromiseExit(Spreadsheet.read(bytes))
  if (Exit.isFailure(fresh)) continue
  checked++
  // progress: s up to the sheet count
  for (let s = 0; s < opened.value.sheets.length; s++) {
    sheets++
    const rows = await Effect.runPromiseExit(Stream.runDrain(Workbook.rows(opened.value, s)))
    if (Exit.isFailure(rows)) rowsFailed++
    const after = await Effect.runPromise(bytesOf(Workbook.sheetDetails(opened.value, s)))
    if (after.bytes === 0) noBytes++
    else reread++
    const alone = show(await Effect.runPromiseExit(Workbook.sheetDetails(fresh.value, s)))
    if (!alone.startsWith("{")) detailsErrors++
    const shown = show(after.exit)
    if (shown !== alone) {
      differences++
      console.log(`DIFF ${file} sheet ${s}\n  after rows: ${shown.slice(0, 300)}\n  alone:      ${alone.slice(0, 300)}`)
    }
  }
}
console.log(JSON.stringify({ files: checked, sheets, rowsFailed, noBytes, reread, detailsErrors, differences }))
