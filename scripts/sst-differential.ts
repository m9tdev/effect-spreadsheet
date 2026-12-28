/**
 * Reads the shared strings of every XLS in the corpus and checks they are
 * the same strings (test/helpers/sst.ts): decoded from the places the open
 * noted (every SST deferred, however small), as the reader gives them (a
 * small SST decoded at open), and by one walk that decodes each string as
 * it reads it. The corpus: test/corpus/generated, test/corpus/hidden-rows and,
 * when fetched, the SheetJS test files in test/corpus/.cache. Every file is
 * probed by its bytes, whatever its name; BIFF8 and BIFF5 workbooks count
 * (BIFF5 has no SST).
 *
 * Run: node scripts/sst-differential.ts
 * Prints the counts, and each file whose strings differ; exit code 1 if any.
 */
import { readdirSync, readFileSync, statSync } from "node:fs"
import { join, relative } from "node:path"
import { fileURLToPath } from "node:url"
import { Result } from "effect"
import { probeXls, workbookStream } from "../src/internal/probe.ts"
import * as SpreadsheetLimits from "../src/SpreadsheetLimits.ts"
import { compareSst } from "../test/helpers/sst.ts"

const root = join(fileURLToPath(import.meta.url), "../..")
const dirs = ["test/corpus/generated", "test/corpus/hidden-rows", "test/corpus/.cache/sheetjs/test_files"].map((d) => join(root, d))

/** Every regular file under `dir`, following symbolic links (the cache may be one). */
const walk = (dir: string, out: Array<string>): Array<string> => {
  let names: Array<string>
  try {
    names = readdirSync(dir)
  } catch {
    return out
  }
  // progress: one name per iteration; directories are walked once each (no cycles in the corpus)
  for (const name of names) {
    const path = join(dir, name)
    const stat = statSync(path, { throwIfNoEntry: false })
    if (stat?.isDirectory() === true) walk(path, out)
    else if (stat?.isFile() === true) out.push(path)
  }
  return out
}

const limits = SpreadsheetLimits.defaults
const quiet = { add: () => {}, turn: () => {} }
const counts = { files: 0, xls: 0, biff5: 0, noSst: 0, openFailed: 0, compared: 0, strings: 0, empty: 0, runs: 0, continued: 0, different: 0 }
const files = dirs.flatMap((dir) => walk(dir, [])).sort()
// progress: one file per iteration
for (const path of files) {
  counts.files++
  const probe = probeXls(new Uint8Array(readFileSync(path)), limits, quiet)
  if (Result.isFailure(probe) || probe.success._tag !== "Biff") continue
  const stream = workbookStream(probe.success)
  if (Result.isFailure(stream)) continue
  counts.xls++
  const compared = await compareSst(stream.success, limits)
  if (compared._tag === "NoSst") {
    counts.noSst++
    // a BIFF5 workbook stream starts with a BOF of version 0x0500 (or another 0x05xx)
    if ((stream.success[5]! & 0xFF) === 0x05) counts.biff5++
    continue
  }
  if (compared._tag === "OpenFailed") {
    counts.openFailed++
    continue
  }
  counts.compared++
  counts.strings += compared.walked.length
  counts.empty += compared.empty
  counts.runs += compared.runs
  counts.continued += compared.continued
  // progress: two lists per file
  for (const [way, list] of [["deferred", compared.deferred], ["as read", compared.decoded]] as const) {
    const same = list.length === compared.walked.length && list.every((s, k) => s === compared.walked[k])
    if (!same) {
      counts.different++
      const at = list.findIndex((s, k) => s !== compared.walked[k])
      console.log(`DIFFERENT ${relative(root, path)} (${way}): ${list.length} vs ${compared.walked.length} strings, first difference at ${at}`)
    }
  }
}
console.log(JSON.stringify(counts))
process.exit(counts.different > 0 ? 1 : 0)
