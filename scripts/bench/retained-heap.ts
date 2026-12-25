/**
 * Memory the reader's output keeps alive: the live heap after a full GC,
 * at three points of one read of FILE in a fresh Node process.
 * - openedMB: after `Spreadsheet.read`, the workbook kept;
 * - rowsKeptMB: after every row of every sheet is read and kept, the way an
 *   app that collects all rows holds them (the XLSX shared strings are
 *   loaded by then);
 * - rowsDroppedMB: the same workbook once those rows are dropped (what stays
 *   is the workbook and what it loaded, such as the shared strings).
 * maxRssMB is the process's peak resident memory (Node itself is about
 * 50 MB of it). With `--drop-rows` the rows are not kept while reading, so
 * maxRssMB is that of a streaming read (rowsKeptMB is then left out).
 * The heap figures are `heapUsed`: they leave out the input bytes, which
 * the workbook keeps (array buffers are memory outside the JS heap).
 *
 * Run: node scripts/bench/retained-heap.ts [--rounds N] [--drop-rows] [--node-arg ARG]... [--tree DIR]... FILE...
 *
 * Each round of each tree runs in its own process (`node --expose-gc`); the
 * median and the min of the rounds are printed per file and tree. A tree is
 * a checkout with its dependencies installed: its `src` does the read, so
 * main can be measured without this script in it. Several trees are run
 * interleaved, so load changes on the machine hit every tree alike. Without
 * `--tree`, this checkout. Not a test: heap numbers move little from run to
 * run, maxRssMB more.
 */
import { execFileSync } from "node:child_process"
import { readFileSync } from "node:fs"
import { createRequire } from "node:module"
import { resolve } from "node:path"
import { fileURLToPath, pathToFileURL } from "node:url"

const self = fileURLToPath(import.meta.url)
const MB = 1024 * 1024

/** One read in this process, with the reader of `tree`; prints its JSON line. */
const once = async (tree: string, path: string, keepRows: boolean) => {
  const gc = (globalThis as { gc?: () => void }).gc
  if (gc === undefined) throw new Error("run with --expose-gc")
  const heap = () => {
    // twice: the first full GC can leave what finalizers free to the next
    gc()
    gc()
    return Math.round(process.memoryUsage().heapUsed / MB)
  }
  // the tree's own Effect, the one its reader is built with
  const { Effect, Stream } = await import(pathToFileURL(createRequire(`${tree}/package.json`).resolve("effect")).href)
  const Spreadsheet = await import(pathToFileURL(`${tree}/src/Spreadsheet.ts`).href)
  const Workbook = await import(pathToFileURL(`${tree}/src/Workbook.ts`).href)
  const workbook = await Effect.runPromise(Spreadsheet.read(new Uint8Array(readFileSync(path))))
  const openedMB = heap()
  const kept: Array<unknown> = []
  let rows = 0
  // progress: s up to the sheet count
  for (let s = 0; s < workbook.sheets.length; s++) {
    await Effect.runPromise(Stream.runForEach(Workbook.rows(workbook, s), (row: unknown) =>
      Effect.sync(() => {
        rows++
        if (keepRows) kept.push(row)
      })))
  }
  const rowsKeptMB = heap()
  const keptRows = kept.length
  // emptied in place: an array only unlinked from `kept` stayed alive in tries
  kept.length = 0
  const rowsDroppedMB = heap()
  console.log(JSON.stringify({
    openedMB,
    ...(keepRows ? { rowsKeptMB } : {}),
    rowsDroppedMB,
    maxRssMB: Math.round(process.resourceUsage().maxRSS / 1024),
    rows,
    keptRows,
    // the workbook stays alive up to here, so rowsDroppedMB counts it
    sheets: workbook.sheets.length
  }))
}

const median = (values: ReadonlyArray<number>) => {
  const sorted = [...values].sort((a, b) => a - b)
  return sorted[Math.floor(sorted.length / 2)]!
}

const args = process.argv.slice(2)
if (args[0] === "--once") {
  await once(args[1]!, args[2]!, args[3] !== "--drop-rows")
} else {
  let rounds = 3
  let dropRows = false
  const nodeArgs: Array<string> = []
  const trees: Array<string> = []
  const files: Array<string> = []
  // progress: i increases by 1 or 2 each turn, up to args.length
  for (let i = 0; i < args.length; i++) {
    if (args[i] === "--rounds") rounds = Number(args[++i])
    else if (args[i] === "--drop-rows") dropRows = true
    else if (args[i] === "--node-arg") nodeArgs.push(args[++i]!)
    else if (args[i] === "--tree") trees.push(resolve(args[++i]!))
    else files.push(args[i]!)
  }
  if (trees.length === 0) trees.push(fileURLToPath(new URL("../..", import.meta.url)))
  const runOnce = (tree: string, file: string): Record<string, number | string> => {
    try {
      const out = execFileSync(
        process.execPath,
        ["--expose-gc", ...nodeArgs, self, "--once", tree, file, ...(dropRows ? ["--drop-rows"] : [])],
        { encoding: "utf8", maxBuffer: 1 << 20, stdio: ["ignore", "pipe", "pipe"] }
      )
      return JSON.parse(out.trim().split("\n").at(-1)!)
    } catch (error) {
      const e = error as { stderr?: string; status?: number }
      return { error: `exit ${e.status}: ${(e.stderr ?? "").trim().split("\n").at(-1) ?? ""}` }
    }
  }
  const keys = ["openedMB", ...(dropRows ? [] : ["rowsKeptMB"]), "rowsDroppedMB", "maxRssMB"]
  for (const file of files) {
    const runs: Array<Array<Record<string, number | string>>> = trees.map(() => [])
    // progress: r up to rounds
    for (let r = 0; r < rounds; r++) {
      // progress: t up to trees.length; the order turns each round
      for (let t = 0; t < trees.length; t++) {
        const k = (t + r) % trees.length
        if (runs[k]!.some((run) => run.error !== undefined)) continue
        runs[k]!.push(runOnce(trees[k]!, file))
      }
    }
    runs.forEach((treeRuns, k) => {
      const ok = treeRuns.filter((run) => run.error === undefined)
      const of = (key: string, pick: (values: ReadonlyArray<number>) => number) =>
        ok.length > 0 ? pick(ok.map((run) => run[key] as number)) : null
      console.log(JSON.stringify({
        file: file.split("/").slice(-1)[0],
        tree: trees[k],
        rounds: ok.length,
        rows: ok[0]?.rows ?? null,
        ...Object.fromEntries(keys.map((key) => [key, of(key, median)])),
        min: Object.fromEntries(keys.map((key) => [key, of(key, (values) => Math.min(...values))])),
        ...(ok.length < treeRuns.length ? { error: treeRuns.at(-1)!.error } : {})
      }))
    })
  }
}
