/**
 * Reads whole files phase by phase, the way an app might: `Spreadsheet.read`
 * (open), every row of every sheet (rows), `Workbook.sheetDetails` of every
 * sheet (details), and `Spreadsheet.toRecords` over every sheet with the
 * first row as header (records). Each round runs in a fresh Node process;
 * the median of the rounds is printed per file (and per tree). Not a test:
 * the numbers depend on the machine and its load.
 *
 * Run: node scripts/bench/phases.ts [--rounds N] [--tree DIR]... [--phases open,rows,details,records] [--sheet N] [--take N] FILE...
 *
 * `--sheet N` reads only sheet N (0-based) in the later phases; `--take N`
 * reads only the first N rows of each sheet in the rows phase.
 *
 * With `--tree DIR` (twice or more), each round reads every file once with
 * each tree's reader, interleaved. Per file: ms of each phase, the peak
 * resident memory after each phase (maxRSS only grows, so a phase that
 * raises it shows), and a fingerprint of the rows, details and records.
 */
import { execFileSync } from "node:child_process"
import { readFileSync } from "node:fs"
import { fileURLToPath } from "node:url"

const self = fileURLToPath(import.meta.url)

const once = async (path: string, phases: ReadonlySet<string>, only: number | undefined, take: number | undefined) => {
  const { Effect, Stream } = await import("effect")
  const Spreadsheet = await import("../../src/Spreadsheet.ts")
  const Workbook = await import("../../src/Workbook.ts")
  const bytes = new Uint8Array(readFileSync(path))
  let hash = 0x811c9dc5
  const mix = (text: string) => {
    // progress: i up to text.length
    for (let i = 0; i < text.length; i++) hash = Math.imul(hash ^ text.charCodeAt(i), 0x01000193)
  }
  const out: Record<string, number | string> = {}
  const rss = () => Math.round(process.resourceUsage().maxRSS / 1024)
  let t = performance.now()
  const lap = (name: string) => {
    const now = performance.now()
    out[`${name}Ms`] = Math.round(now - t)
    out[`${name}MB`] = rss()
    t = performance.now()
  }
  const workbook = await Effect.runPromise(Spreadsheet.read(bytes))
  lap("open")
  const first = only ?? 0
  const end = only === undefined ? workbook.sheets.length : only + 1
  mix(`${workbook.sheets.length}:${workbook.definedNames.length}:${JSON.stringify(workbook.definedNames.slice(0, 50))}`)
  let rows = 0
  let cells = 0
  if (phases.has("rows")) {
    // progress: s up to the sheet count
    for (let s = first; s < end; s++) {
      const all = Workbook.rows(workbook, s)
      await Effect.runPromise(Stream.runForEach(take === undefined ? all : Stream.take(all, take), (row) =>
        Effect.sync(() => {
          rows++
          mix(`r${row.index}${row.hidden ? "h" : ""}`)
          // progress: c up to row.cells.length
          for (let c = 0; c < row.cells.length; c++) {
            const cell = row.cells[c] as unknown as Record<string, unknown>
            cells++
            const value = cell.value instanceof Date ? cell.value.getTime() : cell.value
            mix(`${cell._tag}${cell.column}:${String(value)}|${String(cell.formula ?? "")}|${String(cell.numFmt ?? "")}`)
          }
        })))
    }
    lap("rows")
  }
  if (phases.has("details")) {
    // progress: s up to the sheet count
    for (let s = first; s < end; s++) {
      const details = await Effect.runPromise(Workbook.sheetDetails(workbook, s))
      mix(JSON.stringify(details.dimension ?? null))
      mix(`${details.hiddenColumns.length}:${details.merges.length}`)
      for (const m of details.merges) mix(`${m.firstRow},${m.lastRow},${m.firstColumn},${m.lastColumn}`)
      for (const c of details.hiddenColumns) mix(`${c.first},${c.last}`)
    }
    lap("details")
  }
  let records = 0
  if (phases.has("records")) {
    // progress: s up to the sheet count
    for (let s = first; s < end; s++) {
      await Effect.runPromise(Stream.runForEach(Spreadsheet.toRecords(Workbook.rows(workbook, s), { header: "first-row" }), (record) =>
        Effect.sync(() => {
          records++
          // progress: one turn per key
          for (const key in record) mix(key)
        })))
    }
    lap("records")
  }
  out.fingerprint = `${workbook.format}:${workbook.sheets.length}s:${rows}r:${cells}c:${records}rec:${(hash >>> 0).toString(16)}`
  console.log(JSON.stringify(out))
}

const median = (values: ReadonlyArray<number>) => {
  const sorted = [...values].sort((a, b) => a - b)
  return sorted[Math.floor(sorted.length / 2)]!
}

const args = process.argv.slice(2)
if (args[0] === "--once") {
  const number = (arg: string | undefined) => (arg === undefined || arg === "-" ? undefined : Number(arg))
  await once(args[2]!, new Set(args[1]!.split(",")), number(args[3]), number(args[4]))
} else {
  let rounds = 3
  let phases = "open,rows,details,records"
  let sheet: string | undefined
  let take: string | undefined
  const trees: Array<string> = []
  const files: Array<string> = []
  // progress: i increases by 1 or 2 each turn, up to args.length
  for (let i = 0; i < args.length; i++) {
    if (args[i] === "--rounds") rounds = Number(args[++i])
    else if (args[i] === "--tree") trees.push(args[++i]!)
    else if (args[i] === "--phases") phases = args[++i]!
    else if (args[i] === "--sheet") sheet = args[++i]!
    else if (args[i] === "--take") take = args[++i]!
    else files.push(args[i]!)
  }
  const scripts = trees.length === 0 ? [self] : trees.map((tree) => `${tree}/scripts/bench/phases.ts`)
  const runOnce = (script: string, file: string): Record<string, number | string> => {
    try {
      const out = execFileSync(process.execPath, ["--max-old-space-size=8192", script, "--once", phases, file, sheet ?? "-", take ?? "-"], {
        encoding: "utf8",
        maxBuffer: 1 << 20,
        stdio: ["ignore", "pipe", "pipe"],
        timeout: 600_000
      })
      return JSON.parse(out.trim().split("\n").at(-1)!)
    } catch (error) {
      const e = error as { stderr?: string; status?: number }
      return { error: `exit ${e.status}: ${(e.stderr ?? "").trim().split("\n").slice(-3).join(" / ")}` }
    }
  }
  for (const file of files) {
    const runs: Array<Array<Record<string, number | string>>> = scripts.map(() => [])
    // progress: r up to rounds
    for (let r = 0; r < rounds; r++) {
      // progress: k up to scripts.length; the order turns each round
      for (let k0 = 0; k0 < scripts.length; k0++) {
        const k = (k0 + r) % scripts.length
        if (runs[k]!.some((run) => run.error !== undefined)) continue
        runs[k]!.push(runOnce(scripts[k]!, file))
      }
    }
    runs.forEach((treeRuns, k) => {
      const ok = treeRuns.filter((run) => run.error === undefined)
      const keys = ok.length > 0 ? Object.keys(ok[0]!).filter((key) => key !== "fingerprint") : []
      const prints = [...new Set(ok.map((run) => run.fingerprint))]
      console.log(JSON.stringify({
        file: file.split("/").slice(-1)[0],
        ...(trees.length === 0 ? {} : { tree: trees[k]!.split("/").slice(-1)[0] }),
        rounds: ok.length,
        ...Object.fromEntries(keys.map((key) => [key, median(ok.map((run) => run[key] as number))])),
        fingerprint: prints.length === 1 ? prints[0] : prints,
        ...(ok.length < treeRuns.length ? { error: treeRuns.at(-1)!.error } : {})
      }))
    })
  }
}
