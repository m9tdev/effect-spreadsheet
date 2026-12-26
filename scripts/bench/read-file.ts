/**
 * Reads whole files the way an app would: `Spreadsheet.read`, then every row
 * of every sheet. Each round runs in a fresh Node process, so peak memory is
 * that one read's; the median of the rounds is printed per file. Not a test:
 * the numbers depend on the machine and its load (cpuMs less so than ms).
 *
 * Run: node scripts/bench/read-file.ts [--rounds N] [--node-arg ARG]... [--tree DIR]... [--records] FILE...
 *
 * With `--tree DIR` (twice or more: a checkout of main and one of a branch,
 * each with this script and its dependencies installed), each round reads
 * every file once with each tree's reader, interleaved, so load changes on
 * the machine hit every tree alike; the medians and the fastest round (min)
 * are printed per file and tree.
 *
 * With `--records`, each sheet's rows go through `Spreadsheet.toRecords`
 * (the first row as the header) and every key and value of every record is
 * read, as an app reading records would; `rows` and `cells` then count
 * records and keys.
 *
 * Per file: openMs (Spreadsheet.read), rowsMs (streaming all rows), ms (both),
 * cpuMs (process CPU of both), maxRssMB (the process's peak resident memory,
 * including Node itself, about 50 MB), and a fingerprint of the output
 * (sheets, rows, cells and a hash of every value) that must stay the same
 * when the reader changes.
 */
import { execFileSync } from "node:child_process"
import { readFileSync } from "node:fs"
import { fileURLToPath } from "node:url"

const self = fileURLToPath(import.meta.url)

/** One read in this process; prints its JSON line. */
const once = async (path: string, records: boolean) => {
  const { Effect, Stream } = await import("effect")
  const Spreadsheet = await import("../../src/Spreadsheet.ts")
  const Workbook = await import("../../src/Workbook.ts")
  const bytes = new Uint8Array(readFileSync(path))
  let rows = 0
  let cells = 0
  // FNV-1a over every cell's tag, column and value, so a changed output shows
  let hash = 0x811c9dc5
  const mix = (text: string) => {
    // progress: i up to text.length
    for (let i = 0; i < text.length; i++) hash = Math.imul(hash ^ text.charCodeAt(i), 0x01000193)
  }
  const cpuStart = process.cpuUsage()
  const start = performance.now()
  const workbook = await Effect.runPromise(Spreadsheet.read(bytes))
  const opened = performance.now()
  // progress: s up to the sheet count
  for (let s = 0; s < workbook.sheets.length; s++) {
    if (records) {
      await Effect.runPromise(Stream.runForEach(Spreadsheet.toRecords(Workbook.rows(workbook, s), { header: "first-row" }), (record) =>
        Effect.sync(() => {
          rows++
          // progress: one key per iteration
          for (const key in record) {
            cells++
            const value = record[key]
            mix(`${key}:${String(value instanceof Date ? value.getTime() : value)}|`)
          }
        })))
      continue
    }
    await Effect.runPromise(Stream.runForEach(Workbook.rows(workbook, s), (row) =>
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
  const end = performance.now()
  const cpu = process.cpuUsage(cpuStart)
  console.log(JSON.stringify({
    openMs: Math.round(opened - start),
    rowsMs: Math.round(end - opened),
    ms: Math.round(end - start),
    cpuMs: Math.round((cpu.user + cpu.system) / 1000),
    maxRssMB: Math.round(process.resourceUsage().maxRSS / 1024),
    fingerprint: `${workbook.format}:${workbook.sheets.length}s:${rows}r:${cells}c:${(hash >>> 0).toString(16)}`
  }))
}

const median = (values: ReadonlyArray<number>) => {
  const sorted = [...values].sort((a, b) => a - b)
  return sorted[Math.floor(sorted.length / 2)]!
}

const args = process.argv.slice(2)
if (args[0] === "--once") {
  await once(args[1]!, args[2] === "--records")
} else {
  let rounds = 5
  const nodeArgs: Array<string> = []
  const trees: Array<string> = []
  const files: Array<string> = []
  let records = false
  // progress: i increases by 1 or 2 each turn, up to args.length
  for (let i = 0; i < args.length; i++) {
    if (args[i] === "--rounds") rounds = Number(args[++i])
    else if (args[i] === "--node-arg") nodeArgs.push(args[++i]!)
    else if (args[i] === "--tree") trees.push(args[++i]!)
    else if (args[i] === "--records") records = true
    else files.push(args[i]!)
  }
  const scripts = trees.length === 0 ? [self] : trees.map((tree) => `${tree}/scripts/bench/read-file.ts`)
  const runOnce = (script: string, file: string): Record<string, number | string> => {
    try {
      const out = execFileSync(process.execPath, [...nodeArgs, script, "--once", file, ...(records ? ["--records"] : [])], {
        encoding: "utf8",
        maxBuffer: 1 << 20,
        stdio: ["ignore", "pipe", "pipe"]
      })
      return JSON.parse(out.trim().split("\n").at(-1)!)
    } catch (error) {
      const e = error as { stderr?: string; status?: number }
      return { error: `exit ${e.status}: ${(e.stderr ?? "").trim().split("\n").at(-1) ?? ""}` }
    }
  }
  const keys = ["openMs", "rowsMs", "ms", "cpuMs", "maxRssMB"] as const
  for (const file of files) {
    const runs: Array<Array<Record<string, number | string>>> = scripts.map(() => [])
    // progress: r up to rounds
    for (let r = 0; r < rounds; r++) {
      // progress: t up to scripts.length; the order turns each round
      for (let t = 0; t < scripts.length; t++) {
        const k = (t + r) % scripts.length
        if (runs[k]!.some((run) => run.error !== undefined)) continue
        runs[k]!.push(runOnce(scripts[k]!, file))
      }
    }
    runs.forEach((treeRuns, k) => {
      const ok = treeRuns.filter((run) => run.error === undefined)
      const prints = [...new Set(ok.map((run) => run.fingerprint))]
      console.log(JSON.stringify({
        file: file.split("/").slice(-1)[0],
        ...(trees.length === 0 ? {} : { tree: trees[k] }),
        rounds: ok.length,
        ...Object.fromEntries(keys.map((key) => [key, ok.length > 0 ? median(ok.map((run) => run[key] as number)) : null])),
        ...(trees.length === 0 ? {} : {
          min: Object.fromEntries(keys.map((key) => [key, ok.length > 0 ? Math.min(...ok.map((run) => run[key] as number)) : null]))
        }),
        fingerprint: prints.length === 1 ? prints[0] : prints,
        ...(ok.length < treeRuns.length ? { error: treeRuns.at(-1)!.error } : {})
      }))
    })
  }
}
