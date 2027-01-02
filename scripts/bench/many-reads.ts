/**
 * Reads many workbooks in one process, the way a server, a worker pool or a
 * CLI over many files would, and asks two questions:
 *
 * 1. Speed: is a read as fast after hundreds of reads of other workbooks as
 *    in a process that only ever read that one file? Each run is one fresh
 *    Node process. It first reads `--warm-reads` files rotating over a warm
 *    list (none for the `fresh` scenario), then the target file `--reads`
 *    times, timing every phase of every read: open (`Spreadsheet.read`),
 *    rows (every row of every sheet), details (`Workbook.sheetDetails` of
 *    every sheet) and records (`Spreadsheet.toRecords` over every sheet with
 *    the first row as header). Per target, scenario (and tree) it prints the
 *    median over rounds of the first read and of the steady state (the
 *    median of the last half of the reads), and, for warmed runs, the warm
 *    list's first and last pass, so a slowdown that builds up over a mix
 *    shows too.
 * 2. Memory (`--memory`): reads the files rotating `--reads` times with
 *    nothing kept, and prints the heap after a full GC and the resident
 *    memory every `--sample` reads. A heap that keeps growing is a leak.
 *
 * Not a test: the numbers depend on the machine and its load.
 *
 * Run: node scripts/bench/many-reads.ts [--rounds N] [--tree DIR]... [--reads N] [--warm-reads N]
 *        [--warm NAME=LISTFILE]... [--phases open,rows,details,records] TARGET...
 *      node scripts/bench/many-reads.ts --memory [--reads N] [--sample N] [--tree DIR] FILE... | --list LISTFILE
 *
 * A list file has one path per line. Scenarios: `fresh` (no warm-up) and one
 * per `--warm`. With `--tree DIR` (twice or more: checkouts with this script
 * and their dependencies installed), every round runs each scenario with each
 * tree's reader, interleaved, so load changes hit every tree alike.
 */
import { execFileSync } from "node:child_process"
import { readFileSync } from "node:fs"
import { fileURLToPath } from "node:url"

const self = fileURLToPath(import.meta.url)
const PHASES = ["open", "rows", "details", "records"] as const

const readList = (path: string): Array<string> =>
  readFileSync(path, "utf8").split("\n").map((line) => line.trim()).filter((line) => line !== "" && !line.startsWith("#"))

const loadReader = async () => {
  const { Effect, Stream } = await import("effect")
  const Spreadsheet = await import("../../src/Spreadsheet.ts")
  const Workbook = await import("../../src/Workbook.ts")
  /** One read of `bytes`, phase by phase: the ms of each, and a count of what came out. */
  return async (bytes: Uint8Array, phases: ReadonlySet<string>): Promise<{ ms: Record<string, number>; out: string }> => {
    const ms: Record<string, number> = {}
    let t = performance.now()
    const lap = (name: string) => {
      const now = performance.now()
      ms[name] = now - t
      t = now
    }
    let rows = 0
    let cells = 0
    let values = 0
    let records = 0
    let keys = 0
    try {
      const workbook = await Effect.runPromise(Spreadsheet.read(bytes))
      lap("open")
      const sheets = workbook.sheets.length
      if (phases.has("rows")) {
        // progress: s up to the sheet count
        for (let s = 0; s < sheets; s++) {
          await Effect.runPromise(Stream.runForEach(Workbook.rows(workbook, s), (row) =>
            Effect.sync(() => {
              rows++
              // progress: c up to row.cells.length
              for (let c = 0; c < row.cells.length; c++) {
                cells++
                if (row.cells[c]!._tag !== "Empty") values++
              }
            })))
        }
        lap("rows")
      }
      if (phases.has("details")) {
        // progress: s up to the sheet count
        for (let s = 0; s < sheets; s++) {
          const details = await Effect.runPromise(Workbook.sheetDetails(workbook, s))
          values += details.merges.length + details.hiddenColumns.length
        }
        lap("details")
      }
      if (phases.has("records")) {
        // progress: s up to the sheet count
        for (let s = 0; s < sheets; s++) {
          await Effect.runPromise(Stream.runForEach(Spreadsheet.toRecords(Workbook.rows(workbook, s), { header: "first-row" }), (record) =>
            Effect.sync(() => {
              records++
              // progress: one turn per key
              for (const _ in record) keys++
            })))
        }
        lap("records")
      }
      return { ms, out: `${workbook.format}:${sheets}s:${rows}r:${cells}c:${values}v:${records}rec:${keys}k` }
    } catch (error) {
      return { ms, out: `error:${String(error).slice(0, 80)}` }
    }
  }
}

const median = (values: ReadonlyArray<number>): number => {
  const sorted = [...values].sort((a, b) => a - b)
  return sorted[Math.floor(sorted.length / 2)]!
}

const round1 = (n: number) => Math.round(n * 10) / 10

/** A speed run: the warm list, then the target. Prints one JSON line. */
const speedOnce = async (target: string, reads: number, warmList: string | undefined, warmReads: number, phases: ReadonlySet<string>) => {
  const read = await loadReader()
  const warm = warmList === undefined ? [] : readList(warmList).filter((file) => file !== target)
  const total = (ms: Record<string, number>) => Object.values(ms).reduce((a, b) => a + b, 0)
  let firstPass = 0
  let lastPass = 0
  if (warm.length > 0) {
    const bytes = warm.map((file) => new Uint8Array(readFileSync(file)))
    const passes = Math.max(1, Math.floor(warmReads / warm.length))
    // progress: p up to passes, i up to warm.length
    for (let p = 0; p < passes; p++) {
      let sum = 0
      for (let i = 0; i < warm.length; i++) sum += total((await read(bytes[i]!, phases)).ms)
      if (p === 0) firstPass = sum
      lastPass = sum
    }
  }
  const bytes = new Uint8Array(readFileSync(target))
  const runs: Array<Record<string, number>> = []
  const outs = new Set<string>()
  // progress: r up to reads
  for (let r = 0; r < reads; r++) {
    const { ms, out } = await read(bytes, phases)
    runs.push(ms)
    outs.add(out)
  }
  const late = runs.slice(Math.floor(runs.length / 2))
  const pick = (ms: Record<string, number>) => Object.fromEntries(Object.entries(ms).map(([k, v]) => [k, round1(v)]))
  console.log(JSON.stringify({
    first: pick(runs[0]!),
    steady: pick(Object.fromEntries(Object.keys(runs[0]!).map((k) => [k, median(late.map((ms) => ms[k]!))]))),
    warmFirstPass: round1(firstPass),
    warmLastPass: round1(lastPass),
    out: [...outs].join(" ")
  }))
}

/** A memory run: the files rotating, nothing kept; heap after GC and RSS every `sample` reads. */
const memoryOnce = async (files: ReadonlyArray<string>, reads: number, sample: number) => {
  const gc = (globalThis as { gc?: () => void }).gc
  if (gc === undefined) throw new Error("run with --expose-gc")
  const read = await loadReader()
  const phases = new Set<string>(PHASES)
  const bytes = files.map((file) => new Uint8Array(readFileSync(file)))
  const samples: Array<{ reads: number; heapMB: number; rssMB: number; externalMB: number }> = []
  const take = (n: number) => {
    gc()
    gc()
    const usage = process.memoryUsage()
    samples.push({ reads: n, heapMB: round1(usage.heapUsed / 2 ** 20), rssMB: round1(usage.rss / 2 ** 20), externalMB: round1((usage.external + usage.arrayBuffers) / 2 ** 20) })
  }
  take(0)
  // progress: r up to reads
  for (let r = 0; r < reads; r++) {
    await read(bytes[r % bytes.length]!, phases)
    if ((r + 1) % sample === 0) take(r + 1)
  }
  console.log(JSON.stringify({ samples }))
}

const args = process.argv.slice(2)
if (args[0] === "--speed-once") {
  const [, target, reads, warmList, warmReads, phases] = args
  await speedOnce(target!, Number(reads), warmList === "-" ? undefined : warmList, Number(warmReads), new Set(phases!.split(",")))
} else if (args[0] === "--memory-once") {
  const [, list, reads, sample] = args
  await memoryOnce(readList(list!), Number(reads), Number(sample))
} else {
  let rounds = 3
  let reads = 40
  let warmReads = 400
  let sample = 100
  let memory = false
  let phases: string = PHASES.join(",")
  let list: string | undefined
  const trees: Array<string> = []
  const warms: Array<[string, string]> = []
  const files: Array<string> = []
  // progress: i increases by 1 or 2 each turn, up to args.length
  for (let i = 0; i < args.length; i++) {
    const arg = args[i]!
    if (arg === "--rounds") rounds = Number(args[++i])
    else if (arg === "--reads") reads = Number(args[++i])
    else if (arg === "--warm-reads") warmReads = Number(args[++i])
    else if (arg === "--sample") sample = Number(args[++i])
    else if (arg === "--memory") memory = true
    else if (arg === "--phases") phases = args[++i]!
    else if (arg === "--list") list = args[++i]!
    else if (arg === "--tree") trees.push(args[++i]!)
    else if (arg === "--warm") {
      const [name, path] = args[++i]!.split("=")
      warms.push([name!, path!])
    } else files.push(arg)
  }
  const scripts = trees.length === 0 ? [self] : trees.map((tree) => `${tree}/scripts/bench/many-reads.ts`)
  const treeName = (k: number) => (trees.length === 0 ? {} : { tree: trees[k]!.split("/").slice(-1)[0] })
  const run = (script: string, childArgs: ReadonlyArray<string>, nodeArgs: ReadonlyArray<string> = []): Record<string, unknown> => {
    try {
      const out = execFileSync(process.execPath, ["--max-old-space-size=8192", ...nodeArgs, script, ...childArgs], {
        encoding: "utf8",
        maxBuffer: 1 << 24,
        stdio: ["ignore", "pipe", "pipe"],
        timeout: 3_600_000
      })
      return JSON.parse(out.trim().split("\n").at(-1)!)
    } catch (error) {
      const e = error as { stderr?: string; status?: number }
      return { error: `exit ${e.status}: ${(e.stderr ?? "").trim().split("\n").slice(-3).join(" / ")}` }
    }
  }
  if (memory) {
    if (list === undefined) {
      const { writeFileSync, mkdtempSync } = await import("node:fs")
      const { tmpdir } = await import("node:os")
      list = `${mkdtempSync(`${tmpdir()}/many-reads-`)}/list.txt`
      writeFileSync(list, files.join("\n"))
    }
    scripts.forEach((script, k) => {
      console.log(JSON.stringify({ ...treeName(k), ...run(script, ["--memory-once", list!, String(reads), String(sample)], ["--expose-gc"]) }))
    })
  } else {
    const scenarios: Array<[string, string]> = [["fresh", "-"], ...warms]
    for (const target of files) {
      // results[scenario][tree] = runs
      const results = scenarios.map(() => scripts.map((): Array<Record<string, unknown>> => []))
      // progress: r up to rounds; s, k up to their lengths, the tree order turning each round
      for (let r = 0; r < rounds; r++) {
        for (let s = 0; s < scenarios.length; s++) {
          for (let k0 = 0; k0 < scripts.length; k0++) {
            const k = (k0 + r) % scripts.length
            const [name, warm] = scenarios[s]!
            results[s]![k]!.push(run(scripts[k]!, ["--speed-once", target, String(reads), warm, name === "fresh" ? "0" : String(warmReads), phases]))
          }
        }
      }
      results.forEach((byTree, s) => {
        byTree.forEach((runs, k) => {
          const ok = runs.filter((one) => one.error === undefined)
          const phase = (key: "first" | "steady") =>
            ok.length === 0 ? null : Object.fromEntries(Object.keys(ok[0]![key] as object).map((p) => [p, median(ok.map((one) => (one[key] as Record<string, number>)[p]!))]))
          const warmPass = (key: string) => (ok.length === 0 ? null : median(ok.map((one) => one[key] as number)))
          console.log(JSON.stringify({
            file: target.split("/").slice(-1)[0],
            scenario: scenarios[s]![0],
            ...treeName(k),
            rounds: ok.length,
            first: phase("first"),
            steady: phase("steady"),
            ...(scenarios[s]![0] === "fresh" ? {} : { warmFirstPass: warmPass("warmFirstPass"), warmLastPass: warmPass("warmLastPass") }),
            out: [...new Set(ok.map((one) => one.out))].join(" | "),
            ...(ok.length < runs.length ? { error: runs.find((one) => one.error !== undefined)!.error } : {})
          }))
        })
      })
    }
  }
}
