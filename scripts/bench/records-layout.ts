/**
 * Counts how many records V8 keeps in a fast layout, against a slow
 * (dictionary) one: the records of every corpus sheet (the committed
 * fixtures and, when fetched, the SheetJS test files in test/corpus/.cache),
 * with the first row as the header, without and with `defval`, and the
 * records of synthetic CSVs of 25 and 40 columns whose fields are empty at
 * random with a few rates, or whose 3 optional columns are. Only records of 20 keys or more are counted:
 * V8 keeps smaller ones fast anyway. Prints one JSON line per group.
 *
 * Run: node --allow-natives-syntax scripts/bench/records-layout.ts [--jobs N] [--max-size BYTES]
 * (the flag gives the `%HasFastProperties` check). Not a test.
 */
import { spawn } from "node:child_process"
import { readdirSync, readFileSync, statSync } from "node:fs"
import { join } from "node:path"
import { fileURLToPath } from "node:url"

const self = fileURLToPath(import.meta.url)
const root = join(self, "../../..")
const corpus = join(root, "test/corpus")

/** Every regular file under `dir`, following symbolic links (the cache may be one). */
const walk = (dir: string, out: Array<string>): Array<string> => {
  let names: Array<string>
  try {
    names = readdirSync(dir)
  } catch {
    return out
  }
  // progress: one name per iteration
  for (const name of names) {
    const path = join(dir, name)
    const stat = statSync(path, { throwIfNoEntry: false })
    if (stat === undefined) continue
    if (stat.isDirectory()) {
      if (name !== "expected") walk(path, out)
    } else if (stat.isFile() && !name.endsWith(".json")) out.push(path)
  }
  return out
}

/** Per group: records of 20 keys or more, those kept fast, and the sheets that had any. */
type Counts = { wide: number; fast: number; sources: number }

const counting = async () => {
  const { Effect, Stream } = await import("effect")
  const Spreadsheet = await import("../../src/Spreadsheet.ts")
  const Workbook = await import("../../src/Workbook.ts")
  const isFast = new Function("o", "return %HasFastProperties(o)") as (o: object) => boolean
  /** Counts the records of `rows` into `counts`. */
  const count = async (
    rows: import("effect").Stream.Stream<import("../../src/Workbook.ts").Row, unknown>,
    options: object,
    counts: Counts
  ) => {
    let any = false
    await Effect.runPromise(Stream.runForEach(Spreadsheet.toRecords(rows, options as never), (record) =>
      Effect.sync(() => {
        if (Object.keys(record).length < 20) return
        any = true
        counts.wide++
        if (isFast(record)) counts.fast++
      })))
    if (any) counts.sources++
  }
  return { Effect, Spreadsheet, Workbook, count }
}

const OPTIONS: Record<string, Record<string, unknown>> = {
  "first-row": { header: "first-row" },
  "first-row, defval": { header: "first-row", defval: null }
}

/** Counts the records of the corpus files `paths`; prints one JSON line of counts per option set. */
const corpusCounts = async (paths: ReadonlyArray<string>) => {
  const { Effect, Spreadsheet, Workbook, count } = await counting()
  const counts: Record<string, Counts> = {}
  // progress: one path per iteration
  for (const path of paths) {
    try {
      const workbook = await Effect.runPromise(Spreadsheet.read(new Uint8Array(readFileSync(path))))
      // progress: s up to the sheet count
      for (let s = 0; s < workbook.sheets.length; s++) {
        // progress: one option set per iteration
        for (const [name, options] of Object.entries(OPTIONS)) {
          counts[name] ??= { wide: 0, fast: 0, sources: 0 }
          try {
            await count(Workbook.rows(workbook, s), options as never, counts[name])
          } catch {
            // a sheet that fails has no records to count
          }
        }
      }
    } catch {
      // a file that doesn't open has no records to count
    }
  }
  process.stdout.write(JSON.stringify(counts) + "\n")
}

/**
 * A CSV of `columns` columns and `rows` rows whose fields are empty with
 * probability `empty`: every field, or only those of `optional` columns.
 */
const sparseCsv = (columns: number, rows: number, empty: number, optional?: ReadonlyArray<number>): Uint8Array => {
  let seed = 12345
  const random = () => (seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff) / 0x7fffffff
  const lines = [Array.from({ length: columns }, (_, c) => `Field ${c}`).join(",")]
  // progress: r up to rows
  for (let r = 0; r < rows; r++) {
    lines.push(Array.from({ length: columns }, (_, c) => ((optional === undefined || optional.includes(c)) && random() < empty ? "" : `${c % 2 === 0 ? r : `v${c}`}`)).join(","))
  }
  return new TextEncoder().encode(lines.join("\n") + "\n")
}

const args = process.argv.slice(2)
if (args[0] === "--child") {
  await corpusCounts(readFileSync(0, "utf8").split("\n").filter((line) => line !== ""))
} else {
  let jobs = 4
  let maxSize = 256 * 1024 * 1024
  // progress: i increases by 2 each turn
  for (let i = 0; i < args.length; i += 2) {
    if (args[i] === "--jobs") jobs = Number(args[i + 1])
    else if (args[i] === "--max-size") maxSize = Number(args[i + 1])
  }
  // synthetic sparse CSVs, in this process
  const { count } = await counting()
  const Csv = await import("../../src/csv/index.ts")
  // progress: one shape per iteration
  for (const columns of [25, 40]) {
    // progress: one rate per iteration
    for (const empty of [0, 0.01, 0.05, 0.2]) {
      const bytes = sparseCsv(columns, 20_000, empty)
      // progress: one option set per iteration
      for (const [name, options] of Object.entries(OPTIONS)) {
        const counts: Counts = { wide: 0, fast: 0, sources: 0 }
        await count(Csv.rows(bytes), options as never, counts)
        console.log(JSON.stringify({ group: `csv ${columns} columns, ${empty * 100}% empty, ${name}`, ...counts }))
      }
    }
  }
  // progress: one shape per iteration
  for (const columns of [25, 40]) {
    const bytes = sparseCsv(columns, 20_000, 0.3, [3, 11, 17])
    // progress: one option set per iteration
    for (const [name, options] of Object.entries(OPTIONS)) {
      const counts: Counts = { wide: 0, fast: 0, sources: 0 }
      await count(Csv.rows(bytes), options as never, counts)
      console.log(JSON.stringify({ group: `csv ${columns} columns, columns 3, 11, 17 empty in 30% of rows, ${name}`, ...counts }))
    }
  }
  // the corpus, over child processes
  const files = walk(corpus, []).filter((path) => statSync(path).size <= maxSize)
  const bySize = [...files].sort((a, b) => statSync(b).size - statSync(a).size)
  const slices: Array<Array<string>> = Array.from({ length: jobs }, () => [])
  bySize.forEach((path, i) => slices[i % jobs]!.push(path))
  const outputs = await Promise.all(slices.map((slice) =>
    new Promise<string>((resolve, reject) => {
      const child = spawn(process.execPath, [...process.execArgv, self, "--child"], { stdio: ["pipe", "pipe", "inherit"] })
      let out = ""
      child.stdout.setEncoding("utf8")
      child.stdout.on("data", (data: string) => (out += data))
      child.on("error", reject)
      child.on("close", (code) => (code === 0 ? resolve(out) : reject(new Error(`child exited with ${code}`))))
      child.stdin.end(slice.join("\n"))
    })
  ))
  const total: Record<string, Counts> = {}
  // progress: one child's line per iteration
  for (const line of outputs.join("").split("\n").filter((l) => l !== "")) {
    // progress: one option set per iteration
    for (const [name, c] of Object.entries(JSON.parse(line) as Record<string, Counts>)) {
      const t = (total[name] ??= { wide: 0, fast: 0, sources: 0 })
      t.wide += c.wide
      t.fast += c.fast
      t.sources += c.sources
    }
  }
  // progress: one option set per iteration
  for (const [name, c] of Object.entries(total)) console.log(JSON.stringify({ group: `corpus (${files.length} files), ${name}`, ...c }))
}
