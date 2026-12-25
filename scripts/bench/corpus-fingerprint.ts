/**
 * Reads every file of the corpus (the committed fixtures and, when fetched,
 * the SheetJS test files in test/corpus/.cache) and prints one line per file:
 * its path and a SHA-256 of everything the reader gives for it (the format,
 * sheets, defined names, every row and cell of every sheet, each sheet's
 * details), or the error it fails with. Two runs, before and after a change
 * to the reader, must print the same lines: `diff` them.
 *
 * Run: node scripts/bench/corpus-fingerprint.ts [--jobs N] [--max-size BYTES] > out.txt
 * Files are split over N child processes (default 4); lines are sorted by path.
 */
import { execFileSync, spawn } from "node:child_process"
import { createHash } from "node:crypto"
import { readdirSync, readFileSync, statSync } from "node:fs"
import { join, relative } from "node:path"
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

/** Reads `paths` in this process and prints a line for each. */
const fingerprints = async (paths: ReadonlyArray<string>) => {
  const { Effect, Stream } = await import("effect")
  const Spreadsheet = await import("../../src/Spreadsheet.ts")
  const Workbook = await import("../../src/Workbook.ts")
  const show = (value: unknown): string =>
    value instanceof Date
      ? `D${value.getTime()}`
      : typeof value === "number"
      ? (Object.is(value, -0) ? "-0" : String(value))
      : JSON.stringify(value)
  const failure = (error: unknown): string => {
    const e = error as { _tag?: string }
    return `!${e._tag ?? "defect"}:${String(error)}:${JSON.stringify(error, (key, value) => (key === "stack" ? undefined : value))}`
  }
  /** The effect's value, or what it failed or died with. */
  const run = async <A>(effect: import("effect").Effect.Effect<A, unknown>): Promise<{ ok: A } | { error: unknown }> => {
    try {
      return { ok: await Effect.runPromise(effect) }
    } catch (error) {
      return { error }
    }
  }
  for (const path of paths) {
    const hash = createHash("sha256")
    const bytes = new Uint8Array(readFileSync(path))
    const opened = await run(Spreadsheet.read(bytes))
    if ("error" in opened) {
      hash.update(failure(opened.error))
    } else {
      const workbook = opened.ok
      hash.update(`${workbook.format}|${JSON.stringify(workbook.sheets)}|${JSON.stringify(workbook.definedNames)}\n`)
      // progress: s up to the sheet count
      for (let s = 0; s < workbook.sheets.length; s++) {
        const rows = await run(Stream.runForEach(Workbook.rows(workbook, s), (row) =>
          Effect.sync(() => {
            let line = `r${row.index}${row.hidden ? "h" : ""}`
            for (const cell of row.cells) {
              const c = cell as unknown as Record<string, unknown>
              line += `|${c._tag}${c.column}:${show(c.value)}`
              if (c.formula !== undefined) line += `=${JSON.stringify(c.formula)}`
              if (c.numFmt !== undefined) line += `#${JSON.stringify(c.numFmt)}`
            }
            hash.update(line + "\n")
          })))
        if ("error" in rows) hash.update(failure(rows.error) + "\n")
        const details = await run(Workbook.sheetDetails(workbook, s))
        hash.update("error" in details ? failure(details.error) : JSON.stringify(details.ok))
        hash.update("\n")
      }
    }
    process.stdout.write(`${relative(corpus, path)} ${hash.digest("hex").slice(0, 32)}\n`)
  }
}

const args = process.argv.slice(2)
if (args[0] === "--child") {
  await fingerprints(readFileSync(0, "utf8").split("\n").filter((line) => line !== ""))
} else {
  let jobs = 4
  let maxSize = 256 * 1024 * 1024
  // progress: i increases by 2 each turn
  for (let i = 0; i < args.length; i += 2) {
    if (args[i] === "--jobs") jobs = Number(args[i + 1])
    else if (args[i] === "--max-size") maxSize = Number(args[i + 1])
  }
  const files = walk(corpus, []).filter((path) => statSync(path).size <= maxSize).sort()
  // biggest first, dealt round-robin, so the children finish about together
  const bySize = [...files].sort((a, b) => statSync(b).size - statSync(a).size)
  const slices: Array<Array<string>> = Array.from({ length: jobs }, () => [])
  bySize.forEach((path, i) => slices[i % jobs]!.push(path))
  const outputs = await Promise.all(slices.map((slice) =>
    new Promise<string>((resolve, reject) => {
      const child = spawn(process.execPath, [self, "--child"], { stdio: ["pipe", "pipe", "inherit"] })
      let out = ""
      child.stdout.setEncoding("utf8")
      child.stdout.on("data", (data: string) => (out += data))
      child.on("error", reject)
      child.on("close", (code) => (code === 0 ? resolve(out) : reject(new Error(`child exited with ${code}`))))
      child.stdin.end(slice.join("\n"))
    })
  ))
  const lines = outputs.join("").split("\n").filter((line) => line !== "").sort()
  process.stdout.write(lines.join("\n") + "\n")
  console.error(`${lines.length} files, commit ${execFileSync("git", ["-C", root, "rev-parse", "--short", "HEAD"], { encoding: "utf8" }).trim()}`)
}
