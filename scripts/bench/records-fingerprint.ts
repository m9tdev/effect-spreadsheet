/**
 * Turns every sheet of every corpus file (the committed fixtures and, when
 * fetched, the SheetJS test files in test/corpus/.cache) into records with
 * `Spreadsheet.toRecords`, under a few option sets (the first row as the
 * header, with and without `defval` and `blankRows`, an explicit header with
 * repeated, dropped and blank names), and prints one line per file: its path
 * and a SHA-256 of every record (its keys in order, each value with its
 * type) or the error. Two runs, before and after a change to the records
 * code, must print the same lines: `diff` them.
 *
 * Run: node scripts/bench/records-fingerprint.ts [--jobs N] [--max-size BYTES] > out.txt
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

/** The option sets each sheet's records are made with. */
const OPTION_SETS: ReadonlyArray<Record<string, unknown>> = [
  { header: "first-row" },
  { header: "first-row", defval: null },
  { header: "first-row", defval: "", blankRows: true },
  { header: 1 },
  { header: ["a", "a", null, "", "b", undefined, "a"] },
  { header: ["a", "b", "c"], defval: 0 }
]

/** Reads `paths` in this process and prints a line for each. */
const fingerprints = async (paths: ReadonlyArray<string>) => {
  const { Effect, Stream } = await import("effect")
  const Spreadsheet = await import("../../src/Spreadsheet.ts")
  const Workbook = await import("../../src/Workbook.ts")
  const show = (value: unknown): string =>
    value instanceof Date
      ? `D${value.getTime()}`
      : typeof value === "number"
      ? (Object.is(value, -0) ? "-0" : `n${value}`)
      : value === undefined
      ? "u"
      : JSON.stringify(value)
  const failure = (error: unknown): string => {
    const e = error as { _tag?: string }
    return `!${e._tag ?? "defect"}:${String(error)}`
  }
  // progress: one path per iteration
  for (const path of paths) {
    const hash = createHash("sha256")
    const bytes = new Uint8Array(readFileSync(path))
    try {
      const workbook = await Effect.runPromise(Spreadsheet.read(bytes))
      // progress: s up to the sheet count
      for (let s = 0; s < workbook.sheets.length; s++) {
        // progress: one option set per iteration
        for (const options of OPTION_SETS) {
          try {
            await Effect.runPromise(Stream.runForEach(
              Spreadsheet.toRecords(Workbook.rows(workbook, s), options as never),
              (record) =>
                Effect.sync(() => {
                  let line = ""
                  // progress: one own key per iteration
                  for (const key of Reflect.ownKeys(record)) {
                    line += `|${JSON.stringify(String(key))}:${show((record as Record<string, unknown>)[key as string])}`
                  }
                  hash.update(line + "\n")
                })
            ))
          } catch (error) {
            hash.update(failure(error) + "\n")
          }
          hash.update("--\n")
        }
      }
    } catch (error) {
      hash.update(failure(error))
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
