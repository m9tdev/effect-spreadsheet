/**
 * Small mutation check for a branch: makes one small change at a time
 * ("mutant") on the src/ lines this branch adds or changes against a base
 * (main by default; lines this diff moves unchanged are skipped), runs
 * the tests that import the changed file, and lists every mutant that no
 * test catches. A mutant is caught only when a test fails on its own terms
 * (an assertion or a thrown error); a run that times out, crashes or fails
 * only on timing is "unknown" (see scripts/mutants-verdict.ts), is retried
 * once, and is listed apart. A surviving mutant is a bug the tests would
 * let through: add a test that fails with it, or say in the PR why the
 * mutant is equivalent (same behaviour as the original).
 *
 * Mutations: < <= > >= swapped, === and !== swapped, && and || swapped,
 * `x = y` made `x += y` and `x += y` made `x = y`, `+ 1` and `- 1` dropped,
 * true and false swapped, a guard's `return`/`break`/`continue` dropped.
 *
 * Run: node scripts/mutants.ts [--base <ref>] [--max N] [--jobs N]
 *        [--timeout S] [--only <path substring>] [--list]
 *      (defaults: main, 40 mutants spread over the changed lines, 3 jobs,
 *       300 s per test run; a run past the timeout is unknown, not caught;
 *       --list prints the mutants it would test and stops.)
 * Exit code 1 when a mutant survives or stays unknown. Each job uses its
 * own detached worktree of HEAD in the system temp folder, removed at the
 * end; commit first, since uncommitted changes are not tested.
 */
import { execFileSync } from "node:child_process"
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs"
import { tmpdir } from "node:os"
import { dirname, join } from "node:path"
import { runTests, type Verdict } from "./mutants-verdict.ts"

const args = process.argv.slice(2)
const flag = (name: string, fallback: string): string => {
  const i = args.indexOf(name)
  return i === -1 ? fallback : args[i + 1]!
}
const baseRef = flag("--base", "main")
const max = Number(flag("--max", "40"))
const jobs = Number(flag("--jobs", "3"))
const timeoutS = Number(flag("--timeout", "300"))
const only = flag("--only", "")
const here = process.cwd()
const sh = (cwd: string, cmd: string, ...a: Array<string>) => execFileSync(cmd, a, { cwd, encoding: "utf8", maxBuffer: 1 << 28 })

// Changed lines: the new-side line numbers of added lines in src/*.ts, and
// the text of the lines this diff removes from src/*.ts (in any file).
const diff = sh(here, "git", "diff", "-U0", `${baseRef}...HEAD`, "--", "src")
const changed: Array<{ file: string; line: number }> = []
const removed = new Map<string, number>()
let file = ""
let oldFile = ""
let next = 0
for (const l of diff.split("\n")) {
  if (l.startsWith("--- ")) oldFile = l.startsWith("--- a/") ? l.slice(6) : ""
  else if (l.startsWith("+++ ")) file = l.startsWith("+++ b/") ? l.slice(6) : ""
  else if (l.startsWith("@@")) next = Number(/\+(\d+)/.exec(l)![1])
  else if (l.startsWith("-") && oldFile.endsWith(".ts")) removed.set(l.slice(1).trim(), (removed.get(l.slice(1).trim()) ?? 0) + 1)
  else if (l.startsWith("+") && file.endsWith(".ts") && (only === "" || file.includes(only))) changed.push({ file, line: next++ })
  else if (l.startsWith(" ")) next++
}
// An added line that this diff also removes, as it is, was moved, not
// written: mutating it only tests the old tests, so it is skipped. Each
// removed line excuses one added line, so a moved line can't hide a new copy.
const movedHere = (text: string): boolean => {
  const n = removed.get(text.trim()) ?? 0
  if (n === 0) return false
  removed.set(text.trim(), n - 1)
  return true
}

type Mutant = { file: string; line: number; from: string; to: string; text: string }
const operators: Array<[RegExp, (m: string) => string]> = [
  [/(?<![<=!>])<=(?!=)/g, () => "<"],
  [/(?<![<=!>])>=(?!=)/g, () => ">"],
  [/ < (?!=)/g, () => " <= "],
  [/ > (?!=)/g, () => " >= "],
  [/===/g, () => "!=="],
  [/!==/g, () => "==="],
  [/&&/g, () => "||"],
  [/\|\|(?!=)/g, () => "&&"],
  [/(?<=[\w\]\)] )\+= /g, () => "= "],
  [/(?<=^\s*[\w.[\]]+ )= (?!=)/g, () => "+= "],
  [/ \+ 1\b/g, () => ""],
  [/ - 1\b/g, () => ""],
  [/\btrue\b/g, () => "false"],
  [/\bfalse\b/g, () => "true"],
  [/^(\s*if \(.*\)) (return|break|continue)\b.*$/g, (m) => m.replace(/\) (return|break|continue)\b.*$/, ") {}")]
]
const skip = /^\s*(\/\/|\*|\/\*|import |export type |type |interface |readonly |\| )/
const all: Array<Mutant> = []
let moved = 0
const sources = new Map<string, Array<string>>()
for (const { file, line } of changed) {
  // HEAD's text, the one the mutants are made in, not uncommitted edits
  if (!sources.has(file)) sources.set(file, sh(here, "git", "show", `HEAD:${file}`).split("\n"))
  const text = sources.get(file)![line - 1] ?? ""
  if (skip.test(text)) continue
  if (movedHere(text)) {
    moved++
    continue
  }
  for (const [re, to] of operators) {
    // progress: each match moves re.lastIndex forward
    for (const m of text.matchAll(re)) {
      const mutated = text.slice(0, m.index) + to(m[0]) + text.slice(m.index! + m[0].length)
      if (mutated !== text) all.push({ file, line, from: text.trim(), to: mutated.trim(), text: mutated })
    }
  }
}
// Take one mutant of every changed line before a second of any, so every
// part of the change gets some; with more lines than picks, spread the
// picks over the lines.
const rank = new Map<string, number>()
const ordered = all
  .map((m) => {
    const key = `${m.file}:${m.line}`
    const n = rank.get(key) ?? 0
    rank.set(key, n + 1)
    return { m, n }
  })
  .sort((a, b) => a.n - b.n)
  .map(({ m }) => m)
const step = rank.size / max
const picked = rank.size <= max
  ? ordered.slice(0, max)
  : Array.from({ length: max }, (_, i) => ordered[Math.floor(i * step)]!)
console.log(`${changed.length} changed src lines (${moved} moved unchanged by this diff, skipped), ${all.length} candidate mutants, testing ${picked.length}`)
if (args.includes("--list")) {
  for (const m of picked) console.log(`  ${m.file}:${m.line}  ${m.from}  =>  ${m.to}`)
  process.exit(0)
}
if (picked.length === 0) process.exit(0)

const head = sh(here, "git", "rev-parse", "HEAD").trim()
const worktrees: Array<string> = []
const running = new Set<number>()
// Stop the test runs and remove the temporary worktrees and their folders
// on every way out: normal end, early exit, and Ctrl-C or SIGTERM.
let cleaned = false
const cleanup = () => {
  if (cleaned) return
  cleaned = true
  for (const pid of running) {
    try { process.kill(-pid, "SIGKILL") } catch {}
  }
  for (const dir of worktrees) {
    try { sh(here, "git", "worktree", "remove", "--force", dir) } catch {}
    rmSync(dirname(dir), { recursive: true, force: true })
  }
  try { sh(here, "git", "worktree", "prune") } catch {}
}
process.on("exit", cleanup)
for (const signal of ["SIGINT", "SIGTERM"] as const) {
  process.on(signal, () => {
    cleanup()
    process.exit(130)
  })
}
// the tests that import the mutated file, directly or not
const vitest = (cwd: string, srcFile: string): Promise<Verdict> =>
  runTests({
    command: "pnpm",
    args: ["exec", "vitest", "related", "--run", "--bail=1", "--reporter=json", `--outputFile=${join(cwd, ".mutants-report.json")}`, "--passWithNoTests", srcFile],
    cwd,
    reportFile: join(cwd, ".mutants-report.json"),
    timeoutMs: timeoutS * 1000,
    running
  })
const show = (v: Verdict): string => v.kind === "pass" ? "SURVIVED" : v.kind === "caught" ? "caught  " : "unknown "

try {
  // progress: i up to jobs
  for (let i = 0; i < Math.min(jobs, picked.length); i++) {
    const dir = join(mkdtempSync(join(tmpdir(), "mutants-")), "wt")
    worktrees.push(dir)
    sh(here, "git", "worktree", "add", "--detach", dir, head)
    sh(dir, "pnpm", "install", "--frozen-lockfile", "--offline", "--silent")
  }
  const survivors: Array<Mutant> = []
  const unknown: Array<{ m: Mutant; reason: string }> = []
  let caught = 0
  let index = 0
  const worker = async (dir: string) => {
    // progress: index grows by one per mutant taken
    while (index < picked.length) {
      const m = picked[index++]!
      const path = join(dir, m.file)
      const original = readFileSync(path, "utf8")
      const lines = original.split("\n")
      lines[m.line - 1] = m.text
      writeFileSync(path, lines.join("\n"))
      let result = await vitest(dir, m.file)
      // a timeout or crash may come from a busy machine: try once more
      if (result.kind === "unknown") result = await vitest(dir, m.file)
      writeFileSync(path, original)
      if (result.kind === "pass") survivors.push(m)
      else if (result.kind === "caught") caught++
      else unknown.push({ m, reason: result.reason })
      const why = result.kind === "unknown" ? `  (${result.reason})` : ""
      console.log(`${show(result)} ${m.file}:${m.line}  ${m.from}  =>  ${m.to}${why}`)
    }
  }
  const sanity = await vitest(worktrees[0]!, picked[0]!.file)
  if (sanity.kind !== "pass") {
    const why = sanity.kind === "unknown" ? sanity.reason : `failed: ${sanity.test}`
    console.error(`the tests for ${picked[0]!.file} do not pass on HEAD without mutants (${why}); fix that first`)
    process.exitCode = 2
  } else {
    await Promise.all(worktrees.map(worker))
    console.log(`\n${picked.length} mutants: ${caught} caught, ${survivors.length} survived, ${unknown.length} unknown (no real test failure in 2 runs: a timeout, crash or load error)`)
    if (survivors.length > 0) console.log("survived:")
    for (const m of survivors) console.log(`  ${m.file}:${m.line}  ${m.from}  =>  ${m.to}`)
    if (unknown.length > 0) console.log("unknown (run these again, or by hand):")
    for (const { m, reason } of unknown) console.log(`  ${m.file}:${m.line}  ${m.from}  =>  ${m.to}  (${reason})`)
    process.exitCode = survivors.length > 0 || unknown.length > 0 ? 1 : 0
  }
} finally {
  cleanup()
}
