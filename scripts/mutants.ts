/**
 * Small mutation check for a branch: makes one small change at a time
 * ("mutant") on the src/ lines this branch adds or changes against a base
 * (main by default; lines moved unchanged from the base are skipped), runs
 * the tests that import the changed file, and lists every mutant that no
 * test catches. A surviving mutant is a bug the tests would let through:
 * add a test that fails with it, or say in the PR why the mutant is
 * equivalent (same behaviour as the original).
 *
 * Mutations: < <= > >= swapped, === and !== swapped, && and || swapped,
 * `x = y` made `x += y` and `x += y` made `x = y`, `+ 1` and `- 1` dropped,
 * true and false swapped, a guard's `return`/`break`/`continue` dropped.
 *
 * Run: node scripts/mutants.ts [--base <ref>] [--max N] [--jobs N]
 *        [--timeout S] [--only <path substring>] [--list]
 *      (defaults: main, 40 mutants spread over the changed lines, 3 jobs,
 *       300 s per test run; a run past the timeout counts as caught;
 *       --list prints the mutants it would test and stops.)
 * Exit code 1 when a mutant survives. Each job uses its own detached
 * worktree of HEAD in the system temp folder, removed at the end; commit
 * first, since uncommitted changes are not tested.
 */
import { execFileSync, spawn } from "node:child_process"
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs"
import { tmpdir } from "node:os"
import { join } from "node:path"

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

// Changed lines: the new-side line numbers of added lines in src/*.ts.
const diff = sh(here, "git", "diff", "-U0", `${baseRef}...HEAD`, "--", "src")
const changed: Array<{ file: string; line: number }> = []
let file = ""
let next = 0
for (const l of diff.split("\n")) {
  if (l.startsWith("+++ ")) file = l.startsWith("+++ b/") ? l.slice(6) : ""
  else if (l.startsWith("@@")) next = Number(/\+(\d+)/.exec(l)![1])
  else if (l.startsWith("+") && file.endsWith(".ts") && (only === "" || file.includes(only))) changed.push({ file, line: next++ })
  else if (l.startsWith(" ")) next++
}

// Lines that exist as they are somewhere in the base's src/ were moved, not
// written: mutating them tests the old tests, so they are skipped.
const baseLines = new Set<string>()
for (const f of sh(here, "git", "ls-tree", "-r", "--name-only", baseRef, "--", "src").split("\n")) {
  if (f.endsWith(".ts")) for (const l of sh(here, "git", "show", `${baseRef}:${f}`).split("\n")) baseLines.add(l.trim())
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
  if (!sources.has(file)) sources.set(file, readFileSync(join(here, file), "utf8").split("\n"))
  const text = sources.get(file)![line - 1] ?? ""
  if (skip.test(text)) continue
  if (baseLines.has(text.trim())) {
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
console.log(`${changed.length} changed src lines (${moved} moved unchanged from ${baseRef}, skipped), ${all.length} candidate mutants, testing ${picked.length}`)
if (args.includes("--list")) {
  for (const m of picked) console.log(`  ${m.file}:${m.line}  ${m.from}  =>  ${m.to}`)
  process.exit(0)
}
if (picked.length === 0) process.exit(0)

const head = sh(here, "git", "rev-parse", "HEAD").trim()
const worktrees: Array<string> = []
// the tests that import the mutated file, directly or not
const vitest = (cwd: string, srcFile: string): Promise<"pass" | "fail" | "timeout"> =>
  new Promise((done) => {
    const child = spawn("pnpm", ["exec", "vitest", "related", "--run", "--bail=1", "--reporter=dot", "--passWithNoTests", srcFile], { cwd, stdio: "ignore", detached: true })
    const timer = setTimeout(() => {
      try { process.kill(-child.pid!, "SIGKILL") } catch {}
      done("timeout")
    }, timeoutS * 1000)
    child.on("exit", (code) => {
      clearTimeout(timer)
      done(code === 0 ? "pass" : "fail")
    })
  })

try {
  // progress: i up to jobs
  for (let i = 0; i < Math.min(jobs, picked.length); i++) {
    const dir = join(mkdtempSync(join(tmpdir(), "mutants-")), "wt")
    sh(here, "git", "worktree", "add", "--detach", dir, head)
    sh(dir, "pnpm", "install", "--frozen-lockfile", "--offline", "--silent")
    worktrees.push(dir)
  }
  const survivors: Array<Mutant> = []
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
      const result = await vitest(dir, m.file)
      writeFileSync(path, original)
      if (result === "pass") survivors.push(m)
      console.log(`${result === "pass" ? "SURVIVED" : "caught  "} ${m.file}:${m.line}  ${m.from}  =>  ${m.to}`)
    }
  }
  const sanity = await vitest(worktrees[0]!, picked[0]!.file)
  if (sanity !== "pass") {
    console.error(`the tests for ${picked[0]!.file} do not pass on HEAD without mutants (${sanity}); fix that first`)
    process.exit(2)
  }
  await Promise.all(worktrees.map(worker))
  console.log(`\n${survivors.length} of ${picked.length} mutants survived`)
  for (const m of survivors) console.log(`  ${m.file}:${m.line}  ${m.from}  =>  ${m.to}`)
  process.exitCode = survivors.length > 0 ? 1 : 0
} finally {
  for (const dir of worktrees) sh(here, "git", "worktree", "remove", "--force", dir)
}
