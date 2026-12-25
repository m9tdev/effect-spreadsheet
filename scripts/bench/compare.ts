/**
 * Runs one bench script on a base checkout (main by default) and on this
 * checkout, back to back and in alternating order, and prints the median of
 * every number it reports for each side and the median of the per-round
 * ratios. A number worse by more than the threshold (default 10%) in the
 * median ratio and in at least 3 of 4 rounds is marked SLOWER, and the exit
 * code is 1. Use it before calling a change "no slower than main".
 *
 * Run: node scripts/bench/compare.ts [--base <dir> | --ref <git ref>]
 *        [--rounds N] [--threshold PCT] <bench script> [bench args...]
 * e.g. node scripts/bench/compare.ts scripts/bench/tiny-reads.ts
 *      node scripts/bench/compare.ts --rounds 7 scripts/bench/csv-rows.ts 50000
 *
 * Without --base, it makes a detached worktree of --ref (default main) in
 * the system temp folder and installs its dependencies offline; it is kept
 * for later runs. A bench script that only exists here is copied into the
 * base for the run. Fields named *PerSecond count as higher-is-better,
 * every other number as lower-is-better.
 */
import { execFileSync, spawnSync } from "node:child_process"
import { copyFileSync, existsSync, rmSync } from "node:fs"
import { tmpdir } from "node:os"
import { basename, join, relative, resolve } from "node:path"

const args = process.argv.slice(2)
const flag = (name: string, fallback?: string): string | undefined => {
  const i = args.indexOf(name)
  if (i === -1) return fallback
  const value = args[i + 1]
  args.splice(i, 2)
  return value
}
let base = flag("--base")
const ref = flag("--ref", "main")!
const rounds = Number(flag("--rounds", "9"))
const threshold = Number(flag("--threshold", "10"))
const [script, ...benchArgs] = args
if (script === undefined) {
  console.error("usage: node scripts/bench/compare.ts [--base dir | --ref ref] [--rounds N] [--threshold PCT] <script> [args...]")
  process.exit(2)
}
const here = process.cwd()
const git = (cwd: string, ...a: Array<string>) => execFileSync("git", a, { cwd, encoding: "utf8" }).trim()

if (base === undefined) {
  const sha = git(here, "rev-parse", ref)
  base = join(tmpdir(), `effect-spreadsheet-bench-${sha.slice(0, 12)}`)
  if (!existsSync(base)) {
    git(here, "worktree", "add", "--detach", base, sha)
    execFileSync("pnpm", ["install", "--frozen-lockfile", "--offline", "--silent"], { cwd: base, stdio: "inherit" })
  }
}
base = resolve(base)

const rel = relative(here, resolve(script))
let baseScript = join(base, rel)
let copied = false
if (!existsSync(baseScript)) {
  baseScript = join(base, "scripts/bench", `.compare-${basename(rel)}`)
  copyFileSync(resolve(script), baseScript)
  copied = true
}

const run = (cwd: string, file: string): Record<string, number> => {
  const r = spawnSync(process.execPath, [file, ...benchArgs], { cwd, encoding: "utf8", maxBuffer: 1 << 26 })
  if (r.status !== 0) {
    console.error(`${cwd}: ${file} failed\n${r.stderr}`)
    process.exit(2)
  }
  const line = r.stdout.trim().split("\n").reverse().find((l) => l.startsWith("{"))
  if (line === undefined) {
    console.error(`${cwd}: ${file} printed no JSON line`)
    process.exit(2)
  }
  const out: Record<string, number> = {}
  for (const [k, v] of Object.entries(JSON.parse(line))) if (typeof v === "number") out[k] = v
  return out
}

const samples = { base: [] as Array<Record<string, number>>, head: [] as Array<Record<string, number>> }
try {
  // progress: i up to rounds; the order alternates so drift in load hits both sides
  for (let i = 0; i < rounds; i++) {
    if (i % 2 === 0) {
      samples.base.push(run(base, baseScript))
      samples.head.push(run(here, resolve(script)))
    } else {
      samples.head.push(run(here, resolve(script)))
      samples.base.push(run(base, baseScript))
    }
  }
} finally {
  if (copied) rmSync(baseScript)
}

const median = (xs: Array<number>) => [...xs].sort((a, b) => a - b)[Math.floor(xs.length / 2)]!
let worse = 0
console.log(`base ${git(base, "rev-parse", "--short", "HEAD")} vs head ${git(here, "rev-parse", "--short", "HEAD")}, ${rounds} paired rounds`)
for (const key of Object.keys(samples.head[0]!)) {
  const higherBetter = /PerSecond$/.test(key)
  const bs = samples.base.map((s) => s[key]!)
  const hs = samples.head.map((s) => s[key]!)
  // Each round runs both sides back to back, so the ratio within a round
  // cancels most of the drift in machine load.
  const ratios = bs.map((b, i) => (b === 0 ? 1 : hs[i]! / b))
  const ratio = median(ratios)
  const change = (ratio - 1) * 100
  const worseRounds = ratios.filter((r) => (higherBetter ? r < 1 : r > 1)).length
  // SLOWER: the median ratio is past the threshold and at least 3 rounds
  // in 4 are worse.
  const bad = (higherBetter ? -change : change) > threshold && worseRounds * 4 >= rounds * 3
  if (bad) worse++
  console.log(`${bad ? "SLOWER" : "      "} ${key}: ${median(bs)} -> ${median(hs)}, ` +
    `paired change ${change >= 0 ? "+" : ""}${change.toFixed(1)}%, worse in ${worseRounds}/${rounds} rounds`)
}
process.exit(worse > 0 ? 1 : 0)
