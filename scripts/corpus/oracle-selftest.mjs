#!/usr/bin/env node
// Repro/test for oracle.mjs process hygiene. Each case runs the real oracle on the
// committed hidden-rows fixtures in a temporary cache (CORPUS_CACHE_DIR) and checks:
//   A. parent SIGKILLed alone while children hang in SheetJS: the children's
//      watchdog threads see the ppid change and kill them (no orphans).
//   B. parent SIGTERMed: the parent SIGKILLs its live children before exiting.
//   C. a throwing xlsx.js: children die at startup; the oracle aborts after 3
//      consecutive startup deaths (exit 2) instead of respawning forever.
//   D. an xlsx.js that never finishes loading: the ready timer kills each child;
//      same abort after 3.
//   E. tooBig results (tiny ORACLE_MAX_CELLS) keep reason, options, workbook,
//      per-sheet counts and the SheetJS version in the expected file.
//   F. ORACLE_MAX_BYTES counts UTF-8 bytes, not UTF-16 string length: with a cap
//      between the two sizes of generated/features.xlsx's expected JSON (it holds
//      non-ASCII text, so bytes > chars), the result must be tooBig.
//   G. the oracle output doesn't depend on the time zone. Two sub-checks on
//      generated/dates.xlsx, both compared with the committed rows:
//      G1 runs the oracle under TZ=Pacific/Auckland. Its children run with TZ=UTC, so this
//         only fails when both safeguards (sheet_to_json UTC:true and the children's
//         TZ=UTC) are removed.
//      G2 runs just the JSON step (READ_OPTIONS + JSON_OPTIONS from oracle-options.mjs)
//         in a child with TZ=Pacific/Auckland and no TZ=UTC override. This fails when
//         UTC:true alone is dropped. The child exits 3 when its zone gives a UTC offset of
//         0 (an unknown TZ such as Bogus/Zone silently does), so G2 can't pass without
//         testing anything. ORACLE_SELFTEST_G2_TZ overrides the zone; it is only there to
//         show that guard working (e.g. ORACLE_SELFTEST_G2_TZ=Bogus/Zone makes G2 fail).
//         A child that fails or hangs (60 s timeout) is a failed check with its error line.
//   H. a timeout is not a cached result: after a run where every parse times out
//      (--timeout 0.001), a run without --force parses those files again.
// Needs SheetJS (SHEETJS_DIR, default ~/sheetjs) for A, B, E, F, G and H: they are skipped,
// not failed, without it (C and D use a fake SheetJS); with REQUIRE_ORACLE=1 they fail.
// Linux `ps` for the child lookup. Stale temp dirs from a SIGKILLed run are removed at the
// next start. The cases are independent (each has its own cache dir under the temp dir), so they
// run at the same time; each case's lines are printed together, in case order.
// Usage: node scripts/corpus/oracle-selftest.mjs
//   ORACLE_SELFTEST_ONLY=G,H        run only these cases (A-H, G1, G2; unknown names exit 2)
//   ORACLE_SELFTEST_G2_TIMEOUT_MS=N G2 child timeout in ms (positive integer, default 60000)
//   ORACLE_SELFTEST_G2_TZ=Zone      G2's zone, only to show the offset-0 guard (e.g. Bogus/Zone)
//   ORACLE_SELFTEST_THROW_IN=C      make that case (A-H) throw once its oracle runs, only to show
//                                   that a throwing case is a failed check and leaves no process

import { execFile, execFileSync, spawn } from "node:child_process"
import fs from "node:fs"
import os from "node:os"
import path from "node:path"
import { fileURLToPath } from "node:url"
import { promisify } from "node:util"

const HERE = path.dirname(fileURLToPath(import.meta.url))
const { childErrorDetail, parseFlags, SHEETJS_ENTRY } = await import(path.join(HERE, "lib.mjs"))
parseFlags(process.argv.slice(2), []) // no arguments
const ORACLE = path.join(HERE, "oracle.mjs")
const MANIFEST = path.join(HERE, "manifest.mjs")
// Temp dirs carry our pid; remove ones left by a selftest that was SIGKILLed (pid gone).
for (const d of fs.readdirSync(os.tmpdir())) {
  if (!d.startsWith("oracle-selftest-")) continue
  const m = /^oracle-selftest-(\d+)-/.exec(d)
  if (m && Number(m[1]) === process.pid) continue
  let gone = false
  if (m) { try { process.kill(Number(m[1]), 0) } catch (e) { gone = e.code === "ESRCH" } }
  else { try { gone = Date.now() - fs.statSync(path.join(os.tmpdir(), d)).mtimeMs > 3_600_000 } catch {} } // older name format: by age
  if (gone) fs.rmSync(path.join(os.tmpdir(), d), { recursive: true, force: true })
}
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), `oracle-selftest-${process.pid}-`))
for (const sig of ["SIGINT", "SIGTERM", "SIGHUP"]) process.on(sig, () => { for (const p of oracles) { try { p.kill("SIGKILL") } catch {} } fs.rmSync(tmp, { recursive: true, force: true }); process.exit(1) })
const haveSheetJS = fs.existsSync(SHEETJS_ENTRY)
const execFileAsync = promisify(execFile)
// Async execFile puts the exit status in `code` and marks a timeout kill only with `killed`.
// This gives childErrorDetail what execFileSync would: code ETIMEDOUT on a timeout, else no code
// (a string code such as ENOENT is kept) and the signal, if any.
function asSyncError(err) {
  const timedOut = err?.killed && typeof err.code !== "string"
  const code = timedOut ? "ETIMEDOUT" : typeof err?.code === "string" ? err.code : undefined
  return { stderr: err?.stderr, code, signal: err?.signal ?? undefined, message: err?.message }
}
const sleep = (ms) => new Promise((r) => setTimeout(r, ms))
const alive = (pid) => { try { process.kill(pid, 0); return true } catch { return false } }
const childrenOf = (pid) => {
  try { return execFileSync("ps", ["-o", "pid=", "--ppid", String(pid)], { encoding: "utf8" }).split(/\s+/).filter(Boolean).map(Number) } catch { return [] }
}

let failed = 0, ran = 0
// Each case gets a report: its own cache dir (`cache`) and its own lines, printed when it ends.
function newReport(name) {
  const cache = path.join(tmp, name.replace(/\W+/g, "_"))
  fs.mkdirSync(cache, { recursive: true })
  const lines = []
  return {
    cache,
    lines,
    skip: (label, why) => lines.push(`skip ${label}  — ${why}`),
    check: (label, ok, detail = "") => { ran++; lines.push(`${ok ? "ok  " : "FAIL"} ${label}${detail ? "  — " + detail : ""}`); if (!ok) failed++ }
  }
}

// Every oracle the cases start, so none outlives the run even when a case throws midway.
const oracles = new Set()
function spawnOracle(cache, env, args) {
  const p = spawn(process.execPath, [ORACLE, ...args], { env: { ...process.env, CORPUS_CACHE_DIR: cache, ...env }, stdio: ["ignore", "pipe", "pipe"] })
  oracles.add(p)
  p.on("exit", () => oracles.delete(p))
  return p
}
// SIGKILLs every oracle still running and its children (their probes), then waits for them to go.
async function killOracles() {
  const pids = []
  for (const p of oracles) pids.push(...childrenOf(p.pid), p.pid)
  for (const pid of pids) { try { process.kill(pid, "SIGKILL") } catch {} }
  for (let i = 0; i < 20 && pids.some(alive); i++) await sleep(100)
}

function startOracle(cache, env, args) {
  const p = spawnOracle(cache, env, ["--source", "hidden-rows", "--force", ...args])
  let out = ""
  p.stdout.on("data", (d) => { out += d })
  p.stderr.on("data", (d) => { out += d })
  const exited = new Promise((r) => p.on("exit", (code, sig) => r({ code, sig, out })))
  return { p, exited, output: () => out }
}

// Exit code the parent's own handler uses (128 + signal number); SIGKILL can't be handled.
const HANDLED_EXIT = { SIGTERM: 143, SIGINT: 130, SIGHUP: 129 }

async function killCase({ cache, check }, name, signal) {
  // Probes on hidden-rows/hidden-row.* hang in SheetJS; give them a long timeout so they're still hanging when we kill.
  const o = startOracle(cache, {}, ["--jobs", "3", "--probe-timeout", "120", "--timeout", "120"])
  let kids = []
  for (let i = 0; i < 40 && kids.length < 3; i++) { await sleep(250); kids = childrenOf(o.p.pid) }
  await sleep(2000) // let them get into the hanging probes
  kids = childrenOf(o.p.pid)
  check(`${name}: oracle has children`, kids.length > 0, `pids ${kids.join(",")}`)
  o.p.kill(signal)
  const r = await o.exited
  // The watchdogs would clean up even without the parent's handler, so check the handler ran.
  if (HANDLED_EXIT[signal]) check(`${name}: parent's ${signal} handler ran (exit ${HANDLED_EXIT[signal]})`, r.code === HANDLED_EXIT[signal], `exit ${r.code ?? r.sig}`)
  let left = kids
  for (let i = 0; i < 20 && left.length; i++) { await sleep(250); left = left.filter(alive) }
  check(`${name}: no children left 5 s after ${signal} of the parent`, left.length === 0, left.length ? `still alive: ${left.join(",")}` : "")
  for (const pid of left) { try { process.kill(pid, "SIGKILL") } catch {} }
}

async function tooBigCase({ cache, check }, name) {
  const o = startOracle(cache, { ORACLE_MAX_CELLS: "5" }, ["--no-probe", "--format", "xlsx", "--jobs", "2"])
  const r = await o.exited
  check(`${name}: oracle exits 0`, r.code === 0, `exit ${r.code ?? r.sig}`)
  const dir = path.join(cache, "expected")
  const docs = fs.existsSync(dir) ? fs.readdirSync(dir).filter((f) => !f.includes(".stream.")).map((f) => JSON.parse(fs.readFileSync(path.join(dir, f), "utf8"))).filter((d) => d.format === "xlsx") : []
  const big = docs.filter((d) => d.status === "tooBig")
  check(`${name}: xlsx results are tooBig`, big.length > 0 && big.length === docs.length, `${big.length}/${docs.length}`)
  const complete = big.filter((d) => /cells > 5$/.test(d.reason ?? "") && d.options?.maxCells === 5 && d.workbook?.sheets?.length && d.sheets?.length && d.sheets.every((s) => typeof s.cellCount === "number" && "ref" in s && typeof s.hiddenRowCount === "number") && d.sheetjsVersion)
  check(`${name}: every tooBig doc keeps reason, options, workbook, counts, sheetjsVersion`, big.length > 0 && complete.length === big.length, big[0] ? Object.keys(big[0]).join(",") : "")
}

async function maxBytesCase({ cache, check }, name) {
  const docFor = () => {
    const dir = path.join(cache, "expected")
    for (const f of fs.readdirSync(dir)) {
      if (f.includes(".stream.")) continue
      const p = path.join(dir, f), d = JSON.parse(fs.readFileSync(p, "utf8"))
      if (d.source === "generated" && d.path === "features.xlsx") return { p, d }
    }
    return null
  }
  const args = ["--source", "generated", "--format", "xlsx", "--no-probe", "--jobs", "2"]
  let r = await startOracle(cache, {}, args).exited
  const first = docFor()
  check(`${name}: features.xlsx parsed without a cap`, r.code === 0 && first?.d.status === "ok", `exit ${r.code ?? r.sig}, status ${first?.d.status}`)
  if (!first) return
  const text = fs.readFileSync(first.p, "utf8")
  const bytes = Buffer.byteLength(text, "utf8"), chars = text.length
  check(`${name}: expected JSON has more bytes than chars`, bytes - chars >= 40, `${bytes} bytes, ${chars} chars`)
  const cap = Math.floor((bytes + chars) / 2) // over the char count, under the byte count
  r = await startOracle(cache, { ORACLE_MAX_BYTES: String(cap) }, args).exited
  const second = docFor()
  check(`${name}: cap ${cap} (between ${chars} chars and ${bytes} bytes) gives tooBig`, second?.d.status === "tooBig" && /over \d+ bytes/.test(second.d.reason ?? ""), `status ${second?.d.status}, reason ${second?.d.reason}`)
}

async function timeZoneCase({ cache, check }, name, { g1 = true, g2 = true } = {}) {
  const committed = JSON.parse(fs.readFileSync(path.join(HERE, "..", "..", "test", "corpus", "expected", "generated", "dates.xlsx.json"), "utf8"))
  const want = JSON.stringify(committed.sheets.map((x) => x.rows))
  if (g1) {
    const r = await startOracle(cache, { TZ: "Pacific/Auckland" }, ["--source", "generated", "--format", "xlsx", "--no-probe", "--jobs", "2"]).exited
    const dir = path.join(cache, "expected")
    const doc = fs.existsSync(dir) ? fs.readdirSync(dir).filter((f) => !f.includes(".stream.")).map((f) => JSON.parse(fs.readFileSync(path.join(dir, f), "utf8"))).find((d) => d.source === "generated" && d.path === "dates.xlsx") : null
    check(`${name}1 time zone: oracle under TZ=Pacific/Auckland gives the committed dates.xlsx rows`, r.code === 0 && !!doc && JSON.stringify(doc.sheets.map((x) => x.rows)) === want, doc ? `first value ${JSON.stringify(doc.sheets[0].rows?.[0]?.[0])}` : "no result")
  }
  if (!g2) return
  // G2: the JSON step alone, in a child that really runs in Pacific/Auckland (no TZ=UTC override).
  const code = `
    import fs from "node:fs"
    import { createRequire } from "node:module"
    const { READ_OPTIONS, JSON_OPTIONS } = await import(${JSON.stringify(new URL("./oracle-options.mjs", import.meta.url).href)})
    const XLSX = createRequire(import.meta.url)(${JSON.stringify(SHEETJS_ENTRY)})
    // The zone must really apply: an unknown TZ (e.g. Bogus/Zone) silently gives offset 0,
    // and then this check would pass without testing anything.
    if (new Date(2026, 0, 2).getTimezoneOffset() === 0) { console.error("G2 child: TZ=" + process.env.TZ + " gives a UTC offset of 0"); process.exit(3) }
    const wb = XLSX.read(fs.readFileSync(${JSON.stringify(path.join(HERE, "..", "..", "test", "corpus", "generated", "dates.xlsx"))}), { ...READ_OPTIONS })
    process.stdout.write(JSON.stringify(wb.SheetNames.map((n) => XLSX.utils.sheet_to_json(wb.Sheets[n], { ...JSON_OPTIONS }))))
  `
  const env = { ...process.env, TZ: process.env.ORACLE_SELFTEST_G2_TZ || "Pacific/Auckland" } // override only to prove the offset guard
  const label = `${name}2 time zone: sheet_to_json with JSON_OPTIONS in a TZ=${env.TZ} child gives the committed rows`
  let got
  try {
    // a hanging child is a failed check too (ETIMEDOUT); ORACLE_SELFTEST_G2_TIMEOUT_MS is for tests
    const timeout = G2_TIMEOUT_MS
    // async, so the other cases' timers and children keep running meanwhile
    got = JSON.parse((await execFileAsync(process.execPath, ["--input-type=module", "-e", code], { env, encoding: "utf8", timeout, killSignal: "SIGKILL" })).stdout)
  } catch (err) {
    const detail = childErrorDetail(err instanceof SyntaxError ? err : asSyncError(err))
    // a failing child (or bad output) is a failed check, not a crash of the whole selftest
    return check(label, false, detail)
  }
  check(label, JSON.stringify(got) === want, `first value ${JSON.stringify(got[0]?.[0]?.[0])}`)
}

async function retryTimeoutCase({ cache, check }, name) {
  const args = ["--no-probe", "--jobs", "2"]
  const dir = path.join(cache, "expected")
  const statuses = () => fs.readdirSync(dir).filter((f) => !f.includes(".stream.")).map((f) => JSON.parse(fs.readFileSync(path.join(dir, f), "utf8"))).filter((d) => d.source === "hidden-rows").map((d) => d.status)
  const r = await startOracle(cache, {}, [...args, "--timeout", "0.001"]).exited
  const first = statuses()
  check(`${name}: a run with --timeout 0.001 times out`, r.code === 0 && first.length > 0 && first.every((s) => s === "timeout"), first.join(","))
  // startOracle passes --force; run the oracle directly without it
  const p = spawnOracle(cache, {}, ["--source", "hidden-rows", ...args])
  let out = ""
  p.stdout.on("data", (d) => { out += d }); p.stderr.on("data", (d) => { out += d })
  const code = await new Promise((res) => p.on("exit", (c) => res(c)))
  const m = /oracle: (\d+) jobs, (\d+) to run/.exec(out)
  check(`${name}: the next run without --force retries them`, code === 0 && !!m && +m[2] > 0 && +m[2] === +m[1], m ? `${m[2]} of ${m[1]} jobs to run` : out.slice(0, 120))
  const second = statuses()
  check(`${name}: and they are ok now`, second.length > 0 && second.every((s) => s === "ok"), second.join(","))
}

async function startupCase({ cache, check }, name, body, args, expect) {
  const dir = path.join(cache, "fake-sheetjs")
  fs.mkdirSync(dir, { recursive: true })
  fs.writeFileSync(path.join(dir, "xlsx.js"), body)
  const t0 = Date.now()
  const o = startOracle(cache, { SHEETJS_DIR: dir }, ["--no-probe", "--jobs", "2", ...args])
  const killer = setTimeout(() => o.p.kill("SIGKILL"), 60_000)
  const r = await o.exited
  clearTimeout(killer)
  const ms = Date.now() - t0
  check(`${name}: aborts with exit 2`, r.code === 2, `exit ${r.code ?? r.sig} after ${ms} ms`)
  check(`${name}: reports 3 startup deaths`, /3 consecutive children died at startup/.test(r.out), r.out.trim().split("\n").pop().slice(0, 160))
  check(`${name}: error mentions ${expect}`, r.out.includes(expect))
}

// ORACLE_SELFTEST_ONLY=G (or "A,C,G"; G1/G2 for one half of G) runs just those cases
// (used by oracle-selftest.test.mjs). Unset or empty: the full run. Any token that isn't a
// case (X, G3, "a b", "A;B", an empty token as in "," or " ") is an error (exit 2), so a
// typo can't select nothing and pass.
const CASES = ["A", "B", "C", "D", "E", "F", "G", "G1", "G2", "H"]
// ORACLE_SELFTEST_G2_TIMEOUT_MS: a positive integer (ms), else an error; unset or empty: 60000.
const g2TimeoutEnv = process.env.ORACLE_SELFTEST_G2_TIMEOUT_MS ?? ""
if (g2TimeoutEnv !== "" && !(/^\d+$/.test(g2TimeoutEnv) && Number(g2TimeoutEnv) > 0)) {
  console.error(`oracle-selftest: ORACLE_SELFTEST_G2_TIMEOUT_MS=${JSON.stringify(g2TimeoutEnv)}: expected a positive integer number of milliseconds`)
  fs.rmSync(tmp, { recursive: true, force: true })
  process.exit(2)
}
const G2_TIMEOUT_MS = g2TimeoutEnv === "" ? 60_000 : Number(g2TimeoutEnv)
const onlyEnv = process.env.ORACLE_SELFTEST_ONLY ?? ""
const ONLY = onlyEnv === "" ? null : new Set(onlyEnv.split(",").map((x) => x.trim().toUpperCase()))
if (ONLY) {
  const bad = [...ONLY].filter((x) => !CASES.includes(x))
  if (bad.length) {
    console.error(`oracle-selftest: ORACLE_SELFTEST_ONLY=${JSON.stringify(onlyEnv)}: unknown case ${bad.map((x) => JSON.stringify(x)).join(", ")} (cases: ${CASES.join(", ")}, comma-separated)`)
    fs.rmSync(tmp, { recursive: true, force: true })
    process.exit(2)
  }
}
const wanted = (letter) => !ONLY || ONLY.has(letter)
// Same convention as the vitest oracle (test/oracle/sheetjs.ts): with REQUIRE_ORACLE=1 (CI) a
// missing SheetJS fails the checks that need it instead of skipping them.
const REQUIRE_ORACLE = process.env.REQUIRE_ORACLE === "1"
const missingSheetJS = (report, name) => REQUIRE_ORACLE
  ? report.check(name, false, `REQUIRE_ORACLE=1 but SheetJS is missing at ${SHEETJS_ENTRY} (set SHEETJS_DIR)`)
  : report.skip(name, `needs SheetJS at ${SHEETJS_ENTRY} (set SHEETJS_DIR)`)
// One entry per case: [selected, needs SheetJS, label for a skip, run(report)].
const g1 = wanted("G") || wanted("G1"), g2 = wanted("G") || wanted("G2")
const cases = [
  [wanted("A"), true, "A parent SIGKILL", (r) => killCase(r, "A parent SIGKILL", "SIGKILL")],
  [wanted("B"), true, "B parent SIGTERM", (r) => killCase(r, "B parent SIGTERM", "SIGTERM")],
  [wanted("C"), false, "C", (r) => startupCase(r, "C throwing xlsx.js", 'throw new Error("boom from fake xlsx.js")\n', [], "boom from fake xlsx.js")],
  // The fake never says ready, so a short ready timeout tests the same abort as a long one.
  [wanted("D"), false, "D", (r) => startupCase(r, "D hanging xlsx.js", "for (;;) {}\n", ["--ready-timeout", "0.5"], "no ready within 0.5s")],
  [wanted("E"), true, "E tooBig results", (r) => tooBigCase(r, "E tooBig results")],
  [wanted("F"), true, "F MAX_BYTES counts bytes", (r) => maxBytesCase(r, "F MAX_BYTES counts bytes")],
  [g1 || g2, true, "G time zone", (r) => timeZoneCase(r, "G", { g1, g2 })],
  [wanted("H"), true, "H timeout retried", (r) => retryTimeoutCase(r, "H timeout retried")]
]
// A case that throws (e.g. a missing expected/ dir after the oracle died) is a failed check
// with the error's first line; the other cases still run to their end and print their lines.
const reports = await Promise.all(cases.filter(([on]) => on).map(async ([, needs, label, run]) => {
  const report = newReport(label)
  if (needs && !haveSheetJS) { missingSheetJS(report, label); return report }
  try {
    execFileSync(process.execPath, [MANIFEST], { env: { ...process.env, CORPUS_CACHE_DIR: report.cache }, stdio: "ignore" })
    const running = run(report)
    if (process.env.ORACLE_SELFTEST_THROW_IN === label[0]) {
      // let the case's oracle start first, so the throw comes while it runs
      for (let i = 0; i < 50 && oracles.size === 0; i++) await sleep(20)
      running.catch(() => {})
      throw new Error(`planted throw in case ${label[0]} (ORACLE_SELFTEST_THROW_IN)`)
    }
    await running
  } catch (err) {
    report.check(`${label}: case threw`, false, String(err?.stack ?? err).split("\n")[0])
  }
  return report
}))
for (const r of reports) for (const line of r.lines) console.log(line)
await killOracles()
fs.rmSync(tmp, { recursive: true, force: true })
const only = ONLY ? ` (only: ${[...ONLY].join(",")})` : ""
if (ran === 0) {
  console.log(`no check ran${only}`)
  process.exit(1)
}
console.log(failed ? `${failed} check(s) failed${only}` : ONLY ? `oracle self-tests passed${only}` : "all oracle self-tests passed")
process.exit(failed ? 1 : 0)
