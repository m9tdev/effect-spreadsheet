// Tests for oracle-selftest.mjs itself. Run: node --test scripts/corpus/oracle-selftest.test.mjs
// Uses a fake SheetJS (no real one needed).
import assert from "node:assert/strict"
import { spawn } from "node:child_process"
import fs from "node:fs"
import os from "node:os"
import path from "node:path"
import { describe, test } from "node:test"
import { fileURLToPath } from "node:url"

const SELFTEST = path.join(path.dirname(fileURLToPath(import.meta.url)), "oracle-selftest.mjs")
// The child's environment without any ORACLE_SELFTEST_* or REQUIRE_ORACLE from ours (e.g. an
// ORACLE_SELFTEST_G2_TZ left set in the shell, or CI's REQUIRE_ORACLE=1, would change what
// these tests see). Tests that want them pass them in `extra`.
const env = (extra) => ({ ...Object.fromEntries(Object.entries(process.env).filter(([k]) => !k.startsWith("ORACLE_SELFTEST_") && k !== "REQUIRE_ORACLE")), ...extra })

// Runs the selftest with `extra` in its environment; resolves with what spawnSync would give
// (status, signal, stdout, stderr), killing it with SIGKILL after `timeout` ms. Async, so the
// tests below can run at the same time.
const runSelftest = (extra, timeout) => new Promise((resolve) => {
  const p = spawn(process.execPath, [SELFTEST], { env: env(extra), stdio: ["ignore", "pipe", "pipe"] })
  let stdout = "", stderr = ""
  p.stdout.setEncoding("utf8").on("data", (d) => { stdout += d })
  p.stderr.setEncoding("utf8").on("data", (d) => { stderr += d })
  const killer = setTimeout(() => p.kill("SIGKILL"), timeout)
  p.on("close", (status, signal) => { clearTimeout(killer); resolve({ pid: p.pid, status, signal, stdout, stderr }) })
})

// The selftest runs are independent (each has its own temp dir), so the tests run concurrently.
describe("oracle-selftest.mjs", { concurrency: true }, () => {
  test("G2 reports the child's error line (not Node's location line) as a failed check", async () => {
    const fake = fs.mkdtempSync(path.join(os.tmpdir(), "selftest-fake-sheetjs-"))
    try {
      fs.writeFileSync(path.join(fake, "xlsx.js"), 'throw new Error("boom from fake xlsx.js")\n')
      const r = await runSelftest({ SHEETJS_DIR: fake, ORACLE_SELFTEST_ONLY: "G" }, 120_000)
      assert.equal(r.status, 1, r.stdout + r.stderr) // failed checks, not a crash
      const g2 = r.stdout.split("\n").find((l) => l.includes("G2 time zone"))
      assert.ok(g2, r.stdout)
      assert.match(g2, /^FAIL .* — Error: boom from fake xlsx\.js$/)
    } finally { fs.rmSync(fake, { recursive: true, force: true }) }
  })

  test("a hanging G2 child is a failed check after the timeout, not a hung selftest", async () => {
    const fake = fs.mkdtempSync(path.join(os.tmpdir(), "selftest-fake-sheetjs-"))
    try {
      // busy for 20 s, then it ends by itself: even if the timeout fix is reverted and this
      // test gives up, no spinning child is left behind (re-parented to init)
      fs.writeFileSync(path.join(fake, "xlsx.js"), "const t = Date.now(); while (Date.now() - t < 20_000) {}\n")
      const r = await runSelftest({ SHEETJS_DIR: fake, ORACLE_SELFTEST_ONLY: "G2", ORACLE_SELFTEST_G2_TIMEOUT_MS: "1000" }, 30_000)
      assert.notEqual(r.signal, "SIGKILL", "the selftest itself hung")
      assert.equal(r.status, 1, r.stdout + r.stderr)
      assert.match(r.stdout, /^FAIL G2 time zone: .* — .*ETIMEDOUT/m)
    } finally { fs.rmSync(fake, { recursive: true, force: true }) }
  })

  test("ORACLE_SELFTEST_ONLY: a value that selects no case is an error (exit 2), not a silent pass", async () => {
    for (const v of ["X", " ", ",", "G3", "a b", "A;B", "C,X"]) {
      const r = await runSelftest({ ORACLE_SELFTEST_ONLY: v }, 30_000)
      assert.equal(r.status, 2, `${JSON.stringify(v)}: ${r.stdout}${r.stderr}`)
      assert.match(r.stderr, /unknown case/, JSON.stringify(v))
      assert.doesNotMatch(r.stdout, /passed/, JSON.stringify(v))
    }
  })

  test("ORACLE_SELFTEST_ONLY: a partial run says so; a run where nothing ran fails", async () => {
    const c = await runSelftest({ ORACLE_SELFTEST_ONLY: "c" }, 60_000)
    assert.equal(c.status, 0, c.stdout + c.stderr)
    assert.match(c.stdout, /^ok {3}C /m)
    assert.match(c.stdout, /^oracle self-tests passed \(only: C\)$/m)
    assert.doesNotMatch(c.stdout, /all oracle self-tests passed/)
    // A needs SheetJS: without it, A is only skipped, so no check runs at all
    const a = await runSelftest({ ORACLE_SELFTEST_ONLY: "A", SHEETJS_DIR: "/nonexistent-sheetjs" }, 60_000)
    assert.equal(a.status, 1, a.stdout + a.stderr)
    assert.match(a.stdout, /^no check ran \(only: A\)$/m)
  })

  test("ORACLE_SELFTEST_ONLY empty means the full run", async () => {
    // without SheetJS the full run is quick: C and D run, the rest is skipped
    const r = await runSelftest({ ORACLE_SELFTEST_ONLY: "", SHEETJS_DIR: "/nonexistent-sheetjs" }, 60_000)
    assert.equal(r.status, 0, r.stdout + r.stderr)
    assert.match(r.stdout, /^ok {3}C /m)
    assert.match(r.stdout, /^ok {3}D /m)
    assert.match(r.stdout, /^skip H /m)
    assert.match(r.stdout, /^all oracle self-tests passed$/m)
  })

  test("ORACLE_SELFTEST_ONLY selects G1 or G2 on their own, and G skips without SheetJS", async () => {
    const fake = fs.mkdtempSync(path.join(os.tmpdir(), "selftest-fake-sheetjs-"))
    try {
      fs.writeFileSync(path.join(fake, "xlsx.js"), 'throw new Error("boom from fake xlsx.js")\n')
      const run = async (only, dir) => (await runSelftest({ SHEETJS_DIR: dir, ORACLE_SELFTEST_ONLY: only }, 120_000)).stdout
      const g1 = await run("G1", fake)
      assert.match(g1, /G1 time zone/)
      assert.doesNotMatch(g1, /G2 time zone/)
      const g2 = await run("G2", fake)
      assert.match(g2, /G2 time zone/)
      assert.doesNotMatch(g2, /G1 time zone/)
      assert.match(await run("G", "/nonexistent-sheetjs"), /^skip G time zone /m)
    } finally { fs.rmSync(fake, { recursive: true, force: true }) }
  })

  test("ORACLE_SELFTEST_G2_TIMEOUT_MS: garbage or a non-integer is an error, not a quiet fallback", async () => {
    for (const v of ["abc", "1.5", "-5", "0", "1e3", " 100", "100ms"]) {
      const r = await runSelftest({ ORACLE_SELFTEST_G2_TIMEOUT_MS: v, ORACLE_SELFTEST_ONLY: "C" }, 30_000)
      assert.equal(r.status, 2, `${JSON.stringify(v)}: ${r.stdout}${r.stderr}`)
      assert.match(r.stderr, /ORACLE_SELFTEST_G2_TIMEOUT_MS=.*positive integer/, JSON.stringify(v))
    }
    // empty means the default
    const ok = await runSelftest({ ORACLE_SELFTEST_G2_TIMEOUT_MS: "", ORACLE_SELFTEST_ONLY: "C" }, 60_000)
    assert.equal(ok.status, 0, ok.stdout + ok.stderr)
  })

  test("a case that throws is a failed check; the other cases still report, and no process outlives the run", async () => {
    // A's oracle with a fake SheetJS that is busy for 20 s while loading: its children are still
    // running when A throws, so only the selftest's cleanup can stop them in time (and they end
    // by themselves after 20 s, so a failing run leaves nothing spinning for long).
    const fake = fs.mkdtempSync(path.join(os.tmpdir(), "selftest-fake-sheetjs-"))
    fs.writeFileSync(path.join(fake, "xlsx.js"), "const t = Date.now(); while (Date.now() - t < 20_000) {}\n")
    const r = await runSelftest({ ORACLE_SELFTEST_ONLY: "A,C", ORACLE_SELFTEST_THROW_IN: "A", SHEETJS_DIR: fake }, 60_000)
    // processes still running with this selftest's temp dir as their cache (Linux /proc)
    const tag = `oracle-selftest-${r.pid}-`
    const left = fs.readdirSync("/proc").filter((d) => /^\d+$/.test(d)).filter((d) => {
      try { return fs.readFileSync(`/proc/${d}/environ`, "latin1").includes(tag) } catch { return false }
    })
    fs.rmSync(fake, { recursive: true, force: true })
    assert.equal(r.status, 1, r.stdout + r.stderr)
    assert.match(r.stdout, /^FAIL A parent SIGKILL: case threw {2}— Error: planted throw in case A/m)
    assert.match(r.stdout, /^ok {3}C throwing xlsx\.js: aborts with exit 2/m)
    assert.match(r.stdout, /check\(s\) failed/)
    assert.doesNotMatch(r.stderr, /^\s+at /m, "a crash, not a failed check")
    assert.deepEqual(left, [], "processes left from the run")
  })

  test("REQUIRE_ORACLE=1: checks that need SheetJS fail instead of skipping when it is missing", async () => {
    const run = (extra) => runSelftest({ SHEETJS_DIR: "/nonexistent-sheetjs", ...extra }, 60_000)
    // without REQUIRE_ORACLE (or with another value) the same run only skips
    const [strict, ...lax] = await Promise.all([run({ REQUIRE_ORACLE: "1" }), run({}), run({ REQUIRE_ORACLE: "0" })])
    assert.equal(strict.status, 1, strict.stdout + strict.stderr)
    for (const c of ["A", "B", "E", "F", "G", "H"]) assert.match(strict.stdout, new RegExp(`^FAIL ${c} .*REQUIRE_ORACLE=1 but SheetJS is missing`, "m"), c)
    assert.doesNotMatch(strict.stdout, /^skip /m)
    assert.match(strict.stdout, /^ok {3}C /m) // C and D use a fake SheetJS and still run
    assert.match(strict.stdout, /^6 check\(s\) failed$/m)
    for (const r of lax) {
      assert.equal(r.status, 0, r.stdout + r.stderr)
      assert.match(r.stdout, /^skip H /m)
      assert.match(r.stdout, /^all oracle self-tests passed$/m)
    }
  })
})
