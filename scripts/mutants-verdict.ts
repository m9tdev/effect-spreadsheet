/**
 * The verdict on one mutant's test run, for scripts/mutants.ts. A mutant is
 * caught only when vitest reports a test that failed on its own terms (an
 * assertion or a thrown error). A run that timed out, crashed, failed to load
 * a test file, or failed only on timing (a test or hook timeout, a fuzz case
 * over its time budget) says nothing about the mutant: on a busy machine
 * those happen without any mutant, so they are "unknown", never "caught".
 */
import { spawn } from "node:child_process"
import { readFileSync, rmSync } from "node:fs"

export type Verdict =
  | { readonly kind: "pass" }
  | { readonly kind: "caught"; readonly test: string }
  | { readonly kind: "unknown"; readonly reason: string }

export type Run = {
  /** the process exit code, or null when it was killed */
  readonly exitCode: number | null
  readonly timedOut: boolean
  /** the text of vitest's JSON report, or undefined when none was written */
  readonly report: string | undefined
}

// Failure messages that come from the clock, not from the code under test:
// vitest's test and hook timeouts, and the fuzz host's time budget.
const timing = [/^\w*Error: Test timed out in \d+ms/, /^\w*Error: Hook timed out in \d+ms/, /hang: no result within \d+ ms/]
const timingOnly = (messages: ReadonlyArray<string>): boolean =>
  messages.length > 0 && messages.every((m) => timing.some((re) => re.test(m)))

type Report = {
  readonly testResults?: ReadonlyArray<{
    readonly name?: string
    readonly status?: string
    readonly message?: string
    readonly assertionResults?: ReadonlyArray<{
      readonly fullName?: string
      readonly status?: string
      readonly failureMessages?: ReadonlyArray<string>
    }>
  }>
}

export const classify = (run: Run): Verdict => {
  if (run.timedOut) return { kind: "unknown", reason: "the test run timed out" }
  if (run.exitCode === 0) return { kind: "pass" }
  const exit = run.exitCode === null ? "was killed" : `exited with ${run.exitCode}`
  if (run.report === undefined) return { kind: "unknown", reason: `vitest ${exit} without a report` }
  let report: Report
  try {
    report = JSON.parse(run.report) as Report
  } catch {
    return { kind: "unknown", reason: `vitest ${exit} with an unreadable report` }
  }
  let timedOut = 0
  for (const file of report.testResults ?? []) {
    for (const t of file.assertionResults ?? []) {
      if (t.status !== "failed") continue
      if (timingOnly(t.failureMessages ?? [])) timedOut++
      else return { kind: "caught", test: t.fullName ?? file.name ?? "?" }
    }
  }
  if (timedOut > 0) return { kind: "unknown", reason: `only timing failures (${timedOut} test(s) timed out)` }
  const broken = (report.testResults ?? []).find((f) => f.status === "failed")
  if (broken !== undefined) {
    return { kind: "unknown", reason: `a test file failed outside its tests: ${(broken.message ?? "").split("\n")[0]}` }
  }
  return { kind: "unknown", reason: `vitest ${exit} with no failed test (a crashed worker?)` }
}

/**
 * Runs `command args` in `cwd` and classifies it; the args must make vitest
 * write its JSON report to `reportFile` (any old one is removed first). The
 * process group is killed past `timeoutMs`. `running` holds the pids of runs
 * in flight, so the caller can kill them on exit.
 */
export const runTests = (opts: {
  readonly command: string
  readonly args: ReadonlyArray<string>
  readonly cwd: string
  readonly reportFile: string
  readonly timeoutMs: number
  readonly running?: Set<number>
}): Promise<Verdict> =>
  new Promise((done) => {
    rmSync(opts.reportFile, { force: true })
    const child = spawn(opts.command, opts.args, { cwd: opts.cwd, stdio: "ignore", detached: true })
    if (child.pid !== undefined) opts.running?.add(child.pid)
    let timedOut = false
    const timer = setTimeout(() => {
      timedOut = true
      try { process.kill(-child.pid!, "SIGKILL") } catch {}
    }, opts.timeoutMs)
    child.on("error", (error) => {
      if (child.pid !== undefined) opts.running?.delete(child.pid)
      clearTimeout(timer)
      done({ kind: "unknown", reason: `the test run did not start: ${error.message}` })
    })
    child.on("exit", (exitCode) => {
      opts.running?.delete(child.pid!)
      clearTimeout(timer)
      let report: string | undefined
      try {
        report = readFileSync(opts.reportFile, "utf8")
      } catch {}
      done(classify({ exitCode, timedOut, report }))
    })
  })
