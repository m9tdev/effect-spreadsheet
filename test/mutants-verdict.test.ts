import { describe, expect, it } from "vitest"
import { mkdtempSync, rmSync } from "node:fs"
import { tmpdir } from "node:os"
import { join } from "node:path"
import { classify, runTests } from "../scripts/mutants-verdict.ts"

// Reports in the shape vitest's JSON reporter writes (checked against
// vitest 5: a failed assertion, a test timeout, a file that throws while
// loading, and a worker killed mid-test, which reports no failed test).
const report = (files: ReadonlyArray<object>) => JSON.stringify({ success: false, testResults: files })
const failedTest = (...failureMessages: Array<string>) =>
  report([{ name: "/w/test/a.test.ts", status: "failed", message: "", assertionResults: [{ fullName: "reads a cell", status: "failed", failureMessages }] }])
const assertion = "AssertionError: expected 1 to be 2 // Object.is equality\n    at /w/test/a.test.ts:3:30"
const testTimeout = "Error: Test timed out in 60000ms.\nIf this is a long-running test, pass a timeout value"

describe("classify", () => {
  it("counts a failed assertion as caught", () => {
    expect(classify({ exitCode: 1, timedOut: false, report: failedTest(assertion) })).toEqual({ kind: "caught", test: "reads a cell" })
  })

  it("never counts a run past the time limit as caught", () => {
    expect(classify({ exitCode: null, timedOut: true, report: undefined }).kind).toBe("unknown")
    // even when an earlier report with a failure is lying around
    expect(classify({ exitCode: null, timedOut: true, report: failedTest(assertion) }).kind).toBe("unknown")
  })

  it("never counts a failing exit without a report, or with a broken one, as caught", () => {
    expect(classify({ exitCode: 1, timedOut: false, report: undefined }).kind).toBe("unknown")
    expect(classify({ exitCode: 1, timedOut: false, report: "{\"testRes" }).kind).toBe("unknown")
  })

  it("never counts timing failures alone as caught", () => {
    expect(classify({ exitCode: 1, timedOut: false, report: failedTest(testTimeout) }).kind).toBe("unknown")
    expect(classify({ exitCode: 1, timedOut: false, report: failedTest("Error: Hook timed out in 60000ms.") }).kind).toBe("unknown")
    const fuzzHang = "AssertionError: expected 'hang: no result within 2000 ms for xlsx 512 bytes' to be 'ok'"
    expect(classify({ exitCode: 1, timedOut: false, report: failedTest(fuzzHang) }).kind).toBe("unknown")
  })

  it("counts a failed test as caught when one of its messages is not about timing", () => {
    expect(classify({ exitCode: 1, timedOut: false, report: failedTest(assertion, "Error: Hook timed out in 60000ms.") }).kind).toBe("caught")
  })

  it("counts an assertion that only mentions a timeout as caught", () => {
    expect(classify({ exitCode: 1, timedOut: false, report: failedTest("AssertionError: expected 'the read timed out' to be 'ok'") }).kind).toBe("caught")
  })

  it("counts a failed test without a message as caught", () => {
    expect(classify({ exitCode: 1, timedOut: false, report: failedTest() }).kind).toBe("caught")
  })

  it("counts a real failure as caught even next to a timeout", () => {
    const files = report([
      { name: "/w/test/a.test.ts", status: "failed", assertionResults: [{ fullName: "slow", status: "failed", failureMessages: [testTimeout] }] },
      { name: "/w/test/b.test.ts", status: "failed", assertionResults: [{ fullName: "wrong", status: "failed", failureMessages: [assertion] }] }
    ])
    expect(classify({ exitCode: 1, timedOut: false, report: files })).toEqual({ kind: "caught", test: "wrong" })
  })

  it("never counts a crashed worker or a file that fails to load as caught", () => {
    const crashed = report([{ name: "/w/test/a.test.ts", status: "passed", assertionResults: [{ fullName: "x", status: "pending", failureMessages: [] }] }])
    expect(classify({ exitCode: 1, timedOut: false, report: crashed }).kind).toBe("unknown")
    const unloadable = report([{ name: "/w/test/a.test.ts", status: "failed", message: "Error: Cannot find module", assertionResults: [] }])
    expect(classify({ exitCode: 1, timedOut: false, report: unloadable }).kind).toBe("unknown")
  })

  it("counts a clean exit as a pass", () => {
    expect(classify({ exitCode: 0, timedOut: false, report: undefined })).toEqual({ kind: "pass" })
  })
})

describe("runTests", () => {
  const withDir = async (body: (dir: string) => Promise<void>) => {
    const dir = mkdtempSync(join(tmpdir(), "mutants-verdict-"))
    try {
      await body(dir)
    } finally {
      rmSync(dir, { recursive: true, force: true })
    }
  }
  const node = (code: string) => ["-e", code]

  it("kills a run past its time limit and does not count it as caught", () =>
    withDir(async (dir) => {
      const running = new Set<number>()
      const started = performance.now()
      const v = await runTests({ command: process.execPath, args: node("setTimeout(() => {}, 30000)"), cwd: dir, reportFile: join(dir, "r.json"), timeoutMs: 300, running })
      expect(v.kind).toBe("unknown")
      expect(performance.now() - started).toBeLessThan(20_000)
      expect(running.size).toBe(0)
    }))

  it("does not count a run that exits with an error and no report as caught", () =>
    withDir(async (dir) => {
      const v = await runTests({ command: process.execPath, args: node("process.exit(1)"), cwd: dir, reportFile: join(dir, "r.json"), timeoutMs: 30_000 })
      expect(v.kind).toBe("unknown")
    }))

  it("reads the report the run writes, not one left by an earlier run", () =>
    withDir(async (dir) => {
      const reportFile = join(dir, "r.json")
      const write = (text: string) => `require("node:fs").writeFileSync(${JSON.stringify(reportFile)}, ${JSON.stringify(text)}); process.exit(1)`
      expect(await runTests({ command: process.execPath, args: node(write(failedTest(assertion))), cwd: dir, reportFile, timeoutMs: 30_000 }))
        .toEqual({ kind: "caught", test: "reads a cell" })
      // the next run crashes before writing: the old report must not count
      expect((await runTests({ command: process.execPath, args: node("process.exit(1)"), cwd: dir, reportFile, timeoutMs: 30_000 })).kind).toBe("unknown")
    }))

  it("does not count a command that cannot start as caught", () =>
    withDir(async (dir) => {
      const v = await runTests({ command: join(dir, "no-such-command"), args: [], cwd: dir, reportFile: join(dir, "r.json"), timeoutMs: 30_000 })
      expect(v.kind).toBe("unknown")
    }))
})
