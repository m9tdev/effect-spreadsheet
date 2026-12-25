import { defineConfig } from "vitest/config"

export default defineConfig({
  test: {
    include: ["test/**/*.test.ts"],
    // A hang must fail the run: async waits hit these timeouts, synchronous
    // loops are caught by the watchdog (test/setup/watchdog.ts), fuzz cases
    // run in a worker that is terminated after its budget (test/fuzz).
    testTimeout: 60_000,
    hookTimeout: 60_000,
    pool: "forks",
    // Test files share their worker processes instead of each getting a
    // fresh module graph: loading Effect and the readers again for every
    // file cost 12-20% of the suite's CPU time. Files that replace a global
    // put it back (vi.unstubAllGlobals, or finally blocks), and the
    // watchdog below starts once per process.
    isolate: false,
    setupFiles: ["test/setup/watchdog.ts"]
  }
})
