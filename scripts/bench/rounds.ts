/**
 * `BENCH_ROUNDS=n` (default 1): a bench builds its input once, then times
 * its measured part `n` times in the same process, one JSON line per round.
 * Process start-up and building the input are paid once instead of n times.
 *
 * Run with `node --expose-gc` when rounds are to be compared: the garbage
 * of one round is then collected before the next one starts. Without it, a
 * later round also pays for collecting the earlier rounds' workbooks, and
 * in allocation-heavy cases (xls-globals sst) later rounds slow down by up
 * to 2.7x. With it, compare rounds of the same index across builds, or the
 * median of rounds 2 and later (round 1 runs cold, before the JIT warms up).
 */
const raw = process.env.BENCH_ROUNDS ?? "1"
if (!/^[1-9][0-9]*$/.test(raw)) throw new Error(`BENCH_ROUNDS must be a positive integer, got ${JSON.stringify(raw)}`)
export const ROUNDS = Number(raw)

/** Runs `measure` ROUNDS times in turn, with its round number (1-based). */
export const eachRound = async (measure: (round: number) => Promise<void>): Promise<void> => {
  // progress: round increases up to ROUNDS
  for (let round = 1; round <= ROUNDS; round++) {
    // only there with --expose-gc: start each round without the last one's garbage
    globalThis.gc?.()
    await measure(round)
  }
}

/** The `round` field of a result line: only when there is more than one, so the default output is unchanged. */
export const roundField = (round: number): { round?: number } => (ROUNDS > 1 ? { round } : {})
