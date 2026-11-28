/**
 * Times the record-key allocation (`make`, then every column's key) over
 * hostile headers whose names collide: many equal names, many empty ones,
 * a ladder of `a_k` names before the `a`s that would take them, and
 * pre-filled `__EMPTY_k` names. Each is compared with a linear reference
 * doing the same kind of work on the same names (an entry array, a Set and
 * two Maps of n fresh strings), alternating their runs. Prints one JSON
 * line per header: the median ms of both, and their ratio (linear code
 * stays at a few times the reference; a scan inside a lookup grows with n).
 * Not a test: the numbers depend on the machine and its load.
 * Run: node scripts/bench/record-keys.ts [columns] [rounds]   (default 65 536, 15)
 */
import { make } from "../../src/internal/recordKeys.ts"

const n = Number(process.argv[2] ?? 65_536)
const rounds = Number(process.argv[3] ?? 15)

const range = (count: number, f: (i: number) => string): Array<string> => Array.from({ length: count }, (_, i) => f(i))

const HEADERS: Record<string, (count: number) => ReadonlyArray<string>> = {
  "n × a": (count) => range(count, () => "a"),
  "n × empty": (count) => range(count, () => ""),
  "a_1 … a_(n/2-1) then n/2 × a": (count) => [...range(count / 2 - 1, (i) => `a_${i + 1}`), ...range(count / 2, () => "a")],
  "a, a_1 … a_(n/2-1) then n/2 × a": (count) => ["a", ...range(count / 2 - 1, (i) => `a_${i + 1}`), ...range(count / 2, () => "a")],
  "n × __EMPTY_k pre-filled, then n empty": (count) => [...range(count, (i) => (i === 0 ? "__EMPTY" : `__EMPTY_${i}`)), ...range(count, () => "")]
}

/** Every key of the header, allocated in column order. */
const allKeys = (names: ReadonlyArray<string>): number => {
  const keys = make(names.map((name, i) => [i, name] as const))
  let length = 0
  // progress: i up to names.length
  for (let i = 0; i < names.length; i++) length += keys.key(i)?.length ?? 0
  return length
}

/** Linear work of the same shape as `allKeys`, for comparison. */
const reference = (names: ReadonlyArray<string>): number => {
  const entries = names.map((name, i) => [i, name] as const)
  const used = new Set<string>()
  const byColumn = new Map<number, string>()
  const next = new Map<string, number>()
  // progress: one entry per iteration
  for (const [i, name] of entries) {
    const key = `${name}_${i}`
    if (!used.has(key)) used.add(key)
    byColumn.set(i, key)
    next.set(name, i)
  }
  return used.size + byColumn.size + next.size
}

const timed = (f: () => unknown): number => {
  const start = performance.now()
  f()
  return performance.now() - start
}

const median = (values: Array<number>): number => values.sort((a, b) => a - b)[Math.floor(values.length / 2)]!

for (const [name, header] of Object.entries(HEADERS)) {
  const names = header(n)
  // untimed warm-up of both
  allKeys(names)
  reference(names)
  const keysMs: Array<number> = []
  const referenceMs: Array<number> = []
  // progress: r up to rounds; the order alternates
  for (let r = 0; r < rounds; r++) {
    if (r % 2 === 0) {
      referenceMs.push(timed(() => reference(names)))
      keysMs.push(timed(() => allKeys(names)))
    } else {
      keysMs.push(timed(() => allKeys(names)))
      referenceMs.push(timed(() => reference(names)))
    }
  }
  const keys = median(keysMs)
  const ref = median(referenceMs)
  console.log(JSON.stringify({ header: name, columns: names.length, keysMs: +keys.toFixed(1), referenceMs: +ref.toFixed(1), ratio: +(keys / ref).toFixed(2) }))
}
