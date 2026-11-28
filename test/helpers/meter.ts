import { Effect } from "effect"
import { type Meter, type WorkUnit, WorkMeter } from "../../src/internal/meter.ts"

/**
 * A work meter that sums the work reported to it in one unit, ignoring the
 * others, and keeps the most of it done between two yields of the readers
 * to the event loop (the work before the first yield and after the last
 * one counts as a turn too).
 */
export interface Counter extends Meter {
  readonly total: () => number
  /** The most work between two yields. */
  readonly maxPerTurn: () => number
  /** Yields to the event loop so far. */
  readonly turns: () => number
}

export const counter = (unit: WorkUnit): Counter => {
  let total = 0
  let current = 0
  let max = 0
  let turns = 0
  return {
    add: (u, count) => {
      if (u === unit) {
        total += count
        current += count
      }
    },
    turn: () => {
      max = Math.max(max, current)
      current = 0
      turns++
    },
    total: () => total,
    maxPerTurn: () => Math.max(max, current),
    turns: () => turns
  }
}

/** Counters for several units on one meter. */
export const counters = <const U extends WorkUnit>(...units: ReadonlyArray<U>): Meter & { readonly [K in U]: Counter } => {
  const each = Object.fromEntries(units.map((unit) => [unit, counter(unit)])) as { readonly [K in U]: Counter }
  const all: ReadonlyArray<Counter> = Object.values(each)
  return {
    ...each,
    add: (unit, count) => {
      // progress: one counter per iteration
      for (const c of all) c.add(unit, count)
    },
    turn: () => {
      // progress: one counter per iteration
      for (const c of all) c.turn()
    }
  }
}

/** `effect` with `meter` as its work meter. */
export const metered = <A, E, R>(meter: Meter, effect: Effect.Effect<A, E, R>): Effect.Effect<A, E, R> =>
  Effect.provideService(effect, WorkMeter, meter)
