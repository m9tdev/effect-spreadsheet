/**
 * Rows handed to the consumer in chunks of a bounded number of cells, with
 * a yield to the event loop between two chunks.
 *
 * The readers bound their own work between two turns of the event loop by
 * bytes, records or cells read, and emit the rows that work completed as
 * one chunk. The consumer then handles the whole chunk before the next
 * pull, in the same turn: a 64 KiB slice of CSV can complete thousands of
 * cells. An application that runs a few Effect operations per cell then
 * passes Effect's own budget of operations several times in that turn, and
 * each time the fiber yields through Effect's default scheduler. Without
 * `setImmediate` (in browsers) that is `setTimeout(0)`, and browsers that
 * clamp nested timeouts make each of those yields wait at least 4 ms once
 * five of them follow one another. Cutting the chunks keeps the consumer's
 * work per turn small, so its own yields rarely follow one another, and the
 * library's yield between chunks is not clamped (see `yield.ts`).
 *
 * Where the runtime has `setImmediate` (Node, Bun), Effect's own yields go
 * through it and are never clamped, so the chunks are passed on as the
 * readers make them: cutting them would only add yields.
 *
 * @internal
 */
import { Effect, Pull, Stream } from "effect"
import type * as Arr from "effect/Array"
import type * as Fiber from "effect/Fiber"
import * as Scheduler from "effect/Scheduler"
import type { Row } from "../Workbook.ts"
import { yieldNow, yieldsTaken } from "./yield.ts"

/**
 * Most cells in one chunk of rows, a row counting at least 1 (so that runs
 * of empty rows are bounded too). A row with more cells than this comes
 * out alone, in a chunk of its own.
 */
export const CHUNK_CELLS = 1024

/**
 * Whether rows are cut for a runtime: where it has no `setImmediate`, so
 * that Effect's default scheduler yields through `setTimeout`.
 */
export const cutsRowsFor = (runtime: { readonly setImmediate?: unknown }): boolean => typeof runtime.setImmediate !== "function"

/**
 * Whether this runtime's rows are cut. The library's own types (web
 * standard, no Node types) don't declare `setImmediate`, so `globalThis` is
 * read as maybe having it.
 */
const CUTS_ROWS = cutsRowsFor(globalThis as { readonly setImmediate?: unknown })

/** What a row costs in a chunk: its cells, at least 1. */
const cost = (row: Row): number => (row.cells.length > 0 ? row.cells.length : 1)

/**
 * The consumer's own operations per turn. Between two pieces it runs in
 * the same fiber as this stream, and that fiber yields on its own once a
 * turn passes Effect's budget of operations (`Scheduler.MaxOpsBeforeYield`,
 * 2048 by default). Without `setImmediate` Effect's default scheduler
 * yields through `setTimeout(0)`, and a hidden tab holds such a timeout for
 * about a second (Firefox: every one; Chromium: from the seventh nested
 * one). A consumer that runs an Effect per row or per cell spends several
 * operations on each, so a piece of 1024 cells can pass the budget several
 * times: a read that takes 30 ms in a visible tab then takes minutes in a
 * hidden one. So the pieces are cut to what the consumer can take within
 * the budget, at the operations per cell measured on the pieces before,
 * and the library's own yield (a message, which hidden tabs do not hold
 * back) comes first.
 *
 * `PULL_OPS` is kept for the stream's own work between two pieces, and a
 * piece fills at most `FILL` of the budget, for rows that cost more than
 * the measure. The measure is the fiber's operation count at the next pull
 * less its count at the hand-out, over the piece's cells; a count that
 * started over in between (the fiber yielded on its own) can read low, so
 * the first piece to cut, and a piece after a measure far below the
 * estimate, is a probe of at most `probeCells` cells, small enough that a
 * consumer of up to about 60 operations per cell takes it within one turn.
 */
const PULL_OPS = 128
const FILL = 0.75
export const PROBE_CELLS = 32

/**
 * The rows of `rows`, in the same order, in chunks of at most `maxCells`
 * cells (or one row, if it has more); `rows` itself where `cut` is false
 * (by default: where the runtime has `setImmediate`). An upstream chunk within the bound
 * is passed on as it is; a bigger one is cut, and each piece after the
 * first is pulled after a yield. An upstream chunk is only pulled once the
 * pieces of the one before it have all been pulled, so an upstream error
 * comes after every row before it.
 */
export const boundedRows = <E, R>(
  rows: Stream.Stream<Row, E, R>,
  maxCells: number = CHUNK_CELLS,
  cut: boolean = CUTS_ROWS,
  probeCells: number = PROBE_CELLS
): Stream.Stream<Row, E, R> =>
  !cut ? rows : Stream.transformPull(rows, (upstream) =>
    Effect.sync(() => {
      /** The upstream chunk being cut, and the index of its first row not handed out. */
      let pending: ReadonlyArray<Row> = []
      let at = 0
      /**
       * The cells handed out since a reader last yielded (`yieldsTaken` was
       * `seen` then). An upstream may hand out several small chunks in one
       * turn, without a yield between them: once they add up past
       * `maxCells`, the next one waits for a yield too.
       */
      let since = 0
      let seen = -1
      /** The cells of the last piece `cut` made. */
      let cells = 0
      /**
       * The fiber's operation count when the last piece (of `handedCells`
       * cells, a probe if `handedProbe`) was handed out, with `yieldsTaken`
       * at `handedYields`; `handedAt` is -1 when there is nothing to measure.
       */
      let handedAt = -1
      let handedYields = -1
      let handedCells = 0
      let handedProbe = false
      /** The consumer's operations per cell, as measured (0: none yet). */
      let perCell = 0
      /** Whether the next piece cut is a probe. */
      let probe = true
      /** Notes what the consumer spent on the last piece; first thing in a pull. */
      const measure = (fiber: Fiber.Fiber<unknown, unknown>, budget: number) => {
        if (handedAt < 0) return
        const from = handedAt
        handedAt = -1
        // a yield of the library's or the upstream's came in between: its count started over, nothing to measure
        if (yieldsTaken() !== handedYields) return
        const now = fiber.currentOpCount
        if (now < from) {
          // the fiber yielded on its own meanwhile: the consumer passed the budget on that piece
          probe = true
          return
        }
        const measured = (now - from) / handedCells
        if (handedProbe || perCell === 0 || measured >= 0.6 * perCell) perCell = measured
        // far below the estimate: either the consumer got cheaper, or a yield of the fiber's own hid part of
        // its count; a probe tells, where twice the estimate would cut pieces
        else if (2 * perCell * maxCells > budget * FILL - PULL_OPS) probe = true
      }
      /**
       * The most cells the next piece may hold, from a fiber count of `ops`
       * (0 if not even one fits). Under a budget too small to share (an
       * application's choice to yield every few operations), as many as
       * the bound allows, as before.
       */
      const room = (ops: number, budget: number): number =>
        perCell === 0 || budget * FILL < 2 * PULL_OPS ? maxCells : Math.min(maxCells, Math.floor((budget * FILL - PULL_OPS - ops) / perCell))
      /** The next piece of `pending`, from `at`: as many rows as fit in `limit` cells, at least one. */
      const cutAt = (limit: number): Arr.NonEmptyReadonlyArray<Row> => {
        const start = at
        cells = cost(pending[at]!)
        at++
        // progress: at grows by one per iteration, up to pending.length
        while (at < pending.length) {
          const next = cost(pending[at]!)
          if (cells + next > limit) break
          cells += next
          at++
        }
        if (start === 0 && at === pending.length) return pending as Arr.NonEmptyReadonlyArray<Row>
        return pending.slice(start, at) as unknown as Arr.NonEmptyReadonlyArray<Row>
      }
      /** The next piece within `limit` cells, a probe if one is due. */
      const cut = (limit: number): Arr.NonEmptyReadonlyArray<Row> => {
        handedProbe = probe && limit > probeCells
        if (handedProbe) probe = false
        return cutAt(handedProbe ? probeCells : limit)
      }
      /** Hands `piece` out, counting its cells since the last yield. */
      const handOut = (fiber: Fiber.Fiber<unknown, unknown>, piece: Arr.NonEmptyReadonlyArray<Row>): Arr.NonEmptyReadonlyArray<Row> => {
        since = (yieldsTaken() === seen ? since : 0) + cells
        seen = yieldsTaken()
        handedAt = fiber.currentOpCount
        handedYields = seen
        handedCells = cells
        return piece
      }
      /** A piece after a yield. */
      const next = Effect.withFiber((fiber) => {
        const budget = fiber.getRef(Scheduler.MaxOpsBeforeYield)
        return Effect.succeed(handOut(fiber, cut(Math.max(1, room(fiber.currentOpCount, budget)))))
      })
      const pull: Pull.Pull<Arr.NonEmptyReadonlyArray<Row>, E> = Effect.withFiber((fiber) => {
        const budget = fiber.getRef(Scheduler.MaxOpsBeforeYield)
        measure(fiber, budget)
        if (at < pending.length) {
          // the rest of a cut upstream chunk: right on if it was a probe and the turn has room, else after a yield
          const left = room(fiber.currentOpCount, budget)
          return handedProbe && yieldsTaken() === seen && since < maxCells && left >= cost(pending[at]!)
            ? Effect.succeed(handOut(fiber, cut(Math.min(left, maxCells - since))))
            : Effect.andThen(yieldNow, next)
        }
        return Effect.flatMap(upstream, (chunk) => {
          pending = chunk
          at = 0
          const left = room(fiber.currentOpCount, budget)
          // the turn's budget has no room for the first row: yield first
          if (left < cost(pending[0]!)) return Effect.andThen(yieldNow, next)
          const piece = cut(left)
          // pieces of earlier upstream chunks, handed out since the last yield, and this one exceed the bound
          return yieldsTaken() === seen && since + cells > maxCells
            ? Effect.map(yieldNow, () => handOut(fiber, piece))
            : Effect.succeed(handOut(fiber, piece))
        })
      })
      return pull
    }))
