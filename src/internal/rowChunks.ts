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
  cut: boolean = CUTS_ROWS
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
      /** The next piece of `pending`, from `at`: as many rows as fit in `maxCells`, at least one. */
      const cut = (): Arr.NonEmptyReadonlyArray<Row> => {
        const start = at
        cells = cost(pending[at]!)
        at++
        // progress: at grows by one per iteration, up to pending.length
        while (at < pending.length) {
          const next = cost(pending[at]!)
          if (cells + next > maxCells) break
          cells += next
          at++
        }
        if (start === 0 && at === pending.length) return pending as Arr.NonEmptyReadonlyArray<Row>
        return pending.slice(start, at) as unknown as Arr.NonEmptyReadonlyArray<Row>
      }
      /** Hands `piece` out, counting its cells since the last yield. */
      const handOut = (piece: Arr.NonEmptyReadonlyArray<Row>): Arr.NonEmptyReadonlyArray<Row> => {
        since = (yieldsTaken() === seen ? since : 0) + cells
        seen = yieldsTaken()
        return piece
      }
      const next = Effect.sync(() => handOut(cut()))
      const pull: Pull.Pull<Arr.NonEmptyReadonlyArray<Row>, E> = Effect.suspend(() =>
        at < pending.length
          ? Effect.andThen(yieldNow, next)
          : Effect.flatMap(upstream, (chunk) => {
            pending = chunk
            at = 0
            const piece = cut()
            // pieces of earlier upstream chunks, handed out since the last yield, and this one exceed the bound
            return yieldsTaken() === seen && since + cells > maxCells
              ? Effect.map(yieldNow, () => handOut(piece))
              : Effect.succeed(handOut(piece))
          })
      )
      return pull
    }))
