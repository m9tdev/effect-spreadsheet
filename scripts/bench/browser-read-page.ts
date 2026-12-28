/**
 * Page side of `browser-read.ts`: bundled once per variant, it registers
 * `globalThis.readBench`, which reads a whole file the way an app would
 * (`Spreadsheet.read`, then every row of every sheet, or
 * `Spreadsheet.toRecords` of the first sheet) and reports times,
 * pauses, the tasks the read scheduled and an output fingerprint that
 * matches `read-file.ts`'s. Not a test.
 *
 * The page's inline script (see `browser-read.ts`) counts timers and
 * messages in `globalThis.benchTasks` before this bundle loads.
 */
import { Effect, Stream } from "effect"
import * as Scheduler from "effect/Scheduler"
import * as Spreadsheet from "../../src/Spreadsheet.ts"
import * as Workbook from "../../src/Workbook.ts"
import { messageChannelTask } from "../../src/internal/yield.ts"

/** Counters kept by the page's inline script while `on` is set. */
interface TaskCounters {
  on: boolean
  timeouts: number
  /** Timeouts asked with a delay of 0 or none. */
  zeroTimeouts: number
  /** Total ms that zero-delay timeouts fired after they were asked for. */
  zeroWaitMs: number
  /** Zero-delay timeouts that fired 3 ms or more after they were asked for (clamped). */
  zeroLate: number
  messages: number
  immediates: number
}

/** Options of one read. */
export interface ReadOptions {
  /**
   * "rows": every row of every sheet, one `Effect.sync` per row;
   * "rowsEffects": the same with one `Effect.sync` per cell (`Effect.forEach`),
   * as an app written in Effect might; "rowsMapEffect": every row through
   * `Stream.mapEffect` (one Effect per row) then `Stream.runDrain`;
   * "records": `toRecords` of the first sheet instead.
   */
  readonly phase: "rows" | "rowsEffects" | "rowsMapEffect" | "records"
  /**
   * "channel" runs the read on a `MixedScheduler` that resumes through a
   * `MessageChannel` (what an app can provide), instead of Effect's default.
   */
  readonly scheduler?: "default" | "channel"
  /**
   * Hash every row and cell into the fingerprint (as read-file.ts does). Off,
   * the read only counts rows and cells and sums the numbers and text lengths, so the times
   * are the library's rather than the hash's; the fingerprint then holds the
   * counts and that sum.
   */
  readonly hash: boolean
}

/** What one read reports. */
export interface ReadResult {
  readonly fingerprint: string
  readonly records: number
  readonly openMs: number
  readonly rowsMs: number
  readonly recordsMs: number
  /** The whole read: open + rows (as `ms` in read-file.ts), or open + records. */
  readonly ms: number
  /** Longest gap between ticks of a 1 ms interval: the longest main-thread pause seen. */
  readonly maxGapMs: number
  /** Longest `longtask` entry, where the browser reports them (Chromium), else -1. */
  readonly maxLongTaskMs: number
  /** Peak `performance.memory.usedJSHeapSize` sampled each tick (Chromium), else -1. */
  readonly heapPeakMB: number
  readonly tasks: Omit<TaskCounters, "on">
}

/** The page's counters, or idle ones where there is no page script (Node). */
const counters: TaskCounters = (globalThis as unknown as { benchTasks?: TaskCounters }).benchTasks ??
  { on: false, timeouts: 0, zeroTimeouts: 0, zeroWaitMs: 0, zeroLate: 0, messages: 0, immediates: 0 }

const watchPauses = () => {
  const memory = (performance as unknown as { memory?: { usedJSHeapSize: number } }).memory
  let heapPeak = memory === undefined ? -1 : memory.usedJSHeapSize
  let maxGap = 0
  let last = performance.now()
  const timer = setInterval(() => {
    const now = performance.now()
    maxGap = Math.max(maxGap, now - last)
    last = now
    if (memory !== undefined) heapPeak = Math.max(heapPeak, memory.usedJSHeapSize)
  }, 1)
  let maxLongTask = -1
  let observer: PerformanceObserver | undefined
  if (PerformanceObserver.supportedEntryTypes.includes("longtask")) {
    maxLongTask = 0
    observer = new PerformanceObserver((list) => {
      for (const entry of list.getEntries()) maxLongTask = Math.max(maxLongTask, entry.duration)
    })
    observer.observe({ type: "longtask" })
  }
  return async () => {
    await new Promise((resolve) => setTimeout(resolve, 20))
    clearInterval(timer)
    if (observer !== undefined) {
      for (const entry of observer.takeRecords()) maxLongTask = Math.max(maxLongTask, entry.duration)
      observer.disconnect()
    }
    return {
      maxGapMs: Math.max(maxGap, performance.now() - last),
      maxLongTaskMs: maxLongTask,
      heapPeakMB: heapPeak < 0 ? -1 : Math.round(heapPeak / 1048576)
    }
  }
}

/** A scheduler that resumes fibers on `MessageChannel` messages (not clamped like nested timeouts). */
const channelScheduler = new Scheduler.MixedScheduler("async", (() => {
  const post = messageChannelTask()
  return (task: () => void) => {
    let cancelled = false
    post(() => {
      if (!cancelled) task()
    })
    return () => {
      cancelled = true
    }
  }
})())

export const read = async (bytes: Uint8Array, options: ReadOptions): Promise<ReadResult> => {
  const tune = <A, E>(effect: Effect.Effect<A, E>): Effect.Effect<A, E> => {
    let out = effect
    if (options.scheduler === "channel") out = Effect.provideService(out, Scheduler.Scheduler, channelScheduler)
    return out
  }
  let rows = 0
  let cells = 0
  // FNV-1a over every cell's tag, column and value, as read-file.ts
  let hash = 0x811c9dc5
  let sum = 0
  const mix = (text: string) => {
    // progress: i up to text.length
    for (let i = 0; i < text.length; i++) hash = Math.imul(hash ^ text.charCodeAt(i), 0x01000193)
  }
  Object.assign(counters, { timeouts: 0, zeroTimeouts: 0, zeroWaitMs: 0, zeroLate: 0, messages: 0, immediates: 0 })
  const stop = watchPauses()
  counters.on = true
  const start = performance.now()
  const workbook = await Effect.runPromise(tune(Spreadsheet.read(bytes)))
  const opened = performance.now()
  // progress: s up to the sheet count
  for (let s = 0; s < (options.phase === "rowsEffects" ? workbook.sheets.length : 0); s++) {
    await Effect.runPromise(tune(Stream.runForEach(Workbook.rows(workbook, s), (row) =>
      Effect.andThen(
        Effect.sync(() => void rows++),
        Effect.forEach(row.cells, (cell) =>
          Effect.sync(() => {
            cells++
            if (cell._tag === "Number") sum += cell.value
            else if (cell._tag === "Text") sum += cell.value.length
          }), { discard: true })
      ))))
  }
  // progress: s up to the sheet count
  for (let s = 0; s < (options.phase === "rowsMapEffect" ? workbook.sheets.length : 0); s++) {
    await Effect.runPromise(tune(Stream.runDrain(Stream.mapEffect(Workbook.rows(workbook, s), (row) =>
      Effect.sync(() => {
        rows++
        // progress: c up to row.cells.length
        for (let c = 0; c < row.cells.length; c++) {
          const cell = row.cells[c]!
          cells++
          if (cell._tag === "Number") sum += cell.value
          else if (cell._tag === "Text") sum += cell.value.length
        }
      })))))
  }
  // progress: s up to the sheet count
  for (let s = 0; s < (options.phase === "rows" ? workbook.sheets.length : 0); s++) {
    await Effect.runPromise(tune(Stream.runForEach(Workbook.rows(workbook, s), (row) =>
      Effect.sync(() => {
        rows++
        if (!options.hash) {
          // progress: c up to row.cells.length
          for (let c = 0; c < row.cells.length; c++) {
            const cell = row.cells[c]!
            cells++
            if (cell._tag === "Number") sum += cell.value
            else if (cell._tag === "Text") sum += cell.value.length
          }
          return
        }
        mix(`r${row.index}${row.hidden ? "h" : ""}`)
        // progress: c up to row.cells.length
        for (let c = 0; c < row.cells.length; c++) {
          const cell = row.cells[c] as unknown as Record<string, unknown>
          cells++
          const value = cell.value instanceof Date ? cell.value.getTime() : cell.value
          mix(`${cell._tag}${cell.column}:${String(value)}|${String(cell.formula ?? "")}|${String(cell.numFmt ?? "")}`)
        }
      }))))
  }
  const rowsEnd = performance.now()
  let records = 0
  if (options.phase === "records" && workbook.sheets.length > 0) {
    await Effect.runPromise(tune(Stream.runForEach(
      Spreadsheet.toRecords(Workbook.rows(workbook, 0), { header: "first-row" }),
      () => Effect.sync(() => void records++)
    )))
  }
  const end = performance.now()
  counters.on = false
  const { on: _, ...tasks } = counters
  const pauses = await stop()
  return {
    fingerprint: `${workbook.format}:${workbook.sheets.length}s:${rows}r:${cells}c:` +
      (options.hash ? (hash >>> 0).toString(16) : `sum${sum}`),
    records,
    openMs: opened - start,
    rowsMs: rowsEnd - opened,
    recordsMs: end - rowsEnd,
    ms: end - start,
    ...pauses,
    tasks: { ...tasks }
  }
}

;(globalThis as unknown as { readBench: unknown }).readBench = { read }
