/**
 * The yield the readers take between two bounded steps of work (one per
 * byte slice, record batch or row chunk): it gives the event loop a turn.
 *
 * `Effect.yieldNow` resumes through the fiber's scheduler. Effect's default
 * scheduler takes `setImmediate` when the runtime has one (Node, Bun), else
 * `setTimeout(fn, 0)`, and browsers clamp nested timeouts to at least 4 ms.
 * A read yields hundreds of times, often after under a millisecond of work,
 * so in a browser it would spend most of its time waiting on the clamp. So
 * when the fiber runs on that default scheduler with no `setImmediate`, the
 * yield resumes on a `MessageChannel` message instead: still a macrotask
 * (timers, input and other tasks get their turn), but not clamped. Firefox
 * redraws the page less often during such a loop (about 20 fps, where
 * Chromium and WebKit keep 60). A scheduler the application provided itself
 * is always used as is.
 *
 * On the main thread of a WebKit browser (Safari, every iOS browser), the
 * yield posts a message to the window instead: a `MessageChannel` message
 * costs about 40 µs there, against about 6 µs for `window.postMessage`
 * (WPE WebKit 26.4 on Linux). In Chromium it is the other way round (about
 * 3.5 µs against 7), and Firefox redraws less often during a loop of window
 * messages, so they keep the channel. No feature tells the engines apart, so
 * the user agent does: it names `AppleWebKit/` and not `Chrome/`.
 *
 * @internal
 */
import { Effect } from "effect"
import * as Scheduler from "effect/Scheduler"
import { WorkMeter } from "./meter.ts"

/** Runs a function on a later macrotask. */
export type PostTask = (task: () => void) => void

/** A port as Node, Deno and Bun have them: while referenced, it keeps the process alive. */
type ReceivingPort = MessagePort & { readonly ref?: () => void; readonly unref?: () => void }

/**
 * Posts tasks as `MessageChannel` messages, in order. The channel is made
 * on the first post. Where ports keep a process alive (Node, Deno, Bun),
 * the receiving port is referenced only while tasks are queued, so a
 * pending task keeps the process up and an idle channel doesn't. Browsers
 * have no `ref`/`unref`.
 */
export const messageChannelTask = (): PostTask => {
  let channel: { readonly receive: ReceivingPort; readonly send: MessagePort } | undefined
  const queue: Array<() => void> = []
  return (task) => {
    if (channel === undefined) {
      const made = new MessageChannel()
      const receive: ReceivingPort = made.port1
      // one message per queued task, so each message runs exactly one
      receive.onmessage = () => {
        const next = queue.shift()
        if (queue.length === 0) receive.unref?.()
        next?.()
      }
      channel = { receive, send: made.port2 }
    }
    channel.receive.ref?.()
    queue.push(task)
    channel.send.postMessage(undefined)
  }
}

/** A window, as far as {@link windowMessageTask} uses it. */
export interface MessageWindow {
  readonly postMessage: (message: string, targetOrigin: string) => void
  readonly addEventListener: (type: "message", listener: (event: MessageEvent) => void, capture: boolean) => void
}

/**
 * Posts tasks as messages to the window itself, in order. Each message
 * carries a key of its own instance, so another copy of the library in the
 * page keeps its messages apart. The listener is added on the first post,
 * in the capture phase, and stops each of its own messages there, so the
 * application's `message` listeners don't see them.
 */
export const windowMessageTask = (target: MessageWindow): PostTask => {
  const key = `effect-spreadsheet:yield:${Math.random()}`
  const queue: Array<() => void> = []
  let listening = false
  return (task) => {
    if (!listening) {
      listening = true
      target.addEventListener("message", (event) => {
        if (event.source !== target || event.data !== key) return
        event.stopImmediatePropagation()
        // one message per queued task, so each message runs exactly one
        queue.shift()?.()
      }, true)
    }
    queue.push(task)
    target.postMessage(key, "*")
  }
}

/**
 * Whether the runtime is the main thread of a WebKit browser, where a
 * window message is cheaper than a `MessageChannel` one: it has a window
 * that is itself, and its user agent names `AppleWebKit/` but not
 * `Chrome/` (Chromium names both).
 */
export const isWebKitWindow = (runtime: {
  readonly window?: unknown
  readonly postMessage?: unknown
  readonly addEventListener?: unknown
  readonly navigator?: { readonly userAgent?: unknown }
}): boolean => {
  const agent = runtime.navigator?.userAgent
  return runtime.window === runtime && typeof runtime.postMessage === "function" &&
    typeof runtime.addEventListener === "function" && typeof agent === "string" &&
    agent.includes("AppleWebKit/") && !agent.includes("Chrome/")
}

/** What Effect's default scheduler resumes fibers with: `setImmediate`, or `setTimeout(0)` without it. */
const DEFAULT_SET_IMMEDIATE = new Scheduler.MixedScheduler().setImmediate

/**
 * Whether the scheduler is Effect's default one: a `MixedScheduler` that
 * resumes through Effect's own fallback. Anything else (a synchronous one,
 * one given its own `setImmediate`, another implementation) was chosen by
 * the application.
 */
export const isDefaultScheduler = (scheduler: Scheduler.Scheduler): boolean =>
  scheduler instanceof Scheduler.MixedScheduler && scheduler.setImmediate === DEFAULT_SET_IMMEDIATE

/**
 * A yield that resumes through `post` when the fiber's scheduler is the
 * default one, and is `Effect.yieldNow` otherwise. Interruption while it
 * waits is immediate; the posted task then finds the fiber resumed and
 * does nothing.
 */
export const yieldThrough = (post: PostTask): Effect.Effect<void> => {
  const posted = Effect.callback<void>((resume) => {
    post(() => resume(Effect.void))
  })
  return Effect.withFiber((fiber) => isDefaultScheduler(fiber.getRef(Scheduler.Scheduler)) ? posted : Effect.yieldNow)
}

/**
 * Picks the yield for a runtime: `Effect.yieldNow` where Effect already
 * resumes through `setImmediate`; a yield through window messages on the
 * main thread of a WebKit browser; else a yield through a `MessageChannel`,
 * or `Effect.yieldNow` where there is none.
 */
export const yieldFor = (
  runtime: Parameters<typeof isWebKitWindow>[0] & { readonly setImmediate?: unknown; readonly MessageChannel?: unknown }
): Effect.Effect<void> =>
  typeof runtime.setImmediate === "function"
    ? Effect.yieldNow
    : isWebKitWindow(runtime)
    ? yieldThrough(windowMessageTask(runtime as unknown as MessageWindow))
    : typeof runtime.MessageChannel !== "function"
    ? Effect.yieldNow
    : yieldThrough(messageChannelTask())

/** This runtime's yield. */
const runtimeYield: Effect.Effect<void> = yieldFor(globalThis as Parameters<typeof yieldFor>[0])

/**
 * The yield every reader uses (instead of `Effect.yieldNow`): it tells the
 * work meter in effect that a turn ended, then yields.
 */
export const yieldNow: Effect.Effect<void> = Effect.flatMap(WorkMeter, (meter) => {
  meter.turn()
  yields++
  return runtimeYield
})

/** How many times a reader took {@link yieldNow} in this runtime: a change since a read of it means a yield came in between. */
let yields = 0

/** The count of {@link yieldNow} calls so far (see `yields`). */
export const yieldsTaken = (): number => yields
