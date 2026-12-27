import { spawnSync } from "node:child_process"
import { Effect, Exit, Fiber, Stream } from "effect"
import * as Scheduler from "effect/Scheduler"
import { afterEach, describe, expect, it, vi } from "vitest"
import * as Workbook from "../src/Workbook.ts"
import { isDefaultScheduler, isWebKitWindow, messageChannelTask, type MessageWindow, type PostTask, windowMessageTask, yieldFor, yieldNow, yieldThrough } from "../src/internal/yield.ts"
import * as Xlsx from "../src/xlsx/index.ts"
import { bigXlsx } from "./helpers/big-xlsx.ts"
import { counter, metered } from "./helpers/meter.ts"

/** A post that runs its tasks on setImmediate and counts them. */
const countingPost = () => {
  const counter = { posts: 0 }
  const post: PostTask = (task) => {
    counter.posts++
    setImmediate(task)
  }
  return { counter, post }
}

const SAFARI = "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/18.0 Safari/605.1.15"
const CHROME_IOS =
  "Mozilla/5.0 (iPhone; CPU iPhone OS 17_0 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) CriOS/120.0.0.0 Mobile/15E148 Safari/604.1"
const CHROME = "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/147.0.0.0 Safari/537.36"
const FIREFOX = "Mozilla/5.0 (X11; Linux x86_64; rv:148.0) Gecko/20100101 Firefox/148.0"

/** A message event as a window dispatches it (Node's MessageEvent takes only ports as its source). */
class WindowMessage extends Event {
  readonly data: unknown
  readonly source: unknown
  constructor(data: unknown, source: unknown) {
    super("message")
    this.data = data
    this.source = source
  }
}

/**
 * A stand-in for a browser window: an EventTarget whose `postMessage`
 * dispatches a message from itself on a later macrotask, counting posts.
 */
const fakeWindow = (userAgent: string) => {
  const target = new EventTarget()
  const counter = { posts: 0, last: "", listeners: 0, capturing: 0 }
  const add = target.addEventListener.bind(target)
  const window = Object.assign(target, {
    addEventListener: (...args: Parameters<EventTarget["addEventListener"]>) => {
      counter.listeners++
      if (args[2] === true) counter.capturing++
      add(...args)
    },
    navigator: { userAgent },
    postMessage: (data: string) => {
      counter.posts++
      counter.last = data
      setImmediate(() => target.dispatchEvent(new WindowMessage(data, target)))
    },
    /** Dispatches a message that is not one of the library's. */
    send: (data: unknown, source: unknown = target) => target.dispatchEvent(new WindowMessage(data, source))
  })
  return { counter, window: Object.assign(window, { window }) }
}

const yieldTimes = (yieldOnce: Effect.Effect<void>, n: number) =>
  Effect.gen(function*() {
    // progress: i up to n
    for (let i = 0; i < n; i++) yield* yieldOnce
    return n
  })

describe("reader yields", () => {
  afterEach(() => {
    vi.unstubAllGlobals()
    vi.resetModules()
  })

  it("know Effect's default scheduler from one the application chose", () => {
    expect(isDefaultScheduler(new Scheduler.MixedScheduler())).toBe(true)
    expect(isDefaultScheduler(new Scheduler.MixedScheduler("async"))).toBe(true)
    expect(isDefaultScheduler(new Scheduler.MixedScheduler("sync"))).toBe(false)
    expect(isDefaultScheduler(new Scheduler.MixedScheduler("async", (f) => {
      const timer = setImmediate(f)
      return () => clearImmediate(timer)
    }))).toBe(false)
    const own: Scheduler.Scheduler = {
      executionMode: "async",
      shouldYield: () => false,
      makeDispatcher: () => new Scheduler.MixedScheduler().makeDispatcher()
    }
    expect(isDefaultScheduler(own)).toBe(false)
  })

  it("are Effect.yieldNow where there is setImmediate or no MessageChannel, else their own", () => {
    const noop = () => undefined
    expect(yieldFor({ setImmediate: noop, MessageChannel: noop })).toBe(Effect.yieldNow)
    expect(yieldFor({ setImmediate: noop })).toBe(Effect.yieldNow)
    expect(yieldFor({})).toBe(Effect.yieldNow)
    expect(yieldFor({ setImmediate: 1, MessageChannel: 1 })).toBe(Effect.yieldNow)
    expect(yieldFor({ MessageChannel: noop })).not.toBe(Effect.yieldNow)
  })

  it("post to the window on the main thread of a WebKit browser, and nowhere else", async () => {
    expect(isWebKitWindow(fakeWindow(SAFARI).window)).toBe(true)
    expect(isWebKitWindow(fakeWindow(CHROME_IOS).window)).toBe(true)
    expect(isWebKitWindow(fakeWindow(CHROME).window)).toBe(false)
    expect(isWebKitWindow(fakeWindow(FIREFOX).window)).toBe(false)
    // a worker: no window of its own
    expect(isWebKitWindow({ ...fakeWindow(SAFARI).window, window: undefined })).toBe(false)
    expect(isWebKitWindow({ navigator: { userAgent: SAFARI } })).toBe(false)

    const posts = async (userAgent: string, extra: Record<string, unknown> = {}) => {
      const { counter, window } = fakeWindow(userAgent)
      expect(await Effect.runPromise(yieldTimes(yieldFor(Object.assign(window, extra)), 5))).toBe(5)
      return counter.posts
    }
    expect(await posts(SAFARI)).toBe(5)
    expect(await posts(SAFARI, { MessageChannel: undefined })).toBe(5)
    // Chromium and Firefox keep the MessageChannel (Node's, here)
    expect(await posts(CHROME, { MessageChannel })).toBe(0)
    expect(await posts(FIREFOX, { MessageChannel })).toBe(0)
    expect(yieldFor(Object.assign(fakeWindow(SAFARI).window, { setImmediate: () => undefined }))).toBe(Effect.yieldNow)
  })

  it("post window tasks in order, one per message, each instance only its own, and hide them from the page", async () => {
    const { counter, window } = fakeWindow(SAFARI)
    const seen: Array<unknown> = []
    const first = windowMessageTask(window as unknown as MessageWindow)
    const second = windowMessageTask(window as unknown as MessageWindow)
    const ran: Array<string> = []
    await new Promise<void>((resolve) => {
      first(() => ran.push("a1"))
      second(() => ran.push("b1"))
      // the application's own listener (browsers call capture listeners at the target first,
      // Node's EventTarget in the order they were added: so this one comes after the library's)
      window.addEventListener("message", (event) => seen.push((event as WindowMessage).data))
      first(() => {
        ran.push("a2")
        // the page's own message, and one with a library key from another window, run nothing
        window.send("hello")
        window.send(counter.last, {})
        first(() => ran.push("a3"))
        second(() => {
          ran.push("b2")
          resolve()
        })
      })
    })
    expect(ran).toEqual(["a1", "b1", "a2", "a3", "b2"])
    // one listener per instance (and the application's), however many posts; the library's
    // listen in the capture phase, which browsers call at the target before the page's own
    // listeners (Node's EventTarget doesn't), so stopping its messages there hides them
    expect([counter.listeners, counter.capturing]).toEqual([3, 2])
    // the application saw the other messages, and none of the library's own
    expect(seen).toEqual(["hello", expect.stringMatching(/^effect-spreadsheet:yield:/)])
  })

  it("tell the work meter in effect each time, so it can keep the most work between two of them", async () => {
    const steps = counter("steps")
    await Effect.runPromise(metered(
      steps,
      Effect.gen(function*() {
        steps.add("steps", 2)
        yield* yieldNow
        steps.add("steps", 5)
        steps.add("records", 9)
        yield* yieldNow
        steps.add("steps", 1)
      })
    ))
    expect([steps.turns(), steps.maxPerTurn(), steps.total()]).toEqual([2, 5, 8])
  })

  it("resume through the posted task on the default scheduler, once per yield", async () => {
    const { counter, post } = countingPost()
    expect(await Effect.runPromise(yieldTimes(yieldThrough(post), 50))).toBe(50)
    expect(counter.posts).toBe(50)
  })

  it("leave a scheduler the application provided in charge", async () => {
    const { counter, post } = countingPost()
    let dispatched = 0
    const scheduler = new Scheduler.MixedScheduler("async", (f) => {
      dispatched++
      const timer = setImmediate(f)
      return () => clearImmediate(timer)
    })
    const run = yieldTimes(yieldThrough(post), 50).pipe(Effect.provideService(Scheduler.Scheduler, scheduler))
    expect(await Effect.runPromise(run)).toBe(50)
    expect(counter.posts).toBe(0)
    expect(dispatched).toBeGreaterThanOrEqual(50)
  })

  it("can be interrupted while waiting; the late task then does nothing", async () => {
    const held: Array<() => void> = []
    let after = 0
    const program = Effect.gen(function*() {
      yield* yieldThrough((task) => void held.push(task))
      after++
    })
    const exit = await Effect.runPromise(Effect.gen(function*() {
      const fiber = yield* Effect.forkChild(program)
      yield* Effect.yieldNow
      expect(held.length).toBe(1)
      return yield* Fiber.interrupt(fiber).pipe(Effect.andThen(Fiber.await(fiber)))
    }))
    expect(Exit.hasInterrupts(exit)).toBe(true)
    held[0]!()
    await new Promise((resolve) => setImmediate(resolve))
    expect(after).toBe(0)
  })

  it("post MessageChannel tasks in order, each run once, all through one channel", async () => {
    let channels = 0
    class CountedChannel extends MessageChannel {
      constructor() {
        super()
        channels++
      }
    }
    vi.stubGlobal("MessageChannel", CountedChannel)
    const post = messageChannelTask()
    const ran: Array<number> = []
    await new Promise<void>((resolve) => {
      post(() => ran.push(1))
      post(() => ran.push(2))
      post(() => {
        ran.push(3)
        post(() => {
          ran.push(4)
          resolve()
        })
      })
    })
    expect(ran).toEqual([1, 2, 3, 4])
    expect(channels).toBe(1)
  })

  it("keep a Node process alive while MessageChannel tasks are queued, and let it exit once they ran", () => {
    // in a child process: three tasks, each posted by the one before, then,
    // once the channel is idle, one more posted from a timer; nothing else
    // keeps the process up
    const module = new URL("../src/internal/yield.ts", import.meta.url).href
    const script = `
      import { messageChannelTask } from ${JSON.stringify(module)}
      const post = messageChannelTask()
      const ran = []
      const step = (n) => () => {
        ran.push(n)
        if (n < 3) post(step(n + 1))
        else if (n === 3) setTimeout(() => post(step(4)), 20)
        else console.log(ran.join(","))
      }
      post(step(1))
    `
    const child = spawnSync(process.execPath, ["--input-type=module", "-e", script], { encoding: "utf8", timeout: 20_000 })
    expect(child.error).toBeUndefined()
    expect(child.status).toBe(0)
    expect(child.stdout.trim()).toBe("1,2,3,4")
  })

  it("take MessageChannel messages in a runtime without setImmediate, and read the same rows", async () => {
    const bytes = await bigXlsx(20_000)
    const readRows = (xlsx: typeof Xlsx, workbook: typeof Workbook) =>
      Effect.runPromise(Effect.gen(function*() {
        const wb = yield* xlsx.read(bytes)
        const out = yield* Stream.runCollect(workbook.rows(wb, 0))
        return Array.from(out)
      }))
    const expected = await readRows(Xlsx, Workbook)

    // a stand-in channel that delivers on setImmediate and counts the messages
    let messages = 0
    const deliver = setImmediate
    class CountingChannel {
      readonly port1: { onmessage: (() => void) | null } = { onmessage: null }
      readonly port2 = {
        postMessage: () => {
          messages++
          deliver(() => this.port1.onmessage?.())
        }
      }
    }
    vi.stubGlobal("setImmediate", undefined)
    vi.stubGlobal("MessageChannel", CountingChannel)
    vi.resetModules()
    const freshXlsx = await import("../src/xlsx/index.ts")
    const freshWorkbook = await import("../src/Workbook.ts")
    // the channel is made on the first yield, so the stand-in stays until the read is done
    const rows = await readRows(freshXlsx, freshWorkbook)
    expect(rows).toEqual(expected)
    // one yield per 64 KiB slice of the sheet XML and more
    expect(messages).toBeGreaterThan(10)
  })
})
