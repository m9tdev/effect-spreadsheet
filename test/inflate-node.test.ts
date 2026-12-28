import { afterEach, describe, expect, it, vi } from "vitest"
import {
  inflateRawDefault,
  type Inflater,
  inflateRawWeb,
  inflateRawWith,
  nodeZlib,
  type NodeZlib,
  ONE_CALL_BYTES,
  type Runtime
} from "../src/internal/zip/inflate.ts"
import { concat, deflateRaw } from "./helpers/zip.ts"

/** Everything an inflater gives: its chunks (copied), then how it ended. */
const drain = async (inflater: Inflater) => {
  const chunks: Array<Uint8Array> = []
  try {
    // progress: i is bounded
    for (let i = 0; i < 10_000; i++) {
      const chunk = await inflater.next()
      if (chunk === undefined) return { chunks, end: "done" }
      chunks.push(chunk.slice())
    }
    return { chunks, end: "too many chunks" }
  } catch (error) {
    return { chunks, end: `error: ${error instanceof Error ? error.message : String(error)}` }
  }
}

/** Counts the `DecompressionStream`s made from now on (the global is restored after each test). */
const countStreams = (): () => number => {
  let made = 0
  const Real = globalThis.DecompressionStream
  vi.stubGlobal(
    "DecompressionStream",
    class extends Real {
      constructor(format: CompressionFormat) {
        super(format)
        made++
      }
    }
  )
  return () => made
}

afterEach(() => {
  vi.unstubAllGlobals()
})

/** Text that compresses well, `n` bytes. */
const text = (n: number) => new TextEncoder().encode("<row><c><v>12.5</v></c></row>".repeat(Math.ceil(n / 29))).subarray(0, n)

/** `n` bytes that don't compress (a fixed pseudo-random sequence). */
const noise = (n: number) => {
  const out = new Uint8Array(n)
  let x = 0x9E3779B9
  for (let i = 0; i < n; i++) {
    x ^= x << 13
    x ^= x >>> 17
    x ^= x << 5
    out[i] = x & 0xFF
  }
  return out
}

const zlib = nodeZlib(globalThis as Runtime)

describe("Node's zlib for small entries", () => {
  it("is found in Node only", () => {
    expect(zlib).toBeDefined()
    const stand = { inflateRawSync: () => ({ buffer: new Uint8Array(0), engine: { bytesWritten: 0 } }) } satisfies NodeZlib
    const loads = (id: string) => (id === "node:zlib" ? stand : undefined)
    expect(nodeZlib({ process: { versions: { node: "24.22.0" }, getBuiltinModule: loads } })).toBe(stand)
    // browsers: no process
    expect(nodeZlib({})).toBeUndefined()
    // Bun and Deno have process.getBuiltinModule too
    expect(nodeZlib({ process: { versions: { node: "26.3.0", bun: "1.4.5" }, getBuiltinModule: loads } })).toBeUndefined()
    expect(nodeZlib({ process: { versions: { node: "24.15.0" }, getBuiltinModule: loads }, Deno: {} })).toBeUndefined()
    // Node before getBuiltinModule, or one that refuses it
    expect(nodeZlib({ process: { versions: { node: "20.10.0" } } })).toBeUndefined()
    expect(nodeZlib({
      process: {
        versions: { node: "24.22.0" },
        getBuiltinModule: () => {
          throw new Error("denied")
        }
      }
    })).toBeUndefined()
  })

  const valid: ReadonlyArray<readonly [string, Uint8Array]> = [
    ["empty", new Uint8Array(0)],
    ["one byte", text(1)],
    ["one chunk exactly", text(16 * 1024)],
    ["one byte over a chunk", text(16 * 1024 + 1)],
    ["several chunks", text(40_000)],
    ["the largest one-call entry", text(ONE_CALL_BYTES)],
    ["incompressible, under the feed slice", noise(60_000)]
  ]

  it.each(valid)("inflates %s in one call, with DecompressionStream's chunks", async (_, data) => {
    const compressed = await deflateRaw(data)
    const expected = await drain(inflateRawWeb(compressed))
    expect(expected.end).toBe("done")
    const streams = countStreams()
    const got = await drain(inflateRawWith(zlib!)(compressed, data.length))
    expect(streams()).toBe(0)
    expect(got).toEqual(expected)
    expect(concat(got.chunks)).toEqual(data)
    // the same chunks at once, without a promise
    const now = inflateRawWith(zlib!)(compressed, data.length)
    const chunks: Array<Uint8Array> = []
    // progress: each call hands out the next chunk (at most 17 here) or the end
    for (let chunk = now.nextNow!(); chunk !== undefined; chunk = now.nextNow!()) chunks.push(chunk.slice())
    expect(chunks).toEqual(expected.chunks)
  })

  it("is what the default inflate uses in Node", async () => {
    const data = text(5000)
    const compressed = await deflateRaw(data)
    const streams = countStreams()
    const got = await drain(inflateRawDefault(compressed, data.length))
    expect(streams()).toBe(0)
    expect(concat(got.chunks)).toEqual(data)
  })

  it("stops handing out chunks once cancelled", async () => {
    const compressed = await deflateRaw(text(40_000))
    const inflater = inflateRawWith(zlib!)(compressed, 40_000)
    expect(await inflater.next()).toHaveLength(16 * 1024)
    expect(inflater.nextNow!()).toHaveLength(16 * 1024)
    inflater.cancel()
    expect(await inflater.next()).toBeUndefined()
    expect(inflater.nextNow!()).toBeUndefined()
  })

  /** Cases the one-call inflate can't vouch for: compressed data, and the size the directory declares. */
  const doubtful = async (): Promise<ReadonlyArray<readonly [string, Uint8Array, number]>> => {
    const data = text(30_000)
    const body = await deflateRaw(data)
    const flipped = body.slice()
    flipped[2] = flipped[2]! ^ 0xFF
    const big = noise(ONE_CALL_BYTES)
    return [
      ["truncated", body.subarray(0, body.length - 20), data.length],
      ["data after the deflate end", concat([body, new Uint8Array([1, 2, 3, 4])]), data.length],
      ["damaged", flipped, data.length],
      ["no deflate data", new Uint8Array(0), 0],
      ["declared one byte short", body, data.length - 1],
      ["declared one byte long", body, data.length + 1],
      ["declared over the one-call size", await deflateRaw(text(ONE_CALL_BYTES + 1)), ONE_CALL_BYTES + 1],
      ["compressed over one feed slice", await deflateRaw(big), big.length]
    ]
  }

  it("leaves to DecompressionStream what it can't vouch for, with the same chunks and error", async () => {
    for (const [name, compressed, size] of await doubtful()) {
      const expected = await drain(inflateRawWeb(compressed))
      const streams = countStreams()
      const got = await drain(inflateRawWith(zlib!)(compressed, size))
      expect(streams(), name).toBe(1)
      expect(got, name).toEqual(expected)
      vi.unstubAllGlobals()
    }
  })

  it("leaves an entry of unknown size to DecompressionStream", async () => {
    const compressed = await deflateRaw(text(1000))
    const streams = countStreams()
    const got = await drain(inflateRawWith(zlib!)(compressed))
    expect(streams()).toBe(1)
    expect(concat(got.chunks)).toEqual(text(1000))
  })
})
