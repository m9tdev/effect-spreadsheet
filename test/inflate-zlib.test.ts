import zlib from "node:zlib"
import { Effect, Stream } from "effect"
import * as Result from "effect/Result"
import { afterEach, describe, expect, it, vi } from "vitest"
import { open } from "../src/internal/zip/archive.ts"
import {
  type Expected,
  HOLD_BACK_BYTES,
  HOLD_BYTES,
  type InflateChecked,
  inflateGzipWeb,
  inflateGzipZlib,
  type Inflater,
  ZLIB_CHUNK_BYTES,
  type NodeZlib,
  nodeZlib,
  Unchecked,
  ZLIB_MIN_BYTES,
  type ZlibRuntime
} from "../src/internal/zip/inflate.ts"
import * as SpreadsheetLimits from "../src/SpreadsheetLimits.ts"
import { buildZip, concat, deflateRaw, testCrc32 } from "./helpers/zip.ts"

const nodeZlibModule = zlib as unknown as NodeZlib

/** `n` letters out of 16 at random: Huffman-coded, so about half as many bytes deflated. */
const letters = (n: number, seed: number): Uint8Array => {
  let x = seed
  return new Uint8Array(n).map(() => {
    x ^= x << 13
    x ^= x >>> 17
    x ^= x << 5
    return 97 + (x & 15)
  })
}

/** Every chunk `inflater` gives, and the error it ends with, if any; cancels it at the end. */
const drain = async (inflater: Inflater) => {
  const chunks: Array<Uint8Array> = []
  try {
    // progress: each chunk consumes output, the stream ends or rejects
    for (let chunk = await inflater.next(); chunk !== undefined; chunk = await inflater.next()) chunks.push(chunk.slice())
    return { chunks, bytes: concat(chunks), error: undefined }
  } catch (error) {
    return { chunks, bytes: concat(chunks), error }
  } finally {
    inflater.cancel()
  }
}

/** A checking inflater for smaller entries that must not be asked. */
const notAsked: InflateChecked = () => {
  throw new Error("asked the inflater for smaller entries")
}

afterEach(() => {
  vi.unstubAllGlobals()
})

describe("Node's zlib for big entries", () => {
  it("is found in Node only, and only where gunzip rejects a second member", () => {
    const here = globalThis as ZlibRuntime
    const process = here.process!
    expect(nodeZlib(here)).toBe(process.getBuiltinModule!("node:zlib"))
    const versions = process.versions!
    // Bun has `process` and names Node's version too
    expect(nodeZlib({ process: { ...process, versions: { ...versions, bun: "1.3.0" } } })).toBeUndefined()
    expect(nodeZlib({ process, Deno: {} })).toBeUndefined()
    expect(nodeZlib({})).toBeUndefined()
    expect(nodeZlib({ process: { versions } })).toBeUndefined()
    expect(nodeZlib({
      process: {
        versions,
        getBuiltinModule: () => {
          throw new Error("refused")
        }
      }
    })).toBeUndefined()
    // a gunzip that ignores rejectGarbageAfterEnd, as before Node 24.19, decodes both members
    const lenient = { createGunzip: zlib.createGunzip, gunzipSync: (data: Uint8Array) => zlib.gunzipSync(data) }
    expect(nodeZlib({ process: { versions, getBuiltinModule: () => lenient } })).toBeUndefined()
  })

  it("a big deflated entry's first read makes no DecompressionStream, a smaller one's does, and both read back exactly", async () => {
    const big = letters(ZLIB_MIN_BYTES + 200_000, 3)
    const small = letters(ZLIB_MIN_BYTES - 1, 5)
    const zip = await buildZip([{ name: "big.bin", data: big, method: "deflate" }, { name: "small.bin", data: small, method: "deflate" }])
    const Real = globalThis.DecompressionStream
    const made: Array<string> = []
    class Counting extends Real {
      constructor(format: CompressionFormat) {
        super(format)
        made.push(format)
      }
    }
    vi.stubGlobal("DecompressionStream", Counting)
    const archive = Result.getOrThrow(open(zip, SpreadsheetLimits.defaults))
    const read = async (name: string) =>
      concat(await Effect.runPromise(Stream.runCollect(archive.read(archive.find(name)!, "test")).pipe(Effect.map((c) => Array.from(c)))))
    expect(Buffer.compare(await read("big.bin"), big)).toBe(0)
    expect(made).toEqual([])
    expect(Buffer.compare(await read("small.bin"), small)).toBe(0)
    expect(made).toContain("gzip")
  })

  it("the default checking inflater looks for Node's zlib only at the first entry of at least ZLIB_MIN_BYTES", async () => {
    vi.resetModules()
    const fresh = await import("../src/internal/zip/inflate.ts")
    const spy = vi.spyOn(process, "getBuiltinModule")
    try {
      const small = letters(fresh.ZLIB_MIN_BYTES - 1, 25)
      const smallRead = await drain(fresh.inflateCheckedDefault(await deflateRaw(small), { crc32: testCrc32(small), size: small.length }))
      expect(Buffer.compare(smallRead.bytes, small)).toBe(0)
      expect(spy.mock.calls.filter(([name]) => name === "node:zlib")).toEqual([])
      const big = letters(fresh.ZLIB_MIN_BYTES, 27)
      const bigRead = await drain(fresh.inflateCheckedDefault(await deflateRaw(big), { crc32: testCrc32(big), size: big.length }))
      expect(Buffer.compare(bigRead.bytes, big)).toBe(0)
      expect(spy.mock.calls.filter(([name]) => name === "node:zlib").length).toBe(1)
    } finally {
      spy.mockRestore()
      vi.resetModules()
    }
  })

  it("entries declared under ZLIB_MIN_BYTES go to the other inflater, from ZLIB_MIN_BYTES on to zlib", async () => {
    const data = letters(ZLIB_MIN_BYTES, 9)
    const compressed = await deflateRaw(data)
    const asked: Array<number> = []
    const smaller: InflateChecked = (_, expected) => {
      asked.push(expected.size)
      return { next: async () => undefined, cancel: () => {} }
    }
    const inflate = inflateGzipZlib(nodeZlibModule, smaller)
    await drain(inflate(compressed, { crc32: testCrc32(data), size: ZLIB_MIN_BYTES - 1 }))
    const whole = await drain(inflate(compressed, { crc32: testCrc32(data), size: ZLIB_MIN_BYTES }))
    expect(asked).toEqual([ZLIB_MIN_BYTES - 1])
    expect(whole.error).toBeUndefined()
    expect(Buffer.compare(whole.bytes, data)).toBe(0)
  })

  it("hands out the chunks DecompressionStream gives, however the output falls into slices", async () => {
    const runs = letters(3_000_000, 17)
    // long runs inflate far more per slice than the letters around them
    // progress: i grows by 50,000
    for (let i = 0; i < runs.length; i += 50_000) runs.fill(98, i, i + 20_000)
    const payloads = [letters(300_000, 15), runs, letters(20 * ZLIB_CHUNK_BYTES, 19), letters(20 * ZLIB_CHUNK_BYTES + 1, 21), new Uint8Array(1_000_000)]
    for (const data of payloads) {
      const compressed = await deflateRaw(data)
      const expected = { crc32: testCrc32(data), size: data.length }
      const web = await drain(inflateGzipWeb(compressed, expected))
      const own = await drain(inflateGzipZlib(nodeZlibModule, notAsked)(compressed, expected))
      expect(own.error).toBeUndefined()
      expect(Buffer.compare(own.bytes, data)).toBe(0)
      expect(own.chunks.map((chunk) => chunk.length)).toEqual(web.chunks.map((chunk) => chunk.length))
    }
  })

  it("vouches for an intact entry of several slices, and rejects a wrong CRC-32 or size with Unchecked", async () => {
    const data = letters(300_000, 11)
    const compressed = await deflateRaw(data)
    expect(compressed.length).toBeGreaterThan(2 * 64 * 1024)
    const inflate = inflateGzipZlib(nodeZlibModule, notAsked)
    const crc = testCrc32(data)
    const intact = await drain(inflate(compressed, { crc32: crc, size: data.length }))
    expect(intact.error).toBeUndefined()
    expect(Buffer.compare(intact.bytes, data)).toBe(0)
    const cases: Array<Expected> = [
      { crc32: crc ^ 1, size: data.length },
      { crc32: crc, size: data.length + 1 },
      { crc32: crc, size: data.length - 1 }
    ]
    for (const expected of cases) {
      const damaged = await drain(inflate(compressed, expected))
      expect(damaged.error).toBeInstanceOf(Unchecked)
      // the last HOLD_BACK_BYTES are never handed out by a stream that fails
      expect(damaged.bytes.length).toBeLessThanOrEqual(data.length - HOLD_BACK_BYTES)
      expect(Buffer.compare(damaged.bytes, data.subarray(0, damaged.bytes.length))).toBe(0)
    }
    // data after the deflate end, and a truncated stream
    for (const body of [concat([compressed, new Uint8Array([7])]), compressed.subarray(0, compressed.length - 100)]) {
      const damaged = await drain(inflate(body, { crc32: crc, size: data.length }))
      expect(damaged.error).toBeInstanceOf(Unchecked)
      expect(Buffer.compare(damaged.bytes, data.subarray(0, damaged.bytes.length))).toBe(0)
    }
  })

  /** 64 MiB of zeros: about one 64 KiB slice, inflating over a thousandfold. */
  const bomb = () => new Uint8Array(64 * 1024 * 1024)
  /** 32 MiB in 64 KiB blocks of 4 KB of letters and zeros: about 20 slices, each inflating to over 1.5 MiB. */
  const sparse = () => {
    const data = new Uint8Array(32 * 1024 * 1024)
    const some = letters(4000, 23)
    // progress: at grows by 64 KiB
    for (let at = 0; at < data.length; at += 64 * 1024) data.set(some, at)
    return data
  }
  for (const [label, make] of [["a deflate bomb", bomb], ["an entry of many slices that inflate a lot", sparse]] as const) {
    it(`holds at most about HOLD_BYTES of output ahead of a slow reader, then reads on to the end: ${label}`, async () => {
      const data = make()
      const compressed = await deflateRaw(data)
      let taken = 0
      const counting: NodeZlib = {
        ...nodeZlibModule,
        createGunzip: (options) => {
          const stream = nodeZlibModule.createGunzip(options)
          stream.on("data", (chunk) => {
            taken += chunk.length
          })
          return stream
        }
      }
      const inflater = inflateGzipZlib(counting, notAsked)(compressed, { crc32: testCrc32(data), size: data.length })
      try {
        const first = await inflater.next()
        expect(first?.length).toBe(ZLIB_CHUNK_BYTES)
        // the decompressor runs on other threads: let it go as far as it may
        let last = -1
        // progress: each pass waits 20 ms; it stops once nothing more comes, or after 10 s
        for (let pass = 0; pass < 500 && taken !== last; pass++) {
          last = taken
          await new Promise((resolve) => setTimeout(resolve, 20))
        }
        expect(taken).toBeGreaterThan(HOLD_BYTES / 2)
        expect(taken).toBeLessThanOrEqual(HOLD_BYTES + 2 * 64 * 1024)
        // after the reader took some, it stops again at about HOLD_BYTES ahead
        const parts = [first!]
        let handed = first!.length
        // progress: each pass takes a chunk; it stops after 1 MiB
        while (handed < 1024 * 1024) {
          const chunk = (await inflater.next())!
          parts.push(chunk)
          handed += chunk.length
        }
        last = -1
        // progress: each pass waits 20 ms; it stops once nothing more comes, or after 10 s
        for (let pass = 0; pass < 500 && taken !== last; pass++) {
          last = taken
          await new Promise((resolve) => setTimeout(resolve, 20))
        }
        expect(taken - handed).toBeLessThanOrEqual(HOLD_BYTES + 2 * 64 * 1024)
        // once the reader takes the held output, inflating goes on, to the end
        // progress: each chunk consumes output; the output is finite
        for (let chunk = await inflater.next(); chunk !== undefined; chunk = await inflater.next()) parts.push(chunk)
        expect(Buffer.compare(concat(parts), data)).toBe(0)
      } finally {
        inflater.cancel()
      }
    }, 30_000)
  }

  it("a cancel ends a waiting read, and nothing comes out after it", async () => {
    const data = letters(500_000, 13)
    const compressed = await deflateRaw(data)
    const inflater = inflateGzipZlib(nodeZlibModule, notAsked)(compressed, { crc32: testCrc32(data), size: data.length })
    const pending = inflater.next()
    inflater.cancel()
    expect(await pending).toBeUndefined()
    expect(await inflater.next()).toBeUndefined()
  })
})
