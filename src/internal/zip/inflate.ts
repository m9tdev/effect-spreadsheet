/**
 * Raw-deflate decompression behind one small interface, so another
 * implementation (e.g. a TypeScript inflate) can replace the default one.
 * The default uses the web-standard `DecompressionStream`; in Node, an
 * entry's first, checked read of at least `ZLIB_MIN_BYTES` goes through
 * Node's own zlib streams instead (see `inflateGzipZlib`).
 *
 * @internal
 */

/** Pull-based decompression of one entry. */
export interface Inflater {
  /**
   * The next chunk of decompressed bytes, or `undefined` at the end. Rejects
   * on invalid, truncated or trailing data, after the bytes decompressed
   * before the error have been returned (see `inflateRawWeb` for its limit).
   */
  readonly next: () => Promise<Uint8Array | undefined>
  /** Stops decompressing and releases the resources (idempotent). */
  readonly cancel: () => void
}

/** Creates an `Inflater` for one compressed buffer. */
export type InflateRaw = (compressed: Uint8Array) => Inflater

/** The CRC-32 and size an entry's directory gives, for an inflater that checks them. */
export interface Expected {
  readonly crc32: number
  readonly size: number
}

/**
 * Creates an `Inflater` that checks the CRC-32 and the size (mod 2^32)
 * itself: it ends only if the data is valid and both match. Its chunks are
 * the plain inflater's. On any failure (damaged data, a mismatch) it
 * rejects with `Unchecked`, and the chunks it returned before are a prefix
 * of what the plain inflater returns for the same data: the caller then
 * inflates the entry again the plain way to find out what went wrong.
 */
export type InflateChecked = (compressed: Uint8Array, expected: Expected) => Inflater

/** The rejection of a checking inflater that could not vouch for its entry (see `InflateChecked`). */
export class Unchecked extends Error {}

/** An inflate implementation: the plain inflater, and optionally one that checks the CRC-32 itself. */
export interface Inflate {
  readonly raw: InflateRaw
  readonly checked?: InflateChecked
}

/** A gzip member header without options: magic, deflate, no flags, no time, unknown OS. */
const GZIP_HEADER = new Uint8Array([0x1f, 0x8b, 8, 0, 0, 0, 0, 0, 0, 0xff])

/**
 * Output `inflateGzipWeb` holds back until this much more has come out
 * after it, or the stream has ended with its CRC-32 and size right.
 *
 * If the deflate data is truncated, the decompressor goes on into the 8
 * trailer bytes as if they were deflate data, and may make output the
 * plain inflater never makes. Everything decoded from the entry's own bits
 * the plain inflater makes too (it returns all it decoded before its
 * error), so the extra output comes from codes that end in the trailer:
 * the first may start in the entry's data, every later one lies within the
 * 64 trailer bits. A match takes at least 2 bits (a length and a distance
 * code), so that is at most 1 + 31 matches of at most 258 bytes: 8256
 * bytes, all of it after the output the plain inflater makes. Holding back
 * more than that keeps it from ever being returned.
 */
export const HOLD_BACK_BYTES = 32 * 1024

/**
 * Compressed bytes are handed to the decompressor in slices of this size;
 * the next slice only once everything decompressed so far has been handed
 * out. Not smaller than Node's 64 KiB write buffer: a slice's write then
 * settles only once the slice is decompressed, so the writer is closed
 * after the last slice is processed, never while it waits (Node would
 * decompress a waiting last slice together with the final flush, and drop
 * its output if that fails).
 */
const FEED_BYTES = 64 * 1024

/**
 * Most decompressed bytes taken off the stream and held ahead of the
 * reader. Past it, reading pauses until the reader takes some, so a slice
 * that inflates hugely (a deflate bomb) is never held whole in memory.
 */
export const HOLD_BYTES = 4 * 1024 * 1024

/**
 * The default implementation. A read is kept pending on the stream, so its
 * output is taken as soon as it is produced: a stream that errors drops the
 * chunks still queued in it, and which ones are queued depends on timing,
 * so without this the bytes seen before an error (and so which error a
 * reader reports first) would change from run to run. Input is written
 * slice by slice, the next one only when the output taken so far has been
 * handed out, so an entry is only inflated about as far as it is read.
 *
 * Known limit: while `HOLD_BYTES` are held no read is pending, so for a
 * damaged entry whose 64 KiB slice inflates past `HOLD_BYTES`, the output
 * kept before its error can still depend on timing.
 */
export const inflateRawWeb: InflateRaw = (compressed) => inflateWeb(compressed, undefined, platformDecompression)

/** Makes a decompression stream: the platform's `DecompressionStream`, or a stand-in in tests. */
export type Decompression = (format: "deflate-raw" | "gzip") => ReadableWritablePair<Uint8Array, Uint8Array<ArrayBuffer>>

const platformDecompression: Decompression = (format) => new DecompressionStream(format)

/**
 * A checking inflater on `decompression`'s gzip format: the entry's deflate
 * data in a gzip envelope, whose decompressor checks the CRC-32 and the
 * size natively, so this thread doesn't compute the CRC-32. The 10-byte
 * header goes in front of the first slice and the 8-byte trailer (the
 * expected CRC-32 and size) after the last, so the deflate data is written
 * in the same slices as by `inflateRawWeb`, with no extra writes, and comes
 * out in the same chunks. The last `HOLD_BACK_BYTES` of output are held
 * back until the stream ends. Any stream error (bad data, a CRC-32 or size
 * mismatch, data after the deflate end) rejects with `Unchecked`.
 *
 * That holds only where the decompressor rejects any data after the first
 * gzip member, as the plain inflater rejects data after the deflate end.
 * Some (Bun's) decode a second member instead: an entry crafted as an
 * empty deflate stream, gzip framing, then other deflate data would read
 * without an error, where the plain inflater fails. So the first checking
 * inflater asks the decompressor once whether it rejects a second member,
 * and its first read waits for the answer. Where it doesn't (or has no
 * gzip format), every checking inflater rejects with `Unchecked` at its
 * first read, before any output: reads then take the plain way.
 */
export const inflateGzipWith = (decompression: Decompression): InflateChecked => {
  /** Whether the decompressor rejects a second gzip member, once known; the pending answer before. */
  let strict: boolean | Promise<boolean> | undefined
  return (compressed, expected) => {
    if (strict === true) return inflateWeb(compressed, expected, decompression)
    if (strict === undefined) {
      strict = rejectsSecondMember(decompression).then((rejects) => {
        strict = rejects
        return rejects
      })
    }
    const answer = strict
    let inner: Inflater | undefined
    let cancelled = false
    return {
      next: async () => {
        if (inner === undefined) {
          const rejects = await answer
          if (cancelled) return undefined
          if (!rejects) throw new Unchecked("the gzip decompressor reads past the first member")
          inner = inflateWeb(compressed, expected, decompression)
        }
        return inner.next()
      },
      cancel: () => {
        cancelled = true
        inner?.cancel()
      }
    }
  }
}

/** Two empty gzip members. */
const TWO_MEMBERS = new Uint8Array([...GZIP_HEADER, 3, 0, 0, 0, 0, 0, 0, 0, 0, 0, ...GZIP_HEADER, 3, 0, 0, 0, 0, 0, 0, 0, 0, 0])

/** Whether `decompression`'s gzip format rejects a second gzip member; false if it has none or fails otherwise. */
const rejectsSecondMember = async (decompression: Decompression): Promise<boolean> => {
  let stream: ReadableWritablePair<Uint8Array, Uint8Array<ArrayBuffer>>
  try {
    stream = decompression("gzip")
  } catch {
    return false
  }
  try {
    const writer = stream.writable.getWriter()
    writer.write(new Uint8Array(TWO_MEMBERS)).catch(() => {})
    writer.close().catch(() => {})
    const reader = stream.readable.getReader()
    // progress: each read takes a chunk or ends (done or error)
    while (!(await reader.read()).done);
    return false
  } catch {
    return true
  }
}

/** The checking inflater on the platform's `DecompressionStream`: `inflateGzipWith` on it. */
export const inflateGzipWeb: InflateChecked = inflateGzipWith(platformDecompression)

/** A zlib stream of Node's, as far as `inflateGzipZlib` uses it. */
export interface ZlibStream {
  on(event: "data", listener: (chunk: Uint8Array) => void): unknown
  on(event: "end", listener: () => void): unknown
  on(event: "error", listener: (error: unknown) => void): unknown
  write(chunk: Uint8Array, callback: (error?: unknown) => void): unknown
  end(): unknown
  pause(): unknown
  resume(): unknown
  destroy(): unknown
}

/** Node's `node:zlib`, as far as `inflateGzipZlib` uses it. */
export interface NodeZlib {
  readonly createGunzip: (options: { readonly chunkSize: number; readonly rejectGarbageAfterEnd: true }) => ZlibStream
  readonly gunzipSync: (data: Uint8Array, options: { readonly rejectGarbageAfterEnd: true }) => Uint8Array
}

/** The runtime, as far as `nodeZlib` looks at it. */
export interface ZlibRuntime {
  readonly process?: {
    readonly versions?: { readonly node?: unknown; readonly bun?: unknown }
    readonly getBuiltinModule?: (name: string) => unknown
  }
  readonly Deno?: unknown
}

/**
 * Node's zlib, where the runtime is Node and its gunzip can be trusted
 * with the gzip envelope: undefined in Bun and Deno (their own
 * `DecompressionStream` costs little), without `process.getBuiltinModule`
 * (so without an import), or where gunzip decodes a second member even
 * with `rejectGarbageAfterEnd` (before Node 24.19, which ignores the
 * option): a crafted entry would then read without the error the plain
 * inflater gives (see `inflateGzipWith`).
 */
export const nodeZlib = (runtime: ZlibRuntime): NodeZlib | undefined => {
  const node = runtime.process
  if (node === undefined || runtime.Deno !== undefined || typeof node.versions?.node !== "string" || node.versions.bun !== undefined) return undefined
  if (typeof node.getBuiltinModule !== "function") return undefined
  try {
    const zlib = node.getBuiltinModule("node:zlib") as Partial<NodeZlib> | undefined
    if (typeof zlib?.createGunzip !== "function" || typeof zlib.gunzipSync !== "function") return undefined
    try {
      zlib.gunzipSync(TWO_MEMBERS, { rejectGarbageAfterEnd: true })
      return undefined
    } catch {
      return zlib as NodeZlib
    }
  } catch {
    return undefined
  }
}

/**
 * The smallest declared size `inflateGzipZlib` inflates through Node's
 * zlib: just over 256 KiB. Smaller entries keep the other inflater: for
 * them the set-up of a stream counts for more than its chunks, and a part
 * that small is better inflated in one call than by any stream.
 */
export const ZLIB_MIN_BYTES = 256 * 1024 + 1

/**
 * The size of the zlib stream's output buffers: 16 KiB, as in Node's
 * `DecompressionStream`, a web-stream wrapper around the same zlib. A
 * zlib stream hands out what its buffer holds when the buffer is full or
 * a write's input is used up, so with the same buffers and the same
 * slices written its chunks are `DecompressionStream`'s: a read gets the
 * same pieces, the same work between two yields and the same errors. What
 * it saves is the adapters' promises and queues each chunk passes through
 * on the main thread.
 */
export const ZLIB_CHUNK_BYTES = 16 * 1024

/**
 * A checking inflater on Node's zlib for entries declared at least
 * `ZLIB_MIN_BYTES`, and `smaller` for the others. It works as
 * `inflateGzipWith` does on the same zlib (Node's `DecompressionStream` is
 * a web-stream wrapper around it): the entry's deflate data in a gzip
 * envelope, written in the same slices (the next one as soon as the one
 * before is taken in), with
 * `rejectGarbageAfterEnd`, so data after the deflate end fails; the last
 * `HOLD_BACK_BYTES` of output held back until the stream ends; at most
 * about `HOLD_BYTES` held ahead of the reader; and any error is `Unchecked`.
 * Its chunks are the ones `inflateGzipWith` gives in Node (see
 * `ZLIB_CHUNK_BYTES`).
 */
export const inflateGzipZlib = (zlib: NodeZlib, smaller: InflateChecked): InflateChecked => (compressed, expected) =>
  expected.size < ZLIB_MIN_BYTES ? smaller(compressed, expected) : inflateZlib(zlib, compressed, expected)

/** The checking inflater for this runtime, chosen at the first read that needs one. */
let platformChecked: InflateChecked | undefined

/**
 * The default checking inflater: `inflateGzipZlib` where `nodeZlib` finds
 * Node's zlib, `inflateGzipWeb` everywhere else. The runtime is only looked
 * at for an entry of at least `ZLIB_MIN_BYTES`, so reading a workbook of
 * small parts doesn't load Node's zlib.
 */
export const inflateCheckedDefault: InflateChecked = (compressed, expected) => {
  if (expected.size < ZLIB_MIN_BYTES) return inflateGzipWeb(compressed, expected)
  if (platformChecked === undefined) {
    const zlib = nodeZlib(globalThis as ZlibRuntime)
    platformChecked = zlib === undefined ? inflateGzipWeb : inflateGzipZlib(zlib, inflateGzipWeb)
  }
  return platformChecked(compressed, expected)
}

/** The default inflate implementation. */
export const defaultInflate: Inflate = { raw: inflateRawWeb, checked: inflateCheckedDefault }

const inflateZlib = (zlib: NodeZlib, compressed: Uint8Array, expected: Expected): Inflater => {
  const stream = zlib.createGunzip({ chunkSize: ZLIB_CHUNK_BYTES, rejectGarbageAfterEnd: true })
  /** Output taken off the stream, not handed out yet, and its size. */
  const ready: Array<Uint8Array> = []
  let held = 0
  let state: { readonly _tag: "Open" } | { readonly _tag: "Ended" } | { readonly _tag: "Failed"; readonly error: Unchecked } = {
    _tag: "Open"
  }
  /** Bytes taken off the stream, and bytes handed out, so far. */
  let taken = 0
  let handed = 0
  /** Whether the first ready chunk can be handed out: at least `HOLD_BACK_BYTES` came after it, or the stream ended well. */
  const releasable = () => ready.length > 0 && (state._tag === "Ended" || handed + ready[0]!.length + HOLD_BACK_BYTES <= taken)
  /** Compressed bytes written so far, and whether writing has started (at the first read). */
  let at = 0
  let started = false
  let paused = false
  let cancelled = false
  /** Wakes `next` when a chunk arrives or the stream ends. */
  let wakeNext: (() => void) | undefined
  const notifyNext = () => {
    const wake = wakeNext
    wakeNext = undefined
    wake?.()
  }
  stream.on("data", (chunk) => {
    if (cancelled) return // nothing read after a cancel is handed out
    ready.push(new Uint8Array(chunk.buffer, chunk.byteOffset, chunk.length))
    taken += chunk.length
    held += chunk.length
    // with nothing releasable the reader would take nothing: read on
    // (held is then under HOLD_BACK_BYTES plus one chunk)
    if (held >= HOLD_BYTES && releasable() && !paused) {
      paused = true
      stream.pause()
    }
    notifyNext()
  })
  stream.on("end", () => {
    if (state._tag === "Open") state = { _tag: "Ended" }
    notifyNext()
  })
  stream.on("error", (error) => {
    if (state._tag === "Open") state = { _tag: "Failed", error: new Unchecked(String(error)) }
    notifyNext()
  })
  /**
   * Writes the next slice, or ends the stream after the last one. Errors
   * surface as the stream's. Once the stream has taken a slice in (all its
   * output is out), the next one is written: the decompressor then goes on
   * with it without waiting for the reader to run dry, which would leave
   * both threads idle in turn at each slice. The stream takes nothing in
   * while it is paused and its own buffer is full, so the output still
   * runs at most about `HOLD_BYTES` ahead of the reader.
   */
  const feed = () => {
    if (at < compressed.length) {
      const slice = compressed.subarray(at, Math.min(compressed.length, at + FEED_BYTES))
      const first = at === 0
      at += slice.length
      stream.write(enveloped(slice, first, at === compressed.length, expected), (error) => {
        // a failed write stops the input; the error comes as the stream's
        if (error == null && !cancelled && state._tag === "Open") feed()
      })
    } else {
      // (with no deflate data at all, nothing is written: the stream fails at its end)
      stream.end()
    }
  }
  return {
    next: async () => {
      // progress: each wait ends with a chunk taken or the end
      while (true) {
        if (releasable()) {
          const chunk = ready.shift()!
          handed += chunk.length
          held -= chunk.length
          if (paused && (held < HOLD_BYTES || !releasable())) {
            paused = false
            stream.resume()
          }
          return chunk
        }
        if (state._tag === "Failed") throw state.error // what is held back is dropped
        if (state._tag === "Ended" || cancelled) return undefined
        if (!started) {
          started = true
          feed()
        }
        await new Promise<void>((resolve) => {
          wakeNext = resolve
        })
      }
    },
    cancel: () => {
      if (cancelled) return
      cancelled = true
      stream.destroy()
      notifyNext()
    }
  }
}

const inflateWeb = (compressed: Uint8Array, expected: Expected | undefined, decompression: Decompression): Inflater => {
  const stream = decompression(expected === undefined ? "deflate-raw" : "gzip")
  /** How much output is held back (see `HOLD_BACK_BYTES`). */
  const holdBack = expected === undefined ? 0 : HOLD_BACK_BYTES
  const writer = stream.writable.getWriter()
  const reader = stream.readable.getReader()
  /** Output taken off the stream, not handed out yet, and its size. */
  const ready: Array<Uint8Array> = []
  let held = 0
  let state: { readonly _tag: "Open" } | { readonly _tag: "Ended" } | { readonly _tag: "Failed"; readonly error: unknown } = {
    _tag: "Open"
  }
  /** Bytes taken off the stream, and bytes handed out, so far. */
  let taken = 0
  let handed = 0
  /** Whether the first ready chunk can be handed out: at least `holdBack` bytes came after it, or the stream ended well. */
  const releasable = () => ready.length > 0 && (state._tag === "Ended" || handed + ready[0]!.length + holdBack <= taken)
  /** Compressed bytes written so far; past the end once the writer is closed. */
  let at = 0
  let writing = false
  let cancelled = false
  /** Wakes `next` when a chunk arrives, a write settles or the stream ends. */
  let wakeNext: (() => void) | undefined
  /** Wakes the pump when it paused at `HOLD_BYTES` and some output was taken. */
  let wakePump: (() => void) | undefined
  const notifyNext = () => {
    const wake = wakeNext
    wakeNext = undefined
    wake?.()
  }
  const notifyPump = () => {
    const wake = wakePump
    wakePump = undefined
    wake?.()
  }
  const pump = async () => {
    try {
      // progress: each read takes a chunk or ends (done or error); each
      // pause ends once the reader took a chunk (held decreases) or cancelled
      while (!cancelled) {
        // with nothing releasable the reader would take nothing: read on
        // (held is then under holdBack plus one chunk)
        if (held >= HOLD_BYTES && releasable()) {
          await new Promise<void>((resolve) => {
            wakePump = resolve
          })
          continue
        }
        const result = await reader.read()
        if (cancelled || result.done) break // nothing read after a cancel is handed out
        ready.push(result.value)
        taken += result.value.length
        held += result.value.length
        notifyNext()
      }
      state = { _tag: "Ended" }
    } catch (error) {
      // an error that arrives after a cancel, before the teardown, is dropped
      state = cancelled
        ? { _tag: "Ended" }
        : { _tag: "Failed", error: expected === undefined ? error : new Unchecked(String(error)) }
    }
    notifyNext()
  }
  void pump()
  /** Writes the next slice, or closes the writer after the last one. Errors surface on the read side. */
  const feed = () => {
    writing = true
    const settled = () => {
      writing = false
      notifyNext()
    }
    if (at < compressed.length) {
      const slice = compressed.subarray(at, Math.min(compressed.length, at + FEED_BYTES))
      const first = at === 0
      at += slice.length
      writer.write(expected === undefined ? writable(slice) : enveloped(slice, first, at === compressed.length, expected)).then(
        settled,
        () => {}
      ) // a failed write leaves `writing` set: no more input
    } else {
      // (with no deflate data at all, nothing is written: the stream fails as an empty raw one does)
      at = compressed.length + 1
      writer.close().then(settled, () => {})
    }
  }
  return {
    next: async () => {
      // progress: each wait ends with a chunk taken, a slice written, or the end
      while (true) {
        if (releasable()) {
          const chunk = ready.shift()!
          handed += chunk.length
          held -= chunk.length
          if (held < HOLD_BYTES || !releasable()) notifyPump()
          return chunk
        }
        if (state._tag === "Failed") throw state.error // what is held back is dropped
        if (state._tag === "Ended" || cancelled) return undefined
        if (!writing && at <= compressed.length) feed()
        await new Promise<void>((resolve) => {
          wakeNext = resolve
        })
      }
    },
    cancel: () => {
      if (cancelled) return
      cancelled = true
      // The stream is torn down in a later task, not now. Node 22, and 24
      // before 24.22, hand the output their decompressor has buffered to the
      // stream in a callback scheduled when a read pulls, without checking
      // whether the stream was cancelled since: cancelling in between throws
      // an uncaught `Controller is already closed`. Such callbacks have all
      // run before a timer fires. The pump stops reading once `cancelled` is
      // set, so the output made meanwhile is bounded by the stream's queue.
      // Under faked timers the teardown waits until they are released.
      setTimeout(() => {
        reader.cancel().catch(() => {})
        writer.abort().catch(() => {})
      }, 0)
      notifyNext()
      notifyPump()
    }
  }
}

/**
 * A stream takes only ArrayBuffer-backed chunks: a slice of a
 * SharedArrayBuffer is rejected as bad data, so copy it first.
 */
const writable = (slice: Uint8Array): Uint8Array<ArrayBuffer> => {
  const buffer = slice.buffer
  return buffer instanceof ArrayBuffer ? new Uint8Array(buffer, slice.byteOffset, slice.length) : new Uint8Array(slice)
}

/** A slice of deflate data with the gzip header in front if it is the first, and the trailer after if it is the last. */
const enveloped = (slice: Uint8Array, first: boolean, last: boolean, expected: Expected): Uint8Array<ArrayBuffer> => {
  if (!first && !last) return writable(slice)
  const head = first ? GZIP_HEADER.length : 0
  const chunk = new Uint8Array(head + slice.length + (last ? 8 : 0))
  if (first) chunk.set(GZIP_HEADER)
  chunk.set(slice, head)
  if (last) {
    const view = new DataView(chunk.buffer)
    view.setUint32(head + slice.length, expected.crc32 >>> 0, true)
    view.setUint32(head + slice.length + 4, expected.size >>> 0, true)
  }
  return chunk
}
