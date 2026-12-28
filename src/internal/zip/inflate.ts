/**
 * Raw-deflate decompression behind one small interface, so another
 * implementation (e.g. a TypeScript inflate) can replace the default one.
 * The default uses the web-standard `DecompressionStream("deflate-raw")`;
 * in Node, small entries are inflated by Node's own zlib in one call
 * instead (see `inflateRawDefault`).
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
  /**
   * Where the whole output is already there (the one-call inflate): what
   * the next call of `next` would give, at once, without a promise. A
   * reader then takes each chunk in the same step that asked for it.
   * Calls of `nextNow` and `next` take from the same chunks.
   */
  readonly nextNow?: () => Uint8Array | undefined
  /** Stops decompressing and releases the resources (idempotent). */
  readonly cancel: () => void
}

/**
 * Creates an `Inflater` for one compressed buffer. `size` is the size its
 * zip directory declares for the inflated entry, when the caller has one;
 * an implementation may only use it to choose how to inflate, never to
 * change the result.
 */
export type InflateRaw = (compressed: Uint8Array, size?: number) => Inflater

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
export const inflateRawWeb: InflateRaw = (compressed) => {
  const stream = new DecompressionStream("deflate-raw")
  const writer = stream.writable.getWriter()
  const reader = stream.readable.getReader()
  /** Output taken off the stream, not handed out yet, and its size. */
  const ready: Array<Uint8Array> = []
  let held = 0
  let state: { readonly _tag: "Open" } | { readonly _tag: "Ended" } | { readonly _tag: "Failed"; readonly error: unknown } = {
    _tag: "Open"
  }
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
        if (held >= HOLD_BYTES) {
          await new Promise<void>((resolve) => {
            wakePump = resolve
          })
          continue
        }
        const result = await reader.read()
        if (cancelled || result.done) break // nothing read after a cancel is handed out
        ready.push(result.value)
        held += result.value.length
        notifyNext()
      }
      state = { _tag: "Ended" }
    } catch (error) {
      // an error that arrives after a cancel, before the teardown, is dropped
      state = cancelled ? { _tag: "Ended" } : { _tag: "Failed", error }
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
      at += slice.length
      // A stream takes only ArrayBuffer-backed chunks: a slice of a
      // SharedArrayBuffer is rejected as bad data, so copy it first.
      const buffer = slice.buffer
      const chunk = buffer instanceof ArrayBuffer ? new Uint8Array(buffer, slice.byteOffset, slice.length) : new Uint8Array(slice)
      writer.write(chunk).then(settled, () => {}) // a failed write leaves `writing` set: no more input
    } else {
      at = compressed.length + 1
      writer.close().then(settled, () => {})
    }
  }
  return {
    next: async () => {
      // progress: each wait ends with a chunk taken, a slice written, or the end
      while (true) {
        const chunk = ready.shift()
        if (chunk !== undefined) {
          held -= chunk.length
          if (held < HOLD_BYTES) notifyPump()
          return chunk
        }
        if (state._tag === "Failed") throw state.error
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

/** The part of Node's zlib that `inflateRawWith` uses. */
export interface NodeZlib {
  readonly inflateRawSync: (
    data: Uint8Array,
    options: { readonly maxOutputLength: number; readonly info: true; readonly chunkSize: number }
  ) => { readonly buffer: Uint8Array; readonly engine: { readonly bytesWritten: number } }
}

/** What `nodeZlib` looks at: the global object, or a stand-in in tests. */
export interface Runtime {
  readonly process?: {
    readonly versions?: { readonly node?: unknown; readonly bun?: unknown } | undefined
    readonly getBuiltinModule?: ((id: string) => unknown) | undefined
  } | undefined
  readonly Deno?: unknown
}

/**
 * Node's own zlib, or `undefined` in any other runtime and in Node versions
 * without `process.getBuiltinModule` (before 22.3 and 20.16). Reached
 * through that call rather than an import, so the library still imports
 * nothing from `node:` and bundles for browsers don't pull zlib in. Bun
 * and Deno also have one, but their `DecompressionStream` costs only a few
 * µs per entry and hands out chunks of other sizes, so they keep it.
 */
export const nodeZlib = (runtime: Runtime): NodeZlib | undefined => {
  const proc = runtime.process
  if (proc === undefined || runtime.Deno !== undefined) return undefined
  if (typeof proc.versions?.node !== "string" || proc.versions.bun !== undefined) return undefined
  try {
    // throws where there is no getBuiltinModule
    const zlib = proc.getBuiltinModule!("node:zlib") as Partial<NodeZlib> | undefined
    return typeof zlib?.inflateRawSync === "function" ? zlib as NodeZlib : undefined
  } catch {
    return undefined
  }
}

/**
 * Entries whose declared size is at most this, and whose compressed data
 * fits in one `FEED_BYTES` slice, are inflated by Node's zlib in one call.
 * That call blocks the thread, so the bound keeps it to about 0.3 ms;
 * larger entries inflate on the thread pool while the reader parses what
 * came out before. (64 KiB left a part of 76-138 KB to the stream, which
 * cost a read more than the one call; 1 MiB gained nothing more.)
 */
export const ONE_CALL_BYTES = 256 * 1024

/**
 * Node's `DecompressionStream` hands out its output in chunks of this size
 * (its zlib's default chunk size), the last one shorter, for data written
 * in one slice. The one-call inflate hands out the same chunks, so limits
 * that count bytes chunk by chunk stop at the same byte.
 */
const NODE_CHUNK_BYTES = 16 * 1024

/**
 * The whole inflated entry, if `compressed` is valid deflate data with
 * nothing after its end that inflates to exactly `size` bytes; else
 * `undefined` (damaged or trailing data, another size). Output past `size`
 * is never made.
 */
const inflateWhole = (zlib: NodeZlib, compressed: Uint8Array, size: number): Uint8Array | undefined => {
  try {
    // an output buffer one byte longer than the entry, so zlib writes it
    // in one go: no 16 KiB buffer per call for a small part, no join of
    // chunks for a bigger one
    const options = { maxOutputLength: Math.max(1, size), info: true, chunkSize: Math.max(64, size + 1) } as const
    const { buffer, engine } = zlib.inflateRawSync(compressed, options)
    if (engine.bytesWritten !== compressed.length || buffer.length !== size) return undefined
    // a plain view, not Node's Buffer, so readers see one kind of array
    return new Uint8Array(buffer.buffer, buffer.byteOffset, buffer.length)
  } catch {
    return undefined
  }
}

/** An `Inflater` that hands out `output` in `NODE_CHUNK_BYTES` chunks. */
const chunksOf = (output: Uint8Array): Inflater => {
  let at = 0
  let cancelled = false
  // progress: each call hands out the next chunk (at grows) or the end
  const nextNow = (): Uint8Array | undefined => {
    if (cancelled || at >= output.length) return undefined
    const chunk = output.subarray(at, Math.min(output.length, at + NODE_CHUNK_BYTES))
    at += chunk.length
    return chunk
  }
  return {
    next: async () => nextNow(),
    nextNow,
    cancel: () => {
      cancelled = true
    }
  }
}

/**
 * Inflates an entry of known `size` up to `ONE_CALL_BYTES` with `zlib` in
 * one call, and anything else with `inflateRawWeb`. Node's
 * `DecompressionStream` costs about 25 µs per entry however small (its web
 * stream adapters and a round trip to the thread pool), several times what
 * the inflate itself takes for the small parts that make up most
 * workbooks. The one-call inflate is only used when it gives exactly what
 * `inflateRawWeb` would: the same bytes in the same chunks, with no error.
 * Any doubt (damaged data, data after the deflate end, a size other than
 * the declared one) goes to `inflateRawWeb` from the start, so errors and
 * the output before them are the same as on every other runtime.
 */
export const inflateRawWith = (zlib: NodeZlib): InflateRaw => (compressed, size) => {
  if (size !== undefined && size <= ONE_CALL_BYTES && compressed.length <= FEED_BYTES) {
    const output = inflateWhole(zlib, compressed, size)
    if (output !== undefined) return chunksOf(output)
  }
  return inflateRawWeb(compressed)
}

/** The runtime's inflate, chosen at its first use: `inflateRawWith` Node's zlib in Node, else `inflateRawWeb`. */
let runtimeInflate: InflateRaw | undefined

/** The default `InflateRaw`: in Node, small entries in one call of Node's zlib (`inflateRawWith`); else `inflateRawWeb`. */
export const inflateRawDefault: InflateRaw = (compressed, size) => {
  if (runtimeInflate === undefined) {
    const zlib = nodeZlib(globalThis as Runtime)
    runtimeInflate = zlib === undefined ? inflateRawWeb : inflateRawWith(zlib)
  }
  return runtimeInflate(compressed, size)
}
