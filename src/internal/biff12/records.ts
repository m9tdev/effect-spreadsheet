/**
 * BIFF12 record reader: the record stream of an XLSB part
 * (`xl/workbook.bin`, a worksheet, `sharedStrings.bin`, `styles.bin`).
 *
 * A record is `[type][size][data]`. The type is a variable-length integer
 * of 1 or 2 bytes, the size one of 1 to 4 bytes: 7 bits per byte, low bits
 * first, the high bit set on every byte but the last. Longer forms are a
 * `MalformedFile` (so no header is over 6 bytes), and a size over
 * `maxRecordBytes` is a `LimitExceeded` before any of the data is held.
 *
 * Parts are fed chunk by chunk, as they inflate (`RecordSplitter.feed`):
 * a record inside one chunk is a range of it (read in place, its `data`
 * view made only when read); one that spans chunks is copied once into a
 * buffer of its size. Every byte of input is consumed
 * by exactly one header or record body, so a part of n bytes gives at most
 * n / 2 records (the smallest record, `[type][0]`, takes 2 bytes), and the
 * work is linear in n. A record cut off by the end of the part is a
 * `MalformedFile` (`end`).
 *
 * A record handler can also end a part's read early, without an error
 * (`"stop"`): an external link part is read up to its sheet list only.
 *
 * @internal
 */
import { Effect, Stream } from "effect"
import { LimitExceeded, MalformedFile, type SpreadsheetError } from "../../SpreadsheetError.ts"
import type { Limits } from "../../SpreadsheetLimits.ts"
import { RecordView, type RecordBytes } from "../binary/layout.ts"
import { type PushDecoder, stopped } from "../decode.ts"
import { type Meter, WorkMeter } from "../meter.ts"

/** A record: its data is `bytes[start, end)` (see `RecordBytes`). */
export interface Biff12Record extends RecordBytes {
  readonly type: number
  /** Offset of the record header in the part. */
  readonly offset: number
}

/**
 * What a record handler gives back: nothing (go on), `"stop"` (the read
 * ends here, without an error: the rest of the part isn't read), or the
 * error that ends the read.
 */
export type Handled = undefined | "stop" | SpreadsheetError

export type RecordHandler = (record: Biff12Record) => Handled

const EMPTY = new Uint8Array(0)

/** Where the splitter is: in a header (type, then size), or in a record body. */
const TYPE = 0
const SIZE = 1
const BODY = 2

export class RecordSplitter {
  /** Offset in the part of the next byte to consume. */
  offset = 0
  /** Records completed so far: the work meter's units. */
  records = 0
  private readonly part: string
  private readonly maxRecordBytes: number
  private state = TYPE
  /** Offset of the current record's header. */
  private start = 0
  /** Header bytes of the current varint read so far. */
  private varintBytes = 0
  private type = 0
  private size = 0
  /** The body of a record that spans chunks, and how much of it is filled. */
  private body: Uint8Array | undefined
  private filled = 0

  constructor(part: string, maxRecordBytes: number) {
    this.part = part
    this.maxRecordBytes = maxRecordBytes
  }

  private malformed(reason: string): MalformedFile {
    return new MalformedFile({ format: "xlsb", part: this.part, offset: this.start, reason })
  }

  /** Hands `bytes[from, to)` to `onRecord` as the current record's data. */
  private emit<H extends Handled>(onRecord: (record: Biff12Record) => H, bytes: Uint8Array, from: number, to: number): H {
    this.records++
    this.state = TYPE
    this.varintBytes = 0
    this.body = undefined
    return onRecord(new RecordView(this.type, this.start, bytes, from, to))
  }

  /**
   * Consumes `chunk`, calling `onRecord` for every record it completes, in
   * order. Stops at, and returns, the first error (from the input or the
   * handler) or the handler's `"stop"`; the splitter isn't usable after
   * either.
   */
  feed<H extends Handled>(chunk: Uint8Array, onRecord: (record: Biff12Record) => H): H | MalformedFile | LimitExceeded | undefined {
    let at = 0
    const n = chunk.length
    // progress: every iteration consumes at least one byte of the chunk
    // (at grows: a header byte, or body bytes, take >= 1 while the body
    // isn't full)
    while (at < n) {
      if (this.state === TYPE) {
        if (this.varintBytes === 0) {
          this.start = this.offset + at
          this.type = 0
        }
        const byte = chunk[at++]!
        this.type |= (byte & 0x7F) << (7 * this.varintBytes)
        this.varintBytes++
        if ((byte & 0x80) === 0) {
          this.state = SIZE
          this.varintBytes = 0
          this.size = 0
        } else if (this.varintBytes === 2) {
          this.offset += at
          return this.malformed("record type longer than 2 bytes")
        }
      } else if (this.state === SIZE) {
        const byte = chunk[at++]!
        // 4 x 7 bits: at most 2^28 - 1, so the shift can't overflow. A shift,
        // not `* 2 ** n`: `**` gives a heap number, which turns this field
        // (and every record's offset after it) into a boxed double
        this.size |= (byte & 0x7F) << (7 * this.varintBytes)
        this.varintBytes++
        if ((byte & 0x80) !== 0) {
          if (this.varintBytes === 4) {
            this.offset += at
            return this.malformed(`record 0x${this.type.toString(16)}: size longer than 4 bytes`)
          }
          continue
        }
        if (this.size > this.maxRecordBytes) {
          this.offset += at
          return new LimitExceeded({ limit: "maxRecordBytes", max: this.maxRecordBytes, actual: this.size })
        }
        if (this.size === 0) {
          const handled = this.emit(onRecord, EMPTY, 0, 0)
          if (handled !== undefined) {
            this.offset += at
            return handled
          }
        } else if (n - at >= this.size) {
          // the whole body is in this chunk: a range of it
          const from = at
          at += this.size
          const handled = this.emit(onRecord, chunk, from, at)
          if (handled !== undefined) {
            this.offset += at
            return handled
          }
        } else {
          // spans chunks: one buffer of the record's size (at most maxRecordBytes), filled as they come
          this.state = BODY
          this.body = new Uint8Array(this.size)
          this.filled = 0
        }
      } else {
        const body = this.body!
        const take = Math.min(n - at, body.length - this.filled)
        body.set(chunk.subarray(at, at + take), this.filled)
        at += take
        this.filled += take
        if (this.filled === body.length) {
          const handled = this.emit(onRecord, body, 0, body.length)
          if (handled !== undefined) {
            this.offset += at
            return handled
          }
        }
      }
    }
    this.offset += n
    return undefined
  }

  /** The end of the part: a `MalformedFile` if a record is cut off. */
  end(): MalformedFile | undefined {
    if (this.state === TYPE && this.varintBytes === 0) return undefined
    const what = this.state === BODY
      ? `record 0x${this.type.toString(16)} runs past the end of the part (${this.filled} of ${this.size} bytes)`
      : "record header cut off by the end of the part"
    return this.malformed(what)
  }
}

/**
 * The push decoder of a BIFF12 part: splits its bytes into records and
 * calls `onRecord` for each (a handler that never stops the read early).
 * A step's error is the first one from the record layer or the handler.
 * The records of each piece go to `meter`.
 */
export const recordDecoder = (
  onRecord: (record: Biff12Record) => SpreadsheetError | undefined,
  limits: Pick<Limits, "maxRecordBytes">,
  part: string,
  meter: Meter
): PushDecoder<never> => {
  const splitter = new RecordSplitter(part, limits.maxRecordBytes)
  return {
    feed: (piece) => {
      const before = splitter.records
      const error = splitter.feed(piece, onRecord)
      meter.add("records", splitter.records - before)
      return stopped(error)
    },
    end: () => stopped(splitter.end())
  }
}

const GO_ON = Effect.succeed(true)
const STOP = Effect.succeed(false)

/**
 * Reads a part's records from its byte stream, calling `onRecord` for each,
 * and gives the number of records read. Fails with the first error (from
 * the stream, the record layer or the handler). A handler's `"stop"` ends
 * the read there: no more bytes are pulled, and the part's end isn't
 * checked. The archive hands the bytes over in bounded slices, each after
 * a yield, so the work between the stream's turns is bounded. The records
 * of each slice go to the work meter in effect.
 */
export const readRecords = <E, R>(
  bytes: Stream.Stream<Uint8Array, E, R>,
  onRecord: RecordHandler,
  limits: Pick<Limits, "maxRecordBytes">,
  part: string
): Effect.Effect<number, E | SpreadsheetError, R> =>
  Effect.flatMap(WorkMeter, (meter) => {
    const splitter = new RecordSplitter(part, limits.maxRecordBytes)
    let ended = false
    return Stream.runForEachWhile(bytes, (piece) => {
      const before = splitter.records
      const handled = splitter.feed(piece, onRecord)
      meter.add("records", splitter.records - before)
      if (handled === undefined) return GO_ON
      if (handled !== "stop") return Effect.fail(handled)
      ended = true
      return STOP
    }).pipe(
      Effect.flatMap(() => {
        const error = ended ? undefined : splitter.end()
        return error === undefined ? Effect.succeed(splitter.records) : Effect.fail(error)
      })
    )
  })
