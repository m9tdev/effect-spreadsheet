/**
 * Declared record layouts for the binary formats: a record's data is
 * checked once against the minimum length its layout declares, and its
 * fixed fields are then read without a check (and without `undefined`) per
 * field; and the one result type of a counted string read.
 *
 * `FixedReader.fixed` allocates nothing: a reader is made once per part
 * read and pointed at each record in turn, and its fields are read from
 * the record's bytes directly (a float through a `DataView` of the whole
 * underlying buffer, made again only when the buffer changes), not through
 * a `DataView` made per record. `fixedIn` reads a record in place, in the
 * buffer it lies in, so no view of the record is made either.
 *
 * @internal
 */

/**
 * The fixed fields of a record whose length was checked: little-endian
 * reads at offsets from the start of the record's data, below the checked
 * minimum. A read past the record's end gets what a view of just the
 * record gives (see `FixedReader`); a variable-length tail checks its own
 * length anyway.
 */
export interface Fixed {
  u8(at: number): number
  u16(at: number): number
  u32(at: number): number
  i32(at: number): number
  f64(at: number): number
}

/**
 * A record's data as a range of a larger buffer: `bytes[start, end)`, so a
 * reader can read its fields without a view made per record. `data` is
 * that view, made when it is read.
 */
export interface RecordBytes {
  readonly bytes: Uint8Array
  readonly start: number
  readonly end: number
  readonly data: Uint8Array
}

/**
 * A record of a binary part (BIFF12 or BIFF): its type, the offset of its
 * header, and its data as a range of the buffer it lies in. A new one is
 * made per record, so a record kept past the next one keeps its own
 * fields; only its `data` view is made lazily, on each read.
 */
export class RecordView implements RecordBytes {
  readonly type: number
  /** Offset of the record header in the part (BIFF12) or stream (BIFF). */
  readonly offset: number
  readonly bytes: Uint8Array
  readonly start: number
  readonly end: number

  constructor(type: number, offset: number, bytes: Uint8Array, start: number, end: number) {
    this.type = type
    this.offset = offset
    this.bytes = bytes
    this.start = start
    this.end = end
  }

  get data(): Uint8Array {
    return this.bytes.subarray(this.start, this.end)
  }
}

const EMPTY = new Uint8Array(0)

/** The bytes of a float read across a record's end, assembled with 0 for each byte past it. */
const SCRATCH = new Uint8Array(8)
const SCRATCH_VIEW = new DataView(SCRATCH.buffer)

/**
 * One reader for a part's records, pointed at each record by `fixed` or
 * `fixedIn`. Every read is bounded by the record's own length, whichever
 * way it was pointed: a byte at an (integer) offset outside `[0, length)` reads as
 * it would from a view of just the record (`undefined`, so 0 inside a
 * wider read), never as a byte of the record next to it.
 */
export class FixedReader implements Fixed {
  private bytes: Uint8Array = EMPTY
  /** Where the record's data starts in `bytes`: field offsets are from it. */
  private base = 0
  /** The record's length: no read reaches `bytes` at or past `base + length`. */
  private length = 0
  /** A view of the whole buffer `bytes` lies in (`viewOf`), for floats. */
  private view: DataView = new DataView(EMPTY.buffer)
  private viewOf: ArrayBufferLike = EMPTY.buffer

  /**
   * `data` with its fixed fields, if it holds at least `min` bytes (the
   * record's declared minimum); `undefined` if it is shorter: the one
   * "truncated" check. Repoints this reader, so a `Fixed` it gave before
   * reads the new record.
   */
  fixed(data: Uint8Array, min: number): Fixed | undefined {
    if (data.length < min) return undefined
    this.bytes = data
    this.base = 0
    this.length = data.length
    return this
  }

  /** As `fixed`, for the record's data `bytes[start, end)`, read in place. */
  fixedIn(record: RecordBytes, min: number): Fixed | undefined {
    const length = record.end - record.start
    if (length < min) return undefined
    this.bytes = record.bytes
    this.base = record.start
    this.length = length
    return this
  }

  /**
   * The record's byte at the integer offset `at`, or `undefined` outside
   * the record, as a view of just the record gives (`at >>> 0` is past
   * any length for a negative `at`).
   */
  private byte(at: number): number {
    return ((at >>> 0) < this.length ? this.bytes[this.base + at] : undefined)!
  }

  u8(at: number): number {
    return this.byte(at)
  }

  u16(at: number): number {
    if ((at >>> 0) + 2 > this.length) return this.byte(at) | (this.byte(at + 1) << 8)
    // inside the record: one check for both bytes
    const d = this.bytes
    const k = this.base + at
    return d[k]! | (d[k + 1]! << 8)
  }

  u32(at: number): number {
    return this.i32(at) >>> 0
  }

  i32(at: number): number {
    if ((at >>> 0) + 4 > this.length) return this.byte(at) | (this.byte(at + 1) << 8) | (this.byte(at + 2) << 16) | (this.byte(at + 3) << 24)
    // inside the record: one check for all four bytes
    const d = this.bytes
    const k = this.base + at
    return d[k]! | (d[k + 1]! << 8) | (d[k + 2]! << 16) | (d[k + 3]! << 24)
  }

  f64(at: number): number {
    if ((at >>> 0) !== at || at + 8 > this.length) {
      // across either end of the record: byte by byte, 0 outside it
      // progress: k up to 8
      for (let k = 0; k < 8; k++) SCRATCH[k] = this.byte(at + k)
      return SCRATCH_VIEW.getFloat64(0, true)
    }
    const d = this.bytes
    // records are mostly ranges of one part's bytes: the view is made
    // again only when a record lies in another buffer
    if (d.buffer !== this.viewOf) {
      this.viewOf = d.buffer
      this.view = new DataView(d.buffer)
    }
    return this.view.getFloat64(d.byteOffset + this.base + at, true)
  }
}

/**
 * A counted string read at some offset: its text and the offset after it;
 * or it runs past the data (a broken record, whatever the limit); or its
 * length is over the limit, with that length (for `LimitExceeded.actual`).
 * Both failures are found before anything is decoded.
 */
export type StringRead<A = string> =
  | { readonly _tag: "Ok"; readonly value: A; readonly end: number }
  | { readonly _tag: "Truncated" }
  | { readonly _tag: "TooLong"; readonly count: number }

/** A string read that failed. */
export type StringFailure = Exclude<StringRead<unknown>, { readonly _tag: "Ok" }>

export const TRUNCATED: StringFailure = { _tag: "Truncated" }

export const ok = <A>(value: A, end: number): StringRead<A> => ({ _tag: "Ok", value, end })

export const tooLongString = (count: number): StringFailure => ({ _tag: "TooLong", count })
