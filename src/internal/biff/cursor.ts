/**
 * Reading data that spans a record and its `CONTINUE` records, as the
 * shared-string table (SST) does, through a cursor over them.
 *
 * Numbers may cross a segment boundary. Character data may too, but each
 * `CONTINUE` that continues a string starts with a fresh option byte saying
 * whether the rest of the characters are 8-bit or 16-bit (MS-XLS 2.5.293
 * XLUnicodeRichExtendedString, 2.1.4 records over 8224 bytes). A
 * boundary may fall between the two halves of a surrogate pair; they are
 * joined into the one character.
 *
 * Fixed fields are read after one check that enough bytes are left
 * (`has`), then without a check per field; character data checks its own
 * bounds and gives a typed result (`StringRead`). Every read moves the
 * cursor forward by what it consumes, so a loop over reads ends.
 *
 * @internal
 */

import { ok, type StringRead, tooLongString, TRUNCATED } from "../binary/layout.ts"
import { CONTINUE } from "./records.ts"

/**
 * One UTF-16LE decoder for all 16-bit strings (decoding keeps no state
 * between calls). A U+FEFF that starts the characters is text, as anywhere
 * else in them: these strings have no byte-order mark (`ignoreBOM`).
 */
export const utf16 = new TextDecoder("utf-16le", { ignoreBOM: true })

/**
 * A UTF-16 decoder in the platform's byte order, for 8-bit characters
 * widened into a `Uint16Array` (whose bytes are in that order).
 */
const native = new TextDecoder(new Uint8Array(new Uint16Array([1]).buffer)[0] === 1 ? "utf-16le" : "utf-16be", { ignoreBOM: true })

/**
 * The code units of the last run `compressed` widened, and room for more.
 * Each run lies inside one record's data (callers pass a segment's bytes or
 * fewer), whose length is a u16, and a string's count is a u16 too. It
 * grows by doubling, to at most 65 535 units (128 KiB) for any run a
 * record holds. `decode` copies the units into the new string before the
 * call returns, so the next call can overwrite them.
 */
let widened = new Uint16Array(0)

/**
 * A windows-1252 decoder gives the character a widening gives for every
 * byte but those from 0x80 to 0x9F, most of which it maps to characters
 * above U+00FF (0x80 to U+20AC, the euro sign); the five it leaves unmapped
 * (0x81, 0x8D, 0x8F, 0x90, 0x9D) it gives as U+0081 and so on, as a
 * widening does. So its text is the widened text unless it holds a
 * character above U+00FF, and then the run is widened instead. Decoding
 * the bytes as they are skips the widening copy, which in some engines
 * (JavaScriptCore) costs more than the decoding itself.
 */
const windows1252 = new TextDecoder("windows-1252")

/** A character a windows-1252 decoder gives only for a byte from 0x80 to 0x9F. */
const BEYOND_LATIN1 = /[^\u0000-\u00FF]/

/**
 * "Compressed" (8-bit) characters are the low bytes of UTF-16 code units:
 * byte 0x80 is U+0080, not the windows-1252 euro sign (a TextDecoder with
 * "latin1" or "iso-8859-1" would be windows-1252, per the Encoding spec).
 *
 * Runs shorter than `WIDEN` go to `String.fromCharCode` as its arguments
 * through `apply` (a spread would walk them through the iterator protocol,
 * several times slower). Longer ones go to a windows-1252 decoder (see
 * `windows1252`), or, when its text shows a byte from 0x80 to 0x9F, are
 * widened into code units with one `set` and decoded as UTF-16; both are
 * several times faster per byte than `apply` on long runs but slower on
 * short ones. Every code unit a byte gives is a character of its own (none
 * is a surrogate), so all give the same text.
 *
 * The code units go in one array reused by every call (see `widened`), not
 * a new one per run: an array per run is garbage the size of the text
 * twice over, held outside the JavaScript heap until a collection frees it,
 * which on a workbook of long strings raised peak memory by more than the
 * text itself.
 */
export const compressed = (bytes: Uint8Array): string => {
  const n = bytes.length
  if (n < WIDEN) return String.fromCharCode.apply(null, bytes as unknown as Array<number>)
  const text = windows1252.decode(bytes)
  if (!BEYOND_LATIN1.test(text)) return text
  if (n > widened.length) widened = new Uint16Array(Math.max(n, Math.min(2 * widened.length, 0xFFFF)))
  const units = widened.subarray(0, n)
  units.set(bytes)
  return native.decode(units)
}

/** The shortest run of 8-bit characters `compressed` decodes, rather than passing to `String.fromCharCode`. */
export const WIDEN = 256

/**
 * The shortest 16-bit string, in code units, that `decodeWide` hands to the
 * decoder rather than putting it together itself. In Bun the decoder is
 * faster than `String.fromCharCode` at every length (4 to 31 code units
 * measured), so there every string goes to the decoder.
 */
export const DECODER_UNITS = (globalThis as { readonly Bun?: unknown }).Bun === undefined ? 32 : 0

/**
 * The code units of one short string, by its length: at most
 * `DECODER_UNITS - 1` arrays (lengths 1 to 31), each of a fixed size, made
 * for the first string of its length. An array keeps its length, which
 * engines handle faster than one array whose length changes from one string
 * to the next. Every call overwrites all of its array's units before using
 * them.
 */
const unitsByLength: Array<Array<number> | undefined> = []

/**
 * 16-bit (UTF-16LE) characters, as text. A `TextDecoder` call costs about
 * the same for any short string, and in browsers that cost is two to three
 * times that of putting the string together from its code units with
 * `String.fromCharCode`, so strings shorter than `DECODER_UNITS` units are
 * put together that way. Outside the surrogates (U+D800 to U+DFFF) each code
 * unit is the character the decoder gives for it, U+FEFF included (the
 * decoder keeps a byte-order mark: `ignoreBOM`), so the text is the same.
 * A string with a surrogate in it goes to the decoder, which pairs them and
 * turns a lone one into U+FFFD; so does one with an odd byte, which it ends
 * with U+FFFD, and every longer one.
 */
export const decodeWide = (bytes: Uint8Array): string => {
  const length = bytes.length
  if (length >= 2 * DECODER_UNITS || (length & 1) !== 0) return utf16.decode(bytes)
  const n = length >> 1
  const units = (unitsByLength[n] ??= new Array<number>(n).fill(0))
  // progress: k increases by one up to n
  for (let k = 0; k < n; k++) {
    const unit = bytes[2 * k]! | (bytes[2 * k + 1]! << 8)
    if ((unit & 0xF800) === 0xD800) return utf16.decode(bytes)
    units[k] = unit
  }
  return String.fromCharCode.apply(null, units)
}

/**
 * The data of one logical record: a record's data, then the data of each
 * `CONTINUE` record right after it (MS-XLS 2.1.4: a record over 8 224
 * bytes goes on in `CONTINUE`s), read lazily. Each `CONTINUE`'s header is
 * looked at only when the reading gets to it (or `has` looks ahead to it),
 * so nothing is gathered or copied first: the cursor holds a few offsets,
 * whatever the number of `CONTINUE`s. Each record's data is a segment;
 * empty `CONTINUE`s continue nothing and are passed over.
 *
 * The record's `CONTINUE`s end at the first other record, or at the first
 * one that doesn't fit before `end` (the reader that read the record checks
 * them, and reports one that runs past its end). A record with no
 * `CONTINUE` after it, or `end` at its own end, is a cursor over one range.
 */
export class RecordCursor {
  private readonly bytes: Uint8Array
  /** Where the record's `CONTINUE`s must end. */
  private readonly end: number
  /** Start of the record's own data: a segment starting after it is a `CONTINUE`'s. */
  private readonly first: number
  /** The current segment, and where in it the next byte is read. */
  private segmentStart: number
  private segmentEnd: number
  private at: number
  /** The first header not looked at yet: every segment before it is counted in `known`. */
  private ahead: number
  /** Bytes from `at` up to `ahead`, over the segments between. */
  private known: number
  /** Bytes read so far, over all segments. */
  private read = 0

  /** The data of `record` (whose header is at `record.offset` in `bytes`) and of its `CONTINUE`s up to `end`. */
  constructor(bytes: Uint8Array, record: { readonly offset: number; readonly data: Uint8Array }, end: number) {
    this.bytes = bytes
    this.end = Math.min(end, bytes.length)
    this.first = record.offset + 4
    this.segmentStart = this.first
    this.segmentEnd = this.first + record.data.length
    this.at = this.first
    this.ahead = this.segmentEnd
    this.known = record.data.length
  }

  private u16At(at: number): number {
    return this.bytes[at]! | (this.bytes[at + 1]! << 8)
  }

  /**
   * Looks at the header at `ahead`: if it is a `CONTINUE` that fits before
   * `end`, counts its data in `known` and moves `ahead` past it; false if the
   * record's data ends there.
   */
  private scan(): boolean {
    const at = this.ahead
    if (at + 4 > this.end || this.u16At(at) !== CONTINUE) return false
    const next = at + 4 + this.u16At(at + 2)
    if (next > this.end) return false
    this.known += next - at - 4
    this.ahead = next
    return true
  }

  /** Moves to the next non-empty segment when the current one is used up; false at the end of the record's data. */
  private settle(): boolean {
    // progress: each pass moves to the next CONTINUE (segmentEnd grows by at least 4), up to `end`
    while (this.at >= this.segmentEnd) {
      const header = this.segmentEnd
      // a header before `ahead` was looked at already, and is a CONTINUE that fits
      if (header === this.ahead && !this.scan()) return false
      this.segmentStart = header + 4
      this.segmentEnd = this.segmentStart + this.u16At(header + 2)
      this.at = this.segmentStart
    }
    return true
  }

  /** Whether the cursor sits at the start of a `CONTINUE`'s data (a segment boundary). */
  private atBoundary(): boolean {
    return this.at === this.segmentStart && this.segmentStart !== this.first
  }

  /** Bytes read so far, over all segments: the offset of the cursor in their concatenation. */
  consumed(): number {
    return this.read
  }

  /**
   * Whether at least `n` bytes are left: the one check before reading `n`
   * bytes of fixed fields with `u8`, `u16` and `u32`. It looks at the
   * headers ahead only as far as it needs, each one once.
   */
  has(n: number): boolean {
    // progress: each scan moves `ahead` past one more CONTINUE, up to `end`
    while (this.known < n && this.scan()) {
      // counted by scan
    }
    return this.known >= n
  }

  /**
   * The next byte, across segments. Callers check `has` first; past the
   * end it reads 0 and moves nothing.
   */
  u8(): number {
    if (!this.settle()) return 0
    this.known--
    this.read++
    return this.bytes[this.at++]!
  }

  /** The next u16 (little-endian), across segments; checked by `has(2)` first. */
  u16(): number {
    // within the current segment (the common case): no settling per byte
    const at = this.at
    if (at + 2 <= this.segmentEnd) {
      this.at = at + 2
      this.known -= 2
      this.read += 2
      return this.u16At(at)
    }
    return this.u8() | (this.u8() << 8)
  }

  /** The next u32 (little-endian), across segments; checked by `has(4)` first. */
  u32(): number {
    return (this.u16() | (this.u16() << 16)) >>> 0
  }

  /** Skips `n` bytes across segments; false, skipping nothing, if fewer are left. */
  skip(n: number): boolean {
    if (!this.has(n)) return false
    let left = n
    // progress: each iteration skips at least 1 byte (n bytes are left, so
    // settle finds a non-empty segment)
    while (left > 0 && this.settle()) {
      const step = Math.min(left, this.segmentEnd - this.at)
      this.at += step
      this.known -= step
      this.read += step
      left -= step
    }
    return true
  }

  /**
   * Reads `count` characters, 16-bit when `highByte`, else 8-bit (Latin-1);
   * at each segment boundary inside the string, a new option byte gives
   * the width of the rest. `Truncated` if the segments end first, or end
   * a segment in the middle of a 16-bit character; `end` is `consumed()`.
   * A surrogate pair split between two segments of 16-bit characters is
   * the one character; a surrogate without its other half (at the end of
   * the string, before 8-bit characters or another unit) is U+FFFD.
   * With `decode` false, the characters are checked and passed over, and
   * the text is "".
   */
  chars(count: number, highByte: boolean, decode = true): StringRead {
    // the whole string inside the current segment, the usual case: one
    // slice, as the loop below would read it in its one pass (nothing is
    // held across a boundary, so a lone surrogate at the end is the
    // decoder's U+FFFD there too). A read that ends a segment leaves the
    // cursor at its end, not at the next one's start: characters that start
    // after a boundary, behind its option byte, don't fit here.
    const from = this.at
    const size = count * (highByte ? 2 : 1)
    if (from + size <= this.segmentEnd) {
      const slice = this.bytes.subarray(from, from + size)
      const text = decode ? (highByte ? utf16.decode(slice) : compressed(slice)) : ""
      this.at += size
      this.known -= size
      this.read += size
      return ok(text, this.read)
    }
    let wide = highByte
    let left = count
    const parts: Array<string> = []
    /** A lead surrogate that ended the last segment's 16-bit characters, held for its trail (0 for none). */
    let lead = 0
    // progress: each iteration consumes at least one character, or
    // boundary option bytes followed by at least one character, or fails
    while (left > 0) {
      if (!this.settle()) return TRUNCATED
      // characters continued in a new segment (also right after the
      // string's header ended a segment) start with an option byte; a
      // segment may hold only that byte, so the next one starts with its
      // own. progress: each pass reads one byte (settle found one)
      while (this.atBoundary()) {
        wide = (this.u8() & 0x01) !== 0
        if (!this.settle()) return TRUNCATED
      }
      const width = wide ? 2 : 1
      const fit = Math.floor((this.segmentEnd - this.at) / width)
      if (fit === 0) return TRUNCATED // half a 16-bit character at the end of a segment
      const take = Math.min(left, fit)
      if (decode) {
        let from = this.at
        let to = this.at + take * width
        if (lead !== 0) {
          // a pair split by a CONTINUE: its trail starts this segment's
          // 16-bit characters; anything else leaves the lead alone, U+FFFD
          // as the decoder reads a lone surrogate
          const unit = wide ? this.u16At(from) : 0
          if (unit >= 0xDC00 && unit <= 0xDFFF) {
            parts.push(String.fromCharCode(lead, unit))
            from += 2
          } else {
            parts.push("\uFFFD")
          }
          lead = 0
        }
        if (wide && take < left) {
          // characters go on in the next segment: a lead surrogate at this
          // one's end waits for its trail there
          const last = this.u16At(to - 2)
          if (last >= 0xD800 && last <= 0xDBFF) {
            lead = last
            to -= 2
          }
        }
        const slice = this.bytes.subarray(from, to)
        parts.push(wide ? decodeWide(slice) : compressed(slice))
      }
      this.at += take * width
      this.known -= take * width
      this.read += take * width
      left -= take
    }
    return ok(parts.join(""), this.read)
  }
}

/**
 * Reads an XLUnicodeRichExtendedString (an SST entry): character count,
 * option flags, optional rich-text run count and phonetic block size, the
 * characters, then the run and phonetic data (skipped). `Truncated` if the
 * record's data ends early; `TooLong` with the character count when it is over
 * `maxLength` (found before any character is read). `end` is the reader's
 * `consumed()` after the string.
 *
 * After `TooLong` the reader sits before that string's characters, so the
 * caller must stop reading the SST there (fail with `LimitExceeded`): the
 * next read would start in the middle of a string.
 *
 * With `decode` false, the string is checked the same way and passed over
 * without decoding its characters (the text is "").
 */
export const readRichString = (reader: RecordCursor, maxLength: number, decode = true): StringRead => {
  // cch u16, flags u8, then cRun u16 and cbExtRst u32 when the flags say so
  if (!reader.has(3)) return TRUNCATED
  const count = reader.u16()
  const flags = reader.u8()
  const rich = (flags & 0x08) !== 0
  const ext = (flags & 0x04) !== 0
  if (!reader.has((rich ? 2 : 0) + (ext ? 4 : 0))) return TRUNCATED
  const runs = rich ? reader.u16() : 0
  const extSize = ext ? reader.u32() : 0
  if (count > maxLength) return tooLongString(count)
  const text = reader.chars(count, (flags & 0x01) !== 0, decode)
  if (text._tag !== "Ok") return text
  if (!reader.skip(runs * 4) || !reader.skip(extSize)) return TRUNCATED
  return ok(text.value, reader.consumed())
}
