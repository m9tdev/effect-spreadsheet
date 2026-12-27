/**
 * Bytes -> text for the text formats (CSV, XML): a UTF-8 validator, the
 * encoding detection, and one incremental decoder that sniffs a byte-order
 * mark (and, for CSV, the encoding) as it goes. Multibyte characters
 * split across chunks are carried over by `TextDecoder`'s `stream` mode.
 *
 * @internal
 */
import { absurd } from "effect/Function"
import * as Result from "effect/Result"

/**
 * The byte offset of the first ill-formed UTF-8 sequence in `bytes` (the
 * offset of its first byte), or -1 if there is none. Ill-formed is what a
 * `fatal` `TextDecoder` rejects: a byte that can't start a sequence, a
 * lead byte not followed by the continuation bytes it needs, overlong
 * forms, surrogates and code points past U+10FFFF. `complete` says
 * `bytes` is the whole input, so a sequence cut short at the end is
 * ill-formed; otherwise it may go on in later bytes, and is accepted if
 * its bytes so far can start a sequence.
 */
export const firstInvalidUtf8 = (bytes: Uint8Array, complete: boolean): number => {
  const n = bytes.length
  let i = 0
  // progress: every branch either returns or moves i forward by 1 to 4
  while (i < n) {
    const b = bytes[i]!
    if (b < 0x80) {
      i++
      continue
    }
    // continuation bytes needed, and the range of the first one
    let need: number
    let lo = 0x80
    let hi = 0xBF
    if (b >= 0xC2 && b <= 0xDF) need = 1
    else if (b >= 0xE0 && b <= 0xEF) {
      need = 2
      if (b === 0xE0) lo = 0xA0 // overlong
      else if (b === 0xED) hi = 0x9F // surrogates
    } else if (b >= 0xF0 && b <= 0xF4) {
      need = 3
      if (b === 0xF0) lo = 0x90 // overlong
      else if (b === 0xF4) hi = 0x8F // past U+10FFFF
    } else return i
    // progress: k goes from 1 up to need (at most 3)
    for (let k = 1; k <= need; k++) {
      if (i + k >= n) return complete ? i : -1
      const c = bytes[i + k]!
      if (k === 1 ? c < lo || c > hi : c < 0x80 || c > 0xBF) return i
    }
    i += need + 1
  }
  return -1
}

/**
 * Most bytes looked at to tell UTF-8 from windows-1252, from the first
 * non-ASCII byte on, in `"bom-utf16-utf8-1252"` mode.
 */
export const DETECT_BYTES = 64 * 1024

/** The first bytes looked at for UTF-16 without a byte-order mark. */
const UTF16_BYTES = 4096

/** The encoding a byte-order mark names, if `head` starts with one. */
export const bomEncoding = (head: Uint8Array): string | undefined => {
  const n = head.length
  if (n >= 3 && head[0] === 0xEF && head[1] === 0xBB && head[2] === 0xBF) return "utf-8"
  if (n >= 2 && head[0] === 0xFF && head[1] === 0xFE) return "utf-16le"
  if (n >= 2 && head[0] === 0xFE && head[1] === 0xFF) return "utf-16be"
  return undefined
}

/**
 * UTF-16 without a byte-order mark, if every other one of the first
 * {@link UTF16_BYTES} bytes is mostly NUL, as in mostly-ASCII text.
 */
const utf16Encoding = (head: Uint8Array): string | undefined => {
  const sample = Math.min(head.length, UTF16_BYTES) & ~1
  if (sample < 4) return undefined
  let evenZeros = 0
  let oddZeros = 0
  // progress: i += 2 up to `sample`
  for (let i = 0; i < sample; i += 2) {
    if (head[i] === 0) evenZeros++
    if (head[i + 1] === 0) oddZeros++
  }
  const pairs = sample / 2
  if (oddZeros >= pairs * 0.4 && evenZeros <= pairs * 0.05) return "utf-16le"
  if (evenZeros >= pairs * 0.4 && oddZeros <= pairs * 0.05) return "utf-16be"
  return undefined
}

/** The offset of the first non-ASCII byte, or the length if there is none. */
const firstNonAscii = (bytes: Uint8Array): number => {
  const n = bytes.length
  let i = 0
  // progress: i increases up to n
  while (i < n && bytes[i]! < 0x80) i++
  return i
}

/**
 * UTF-8 or windows-1252, for the bytes from the first non-ASCII one on:
 * UTF-8 if the first {@link DETECT_BYTES} of them are valid UTF-8.
 * `complete` says `bytes` goes on to the end of the input (so with fewer
 * bytes than that, a multibyte sequence cut at its end is invalid).
 */
const utf8Or1252 = (bytes: Uint8Array, complete: boolean): string => {
  // with enough bytes the reader chooses before it knows whether more follow
  const invalid = bytes.length < DETECT_BYTES
    ? firstInvalidUtf8(bytes, complete)
    : firstInvalidUtf8(bytes.subarray(0, DETECT_BYTES), false)
  return invalid < 0 ? "utf-8" : "windows-1252"
}

/**
 * Picks an encoding: the one a byte-order mark names, else UTF-16 if every
 * other one of the first bytes is mostly NUL, else UTF-8 or windows-1252
 * by the {@link DETECT_BYTES} bytes from the first non-ASCII one on (both
 * read ASCII the same, so it says nothing about which one it is, and all
 * of it is passed over). `complete` says `bytes` is the whole input. The
 * choice is the one {@link TextInput} makes, for the part of the input
 * given: it needs {@link DETECT_BYTES} bytes after the first non-ASCII one
 * to be sure.
 */
export const detectEncoding = (bytes: Uint8Array, complete: boolean): string =>
  bomEncoding(bytes) ?? utf16Encoding(bytes) ?? utf8Or1252(bytes.subarray(firstNonAscii(bytes)), complete)

/**
 * How the encoding is chosen. A byte-order mark always wins (it is
 * dropped, and its encoding is used). Without one:
 * - `"bom-only"`: `encoding`;
 * - `"bom-utf16-utf8-1252"`: detected, as {@link detectEncoding} says.
 */
export type Detect =
  | { readonly detect: "bom-only"; readonly encoding: string }
  | { readonly detect: "bom-utf16-utf8-1252" }

/**
 * What invalid bytes do: with `fatal: false` they become U+FFFD; with
 * `fatal: true` they are the error `invalid` makes, given the byte offset
 * of the first ill-formed UTF-8 sequence (undefined in other encodings,
 * which the platform validates without saying where) and `before`: in
 * UTF-8, the text of the valid bytes before that sequence that no earlier
 * call returned (so all the text before the error, however the input is
 * split); in other encodings, "".
 */
export type OnInvalid<E> =
  | { readonly fatal: false }
  | { readonly fatal: true; readonly invalid: (offset: number | undefined, before: string) => E }

/** Invalid bytes, as {@link OnInvalid} is given them. */
interface Invalid {
  readonly offset: number | undefined
  readonly before: string
}

/**
 * How decoded bytes are checked: not at all (`fatal: false`), or by the
 * platform's fatal decoder, which only says so by throwing. For UTF-8 the
 * validator then finds where the first invalid sequence starts; valid
 * input never runs it.
 */
type Check =
  | { readonly _tag: "None" }
  | { readonly _tag: "Utf8" }
  | { readonly _tag: "Platform" }

/**
 * Where a {@link TextInput} is:
 * - `Starting`: holding the first bytes back, for a byte-order mark and UTF-16;
 * - `Ascii`: neither, and only ASCII so far, handed on as it comes: UTF-8
 *   or windows-1252 is still open;
 * - `Choosing`: holding back the bytes from the first non-ASCII one on,
 *   until there are enough to choose between the two;
 * - `Decoding`: decoding with the chosen encoding.
 */
type Phase =
  | Held<"Starting">
  | { readonly _tag: "Ascii" }
  | Held<"Choosing">
  | Decoding

interface Held<Tag extends string> {
  readonly _tag: Tag
  readonly parts: Array<Uint8Array>
  bytes: number
}

interface Decoding {
  readonly _tag: "Decoding"
  readonly decoder: TextDecoder
  readonly check: Check
}

const NOTHING: Result.Result<string, never> = Result.succeed("")

/** Reads the valid UTF-8 before an invalid sequence, on the failure path only; keeps every U+FEFF, as the chosen decoder does. */
const prefixDecoder = new TextDecoder("utf-8", { ignoreBOM: true })

/** Reads ASCII: its text is as long as the bytes only if they are all ASCII. */
const asciiDecoder = new TextDecoder("utf-8", { fatal: true, ignoreBOM: true })

/** The text of `bytes` if they are all ASCII. */
const asciiText = (bytes: Uint8Array): string | undefined => {
  try {
    // valid UTF-8 has fewer UTF-16 units than bytes as soon as one byte isn't ASCII
    const text = asciiDecoder.decode(bytes)
    return text.length === bytes.length ? text : undefined
  } catch {
    return undefined
  }
}

/**
 * Feeds bytes in, gets text out, incrementally. Bytes are held back only
 * while they are needed to choose the encoding: the first 3, the longest
 * byte-order mark, or {@link UTF16_BYTES} when detecting; then, when
 * detecting, {@link DETECT_BYTES} from the first non-ASCII byte on (or
 * what there is, if the input ends before). The choice depends on the
 * bytes only, never on how they are split. A leading UTF-8 mark is dropped
 * here, not by `TextDecoder`: when a UTF-8 decoder's first call ends
 * inside a character, some decoders also drop a U+FEFF right after it, so
 * the text would depend on how the input is split. UTF-16 decoders drop
 * their own mark.
 */
export class TextInput<E = never> {
  private phase: Phase = { _tag: "Starting", parts: [], bytes: 0 }
  private readonly detect: Detect
  private readonly onInvalid: OnInvalid<E>
  /** Bytes decoded so far, a dropped byte-order mark included. */
  private consumed = 0
  /** The last (at most 3) bytes given to the chosen decoder, a byte-order mark left out: where a UTF-8 sequence cut at a chunk's end starts. */
  private tail: Uint8Array = new Uint8Array(0)

  /** Whether text is handed on as a copy: see {@link copiesDecoded}. */
  private readonly copy: boolean

  /** `copy` defaults to what {@link copiesDecoded} says about this runtime. */
  constructor(options: Detect & OnInvalid<E> & { readonly copy?: boolean }) {
    this.detect = options.detect === "bom-only"
      ? { detect: "bom-only", encoding: options.encoding }
      : { detect: "bom-utf16-utf8-1252" }
    this.onInvalid = options.fatal ? { fatal: true, invalid: options.invalid } : { fatal: false }
    this.copy = options.copy ?? COPY_DECODED
  }

  /** Decodes a chunk: the text available so far, or the error for invalid bytes. */
  push(bytes: Uint8Array): Result.Result<string, E> {
    return this.result(this.step(bytes, false))
  }

  /** Flushes at the end of the input: an incomplete trailing sequence is U+FFFD, or the error. */
  end(): Result.Result<string, E> {
    return this.result(this.step(new Uint8Array(0), true))
  }

  private result(out: Result.Result<string, Invalid>): Result.Result<string, E> {
    const onInvalid = this.onInvalid
    if (Result.isSuccess(out)) {
      return this.copy && out.success.length >= 2
        ? Result.succeed(flatCopy(out.success))
        : out as Result.Result<string, never>
    }
    // only a fatal decoder fails
    return onInvalid.fatal
      ? Result.fail(onInvalid.invalid(out.failure.offset, out.failure.before))
      : out as Result.Result<string, never>
  }

  private step(bytes: Uint8Array, last: boolean): Result.Result<string, Invalid> {
    const phase = this.phase
    switch (phase._tag) {
      case "Starting": {
        const head = hold(phase, bytes, this.detect.detect === "bom-only" ? 3 : UTF16_BYTES, last)
        return head === undefined ? NOTHING : this.start(head, last)
      }
      case "Ascii":
        return this.ascii(bytes, last)
      case "Choosing": {
        const held = hold(phase, bytes, DETECT_BYTES, last)
        return held === undefined ? NOTHING : this.decode(this.begin(utf8Or1252(held, last)), held, last)
      }
      case "Decoding":
        return this.decode(phase, bytes, last)
      default:
        return absurd(phase)
    }
  }

  /**
   * Leaves the start of the input, held back as `head`. A UTF-8 byte-order
   * mark is dropped here: its bytes count as decoded, so error offsets
   * stay offsets into the input (and it can't start a sequence cut at a
   * chunk's end).
   */
  private start(head: Uint8Array, last: boolean): Result.Result<string, Invalid> {
    const bom = bomEncoding(head)
    if (bom === "utf-8") {
      this.consumed = 3
      return this.decode(this.begin(bom), head.subarray(3), last)
    }
    const encoding = bom ?? (this.detect.detect === "bom-only" ? this.detect.encoding : utf16Encoding(head))
    if (encoding !== undefined) return this.decode(this.begin(encoding), head, last)
    this.phase = { _tag: "Ascii" }
    return this.ascii(head, last)
  }

  /** Hands ASCII on; from the first other byte on, holds the bytes back or, if there are enough, chooses the encoding. */
  private ascii(bytes: Uint8Array, last: boolean): Result.Result<string, Invalid> {
    const all = asciiText(bytes)
    if (all !== undefined) {
      this.consumed += bytes.length
      return Result.succeed(all)
    }
    const at = firstNonAscii(bytes)
    const before = asciiDecoder.decode(bytes.subarray(0, at))
    this.consumed += at
    this.phase = { _tag: "Choosing", parts: [], bytes: 0 }
    return Result.mapBoth(this.step(bytes.subarray(at), last), {
      onSuccess: (text) => before + text,
      onFailure: (invalid) => ({ offset: invalid.offset, before: before + invalid.before })
    })
  }

  /** Starts decoding with `encoding`. */
  private begin(encoding: string): Decoding {
    const check: Check = !this.onInvalid.fatal
      ? { _tag: "None" }
      : { _tag: encoding === "utf-8" ? "Utf8" : "Platform" }
    // UTF-8 keeps every U+FEFF (ignoreBOM: true), as `start` drops its mark;
    // other decoders drop a leading mark of their own encoding
    const utf8 = encoding === "utf-8"
    const decoder = new TextDecoder(encoding, { fatal: check._tag !== "None", ignoreBOM: utf8 })
    const phase: Decoding = { _tag: "Decoding", decoder, check }
    this.phase = phase
    return phase
  }

  /** Decodes `bytes` (and flushes, if `last`), checked as the phase says. */
  private decode(
    phase: Decoding,
    bytes: Uint8Array,
    last: boolean
  ): Result.Result<string, Invalid> {
    const { check, decoder } = phase
    switch (check._tag) {
      case "None":
        return Result.succeed(decodeAll(decoder, bytes, last))
      case "Platform":
        try {
          return Result.succeed(decodeAll(decoder, bytes, last))
        } catch {
          return Result.fail({ offset: undefined, before: "" })
        }
      case "Utf8": {
        let text: string
        try {
          text = decodeAll(decoder, bytes, last)
        } catch {
          // the decoder threw, so the validator finds an invalid sequence
          const at = this.invalidAt(bytes, last)
          return Result.fail({ offset: at < 0 ? undefined : at, before: this.validBefore(bytes, at) })
        }
        this.advance(bytes)
        return Result.succeed(text)
      }
      default:
        return absurd(check)
    }
  }

  /**
   * The byte offset in the input of the first ill-formed UTF-8 sequence in
   * the bytes before `bytes` and `bytes` itself, or -1. The bytes before
   * were valid as far as they went, so only a sequence they left
   * unfinished can go wrong: it starts in the last 3 bytes (`tail`), at
   * its first byte that isn't a continuation byte.
   */
  private invalidAt(bytes: Uint8Array, complete: boolean): number {
    const tail = this.tail
    let from = 0
    // progress: from increases up to tail.length (at most 3)
    while (from < tail.length && (tail[from]! & 0xC0) === 0x80) from++
    const carried = tail.subarray(from)
    const at = firstInvalidUtf8(carried.length === 0 ? bytes : concat([carried, bytes], carried.length + bytes.length), complete)
    return at < 0 ? -1 : this.consumed - carried.length + at
  }

  /**
   * The text of the bytes before the invalid sequence at input offset `at`
   * that no earlier call returned: a sequence the bytes before `bytes` left
   * unfinished, then `bytes` up to `at`. All of them are valid, and they end
   * where a sequence starts. Empty when the invalid sequence is that
   * unfinished one (it starts before `bytes`).
   */
  private validBefore(bytes: Uint8Array, at: number): string {
    if (at < this.consumed) return ""
    const pending = unfinished(this.tail)
    const valid = bytes.subarray(0, at - this.consumed)
    return prefixDecoder.decode(pending.length === 0 ? valid : concat([pending, valid], pending.length + valid.length))
  }

  /** Counts `bytes` as decoded, and keeps the last 3 decoded bytes. */
  private advance(bytes: Uint8Array): void {
    const n = bytes.length
    this.consumed += n
    if (n >= 3) this.tail = bytes.subarray(n - 3)
    else if (n > 0) {
      const joined = concat([this.tail, bytes], this.tail.length + n)
      this.tail = joined.subarray(Math.max(0, joined.length - 3))
    }
  }
}

const EMPTY = new Uint8Array(0)

/**
 * Whether a runtime whose `navigator.userAgent` is `userAgent` gets the
 * decoded text as a copy made in JavaScript: only Chromium-based browsers
 * (Chrome, Edge, Opera, Samsung Internet, Android WebView, Electron), whose
 * user agent names "Chrome/".
 *
 * There, `TextDecoder` returns a string that points at the browser's own
 * buffer (a V8 external string), and the tokenizers' `charCodeAt` reads it
 * about 7 times slower than a string made in JavaScript: about 5.9 against
 * 0.8 ns per character over a 64 KiB piece. They read most characters of
 * each piece, so the copy, about 3 µs per 64 KiB piece, makes CSV and XLSX
 * reads there 4 to 16% faster (where they skip a long run with `indexOf`,
 * the copy is pure cost: a few ms per 20 MB). Node and Bun read decoded
 * strings as fast as any, and Firefox gains nothing from a copy that costs
 * it over 10 times as much, so elsewhere a copy would only cost time.
 *
 * Nothing a script can see tells such a string apart, and no copy is cheap
 * in every engine, hence the user agent. A browser that hides "Chrome/"
 * misses the gain and reads as before; one that names it falsely gets the
 * same text, at the cost of the copy.
 */
export const copiesDecoded = (userAgent: unknown): boolean => typeof userAgent === "string" && userAgent.includes("Chrome/")

const COPY_DECODED = copiesDecoded((globalThis as { readonly navigator?: { readonly userAgent?: unknown } }).navigator?.userAgent)

/**
 * A flat copy of `text` (at least 2 characters long): a join of two parts
 * writes both into one new string. A join of one part hands back the same
 * string, and `+` makes a pair of the parts that V8 reads more slowly.
 */
const flatCopy = (text: string): string => [text.slice(0, 1), text.slice(1)].join("")

/**
 * The bytes of the UTF-8 sequence that valid UTF-8 ending in `tail` (its
 * last 3 bytes) leaves unfinished, or none: from the last byte that isn't
 * a continuation byte, if the sequence it starts needs more bytes.
 */
const unfinished = (tail: Uint8Array): Uint8Array => {
  // progress: i goes down from tail.length - 1 to 0
  for (let i = tail.length - 1; i >= 0; i--) {
    const b = tail[i]!
    if ((b & 0xC0) === 0x80) continue
    const length = b >= 0xF0 ? 4 : b >= 0xE0 ? 3 : b >= 0xC0 ? 2 : 1
    return i + length > tail.length ? tail.subarray(i) : EMPTY
  }
  return EMPTY
}

/** `bytes` decoded in stream mode, then the decoder flushed if `last`. */
const decodeAll = (decoder: TextDecoder, bytes: Uint8Array, last: boolean): string => {
  const text = bytes.length === 0 ? "" : decoder.decode(bytes, { stream: true })
  return last ? text + decoder.decode() : text
}

/** Adds `bytes` to the held ones: all of them once there are `enough`, or at the end of the input. */
const hold = (held: Held<string>, bytes: Uint8Array, enough: number, last: boolean): Uint8Array | undefined => {
  held.parts.push(bytes)
  held.bytes += bytes.length
  return held.bytes < enough && !last ? undefined : concat(held.parts, held.bytes)
}

const concat = (parts: ReadonlyArray<Uint8Array>, total: number): Uint8Array => {
  if (parts.length === 1) return parts[0]!
  const out = new Uint8Array(total)
  let offset = 0
  // progress: one part per iteration
  for (const part of parts) {
    out.set(part, offset)
    offset += part.length
  }
  return out
}
