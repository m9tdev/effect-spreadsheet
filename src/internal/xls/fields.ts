/**
 * The string forms BIFF8 and BIFF5 records use, and the text decoding of
 * the workbook's code page.
 *
 * @internal
 */
import { compressed, utf16 } from "../biff/cursor.ts"
import { ok, type StringFailure, type StringRead, tooLongString, TRUNCATED } from "../binary/layout.ts"

/**
 * Text decoding for the workbook's code page (CODEPAGE record). BIFF5
 * strings are bytes in this code page; BIFF8 strings are UTF-16 (or its
 * low bytes) whatever it says. Code pages `TextDecoder` doesn't know (the
 * DOS ones, 437 and 850, are the common case) fall back to windows-1252.
 */
export const codepageLabel = (codepage: number): string => {
  if (codepage >= 1250 && codepage <= 1258) return `windows-${codepage}`
  if (codepage >= 28591 && codepage <= 28606) return `iso-8859-${codepage - 28590}`
  switch (codepage) {
    case 1200: return "utf-16le"
    case 1201: return "utf-16be"
    case 65001: return "utf-8"
    case 874: return "windows-874"
    case 932: return "shift_jis"
    case 936: return "gbk"
    case 949: return "euc-kr"
    case 950: return "big5"
    case 866: return "ibm866"
    case 20866: return "koi8-r"
    case 21866: return "koi8-u"
    case 10000:
    case 32768: return "macintosh"
    default: return "windows-1252"
  }
}

/**
 * A decoder for an encoding label, or windows-1252 when the runtime doesn't
 * have that encoding (`TextDecoder` throws on unknown labels; runtimes
 * without full ICU lack the East Asian ones).
 */
export const textDecoder = (label: string): TextDecoder => {
  try {
    return new TextDecoder(label)
  } catch {
    return new TextDecoder("windows-1252")
  }
}

export interface Text {
  /** BIFF8 (UTF-16 strings) or BIFF5 (code-page strings). */
  readonly biff8: boolean
  readonly decoder: TextDecoder
  readonly maxLength: number
}

/*
 * Little-endian reads in a string's header, at offsets the caller checked
 * against the data's length (a string sits at a variable offset in its
 * record, so it checks its own bounds rather than a declared layout's).
 */
const u8At = (data: Uint8Array, at: number): number => data[at]!
const u16At = (data: Uint8Array, at: number): number => data[at]! | (data[at + 1]! << 8)
const u32At = (data: Uint8Array, at: number): number => (u16At(data, at) | (u16At(data, at + 2) << 16)) >>> 0

/** The characters of a BIFF8 string, 16-bit when `wide`, else 8-bit (UTF-16 low bytes). */
const chars8 = (bytes: Uint8Array, wide: boolean): string => (wide ? utf16.decode(bytes) : compressed(bytes))

/** Where the string `measure` checked lies: its characters (`chars` to `charsEnd`, 16-bit when `wide`) and its end. */
interface Extent {
  chars: number
  charsEnd: number
  end: number
  wide: boolean
}

/** The last string `measure` checked: one shared scratch, read right after the call. */
const extent: Extent = { chars: 0, charsEnd: 0, end: 0, wide: false }

/**
 * Checks the string at `at` (see `readString`) without decoding it, and
 * puts where it lies in `extent`: `Truncated` if it runs past the data,
 * `TooLong` with its character count if that is over the limit, else
 * undefined. Each check comes in the order the fields are read: a count
 * over the limit is found before the characters, and a cut header before
 * the count is looked at.
 */
const measure = (data: Uint8Array, at: number, text: Text, countBytes: 1 | 2): StringFailure | undefined => {
  if (at > data.length) return TRUNCATED
  const left = data.length - at
  if (text.biff8) {
    if (countBytes === 2) {
      // cch u16, flags u8, then cRun u16 and cbExtRst u32 when the flags say so
      if (left < 3) return TRUNCATED
      const count = u16At(data, at)
      const flags = u8At(data, at + 2)
      const rich = (flags & 0x08) !== 0
      const ext = (flags & 0x04) !== 0
      const header = 3 + (rich ? 2 : 0) + (ext ? 4 : 0)
      if (left < header) return TRUNCATED
      const runs = rich ? u16At(data, at + 3) : 0
      const extSize = ext ? u32At(data, at + header - 4) : 0
      if (count > text.maxLength) return tooLongString(count)
      const wide = (flags & 0x01) !== 0
      const charsEnd = at + header + count * (wide ? 2 : 1)
      const end = charsEnd + runs * 4 + extSize
      if (end > data.length) return TRUNCATED
      extent.chars = at + header
      extent.charsEnd = charsEnd
      extent.end = end
      extent.wide = wide
      return undefined
    }
    // ShortXLUnicodeString: u8 count, flags, characters
    if (left < 2) return TRUNCATED
    const count = u8At(data, at)
    if (count > text.maxLength) return tooLongString(count)
    const wide = (u8At(data, at + 1) & 0x01) !== 0
    const end = at + 2 + count * (wide ? 2 : 1)
    if (end > data.length) return TRUNCATED
    extent.chars = at + 2
    extent.charsEnd = end
    extent.end = end
    extent.wide = wide
    return undefined
  }
  if (left < countBytes) return TRUNCATED
  const count = countBytes === 1 ? u8At(data, at) : u16At(data, at)
  if (count > text.maxLength) return tooLongString(count)
  const end = at + countBytes + count
  if (end > data.length) return TRUNCATED
  extent.chars = at + countBytes
  extent.charsEnd = end
  extent.end = end
  extent.wide = false
  return undefined
}

/**
 * A BIFF8 XLUnicodeString (u16 count, flags, optional run count and
 * phonetic block size, characters, then the run and phonetic data) or
 * ShortXLUnicodeString (u8 count, flags, characters), or a BIFF5 string (u16
 * or u8 count, code-page bytes) at `at`, within one record's data. Returns
 * the text and the offset after it; `Truncated` if it runs past the data,
 * `TooLong` with its character count if that is over the limit (see
 * `measure`, which checks it first).
 */
export const readString = (data: Uint8Array, at: number, text: Text, countBytes: 1 | 2): StringRead => {
  const failed = measure(data, at, text, countBytes)
  if (failed !== undefined) return failed
  const chars = data.subarray(extent.chars, extent.charsEnd)
  return ok(text.biff8 ? chars8(chars, extent.wide) : codePageText(chars, text.decoder), extent.end)
}

/**
 * The encodings among `codepageLabel`'s (as `TextDecoder.encoding` names
 * them) in which every byte is one character.
 */
const SINGLE_BYTE = new Set([
  "windows-874", "windows-1250", "windows-1251", "windows-1252", "windows-1253", "windows-1254", "windows-1255", "windows-1256",
  "windows-1257", "windows-1258", "iso-8859-2", "iso-8859-3", "iso-8859-4", "iso-8859-5", "iso-8859-6", "iso-8859-7", "iso-8859-8",
  "iso-8859-10", "iso-8859-13", "iso-8859-14", "iso-8859-15", "iso-8859-16", "ibm866", "koi8-r", "koi8-u", "macintosh"
])

/** Every byte value, in order. */
const ALL_BYTES = Uint8Array.from({ length: 256 }, (_, k) => k)

/**
 * The character of each byte in a single-byte encoding, by encoding name
 * (`undefined`: not a single-byte one), each made once: the decoder's own
 * reading of every byte value.
 */
const byteTables = new Map<string, ReadonlyArray<number> | undefined>()

const byteTable = (decoder: TextDecoder): ReadonlyArray<number> | undefined => {
  const name = decoder.encoding
  if (byteTables.has(name)) return byteTables.get(name)
  let table: Array<number> | undefined
  if (SINGLE_BYTE.has(name)) {
    const text = decoder.decode(ALL_BYTES)
    // one character per byte, as these encodings decode
    if (text.length === 256) table = Array.from(text, (c) => c.charCodeAt(0))
  }
  byteTables.set(name, table)
  return table
}

/** The decoder `codePageText` looked up last, and its byte table. */
let lastDecoder: TextDecoder | undefined
let lastTable: ReadonlyArray<number> | undefined

/**
 * The shortest string of code-page bytes `codePageText` hands to the
 * decoder rather than putting it together from its byte table: in Node and
 * Deno a `TextDecoder` call costs 0.2 to 0.5 microseconds for a short
 * string of a single-byte code page, several times a table lookup per byte
 * and `String.fromCharCode`. In Bun every string goes to the decoder, as
 * Bun's is faster than the table there.
 */
const DECODER_BYTES = (globalThis as { readonly Bun?: unknown }).Bun === undefined ? 64 : 0

/** The character codes of one short string, by its length, as `decodeWide` keeps them: each overwritten whole before use. */
const codesByLength: Array<Array<number> | undefined> = []

/**
 * A BIFF5 string's bytes, in the workbook's code page, as text: what
 * `decoder` gives. A short string in a single-byte code page is put
 * together from that code page's byte table instead.
 */
const codePageText = (bytes: Uint8Array, decoder: TextDecoder): string => {
  if (decoder !== lastDecoder) {
    lastDecoder = decoder
    lastTable = byteTable(decoder)
  }
  const table = lastTable
  const n = bytes.length
  if (table === undefined || n >= DECODER_BYTES) return decoder.decode(bytes)
  const codes = (codesByLength[n] ??= new Array<number>(n).fill(0))
  // progress: k increases by one up to n
  for (let k = 0; k < n; k++) codes[k] = table[bytes[k]!]!
  return String.fromCharCode.apply(null, codes)
}

/** How `readString` would fail on the string at `at`, found without decoding it; undefined if it would read. */
export const stringFailure = (data: Uint8Array, at: number, text: Text, countBytes: 1 | 2): StringFailure | undefined =>
  measure(data, at, text, countBytes)
