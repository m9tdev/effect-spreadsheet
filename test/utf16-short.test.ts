import fc from "fast-check"
import { afterEach, describe, expect, it, vi } from "vitest"
import { decodeWide, DECODER_UNITS, utf16 } from "../src/internal/biff/cursor.ts"
import { readWideString } from "../src/internal/biff12/fields.ts"

/** The reference: what a UTF-16LE decoder that keeps a byte-order mark gives. */
const reference = new TextDecoder("utf-16le", { ignoreBOM: true })

/** `units` as UTF-16LE bytes, starting `offset` bytes into a larger buffer (so the view can be unaligned). */
const bytesOf = (units: ReadonlyArray<number>, offset = 0): Uint8Array => {
  const buffer = new Uint8Array(offset + 2 * units.length + 3).fill(0xEE)
  units.forEach((unit, k) => {
    buffer[offset + 2 * k] = unit & 0xFF
    buffer[offset + 2 * k + 1] = unit >> 8
  })
  return buffer.subarray(offset, offset + 2 * units.length)
}
const unitsOf = (text: string): Array<number> => Array.from({ length: text.length }, (_, k) => text.charCodeAt(k))

afterEach(() => {
  vi.restoreAllMocks()
})

describe("short 16-bit strings", () => {
  it("gives the decoder's text for plain characters, at every length around the decoder's", () => {
    // progress: n increases by one up to 40
    for (let n = 0; n <= 40; n++) {
      const units = Array.from({ length: n }, (_, k) => 0x41 + ((n + k) % 26) + (k % 3 === 0 ? 0x3C0 : 0))
      const bytes = bytesOf(units)
      expect(decodeWide(bytes)).toBe(reference.decode(bytes))
      expect(decodeWide(bytes)).toBe(String.fromCharCode(...units))
    }
    expect(decodeWide(new Uint8Array(0))).toBe("")
  })

  it("keeps a U+FEFF that starts the characters, as the decoder does with ignoreBOM", () => {
    expect(decodeWide(bytesOf([0xFEFF, 0x41]))).toBe("\uFEFFA")
    expect(decodeWide(bytesOf([0xFEFF]))).toBe("\uFEFF")
    expect(decodeWide(bytesOf([0xFFFE, 0x41]))).toBe("\uFFFEA")
  })

  it("turns lone surrogates, high or low, at the start, middle or end, into U+FFFD", () => {
    for (const lone of [0xD800, 0xDBFF, 0xDC00, 0xDFFF]) {
      for (const units of [[lone, 0x41, 0x42], [0x41, lone, 0x42], [0x41, 0x42, lone], [lone]]) {
        const bytes = bytesOf(units)
        const want = String.fromCharCode(...units.map((u) => (u === lone ? 0xFFFD : u)))
        expect(decodeWide(bytes)).toBe(want)
        expect(decodeWide(bytes)).toBe(reference.decode(bytes))
      }
    }
    // a low surrogate before its high one is two lone ones
    expect(decodeWide(bytesOf([0xDC00, 0xD800]))).toBe("\uFFFD\uFFFD")
  })

  it("keeps valid surrogate pairs", () => {
    const text = "a\u{1F600}b\u{10FFFF}\u{10000}"
    expect(decodeWide(bytesOf(unitsOf(text)))).toBe(text)
    expect(decodeWide(bytesOf(unitsOf("\u{1F600}")))).toBe("\u{1F600}")
  })

  it("ends an odd number of bytes with U+FFFD, as the decoder does", () => {
    const three = new Uint8Array([0x41, 0x00, 0x42])
    expect(decodeWide(three)).toBe("A\uFFFD")
    expect(decodeWide(three)).toBe(reference.decode(three))
    expect(decodeWide(new Uint8Array([0x41]))).toBe(reference.decode(new Uint8Array([0x41])))
  })

  it("reads views at any offset of their buffer", () => {
    const units = unitsOf("Привет, мир")
    // progress: offset increases by one up to 3
    for (let offset = 0; offset <= 3; offset++) expect(decodeWide(bytesOf(units, offset))).toBe("Привет, мир")
  })

  it("gives each string its own characters when strings of one length follow one another", () => {
    // every unit of the first string differs from the second's, so a unit left over shows
    expect(decodeWide(bytesOf(unitsOf("abcdefgh")))).toBe("abcdefgh")
    expect(decodeWide(bytesOf(unitsOf("ABCDEFGH")))).toBe("ABCDEFGH")
    // a string that went to the decoder halfway leaves its units behind
    expect(decodeWide(bytesOf([0x31, 0x32, 0x33, 0xD800, 0x35, 0x36, 0x37, 0x38]))).toBe("123\uFFFD5678")
    expect(decodeWide(bytesOf(unitsOf("zyxwvuts")))).toBe("zyxwvuts")
  })

  it("puts strings under DECODER_UNITS units together itself and hands longer ones, and those with surrogates, to the decoder", () => {
    const decode = vi.spyOn(utf16, "decode")
    const plain = (n: number) => bytesOf(Array.from({ length: n }, (_, k) => 0x430 + (k % 32)))
    decodeWide(plain(1))
    decodeWide(plain(DECODER_UNITS - 1))
    expect(decode).toHaveBeenCalledTimes(0)
    decodeWide(plain(DECODER_UNITS))
    decodeWide(plain(DECODER_UNITS + 1))
    expect(decode).toHaveBeenCalledTimes(2)
    decodeWide(bytesOf([0x41, 0xDFFF]))
    decodeWide(new Uint8Array([0x41, 0x00, 0x42]))
    expect(decode).toHaveBeenCalledTimes(4)
  })

  it("hands every string to the decoder in Bun, where the decoder is the faster one", async () => {
    const plain = bytesOf(unitsOf("abcd\u0430\u0431"))
    vi.stubGlobal("Bun", {})
    vi.resetModules()
    try {
      const inBun = await import("../src/internal/biff/cursor.ts")
      const decode = vi.spyOn(inBun.utf16, "decode")
      expect(inBun.decodeWide(plain)).toBe("abcd\u0430\u0431")
      expect(decode).toHaveBeenCalledTimes(1)
    } finally {
      vi.unstubAllGlobals()
      vi.resetModules()
    }
  })

  it("gives the decoder's text for any code units, surrogates among them, at any offset", () => {
    const unit = fc.oneof(
      fc.integer({ min: 0, max: 0xFFFF }),
      fc.integer({ min: 0xD7FF, max: 0xE000 }),
      fc.constantFrom(0x0000, 0xFEFF, 0xFFFD, 0xFFFF)
    )
    fc.assert(
      fc.property(fc.array(unit, { maxLength: 2 * DECODER_UNITS }), fc.integer({ min: 0, max: 3 }), (units, offset) => {
        const bytes = bytesOf(units, offset)
        expect(decodeWide(bytes)).toBe(reference.decode(bytes))
      }),
      { numRuns: 2000 }
    )
    fc.assert(
      fc.property(fc.uint8Array({ maxLength: 4 * DECODER_UNITS }), (bytes) => {
        expect(decodeWide(bytes)).toBe(reference.decode(bytes))
      }),
      { numRuns: 1000 }
    )
  })

  it("is what an XLSB wide string reads as", () => {
    // a count of 3 code units, then a lone high surrogate between two letters
    const data = new Uint8Array([3, 0, 0, 0, 0x41, 0x00, 0x00, 0xD8, 0x42, 0x00])
    expect(readWideString(data, 0, 100)).toMatchObject({ value: "A\uFFFDB", end: 10 })
  })
})
