/**
 * How `"auto"` tells UTF-8 from windows-1252: both read ASCII the same, so
 * the choice is made at the first non-ASCII byte, wherever it is, from the
 * 64 KiB that start there. ASCII in front of a text never changes how the
 * text is read, and neither does the way the input is cut into chunks.
 */
import { describe, expect, it } from "@effect/vitest"
import { Effect, Stream } from "effect"
import * as Result from "effect/Result"
import fc from "fast-check"
import * as Csv from "../src/csv/index.ts"
import { TextInput } from "../src/internal/text.ts"
import * as Spreadsheet from "../src/Spreadsheet.ts"
import { chunksOf, csvAoa, enc, splitAt } from "./helpers/run.ts"

const KIB_64 = 64 * 1024

const joined = (...parts: ReadonlyArray<Uint8Array>): Uint8Array => {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0))
  let at = 0
  for (const part of parts) {
    out.set(part, at)
    at += part.length
  }
  return out
}

/** `length` bytes of ASCII: lines of 7 characters, then a last line of the bytes left over. */
const ascii = (length: number): Uint8Array => enc("abc,def\n".repeat(length / 8 + 1).slice(0, length))

/** The text `"auto"` gives for the pieces, decoded one after the other. */
const auto = (pieces: ReadonlyArray<Uint8Array>): string => {
  const input = new TextInput({ detect: "bom-utf16-utf8-1252", fatal: false })
  let text = ""
  for (const piece of pieces) text += Result.merge(input.push(piece))
  return text + Result.merge(input.end())
}

/** Whether two long texts are the same, and else where they part (a diff of 64 KiB strings takes minutes). */
const difference = (actual: string, expected: string): string | undefined => {
  if (actual === expected) return undefined
  let at = 0
  while (actual[at] === expected[at]) at++
  return `at ${at}: ${JSON.stringify(actual.slice(at, at + 20))}, not ${JSON.stringify(expected.slice(at, at + 20))}`
}

// "é,€\nñ" and "é,😀\nñ": the first character is what the choice is made on
const windows1252 = new Uint8Array([0xE9, 0x2C, 0x80, 0x0A, 0xF1])
const bodies: ReadonlyArray<[string, Uint8Array, string]> = [
  ["windows-1252", windows1252, "é,€\nñ"],
  ["UTF-8, a 2-byte character first", enc("é,😀\nñ"), "é,😀\nñ"],
  ["UTF-8, a 3-byte character first", enc("€,😀\nñ"), "€,😀\nñ"],
  ["UTF-8, a 4-byte character first", enc("😀,€\nñ"), "😀,€\nñ"]
]

/** Offsets just before, at and just after each multiple of 64 KiB, the 4096 bytes UTF-16 is looked for in, and far away. */
const offsets = [
  ...[4096, KIB_64, 2 * KIB_64].flatMap((edge) => Array.from({ length: 11 }, (_, i) => edge - 5 + i)),
  1_000_003
]

describe("csv: UTF-8 or windows-1252", () => {
  it("the first non-ASCII byte decides, wherever it is: the rows of a Uint8Array and of a stream", async () => {
    for (const [name, body, text] of bodies) {
      for (const at of [KIB_64 - 1, KIB_64, KIB_64 + 1, 1_000_000]) {
        const bytes = joined(ascii(at - 2), enc("\n,"), body)
        const lines = text.split("\n").map((line) => line.split(","))
        const expected = [[undefined, ...lines[0]!], lines[1]]
        for (const input of [bytes, Stream.fromIterable(chunksOf(bytes, 1000)), Stream.make(bytes.subarray(0, at + 1), bytes.subarray(at + 1))]) {
          const rows = await csvAoa(input)
          expect(rows.length, `${name} at ${at}`).toBe(Math.ceil((at - 2) / 8) + 2)
          expect(rows.slice(-2), `${name} at ${at}`).toEqual(expected)
        }
      }
    }
  })

  it("the same text at every offset near an edge, cut anywhere near the edge and the first non-ASCII byte", () => {
    for (const [name, body, text] of bodies) {
      for (const at of offsets) {
        const prefix = ascii(at)
        const bytes = joined(prefix, body)
        const expected = new TextDecoder().decode(prefix) + text
        const edge = Math.round(at / KIB_64) * KIB_64
        const cuts = [...new Set([edge, at].flatMap((c) => [-4, -3, -2, -1, 0, 1, 2, 3, 4].map((d) => c + d)))]
        expect(difference(auto([bytes]), expected), `${name} at ${at}, whole`).toBeUndefined()
        for (const cut of cuts) {
          expect(difference(auto(splitAt(bytes, [cut])), expected), `${name} at ${at}, cut at ${cut}`).toBeUndefined()
          expect(difference(auto(splitAt(bytes, [cut, cut + 1, cut + 2])), expected), `${name} at ${at}, cut at ${cut} to ${cut + 2}`).toBeUndefined()
        }
      }
    }
  })

  it("any bytes read the same behind any length of ASCII, cut anywhere", () => {
    // bytes that are UTF-8 often enough, and windows-1252 often enough
    const part = fc.constantFrom("é", "€", "😀", "a", ",", "\n", "\uFEFF").map(enc)
    const stray = fc.constantFrom(0x80, 0xBF, 0xC3, 0xE2, 0xE9, 0xF0, 0xFF).map((b) => new Uint8Array([b]))
    const body = fc.array(fc.oneof({ weight: 6, arbitrary: part }, { weight: 1, arbitrary: stray }), { maxLength: 12 }).map((parts) => joined(...parts))
    const near = (edge: number) => fc.integer({ min: edge - 12, max: edge + 12 })
    fc.assert(
      fc.property(
        fc.oneof(near(12), near(4096), near(KIB_64), near(2 * KIB_64)),
        body,
        fc.array(fc.tuple(fc.boolean(), fc.integer({ min: -40, max: 40 })), { maxLength: 6 }),
        (at, body, cuts) => {
          fc.pre(at > 0) // a byte-order mark is one only at the start
          const prefix = ascii(at)
          const bytes = joined(prefix, body)
          let expected: string
          try {
            expected = new TextDecoder("utf-8", { fatal: true, ignoreBOM: true }).decode(bytes)
          } catch {
            expected = new TextDecoder("windows-1252").decode(bytes)
          }
          const pieces = splitAt(bytes, cuts.map(([start, d]) => (start ? at : KIB_64) + d))
          expect(difference(auto(pieces), expected)).toBeUndefined()
        }
      ),
      { numRuns: 1000 }
    )
  })

  it("64 KiB from the first non-ASCII byte are looked at: an invalid byte in them means windows-1252, one after them is U+FFFD", () => {
    for (const at of [0, 1, 5000, KIB_64 - 1, KIB_64, 100_001]) {
      // é in UTF-8, ASCII up to `last`, then é in windows-1252, all counted from the first é
      const input = (last: number) => joined(ascii(at), enc("é"), ascii(last - 2), windows1252)
      const text = (last: number, first: string, rest: string) =>
        new TextDecoder().decode(ascii(at)) + first + new TextDecoder().decode(ascii(last - 2)) + rest
      const cases: ReadonlyArray<[number, string, string]> = [
        [KIB_64 - 2, "Ã©", "é,€\nñ"],
        // the last byte could start a character that goes on after it
        [KIB_64 - 1, "é", "\uFFFD,\uFFFD\n\uFFFD"],
        [KIB_64, "é", "\uFFFD,\uFFFD\n\uFFFD"],
        [KIB_64 + 1, "é", "\uFFFD,\uFFFD\n\uFFFD"]
      ]
      for (const [last, first, rest] of cases) {
        const bytes = input(last)
        const expected = text(last, first, rest)
        expect(difference(auto([bytes]), expected), `${at} + ${last}`).toBeUndefined()
        for (const cut of [at, at + 1, at + last - 1, at + last, at + last + 1, at + last + 2]) {
          expect(difference(auto(splitAt(bytes, [cut])), expected), `${at} + ${last}, cut at ${cut}`).toBeUndefined()
        }
        expect(difference(auto(chunksOf(bytes, 4097)), expected), `${at} + ${last}, chunks of 4097`).toBeUndefined()
      }
    }
  })

  it("a UTF-8 character across the end of those 64 KiB is read whole", () => {
    for (const character of ["é", "€", "😀"]) {
      for (let before = 1; before <= 4; before++) {
        const text = `é${"a".repeat(KIB_64 - 2 - before)}${character},ñ`
        const bytes = joined(ascii(KIB_64 + 9), enc(text))
        const expected = new TextDecoder().decode(ascii(KIB_64 + 9)) + text
        const end = KIB_64 + 9 + KIB_64
        for (const cut of [end - 4, end - 3, end - 2, end - 1, end, end + 1, end + 2]) {
          expect(difference(auto(splitAt(bytes, [cut])), expected), `${character}, ${before} before, cut at ${cut}`).toBeUndefined()
        }
      }
    }
  })

  it("a byte-order mark still decides alone, however far the first other non-ASCII byte is", async () => {
    const mark = new Uint8Array([0xEF, 0xBB, 0xBF])
    const rows = await csvAoa(joined(mark, enc("first\n"), ascii(80_000), enc("\n"), windows1252))
    expect(rows[0]).toEqual(["first"])
    expect(rows.slice(-2)).toEqual([["\uFFFD", "\uFFFD"], ["\uFFFD"]])
  })

  it("a requested encoding is used, whatever the bytes are", async () => {
    const late = joined(ascii(80_000), enc("\n"), windows1252)
    expect((await csvAoa(late, { encoding: "utf-8" })).slice(-2)).toEqual([["\uFFFD", "\uFFFD"], ["\uFFFD"]])
    const utf8 = joined(ascii(80_000), enc("\né,ñ"))
    expect((await csvAoa(utf8, { encoding: "windows-1252" })).at(-1)).toEqual(["Ã©", "Ã±"])
  })

  it("UTF-16 without a mark is still found by its first bytes, with the first non-ASCII character past 64 KiB", async () => {
    const text = new TextDecoder().decode(ascii(80_000)) + "\né,😀\nñ"
    for (const littleEndian of [true, false]) {
      const bytes = new Uint8Array(text.length * 2)
      const view = new DataView(bytes.buffer)
      for (let i = 0; i < text.length; i++) view.setUint16(2 * i, text.charCodeAt(i), littleEndian)
      for (const size of [1, 4095, 4096, 4097, KIB_64, bytes.length]) {
        expect(difference(auto(chunksOf(bytes, size)), text), `chunks of ${size}`).toBeUndefined()
      }
      expect((await csvAoa(bytes)).slice(-2)).toEqual([["é", "😀"], ["ñ"]])
    }
  })

  it("rows of ASCII come out as they are read, not once a non-ASCII byte or the end is reached", async () => {
    // the stream fails after 100 000 bytes: the rows before that are out, so nothing holds ASCII back
    let rows = 0
    const input = Stream.concat(Stream.fromIterable(chunksOf(ascii(100_000), 1000)), Stream.fail("cut" as const))
    const error = await Effect.runPromise(Effect.flip(Stream.runForEach(Csv.rows(input), () => Effect.sync(() => void rows++))))
    expect(error).toBe("cut")
    expect(rows).toBe(100_000 / 8)
  })

  it("format detection reads the text as the reader does", async () => {
    // a no-break space in UTF-8, then a page: HTML, unless the bytes after it say windows-1252 ("Â", then a space)
    const page = joined(enc("\u00A0<html><body>\n"), ascii(20_000))
    const format = (bytes: Uint8Array) => Effect.runPromise(Spreadsheet.detectFormat(bytes))
    expect(await format(page)).toBe("html")
    expect(await format(joined(page, windows1252))).toBe("csv")
    expect((await csvAoa(joined(page, windows1252)))[0]).toEqual(["Â\u00A0<html><body>"])
    // a character cut at the end of the file: windows-1252, but not once the reader has its 64 KiB
    for (const [size, name, first] of [[KIB_64 - 1, "csv", "Â"], [KIB_64, "html", ""], [KIB_64 + 1, "html", ""]] as const) {
      const cut = joined(page, ascii(size - page.length - 1), new Uint8Array([0xC3]))
      expect(cut.length).toBe(size)
      expect(await format(cut), `${size} bytes`).toBe(name)
      expect((await csvAoa(cut))[0], `${size} bytes`).toEqual([`${first}\u00A0<html><body>`])
    }
    // the 64 KiB start at the no-break space (byte 10), not at the start of the file: they reach the é at byte 65 541
    const start = enc("\n".repeat(10) + "\u00A0<html><body>\n")
    const later = joined(start, ascii(KIB_64 + 5 - start.length), new Uint8Array([0xE9]), ascii(1000))
    expect(later[KIB_64 + 5]).toBe(0xE9)
    expect(await format(later)).toBe("csv")
    expect((await csvAoa(later))[10]).toEqual(["Â\u00A0<html><body>"])
    // too far for the reader to look at
    const long = joined(enc("\u00A0<html><body>\n"), ascii(KIB_64), windows1252)
    expect(await format(long)).toBe("html")
    expect((await csvAoa(long))[0]).toEqual(["\u00A0<html><body>"])
  })
})
