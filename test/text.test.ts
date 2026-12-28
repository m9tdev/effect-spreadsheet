import * as Result from "effect/Result"
import fc from "fast-check"
import { describe, expect, it } from "vitest"
import { bomEncoding, copiesDecoded, detectEncoding, firstInvalidUtf8, TextInput } from "../src/internal/text.ts"

/** Whether a fatal `TextDecoder` accepts `bytes` (in stream mode unless `complete`). */
const platformValid = (bytes: Uint8Array, complete: boolean): boolean => {
  try {
    new TextDecoder("utf-8", { fatal: true }).decode(bytes, { stream: !complete })
    return true
  } catch {
    return false
  }
}

const lenient = (bytes: Uint8Array): string => new TextDecoder("utf-8").decode(bytes)

/**
 * Bytes near UTF-8's edges: ASCII, every lead byte class, continuation
 * bytes at the bounds of the restricted ranges, and invalid bytes.
 */
const edgeByte = fc.constantFrom(
  0x00, 0x41, 0x7F, 0x80, 0x8F, 0x90, 0x9F, 0xA0, 0xBF, 0xC0, 0xC1, 0xC2, 0xDF, 0xE0, 0xE1, 0xEC, 0xED, 0xEE,
  0xEF, 0xF0, 0xF1, 0xF3, 0xF4, 0xF5, 0xF8, 0xFE, 0xFF, 0xBB, 0xBD
)
const edgeBytes = fc.array(edgeByte, { maxLength: 24 }).map((a) => new Uint8Array(a))
/** Valid text with some bytes replaced: mostly valid, with an error somewhere. */
const nearlyValid = fc.tuple(fc.string({ unit: "grapheme", maxLength: 16 }), fc.array(fc.tuple(fc.nat(), edgeByte), { maxLength: 2 }))
  .map(([s, edits]) => {
    const bytes = new TextEncoder().encode(s)
    for (const [at, b] of edits) if (bytes.length > 0) bytes[at % bytes.length] = b
    return bytes
  })
const someBytes = fc.oneof(edgeBytes, nearlyValid)

/** `bytes` cut at `cuts` (taken modulo its length + 1, sorted). */
const split = (bytes: Uint8Array, cuts: ReadonlyArray<number>): Array<Uint8Array> => {
  const at = [...new Set(cuts.map((c) => c % (bytes.length + 1)))].sort((a, b) => a - b)
  const out: Array<Uint8Array> = []
  let from = 0
  for (const c of at) {
    out.push(bytes.subarray(from, c))
    from = c
  }
  out.push(bytes.subarray(from))
  return out
}

type Outcome = { readonly text: string } | { readonly invalid: number | undefined }

/** Runs `input` over `pieces`: the text, or the offset its first error had. */
const run = (input: TextInput<number | undefined>, pieces: ReadonlyArray<Uint8Array>): Outcome => {
  let text = ""
  for (const piece of pieces) {
    const out = input.push(piece)
    if (Result.isFailure(out)) return { invalid: out.failure }
    text += out.success
  }
  const rest = input.end()
  return Result.isFailure(rest) ? { invalid: rest.failure } : { text: text + rest.success }
}

const fatal = (encoding = "utf-8") =>
  new TextInput<number | undefined>({ detect: "bom-only", encoding, fatal: true, invalid: (offset) => offset })

const bytes = (...b: Array<number>) => new Uint8Array(b)

describe("text: firstInvalidUtf8", () => {
  it("finds the first byte of the first ill-formed sequence, at the edges of every range", () => {
    const cases: Array<[Array<number>, number]> = [
      [[0x41, 0x7F], -1],
      [[0x80], 0], // a lone continuation byte
      [[0x41, 0xBF], 1],
      [[0xC0, 0x80], 0], // overlong lead bytes
      [[0xC1, 0xBF], 0],
      [[0xC2, 0x80], -1],
      [[0xDF, 0xBF], -1],
      [[0xC2, 0x41], 0],
      [[0xC2, 0xC0], 0],
      [[0xE0, 0x9F, 0x80], 0], // overlong
      [[0xE0, 0xA0, 0x80], -1],
      [[0xE1, 0x80, 0x80], -1],
      [[0xED, 0x9F, 0xBF], -1],
      [[0xED, 0xA0, 0x80], 0], // a surrogate
      [[0xEF, 0xBF, 0xBD], -1], // U+FFFD itself
      [[0xE1, 0x80, 0x41], 0], // the third byte isn't a continuation
      [[0xF0, 0x8F, 0x80, 0x80], 0], // overlong
      [[0xF0, 0x90, 0x80, 0x80], -1],
      [[0xF4, 0x8F, 0xBF, 0xBF], -1],
      [[0xF4, 0x90, 0x80, 0x80], 0], // past U+10FFFF
      [[0xF1, 0x80, 0x80, 0x41], 0], // the fourth byte isn't a continuation
      [[0xF5, 0x80, 0x80, 0x80], 0],
      [[0xFF], 0],
      [[0x41, 0x42, 0xC3, 0xA9, 0xFE], 4]
    ]
    for (const [b, at] of cases) {
      expect(firstInvalidUtf8(new Uint8Array(b), true), JSON.stringify(b)).toBe(at)
      expect(firstInvalidUtf8(new Uint8Array(b), false), JSON.stringify(b)).toBe(at)
    }
  })

  it("a sequence cut at the end is ill-formed only when the input is complete, and only if it could go on", () => {
    for (const b of [[0xC3], [0xE2, 0x82], [0xF0, 0x9F, 0x98], [0x41, 0xF4, 0x8F]]) {
      expect(firstInvalidUtf8(new Uint8Array(b), false)).toBe(-1)
      expect(firstInvalidUtf8(new Uint8Array(b), true)).toBe(b.length - (b[0] === 0x41 ? 2 : b.length))
    }
    // already wrong before the end
    expect(firstInvalidUtf8(bytes(0xE0, 0x80), false)).toBe(0)
    expect(firstInvalidUtf8(bytes(0xF4, 0x90), false)).toBe(0)
  })

  it("agrees with a fatal TextDecoder, and the offset is where the lenient decoder's first U+FFFD comes from", () => {
    fc.assert(
      fc.property(someBytes, fc.boolean(), (b, complete) => {
        const at = firstInvalidUtf8(b, complete)
        expect(at === -1).toBe(platformValid(b, complete))
        if (at >= 0) {
          // everything before is whole, valid text, and the error starts right after it
          const before = b.subarray(0, at)
          expect(platformValid(before, true)).toBe(true)
          const prefix = lenient(before)
          const all = complete ? lenient(b) : new TextDecoder("utf-8").decode(b, { stream: true })
          expect(all.startsWith(prefix)).toBe(true)
          expect(all.charAt(prefix.length)).toBe("\uFFFD")
        }
      }),
      { numRuns: 3000 }
    )
  })
})

describe("text: encoding detection", () => {
  it("UTF-8 when valid, windows-1252 when not; a sequence cut at the end counts only when the input is complete", () => {
    expect(detectEncoding(new TextEncoder().encode("né,ü"), true)).toBe("utf-8")
    expect(detectEncoding(bytes(0x6E, 0xE9), true)).toBe("windows-1252")
    expect(detectEncoding(bytes(0x6E, 0xC3), true)).toBe("windows-1252")
    expect(detectEncoding(bytes(0x6E, 0xC3), false)).toBe("utf-8")
    expect(detectEncoding(bytes(0xEF, 0xBB, 0xBF, 0xE9), true)).toBe("utf-8")
    expect(bomEncoding(bytes(0xFE, 0xFF))).toBe("utf-16be")
  })
})

describe("text: TextInput", () => {
  it("fatal UTF-8: the same text, or the offset of the first invalid sequence, however the input is split", () => {
    fc.assert(
      fc.property(fc.boolean(), someBytes, fc.array(fc.nat(), { maxLength: 6 }), (bom, body, cuts) => {
        const input = bom ? new Uint8Array([0xEF, 0xBB, 0xBF, ...body]) : body
        // a UTF-16 byte-order mark picks UTF-16
        fc.pre(!(input.length >= 2 && (input[0] === 0xFF || input[0] === 0xFE) && input[0] + input[1]! === 0x1FD))
        const at = firstInvalidUtf8(input, true)
        const expected: Outcome = at >= 0 ? { invalid: at } : { text: lenient(input) }
        expect(run(fatal(), split(input, cuts))).toEqual(expected)
      }),
      { numRuns: 3000 }
    )
  })

  it("fatal UTF-8: the text returned before an error, and the text the error is given, are the valid text before the first invalid sequence, however the input is split", () => {
    /** The text the pushes returned, then the `before` the error got (or the whole text, if none). */
    const prefixOf = (input: TextInput<string>, pieces: ReadonlyArray<Uint8Array>): string => {
      let text = ""
      for (const piece of pieces) {
        const out = input.push(piece)
        if (Result.isFailure(out)) return text + out.failure
        text += out.success
      }
      return text + Result.merge(input.end())
    }
    const withBefore = () => new TextInput<string>({ detect: "bom-only", encoding: "utf-8", fatal: true, invalid: (_, before) => before })
    fc.assert(
      fc.property(fc.boolean(), someBytes, fc.array(fc.nat(), { maxLength: 6 }), (bom, body, cuts) => {
        const input = bom ? new Uint8Array([0xEF, 0xBB, 0xBF, ...body]) : body
        fc.pre(!(input.length >= 2 && (input[0] === 0xFF || input[0] === 0xFE) && input[0] + input[1]! === 0x1FD))
        const at = firstInvalidUtf8(input, true)
        expect(prefixOf(withBefore(), split(input, cuts))).toBe(lenient(at < 0 ? input : input.subarray(0, at)))
      }),
      { numRuns: 3000 }
    )
    // a multibyte character split across pieces right before the invalid byte, and one cut short at the end
    const encode = (s: string) => new TextEncoder().encode(s)
    const cases: Array<[Uint8Array, string]> = [
      [new Uint8Array([...encode("ab😀"), 0xFF, 0x41]), "ab😀"],
      [new Uint8Array([...encode("ab€"), 0xE2, 0x82]), "ab€"]
    ]
    for (const [input, before] of cases) {
      for (let c1 = 0; c1 <= input.length; c1++) {
        for (let c2 = c1; c2 <= input.length; c2++) {
          const pieces = [input.subarray(0, c1), input.subarray(c1, c2), input.subarray(c2)]
          expect(prefixOf(withBefore(), pieces), `${c1}/${c2}`).toBe(before)
        }
      }
    }
  })

  it("detection: the error after the bytes looked at is given the text before it, the ASCII before them included", () => {
    const auto = new TextInput<string>({ detect: "bom-utf16-utf8-1252", fatal: true, invalid: (_, before) => before })
    const input = new Uint8Array(3 + 2 * 40_000 + 1)
    input.set([0x61, 0x62, 0x63])
    for (let i = 3; i < input.length - 1; i += 2) input.set([0xC3, 0xA9], i)
    input[input.length - 1] = 0xFF
    // one piece: the ASCII, the bytes held back to choose UTF-8, and the invalid byte
    expect(auto.push(input)).toEqual(Result.fail("abc" + "é".repeat(40_000)))
  })

  it("fatal UTF-8 accepts U+FFFD in the input, before and after a split", () => {
    const input = new TextEncoder().encode("a\uFFFDb\uFFFD")
    for (let cut = 0; cut <= input.length; cut++) {
      expect(run(fatal(), split(input, [cut]))).toEqual({ text: "a\uFFFDb\uFFFD" })
    }
    // ... but not the invalid byte after it
    expect(run(fatal(), [input, bytes(0x80)])).toEqual({ invalid: input.length })
  })

  it("fatal UTF-8: a sequence cut at the end of the input is an error at its first byte", () => {
    expect(run(fatal(), [bytes(0x41, 0x42, 0xE2), bytes(0x82)])).toEqual({ invalid: 2 })
    expect(run(fatal(), [bytes(0x41), bytes(0xF0), bytes(0x9F), bytes(0x98)])).toEqual({ invalid: 1 })
    expect(run(fatal(), [bytes(0x41, 0x42, 0x43, 0xF0, 0x9F), bytes(0x41)])).toEqual({ invalid: 3 })
    // an error found while the first bytes are still held back
    expect(run(fatal(), [bytes(0xC3)])).toEqual({ invalid: 0 })
  })

  it("fatal UTF-16 is checked by the platform, with no offset", () => {
    expect(run(fatal(), [bytes(0xFF, 0xFE, 0x41, 0x00, 0x42)])).toEqual({ invalid: undefined })
    expect(run(fatal(), [bytes(0xFE, 0xFF, 0x00), bytes(0x41)])).toEqual({ text: "A" })
    // a lone surrogate
    expect(run(fatal(), [bytes(0xFF, 0xFE, 0x00, 0xD8, 0x41, 0x00)])).toEqual({ invalid: undefined })
  })

  it("lenient decoding gives U+FFFD, never an error", () => {
    const input = new TextInput({ detect: "bom-only", encoding: "utf-8", fatal: false })
    expect(Result.merge(input.push(bytes(0x41, 0xFF, 0xC3)))).toBe("A\uFFFD")
    expect(Result.merge(input.end())).toBe("\uFFFD")
  })

  it("bom-only holds back 3 bytes, the longest byte-order mark", () => {
    const utf8 = fatal()
    expect(utf8.push(bytes(0x41, 0x42))).toEqual(Result.succeed(""))
    expect(utf8.push(bytes(0x43))).toEqual(Result.succeed("ABC"))
    const latin1 = fatal("windows-1252")
    expect(latin1.push(bytes(0x41, 0x42))).toEqual(Result.succeed(""))
    expect(latin1.push(bytes(0xE9))).toEqual(Result.succeed("ABé"))
    // the UTF-8 mark wins over the requested encoding, split or not
    const marked = fatal("windows-1252")
    expect(marked.push(bytes(0xEF, 0xBB))).toEqual(Result.succeed(""))
    expect(marked.push(bytes(0xBF, 0xC3, 0xA9))).toEqual(Result.succeed("é"))
  })

  it("detection: an invalid byte after the bytes looked at has its offset in the input, the ASCII before them counted", () => {
    for (const before of [0, 5000, 70_000]) {
      const auto = new TextInput<number | undefined>({ detect: "bom-utf16-utf8-1252", fatal: true, invalid: (offset) => offset })
      const input = new Uint8Array(before + 2 + 70_000 + 1).fill(0x61)
      input.set([0xC3, 0xA9], before)
      input[input.length - 1] = 0xE9
      expect(run(auto, split(input, [Math.min(before, 4999), before + 1, before + 66_000]))).toEqual({ invalid: before + 70_002 })
    }
  })

  it("a U+FEFF after the first character is text, and only a leading byte-order mark is dropped, however the first bytes are split", () => {
    const encode = (s: string) => new TextEncoder().encode(s)
    // the first character in 1 to 4 bytes, then U+FEFF; with and without a leading mark
    for (const first of ["A", "é", "€", "😀"]) {
      for (const mark of ["", "\uFEFF"]) {
        const input = encode(`${mark}${first}\uFEFFb\uFEFF`)
        const text = `${first}\uFEFFb\uFEFF`
        // every split into up to three pieces: the first ones may end inside the first character
        for (let c1 = 0; c1 <= input.length; c1++) {
          for (let c2 = c1; c2 <= input.length; c2++) {
            const pieces = [input.subarray(0, c1), input.subarray(c1, c2), input.subarray(c2)]
            const where = `${first} ${mark.length} ${c1}/${c2}`
            expect(run(fatal(), pieces), where).toEqual({ text })
            expect(run(fatal("windows-1252"), pieces), where).toEqual(mark === "" ? { text: new TextDecoder("windows-1252").decode(input) } : { text })
            const lenient = new TextInput<number | undefined>({ detect: "bom-utf16-utf8-1252", fatal: false })
            expect(run(lenient, pieces), where).toEqual({ text })
          }
        }
      }
    }
  })

  it("only the leading byte-order mark is dropped, in every encoding: a second one, or one after the first character, is kept, however the first bytes are split", () => {
    const utf16 = (text: string, littleEndian: boolean) => {
      const out = new Uint8Array(text.length * 2)
      for (let i = 0; i < text.length; i++) {
        const c = text.charCodeAt(i)
        out[2 * i] = littleEndian ? c & 0xFF : c >> 8
        out[2 * i + 1] = littleEndian ? c >> 8 : c & 0xFF
      }
      return out
    }
    const encodings: Array<[string, (text: string) => Uint8Array]> = [
      ["utf-8", (text) => new TextEncoder().encode(text)],
      ["utf-16le", (text) => utf16(text, true)],
      ["utf-16be", (text) => utf16(text, false)]
    ]
    for (const [encoding, encode] of encodings) {
      for (const text of ["\uFEFFa\uFEFF", "\u{1F600}\uFEFFA", "a\uFEFF"]) {
        const input = encode(`\uFEFF${text}`)
        for (let c1 = 0; c1 <= input.length; c1++) {
          for (let c2 = c1; c2 <= input.length; c2++) {
            const pieces = [input.subarray(0, c1), input.subarray(c1, c2), input.subarray(c2)]
            const where = `${encoding} ${JSON.stringify(text)} ${c1}/${c2}`
            expect(run(fatal(encoding), pieces), where).toEqual({ text })
            const auto = new TextInput<number | undefined>({ detect: "bom-utf16-utf8-1252", fatal: false })
            expect(run(auto, pieces), where).toEqual({ text })
          }
        }
      }
    }
  })

  it("an invalid byte after a UTF-8 byte-order mark has its offset in the input, the mark counted", () => {
    expect(run(fatal(), [bytes(0xEF, 0xBB, 0xBF, 0x41, 0xFF)])).toEqual({ invalid: 4 })
    expect(run(fatal(), [bytes(0xEF, 0xBB, 0xBF), bytes(0xFF)])).toEqual({ invalid: 3 })
    expect(run(fatal(), [bytes(0xEF, 0xBB, 0xBF, 0xC3)])).toEqual({ invalid: 3 })
    // auto detection holds the whole short input back, so it is decoded when the input ends
    const auto = new TextInput<number | undefined>({ detect: "bom-utf16-utf8-1252", fatal: true, invalid: (offset) => offset })
    expect(run(auto, [bytes(0xEF, 0xBB, 0xBF, 0x41, 0xFF)])).toEqual({ invalid: 4 })
  })
})

describe("text: decoded copies", () => {
  it("copies decoded text in Chromium-based browsers only", () => {
    const chrome = "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/147.0.0.0 Safari/537.36"
    const agents: Array<[unknown, boolean]> = [
      [chrome, true],
      [`${chrome} Edg/147.0.0.0`, true],
      ["Mozilla/5.0 (Linux; Android 14; SM-S918B) AppleWebKit/537.36 (KHTML, like Gecko) SamsungBrowser/25.0 Chrome/121.0.0.0 Mobile Safari/537.36", true],
      ["Mozilla/5.0 (Linux; Android 14; wv) AppleWebKit/537.36 (KHTML, like Gecko) Version/4.0 Chrome/147.0.0.0 Mobile Safari/537.36", true],
      ["Mozilla/5.0 (X11; Linux x86_64; rv:148.0) Gecko/20100101 Firefox/148.0", false],
      ["Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/18.0 Safari/605.1.15", false],
      // Chrome on iOS runs on WebKit
      ["Mozilla/5.0 (iPhone; CPU iPhone OS 18_0 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) CriOS/147.0.0.0 Mobile/15E148 Safari/604.1", false],
      ["Node.js/24", false],
      ["Bun/1.4.5", false],
      [undefined, false]
    ]
    for (const [agent, copies] of agents) expect(copiesDecoded(agent), String(agent)).toBe(copies)
  })

  it("a copy is the same text piece by piece, surrogate pairs and U+FEFF included, however the input is split", () => {
    const utf16le = (text: string) => {
      const out = new Uint8Array(text.length * 2)
      for (let i = 0; i < text.length; i++) {
        out[2 * i] = text.charCodeAt(i) & 0xFF
        out[2 * i + 1] = text.charCodeAt(i) >> 8
      }
      return out
    }
    /** What each push and the end return, with copies on or off. */
    const pieces = (copy: boolean, encoding: string, input: ReadonlyArray<Uint8Array>) => {
      const text = new TextInput({ detect: "bom-only", encoding, fatal: false, copy })
      return [...input.map((piece) => Result.getOrThrow(text.push(piece))), Result.getOrThrow(text.end())]
    }
    // U+FEFF and astral characters (a surrogate pair each) where pieces start and end
    const char = fc.constantFrom("a", "é", "\uFEFF", "\u{1F600}", "<", "\u{10FFFF}", "\uFFFD")
    fc.assert(
      fc.property(fc.array(char, { maxLength: 24 }), fc.array(fc.nat(), { maxLength: 6 }), (chars, cuts) => {
        const text = chars.join("")
        for (const [encoding, bytes] of [["utf-8", new TextEncoder().encode(text)], ["utf-16le", utf16le(text)]] as const) {
          const input = split(bytes, cuts)
          const copied = pieces(true, encoding, input)
          expect(copied).toEqual(pieces(false, encoding, input))
          // a leading U+FEFF is the byte-order mark; every other one is text
          expect(copied.join("")).toBe(text.startsWith("\uFEFF") ? text.slice(1) : text)
        }
      }),
      { numRuns: 2000 }
    )
  })
})
