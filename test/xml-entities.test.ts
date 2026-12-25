import fc from "fast-check"
import { describe, expect, it } from "vitest"
import { type XmlHandler, XmlTokenizer } from "../src/internal/xml/tokenizer.ts"
import type { SpreadsheetError } from "../src/SpreadsheetError.ts"
import * as SpreadsheetLimits from "../src/SpreadsheetLimits.ts"

/**
 * The entity decoder as it was written with string compares, regexes and
 * `parseInt`: the reference the character-code decoder must match exactly,
 * value and error text alike.
 */
const reference = (raw: string): string | { readonly reason: string } => {
  let amp = raw.indexOf("&")
  if (amp < 0) return raw
  const parts: Array<string> = []
  let from = 0
  while (amp >= 0) {
    const semi = raw.indexOf(";", amp + 1)
    if (semi < 0) return { reason: "bad entity reference" }
    const name = raw.slice(amp + 1, semi)
    let ch: string | undefined
    if (name === "lt") ch = "<"
    else if (name === "gt") ch = ">"
    else if (name === "amp") ch = "&"
    else if (name === "quot") ch = "\""
    else if (name === "apos") ch = "'"
    else if (name.charCodeAt(0) === 0x23) {
      const hex = name.charCodeAt(1) === 0x78 || name.charCodeAt(1) === 0x58
      const digits = name.slice(hex ? 2 : 1).replace(/^0+(?=.)/, "")
      const valid = hex ? /^[0-9A-Fa-f]{1,6}$/.test(digits) : /^[0-9]{1,7}$/.test(digits)
      const code = valid ? Number.parseInt(digits, hex ? 16 : 10) : -1
      if (
        code === 0x9 || code === 0xA || code === 0xD || (code >= 0x20 && code <= 0xD7FF) ||
        (code >= 0xE000 && code <= 0xFFFD) || (code >= 0x10000 && code <= 0x10FFFF)
      ) ch = String.fromCodePoint(code)
    }
    if (ch === undefined) return { reason: `unknown or invalid entity &${name.slice(0, 12)};` }
    parts.push(raw.slice(from, amp), ch)
    from = semi + 1
    amp = raw.indexOf("&", from)
  }
  parts.push(raw.slice(from))
  return parts.join("")
}

/** What the tokenizer makes of `doc`: the text and attribute values it reports, or its error. */
const run = (doc: string): { values: Array<string>; error: SpreadsheetError | undefined } => {
  const values: Array<string> = []
  let text = ""
  const handler: XmlHandler = {
    open: (_name, attributes) => {
      for (const [, v] of attributes) values.push(v)
    },
    close: () => {
      if (text !== "") values.push(text)
      text = ""
    },
    text: (value) => {
      text += value
    }
  }
  const tokenizer = new XmlTokenizer(handler, SpreadsheetLimits.defaults)
  const error = tokenizer.feed(doc) ?? tokenizer.end()
  return { values, error }
}

/** Checks `s` decodes the same as the reference, in text (offset 3) and in an attribute (offset 0). */
const expectLikeReference = (s: string) => {
  const want = reference(s)
  for (const [doc, offset] of [[`<a>${s}</a>`, 3], [`<a v="${s}"/>`, 0]] as const) {
    const got = run(doc)
    if (typeof want === "string") {
      expect(got.error).toBeUndefined()
      expect(got.values).toEqual(want === "" ? (doc.startsWith("<a>") ? [] : [""]) : [want])
    } else {
      expect(got.error).toMatchObject({ _tag: "MalformedFile", reason: want.reason, offset })
    }
  }
}

describe("XML entity and character reference decoding", () => {
  it("matches the string-and-regex decoder on random references", () => {
    const piece = fc.constantFrom(
      "&", "#", "x", "X", ";", "0", "1", "7", "9", "a", "f", "A", "F", "g", "G", "D", "8",
      "lt", "gt", "amp", "quot", "apos", "lT", "Gt", "AMP", "Quot", "apoS", "q", "é", "😀", " "
    )
    fc.assert(
      fc.property(fc.array(piece, { maxLength: 24 }), (pieces) => {
        expectLikeReference(pieces.join(""))
      }),
      { numRuns: 3000 }
    )
  })

  it("matches it on well-formed numeric references of every length", () => {
    fc.assert(
      fc.property(
        fc.boolean(),
        fc.constantFrom("x", "X"),
        fc.nat(0x12_0000),
        fc.nat(3),
        (hex, x, code, zeros) => {
          const digits = "0".repeat(zeros) + (hex ? code.toString(16) : String(code))
          expectLikeReference(`a&#${hex ? x : ""}${digits};b`)
        }
      ),
      { numRuns: 3000 }
    )
  })

  it("matches it on references with characters next to the digit ranges", () => {
    // '/' ':' '@' '`' 'G' 'g' border 0-9, A-F and a-f (and '@' and '`' share
    // the low bits of letters)
    const digit = fc.constantFrom(..."0123456789abcdefABCDEF/:@`Gg ")
    fc.assert(
      fc.property(fc.constantFrom("", "x", "X"), fc.array(digit, { minLength: 1, maxLength: 4 }), (x, digits) => {
        expectLikeReference(`&#${x}4${digits.join("")};`)
      }),
      { numRuns: 3000 }
    )
  })

  it("decodes only the five predefined entities, in lower case", () => {
    expect(run("<a>&lt;&gt;&amp;&quot;&apos;</a>").values).toEqual(["<>&\"'"])
    for (const name of ["lT", "Lt", "LT", "gT", "GT", "Amp", "aMp", "amP", "AMP", "Quot", "quoT", "QUOT", "Apos", "apoS", "APOS"]) {
      expect(run(`<a>&${name};</a>`).error).toMatchObject({ reason: `unknown or invalid entity &${name};` })
    }
    for (const name of ["l", "lx", "xt", "g", "ltt", "am", "amq", "bmp", "quo", "quott", "apo", "aposs", "", "a65", "x41", "ax41", "&65", "65"]) {
      expect(run(`<a>&${name};</a>`).error).toMatchObject({ reason: `unknown or invalid entity &${name};` })
    }
  })

  it("decodes character references in the XML Char range, with any leading zeros", () => {
    const value = (ref: string) => run(`<a>${ref}</a>`).values[0]
    expect(value("&#65;&#x41;&#X41;&#x6a;&#x6A;")).toBe("AAAjj")
    expect(value("&#x10FFFF;")).toBe(String.fromCodePoint(0x10FFFF))
    expect(value("&#1114111;")).toBe(String.fromCodePoint(0x10FFFF))
    expect(value("&#9;&#10;&#13;&#32;")).toBe("\t\n\r ")
    expect(value("&#xD7FF;&#xE000;&#xFFFD;&#x10000;")).toBe("\uD7FF\uE000\uFFFD\u{10000}")
    expect(value("&#0000065;&#00000065;&#x0000041;&#x00000000041;")).toBe("AAAA")
    expect(value("&#1000000;")).toBe(String.fromCodePoint(1000000))
    expect(value("&#x0FFFFF;")).toBe(String.fromCodePoint(0xFFFFF))
  })

  it("rejects bad character references with their name in the error", () => {
    const bad = [
      "#0", "#x0", "#00", "#8", "#31", "#xD800", "#xDFFF", "#xFFFE", "#xFFFF", "#x110000", "#1114112",
      "#", "#x", "#X", "#-1", "#+1", "# 1", "#1 ", "#x 1", "#xg", "#1a", "#0x41", "#xx41", "#&",
      "#12345678", "#x1234567", "#99999999", "#6:", "#6/", "#x4:", "#x4@", "#x4`", "#x4g", "#x4G", "#x@", "#x`", "# 65", "#/65", "#0 65", "#x 41", "#x/41"
    ]
    for (const name of bad) {
      expect(run(`<a>&${name};</a>`).error).toMatchObject({ reason: `unknown or invalid entity &${name};`, offset: 3 })
    }
    // 7 decimal or 6 hex digits after the zeros are the most
    expect(run("<a>&#0001114111;</a>").values).toEqual([String.fromCodePoint(0x10FFFF)])
    expect(run("<a>&#00010FFFF;</a>").error).toMatchObject({ _tag: "MalformedFile" })
    expect(run("<a>&#x00010FFFF;</a>").values).toEqual([String.fromCodePoint(0x10FFFF)])
    // long references: any count of leading zeros, and numbers far past U+10FFFF
    expect(run(`<a>&#${"0".repeat(400)}65;&#x${"0".repeat(400)}42;</a>`).values).toEqual(["AB"])
    for (const name of [`#${"9".repeat(400)}`, `#x${"f".repeat(400)}`, `#1${"0".repeat(400)}65`]) {
      expect(run(`<a>&${name};</a>`).error).toMatchObject({ reason: `unknown or invalid entity &${name.slice(0, 12)};` })
    }
  })

  it("cuts the name in the error to 12 characters", () => {
    expect(run("<a>&abcdefghijklmnop;</a>").error).toMatchObject({ reason: "unknown or invalid entity &abcdefghijkl;" })
    expect(run("<a>&#123456789012345;</a>").error).toMatchObject({ reason: "unknown or invalid entity &#12345678901;" })
  })

  it("rejects an '&' without a ';' after it, at the end too", () => {
    for (const s of ["&", "a&", "&amp", "&lt;&", "&#65", "&#x41"]) {
      expect(run(`<a>${s}</a>`).error).toMatchObject({ reason: "bad entity reference", offset: 3 })
      expect(run(`<a v="${s}"/>`).error).toMatchObject({ reason: "bad entity reference", offset: 0 })
    }
  })

  it("keeps the text around and between references", () => {
    expect(run("<a>x&lt;y&#65;&#x42;z&amp;</a>").values).toEqual(["x<yABz&"])
    expect(run(`<a v="&quot;q&quot; &apos;s&apos;" w="&#233;&#x1F600;"/>`).values).toEqual(["\"q\" 's'", "é😀"])
  })
})
