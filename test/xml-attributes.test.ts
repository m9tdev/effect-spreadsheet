import fc from "fast-check"
import { describe, expect, it } from "vitest"
import * as Attr from "../src/internal/xml/attributes.ts"
import type { XmlAttributes } from "../src/internal/xml/tokenizer.ts"

const one = (name: string, value: string): XmlAttributes => [["other", "x"], [name, value]]
const none: XmlAttributes = [["other", "x"]]

describe("typed XML attributes", () => {
  it("string: the value as written, or undefined when absent", () => {
    expect(Attr.string(one("t", "s"), "t")).toBe("s")
    expect(Attr.string(one("t", ""), "t")).toBe("")
    expect(Attr.string(one("t", "_x0041_"), "t")).toBe("_x0041_")
    expect(Attr.string(none, "t")).toBeUndefined()
    // names are matched as written
    expect(Attr.string(one("r:id", "a"), "id")).toBeUndefined()
    // the first of two (the tokenizer rejects duplicates; this is the reader's own rule)
    expect(Attr.string([["t", "a"], ["t", "b"]], "t")).toBe("a")
  })

  it("xstring: _xHHHH_ escapes decoded, one UTF-16 code unit each", () => {
    expect(Attr.xstring(one("name", "a_x0041_b"), "name")).toBe("aAb")
    expect(Attr.xstring(one("name", "_x005F_x0041_"), "name")).toBe("_x0041_")
    expect(Attr.xstring(one("name", "_xD83D__xDE00_"), "name")).toBe("\u{1F600}")
    expect(Attr.xstring(one("name", "_x00e9_ _X0041_ _x41_"), "name")).toBe("é _X0041_ _x41_")
    expect(Attr.xstring(one("name", ""), "name")).toBe("")
    expect(Attr.xstring(none, "name")).toBeUndefined()
  })

  it("unescapeXstring: escapes found left to right, each after the last one decoded", () => {
    const u = Attr.unescapeXstring
    // adjacent escapes, and an escaped underscore that leaves a literal escape behind
    expect(u("_x0041__x0042_")).toBe("AB")
    expect(u("_x005F_x0041_")).toBe("_x0041_")
    expect(u("_x005F__x0041_")).toBe("_A")
    // an underscore or almost-escape before a real one
    expect(u("__x0041_")).toBe("_A")
    expect(u("_x_x0041_")).toBe("_xA")
    expect(u("_x0_x0041_")).toBe("_x0A")
    // hex digits in either case, at every edge of their ranges
    expect(u("_x0030__x0039__x0061__x0066__x0041__x0046_")).toBe("09afAF")
    expect(u("_x0000_")).toBe("\0")
    expect(u("_xFFFF_")).toBe("\uFFFF")
    expect(u("_xabcd__xABCD__xAbCd_")).toBe("\uabcd\uabcd\uabcd")
    // almost-escapes stay as written: too short, not hex, no closing underscore
    for (const s of ["_x004_", "_x00G1_", "_x00g1_", "_x00/1_", "_x00:1_", "_x00@1_", "_x00`1_", "_x0041", "_x00410", "_X0041_", "_x", "a_x", "_x0041x"]) {
      expect(u(s), s).toBe(s)
    }
    // a fifth digit where the underscore should be: no escape at that start
    expect(u("_x00410_")).toBe("_x00410_")
    // text before, between and after; an escape at the very end
    expect(u("é_x0041_ b _x0042_")).toBe("éA b B")
    expect(u("ab_x0043_")).toBe("abC")
    // surrogate halves are decoded one by one, even alone
    expect(u("_xD83D__xDE00_")).toBe("\u{1F600}")
    expect(u("x_xD83D_y")).toBe("x\uD83Dy")
    expect(u("_xDE00_")).toBe("\uDE00")
    // carriage returns as Excel writes them
    expect(u("line 1_x000D_\nline 2")).toBe("line 1\r\nline 2")
  })

  it("unescapeXstring: the same as a global regex replace on random strings", () => {
    const byRegex = (s: string) => s.replace(/_x([0-9A-Fa-f]{4})_/g, (_, hex: string) => String.fromCharCode(Number.parseInt(hex, 16)))
    const piece = fc.constantFrom("_", "x", "X", "_x", "_x00", "_xd8", "0", "4", "9", "a", "f", "A", "F", "D", "g", "G", "/", ":", "@", "`", "é", "\uD83D", " ")
    fc.assert(
      fc.property(fc.array(piece, { maxLength: 40 }), (pieces) => {
        const s = pieces.join("")
        expect(Attr.unescapeXstring(s)).toBe(byRegex(s))
      }),
      { numRuns: 3000 }
    )
  })

  it("bool: only 1 and true are true", () => {
    expect(Attr.bool(one("hidden", "1"), "hidden")).toBe(true)
    expect(Attr.bool(one("hidden", "true"), "hidden")).toBe(true)
    for (const value of ["0", "false", "TRUE", "True", " 1", "1 ", "01", "", "yes"]) {
      expect(Attr.bool(one("hidden", value), "hidden"), value).toBe(false)
    }
    expect(Attr.bool(none, "hidden")).toBe(false)
  })

  it("uint: ASCII digits, at most as many as max has, at most max", () => {
    const nine = 999_999_999
    expect(Attr.uint(none, "s", nine)).toBeUndefined()
    expect(Attr.uint(one("s", "0"), "s", nine)).toBe(0)
    expect(Attr.uint(one("s", "007"), "s", nine)).toBe(7)
    expect(Attr.uint(one("s", "999999999"), "s", nine)).toBe(999_999_999)
    // ten characters are more digits than max has, even with a leading zero
    expect(Attr.uint(one("s", "0999999999"), "s", nine)).toBe("bad")
    expect(Attr.uint(one("s", "1000000000"), "s", nine)).toBe("bad")
    for (const value of ["", "-1", "+1", " 1", "1 ", "1.0", "1e3", "0x10", "\u0663", "\uff11", "a", "/", ":"]) {
      expect(Attr.uint(one("s", value), "s", nine), value).toBe("bad")
    }
    // a max that isn't all nines: the value decides within the digit count
    expect(Attr.parseUint("255", 255)).toBe(255)
    expect(Attr.parseUint("256", 255)).toBe("bad")
    expect(Attr.parseUint("0255", 255)).toBe("bad")
    expect(Attr.parseUint("9", 9)).toBe(9)
    expect(Attr.parseUint("10", 9)).toBe("bad")
    // a power of ten has one more digit than the nines below it
    expect(Attr.parseUint("10", 10)).toBe(10)
    expect(Attr.parseUint("010", 10)).toBe("bad")
    expect(Attr.parseUint("100", 100)).toBe(100)
    expect(Attr.parseUint("0", 0)).toBe(0)
    expect(Attr.parseUint("1", 0)).toBe("bad")
    expect(Attr.parseUint("9999999999", 9_999_999_999)).toBe(9_999_999_999)
    expect(Attr.parseUint("10000000000", 9_999_999_999)).toBe("bad")
  })

  it("uint agrees with a digit-count pattern for every max of nines", () => {
    fc.assert(
      fc.property(fc.integer({ min: 1, max: 15 }), fc.oneof(fc.stringMatching(/^\d{0,17}$/), fc.string({ maxLength: 12 })), (digits, text) => {
        const max = 10 ** digits - 1
        const expected = new RegExp(`^\\d{1,${digits}}$`).test(text) ? Number(text) : "bad"
        expect(Attr.parseUint(text, max)).toBe(expected)
      })
    )
  })

  it("rel: the first prefixed attribute with that local name, whatever the prefix", () => {
    expect(Attr.rel(one("r:id", "rId1"), "id")).toBe("rId1")
    expect(Attr.rel(one("x:id", "rId2"), "id")).toBe("rId2")
    expect(Attr.rel([["x:id", "a"], ["r:id", "b"]], "id")).toBe("a")
    // unprefixed, another local name, or more than one colon: not a relationship id
    expect(Attr.rel(one("id", "rId1"), "id")).toBeUndefined()
    expect(Attr.rel(one(":id", "rId1"), "id")).toBeUndefined()
    expect(Attr.rel(one("r:Id", "rId1"), "id")).toBeUndefined()
    expect(Attr.rel(one("r:ids", "rId1"), "id")).toBeUndefined()
    expect(Attr.rel(one("a:b:id", "rId1"), "id")).toBeUndefined()
    expect(Attr.rel(none, "id")).toBeUndefined()
  })
})
