import fc from "fast-check"
import { describe, expect, it } from "vitest"
import { BUILTIN_FORMATS, isDateCode } from "../src/internal/numFmt.ts"

/**
 * The earlier string-based form of isDateCode: one-character strings,
 * toLowerCase, and a regex per bracket and per "a". The character-code
 * form must agree with it on every code.
 */
const byStrings = (code: string): boolean => {
  let i = 0
  const n = code.length
  // progress: every branch moves i forward by at least 1
  while (i < n) {
    const c = code[i]!
    if (c === "\"") {
      const close = code.indexOf("\"", i + 1)
      i = close < 0 ? n : close + 1
    } else if (c === "\\" || c === "_" || c === "*") {
      i += 2
    } else if (c === "[") {
      const close = code.indexOf("]", i + 1)
      const inside = code.slice(i + 1, close < 0 ? n : close)
      if (/^(h+|m+|s+)$/i.test(inside)) return true
      i = close < 0 ? n : close + 1
    } else {
      const lower = c.toLowerCase()
      if (lower === "y" || lower === "m" || lower === "d" || lower === "h" || lower === "s") return true
      if (lower === "a" && /^a(m\/pm|\/p)/i.test(code.slice(i, i + 5))) return true
      i++
    }
  }
  return false
}

/** Codes with locale and calendar prefixes, as Excel writes them for East Asian and other locales. */
const LOCALE_CODES = [
  "[$-411]ggge\"年\"m\"月\"d\"日\"",
  "[$-F800]dddd, mmmm dd, yyyy",
  "[$-F400]h:mm:ss AM/PM",
  "[DBNum1][$-804]yyyy\"年\"m\"月\"d\"日\"",
  "[$-404]e/m/d",
  "[$-101041E]B2d/m/yyyy",
  "[$-409]mmmm d, yyyy;@",
  "[$-ja-JP]0.00",
  "[$€-2] #,##0.00",
  "[$-412]0\"원\"",
  "yyyy\"年\"m\"月\"",
  "[<=9999999]###-####;(###) ###-####"
]

describe("isDateCode by character codes", () => {
  it("brackets: only one date letter repeated, in any case, is elapsed time", () => {
    for (const code of ["[h]", "[H]", "[hH]", "[Hh]:mm", "[MM]", "[sS]", "[hhhh]", "[h", "[ss", "0[m]"]) {
      expect(isDateCode(code), code).toBe(true)
    }
    for (const code of ["[]", "[", "[hm]", "[hs]", "[h ]", "[ h]", "[d]", "[y]", "[Red]", "[Blue]0", "[<0]0", "[$-409]0", "[ĥ]", "[ſ]", "[\u212A]"]) {
      expect(isDateCode(code), code).toBe(false)
    }
  })

  it("AM/PM and A/P count in any case; other letters after an a don't", () => {
    for (const code of ["a/p", "A/P", "a/P", "A/p", "AM/PM", "am/pm", "Am/pM", "0 a/p"]) {
      expect(isDateCode(code), code).toBe(true)
    }
    for (const code of ["a", "A", "a/", "a/x", "ap", "a p", "A/", "@", "0 \\a/p", "\"a/p\""]) {
      expect(isDateCode(code), code).toBe(false)
    }
  })

  it("only ASCII letters count: non-ASCII ones that case-map to them don't", () => {
    // ſ upper-cases to S, the Kelvin sign lower-cases to k, İ lower-cases to i plus a dot
    for (const code of ["ſ", "\u212A", "İ", "Ÿ", "ı", "0 ſ", "Ｙ", "ｍ"]) {
      expect(isDateCode(code), code).toBe(false)
    }
  })

  it("literal characters after \\, _ and * are skipped, even at the end", () => {
    for (const code of ["0\\d", "0_m", "0*y", "\\", "_", "*", "0\\", "\"open", "\"d\"0", "\\\\0"]) {
      expect(isDateCode(code), code).toBe(false)
    }
    for (const code of ["\\\\d", "__)m", "**y", "\"x\"d", "\"x\"\"y\"s"]) {
      expect(isDateCode(code), code).toBe(true)
    }
  })

  it("the built-in and locale codes classify as before", () => {
    const expected = new Map([[14, true], [18, true], [22, true], [45, true], [46, true], [47, true], [0, false], [4, false], [11, false], [38, false], [49, false]])
    for (const [id, code] of BUILTIN_FORMATS) {
      expect(isDateCode(code), code).toBe(byStrings(code))
      const want = expected.get(id)
      if (want !== undefined) expect(isDateCode(code), code).toBe(want)
    }
    for (const code of LOCALE_CODES) expect(isDateCode(code), code).toBe(byStrings(code))
    expect(LOCALE_CODES.filter(isDateCode)).toEqual(LOCALE_CODES.slice(0, 7).concat(["yyyy\"年\"m\"月\""]))
  })

  it("agrees with the string-based form on random codes", () => {
    const piece = fc.constantFrom(
      "[", "]", "\"", "\\", "_", "*", "0", "#", ",", ".", ";", "/", " ", "@", "E+", "$-409",
      "h", "H", "m", "M", "s", "S", "d", "D", "y", "Y", "a", "A", "p", "P", "e", "g", "b", "Red",
      "ſ", "İ", "\u212A", "ı", "é", "年"
    )
    fc.assert(
      fc.property(fc.array(piece, { maxLength: 24 }), (pieces) => {
        const code = pieces.join("")
        expect(isDateCode(code)).toBe(byStrings(code))
      }),
      { numRuns: 5000 }
    )
  })
})
