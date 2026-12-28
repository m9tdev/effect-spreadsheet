/**
 * The tokenizer's fast paths (short tags read in one pass, names matched
 * in place) against its general scan: the same
 * input must give the same events, the same error (tag, reason, offset and
 * limit numbers) and the same work, however it is split.
 */
import fc from "fast-check"
import { setFlagsFromString } from "node:v8"
import { runInNewContext } from "node:vm"
import { describe, expect, it } from "vitest"
import { type XmlHandler, XmlTokenizer } from "../src/internal/xml/tokenizer.ts"
import { MalformedFile, type SpreadsheetError } from "../src/SpreadsheetError.ts"
import * as SpreadsheetLimits from "../src/SpreadsheetLimits.ts"
import { counter } from "./helpers/meter.ts"
import { CUTS, differ, DOCUMENT, HANDLER_MODE, LIMITS, splitAt } from "./helpers/xml-differential.ts"

type Limits = SpreadsheetLimits.Limits
const defaults = SpreadsheetLimits.defaults

type Event =
  | readonly ["open", string, ReadonlyArray<readonly [string, string]>]
  | readonly ["close", string, string | undefined]
  | readonly ["text", string]

interface Outcome {
  readonly events: ReadonlyArray<Event>
  readonly error: Record<string, unknown> | undefined
  readonly work: number
}

/** Every field of an error, so that a different reason, offset or count shows. */
const fields = (error: SpreadsheetError | undefined): Record<string, unknown> | undefined =>
  error === undefined ? undefined : { ...error, _tag: error._tag }

/**
 * Tokenizes `pieces`, recording every handler call. The handler skips the
 * subtree of `<s>`, collects the text of `<t>`, leaves `<o>`'s text out of
 * collected text and fails on `<e>`, so those paths run too.
 */
const run = (pieces: ReadonlyArray<string>, limits: Limits, fastPaths: boolean): Outcome => {
  const events: Array<Event> = []
  const handler: XmlHandler = {
    open: (name, attributes, element) => {
      events.push(["open", name, attributes.map(([k, v]) => [k, v] as const)])
      if (name === "s") element.skip()
      else if (name === "t") element.collect()
      else if (name === "o") element.omitText()
      else if (name === "e") return new MalformedFile({ format: "xml", reason: "the handler failed" })
      return undefined
    },
    close: (name, text) => void events.push(["close", name, text]),
    text: (value) => void events.push(["text", value])
  }
  const characters = counter("characters")
  const tokenizer = new XmlTokenizer(handler, limits, "part.xml", characters, fastPaths)
  let error: SpreadsheetError | undefined
  for (const piece of pieces) {
    error = tokenizer.feed(piece)
    if (error !== undefined) break
  }
  error ??= tokenizer.end()
  return { events, error: fields(error), work: characters.total() }
}

/** The parts of an error that don't depend on how the input is split (a limit's count may). */
const splitKey = (error: Outcome["error"]) =>
  error === undefined ? undefined : error["_tag"] === "LimitExceeded" ? [error["_tag"], error["limit"]] : [error["_tag"], error["reason"], error["offset"]]

/** The fast paths give what the general scan gives, on `pieces`; returns that. */
const same = (pieces: ReadonlyArray<string>, limits: Limits = defaults): Outcome => {
  const fast = run(pieces, limits, true)
  const general = run(pieces, limits, false)
  expect(fast).toEqual(general)
  return fast
}

describe("xml tokenizer fast paths", () => {
  it("random and mutated XML gives the same events, error and work as the general scan, however split", () => {
    fc.assert(
      fc.property(DOCUMENT, CUTS, LIMITS, HANDLER_MODE, (doc, cuts, limits, mode) => {
        expect(differ([doc], limits, mode)).toBeUndefined()
        const pieces = splitAt(doc, cuts)
        expect(differ(pieces, limits, mode)).toBeUndefined()
        // and however it is split
        const whole = run([doc], limits, true)
        const split = run(pieces, limits, true)
        expect([split.events, splitKey(split.error)]).toEqual([whole.events, splitKey(whole.error)])
      }),
      { numRuns: 4000 }
    )
  })

  it("a tag that ends exactly at the end of a piece, or whose '>' starts the next one", () => {
    const expected: ReadonlyArray<Event> = [
      ["open", "r", []],
      ["open", "a", [["b", "1"]]],
      ["text", "x"],
      ["close", "a", undefined],
      ["close", "r", undefined]
    ]
    for (
      const pieces of [
        ["<r><a b=\"1\">", "x</a>", "</r>"],
        ["<r><a b=\"1\"", ">x</a></r>"],
        ["<r><a b=\"1\">x</", "a></r>"],
        ["<r><a b=\"1\">x</a", "></r>"],
        ["<r><a b=\"1\">x", "</a></r>"]
      ]
    ) {
      const { events, error } = same(pieces)
      expect(error, pieces.join("|")).toBeUndefined()
      expect(events, pieces.join("|")).toEqual(expected)
    }
  })

  it("names that share a cache slot, or are prefixes of each other, keep their own identity", () => {
    // a slot is the length and (first + 5 * last character) & 0x7F: ab and
    // Wd share one, and so do a, á and š; x:c and x:v don't
    const { events, error } = same([`<r><ab/><Wd/><a/><á/><š/><ab ab="1" Wd="2" a="3"/><Wd ab="4"/><x:c/><x:v/><x:c/><ro><row/><rows/></ro></r>`])
    expect(error).toBeUndefined()
    expect(events.filter((e) => e[0] === "open")).toEqual([
      ["open", "r", []],
      ["open", "ab", []],
      ["open", "Wd", []],
      ["open", "a", []],
      ["open", "á", []],
      ["open", "š", []],
      ["open", "ab", [["ab", "1"], ["Wd", "2"], ["a", "3"]]],
      ["open", "Wd", [["ab", "4"]]],
      ["open", "c", []],
      ["open", "v", []],
      ["open", "c", []],
      ["open", "ro", []],
      ["open", "row", []],
      ["open", "rows", []]
    ])
    // an end tag is the open element's name, not a prefix or an extension of it
    expect(same(["<row></ro>"]).error).toMatchObject({ _tag: "MalformedFile", reason: "end tag </ro> does not match <row>", offset: 5 })
    expect(same(["<ro></row>"]).error).toMatchObject({ _tag: "MalformedFile", reason: "end tag </row> does not match <ro>", offset: 4 })
    expect(same(["<ab></Wd>"]).error).toMatchObject({ _tag: "MalformedFile", reason: "end tag </Wd> does not match <ab>", offset: 4 })
    // an attribute name is trimmed as String.prototype.trim does, and the
    // trimmed name doesn't stand for the untrimmed one in the cache: `b`
    // trimmed from `b\u00A0` is not cached in its slot, which `b\u0120` shares
    expect(same([`<r><a b\u00A0="1"/><a b\u0120="2"/></r>`]).events.filter((e) => e[0] === "open")).toEqual([
      ["open", "r", []],
      ["open", "a", [["b", "1"]]],
      ["open", "a", [["b\u0120", "2"]]]
    ])
    // a local name comes from its own qualified name
    expect(same(["<x:row><y:row/></x:row>"]).events).toEqual([["open", "row", []], ["open", "row", []], ["close", "row", undefined], ["close", "row", undefined]])
  })

  it("a duplicate attribute is found, whatever its quotes and spaces", () => {
    for (const doc of ["<r><a b=\"1\" b=\"2\"/></r>", "<r><a b='1' b = \"2\"/></r>", "<r><a b=\"1\" c=\"2\" b=\"3\"></a></r>"]) {
      expect(same([doc]).error, doc).toMatchObject({ _tag: "MalformedFile", reason: "duplicate attribute b in <a>", offset: 3 })
    }
    // the most attributes the fast path takes, one more, and a duplicate in
    // the last place it takes
    for (const count of [8, 9]) {
      const doc = `<a${Array.from({ length: count }, (_, k) => ` k${k}="${k}"`).join("")}/>`
      expect(same([doc]).events[0], doc).toEqual(["open", "a", Array.from({ length: count }, (_, k) => [`k${k}`, `${k}`])])
    }
    const eighth = `<r><a${Array.from({ length: 7 }, (_, k) => ` k${k}="1"`).join("")} k3="2"/></r>`
    expect(same([eighth]).error).toMatchObject({ _tag: "MalformedFile", reason: "duplicate attribute k3 in <a>", offset: 3 })
    // past the most attributes the fast path takes
    const many = `<r><a${Array.from({ length: 35 }, (_, k) => ` k${k}="1"`).join("")} k20="2"/></r>`
    expect(same([many]).error).toMatchObject({ _tag: "MalformedFile", reason: "duplicate attribute k20 in <a>", offset: 3 })
    const ok = `<a${Array.from({ length: 40 }, (_, k) => ` k${k}="${k}"`).join("")}/>`
    expect(same([ok]).events[0]).toEqual(["open", "a", Array.from({ length: 40 }, (_, k) => [`k${k}`, `${k}`])])
  })

  it("'&' and literal tabs, LF and CR in values are decoded and normalized; a bad reference fails at the tag", () => {
    const { events, error } = same([`<a b="x&amp;y" c="1\t2\n3\r\n4\r5" d="&#9;&#10;&#13;" e='"' f="&lt;&#x41;&gt;"/>`])
    expect(error).toBeUndefined()
    expect(events[0]).toEqual(["open", "a", [["b", "x&y"], ["c", "1 2 3 4 5"], ["d", "\t\n\r"], ["e", "\""], ["f", "<A>"]]])
    // a CR alone is normalized too
    expect(same([`<a b="x\ry"/>`]).events[0]).toEqual(["open", "a", [["b", "x y"]]])
    // a value that needs nothing done next to one that does
    expect(same([`<a b="plain" c="t\tab"/>`]).events[0]).toEqual(["open", "a", [["b", "plain"], ["c", "t ab"]]])
    expect(same([`<r><a b="&bad;"/></r>`]).error).toMatchObject({ _tag: "MalformedFile", reason: "unknown or invalid entity &bad;", offset: 3 })
    expect(same([`<r><a b="x&amp"/></r>`]).error).toMatchObject({ _tag: "MalformedFile", reason: "bad entity reference", offset: 3 })
  })

  it("a bad attribute name in a short tag fails as in the general scan", () => {
    for (const name of ["b<c", "b&", "b!", "b?", "1b", "-b", ".b", "b\u3000c"]) {
      const doc = `<r><a ${name}="1"/></r>`
      expect(same([doc]).error, doc).toMatchObject({ _tag: "MalformedFile", reason: "bad attribute in <a>", offset: 3 })
    }
  })

  it("the depth limit stops at the tag one too deep", () => {
    const l = { ...defaults, maxXmlDepth: 2 }
    expect(same(["<a><b/></a>"], l).error).toBeUndefined()
    expect(same(["<a><b><c/></b></a>"], l).error).toMatchObject({ _tag: "LimitExceeded", limit: "maxXmlDepth", max: 2, actual: 3 })
    expect(same(["<a><b><c x=\"1\"/></b></a>"], l).error).toMatchObject({ _tag: "LimitExceeded", limit: "maxXmlDepth", max: 2, actual: 3 })
  })

  it("maxXmlAttributes counts the values of a tag", () => {
    const two = { ...defaults, maxXmlAttributes: 2 }
    expect(same([`<a x="1" y="2"/>`], two).events[0]).toEqual(["open", "a", [["x", "1"], ["y", "2"]]])
    expect(same([`<a x="1" y="2" z="3"/>`], two).error).toMatchObject({ _tag: "LimitExceeded", limit: "maxXmlAttributes", max: 2, actual: 3 })
    const none = { ...defaults, maxXmlAttributes: 0 }
    expect(same([`<a/>`], none).error).toBeUndefined()
    expect(same([`<a x="1"/>`], none).error).toMatchObject({ _tag: "LimitExceeded", limit: "maxXmlAttributes", max: 0, actual: 1 })
  })

  it("maxStringLength bounds values, names, end tags and text the same way", () => {
    const eight = { ...defaults, maxStringLength: 8 }
    expect(same([`<a b="12345678"/>`], eight).error).toBeUndefined()
    expect(same([`<a b="123456789"/>`], eight).error).toMatchObject({ _tag: "LimitExceeded", limit: "maxStringLength", actual: 9 })
    // the start tag's name is 8 long, but the end tag's part, `/` and the name, is 9
    expect(same([`<aaaaaaaa></aaaaaaaa>`], eight).error).toMatchObject({ _tag: "LimitExceeded", limit: "maxStringLength", actual: 9 })
    expect(same([`<aaaaaaa></aaaaaaa>`], eight).error).toBeUndefined()
    expect(same([`<a>12345678</a>`], eight).events).toEqual([["open", "a", []], ["text", "12345678"], ["close", "a", undefined]])
    expect(same([`<a>123456789</a>`], eight).error).toMatchObject({ _tag: "LimitExceeded", limit: "maxStringLength", actual: 9 })
    // with the default limits, a tag longer than the fast path takes is read as well
    const long = "v".repeat(2000)
    expect(same([`<a b="${long}" c="1"/>`]).events[0]).toEqual(["open", "a", [["b", long], ["c", "1"]]])
  })

  it("a second root element is rejected after a self-closing one", () => {
    expect(same(["<a/><b/>"]).error).toMatchObject({ _tag: "MalformedFile", reason: "more than one root element", offset: 4 })
  })

  it("the handler's error from a tag read by the fast path stops tokenizing", () => {
    const { events, error } = same(["<r><e/><b/></r>"])
    expect(error).toMatchObject({ _tag: "MalformedFile", reason: "the handler failed" })
    expect(events).toEqual([["open", "r", []], ["open", "e", []]])
  })

  it("the fast paths take every short tag that lies within a piece, and no other", () => {
    const fastTags = (pieces: ReadonlyArray<string>, limits: Limits = defaults) => {
      const tokenizer = new XmlTokenizer({ open: () => undefined, close: () => undefined }, limits)
      for (const piece of pieces) expect(tokenizer.feed(piece)).toBeUndefined()
      expect(tokenizer.end()).toBeUndefined()
      return tokenizer.fastTagsRead
    }
    // <r>, two <c>, a prefixed <x:v>, and the end tags of x:v, the second c and r
    const doc = `<r><c a="1" b='2'/><c a="&amp;"><x:v>x</x:v></c></r>`
    expect(fastTags([doc])).toBe(7)
    // a start tag split across pieces, or an end tag, goes to the general scan
    expect(fastTags([`<r><c a="`, `1"/></r>`])).toBe(2)
    expect(fastTags([`<r><c/></`, `r>`])).toBe(2)
    // and so do a tag with more attributes than the fast path takes, a tag
    // longer than it takes, and an end tag with a space
    const nine = `<c${Array.from({ length: 9 }, (_, k) => ` k${k}="1"`).join("")}/>`
    expect(fastTags([`<r>${nine}<c b="${"v".repeat(1100)}"/><c></c ></r>`])).toBe(3)
    // at the bound: a start tag of 1024 characters after its '<' ('>'
    // included) is taken, one of 1025 is not, whether it ends in '/>' or '>'
    const selfClosing = (length: number) => `<c a="${"v".repeat(length - 8)}"/>`
    const open = (length: number) => `<c a="${"v".repeat(length - 7)}"></c>`
    expect(selfClosing(1024).length).toBe(1025)
    expect(open(1024).indexOf(">")).toBe(1024)
    // <r>, the start tag when it is short enough, the end tags of c and r
    expect(fastTags([`<r>${selfClosing(1024)}</r>`])).toBe(3)
    expect(fastTags([`<r>${selfClosing(1025)}</r>`])).toBe(2)
    expect(fastTags([`<r>${open(1024)}</r>`])).toBe(4)
    expect(fastTags([`<r>${open(1025)}</r>`])).toBe(3)
    // and a value whose closing quote is the last character the bound
    // reaches, with the '>' just past it
    expect(fastTags([`<r><c a="${"v".repeat(1018)}"></c></r>`])).toBe(3)
    // either way, the events and work are the general scan's
    for (const length of [1023, 1024, 1025, 1026]) {
      expect(same([`<r>${selfClosing(length)}${open(length)}</r>`]).error).toBeUndefined()
    }
  })

  it("cached names don't keep the pieces they were read from alive", () => {
    // a full garbage collection, so that heap use counts only what is reachable
    setFlagsFromString("--expose-gc")
    const gc = runInNewContext("gc") as () => void
    const letters = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ"
    const tokenizer = new XmlTokenizer({ open: () => undefined, close: () => undefined }, { ...defaults, maxStringLength: 1 << 20 })
    expect(tokenizer.feed("<r>")).toBeUndefined()
    const filler = "x".repeat(256 * 1024)
    gc()
    const before = process.memoryUsage().heapUsed
    // pieces of 256 KiB, each with an element name and an attribute name in
    // slots of their own: 52 names of each length, 13 (the shortest a slice
    // can share memory at) to 15 and 31 (the longest cached). Kept as
    // slices, the element or attribute names of any one length would hold
    // 13 MB
    let k = 0
    for (const length of [13, 14, 15, 31]) {
      for (const letter of letters) {
        k++
        const name = letter + "n".repeat(length - 1)
        const attribute = letter + "m".repeat(length - 1)
        // built anew, so that the piece is a string of its own
        const piece = `<${name} ${attribute}="1"/>` + filler.slice(0, filler.length - k) + "y".repeat(k)
        expect(tokenizer.feed(piece)).toBeUndefined()
      }
    }
    gc()
    const held = process.memoryUsage().heapUsed - before
    expect(tokenizer.feed("</r>")).toBeUndefined()
    expect(held).toBeLessThan(8 * 1024 * 1024)
  })

  describe("in a skipped subtree (the handler skips <s>), attributes and text are checked in place", () => {
    const eight = { ...defaults, maxStringLength: 8 }

    it("text and attributes no one reads still pass or fail as in the general scan", () => {
      const { events, error } = same([`<r><s a="1" b="x&amp;y"><c d="&#9;" e="t\tab">a&lt;b\r\nc</c>plain</s>after</r>`])
      expect(error).toBeUndefined()
      // nothing of the subtree comes, and the text after it does
      expect(events).toEqual([["open", "r", []], ["open", "s", [["a", "1"], ["b", "x&y"]]], ["text", "after"], ["close", "r", undefined]])
      // a self-closing skipped element ends the skip at once
      expect(same([`<r><s/>x<c/></r>`]).events).toEqual([["open", "r", []], ["open", "s", []], ["text", "x"], ["open", "c", []], ["close", "c", undefined], ["close", "r", undefined]])
    })

    it("maxStringLength bounds a text run, also one split across pieces", () => {
      expect(same([`<r><s>12345678</s></r>`], eight).error).toBeUndefined()
      expect(same([`<r><s>123456789</s></r>`], eight).error).toMatchObject({ _tag: "LimitExceeded", limit: "maxStringLength", max: 8, actual: 9 })
      expect(same([`<r><s><c>123456789</c></s></r>`], eight).error).toMatchObject({ _tag: "LimitExceeded", limit: "maxStringLength", actual: 9 })
      expect(same([`<r><s>12345`, `6789</s></r>`], eight).error).toMatchObject({ _tag: "LimitExceeded", limit: "maxStringLength", actual: 9 })
      expect(same([`<r><s>1234`, `5678</s></r>`], eight).error).toBeUndefined()
      // a run that fails on its length doesn't get to its bad reference
      expect(same([`<r><s>&bad;5678</s></r>`], eight).error).toMatchObject({ _tag: "LimitExceeded", limit: "maxStringLength", actual: 9 })
    })

    it("a bad reference in text fails at the run's start, also split across pieces", () => {
      expect(same([`<r><s>ab&bad;c</s></r>`]).error).toMatchObject({ _tag: "MalformedFile", reason: "unknown or invalid entity &bad;", offset: 6 })
      expect(same([`<r><s><c/>x&amp</s></r>`]).error).toMatchObject({ _tag: "MalformedFile", reason: "bad entity reference", offset: 10 })
      expect(same([`<r><s>a&am`, `p;b</s></r>`]).error).toBeUndefined()
      expect(same([`<r><s>a&ba`, `d;b</s></r>`]).error).toMatchObject({ _tag: "MalformedFile", reason: "unknown or invalid entity &bad;", offset: 6 })
      // line ends are normalized before the reference is read, so its name in the reason is the same
      expect(same([`<r><s>&#\r\n;</s></r>`]).error).toMatchObject({ _tag: "MalformedFile", reason: "unknown or invalid entity &#\n;", offset: 6 })
      // a run that ends the input isn't a whole run: it fails at the end
      expect(same([`<r><s>&bad;`]).error).toMatchObject({ _tag: "MalformedFile", reason: "unknown or invalid entity &bad;", offset: 6 })
    })

    it("a bad reference, a bad name or a duplicate in an attribute fails at its tag", () => {
      expect(same([`<r><s><a b="&bad;"/></s></r>`]).error).toMatchObject({ _tag: "MalformedFile", reason: "unknown or invalid entity &bad;", offset: 6 })
      expect(same([`<r><s><a b="1" c="x&amp"/></s></r>`]).error).toMatchObject({ _tag: "MalformedFile", reason: "bad entity reference", offset: 6 })
      expect(same([`<r><s><a 1b="1"/></s></r>`]).error).toMatchObject({ _tag: "MalformedFile", reason: "bad attribute in <a>", offset: 6 })
      for (const doc of [`<r><s><a b="1" b="2"/></s></r>`, `<r><s><a b="&amp;" c='2' b="3"></a></s></r>`, `<r><s><a b="1" b="&bad;"/></s></r>`]) {
        expect(same([doc]).error, doc).toMatchObject({ _tag: "MalformedFile", reason: "duplicate attribute b in <a>", offset: 6 })
      }
      // the names of one tag don't count as duplicates in the next
      expect(same([`<r><s><a b="1" c="2"/><a c="3" b="4"/></s></r>`]).error).toBeUndefined()
      const eighth = `<r><s><a${Array.from({ length: 7 }, (_, k) => ` k${k}="1"`).join("")} k3="2"/></s></r>`
      expect(same([eighth]).error).toMatchObject({ _tag: "MalformedFile", reason: "duplicate attribute k3 in <a>", offset: 6 })
    })

    it("the fast path reads short tags with attributes in a skipped subtree", () => {
      const skipping: XmlHandler = {
        open: (name, _, element) => {
          if (name === "s") element.skip()
          return undefined
        },
        close: () => undefined
      }
      const tokenizer = new XmlTokenizer(skipping, defaults)
      expect(tokenizer.feed(`<r><s><c a="1" b="2"/><c a="&amp;" t='x'><v>1</v></c></s></r>`)).toBeUndefined()
      expect(tokenizer.end()).toBeUndefined()
      // r, s, both c, v and the end tags of v, c, s and r
      expect(tokenizer.fastTagsRead).toBe(9)
    })

    it("the depth, attribute and length limits stop at the same tag", () => {
      const l = { ...defaults, maxXmlDepth: 3 }
      expect(same(["<r><s><c/></s></r>"], l).error).toBeUndefined()
      expect(same(["<r><s><c><d x=\"1\"/></c></s></r>"], l).error).toMatchObject({ _tag: "LimitExceeded", limit: "maxXmlDepth", max: 3, actual: 4 })
      const two = { ...defaults, maxXmlAttributes: 2 }
      expect(same([`<r><s><a x="1" y="2" z="3"/></s></r>`], two).error).toMatchObject({ _tag: "LimitExceeded", limit: "maxXmlAttributes", max: 2, actual: 3 })
      expect(same([`<r><s><a b="123456789"/></s></r>`], eight).error).toMatchObject({ _tag: "LimitExceeded", limit: "maxStringLength", actual: 9 })
    })
  })
})
