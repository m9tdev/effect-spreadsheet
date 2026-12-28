/**
 * The tokenizer's child readers (`XmlElement.readChildren`) and child
 * start-tag readers (`XmlElement.readChildTags`): which children are
 * offered to the reader, and that a child it reads counts the same work as
 * one the tokenizer reads.
 */
import { describe, expect, it } from "vitest"
import { type ChildReader, type StartTagReader, type XmlAttributes, type XmlHandler, XmlTokenizer } from "../src/internal/xml/tokenizer.ts"
import { MalformedFile } from "../src/SpreadsheetError.ts"
import * as SpreadsheetLimits from "../src/SpreadsheetLimits.ts"
import { counter } from "./helpers/meter.ts"

/**
 * Tokenizes `pieces` with a handler that logs its calls: `<p>` (and `<p2>`)
 * ask for their children to be read by a reader that takes `<x/>` whole
 * (logged "read x"), unless `offer` is off; `<t>` collects its text, `<o>`
 * leaves it out, `<q>` is skipped and asks for its children too.
 */
const run = (pieces: ReadonlyArray<string>, offer = true) => {
  const log: Array<string> = []
  const reader: ChildReader = (piece, at, scope) => {
    if (!piece.startsWith("<x/>", at)) return -1
    log.push("read x")
    scope.tags = 1
    return at + 4
  }
  const handler: XmlHandler = {
    open: (name, _, element) => {
      log.push(`open ${name}`)
      if (offer && (name === "p" || name === "p2" || name === "q")) element.readChildren(reader)
      if (name === "t") element.collect()
      if (name === "o") element.omitText()
      if (name === "q") element.skip()
      return undefined
    },
    close: (name, text) => void log.push(text === undefined ? `close ${name}` : `close ${name} ${JSON.stringify(text)}`)
  }
  const characters = counter("characters")
  const tokenizer = new XmlTokenizer(handler, SpreadsheetLimits.defaults, "part.xml", characters)
  let error = undefined
  for (const piece of pieces) error ??= tokenizer.feed(piece)
  error ??= tokenizer.end()
  return { log, error, work: characters.total() }
}

describe("xml child readers", () => {
  it("offers the element's direct children only, while it is open", () => {
    const xml = "<r><p><x/> <x/><y><x/></y><x/></p><x/><s><x/></s></r>"
    const { log, error, work } = run([xml])
    expect(error).toBeUndefined()
    expect(log).toEqual([
      "open r",
      "open p",
      "read x",
      "read x",
      "open y",
      "open x",
      "close x",
      "close y",
      "read x",
      "close p",
      "open x",
      "close x",
      "open s",
      "open x",
      "close x",
      "close s",
      "close r"
    ])
    // the work is the tokenizer's own for the same characters
    expect(work).toBe(run([xml], false).work)
  })

  it("doesn't offer children inside collected or left-out text, nor those of a skipped element", () => {
    expect(run(["<t><p><x/>a</p></t>"]).log).toEqual(["open t", "open p", "open x", "close x", "close p", "close t \"a\""])
    expect(run(["<t><o><p><x/></p></o></t>"]).log).toEqual(["open t", "open o", "open p", "open x", "close x", "close p", "close o", "close t \"\""])
    // a skipped element's subtree has no events, read or not, and its reader ends with it
    expect(run(["<r><q><x/></q><s><x/></s></r>"]).log).toEqual(["open r", "open q", "open s", "open x", "close x", "close s", "close r"])
  })

  it("keeps the outer element's reader while one is open", () => {
    expect(run(["<p><p2><x/></p2><x/></p>"]).log).toEqual(["open p", "open p2", "open x", "close x", "close p2", "read x", "close p"])
  })

  it("reads the child the usual way when the reader leaves it, or it is split", () => {
    const pieces = ["<p><x", "/><x/><z/></p>"]
    expect(run(pieces).log).toEqual(["open p", "open x", "close x", "read x", "open z", "close z", "close p"])
    expect(run(pieces).work).toBe(run(pieces, false).work)
  })
})

/**
 * Tokenizes `pieces` with a handler that logs its calls and the attributes
 * it gets: `<p>` (and `<p2>`) ask for their children's start tags to be
 * read by a reader that takes `<x ...>`, `<xy ...>` and `<x .../>` tags
 * within the piece and hands on their first attribute only (logged "read x"), unless
 * `offer` is off; `<q>` is skipped and asks for them too; an `<x>` whose
 * first attribute is `a="bad"` fails.
 */
const runTags = (pieces: ReadonlyArray<string>, offer = true) => {
  const log: Array<string> = []
  const failure = new MalformedFile({ format: "xlsx", reason: "bad x" })
  let given: XmlAttributes = []
  const reader: StartTagReader = {
    get attributes() {
      return given
    },
    read(piece, at) {
      const gt = piece.indexOf(">", at)
      if (gt < 0 || !/^<xy?[ />]/.test(piece.slice(at, gt + 1))) return -1
      const first = /^<xy? (\w+)="(\w*)"/.exec(piece.slice(at, gt + 1))
      given = first === null ? [] : [[first[1]!, first[2]!]]
      log.push("read x")
      return gt + 1
    }
  }
  const handler: XmlHandler = {
    open: (name, attributes, element) => {
      log.push(`open ${name}${attributes.map(([k, v]) => ` ${k}=${v}`).join("")}`)
      if (offer && (name === "p" || name === "p2" || name === "q")) element.readChildTags(reader)
      if (name === "q") element.skip()
      if (name === "x" && attributes[0]?.[1] === "bad") return failure
      return undefined
    },
    close: (name) => void log.push(`close ${name}`)
  }
  const characters = counter("characters")
  const tokenizer = new XmlTokenizer(handler, SpreadsheetLimits.defaults, "part.xml", characters)
  let error = undefined
  for (const piece of pieces) error ??= tokenizer.feed(piece)
  error ??= tokenizer.end()
  return { log, error, work: characters.total() }
}

describe("xml child start-tag readers", () => {
  it("offers the start tags of the element's direct children only, and opens them with the reader's attributes", () => {
    const xml = `<r><p><x a="1" b="2">t<x a="3"/></x><x/><y a="4"/></p><x a="5"/></r>`
    const { log, error, work } = runTags([xml])
    expect(error).toBeUndefined()
    expect(log).toEqual([
      "open r",
      "open p",
      "read x",
      "open x a=1",
      // a grandchild isn't offered
      "open x a=3",
      "close x",
      "close x",
      "read x",
      "open x",
      "close x",
      // a child the reader leaves is read as usual
      "open y a=4",
      "close y",
      "close p",
      "open x a=5",
      "close x",
      "close r"
    ])
    // the work is the tokenizer's own for the same characters
    expect(work).toBe(runTags([xml], false).work)
  })

  it("reads each tag's own name, and offers nothing once the element ends", () => {
    expect(runTags([`<r><p><x a="1"/><xy a="2"/><x a="3"/></p><s><x a="4"/></s></r>`]).log).toEqual([
      "open r",
      "open p",
      "read x",
      "open x a=1",
      "close x",
      "read x",
      "open xy a=2",
      "close xy",
      "read x",
      "open x a=3",
      "close x",
      "close p",
      // a sibling of the element at the same depth isn't offered its children
      "open s",
      "open x a=4",
      "close x",
      "close s",
      "close r"
    ])
  })

  it("keeps the outer element's reader while one is open, and offers nothing in a skipped element", () => {
    expect(runTags([`<p><p2><x a="1"/></p2><x a="2"/></p>`]).log).toEqual(["open p", "open p2", "open x a=1", "close x", "close p2", "read x", "open x a=2", "close x", "close p"])
    expect(runTags([`<r><q><x a="1"/></q><x a="2"/></r>`]).log).toEqual(["open r", "open q", "open x a=2", "close x", "close r"])
  })

  it("gives the handler's error for a tag the reader read, and reads a split tag as usual", () => {
    const failed = runTags([`<p><x a="bad"/><x a="1"/></p>`])
    expect(failed.error).toMatchObject({ _tag: "MalformedFile", reason: "bad x" })
    expect(failed.log).toEqual(["open p", "read x", "open x a=bad"])
    const pieces = [`<p><x a="1"`, ` b="2"/><x a="3"/></p>`]
    expect(runTags(pieces).log).toEqual(["open p", "open x a=1 b=2", "close x", "read x", "open x a=3", "close x", "close p"])
    expect(runTags(pieces).work).toBe(runTags(pieces, false).work)
  })
})
