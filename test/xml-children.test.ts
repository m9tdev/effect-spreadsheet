/**
 * The tokenizer's child readers (`XmlElement.readChildren`): which children
 * are offered to the reader, and that a child it reads counts the same work
 * as one the tokenizer reads.
 */
import { describe, expect, it } from "vitest"
import { type ChildReader, type XmlHandler, XmlTokenizer } from "../src/internal/xml/tokenizer.ts"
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
