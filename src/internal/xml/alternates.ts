/**
 * Markup compatibility (ECMA-376 Part 3): which branch of an
 * `mc:AlternateContent` is read. Its `mc:Choice` and `mc:Fallback`
 * children are versions of the same content for different applications, so
 * exactly one counts: the first Choice whose `Requires` names only
 * namespaces known here (`KNOWN`), else the Fallback, else none.
 *
 * It is decided at each branch's start tag, as the document is read as a
 * stream: whether a Fallback comes after a Choice isn't known there.
 *
 * `Requires` lists prefixes, so the ones bound to a known namespace are
 * tracked. The three elements themselves are matched by local name, as
 * all elements are here.
 *
 * @internal
 */
import { attr, type XmlAttributes } from "./tokenizer.ts"

/**
 * The namespaces a Choice may require and be read: the main spreadsheet
 * schema (transitional and strict), and Excel's own extensions of 2010
 * (`x14`) and 2013 (`x15`), the ones Excel's files in the test corpus
 * require. Those leave the elements read here as the main schema has them
 * (what they add is ignored), and Excel reads these Choices too.
 */
const KNOWN: ReadonlySet<string> = new Set([
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
  "http://purl.oclc.org/ooxml/spreadsheetml/main",
  "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
  "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
])

/**
 * The open `mc:AlternateContent` elements of a document, and the prefixes
 * in scope. Make one per document. `enter` and `leave` run for every
 * element read, cells included, so what most elements need is kept small.
 */
export class Alternates {
  /** The prefixes bound to a known namespace at this point of the document. */
  private readonly known = new Set<string>()
  /** The prefixes that became known, or stopped being so, at an open element: undone at its end. */
  private readonly changed: Array<{ readonly depth: number; readonly prefix: string }> = []
  /** The open `mc:AlternateContent` elements, and whether a branch of each was read. */
  private readonly open: Array<{ readonly depth: number; taken: boolean }> = []
  /** The depth of the innermost `mc:AlternateContent`, or -1. */
  private innermost = -1
  /** The depth of the innermost element with something to undo at its end (it is in `changed` or `open`), or -1. */
  private marked = -1

  /**
   * An element opens at `depth`: false if it is a branch not to read. Then
   * its subtree must be skipped, and `leave` isn't called for it.
   */
  enter(name: string, attributes: XmlAttributes, depth: number): boolean {
    // progress: k increases up to attributes.length (bounded by maxXmlAttributes)
    for (let k = 0; k < attributes.length; k++) {
      // a cheap first test: most attributes don't start with an x
      if (attributes[k]![0].charCodeAt(0) === 0x78) this.bind(attributes[k]![0], attributes[k]![1], depth)
    }
    if (this.innermost === depth - 1 && (name === "Choice" || name === "Fallback")) {
      const parent = this.open[this.open.length - 1]!
      if (parent.taken || (name === "Choice" && !this.understands(attributes))) {
        this.leave(depth)
        return false
      }
      parent.taken = true
    } else if (name === "AlternateContent") {
      this.open.push({ depth, taken: false })
      this.innermost = this.marked = depth
    }
    return true
  }

  /** The element at `depth` ends (or its subtree is skipped after `enter`). */
  leave(depth: number): void {
    if (this.marked === depth) this.undo(depth)
  }

  /** An attribute: if it binds a prefix (`xmlns:p`), whether that prefix is known from here on. */
  private bind(key: string, value: string, depth: number): void {
    if (!key.startsWith("xmlns:")) return
    const prefix = key.slice(6)
    if (KNOWN.has(value) === this.known.has(prefix)) return
    this.flip(prefix)
    this.changed.push({ depth, prefix })
    this.marked = depth
  }

  private undo(depth: number): void {
    if (this.innermost === depth) {
      this.open.pop()
      this.innermost = this.open[this.open.length - 1]?.depth ?? -1
    }
    // progress: each iteration takes one change off the list
    while (this.changed[this.changed.length - 1]?.depth === depth) this.flip(this.changed.pop()!.prefix)
    this.marked = Math.max(this.innermost, this.changed[this.changed.length - 1]?.depth ?? -1)
  }

  private flip(prefix: string): void {
    if (!this.known.delete(prefix)) this.known.add(prefix)
  }

  /** Whether a Choice requires only known namespaces. One without `Requires` (invalid) requires none, so it is read. */
  private understands(attributes: XmlAttributes): boolean {
    const requires = attr(attributes, "Requires") ?? ""
    return requires.split(/\s+/).every((prefix) => prefix === "" || this.known.has(prefix))
  }
}
