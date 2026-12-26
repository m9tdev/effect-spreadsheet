/**
 * The XML tokenizer with its fast paths on against the same tokenizer with
 * them off (the general scan alone), fed the same pieces in lockstep: the
 * handler calls, the errors and the work counted after each piece must be
 * the same. Used by the fast-path tests and by `scripts/xml-differential.ts`.
 */
import fc from "fast-check"
import { type XmlElement, type XmlHandler, XmlTokenizer } from "../../src/internal/xml/tokenizer.ts"
import { MalformedFile, type SpreadsheetError } from "../../src/SpreadsheetError.ts"
import * as SpreadsheetLimits from "../../src/SpreadsheetLimits.ts"

type Limits = SpreadsheetLimits.Limits
const defaults = SpreadsheetLimits.defaults

/**
 * What the handler asks for, as it records every call:
 * - `events`: nothing (every element's events come);
 * - `requests`: it skips `<s>`, collects the text of `<t>`, leaves `<o>`'s
 *   text out of collected text and fails on `<e>`;
 * - `reader`: what the worksheet and shared-string readers ask for:
 *   collects `<t>`, `<v>` and `<f>`, skips `<extLst>`, leaves `<rPh>` out;
 * - `details`: what the sheet-details reader asks for: skips every `<c>`
 *   (so its `<v>`, `<f>` and `<is>` are read as a skipped subtree) and
 *   `<extLst>`;
 * - `skipRoot`: skips the root element's every child, so that the whole
 *   document below it is a skipped subtree.
 */
export type HandlerMode = "events" | "requests" | "reader" | "details" | "skipRoot"

/** A handler that records every call as a flat list of strings and numbers. */
class Recorder implements XmlHandler {
  readonly log: Array<string | number> = []
  private readonly mode: HandlerMode
  private depth = 0
  constructor(mode: HandlerMode) {
    this.mode = mode
  }

  open = (name: string, attributes: ReadonlyArray<readonly [string, string]>, element: XmlElement) => {
    const log = this.log
    log.push("open", name, attributes.length)
    // progress: one attribute per iteration
    for (const [key, value] of attributes) log.push(key, value)
    let skip = false
    if (this.mode === "requests") {
      if (name === "s") skip = true
      else if (name === "t") element.collect()
      else if (name === "o") element.omitText()
      else if (name === "e") return new MalformedFile({ format: "xml", reason: "the handler failed" })
    } else if (this.mode === "reader") {
      if (name === "t" || name === "v" || name === "f") element.collect()
      else if (name === "extLst") skip = true
      else if (name === "rPh") element.omitText()
    } else if (this.mode === "details") {
      skip = name === "c" || name === "extLst"
    } else if (this.mode === "skipRoot") {
      skip = this.depth === 1
    }
    // the depth counts the open elements whose close comes: a skipped one's doesn't
    if (skip) element.skip()
    else this.depth++
    return undefined
  }

  close = (name: string, text: string | undefined) => {
    this.depth--
    this.log.push("close", name, text === undefined ? -1 : text.length, text ?? "")
    return undefined
  }

  text = (value: string) => {
    this.log.push("text", value)
    return undefined
  }
}

/** Every field of an error, as text, so that a different reason, offset or count shows. */
const errorText = (error: SpreadsheetError | undefined): string => (error === undefined ? "none" : JSON.stringify({ ...error, _tag: error._tag }))

/** One tokenizer, its handler's record and its work count. */
const side = (limits: Limits, mode: HandlerMode, fastPaths: boolean) => {
  const recorder = new Recorder(mode)
  let work = 0
  const tokenizer = new XmlTokenizer(recorder, limits, "part.xml", {
    add: (unit, count) => {
      if (unit === "characters") work += count
    },
    turn: () => {}
  }, fastPaths)
  return { recorder, tokenizer, work: () => work }
}

/** Where two logs first differ, or -1. */
const firstDifference = (a: ReadonlyArray<string | number>, b: ReadonlyArray<string | number>): number => {
  const n = Math.min(a.length, b.length)
  // progress: k increases up to n
  for (let k = 0; k < n; k++) if (a[k] !== b[k]) return k
  return a.length === b.length ? -1 : n
}

/**
 * Feeds `pieces` to a tokenizer with the fast paths and to one without,
 * piece by piece, then ends both. Returns undefined if every handler call,
 * error and work count matched after each piece, else what differed
 * first.
 */
export const differ = (pieces: Iterable<string>, limits: Limits = defaults, mode: HandlerMode = "events"): string | undefined => {
  const fast = side(limits, mode, true)
  const general = side(limits, mode, false)
  let index = 0
  const check = (step: string, a: SpreadsheetError | undefined, b: SpreadsheetError | undefined): string | undefined => {
    const at = firstDifference(fast.recorder.log, general.recorder.log)
    if (at >= 0) {
      const show = (log: ReadonlyArray<string | number>) => JSON.stringify(log.slice(Math.max(0, at - 4), at + 4))
      return `${step}: handler calls differ at ${at}: fast ${show(fast.recorder.log)} general ${show(general.recorder.log)}`
    }
    if (errorText(a) !== errorText(b)) return `${step}: errors differ: fast ${errorText(a)} general ${errorText(b)}`
    if (fast.work() !== general.work()) return `${step}: work differs: fast ${fast.work()} general ${general.work()}`
    // the logs matched up to here: drop them, so that a long part needs no memory for them
    fast.recorder.log.length = 0
    general.recorder.log.length = 0
    return undefined
  }
  // progress: one piece per iteration
  for (const piece of pieces) {
    const a = fast.tokenizer.feed(piece)
    const b = general.tokenizer.feed(piece)
    const found = check(`piece ${index++}`, a, b)
    if (found !== undefined) return found
    if (a !== undefined) return undefined
  }
  return check("end", fast.tokenizer.end(), general.tokenizer.end())
}

/** `s` cut at `cuts` (positions, clamped and deduplicated). */
export const splitAt = (s: string, cuts: ReadonlyArray<number>): Array<string> => {
  const points = [...new Set(cuts.map((c) => Math.max(0, Math.min(s.length, c))))].sort((a, b) => a - b)
  const out: Array<string> = []
  let last = 0
  // progress: one cut per iteration
  for (const p of points) {
    out.push(s.slice(last, p))
    last = p
  }
  out.push(s.slice(last))
  return out
}

// Names that share a cache slot (the same length and (first + 5 * last
// character) & 0x7F: a, á, š; ab, Wd), prefixes of each other (ro, row,
// rows), with a prefix (x:c and x:v share their first characters), and the
// handlers' special ones.
const NAMES = ["a", "á", "š", "ab", "Wd", "ac", "ro", "row", "rows", "x:row", "x:c", "x:v", "b", "s", "t", "o", "e", "c", "v", "f"]
const VALUES = ["1", "", "a&amp;b", "x\ty", "l\nm", "c\r\nd", "x\ry", "&#9;", "&#10;", "&bad;", "&", "<", ">", "'", "\"", "é", "&lt;&gt;"]
// (U+00A0 is not an XML space, but String.prototype.trim, used on attribute names, takes it)
const SPACE = fc.constantFrom("", "", "", " ", "\t", "\n", "\r\n", "  ", "\u00A0")
const QUOTE = fc.constantFrom("\"", "'")

const attribute = fc.tuple(fc.constantFrom(...NAMES, "r", "rr", "x:r", "1b", "b<", "b\u0120"), SPACE, SPACE, QUOTE, fc.constantFrom(...VALUES), fc.constant(" "))
  .map(([name, s1, s2, q, value, s3]) => `${s3}${name}${s1}=${s2}${q}${value}${q}`)
const startTag = fc.tuple(fc.constantFrom(...NAMES), fc.array(attribute, { maxLength: 10 }), SPACE, fc.boolean())
  .map(([name, attributes, space, selfClosing]) => `<${name}${attributes.join("")}${space}${selfClosing ? "/" : ""}>`)
const endTag = fc.tuple(fc.constantFrom(...NAMES), SPACE, fc.boolean()).map(([name, space, gap]) => `</${gap ? " " : ""}${name}${space}>`)
const TOKEN = fc.oneof(
  { weight: 6, arbitrary: startTag },
  { weight: 6, arbitrary: endTag },
  { weight: 3, arbitrary: fc.constantFrom("x", "text", " ", "\r\n", "&amp;", "&#13;", "&bad;", "é", "\t") },
  { weight: 1, arbitrary: fc.constantFrom("<!-- c -->", "<![CDATA[d]]>", "<?p i?>", "<", ">", "/", "=", "\"", "'", "&", "<!D", "<>", "</>") },
  // a tag longer than the fast path takes, and one with more attributes than it takes
  { weight: 1, arbitrary: fc.constantFrom(`<a b="${"v".repeat(1100)}">`, `<b${Array.from({ length: 40 }, (_, k) => ` k${k}="${k}"`).join("")}/>`) }
)

/** A small change to a document: a character deleted, inserted or replaced. */
const MUTATION = fc.tuple(fc.nat(), fc.constantFrom("delete", "insert", "replace"), fc.constantFrom("<", ">", "/", "\"", "'", "=", " ", "a", "&", ";", "\n"))
const mutate = (doc: string, mutations: ReadonlyArray<readonly [number, string, string]>): string => {
  let out = doc
  // progress: one mutation per iteration
  for (const [at, kind, c] of mutations) {
    const p = out.length === 0 ? 0 : at % out.length
    out = kind === "delete" ? out.slice(0, p) + out.slice(p + 1) : kind === "insert" ? out.slice(0, p) + c + out.slice(p) : out.slice(0, p) + c + out.slice(p + 1)
  }
  return out
}

/** Random XML-ish documents in a `<row>` root, with up to 3 random mutations. */
export const DOCUMENT: fc.Arbitrary<string> = fc.tuple(fc.array(TOKEN, { maxLength: 40 }), fc.array(MUTATION, { maxLength: 3 }))
  .map(([tokens, mutations]) => mutate(`<row>${tokens.join("")}</row>`, mutations))

/** Cut positions for `splitAt`. */
export const CUTS: fc.Arbitrary<Array<number>> = fc.array(fc.nat(5000), { maxLength: 8 })

/** The default limits, or small ones that the documents reach. */
export const LIMITS: fc.Arbitrary<Limits> = fc.oneof(
  fc.constant(defaults),
  fc.record({
    maxStringLength: fc.oneof(fc.integer({ min: 0, max: 40 }), fc.constant(2000)),
    maxXmlAttributes: fc.oneof(fc.integer({ min: 0, max: 4 }), fc.constant(512)),
    maxXmlDepth: fc.oneof(fc.integer({ min: 1, max: 6 }), fc.constant(128))
  }).map((small) => ({ ...defaults, ...small }))
)

export const HANDLER_MODE: fc.Arbitrary<HandlerMode> = fc.constantFrom("events", "requests", "reader", "details", "skipRoot")
