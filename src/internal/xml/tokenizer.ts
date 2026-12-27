/**
 * A small streaming XML tokenizer for spreadsheet parts.
 *
 * Feed it text in pieces of any size (a piece may end anywhere, even inside
 * a tag, an attribute value, an entity or a comment); it calls the handler
 * for start tags, end tags and text, in document order.
 *
 * Supported: elements and attributes (single or double quotes), text,
 * CDATA sections, comments and processing instructions (both skipped), the
 * five predefined entities and numeric character references. Not
 * supported, on purpose: DTDs (`<!DOCTYPE` fails with `MalformedFile`, so
 * there are no entity definitions to expand or fetch) and any other
 * declaration.
 *
 * Checked: one root element, matching end tags, nothing but whitespace
 * outside the root, unique attribute names, valid character references.
 * Limits: element depth (`maxXmlDepth`), attribute values in one tag
 * (`maxXmlAttributes`), and, each on its own, by `maxStringLength`: a text
 * run (and collected text), an attribute value, the markup before, between
 * and after a tag's values (its names, `=`, whitespace and a `/`), and the
 * content of a comment, processing instruction or CDATA section. A whole
 * tag (between `<` and `>`) is bounded too, by `tagBound`. A tag is checked
 * as it is scanned, so a tag split across pieces holds at most that, plus
 * one piece.
 *
 * Normalized as XML 1.0 says: line ends in text and CDATA (§2.11: CRLF and
 * a lone CR become LF), and literal whitespace in attribute values (§3.3.3:
 * tab, LF and CR become a space); characters written as references are
 * kept.
 *
 * Lenient on purpose (spreadsheet writers don't produce these, and
 * rejecting them buys no safety): control characters in text, `<` inside
 * attribute values, no space between attributes, a space after `</`, names
 * with more than one colon (the part after the first colon is the local
 * name), and an `<?xml ...?>` declaration anywhere (it is skipped like any
 * processing instruction).
 *
 * Errors carry the offset (in characters) of the tag or text run they are
 * about, the same however the input is split.
 *
 * A handler can ask, when an element opens, for its subtree to be skipped
 * (no events from inside it, nor its end tag), for its text to be collected
 * (handed to `close`, bounded as a whole by `maxStringLength`), or for its
 * text to be left out of collected text. Skipped content is still read and
 * checked like any other.
 *
 * Cost: every character is examined a bounded number of times (counted in
 * `work`, and handed to the work meter after each piece); a token split
 * across many pieces is collected in parts and joined once.
 *
 * Fast paths: spreadsheet parts are mostly short tags with a few repeated
 * names, so a start tag that lies within the piece and is short
 * (`FAST_TAG`, `FAST_ATTRIBUTES`) is parsed in one pass instead of being
 * scanned for its '>' and then parsed, and so is an end tag that closes
 * the open element. Their names are interned in small tables
 * (`ELEMENT_NAMES`), so a repeated one is matched in place, without a
 * slice or a name check. A fast path gives up, before it changes any
 * state, on anything unusual (a split, a long tag, a bad name or
 * reference, a duplicate attribute, a second root, the depth limit); the
 * general scan, unchanged, then reads the same input and reports what is
 * wrong. The events, the errors and the work counted are the same either
 * way.
 *
 * A handler may also read an element's children itself (`readChildren`):
 * a part reader that knows the usual shape of an element (a worksheet's
 * cells) reads a whole child in place, start tag to end tag, instead of
 * taking its events; it gives up on anything else, before any change, and
 * the tokenizer then reads the child as usual. It reads only what the
 * tokenizer would read without an error or a limit, and the tokenizer
 * counts the same work for it. In the same way, it may read only the start
 * tags of an element's children (`readChildTags`), handing on the
 * attributes it reads (a worksheet's row tags, of which it reads two).
 *
 * @internal
 */
import { absurd } from "effect/Function"
import { LimitExceeded, MalformedFile, type SpreadsheetError } from "../../SpreadsheetError.ts"
import { type Meter, noMeter } from "../meter.ts"

/** Attributes of a start tag: `[qualified name, decoded value]` pairs, in document order. */
export type XmlAttributes = ReadonlyArray<readonly [string, string]>

/** The value of attribute `name` (as written, e.g. `name`, `r:id`). */
export const attr = (attributes: XmlAttributes, name: string): string | undefined => {
  // progress: one attribute per iteration (bounded by maxXmlAttributes)
  for (const [key, value] of attributes) if (key === name) return value
  return undefined
}

/**
 * The element being opened, as `XmlHandler.open` sees it: the handler may
 * call one of these before it returns, to choose what the tokenizer does
 * with the element's content.
 */
export interface XmlElement {
  /**
   * Skips the element's subtree: no events for anything inside it, nor for
   * its end tag. The content is still read and checked (well-formedness,
   * limits), so the same input fails the same way. Text inside it is not
   * part of an enclosing element's collected text.
   */
  readonly skip: () => void
  /**
   * Collects the element's text: every text run and CDATA section inside
   * it, nested elements included (except skipped subtrees), joined and
   * handed to `close`. Their total, plus `prior` (the length of text
   * already collected for the same value, e.g. earlier runs of a rich
   * string), may not exceed `maxStringLength`. Inside an element whose text
   * is collected already, this does nothing: the text goes to that element.
   */
  readonly collect: (prior?: number) => void
  /**
   * Leaves the element's text, its descendants' included, out of collected
   * text: an enclosing element's, and any asked for inside it (their end
   * tags get `undefined`). Unlike `skip`, the events still come.
   */
  readonly omitText: () => void
  /**
   * Offers the element's direct children to `reader` first: at each child's
   * '<' (a start tag, within a piece), the reader may read the whole child
   * in place instead of the tokenizer (see `ChildReader`). Ignored inside
   * an element whose text is collected or left out, and while another
   * element's children are offered (the outer one keeps them).
   */
  readonly readChildren: (reader: ChildReader) => void
  /**
   * Offers the start tags of the element's direct children to `reader`
   * first: at each child's '<' (a start tag, within a piece), the reader may
   * read the start tag in place instead of the tokenizer (see
   * `StartTagReader`); the child's content and end tag are read as usual.
   * Ignored while another element's child start tags are offered (the
   * outer one keeps them), and in a skipped subtree. A child whose whole
   * element is offered to a `ChildReader` goes to that one first.
   */
  readonly readChildTags: (reader: StartTagReader) => void
}

/**
 * Reads one whole child element in place, from `piece[at]`, its '<': its
 * start tag, its content and its end tag, all within the piece. Returns the
 * position after its last '>' and sets `scope.tags`; or returns -1, having
 * changed nothing, and the tokenizer reads the child as usual.
 *
 * A reader takes the place of the tokenizer and the handler for the child:
 * it must take only what the tokenizer reads without an error or a limit
 * (tags and text only, within `scope`'s bounds, well-formed names and
 * attributes, references that decode), and do with it what the handler
 * would do with its events. Then the events, errors and work are the same
 * as if the tokenizer had read the child.
 */
export type ChildReader = (piece: string, at: number, scope: ChildScope) => number

/**
 * Reads the start tag of one child element in place, from `piece[at]`, its
 * '<', all of it within the piece: returns the position after its '>', and
 * sets `attributes`; or returns -1, having changed nothing, and the
 * tokenizer reads the tag as usual. The tokenizer then opens the element
 * as it would have, with those attributes, and reads its content.
 *
 * It must take only a start tag the tokenizer's fast path reads without
 * an error or a limit (within `scope`'s tag length, attributes and depth,
 * a well-formed name and attributes, values that need no decoding or
 * normalizing), and leave anything that binds a namespace prefix
 * (`xmlns`). `attributes` holds the ones the handler reads, with their
 * values as written; it may leave out those the handler doesn't read.
 * Then the events, errors and work are the same as if the tokenizer had
 * read the tag. (`scope.tags` is not used.)
 */
export interface StartTagReader {
  read(piece: string, at: number, scope: ChildScope): number
  readonly attributes: XmlAttributes
}

/** What a child reader is told of the tokenizer's bounds, and tells it back. */
export interface ChildScope {
  /** How many levels the document may still go below the reading element: the child is one, its children two. */
  readonly depthLeft: number
  /** The longest tag a reader may take: its characters after the '<', the '>' included. */
  readonly tagLength: number
  /** The longest text a reader may take: one run, and one element's collected text. */
  readonly textLength: number
  /** The most attributes a tag a reader takes may have. */
  readonly attributes: number
  /** Text as the tokenizer gives it (line ends normalized, references decoded), or `undefined` if a reference is invalid. */
  readonly decode: (raw: string) => string | undefined
  /** Set by the reader when it returns a position: how many tags it read (a start, end or empty-element tag each). */
  tags: number
}

/**
 * Receives tokens. Names are local names (any `prefix:` removed); attribute
 * names are kept as written (e.g. `r:id`). `close` gets the element's
 * collected text if `open` asked for it (`XmlElement.collect`), else
 * `undefined`. Consecutive `text` calls belong to the same text run (text
 * and CDATA arrive separately); text in a skipped subtree doesn't come. A
 * returned error stops tokenizing.
 */
export interface XmlHandler {
  readonly open: (name: string, attributes: XmlAttributes, element: XmlElement) => SpreadsheetError | undefined | void
  readonly close: (name: string, text: string | undefined) => SpreadsheetError | undefined | void
  readonly text?: (value: string) => SpreadsheetError | undefined | void
}

export interface XmlLimits {
  readonly maxXmlDepth: number
  readonly maxXmlAttributes: number
  readonly maxStringLength: number
}

/** Constructs that end with a multi-character terminator. */
type Delimiter = "Pi" | "Comment" | "Cdata"

/** Length of the opener ("?", "!--", "![CDATA[") that a terminator may not overlap. */
const OPENER: Record<Delimiter, number> = { Pi: 1, Comment: 3, Cdata: 8 }

const TERMINATOR: Record<Delimiter, string> = { Pi: "?>", Comment: "-->", Cdata: "]]>" }

/**
 * Markup (anything that begins with `<`) that continues past the end of a
 * piece. `parts` collects everything after the `<` (`length` characters in
 * all), across pieces.
 * - `Undecided`: the first characters don't tell the construct yet (`<!-`
 *   could become a comment or a DTD).
 * - `Tag`: a start or end tag; its state is the tokenizer's `TagScan`.
 * - `Delimited`: a processing instruction, comment or CDATA section; `tail`
 *   holds its last characters past the opener, for a terminator split
 *   across pieces.
 */
type Markup = Undecided | Tag | Delimited
type Undecided = { readonly _tag: "Undecided"; readonly parts: Array<string>; length: number }
type Tag = { readonly _tag: "Tag" }
type Delimited = {
  readonly _tag: "Delimited"
  readonly kind: Delimiter
  readonly parts: Array<string>
  length: number
  tail: string
}

/** Where the tokenizer is between pieces: in text, or inside markup. */
type Mode = { readonly _tag: "Text" } | Markup

/**
 * The most characters one tag (between `<` and `>`) may have:
 * `maxStringLength` plus 64 KiB for the names and spaces around a value, or
 * twice `maxStringLength` if that is more, so that a tag of a few values up
 * to `maxStringLength` each fits. Over it is `LimitExceeded` on
 * `maxStringLength`, with the tag's length so far.
 */
export const tagBound = (maxStringLength: number): number => Math.max(maxStringLength + 65_536, 2 * maxStringLength)

/**
 * The longest tag (its characters after the '<', up to and with the '>')
 * and the most attributes the start-tag fast path takes; longer ones go to
 * the general scan. Both are capped by the limits (`maxStringLength`,
 * `maxXmlAttributes`), so a tag the fast path takes is within every bound
 * the general scan checks: each part of it, and the whole tag, is shorter
 * than `maxStringLength`, and its values are not more than
 * `maxXmlAttributes`.
 */
const FAST_TAG = 1024
const FAST_ATTRIBUTES = 8

/** Shared, so that text and tags cost no allocation. */
const TEXT: Mode = { _tag: "Text" }
const TAG: Tag = { _tag: "Tag" }
/** Shared by every start tag without attributes that the fast path reads. */
const NO_ATTRIBUTES: XmlAttributes = []

/** A valid name as written (`qname`, e.g. `x:row`), and its local name (`row`). */
interface Name {
  readonly qname: string
  readonly local: string
}

/**
 * Names are cached when shorter than this, each in the slot of its length
 * and 7 bits mixed from its first and last characters: prefixed names
 * (`x:c`, `x:v`) share their first character, and names of one length
 * often do (`row`, `rPr`), so a slot by the first character alone made
 * them push each other out on every tag.
 */
const CACHED_NAME = 32
const NAME_SLOTS = CACHED_NAME << 7

/** The slot of the name `src[from, to)`, or -1 if it is empty or too long to cache. */
const nameSlot = (src: string, from: number, to: number): number => {
  const length = to - from
  return length > 0 && length < CACHED_NAME ? (length << 7) | ((src.charCodeAt(from) + 5 * src.charCodeAt(to - 1)) & 0x7F) : -1
}

/**
 * The names the tokenizers have seen, so that a repeated element or
 * attribute name is matched in place (compared a character at a time,
 * without a slice or a name check) and comes out as the same string, so
 * that comparing it (end tags, duplicate attributes, handlers) is cheap.
 * Element names are kept with their local names; attribute names alone,
 * so that a miss on one (a new name in a taken slot) allocates nothing
 * more than the slice it needs anyway.
 *
 * One pair of tables serves every tokenizer: a read has many small parts
 * (a tiny workbook is mostly set-up), and tables of their own would cost
 * each of them 4096 slots twice. Sharing them is safe because a cached
 * name is only ever used after it is compared, character by character,
 * with the input: what other reads left there changes the speed, never
 * the result.
 *
 * Bounded, because names are untrusted: each table is direct-mapped,
 * `NAME_SLOTS` slots of one name each (in the slot of `nameSlot`), and a
 * new name takes its slot from the one there. So each holds at most 4096
 * names of under 32 characters, whatever the input, each its own copy
 * (see `own`); a file of many distinct names that share slots costs a miss
 * (the slice and name check, as without the cache) per name.
 */
const ELEMENT_NAMES: Array<Name | undefined> = new Array<Name | undefined>(NAME_SLOTS).fill(undefined)
const ATTRIBUTE_NAMES: Array<string | undefined> = new Array<string | undefined>(NAME_SLOTS).fill(undefined)

/**
 * A copy of `s` that shares no memory with the string it was sliced from.
 * V8 makes a slice of 13 characters or more a view of its parent (shorter
 * ones are copies already), so a cached name sliced from a piece would
 * keep that whole piece alive, and a file of many distinct long names
 * could keep one piece per slot: hundreds of MB.
 */
const own = (s: string): string => (s.length < 13 ? s : (JSON.parse(JSON.stringify(s)) as string))

/**
 * The scan of a start or end tag, carried across pieces (one per
 * tokenizer, reset at each tag).
 * - `start`: a start tag, where quotes matter (in an end tag they don't).
 * - `quote`: the quote character of the attribute value the scan is inside
 *   of, or 0.
 * - `part`: the characters of the current part in earlier pieces. The
 *   parts of a tag are its attribute values (inside the quotes) and the
 *   markup before, between and after them (every other character between
 *   `<` and `>` but the quotes).
 * - `values`: the attribute values begun so far.
 * - `length`: the tag's characters in earlier pieces.
 * - `parts`: the tag's characters from earlier pieces; empty while the tag
 *   lies within the current piece, which is then read in place, and
 *   emptied when a joined tag is handled.
 */
interface TagScan {
  start: boolean
  quote: number
  part: number
  values: number
  length: number
  readonly parts: Array<string>
}

/**
 * What a step of the scan returns: undefined to go on, or the error that
 * stops tokenizing. A handler's result is one already.
 */
type Status = SpreadsheetError | undefined | void

/** What a scan over markup returns: the position to go on from, or the error that stops tokenizing. */
type Scanned = number | SpreadsheetError

/** Prolog: before the root element; Root: inside it; Epilog: after it closed. */
type Phase = "Prolog" | "Root" | "Epilog"

/** XML 1.0 §2.11: CRLF and a lone CR become LF. */
const normalizeLineEnds = (s: string): string => (s.indexOf("\r") < 0 ? s : s.replace(/\r\n?/g, "\n"))

/** XML 1.0 §3.3.3 (CDATA-type attributes): after §2.11, each literal tab, LF or CR becomes a space. */
const normalizeAttribute = (s: string): string => (/[\t\n\r]/.test(s) ? s.replace(/\r\n|[\t\n\r]/g, " ") : s)

const localName = (qname: string): string => {
  const colon = qname.indexOf(":")
  return colon < 0 ? qname : qname.slice(colon + 1)
}

const isSpace = (c: number): boolean => c === 0x20 || c === 0x09 || c === 0x0A || c === 0x0D

/**
 * Whether `s` has `name` at `at`, compared a character at a time: names are
 * short, and this is faster for them than `startsWith`.
 */
const sameAt = (s: string, at: number, name: string): boolean => {
  // progress: k increases up to name.length
  for (let k = 0; k < name.length; k++) if (s.charCodeAt(at + k) !== name.charCodeAt(k)) return false
  return true
}

/**
 * A rough XML name check: non-empty, no whitespace or markup characters
 * (`< > / = ! ? " ' &`), not starting with `-`, `.` or a digit.
 * "Whitespace" is exactly JavaScript's `\s` (the earlier regex used it):
 * tab to CR, space, U+00A0, U+1680, U+2000-U+200A, U+2028, U+2029,
 * U+202F, U+205F, U+3000, U+FEFF. Other control characters are allowed.
 */
export const isName = (s: string): boolean => {
  const n = s.length
  if (n === 0) return false
  const first = s.charCodeAt(0)
  if (first === 0x2D || first === 0x2E || (first >= 0x30 && first <= 0x39)) return false
  // progress: k increases up to n
  for (let k = 0; k < n; k++) {
    const c = s.charCodeAt(k)
    if (
      (c >= 0x09 && c <= 0x0D) || c === 0x20 || c === 0x3C || c === 0x3E || c === 0x2F || c === 0x3D || c === 0x21 ||
      c === 0x3F || c === 0x22 || c === 0x27 || c === 0x26 || c === 0xA0 || c === 0x1680 ||
      (c >= 0x2000 && c <= 0x200A) || c === 0x2028 || c === 0x2029 || c === 0x202F || c === 0x205F ||
      c === 0x3000 || c === 0xFEFF
    ) return false
  }
  return true
}

export class XmlTokenizer implements XmlElement {
  /** Characters examined in the current piece (each input character a bounded number of times). */
  private work = 0

  private readonly meter: Meter
  private readonly handler: XmlHandler
  private readonly limits: XmlLimits
  private readonly part: string | undefined

  private mode: Mode = TEXT
  private readonly tag: TagScan = { start: false, quote: 0, part: 0, values: 0, length: 0, parts: [] }
  /** `tagBound` of the limits. */
  private readonly tagMax: number
  /** The longest tag and the most attributes the fast paths take (see `FAST_TAG`); 0 when they are off. */
  private readonly fastTag: number
  private readonly fastAttributes: number
  /** The tags the fast paths read (see `fastTagsRead`). */
  private fastTags = 0
  /** The positions of the attributes of the tag the fast path reads: name start and end, value start and end, and 1 if the value needs decoding. */
  private readonly spans = new Int32Array(5 * FAST_ATTRIBUTES)
  /** The attribute names of a start tag in a skipped subtree that the fast path reads, for its duplicate check. */
  private readonly skippedNames: Array<string> = []
  /** Whether text in a skipped subtree is checked in place (off with the fast paths). */
  private readonly fastText: boolean

  private text: Array<string> = []
  private textLength = 0

  /** The open elements, innermost last. */
  private readonly stack: Array<Name> = []
  /** The depth (stack length) of the element whose subtree is skipped, or 0. */
  private skipAt = 0
  /** The depth of the element whose text is collected, or 0. */
  private collectAt = 0
  /** The depth of the element whose text is left out of collected text, or 0. */
  private omitAt = 0
  /** Its text so far, and that text's length plus the `prior` it was asked with (set when a collection starts). */
  private readonly collected: Array<string> = []
  private collectedLength = 0
  /** What `open` asked for the element it was handed ("none" outside `open`). */
  private request: "none" | "skip" | "collect" | "omit" = "none"
  private requestPrior = 0
  private phase: Phase = "Prolog"
  /** The reader of the element whose children are offered (`readChildren`), its depth (-1: none), and its bounds. */
  private reader: ChildReader | undefined
  private readerAt = -1
  private scope: { -readonly [K in keyof ChildScope]: ChildScope[K] } | undefined
  /** The reader the handler's `open` asked for (undefined outside `open`). */
  private readerRequest: ChildReader | undefined
  /** The reader of the start tags of an element's children (`readChildTags`), its depth (-1: none), and the one `open` asked for. */
  private tagReader: StartTagReader | undefined
  private tagReaderAt = -1
  private tagReaderRequest: StartTagReader | undefined
  /** The element name of the start tag read last by the start-tag reader. */
  private tagName: Name | undefined
  /** Characters fed before the current piece. */
  private consumed = 0
  /** Offset of the current markup's '<' (for errors). */
  private markupStart = 0
  /** Offset of the current text run's first character (for errors). */
  private textStart = 0
  /** The error that stopped tokenizing: every later `feed` and `end` returns it. */
  private failure: SpreadsheetError | undefined

  /**
   * `fastPaths` is for tests, which compare the fast paths with the general
   * scan: off, every tag and every text run takes the general scan.
   */
  constructor(handler: XmlHandler, limits: XmlLimits, part?: string, meter: Meter = noMeter, fastPaths = true) {
    this.handler = handler
    this.limits = limits
    this.tagMax = tagBound(limits.maxStringLength)
    this.fastTag = fastPaths ? Math.max(0, Math.min(FAST_TAG, limits.maxStringLength)) : 0
    this.fastAttributes = Math.max(0, Math.min(FAST_ATTRIBUTES, limits.maxXmlAttributes))
    this.fastText = fastPaths
    this.part = part
    this.meter = meter
  }

  /** How many tags the fast paths read, for tests that check they are taken. */
  get fastTagsRead(): number {
    return this.fastTags
  }

  skip(): void {
    this.request = "skip"
  }

  collect(prior = 0): void {
    this.request = "collect"
    this.requestPrior = prior
  }

  omitText(): void {
    this.request = "omit"
  }

  readChildren(reader: ChildReader): void {
    this.readerRequest = reader
  }

  readChildTags(reader: StartTagReader): void {
    this.tagReaderRequest = reader
  }

  /** Hands the piece's work to the meter. */
  private report(): void {
    if (this.work > 0) {
      this.meter.add("characters", this.work)
      this.work = 0
    }
  }

  private malformed(reason: string, offset?: number): MalformedFile {
    return new MalformedFile({
      format: "xml",
      reason,
      ...(this.part === undefined ? {} : { part: this.part }),
      ...(offset === undefined ? {} : { offset })
    })
  }

  /** Feeds the next piece of text. Returns the error that stopped tokenizing, if any. */
  feed(chunk: string): SpreadsheetError | undefined {
    if (this.failure !== undefined) return this.failure
    const n = chunk.length
    let error: Status
    let i = 0
    // progress: every branch moves i forward by at least 1, or stops the
    // loop with an error
    while (i < n) {
      const mode = this.mode
      if (mode._tag === "Text") {
        const lt = chunk.indexOf("<", i)
        const end = lt < 0 ? n : lt
        this.work += end - i + 1
        if (end > i) {
          if (this.textLength === 0) this.textStart = this.consumed + i
          // a whole run (it began and ends in this piece) in a skipped subtree is checked in place
          error = lt >= 0 && this.skipAt !== 0 && this.textLength === 0 && this.fastText
            ? this.skippedText(chunk, i, end)
            : this.addText(chunk.slice(i, end))
          if (error !== undefined) break
        }
        if (lt < 0) {
          i = n
        } else {
          error = this.flushText()
          if (error !== undefined) break
          this.markupStart = this.consumed + lt
          // NaN when the piece ends after '<'
          const first = chunk.charCodeAt(lt + 1)
          if (lt + 1 < n && first !== 0x21 && first !== 0x3F) {
            if (this.readerAt === this.stack.length && first !== 0x2F) {
              const read = this.readChild(chunk, lt)
              if (read >= 0) {
                // (read is past the child's '>', so i moves forward)
                i = read
                continue
              }
            }
            if (this.tagReaderAt === this.stack.length && first !== 0x2F) {
              const read = this.readTag(chunk, lt)
              if (read !== -1) {
                if (typeof read !== "number") {
                  error = read
                  break
                }
                // (read is past the tag's '>', so i moves forward)
                i = read
                continue
              }
            }
            const fast = first === 0x2F ? this.fastEndTag(chunk, lt + 1) : this.fastStartTag(chunk, lt + 1)
            if (fast !== -1) {
              if (typeof fast !== "number") {
                error = fast
                break
              }
              // (fast is past the tag's '>', so i moves forward)
              i = fast
              continue
            }
            const next = this.scanTag(this.beginTag(first !== 0x2F), chunk, lt + 1)
            if (typeof next !== "number") {
              error = next
              break
            }
            i = next
          } else {
            this.mode = { _tag: "Undecided", parts: [], length: 0 }
            i = lt + 1
          }
        }
      } else {
        const next = this.scanMarkup(mode, chunk, i)
        if (typeof next !== "number") {
          error = next
          break
        }
        i = next
      }
    }
    this.consumed += n
    this.report()
    if (error === undefined) return undefined
    return (this.failure = error)
  }

  /** Ends the input. Returns the error, if the document is incomplete or invalid. */
  end(): SpreadsheetError | undefined {
    if (this.failure !== undefined) return this.failure
    if (this.mode._tag !== "Text") return (this.failure = this.malformed("truncated inside a tag", this.consumed))
    const error = this.flushText()
    this.report()
    if (error !== undefined) return (this.failure = error)
    if (this.stack.length > 0) {
      return (this.failure = this.malformed(`truncated: ${this.stack.length} element(s) not closed`, this.consumed))
    }
    if (this.phase === "Prolog") return (this.failure = this.malformed("no root element", this.consumed))
    return undefined
  }

  private addText(s: string): Status {
    this.text.push(s)
    this.textLength += s.length
    if (this.textLength > this.limits.maxStringLength) {
      return new LimitExceeded({ limit: "maxStringLength", max: this.limits.maxStringLength, actual: this.textLength })
    }
    return undefined
  }

  private flushText(): Status {
    if (this.textLength === 0) return undefined
    const raw = this.text.length === 1 ? this.text[0]! : this.text.join("")
    this.text = []
    this.textLength = 0
    this.work += raw.length
    if (this.stack.length === 0) {
      // only whitespace may sit outside the root element
      // progress: k increases up to raw.length
      for (let k = 0; k < raw.length; k++) {
        if (!isSpace(raw.charCodeAt(k))) return this.malformed("text outside the root element", this.textStart)
      }
      return undefined
    }
    // line ends are normalized first (XML 1.0 §2.11), so &#13; survives
    const value = this.decode(normalizeLineEnds(raw), this.textStart)
    if (typeof value !== "string") return value
    return this.deliverText(value)
  }

  /**
   * A whole text run `chunk[from, to)` in a skipped subtree, that no one
   * reads: the checks and the work of `addText` and then `flushText`, in
   * their order, without collecting or decoding it unless it has a
   * reference (whose error is then the same).
   */
  private skippedText(chunk: string, from: number, to: number): Status {
    const length = to - from
    if (length > this.limits.maxStringLength) {
      return new LimitExceeded({ limit: "maxStringLength", max: this.limits.maxStringLength, actual: length })
    }
    this.work += length
    // (a slice shares the piece's characters; indexOf searches only it)
    const raw = chunk.slice(from, to)
    if (raw.indexOf("&") < 0) return undefined
    const value = this.decode(normalizeLineEnds(raw), this.textStart)
    return typeof value === "string" ? undefined : value
  }

  /** Text inside the root element: collected and handed to the handler, unless it is in a skipped subtree. */
  private deliverText(value: string): Status {
    if (this.skipAt !== 0) return undefined
    if (this.collectAt !== 0 && this.omitAt === 0) {
      this.collected.push(value)
      this.collectedLength += value.length
      if (this.collectedLength > this.limits.maxStringLength) {
        return new LimitExceeded({ limit: "maxStringLength", max: this.limits.maxStringLength, actual: this.collectedLength })
      }
    }
    return this.handler.text === undefined ? undefined : this.handler.text(value)
  }

  /** Collects characters of an undecided construct or of a comment, PI or CDATA section (bounded by their scans). */
  private addMarkup(mode: Undecided | Delimited, s: string): void {
    mode.parts.push(s)
    mode.length += s.length
  }

  private tooLong(actual: number): LimitExceeded {
    return new LimitExceeded({ limit: "maxStringLength", max: this.limits.maxStringLength, actual })
  }

  /** Scans markup from `chunk[i]`; returns the next position (> i), or the error that stops tokenizing. */
  private scanMarkup(mode: Markup, chunk: string, i: number): Scanned {
    switch (mode._tag) {
      case "Undecided":
        return this.scanUndecided(mode, chunk, i)
      case "Tag":
        return this.scanTag(this.tag, chunk, i)
      case "Delimited":
        return this.scanDelimited(mode, chunk, i)
      default:
        return absurd(mode)
    }
  }

  /**
   * Decides the construct from its first characters; they may arrive one
   * piece at a time, so look at what we have so far.
   */
  private scanUndecided(mode: Undecided, chunk: string, i: number): Scanned {
    const n = chunk.length
    const head = (mode.parts.join("") + chunk.slice(i, i + 9))
    const c = head.charCodeAt(0)
    // only "<!" waits for more characters, so a tag decided here starts at i
    if (c === 0x2F) return this.scanTag(this.beginTag(false), chunk, i)
    if (c === 0x3F) return this.scanDelimited(this.decide(mode, "Pi"), chunk, i)
    if (c !== 0x21) return this.scanTag(this.beginTag(true), chunk, i)
    if (head.startsWith("!--")) return this.scanDelimited(this.decide(mode, "Comment"), chunk, i)
    if (head.startsWith("![CDATA[")) return this.scanDelimited(this.decide(mode, "Cdata"), chunk, i)
    if (head.startsWith("!DOCTYPE")) return this.malformed("DTDs (<!DOCTYPE>) are not supported", this.markupStart)
    if (!("!--".startsWith(head) || "![CDATA[".startsWith(head) || "!DOCTYPE".startsWith(head))) {
      return this.malformed("unsupported declaration", this.markupStart)
    }
    // not decidable yet: take the rest of this piece (it's short) and wait
    const take = Math.min(n, i + Math.max(1, head.length + 1 - mode.length))
    this.work += take - i
    this.addMarkup(mode, chunk.slice(i, take))
    return take
  }

  /** The transition out of `Undecided` to a comment, PI or CDATA section: it takes over the characters collected so far. */
  private decide(mode: Undecided, kind: Delimiter): Delimited {
    const next: Delimited = { _tag: "Delimited", kind, parts: mode.parts, length: mode.length, tail: "" }
    this.mode = next
    return next
  }

  /** Starts the scan of a tag whose first character (after '<') is the next one scanned. */
  private beginTag(start: boolean): TagScan {
    const tag = this.tag
    tag.start = start
    tag.quote = 0
    tag.part = 0
    tag.values = 0
    tag.length = 0
    return tag
  }

  /**
   * The one scan of a start or end tag, from `chunk[i]`: finds the '>' that
   * ends it, outside quotes (quotes only matter in start tags), and bounds
   * its parts as it goes (see `TagScan`): each attribute value and each
   * stretch of markup around them by `maxStringLength`, the values by
   * `maxXmlAttributes`, and the whole tag by `tagBound`. A part's length is
   * checked where it ends, or at the end of the piece; the tag's at each
   * value's opening quote (before the count, so which of the two fails
   * doesn't depend on where the pieces end), at its '>' and at the end of
   * the piece. A tag that ends in this piece and began in it is
   * handled in place, on its range of the piece; one that continues is
   * collected, and joined when it ends. Returns the position after its '>',
   * or the piece's end (`n`).
   */
  private scanTag(tag: TagScan, chunk: string, i: number): Scanned {
    const n = chunk.length
    const start = tag.start
    const max = this.limits.maxStringLength
    const tagMax = this.tagMax
    let quote = tag.quote
    // where the current part began: before i if it began in an earlier piece
    let from = i - tag.part
    // where the tag began, the same way: the tag before j is j - begin long
    const begin = i - tag.length
    let j = i
    // progress: j increases up to n
    for (; j < n; j++) {
      const c = chunk.charCodeAt(j)
      if (quote !== 0) {
        if (c === quote) {
          if (j - from > max) return this.tooLong(j - from)
          quote = 0
          from = j + 1
        }
      } else if (c === 0x3E) break
      else if (start && (c === 0x22 || c === 0x27)) {
        if (j - from > max) return this.tooLong(j - from)
        if (j - begin > tagMax) return this.tooLong(j - begin)
        if (++tag.values > this.limits.maxXmlAttributes) {
          return new LimitExceeded({ limit: "maxXmlAttributes", max: this.limits.maxXmlAttributes, actual: tag.values })
        }
        quote = c
        from = j + 1
      }
    }
    if (j - from > max) return this.tooLong(j - from)
    if (j - begin > tagMax) return this.tooLong(j - begin)
    this.work += j - i + 1
    if (j === n) {
      tag.quote = quote
      tag.part = n - from
      tag.length = n - begin
      tag.parts.push(chunk.slice(i))
      this.mode = TAG
      return n
    }
    this.mode = TEXT
    let error: Status
    if (tag.parts.length === 0) {
      this.work += j - i
      error = start ? this.startTag(chunk, i, j) : this.endTag(chunk, i, j)
    } else {
      tag.parts.push(chunk.slice(i, j))
      const markup = tag.parts.join("")
      tag.parts.length = 0
      this.work += markup.length
      error = start ? this.startTag(markup, 0, markup.length) : this.endTag(markup, 0, markup.length)
    }
    return error ?? j + 1
  }

  /**
   * PI, comment, CDATA: a multi-character terminator, possibly split across
   * pieces. It may not reuse characters of the opener ("<!-->" is not a
   * comment), so only markup positions past the opener count, and the same
   * holds whatever the splitting.
   */
  private scanDelimited(mode: Delimited, chunk: string, i: number): Scanned {
    const n = chunk.length
    const terminator = TERMINATOR[mode.kind]
    const opener = OPENER[mode.kind]
    const max = this.limits.maxStringLength
    let endInChunk = -1
    if (mode.tail.length > 0) {
      // a terminator that starts in the tail ends within the next few characters
      const joint = mode.tail + chunk.slice(i, i + terminator.length - 1)
      const k = joint.indexOf(terminator)
      this.work += joint.length
      if (k >= 0) endInChunk = i + k + terminator.length - mode.tail.length
    }
    if (endInChunk < 0) {
      const from = i + Math.max(0, opener - mode.length)
      const at = from <= n ? chunk.indexOf(terminator, from) : -1
      if (at < 0) {
        this.work += n - i
        this.addMarkup(mode, chunk.slice(i))
        // what is past the opener is content, but for the start of a
        // terminator that may end in the next piece
        const least = mode.length - opener - (terminator.length - 1)
        if (least > max) return this.tooLong(least)
        // keep the last characters past the opener, for a terminator split
        // across pieces
        const keep = Math.min(terminator.length - 1, Math.max(0, mode.length - opener))
        const last = (mode.tail + chunk.slice(Math.max(i, n - keep))).slice(-keep)
        mode.tail = keep === 0 ? "" : last
        return n
      }
      endInChunk = at + terminator.length
      this.work += endInChunk - i
    }
    this.addMarkup(mode, chunk.slice(i, endInChunk))
    const content = mode.length - opener - terminator.length
    if (content > max) return this.tooLong(content)
    return this.finishDelimited(mode) ?? endInChunk
  }

  /** The transition back to `Text`: handles the completed comment, PI or CDATA section. */
  private finishDelimited(mode: Delimited): Status {
    this.mode = TEXT
    const markup = mode.parts.length === 1 ? mode.parts[0]! : mode.parts.join("")
    this.work += markup.length
    const kind = mode.kind
    switch (kind) {
      case "Pi":
      case "Comment":
        return undefined
      case "Cdata": {
        if (this.stack.length === 0) return this.malformed("CDATA outside the root element", this.markupStart)
        // markup is "![CDATA[" + content + "]]>" (its length bounded by the scan)
        const content = markup.slice(8, markup.length - 3)
        return content.length > 0 ? this.deliverText(normalizeLineEnds(content)) : undefined
      }
      default:
        return absurd(kind)
    }
  }

  /**
   * A start tag: `src[from, to)` is everything between its '<' and '>'
   * (a range of a piece, or the whole of a tag joined from several). Its
   * values and the markup around them are within bounds (`scanTag`).
   */
  private startTag(src: string, from: number, to: number): Status {
    let n = to
    let selfClosing = false
    // (before `from` is the '<' or nothing, so an empty tag is not self-closing)
    if (src.charCodeAt(n - 1) === 0x2F) {
      selfClosing = true
      n--
    }
    let p = from
    // progress: p increases up to the end of the name
    while (p < n && !isSpace(src.charCodeAt(p))) p++
    const qname = src.slice(from, p)
    if (!isName(qname)) return this.malformed(`bad element name ${JSON.stringify(qname.slice(0, 40))}`, this.markupStart)
    if (this.phase === "Epilog") return this.malformed("more than one root element", this.markupStart)
    const attributes: Array<readonly [string, string]> = []
    // duplicates: a linear check for the usual few attributes, a Set past that
    let seen: Set<string> | undefined
    // progress: each iteration consumes one attribute (p moves past its
    // closing quote) or ends the loop
    while (p < n) {
      while (p < n && isSpace(src.charCodeAt(p))) p++
      if (p >= n) break
      const eq = src.indexOf("=", p)
      if (eq < 0 || eq >= n) return this.malformed(`attribute without a value in <${qname}>`, this.markupStart)
      const name = src.slice(p, eq).trim()
      let q = eq + 1
      while (q < n && isSpace(src.charCodeAt(q))) q++
      // (src[n] is '/', '>' or past the end: never a quote)
      const quote = src.charCodeAt(q)
      if (quote !== 0x22 && quote !== 0x27) return this.malformed(`unquoted attribute value in <${qname}>`, this.markupStart)
      // (a value whose closing quote is past the tag has a name with a quote
      // in it: the quotes were paired differently by the scan, so the name
      // fails)
      const close = src.indexOf(String.fromCharCode(quote), q + 1)
      if (close < 0 || !isName(name)) return this.malformed(`bad attribute in <${qname}>`, this.markupStart)
      let duplicate = false
      if (seen !== undefined) duplicate = seen.has(name)
      else {
        // progress: k increases up to attributes.length (< 16 here)
        for (let k = 0; k < attributes.length && !duplicate; k++) duplicate = attributes[k]![0] === name
      }
      if (duplicate) return this.malformed(`duplicate attribute ${name} in <${qname}>`, this.markupStart)
      if (seen !== undefined) seen.add(name)
      else if (attributes.length >= 15) {
        seen = new Set(attributes.map((a) => a[0]))
        seen.add(name)
      }
      // (the number of attributes and the length of the value are within
      // bounds: each attribute's value is one the scan counted and measured)
      const raw = src.slice(q + 1, close)
      // literal whitespace becomes a space (XML 1.0 §3.3.3) before references
      // are decoded, so &#10; and &#9; survive
      const value = this.decode(normalizeAttribute(raw), this.markupStart)
      if (typeof value !== "string") return value
      attributes.push([name, value])
      p = close + 1
    }
    if (this.stack.length >= this.limits.maxXmlDepth) {
      return new LimitExceeded({ limit: "maxXmlDepth", max: this.limits.maxXmlDepth, actual: this.stack.length + 1 })
    }
    return this.openElement({ qname, local: localName(qname) }, attributes, selfClosing)
  }

  /**
   * A start tag within the piece, of at most `fastTag` characters (after the
   * '<', with the '>') and at most `fastAttributes` attributes, read in one
   * pass; `i` is after its '<'. Returns the position after its '>', or the
   * handler's error. Returns -1 on anything else (the piece or the fast
   * bounds end first, a bad name, a bad or duplicate attribute, a bad
   * reference, a second root, the depth limit), before any change but to
   * the name tables: the general scan then reads the tag, and reports what
   * is wrong with it.
   *
   * The tag is scanned first, its attributes kept as positions in `spans`;
   * names are looked up and values sliced only once its '>' is found, so
   * that a tag the fast path gives up on costs little more than the scan.
   */
  private fastStartTag(chunk: string, i: number): Scanned | -1 {
    // the whole tag, '>' included, lies before n
    const n = Math.min(chunk.length, i + this.fastTag)
    let p = i
    // progress: p increases up to n
    while (p < n) {
      const c = chunk.charCodeAt(p)
      if (c === 0x3E || c === 0x2F || isSpace(c)) break
      p++
    }
    if (p >= n) return -1
    const nameEnd = p
    const spans = this.spans
    let count = 0
    let selfClosing = false
    let end = -1
    // progress: each iteration moves p past an attribute's closing quote,
    // or sets end (ending the loop), or returns
    while (end < 0) {
      while (p < n && isSpace(chunk.charCodeAt(p))) p++
      if (p >= n) return -1
      const c = chunk.charCodeAt(p)
      if (c === 0x3E) {
        end = p
        break
      }
      if (c === 0x2F) {
        if (p + 1 >= n || chunk.charCodeAt(p + 1) !== 0x3E) return -1
        selfClosing = true
        end = p + 1
        break
      }
      if (count >= this.fastAttributes) return -1
      // the name, up to '=' or a space (a quote, '/' or '>' in it fails the
      // name check below)
      const a = p
      // progress: p increases up to n
      while (p < n) {
        const d = chunk.charCodeAt(p)
        if (d === 0x3D || isSpace(d)) break
        p++
      }
      const b = p
      while (p < n && isSpace(chunk.charCodeAt(p))) p++
      if (b === a || p >= n || chunk.charCodeAt(p) !== 0x3D) return -1
      p++
      while (p < n && isSpace(chunk.charCodeAt(p))) p++
      const quote = p < n ? chunk.charCodeAt(p) : 0
      if (quote !== 0x22 && quote !== 0x27) return -1
      const v = ++p
      // a '&' or a control character (tab, LF and CR among them) means the
      // value needs normalizing and decoding
      let special = 0
      // progress: p increases up to n
      while (p < n) {
        const d = chunk.charCodeAt(p)
        if (d === quote) break
        if (d === 0x26 || d <= 0x0D) special = 1
        p++
      }
      if (p >= n) return -1
      const at = 5 * count++
      spans[at] = a
      spans[at + 1] = b
      spans[at + 2] = v
      spans[at + 3] = p
      spans[at + 4] = special
      // past the closing quote
      p++
    }
    if (this.phase === "Epilog" || this.stack.length >= this.limits.maxXmlDepth) return -1
    const element = this.elementName(chunk, i, nameEnd)
    if (element === undefined) return -1
    let attributes: XmlAttributes = NO_ATTRIBUTES
    if (count > 0 && this.skipAt !== 0) {
      // in a skipped subtree no one reads the attributes: their names and
      // values are checked as below, in the same order, but no list is made
      const names = this.skippedNames
      // progress: k increases up to count (at most fastAttributes)
      for (let k = 0; k < count; k++) {
        const at = 5 * k
        const name = this.attributeName(chunk, spans[at]!, spans[at + 1]!)
        if (name === undefined) return -1
        // progress: j increases up to k
        for (let j = 0; j < k; j++) if (names[j] === name) return -1
        names[k] = name
        if (spans[at + 4] !== 0) {
          const value = this.decode(normalizeAttribute(chunk.slice(spans[at + 2]!, spans[at + 3]!)), this.markupStart)
          if (typeof value !== "string") return -1
        }
      }
    } else if (count > 0) {
      const list: Array<readonly [string, string]> = []
      // progress: k increases up to count (at most fastAttributes)
      for (let k = 0; k < count; k++) {
        const at = 5 * k
        const name = this.attributeName(chunk, spans[at]!, spans[at + 1]!)
        if (name === undefined) return -1
        // progress: j increases up to k
        for (let j = 0; j < k; j++) if (list[j]![0] === name) return -1
        const raw = chunk.slice(spans[at + 2]!, spans[at + 3]!)
        const value = spans[at + 4] === 0 ? raw : this.decode(normalizeAttribute(raw), this.markupStart)
        if (typeof value !== "string") return -1
        list.push([name, value])
      }
      attributes = list
    }
    // the work the general scan counts: the scan to the '>', then the tag again
    this.work += 2 * (end - i) + 1
    this.fastTags++
    return this.openElement(element, attributes, selfClosing) ?? end + 1
  }

  /**
   * Offers the child at `chunk[lt]` (its '<') to the reader: the position
   * after it, or -1 if the reader leaves it. The work counted is the
   * general scan's for the same tags and text, from `lt` up to `end`:
   * `2 × (end − lt) − 2 × tags − 1`. (It scans each tag to its '>' and
   * reads it again, scans each text and joins it, and searches for each
   * '<'; the search that found the first one is counted already.)
   */
  private readChild(chunk: string, lt: number): number {
    const scope = this.scope!
    scope.depthLeft = this.limits.maxXmlDepth - this.stack.length
    scope.tags = 0
    const end = this.reader!(chunk, lt, scope)
    if (end < 0) return -1
    this.work += 2 * (end - lt) - 2 * scope.tags - 1
    this.fastTags += scope.tags
    return end
  }

  /**
   * Offers the start tag at `chunk[lt]` (its '<') to the start-tag reader:
   * the position after it, or the handler's error, as the fast path gives
   * them; or -1 if the reader leaves it. The work counted is the fast
   * path's.
   */
  private readTag(chunk: string, lt: number): Scanned | -1 {
    const scope = this.scope!
    scope.depthLeft = this.limits.maxXmlDepth - this.stack.length
    const reader = this.tagReader!
    const end = reader.read(chunk, lt, scope)
    if (end < 0) return -1
    // the name: the last one read this way if it is there again, else up to
    // a space, '/' or '>' (the reader took a well-formed one)
    let element = this.tagName
    const after = element === undefined ? NaN : chunk.charCodeAt(lt + 1 + element.qname.length)
    if (element === undefined || !(after === 0x20 || after === 0x3E || after === 0x2F) || !sameAt(chunk, lt + 1, element.qname)) {
      let p = lt + 1
      // progress: p increases up to end
      while (p < end) {
        const c = chunk.charCodeAt(p)
        if (c === 0x3E || c === 0x2F || isSpace(c)) break
        p++
      }
      element = this.elementName(chunk, lt + 1, p)
      if (element === undefined) return -1
      this.tagName = element
    }
    // the work the general scan counts: the scan to the '>', then the tag again
    this.work += 2 * (end - 1 - (lt + 1)) + 1
    this.fastTags++
    return this.openElement(element, reader.attributes, chunk.charCodeAt(end - 2) === 0x2F) ?? end
  }

  /** The bounds a child reader gets: those of the fast paths. Made once, when a reader is first asked for. */
  private childScope(): NonNullable<XmlTokenizer["scope"]> {
    return (this.scope ??= {
      depthLeft: 0,
      tagLength: this.fastTag,
      textLength: this.limits.maxStringLength,
      attributes: this.fastAttributes,
      decode: (raw) => {
        const value = this.decode(normalizeLineEnds(raw), 0)
        return typeof value === "string" ? value : undefined
      },
      tags: 0
    })
  }

  /** Opens an element whose start tag is read and checked: the handler's `open`, and what it asks for. */
  private openElement(element: Name, attributes: XmlAttributes, selfClosing: boolean): Status {
    this.phase = "Root"
    this.stack.push(element)
    if (this.skipAt === 0) {
      const error = this.handler.open(element.local, attributes, this)
      const request = this.request
      this.request = "none"
      const reader = this.readerRequest
      this.readerRequest = undefined
      const tagReader = this.tagReaderRequest
      this.tagReaderRequest = undefined
      if (error !== undefined) return error
      if (tagReader !== undefined && request !== "skip" && !selfClosing && this.tagReaderAt < 0) {
        this.childScope()
        this.tagReader = tagReader
        this.tagReaderAt = this.stack.length
      }
      if (request === "skip") this.skipAt = this.stack.length
      else if (request === "collect" && this.collectAt === 0 && this.omitAt === 0) {
        this.collectAt = this.stack.length
        this.collectedLength = this.requestPrior
      } else if (request === "omit" && this.omitAt === 0) this.omitAt = this.stack.length
      // (none of the element's text is collected or left out, so neither is
      // its children's, which the reader reads)
      if (reader !== undefined && request !== "skip" && !selfClosing && this.readerAt < 0 && this.collectAt === 0 && this.omitAt === 0) {
        this.childScope()
        this.reader = reader
        this.readerAt = this.stack.length
      }
    }
    return selfClosing ? this.closeElement() : undefined
  }

  /** An end tag: `src[from, to)` is everything between its '<' and '>', starting with '/'. */
  private endTag(src: string, from: number, to: number): Status {
    const top = this.stack[this.stack.length - 1]
    // the usual end tag, the open element's name alone, is matched in place
    if (top !== undefined && to - from - 1 === top.qname.length && src.startsWith(top.qname, from + 1)) {
      return this.closeElement()
    }
    const qname = src.slice(from + 1, to).trim()
    if (top === undefined) return this.malformed(`end tag </${qname}> without a start tag`, this.markupStart)
    if (top.qname !== qname) return this.malformed(`end tag </${qname}> does not match <${top.qname}>`, this.markupStart)
    return this.closeElement()
  }

  /**
   * An end tag within the piece written `</name>`, `name` that of the open
   * element and shorter than `fastTag`, closes it in place; `i` is at its
   * '/'. Returns the position after its '>', or the handler's error. Else
   * -1, before any change: the general scan reads the tag.
   */
  private fastEndTag(chunk: string, i: number): Scanned | -1 {
    const top = this.stack[this.stack.length - 1]
    if (top === undefined) return -1
    const qname = top.qname
    // (so the tag's one part, `/name`, is within maxStringLength, as fastTag is)
    if (qname.length >= this.fastTag) return -1
    const gt = i + 1 + qname.length
    // (NaN past the piece's end)
    if (chunk.charCodeAt(gt) !== 0x3E || !sameAt(chunk, i + 1, qname)) return -1
    // the work the general scan counts: the scan to the '>', then the tag again
    this.work += 2 * (gt - i) + 1
    this.fastTags++
    return this.closeElement() ?? gt + 1
  }

  /** Closes the open element. */
  private closeElement(): Status {
    const depth = this.stack.length
    const element = this.stack.pop()!
    if (this.stack.length === 0) this.phase = "Epilog"
    if (this.skipAt !== 0) {
      if (depth === this.skipAt) this.skipAt = 0
      return undefined
    }
    if (depth === this.omitAt) this.omitAt = 0
    if (depth === this.readerAt) {
      this.readerAt = -1
      this.reader = undefined
    }
    if (depth === this.tagReaderAt) {
      this.tagReaderAt = -1
      this.tagReader = undefined
    }
    let text: string | undefined
    if (depth === this.collectAt) {
      const parts = this.collected
      text = parts.length === 0 ? "" : parts.length === 1 ? parts[0]! : parts.join("")
      parts.length = 0
      this.collectAt = 0
    }
    return this.handler.close(element.local, text)
  }

  /** The element name `src[from, to)`, if it is a valid name. */
  private elementName(src: string, from: number, to: number): Name | undefined {
    const slot = nameSlot(src, from, to)
    if (slot >= 0) {
      const known = ELEMENT_NAMES[slot]
      // (the slot fixes the length: a name there is as long as the range)
      if (known !== undefined && sameAt(src, from, known.qname)) return known
    }
    const qname = src.slice(from, to)
    if (!isName(qname)) return undefined
    if (slot < 0) return { qname, local: localName(qname) }
    const owned = own(qname)
    const name: Name = { qname: owned, local: localName(owned) }
    ELEMENT_NAMES[slot] = name
    return name
  }

  /**
   * The attribute name `src[from, to)` (no XML space at either end),
   * trimmed as the general scan does, if it is a valid name.
   */
  private attributeName(src: string, from: number, to: number): string | undefined {
    const slot = nameSlot(src, from, to)
    if (slot >= 0) {
      const known = ATTRIBUTE_NAMES[slot]
      if (known !== undefined && sameAt(src, from, known)) return known
    }
    // `String.prototype.trim` takes more than XML spaces (U+00A0, for one);
    // the name is cached only if it is the range itself
    const qname = src.slice(from, to).trim()
    if (!isName(qname)) return undefined
    if (slot < 0 || qname.length !== to - from) return qname
    const owned = own(qname)
    ATTRIBUTE_NAMES[slot] = owned
    return owned
  }

  /** Decodes entities and character references; or the error, if one is invalid. */
  private decode(raw: string, offset: number): string | MalformedFile {
    let amp = raw.indexOf("&")
    if (amp < 0) return raw
    const parts: Array<string> = []
    let from = 0
    // progress: amp moves past each reference (to the next '&' after its ';')
    while (amp >= 0) {
      // (linear: on success the scan continues after ';', on failure it stops)
      const semi = raw.indexOf(";", amp + 1)
      if (semi < 0) return this.malformed("bad entity reference", offset)
      const name = raw.slice(amp + 1, semi)
      let ch: string | undefined
      if (name === "lt") ch = "<"
      else if (name === "gt") ch = ">"
      else if (name === "amp") ch = "&"
      else if (name === "quot") ch = "\""
      else if (name === "apos") ch = "'"
      else if (name.charCodeAt(0) === 0x23) {
        const hex = name.charCodeAt(1) === 0x78 || name.charCodeAt(1) === 0x58
        // leading zeros are allowed in any number (&#00000065; is "A")
        const digits = name.slice(hex ? 2 : 1).replace(/^0+(?=.)/, "")
        const valid = hex ? /^[0-9A-Fa-f]{1,6}$/.test(digits) : /^[0-9]{1,7}$/.test(digits)
        const code = valid ? Number.parseInt(digits, hex ? 16 : 10) : -1
        if (
          code === 0x9 || code === 0xA || code === 0xD || (code >= 0x20 && code <= 0xD7FF) ||
          (code >= 0xE000 && code <= 0xFFFD) || (code >= 0x10000 && code <= 0x10FFFF)
        ) ch = String.fromCodePoint(code)
      }
      if (ch === undefined) return this.malformed(`unknown or invalid entity &${name.slice(0, 12)};`, offset)
      parts.push(raw.slice(from, amp), ch)
      from = semi + 1
      amp = raw.indexOf("&", from)
    }
    parts.push(raw.slice(from))
    return parts.join("")
  }
}
