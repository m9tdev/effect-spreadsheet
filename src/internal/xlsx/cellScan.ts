/**
 * A worksheet cell read whole, in place: the scan behind the rows pass's
 * cell path (`SheetRows`). Most cells are written alike, such as
 * `<c r="B7" s="3" t="s"><v>12</v></c>`, and such a cell is read here in
 * one pass over its characters, without the tokenizer's events, the path
 * rules or an attribute list.
 *
 * It takes a cell of this shape, all of it within the piece and short of
 * its last characters (`MARGIN`), and leaves anything else to the
 * tokenizer and the rules (`ChildReader`), which then read it as usual and
 * report what is wrong:
 * - `<c>`, with a prefix or none (`<x:c>`: its children have the same one),
 *   with attributes written `name="value"` after a space: `r`, `s` and `t`
 *   at most once each, `r` a reference of 1 to 3 capital letters and a row
 *   number of at most 7 digits, without a leading zero; `s` a style index
 *   of 1 to 9 digits; `t` a type the reader knows; and others the rules
 *   don't read (below), as the `cm` and `vm` Excel writes on dynamic-array
 *   and in-cell picture cells. Then `/>`, or `>`, the content and `</c>`.
 * - In the content, at most one each of `<v>`, `<f>` and `<is>`, in any
 *   order, with text between them that has no `&` (the rules don't read
 *   it). `<v>` has no attributes; `<f>` may have some (the rules don't
 *   read them); `<is>` has none, and holds `<t>` elements only (they may
 *   have attributes, as `xml:space`), with text between them that has no
 *   `&`. Their text is decoded as the tokenizer decodes it (`<is>`'s
 *   joined); a `<v>`'s text is left in place (`valueFrom`, `valueTo`),
 *   and decoded only where it is used as text (`valueOf`).
 * - Attributes the rules don't read have a name of letters and digits
 *   (and one colon), not starting with `xmlns`, given once, and a value
 *   in double quotes without `&`: the tokenizer accepts them unchanged,
 *   and they bind no namespace prefix.
 * - Every tag and text fits the scope's bounds, so the tokenizer would
 *   read it without reaching a limit: a tag's length, a text's (a run, and
 *   the text an element collects), the attributes of a tag, and the depth.
 *
 * Every loop moves a position forward within the piece, and the scan
 * examines each character of the cell a bounded number of times.
 *
 * @internal
 */
import type { ChildScope } from "../xml/tokenizer.ts"

const SPACE = 0x20
const LT = 0x3C
const GT = 0x3E
const SLASH = 0x2F
const QUOTE = 0x22
const EQUALS = 0x3D
const AMP = 0x26
const CR = 0x0D
const COLON = 0x3A

/**
 * How far from the end of the piece the scan keeps its marks: a cell
 * starts, and each of its tags and texts ends, at least this many
 * characters before it. From a mark the scan reads at most 20 characters
 * on before it checks the next one, so it never reads past the end of the
 * piece. (Read there, `charCodeAt` gives NaN, and the compiled scan, once
 * it has seen one, handles every character code more slowly.) A cell
 * nearer the end is left to the tokenizer, as one cut by the end is.
 */
export const MARGIN = 32

/** The most attributes a tag the scan doesn't read may have (the tokenizer's fast paths take no more). */
const MAX_ATTRIBUTES = 8

/**
 * The name positions (start, end) of the attributes of the tag being read,
 * for the duplicate check. One buffer for every scan: a scan runs to its
 * end without a break, so none reads it while another writes it.
 */
const NAMES = new Int32Array(2 * MAX_ATTRIBUTES)

/** How a cell of a shared formula usually starts its `<f>`'s attributes (the formula's index follows). */
const SHARED = " t=\"shared\" si=\""

/**
 * The tag's '>' when, from `p`, there are 1 to 9 digits, a closing quote
 * and `/>` or `>`, the '>' at most at `last`: the attributes `t` and `si`
 * alone, which the generic check takes as well (`attributes`). Else -1.
 */
const sharedEnd = (piece: string, p: number, last: number, scope: ChildScope): number => {
  if (scope.attributes < 2) return -1
  const digits = p
  // progress: p increases, at most 9 times
  while (p < digits + 9 && p <= last && piece.charCodeAt(p) >= 0x30 && piece.charCodeAt(p) <= 0x39) p++
  if (p === digits || piece.charCodeAt(p) !== QUOTE) return -1
  const c = piece.charCodeAt(p + 1)
  const gt = c === GT ? p + 1 : c === SLASH && piece.charCodeAt(p + 2) === GT ? p + 2 : -1
  return gt <= last ? gt : -1
}

/** The cell types the scan knows, as `t` writes them (the strings the cell decoder compares with). */
export type CellType = "s" | "n" | "b" | "e" | "d" | "str" | "inlineStr"

/** The longest namespace prefix the scan takes, without its colon. */
export const MAX_PREFIX = 15

/**
 * The longest text checked a character at a time; a longer one is sliced
 * and searched by `indexOf`, which is faster on it (values of hundreds of
 * characters).
 */
const SHORT_TEXT = 32

/** Whether `piece[from, to)`, at most `SHORT_TEXT` long, has no '&' (and with `cr`, no CR). */
const isPlainShort = (piece: string, from: number, to: number, cr: boolean): boolean => {
  // progress: k increases up to to
  for (let k = from; k < to; k++) {
    const d = piece.charCodeAt(k)
    if (d === AMP || (cr && d === CR)) return false
  }
  return true
}

/** The type written at `piece[at]`, if it is a known one closed by a double quote. */
const typeAt = (piece: string, at: number): CellType | undefined => {
  const a = piece.charCodeAt(at)
  const b = piece.charCodeAt(at + 1)
  if (b === QUOTE) return a === 0x73 ? "s" : a === 0x6E ? "n" : a === 0x62 ? "b" : a === 0x65 ? "e" : a === 0x64 ? "d" : undefined
  if (a === 0x73 && b === 0x74 && piece.charCodeAt(at + 2) === 0x72 && piece.charCodeAt(at + 3) === QUOTE) return "str"
  return a === 0x69 && piece.startsWith("inlineStr\"", at) ? "inlineStr" : undefined
}

/** Whether `piece[a, b)` and `piece[c, d)` are the same name. */
const sameName = (piece: string, a: number, b: number, c: number, d: number): boolean => {
  if (b - a !== d - c) return false
  // progress: k increases up to b - a
  for (let k = 0; k < b - a; k++) if (piece.charCodeAt(a + k) !== piece.charCodeAt(c + k)) return false
  return true
}

export const isLetter = (c: number): boolean => (c >= 0x41 && c <= 0x5A) || (c >= 0x61 && c <= 0x7A)
export const isLetterOrDigit = (c: number): boolean => isLetter(c) || (c >= 0x30 && c <= 0x39)

/** The fields of the cell the scan read last; reused from cell to cell. */
export class CellScan {
  /** The tags read (start, end and empty-element tags). */
  tags = 0
  /** The column and the row (0-based) of the reference, or -1 without one. */
  column = -1
  row = -1
  /** The style index, or -1 without one. */
  style = -1
  type: CellType | undefined
  /**
   * Where the text of the `<v>` is, as written: `piece[valueFrom, valueTo)`;
   * -1 without a `<v>`. It isn't checked or decoded (`valueOf` does that).
   */
  valueFrom = -1
  valueTo = -1
  /** The text of the `<f>`, decoded; `undefined` without one. */
  formula: string | undefined
  /** The text of the `<is>`: its `<t>` elements' text, decoded and joined (`_xHHHH_` escapes left); `undefined` without one. */
  inline: string | undefined

  /** Where the cell's prefix starts, and its length with the colon (0 without one). */
  private prefixAt = 0
  private prefixLength = 0
  /** The last position a mark may be at in the piece (see `MARGIN`). */
  private limit = 0

  /**
   * Reads the cell at `piece[at]` (its '<'): the position after its last
   * '>', with the fields set; or -1 if it isn't of the shape this takes.
   */
  read(piece: string, at: number, scope: ChildScope): number {
    const limit = piece.length - MARGIN
    if (scope.depthLeft < 1 || at > limit) return -1
    this.limit = limit
    // the prefix: letters and digits up to a colon, else none
    let p = at + 1
    // progress: p increases, at most MAX_PREFIX + 1 times
    while (p <= at + MAX_PREFIX && isLetterOrDigit(piece.charCodeAt(p))) p++
    const prefixLength = piece.charCodeAt(p) === COLON && p > at + 1 && isLetter(piece.charCodeAt(at + 1)) ? p + 1 - (at + 1) : 0
    // the tags of fixed length, the longest `</is>`, fit the bounds
    if (prefixLength + 4 > scope.tagLength) return -1
    p = at + 1 + prefixLength
    if (piece.charCodeAt(p) !== 0x63) return -1
    this.prefixAt = at + 1
    this.prefixLength = prefixLength
    this.tags = 1
    this.column = -1
    this.row = -1
    this.style = -1
    this.type = undefined
    this.valueFrom = -1
    this.valueTo = -1
    this.formula = undefined
    this.inline = undefined
    // the start tag's '>' is at most here
    const last = Math.min(limit, at + scope.tagLength)
    p++
    let seen = 0
    let count = 0
    // the attributes the rules don't read, so far
    let others = 0
    // progress: each iteration moves p past an attribute's closing quote, or
    // ends the loop at the tag's '>', or returns
    while (true) {
      const c = piece.charCodeAt(p)
      if (c !== SPACE && c !== GT && c !== SLASH) return -1
      // progress: p increases up to last
      while (p <= last && piece.charCodeAt(p) === SPACE) p++
      if (p > last) return -1
      const name = piece.charCodeAt(p)
      if (name === GT) break
      if (name === SLASH) {
        if (p + 1 > last || piece.charCodeAt(p + 1) !== GT) return -1
        return p + 2
      }
      if (++count > scope.attributes) return -1
      let q = p + 3
      let d = piece.charCodeAt(q)
      const known = piece.charCodeAt(p + 1) === EQUALS && piece.charCodeAt(p + 2) === QUOTE
      if (known && name === 0x72) {
        // r: 1 to 3 capital letters, then 1 to 7 digits, the first not 0
        if ((seen & 1) !== 0) return -1
        seen |= 1
        let column = 0
        const letters = q
        // progress: q increases, at most 3 times
        while (d >= 0x41 && d <= 0x5A && q < letters + 3) {
          column = column * 26 + d - 0x40
          d = piece.charCodeAt(++q)
        }
        if (q === letters || d < 0x31 || d > 0x39) return -1
        let row = 0
        const digits = q
        // progress: q increases, at most 7 times
        while (d >= 0x30 && d <= 0x39 && q < digits + 7) {
          row = row * 10 + d - 0x30
          d = piece.charCodeAt(++q)
        }
        if (d !== QUOTE) return -1
        this.column = column - 1
        this.row = row - 1
      } else if (known && name === 0x73) {
        // s: 1 to 9 digits
        if ((seen & 2) !== 0) return -1
        seen |= 2
        let style = 0
        const digits = q
        // progress: q increases, at most 9 times
        while (d >= 0x30 && d <= 0x39 && q < digits + 9) {
          style = style * 10 + d - 0x30
          d = piece.charCodeAt(++q)
        }
        if (d !== QUOTE || q === digits) return -1
        this.style = style
      } else if (known && name === 0x74) {
        if ((seen & 4) !== 0) return -1
        seen |= 4
        const type = typeAt(piece, q)
        if (type === undefined) return -1
        this.type = type
        q += type.length
      } else {
        // an attribute the rules don't read (as Excel's `cm` and `vm`)
        q = this.otherAttribute(piece, p, last, others++)
        if (q < 0) return -1
      }
      // q is at the closing quote, which the '>' follows
      if (q >= last) return -1
      p = q + 1
    }
    if (scope.depthLeft < 2) return -1
    // progress: each iteration moves p past a child's last '>', or returns
    while (true) {
      const lt = this.text(piece, p + 1, scope)
      if (lt < 0) return -1
      const local = lt + 1 + this.prefixLength
      if (piece.charCodeAt(lt + 1) === SLASH) {
        const gt = this.endTag(piece, lt, 0x63, -1)
        return gt < 0 ? -1 : gt + 1
      }
      if (!this.prefixed(piece, lt + 1)) return -1
      const name = piece.charCodeAt(local)
      if (name === 0x76) p = this.value(piece, lt, scope)
      else if (name === 0x66) p = this.formulaText(piece, lt, scope)
      else if (name === 0x69 && piece.charCodeAt(local + 1) === 0x73) p = this.inlineText(piece, lt, scope)
      else return -1
      if (p < 0) return -1
    }
  }

  /**
   * The `<v>`'s text as the tokenizer gives it, from the `piece` the cell
   * was read in: `undefined` if a reference in it doesn't decode. A short
   * text without references or CRs is the text as written.
   */
  valueOf(piece: string, scope: ChildScope): string | undefined {
    const from = this.valueFrom
    const to = this.valueTo
    if (to - from <= SHORT_TEXT && isPlainShort(piece, from, to, true)) return piece.slice(from, to)
    return scope.decode(piece.slice(from, to))
  }

  /** Whether the cell's prefix is at `piece[at]`. */
  private prefixed(piece: string, at: number): boolean {
    const from = this.prefixAt
    // progress: k increases up to the prefix's length
    for (let k = 0; k < this.prefixLength; k++) if (piece.charCodeAt(at + k) !== piece.charCodeAt(from + k)) return false
    return true
  }

  /**
   * Text the rules don't read, from `from` up to the next '<': that '<''s
   * position, or -1 if the text has a '&' (a reference, which may not
   * decode) or is longer than a text may be.
   */
  private text(piece: string, from: number, scope: ChildScope): number {
    if (piece.charCodeAt(from) === LT) return from <= this.limit ? from : -1
    const lt = piece.indexOf("<", from)
    if (lt < 0 || lt > this.limit || lt - from > scope.textLength) return -1
    const plain = lt - from <= SHORT_TEXT ? isPlainShort(piece, from, lt, false) : piece.slice(from, lt).indexOf("&") < 0
    return plain ? lt : -1
  }

  /**
   * The end tag `</` prefix name `>` at `piece[lt]`, `name` one character
   * (`second` a second one, or -1): the position of its '>', or -1.
   */
  private endTag(piece: string, lt: number, name: number, second: number): number {
    if (piece.charCodeAt(lt + 1) !== SLASH || !this.prefixed(piece, lt + 2)) return -1
    let p = lt + 2 + this.prefixLength
    if (piece.charCodeAt(p) !== name) return -1
    if (second >= 0 && piece.charCodeAt(++p) !== second) return -1
    if (piece.charCodeAt(++p) !== GT) return -1
    this.tags++
    return p
  }

  /**
   * The attributes the rules don't read, from `p` (after the element's
   * name) to the tag's '>', at most at `last`: the position of the '>' (a
   * '/' before it: an empty element), or -1.
   */
  private attributes(piece: string, p: number, last: number, scope: ChildScope): number {
    let count = 0
    // progress: each iteration moves p past an attribute's closing quote, or returns
    while (true) {
      const c = piece.charCodeAt(p)
      if (c !== SPACE && c !== GT && c !== SLASH) return -1
      // progress: p increases up to last
      while (p <= last && piece.charCodeAt(p) === SPACE) p++
      if (p > last) return -1
      const first = piece.charCodeAt(p)
      if (first === GT) return p
      if (first === SLASH) return p + 1 <= last && piece.charCodeAt(p + 1) === GT ? p + 1 : -1
      if (count >= scope.attributes) return -1
      const close = this.otherAttribute(piece, p, last, count)
      if (close < 0) return -1
      count++
      p = close + 1
    }
  }

  /**
   * An attribute the rules don't read, at `piece[p]` (its name's first
   * character), its closing quote at most at `last`: `name="value"`, the
   * name of letters and digits (and one colon), not starting with `xmlns`,
   * not among the `index` such names read before it in the tag, and the
   * value without `&`. The position of the closing quote (before `last`),
   * or -1. (The row scan checks the attributes of a row's start tag with
   * it too.)
   */
  otherAttribute(piece: string, p: number, last: number, index: number): number {
    const names = NAMES
    if (!isLetter(piece.charCodeAt(p)) || index >= MAX_ATTRIBUTES || piece.startsWith("xmlns", p)) return -1
    // the name: letters and digits, one colon between them
    const from = p
    let colon = false
    p++
    // progress: p increases up to last
    while (p <= last) {
      const d = piece.charCodeAt(p)
      if (d === COLON && !colon && isLetter(piece.charCodeAt(p + 1))) colon = true
      else if (!isLetterOrDigit(d)) break
      p++
    }
    if (p + 1 > last || piece.charCodeAt(p) !== EQUALS || piece.charCodeAt(p + 1) !== QUOTE) return -1
    // given once
    // progress: k increases up to index
    for (let k = 0; k < index; k++) if (sameName(piece, names[2 * k]!, names[2 * k + 1]!, from, p)) return -1
    names[2 * index] = from
    names[2 * index + 1] = p
    // the value: no '&', up to the closing quote
    p += 2
    // progress: p increases up to last
    while (p <= last) {
      const d = piece.charCodeAt(p)
      if (d === QUOTE) break
      if (d === AMP) return -1
      p++
    }
    return p < last ? p : -1
  }

  /**
   * The text of an element from `from`, up to its end tag (`name`): the
   * text as `piece.slice(from, to)` with `to` returned, or -1 if it is
   * longer than a text may be (`room`) or the end tag isn't next.
   */
  private elementText(piece: string, from: number, room: number, name: number): number {
    const to = piece.indexOf("<", from)
    if (to < 0 || to > this.limit || to - from > room) return -1
    return this.endTag(piece, to, name, -1) < 0 ? -1 : to
  }

  /** A `<v>` at `piece[lt]`: the position of its last '>', or -1. */
  private value(piece: string, lt: number, scope: ChildScope): number {
    if (this.valueFrom >= 0) return -1
    const after = lt + 2 + this.prefixLength
    const c = piece.charCodeAt(after)
    if (c === SLASH) {
      if (piece.charCodeAt(after + 1) !== GT) return -1
      this.tags++
      this.valueFrom = this.valueTo = after
      return after + 1
    }
    if (c !== GT) return -1
    const from = after + 1
    const to = this.elementText(piece, from, scope.textLength, 0x76)
    if (to < 0) return -1
    this.tags++
    this.valueFrom = from
    this.valueTo = to
    return to + 3 + this.prefixLength
  }

  /** An `<f>` at `piece[lt]`: the position of its last '>', or -1. */
  private formulaText(piece: string, lt: number, scope: ChildScope): number {
    if (this.formula !== undefined) return -1
    const p = lt + 2 + this.prefixLength
    const last = Math.min(this.limit, lt + scope.tagLength)
    let gt = piece.startsWith(SHARED, p) ? sharedEnd(piece, p + SHARED.length, last, scope) : -1
    if (gt < 0) gt = this.attributes(piece, p, last, scope)
    if (gt < 0) return -1
    this.tags++
    if (piece.charCodeAt(gt - 1) === SLASH) {
      this.formula = ""
      return gt
    }
    const to = this.elementText(piece, gt + 1, scope.textLength, 0x66)
    if (to < 0) return -1
    const text = scope.decode(piece.slice(gt + 1, to))
    if (text === undefined) return -1
    this.formula = text
    return to + 3 + this.prefixLength
  }

  /** An `<is>` at `piece[lt]`: the position of its last '>', or -1. */
  private inlineText(piece: string, lt: number, scope: ChildScope): number {
    if (this.inline !== undefined || scope.depthLeft < 3) return -1
    let p = lt + 3 + this.prefixLength
    if (piece.charCodeAt(p) !== GT) return -1
    this.tags++
    let text = ""
    // the characters of its texts so far, before decoding: what they
    // collect is no longer, so their total within the bound keeps it there
    let length = 0
    // progress: each iteration moves p past a <t>'s last '>', or returns
    while (true) {
      const at = this.text(piece, p + 1, scope)
      if (at < 0) return -1
      if (piece.charCodeAt(at + 1) === SLASH) {
        const gt = this.endTag(piece, at, 0x69, 0x73)
        if (gt < 0) return -1
        this.inline = text
        return gt
      }
      if (!this.prefixed(piece, at + 1) || piece.charCodeAt(at + 1 + this.prefixLength) !== 0x74) return -1
      const gt = this.attributes(piece, at + 2 + this.prefixLength, Math.min(this.limit, at + scope.tagLength), scope)
      if (gt < 0) return -1
      this.tags++
      if (piece.charCodeAt(gt - 1) === SLASH) {
        p = gt
        continue
      }
      const to = this.elementText(piece, gt + 1, scope.textLength - length, 0x74)
      if (to < 0) return -1
      length += to - (gt + 1)
      const part = scope.decode(piece.slice(gt + 1, to))
      if (part === undefined) return -1
      text = text === "" ? part : text + part
      p = to + 3 + this.prefixLength
    }
  }
}
