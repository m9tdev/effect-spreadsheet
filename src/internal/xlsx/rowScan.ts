/**
 * A worksheet row's start tag read in place: the scan behind the rows
 * pass's row tags (`SheetRows`), as `CellScan` is for its cells. Writers
 * put attributes on every row that the rows pass doesn't read, such as
 * LibreOffice's `<row r="1" customFormat="false" ht="12.8" hidden="false"
 * customHeight="false" outlineLevel="0" collapsed="false">` or Excel's
 * `spans` and `x14ac:dyDescent`; the tokenizer would slice, decode and
 * list each of them. This scan checks them as the cell scan checks such
 * attributes, and hands on only `r` and `hidden`.
 *
 * It takes a start tag of this shape, all of it within the piece and short
 * of its last characters (`MARGIN`), and leaves anything else to the
 * tokenizer (`StartTagReader`), which then reads it as usual and reports
 * what is wrong:
 * - `<row`, with a prefix or none, then attributes written `name="value"`
 *   after a space, then `>` or `/>`.
 * - Each attribute has a name of letters and digits (and one colon), not
 *   starting with `xmlns`, given once, and a value in double quotes
 *   without `&` (see `CellScan.otherAttribute`). The values of `r` and `hidden` have
 *   no control character either, so the tokenizer gives them as written.
 * - The tag fits the scope's bounds: its length, its attributes, the depth.
 *
 * Every loop moves a position forward within the piece.
 *
 * @internal
 */
import type { ChildScope, StartTagReader, XmlAttributes } from "../xml/tokenizer.ts"
import { CellScan, isLetter, isLetterOrDigit, MARGIN, MAX_PREFIX } from "./cellScan.ts"

const SPACE = 0x20
const GT = 0x3E
const SLASH = 0x2F
const EQUALS = 0x3D
const COLON = 0x3A

/**
 * The longest rest of a tag compared a character at a time; a longer one is
 * sliced and compared as a whole, which is faster on it.
 */
const SHORT = 16

/** The tags the scan may leave before it stops (see `RowScan.tagsLeft`). */
const GIVE_UP = 64

const NO_ATTRIBUTES: XmlAttributes = []

/** The `hidden` values writers use, shared so that a row costs no slice for them. */
const HIDDEN: ReadonlyArray<readonly [string, string]> = [["hidden", "false"], ["hidden", "true"], ["hidden", "0"], ["hidden", "1"]]

/** Whether `piece[from, to)` has no control character (a tab, LF or CR would be normalized). */
const isPlain = (piece: string, from: number, to: number): boolean => {
  // progress: k increases up to to
  for (let k = from; k < to; k++) if (piece.charCodeAt(k) < 0x20) return false
  return true
}

/**
 * Whether `piece` has `s` at `at`, all of it before the piece's end,
 * compared a character at a time (faster than `startsWith` on short names).
 */
const sameAt = (piece: string, at: number, s: string): boolean => {
  if (at + s.length > piece.length) return false
  // progress: k increases up to s.length
  for (let k = 0; k < s.length; k++) if (piece.charCodeAt(at + k) !== s.charCodeAt(k)) return false
  return true
}

/** The end of the digits from `from`, at most 10 of them and before `to`. */
const digitsEnd = (piece: string, from: number, to: number): number => {
  const most = Math.min(to, from + 10)
  let p = from
  // progress: p increases up to most
  while (p < most) {
    const d = piece.charCodeAt(p)
    if (d < 0x30 || d > 0x39) break
    p++
  }
  return p
}

/** `hidden`'s value `piece[from, to)` as an attribute. */
const hiddenAttribute = (piece: string, from: number, to: number): readonly [string, string] => {
  // progress: k increases up to HIDDEN.length
  for (let k = 0; k < HIDDEN.length; k++) {
    const value = HIDDEN[k]![1]
    if (value.length === to - from && piece.startsWith(value, from)) return HIDDEN[k]!
  }
  return ["hidden", piece.slice(from, to)]
}

/**
 * A row tag read in full whose first attribute is `r`, with digits only:
 * its characters up to the value of `r` (`<row r="`), and from the value's
 * closing quote to the '>' (`" spans="1:8">`), and its `hidden`. Empty:
 * none. They are slices of the piece it was in (a slice of a string is
 * cheaper than a copy, and keeps its piece's memory: two pieces at most,
 * one per kept tag).
 */
class Kept {
  head = ""
  rest = ""
  hidden: readonly [string, string] | undefined
}

/** The row start tags of one part; `attributes` are those of the tag read last. */
export class RowScan implements StartTagReader {
  attributes: XmlAttributes = NO_ATTRIBUTES

  /** Its check of an attribute the rules don't read (`CellScan.otherAttribute`). */
  private readonly cells = new CellScan()

  /**
   * The tags read and left: once more than `GIVE_UP` were left, and more
   * than were read, the scan leaves every later one at once. So a part of
   * rows it can't read costs hardly more than without it.
   */
  private tagsRead = 0
  private tagsLeft = 0

  /**
   * The last two tags read in full whose first attribute is `r`, with
   * digits only (see `Kept`), the one matched or kept last first. Rows are
   * mostly written alike but for their number, sometimes in two ways (a
   * hidden row among others), and a tag that matches one of them is read
   * without checking its attributes again (`again`).
   */
  private kept = new Kept()
  private other = new Kept()
  /**
   * The tags that matched a kept one, and those that matched neither: once
   * more than `GIVE_UP` matched neither, and more than matched, tags are
   * no longer kept and compared (rows written in many ways, as a height
   * on each row, cost a read in full each).
   */
  private matched = 0
  private missed = 0

  /** How many tags the scan read, for tests that check it is taken. */
  get tagsReadWhole(): number {
    return this.tagsRead
  }

  /**
   * Reads the start tag at `piece[at]` (its '<') if it is a row's of the
   * shape this takes: the position after its '>', with `attributes` set to
   * its `r` and `hidden`; else -1.
   */
  read(piece: string, at: number, scope: ChildScope): number {
    if (this.tagsLeft > GIVE_UP && this.tagsLeft > this.tagsRead) return -1
    const end = this.tag(piece, at, scope)
    if (end < 0) this.tagsLeft++
    else this.tagsRead++
    return end
  }

  private tag(piece: string, at: number, scope: ChildScope): number {
    const limit = piece.length - MARGIN
    if (scope.depthLeft < 1 || at > limit) return -1
    const last = Math.min(limit, at + scope.tagLength)
    if (this.keeping()) {
      let end = this.again(this.kept, piece, at, last)
      if (end < 0) {
        end = this.again(this.other, piece, at, last)
        if (end >= 0) this.swap()
      }
      if (end >= 0) {
        this.matched++
        return end
      }
      this.missed++
    }
    return this.whole(piece, at, last, scope)
  }

  /** Whether tags are still kept and matched: not once most tags matched neither (see `missed`). */
  private keeping(): boolean {
    return this.missed <= GIVE_UP || this.missed <= this.matched
  }

  /** The kept tags, the other one first. */
  private swap(): void {
    const kept = this.kept
    this.kept = this.other
    this.other = kept
  }

  /** The tag at `piece[at]` read in full, its '>' at most at `last`, as `read` reads it. */
  private whole(piece: string, at: number, last: number, scope: ChildScope): number {
    // the prefix: letters and digits up to a colon, else none
    let p = at + 1
    // progress: p increases, at most MAX_PREFIX + 1 times
    while (p <= at + MAX_PREFIX && isLetterOrDigit(piece.charCodeAt(p))) p++
    const prefixLength = piece.charCodeAt(p) === COLON && p > at + 1 && isLetter(piece.charCodeAt(at + 1)) ? p + 1 - (at + 1) : 0
    p = at + 1 + prefixLength
    if (piece.charCodeAt(p) !== 0x72 || piece.charCodeAt(p + 1) !== 0x6F || piece.charCodeAt(p + 2) !== 0x77) return -1
    p += 3
    let rFrom = -1
    let rTo = -1
    let hiddenFrom = -1
    let hiddenTo = -1
    let count = 0
    let end: number
    // progress: each iteration moves p past an attribute's closing quote, or
    // ends the loop at the tag's '>', or returns
    while (true) {
      const c = piece.charCodeAt(p)
      if (c !== SPACE && c !== GT && c !== SLASH) return -1
      // progress: p increases up to last
      while (p <= last && piece.charCodeAt(p) === SPACE) p++
      if (p > last) return -1
      const first = piece.charCodeAt(p)
      if (first === GT) {
        end = p + 1
        break
      }
      if (first === SLASH) {
        if (p + 1 > last || piece.charCodeAt(p + 1) !== GT) return -1
        end = p + 2
        break
      }
      if (count >= scope.attributes) return -1
      const close = this.cells.otherAttribute(piece, p, last, count++)
      if (close < 0) return -1
      if (first === 0x72 && piece.charCodeAt(p + 1) === EQUALS) {
        rFrom = p + 3
        rTo = close
        if (!isPlain(piece, rFrom, rTo)) return -1
      } else if (first === 0x68 && close - p >= 8 && piece.startsWith("hidden=\"", p)) {
        hiddenFrom = p + 8
        hiddenTo = close
        if (!isPlain(piece, hiddenFrom, hiddenTo)) return -1
      }
      p = close + 1
    }
    const hidden = hiddenFrom < 0 ? undefined : hiddenAttribute(piece, hiddenFrom, hiddenTo)
    if (rFrom < 0) this.attributes = hidden === undefined ? NO_ATTRIBUTES : [hidden]
    else {
      const r: readonly [string, string] = ["r", piece.slice(rFrom, rTo)]
      this.attributes = hidden === undefined ? [r] : [r, hidden]
      // the first attribute, digits only: kept for the next rows (`again`)
      const head = piece.slice(at, rFrom)
      if (this.keeping() && head.indexOf("=") === head.length - 2 && digitsEnd(piece, rFrom, rTo) === rTo) {
        // in place of the one matched or kept longer ago
        this.swap()
        const kept = this.kept
        kept.head = head
        kept.rest = piece.slice(rTo, end)
        kept.hidden = hidden
      }
    }
    return end
  }

  /**
   * The tag at `piece[at]` if it is `kept`'s but for its row number: its
   * head, digits, then the same characters as its rest, the '>' at most at
   * `last`. The position after its '>', with `attributes` set; else -1. It
   * has the attributes of the tag kept, which was read in full under the
   * same bounds (the tokenizer's), with the same names and values but for
   * `r`'s, whose digits need no check (the rules check the number).
   */
  private again(kept: Kept, piece: string, at: number, last: number): number {
    const head = kept.head
    if (head === "" || !sameAt(piece, at, head)) return -1
    const q = at + head.length
    const to = digitsEnd(piece, q, piece.length)
    const rest = kept.rest
    const end = to + rest.length
    // (last is before the piece's end, so the comparison stays within it)
    if (end - 1 > last) return -1
    if (!(rest.length < SHORT ? sameAt(piece, to, rest) : piece.slice(to, end) === rest)) return -1
    const r: readonly [string, string] = ["r", piece.slice(q, to)]
    const hidden = kept.hidden
    this.attributes = hidden === undefined ? [r] : [r, hidden]
    return end
  }
}
