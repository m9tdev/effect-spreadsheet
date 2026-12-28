/**
 * The worksheet rows pass's row tags read in place (`RowScan`, through the
 * tokenizer's `readChildTags`) against the same pass without the cell path,
 * which reads every row tag through the tokenizer: the same input must give
 * the same rows, the same error and the same work, however it is split. And
 * the scan is taken on the row tags writers write.
 */
import fc from "fast-check"
import { describe, expect, it } from "vitest"
import { RowScan } from "../src/internal/xlsx/rowScan.ts"
import { type SheetContext, SheetRows } from "../src/internal/xlsx/sheet.ts"
import { XmlTokenizer } from "../src/internal/xml/tokenizer.ts"
import type { SpreadsheetError } from "../src/SpreadsheetError.ts"
import * as SpreadsheetLimits from "../src/SpreadsheetLimits.ts"
import type { Row } from "../src/Workbook.ts"
import { counter } from "./helpers/meter.ts"
import { rowsText, SHEET_DOCUMENT } from "./helpers/sheet-differential.ts"

type Limits = SpreadsheetLimits.Limits

const context = (limits: Partial<Limits> = {}): SheetContext => ({
  part: "xl/worksheets/sheet1.xml",
  strings: ["zero", "one"],
  styles: { count: 1, format: () => undefined },
  date1904: false,
  limits: { ...SpreadsheetLimits.defaults, ...limits }
})

interface Outcome {
  readonly rows: ReadonlyArray<Row>
  readonly error: Record<string, unknown> | undefined
  readonly work: number
  /** Row tags read in place. */
  readonly tags: number
}

const run = (pieces: ReadonlyArray<string>, ctx: SheetContext, wholeCells: boolean): Outcome => {
  const rows = new SheetRows(ctx, wholeCells)
  const characters = counter("characters")
  const tokenizer = new XmlTokenizer(rows, ctx.limits, ctx.part, characters)
  const out: Array<Row> = []
  let error: SpreadsheetError | undefined
  for (const piece of pieces) {
    error = tokenizer.feed(piece)
    out.push(...rows.take())
    if (error !== undefined) break
  }
  error ??= tokenizer.end()
  out.push(...rows.take())
  return { rows: out, error: error === undefined ? undefined : { ...error, _tag: error._tag }, work: characters.total(), tags: rows.rowTagsReadWhole }
}

/** The rows pass with the scan gives what it gives without, on `pieces`; returns its outcome. */
const same = (pieces: ReadonlyArray<string>, ctx: SheetContext = context()): Outcome => {
  const scanned = run(pieces, ctx, true)
  const usual = run(pieces, ctx, false)
  expect(usual.tags).toBe(0)
  expect({ ...scanned, rows: rowsText(scanned.rows), tags: 0 }).toEqual({ ...usual, rows: rowsText(usual.rows), tags: 0 })
  return scanned
}

/** A worksheet of `data`, with rows after it, so that its last tag isn't near the end of the piece (where the scan leaves it). */
const sheet = (data: string) => `<worksheet><sheetData>${data}<row/><row/><row/><row/><row/><row/></sheetData></worksheet>`
/** The tags the padding rows of `sheet` add, read in place. */
const PADDING = 4

/** LibreOffice's row attributes after `r`, as it writes them on every row. */
const LIBREOFFICE = ` customFormat="false" ht="12.8" hidden="false" customHeight="false" outlineLevel="0" collapsed="false"`

/** A piece that counts the reads of its characters past its end. */
class Watched extends String {
  past = 0
  override charCodeAt(index: number): number {
    if (index >= this.length) this.past++
    return super.charCodeAt(index)
  }
}

describe("xlsx row tags", () => {
  it("reads the row tags writers write in place, with the rows the rules give", () => {
    const xml = sheet(
      `<row r="1"${LIBREOFFICE}><c r="A1" s="0" t="s"><v>0</v></c></row>` +
        `<row r="2"${LIBREOFFICE}><c r="A2" s="0" t="n"><v>2</v></c></row>` +
        `<row r="3" s="2" customFormat="true" ht="24.5" hidden="true" customHeight="true" outlineLevel="1" collapsed="false"></row>` +
        `<row r="4" spans="1:2" x14ac:dyDescent="0.25" hidden="1"/>` +
        `<row r="6" hidden="0"><c><v>6</v></c></row>` +
        `<row hidden="TRUE"><c><v>7</v></c></row>` +
        `<row><c r="B9" t="s"><v>1</v></c></row>` +
        `<x:row r="10" ht="15"/><row r="0012" hidden=""/><row r="13"/>` +
        // values that start like the usual ones
        `<row r="14" hidden="10"/><row r="15" hidden="truex"/><row r="16" hidden="0x"/>`
    )
    const { rows, error, tags } = same([xml])
    expect(error).toBeUndefined()
    expect(tags).toBe(13 + PADDING)
    expect(rows.slice(0, 13).map((row) => [row.index, row.hidden, row.cells.length])).toEqual([
      [0, false, 1],
      [1, false, 1],
      [2, true, 0],
      [3, true, 0],
      [5, false, 1],
      [6, false, 1],
      [8, false, 1],
      [9, false, 0],
      [11, false, 0],
      [12, false, 0],
      [13, false, 0],
      [14, false, 0],
      [15, false, 0]
    ])
  })

  it("reads rows written alike but for their number, and those that differ, with the rows the rules give", () => {
    // the same tag but for r, then one whose other attributes differ, a
    // number too long, a number with a letter, a tag that differs past its
    // number only in its last characters, and the first shape again
    const rows = [
      `<row r="1"${LIBREOFFICE}>`,
      `<row r="2"${LIBREOFFICE}>`,
      `<row r="30"${LIBREOFFICE.replace("12.8", "13.8")}>`,
      `<row r="31"${LIBREOFFICE.replace("hidden=\"false\"", "hidden=\"true\"")}>`,
      `<row r="32"${LIBREOFFICE.replace("hidden=\"false\"", "hidden=\"true\"")}>`,
      `<row r="12345678901"${LIBREOFFICE.replace("hidden=\"false\"", "hidden=\"true\"")}>`,
      `<row r="40x"${LIBREOFFICE.replace("hidden=\"false\"", "hidden=\"true\"")}>`,
      `<row r="41"${LIBREOFFICE.replace("hidden=\"false\"", "hidden=\"true\"")}/>`,
      `<row r="42"${LIBREOFFICE}>`
    ]
    const xml = sheet(rows.map((tag) => (tag.endsWith("/>") ? tag : `${tag}</row>`)).join(""))
    const { rows: read, error } = same([xml])
    // r="12345678901" is past any row limit
    expect(error).toMatchObject({ _tag: "LimitExceeded", limit: "maxRows" })
    expect(read.map((row) => [row.index, row.hidden])).toEqual([[0, false], [1, false], [29, false], [30, true], [31, true]])
    const later = sheet(rows.filter((_, k) => k !== 5 && k !== 6).map((tag) => (tag.endsWith("/>") ? tag : `${tag}</row>`)).join(""))
    const after = same([later])
    expect(after.error).toBeUndefined()
    expect(after.tags).toBe(7 + PADDING)
    expect(after.rows.slice(0, 7).map((row) => [row.index, row.hidden])).toEqual([[0, false], [1, false], [29, false], [30, true], [31, true], [40, true], [41, false]])
  })

  it("matches a row tag only against what a kept tag holds, not what two tags held", () => {
    // three shapes, so a kept tag is replaced; row 4's tag is followed by
    // text, a real cell and text that spell the replaced tag's rest
    const xml = sheet(
      `<row r="1"><c r="A1"><v>1</v></c></row><row r="2" hidden="1"><c r="A2"><v>2</v></c></row>` +
        `<row r="3" a="<c><v>5</v></c>"><c r="A3"><v>3</v></c></row><row r="4">" a="<c><v>5</v></c>"></row>`
    )
    const { rows, error } = same([xml])
    expect(error).toBeUndefined()
    expect(rows[3]!.cells).toEqual([{ _tag: "Number", column: 0, value: 5 }])
  })

  it("leaves every other row tag to the tokenizer, which gives the same rows or error", () => {
    const left = [
      `<row r='1'>`,
      `<row r="1" r="2">`,
      `<row r="1" ht="1" ht="2">`,
      `<row r="1" xmlns:x="urn:x">`,
      `<row xmlns="urn:x" r="1">`,
      `<row r="&#49;">`,
      `<row r="1" ht="a&amp;b">`,
      `<row r="1\t">`,
      `<row hidden="tr\nue" r="1">`,
      `<row r="1"\tht="1">`,
      `<row\tr="1">`,
      `<row r ="1">`,
      `<row r="1" a&b="1">`,
      `<row r="1" 1a="1">`,
      `<row r="1" a:b:c="1">`,
      `<row r="1" ht="1"ht="2">`,
      `<row r="1" a="1" b="2" c="3" d="4" e="5" f="6" g="7" h="8">`,
      `<row r="1" ${"a".repeat(1100)}="1">`,
      `<rows r="1">`,
      `<rowx r="1">`,
      `<row:x r="1">`,
      `<abcdefghijklmnop:row r="1">`
    ]
    for (const tag of left) {
      const { tags } = same([sheet(`${tag}<c><v>1</v></c></row>`)])
      expect(tags, tag).toBeLessThanOrEqual(PADDING)
    }
    // after a tag of the same length but for a value with '&' or a duplicate name
    const pairs = [
      [`<row r="1" ht="1">`, `<row r="2" ht="&">`],
      [`<row r="1"${LIBREOFFICE}>`, `<row r="2"${LIBREOFFICE.replace("collapsed=\"false\"", "collapsed=\"fals&\"")}>`],
      [`<row r="1"${LIBREOFFICE}>`, `<row r="2"${LIBREOFFICE.replace("outlineLevel", "customHeight")}>`]
    ]
    for (const [first, second] of pairs) {
      // (the tokenizer then fails on it)
      const { error, tags } = same([sheet(`${first}</row>${second}</row>`)])
      expect(error, second).toMatchObject({ _tag: "MalformedFile" })
      expect(tags, second).toBe(1)
    }
    // a number followed by other characters than the kept tag's
    for (const second of [`<row r="2x"></row>`, `<row r="2' ht="1"></row>`, `<row r="2"/>`]) {
      same([sheet(`<row r="1"></row>${second}<row r="3"></row>`)])
    }
    // read in place, the bad ones fail as the rules fail them
    for (const tag of [`<row r="x">`, `<row r="0">`, `<row r="1"><c r="A2"><v>1</v></c>`]) {
      const { error, tags } = same([sheet(`${tag}</row>`)])
      expect(error, tag).toMatchObject({ _tag: "MalformedFile" })
      expect(tags, tag).toBe(1)
    }
  })

  it("random and mutated worksheets give the same rows, error and work as the rules, however split", () => {
    fc.assert(
      fc.property(SHEET_DOCUMENT, fc.array(fc.nat(3000), { maxLength: 8 }), (doc, cuts) => {
        const points = [...new Set(cuts.map((c) => Math.min(doc.length, c)))].sort((a, b) => a - b)
        const pieces = [0, ...points].map((from, k) => doc.slice(from, k < points.length ? points[k] : doc.length))
        same([doc])
        same(pieces)
      }),
      { numRuns: 1000 }
    )
  })

  it("reads no character past the end of a piece, wherever the piece ends", () => {
    const scope = { depthLeft: 10, tagLength: 2000, textLength: 2000, attributes: 8, decode: (raw: string) => raw, tags: 0 }
    const docs = fc.sample(SHEET_DOCUMENT, { numRuns: 200, seed: 7 })
    const p = "abcdefghijklmno:"
    docs.push(`<${p}sheetData><${p}row r="1"${LIBREOFFICE}/><${p}row r="2"${LIBREOFFICE}/><${p}row r="12345"${LIBREOFFICE}/></${p}sheetData>`)
    for (const doc of docs) {
      const scan = new RowScan()
      // progress: cut increases up to doc.length
      for (let cut = 0; cut <= doc.length; cut++) {
        const piece = new Watched(doc.slice(0, cut))
        // progress: at moves to the next '<'
        for (let at = piece.indexOf("<"); at >= 0; at = piece.indexOf("<", at + 1)) scan.read(piece as unknown as string, at, scope)
        expect(piece.past, doc.slice(0, cut)).toBe(0)
      }
    }
  })

  it("takes a tag up to each limit, and leaves the one that reaches it", () => {
    const tag = `<row r="1"${LIBREOFFICE}>`
    const xml = sheet(`${tag}<c/></row>${tag.replace("\"1\"", "\"2\"")}</row>`)
    // after its '<', with its '>'
    const length = tag.length - 1
    const cases: ReadonlyArray<readonly [Partial<Limits>, number]> = [
      [{ maxXmlAttributes: 7 }, 2 + PADDING],
      // (the tokenizer then fails on the first row's attributes)
      [{ maxXmlAttributes: 6 }, 0],
      [{ maxStringLength: length }, 2 + PADDING],
      [{ maxStringLength: length - 1 }, PADDING],
      // <worksheet><sheetData><row>: the row is at depth 3, its cell at 4
      [{ maxXmlDepth: 4 }, 2 + PADDING],
      // (the first row is read, then its cell fails)
      [{ maxXmlDepth: 3 }, 1],
      [{ maxXmlDepth: 2 }, 0]
    ]
    for (const [limits, read] of cases) expect(same([xml], context(limits)).tags, JSON.stringify(limits)).toBe(read)
    // a tag written as one read before but for a longer row number may be too long
    const longer = sheet(`${tag}</row>${tag.replace("\"1\"", "\"2\"")}</row>${tag.replace("\"1\"", "\"10\"")}</row>`)
    expect(same([longer], context({ maxStringLength: length })).tags).toBe(2 + PADDING)
    expect(same([longer], context({ maxStringLength: length + 1 })).tags).toBe(3 + PADDING)
  })

  it("stops for the rest of the part once it left most tags it was offered", () => {
    const odd = Array.from({ length: 100 }, (_, k) => `<row r='${k + 1}'></row>`).join("")
    const usual = Array.from({ length: 100 }, (_, k) => `<row r="${k + 101}"></row>`).join("")
    const off = same([sheet(odd + usual)])
    expect(off.rows).toHaveLength(200 + 6)
    expect(off.tags).toBe(0)
    // a few odd tags among usual ones don't stop it
    const mixed = Array.from({ length: 200 }, (_, k) => (k % 3 === 0 ? `<row r='${k + 1}'></row>` : `<row r="${k + 1}"></row>`)).join("")
    expect(same([sheet(mixed)]).tags).toBe(133 + PADDING)
  })
})
