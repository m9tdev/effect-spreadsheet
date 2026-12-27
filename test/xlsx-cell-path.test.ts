/**
 * The worksheet rows pass's cell path (whole cells read in place) against
 * the same pass without it, which reads every cell through the tokenizer's
 * events and the rules: the same input must give the same rows, the same
 * error (tag, reason, offset and limit numbers) and the same work, however
 * it is split. And the path is taken on the cells files usually hold.
 */
import fc from "fast-check"
import { describe, expect, it } from "vitest"
import { CellScan } from "../src/internal/xlsx/cellScan.ts"
import type { SheetContext } from "../src/internal/xlsx/sheet.ts"
import { SheetRows } from "../src/internal/xlsx/sheet.ts"
import { XmlTokenizer } from "../src/internal/xml/tokenizer.ts"
import type { SpreadsheetError } from "../src/SpreadsheetError.ts"
import * as SpreadsheetLimits from "../src/SpreadsheetLimits.ts"
import type { Row } from "../src/Workbook.ts"
import { counter } from "./helpers/meter.ts"
import { CUTS, differSheet, rowsText, SHEET_CONTEXT, SHEET_DOCUMENT, splitAt } from "./helpers/sheet-differential.ts"

type Limits = SpreadsheetLimits.Limits
const defaults = SpreadsheetLimits.defaults

const STYLES: SheetContext["styles"] = {
  count: 3,
  // style 1 shows dates, style 2 a custom number format
  format: (style) => (style === 1 ? { code: "yyyy-mm-dd", date: true } : style === 2 ? { code: "0.00", date: false } : undefined)
}

const context = (limits: Partial<Limits> = {}, strings: ReadonlyArray<string> | undefined = ["zero", "one", "two"]): SheetContext => ({
  part: "xl/worksheets/sheet1.xml",
  strings,
  styles: STYLES,
  date1904: false,
  limits: { ...defaults, ...limits }
})

interface Outcome {
  readonly rows: ReadonlyArray<Row>
  readonly error: Record<string, unknown> | undefined
  readonly work: number
  /** Cells the cell path read. */
  readonly whole: number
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
  return { rows: out, error: error === undefined ? undefined : { ...error, _tag: error._tag }, work: characters.total(), whole: rows.cellsReadWhole }
}

/** The cell path gives what the rules give, on `pieces`; returns its outcome. */
const same = (pieces: ReadonlyArray<string>, ctx: SheetContext = context()): Outcome => {
  const whole = run(pieces, ctx, true)
  const usual = run(pieces, ctx, false)
  expect(usual.whole).toBe(0)
  expect({ ...whole, rows: rowsText(whole.rows), whole: 0 }).toEqual({ ...usual, rows: rowsText(usual.rows), whole: 0 })
  return whole
}

const sheet = (data: string) => `<worksheet><sheetData>${data}</sheetData></worksheet>`

/** A piece that counts the reads of its characters past its end. */
class Watched extends String {
  past = 0
  override charCodeAt(index: number): number {
    if (index >= this.length) this.past++
    return super.charCodeAt(index)
  }
}

/** Numbers as a cell's `<v>` may hold them: up to 17 digits before and after a point, maybe an exponent. */
const NUMERAL = fc.tuple(
  fc.constantFrom("", "-"),
  fc.stringMatching(/^[0-9]{1,17}$/),
  fc.option(fc.stringMatching(/^[0-9]{0,17}$/), { nil: undefined }),
  fc.option(fc.stringMatching(/^[eE][+-]?[0-9]{1,3}$/), { freq: 4, nil: undefined })
).map(([sign, whole, fraction, exponent]) => `${sign}${whole}${fraction === undefined ? "" : `.${fraction}`}${exponent ?? ""}`)

describe("xlsx cell path", () => {
  it("random and mutated worksheets give the same rows, error and work as the rules, however split", () => {
    fc.assert(
      fc.property(SHEET_DOCUMENT, CUTS, SHEET_CONTEXT, fc.boolean(), (doc, cuts, ctx, fastPaths) => {
        expect(differSheet([doc], ctx, fastPaths)).toBeUndefined()
        expect(differSheet(splitAt(doc, cuts), ctx, fastPaths)).toBeUndefined()
      }),
      { numRuns: 3000 }
    )
  })

  it("reads numbers of up to 17 digits whole, with the value the rules give", () => {
    fc.assert(
      fc.property(fc.array(fc.tuple(NUMERAL, fc.constantFrom("", " s=\"1\"", " s=\"2\"")), { minLength: 1, maxLength: 8 }), SHEET_CONTEXT, (cells, ctx) => {
        const xml = sheet(`<row r="1">${cells.map(([n, s]) => `<c${s}><v>${n}</v></c>`).join("")}</row>`)
        expect(differSheet([xml], ctx)).toBeUndefined()
      }),
      { numRuns: 2000 }
    )
    // the digits alone are exact up to 15 of them; past that, the value is rounded once
    const xml = sheet(`<row r="1"><c><v>123456789012345.6</v></c><c><v>0.1</v></c><c><v>-0.000000000000001</v></c><c><v>9007199254740993</v></c></row>`)
    const { rows, whole } = same([xml])
    expect(whole).toBe(4)
    expect(rows[0]!.cells.map((c) => c._tag === "Number" && c.value)).toEqual([123456789012345.6, 0.1, -1e-15, 9007199254740992])
  })

  it("reads a shared formula's cells whole, with the formula the rules give", () => {
    const xml = sheet(
      `<row r="1"><c r="A1"><f t="shared" si="0"/><v>1</v></c><c r="B1"><f t="shared" si="12" /><v>2</v></c>` +
        `<c r="C1"><f t="shared" si="3">A1+1</f><v>3</v></c><c r="D1"><f t="shared" si="4" ref="D1:D9">B1</f><v>4</v></c></row>`
    )
    const { rows, whole } = same([xml])
    expect(whole).toBe(4)
    expect(rows[0]!.cells).toEqual([
      { _tag: "Number", column: 0, value: 1 },
      { _tag: "Number", column: 1, value: 2 },
      { _tag: "Number", column: 2, value: 3, formula: "A1+1" },
      { _tag: "Number", column: 3, value: 4, formula: "B1" }
    ])
  })

  it("reads no character past the end of a piece, wherever the piece ends", () => {
    const scope = { depthLeft: 10, tagLength: 2000, textLength: 2000, attributes: 64, decode: (raw: string) => raw, tags: 0 }
    const scan = new CellScan()
    fc.assert(
      fc.property(SHEET_DOCUMENT, (doc) => {
        // progress: cut increases up to doc.length
        for (let cut = 0; cut <= doc.length; cut++) {
          const piece = new Watched(doc.slice(0, cut))
          // progress: at moves to the next '<'
          for (let at = piece.indexOf("<"); at >= 0; at = piece.indexOf("<", at + 1)) scan.read(piece as unknown as string, at, scope)
          expect(piece.past, `${doc.slice(0, cut)}`).toBe(0)
        }
      }),
      { numRuns: 300 }
    )
    // the longest prefix the scan takes makes its longest reads past a mark
    const p = "abcdefghijklmno:"
    const cell = `<${p}c r="A1"><${p}f t="shared" si="0"/><${p}v>1</${p}v></${p}c>`
    const doc = `<${p}sheetData><${p}row>${cell.repeat(3)}</${p}row></${p}sheetData>`
    // progress: cut increases up to doc.length
    for (let cut = 0; cut <= doc.length; cut++) {
      const piece = new Watched(doc.slice(0, cut))
      // progress: at moves to the next '<'
      for (let at = piece.indexOf("<"); at >= 0; at = piece.indexOf("<", at + 1)) scan.read(piece as unknown as string, at, scope)
      expect(piece.past, String(cut)).toBe(0)
    }
  })

  it("reads the usual cells whole, with the values the rules give", () => {
    const xml = sheet(
      `<row r="2" spans="1:9"><c r="A2" s="0" t="s"><v>1</v></c><c r="B2"><v>2.5</v></c><c r="C2" s="1"><v>44197</v></c>` +
        `<c r="D2" s="2" t="n"><v>-1E+2</v></c><c r="E2" t="b"><v>1</v></c><c r="F2" t="e"><v>#N/A</v></c>` +
        `<c r="G2" t="str"><f t="shared" ref="G2:G9" si="0">"a_x0041_"&amp;B2</f><v>a_x0042_</v></c>` +
        `<c r="H2" t="inlineStr"><is><t xml:space="preserve"> x </t><t>&lt;_x0043_</t></is></c><c r="I2" s="2"/><c r="J2" s="2"><f>_x0043_1</f><v>2</v></c><c r="K2"><v/></c></row>` +
        `<row r="3">\n  <c r="A3" t="s">\n    <v>2</v>\n  </c>\n  <c><v>7</v><f/></c>\n  <c t="str"><v>a\r\nb &amp; c</v></c>\n</row>`
    )
    const { rows, error, whole } = same([xml])
    expect(error).toBeUndefined()
    expect(whole).toBe(14)
    expect(rows).toEqual([
      {
        index: 1,
        hidden: false,
        cells: [
          { _tag: "Text", column: 0, value: "one" },
          { _tag: "Number", column: 1, value: 2.5 },
          { _tag: "Date", column: 2, value: new Date(Date.UTC(2021, 0, 1)), numFmt: "yyyy-mm-dd" },
          { _tag: "Number", column: 3, value: -100, numFmt: "0.00" },
          { _tag: "Boolean", column: 4, value: true },
          { _tag: "Error", column: 5, value: "#N/A" },
          { _tag: "Text", column: 6, value: "aB", formula: "\"aA\"&B2" },
          { _tag: "Text", column: 7, value: " x <C" },
          { _tag: "Empty", column: 8 },
          { _tag: "Number", column: 9, value: 2, formula: "C1", numFmt: "0.00" },
          { _tag: "Empty", column: 10 }
        ]
      },
      {
        index: 2,
        hidden: false,
        cells: [{ _tag: "Text", column: 0, value: "two" }, { _tag: "Number", column: 1, value: 7 }, { _tag: "Text", column: 2, value: "a\nb & c" }]
      }
    ])
  })

  it("reads cells with attributes the rules don't read whole, as Excel's dynamic-array and in-cell picture cells", () => {
    const xml = sheet(
      `<row r="1" spans="1:4" x14ac:dyDescent="0.25"><c r="A1" t="str" cm="1"><f t="array" ref="A1">_xlfn.XLOOKUP(B1,C:C,D:D)</f><v>Porto</v></c>` +
        `<c r="B1" t="e" vm="3"><v>#VALUE!</v></c><c cm="2" s="1" r="C1" ph="1" x14ac:dyDescent="0.25"><v>44197</v></c>` +
        `<c r="D1" ss="1" te="b" rr="2"><v>1.5</v></c></row>`
    )
    const { rows, error, whole } = same([xml])
    expect(error).toBeUndefined()
    expect(whole).toBe(4)
    expect(rows).toEqual([
      {
        index: 0,
        hidden: false,
        cells: [
          { _tag: "Text", column: 0, value: "Porto", formula: "_xlfn.XLOOKUP(B1,C:C,D:D)" },
          { _tag: "Error", column: 1, value: "#VALUE!" },
          { _tag: "Date", column: 2, value: new Date(Date.UTC(2021, 0, 1)), numFmt: "yyyy-mm-dd" },
          { _tag: "Number", column: 3, value: 1.5 }
        ]
      }
    ])
  })

  it("leaves a cell with an attribute it can't take, even in a piece that starts inside a tag", () => {
    // the second piece starts with the rest of A1's <f> tag, which looks like
    // an attribute and an end: a scan that went back there would read B1 wrongly
    const head = sheet(`<row r="1"><c r="A1"><f`).slice(0, -"</sheetData></worksheet>".length)
    const rest = ` s="1"></f><v>2</v></c><c r="B1"><f a&b="1">X</f><v>3</v></c></row>` +
      Array.from({ length: 3 }, (_, k) => `<row r="${k + 2}"><c r="A${k + 2}"><v>${k}</v></c></row>`).join("") + "</sheetData></worksheet>"
    const { error } = same([head, rest])
    expect(error).toMatchObject({ _tag: "MalformedFile" })
  })

  it("reads prefixed cells whole, and rows without a number, numbered by their first cell", () => {
    const xml = `<x:worksheet xmlns:x="urn:x"><x:sheetData><x:row><x:c r="B4" t="s"><x:v>0</x:v></x:c><x:c><x:v>1</x:v></x:c></x:row>` +
      `<x:row><x:c t="str"><x:v>a &amp; b</x:v></x:c></x:row></x:sheetData></x:worksheet>`
    const { rows, error, whole } = same([xml])
    expect(error).toBeUndefined()
    expect(whole).toBe(3)
    expect(rows).toEqual([
      { index: 3, hidden: false, cells: [{ _tag: "Text", column: 1, value: "zero" }, { _tag: "Number", column: 2, value: 1 }] },
      { index: 4, hidden: false, cells: [{ _tag: "Text", column: 0, value: "a & b" }] }
    ])
  })

  it("gives the rules' error for a row without a number whose first cell names the previous row", () => {
    // the second <row> has no r: its first cell numbers it, and B1 names row 1 again
    const xml = sheet(`<row r="1"><c r="A1"><v>1</v></c></row><row><c r="B1"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c></row>`)
    const { error, whole } = same([xml])
    expect(error).toMatchObject({ _tag: "MalformedFile", reason: "row 1 after row 1" })
    // A1 is read whole; B1 is left to the rules, which give the error
    expect(whole).toBe(1)
  })

  it("adds no row at maxRows: a cell that would number it is left to the rules, which give the limit", () => {
    for (const data of [`<row r="3"><c r="A3"><v>1</v></c></row>`, `<row><c r="A3"><v>1</v></c></row>`]) {
      const { rows, error, whole } = same([sheet(data)], context({ maxRows: 2 }))
      expect(error).toMatchObject({ _tag: "LimitExceeded", limit: "maxRows" })
      expect(rows).toEqual([])
      expect(whole).toBe(0)
    }
  })

  it("leaves every other cell to the rules, which give the same rows or error", () => {
    const left = [
      // attributes it doesn't take
      `<c r='A1'><v>1</v></c>`,
      `<c r="A1" cm='1'><v>1</v></c>`,
      `<c r="A1" cm="1" cm="2"><v>1</v></c>`,
      `<c cm="1" r="A1" vm="1" cm="1"><v>1</v></c>`,
      `<c r="A1" cm="&amp;"><v>1</v></c>`,
      `<c r="A1" a&b="1"><v>1</v></c>`,
      `<c r="A1" 1a="1"><v>1</v></c>`,
      `<c r="A1" a:b:c="1"><v>1</v></c>`,
      `<c r="A1" cm ="1"><v>1</v></c>`,
      `<c r="A1" xmlns="urn:a"><v>1</v></c>`,
      `<c  r="A1"/>`.replace("  ", "\t"),
      `<c r = "A1"/>`,
      `<c r="a1"/>`,
      `<c r="$A$1"/>`,
      `<c r="A01"/>`,
      `<c r="AAAA1"/>`,
      `<c r="A12345678"/>`,
      `<c r="A1" r="B1"/>`,
      `<c s="1234567890"/>`,
      `<c s=""/>`,
      `<c s="x"/>`,
      `<c s="&#49;"><v>44197</v></c>`,
      `<c t="x"><v>1</v></c>`,
      `<c t="&#115;"><v>1</v></c>`,
      `<c xmlns:y="urn:y"/>`,
      // children it doesn't take
      `<c><v>1</v><v>2</v></c>`,
      `<c><v a="1">1</v></c>`,
      `<c><v>1<x/></v></c>`,
      `<c><v><![CDATA[1]]></v></c>`,
      `<c><v>1</v ></c>`,
      `<c><v>1</v></c >`,
      `<c><f>A1</f><f>B1</f><v>1</v></c>`,
      `<c><f t="shared" t="array">A1</f><v>1</v></c>`,
      `<c><f xmlns:y="urn:y">A1</f><v>1</v></c>`,
      `<c><f a="&amp;">A1</f><v>1</v></c>`,
      `<c><f>A1<g/></f></c>`,
      `<c><f t="shared" si="1x>A1</f><v>1</v></c>`,
      `<c><f t="shared" si="0"x>A1</f><v>1</v></c>`,
      `<c><f t="shared" si="0"/x><v>1</v></c>`,
      `<c><f t="shared" si="0" a&c="1">A1</f><v>1</v></c>`,
      `<c t="inlineStr"><is><r><t>x</t></r></is></c>`,
      `<c t="inlineStr"><is><t>x</t><rPh><t>y</t></rPh></is></c>`,
      `<c t="inlineStr"><is a="1"><t>x</t></is></c>`,
      `<c t="inlineStr"><is><t>x</t></is><is><t>y</t></is></c>`,
      `<c><extLst><ext/></extLst><v>1</v></c>`,
      `<c><!-- note --><v>1</v></c>`,
      `<c>&amp;<v>1</v></c>`,
      `<x:c><y:v>1</y:v></x:c>`,
      `<x:c><v>1</v></x:c>`,
      // values the rules reject, and cells they place elsewhere
      `<c t="s"><v>9</v></c>`,
      `<c t="s"><v>x</v></c>`,
      `<c><v>1e400</v></c>`,
      `<c><v>abc</v></c>`,
      `<c><v>-</v></c>`,
      `<c><v>.</v></c>`,
      `<c t="b"><v>2</v></c>`,
      `<c t="d"><v>x</v></c>`,
      `<c r="A2"><v>1</v></c>`,
      `<c><v>&bad;</v></c>`,
      `<c><f>&bad;</f></c>`
    ]
    for (const cell of left) {
      const xml = sheet(`<row r="1">${cell}<c r="Z1"><v>1</v></c></row>`)
      const { whole } = same([xml])
      expect(whole, cell).toBeLessThanOrEqual(1)
    }
  })

  it("reads a cell whole only when it lies within a piece, and gives the same rows however it is split", () => {
    const xml = sheet(`<row r="1"><c r="A1" s="1" t="n"><f>A2</f><v>44197.5</v></c><c r="B1" t="inlineStr"><is><t>x</t></is></c></row>`)
    const whole = same([xml])
    expect(whole.whole).toBe(2)
    // progress: at increases up to xml.length
    for (let at = 0; at <= xml.length; at++) {
      const split = same([xml.slice(0, at), xml.slice(at)])
      expect(rowsText(split.rows), String(at)).toBe(rowsText(whole.rows))
    }
  })

  it("stops for the rest of the part once it left most cells it was offered", () => {
    const odd = Array.from({ length: 100 }, (_, k) => `<row r="${k + 1}"><c r='A${k + 1}'><v>${k}</v></c></row>`).join("")
    const usual = Array.from({ length: 100 }, (_, k) => `<row r="${k + 101}"><c r="A${k + 101}"><v>${k}</v></c></row>`).join("")
    const off = same([sheet(odd + usual)])
    expect(off.rows).toHaveLength(200)
    expect(off.whole).toBe(0)
    // a few odd cells among usual ones don't stop it
    const mixed = Array.from({ length: 200 }, (_, k) => `<row r="${k + 1}"><c ${k % 3 === 0 ? `r='A${k + 1}'` : `r="A${k + 1}"`}><v>${k}</v></c></row>`).join("")
    expect(same([sheet(mixed)]).whole).toBe(133)
  })

  it("takes a cell up to each limit, and leaves the one that reaches it", () => {
    const cells = `<row r="1"><c r="A1" s="1" t="n"><v>12</v></c><c r="B1"><v>3</v></c><c r="C1"><v>4</v></c></row>`
    const cases: ReadonlyArray<readonly [Partial<Limits>, number]> = [
      [{ maxCellsPerSheet: 3 }, 3],
      [{ maxCellsPerSheet: 2 }, 2],
      [{ maxColumns: 3 }, 3],
      [{ maxColumns: 2 }, 2],
      // <worksheet><sheetData><row><c><v>: the <v> is at depth 5
      [{ maxXmlDepth: 5 }, 3],
      [{ maxXmlDepth: 4 }, 0],
      [{ maxXmlDepth: 3 }, 0],
      // the start tag <c r="A1" s="1" t="n">, after its '<', is 21 characters
      [{ maxStringLength: 21 }, 3],
      [{ maxStringLength: 20 }, 2],
      [{ maxXmlAttributes: 3 }, 3],
      // (the rules then fail on the first cell's attributes)
      [{ maxXmlAttributes: 2 }, 0]
    ]
    for (const [limits, read] of cases) expect(same([sheet(cells)], context(limits)).whole, JSON.stringify(limits)).toBe(read)
    // the attributes of an element the rules don't read count too
    const formula = sheet(`<row><c><f a="1" b="2" c="3">A1</f><v>1</v></c></row>`)
    expect(same([formula], context({ maxXmlAttributes: 3 })).whole).toBe(1)
    expect(same([formula], context({ maxXmlAttributes: 2 })).error).toMatchObject({ _tag: "LimitExceeded", limit: "maxXmlAttributes" })
    // and so do a shared formula's two
    const shared = sheet(`<row><c><f t="shared" si="0"/><v>1</v></c></row>`)
    expect(same([shared], context({ maxXmlAttributes: 2 })).whole).toBe(1)
    expect(same([shared], context({ maxXmlAttributes: 1 })).error).toMatchObject({ _tag: "LimitExceeded", limit: "maxXmlAttributes" })
    // an inline string's <t> is at depth 6
    const inline = sheet(`<row r="1"><c t="inlineStr"><is><t>x</t></is></c></row>`)
    expect(same([inline], context({ maxXmlDepth: 6 })).whole).toBe(1)
    expect(same([inline], context({ maxXmlDepth: 5 })).error).toMatchObject({ _tag: "LimitExceeded", limit: "maxXmlDepth" })
    // a text up to maxStringLength, and one past it
    expect(same([sheet(`<row r="1"><c t="str"><v>${"x".repeat(30)}</v></c></row>`)], context({ maxStringLength: 30 })).whole).toBe(1)
    expect(same([sheet(`<row r="1"><c t="str"><v>${"x".repeat(31)}</v></c></row>`)], context({ maxStringLength: 30 })).error)
      .toMatchObject({ _tag: "LimitExceeded", limit: "maxStringLength" })
    // a row numbered by its first cell, up to maxRows
    expect(same([sheet(`<row><c><v>1</v></c></row><row><c><v>2</v></c></row>`)], context({ maxRows: 2 })).whole).toBe(2)
    expect(same([sheet(`<row><c><v>1</v></c></row><row><c><v>2</v></c></row>`)], context({ maxRows: 1 })).error)
      .toMatchObject({ _tag: "LimitExceeded", limit: "maxRows" })
    expect(same([sheet(`<row><c r="A3"><v>1</v></c></row><row><c r="A2"><v>2</v></c></row>`)]).error).toMatchObject({ _tag: "MalformedFile" })
  })

  it("leaves a cell any of whose parts the rules would find too long", () => {
    // <sheetData> is 9 characters, the least maxStringLength the documents
    // here take; the cell's start tag fits it, but each of these doesn't
    const cases: ReadonlyArray<readonly [number, string]> = [
      // a tag of fixed length: `</abcdef:is>` is 10 characters with its '/'
      [9, `<abcdef:c><abcdef:is><abcdef:t>x</abcdef:t></abcdef:is></abcdef:c>`],
      // an attribute value of an element the rules don't read
      [20, `<c><f ref="${"A".repeat(25)}">A1</f><v>1</v></c>`],
      [20, `<c t="inlineStr"><is><t a="${"b".repeat(25)}">x</t></is></c>`],
      // text between the children
      [10, `<c>${" ".repeat(11)}<v>1</v></c>`],
      // an inline string's runs, together
      [10, `<c><is><t>123456</t><t>78901</t></is></c>`]
    ]
    for (const [max, cell] of cases) {
      // (rows after it, so that the cell isn't near the end of the piece, which it would leave to the rules anyway)
      const { error, whole } = same([`<sheetData><row>${cell}</row>${"<row/>".repeat(8)}</sheetData>`], context({ maxStringLength: max }))
      expect(error, cell).toMatchObject({ _tag: "LimitExceeded", limit: "maxStringLength" })
      expect(whole, cell).toBe(0)
    }
  })
})
