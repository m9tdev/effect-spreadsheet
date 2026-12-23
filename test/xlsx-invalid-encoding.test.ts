/**
 * A worksheet part with invalid UTF-8 after good rows: every row complete
 * before the first invalid byte comes out, then the read fails with
 * `MalformedFile` at that byte, however the part's bytes are split into
 * pieces (stored or deflated in the zip, or cut by hand). An XML error
 * before the invalid byte is earlier in the part, so it wins.
 */
import { Effect, Exit, Stream } from "effect"
import { describe, expect, it } from "vitest"
import { NO_STYLES } from "../src/internal/numFmt.ts"
import { sheetRows } from "../src/internal/xlsx/sheet.ts"
import * as SpreadsheetLimits from "../src/SpreadsheetLimits.ts"
import * as Workbook from "../src/Workbook.ts"
import type { Row } from "../src/Workbook.ts"
import * as Xlsx from "../src/xlsx/index.ts"
import { failureOf, splitAt } from "./helpers/run.ts"
import { sheetXml } from "./helpers/xlsx.ts"
import { buildZip, concat } from "./helpers/zip.ts"

const NS = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"`
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
const PART = "xl/worksheets/sheet1.xml"
const enc = (s: string) => new TextEncoder().encode(s)

/** Rows 1..count, one number cell each (about 45 bytes a row). */
const numberRows = (count: number) =>
  Array.from({ length: count }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${i}</v></c></row>`).join("")

/** The start of a worksheet part, up to and with `data` inside <sheetData>. */
const sheetStart = (data: string) => {
  const whole = sheetXml(data)
  return enc(whole.slice(0, whole.indexOf("</sheetData>")))
}

/** An XLSX whose one sheet has exactly `sheet` as its bytes, stored or deflated. */
const book = (sheet: Uint8Array, method: "store" | "deflate") =>
  buildZip([
    {
      name: "_rels/.rels",
      data: enc(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`)
    },
    { name: "xl/workbook.xml", data: enc(`<workbook ${NS} xmlns:r="${R}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`) },
    {
      name: "xl/_rels/workbook.xml.rels",
      data: enc(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`)
    },
    { name: PART, data: sheet, method }
  ])

/** The rows a read emits, and how it ended. */
const readRows = async (file: Uint8Array) => {
  const wb = await Effect.runPromise(Xlsx.read(file))
  const rows: Array<Row> = []
  const exit = await Effect.runPromise(Effect.exit(Stream.runForEach(Workbook.rows(wb, 0), (row) => Effect.sync(() => void rows.push(row)))))
  return { rows, error: failureOf(exit), ok: Exit.isSuccess(exit) }
}

/** The rows the sheet decoder emits from `pieces`, and how it ended. */
const decodeRows = async (pieces: ReadonlyArray<Uint8Array>) => {
  const context = { part: PART, strings: undefined, styles: NO_STYLES, date1904: false, limits: SpreadsheetLimits.defaults }
  const rows: Array<Row> = []
  const exit = await Effect.runPromise(
    Effect.exit(Stream.runForEach(sheetRows(Stream.fromIterable(pieces), context), (row) => Effect.sync(() => void rows.push(row))))
  )
  return { rows, error: failureOf(exit) }
}

const encodingError = (offset: number) => ({ _tag: "MalformedFile", format: "xml", reason: "invalid text encoding", part: PART, offset })

/** `bytes` cut into pieces of `size` bytes. */
const pieces = (bytes: Uint8Array, size: number) => {
  const cuts: Array<number> = []
  for (let at = size; at < bytes.length; at += size) cuts.push(at)
  return splitAt(bytes, cuts)
}

describe("xlsx: invalid UTF-8 after good rows", () => {
  // 1000 rows (about 45 KB, in one stored piece), then an invalid byte, then the rest of the part
  const good = sheetStart(numberRows(1000))
  const sheet = concat([good, new Uint8Array([0xFF]), enc("</sheetData></worksheet>")])

  it("a stored and a deflated part both emit every row before the invalid byte, then fail at its offset", async () => {
    for (const method of ["store", "deflate"] as const) {
      const { error, rows } = await readRows(await book(sheet, method))
      expect(rows.length, method).toBe(1000)
      expect(rows.at(-1)?.index, method).toBe(999)
      expect(error, method).toMatchObject(encodingError(good.length))
    }
  })

  it("the same rows and the same error however the part's bytes are split into pieces", async () => {
    const splits = [[sheet], pieces(sheet, 1), pieces(sheet, 7), pieces(sheet, 4096), splitAt(sheet, [good.length]), splitAt(sheet, [good.length + 1])]
    for (const split of splits) {
      const { error, rows } = await decodeRows(split)
      expect(rows.length, `${split.length} pieces`).toBe(1000)
      expect(error, `${split.length} pieces`).toMatchObject(encodingError(good.length))
    }
  })

  it("a multibyte character right before the invalid byte: the rows before it, however the bytes around it are split", async () => {
    const start = sheetStart(`<row r="1"><c r="A1" t="inlineStr"><is><t>a😀</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>b😀`)
    const part = concat([start, new Uint8Array([0xFF]), enc("</t></is></c></row></sheetData></worksheet>")])
    // every two cuts in the last 12 bytes before the invalid byte and the first after it
    for (let c1 = start.length - 12; c1 <= start.length + 1; c1++) {
      for (let c2 = c1; c2 <= start.length + 1; c2++) {
        const { error, rows } = await decodeRows(splitAt(part, [c1, c2]))
        expect(rows.map((row) => row.cells.map((cell) => ("value" in cell ? cell.value : undefined))), `${c1}/${c2}`).toEqual([["a😀"]])
        expect(error, `${c1}/${c2}`).toMatchObject(encodingError(start.length))
      }
    }
  })

  it("a character cut short at the end of the part: the rows before it, then the error at its first byte", async () => {
    const start = sheetStart(numberRows(1000) + `<row r="1001"><c r="A1001" t="inlineStr"><is><t>€`)
    const part = concat([start, new Uint8Array([0xE2, 0x82])])
    for (const method of ["store", "deflate"] as const) {
      const { error, rows } = await readRows(await book(part, method))
      expect(rows.length, method).toBe(1000)
      expect(error, method).toMatchObject(encodingError(start.length))
    }
  })

  it("an XML error before the invalid byte, from the tokenizer or the sheet's handler, is the error", async () => {
    const tokenizerError = sheetStart(numberRows(10) + `<row r="11"></x>`)
    const handlerError = sheetStart(numberRows(10) + `<row r="11"><c r="A11"><v>abc</v></c></row>`)
    const cases: Array<[Uint8Array, string]> = [
      [tokenizerError, "end tag </x> does not match <row>"],
      [handlerError, `bad number "abc"`]
    ]
    for (const [start, reason] of cases) {
      const part = concat([start, new Uint8Array([0xFF]), enc("</sheetData></worksheet>")])
      for (const method of ["store", "deflate"] as const) {
        const { error, rows } = await readRows(await book(part, method))
        expect(rows.length, method).toBe(10)
        expect(error, method).toMatchObject({ _tag: "MalformedFile", reason, part: PART })
      }
    }
  })
})
