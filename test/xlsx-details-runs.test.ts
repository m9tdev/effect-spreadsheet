/**
 * The layout pass passes over runs of rows and cells by a pattern
 * (`RUNS` in src/internal/xlsx/details.ts). These tests read sheet parts
 * both ways and expect the same result: with the runs (the default
 * limits), and without them (`maxStringLength` one under `RUN_WINDOW`,
 * which turns them off and changes nothing else for parts whose strings
 * and tags are all shorter than that). A pattern that takes something the
 * tokenizer rejects, or a rule that the layout pass runs on a row or a cell
 * (a forbidden nesting, a rule of its own), shows up as a difference.
 * The runs are tried only past the first 128 Ki characters of a part, so
 * the generated parts start with a few long attribute values (`PAD`), and
 * the cuts and mutations are in what follows.
 */
import { Effect, Stream } from "effect"
import fc from "fast-check"
import { describe, expect, it } from "vitest"
import { sheetDetails } from "../src/internal/xlsx/details.ts"
import { RUN_WINDOW } from "../src/internal/xml/tokenizer.ts"
import * as SpreadsheetLimits from "../src/SpreadsheetLimits.ts"
import { counters, metered } from "./helpers/meter.ts"

const PART = "xl/worksheets/sheet1.xml"
const enc = new TextEncoder()

/** A sheetDetails result as plain data: the layout, or the error's fields. */
const outcome = async (pieces: ReadonlyArray<Uint8Array>, limits: SpreadsheetLimits.Limits): Promise<unknown> => {
  const result = await Effect.runPromise(Effect.result(sheetDetails(Stream.fromIterable(pieces), PART, limits)))
  if (result._tag === "Success") return { ok: result.success }
  const { _tag, ...fields } = result.failure as unknown as Record<string, unknown>
  return { error: _tag, ...fields }
}

/** The limits without the runs: the same, but for `maxStringLength`. */
const withoutRuns = (limits: SpreadsheetLimits.Limits): SpreadsheetLimits.Limits => ({
  ...limits,
  maxStringLength: RUN_WINDOW - 1
})

/** Reads `bytes` cut at `cuts` (past `from`) both ways; returns the two outcomes. */
const bothWays = async (bytes: Uint8Array, cuts: ReadonlyArray<number>, limits = SpreadsheetLimits.defaults, from = 0) => {
  const at = [...new Set(cuts.map((c) => from + (c % (bytes.length - from + 1))))].sort((a, b) => a - b)
  const pieces = [0, ...at].map((from, k) => bytes.subarray(from, at[k] ?? bytes.length))
  return { runs: await outcome(pieces, limits), plain: await outcome(pieces, withoutRuns(limits)) }
}

const value = fc.constantFrom("1", "A1", "0.25", "", "x y", "1:16", "'", ">", "/", "é", "\u{1F600}", "a\tb")
const text = fc.constantFrom("1", "", "x y", " ", "a > b", "]]>", "é", "line\nend", "\r\n", "SUM(A1:A3)")
const space = fc.constantFrom("", "", " ", "\n", "\r\n  ", "\t")
/** Some of `names`, in order, as attributes. */
const attributes = (names: ReadonlyArray<string>) =>
  fc.tuple(...names.map((name) => fc.option(value.map((v) => ` ${name}="${v}"`), { nil: "" }))).map((a) => a.join(""))

const formula = fc.oneof(
  fc.constant(""),
  attributes(["t", "ref", "ca", "si"]).map((a) => `<f${a}/>`),
  fc.tuple(attributes(["t", "ref", "ca", "si"]), text).map(([a, t]) => `<f${a}>${t}</f>`)
)
const content = fc.oneof(
  fc.constant(""),
  text.map((t) => `<v>${t}</v>`),
  fc.tuple(fc.boolean(), text).map(([preserve, t]) => `<is><t${preserve ? ` xml:space="preserve"` : ""}>${t}</t></is>`)
)
/** A cell of the shapes the cell pattern takes. */
const usualCell = fc.oneof(
  attributes(["r", "s", "t", "cm", "vm", "ph"]).map((a) => `<c${a}/>`),
  fc.tuple(attributes(["r", "s", "t", "cm", "vm", "ph"]), formula, content).map(([a, f, v]) => `<c${a}>${f}${v}</c>`)
)

/**
 * Content that a run may not hold, or that the patterns don't take: each
 * is read by the tokenizer and the rules as usual, and must come out the
 * same. Some are errors (forbidden nestings, duplicates, bad references).
 */
const ODD = [
  `<row/>`,
  `<row r="1" spans="1:2" s="1" customFormat="1" ht="15" hidden="1" customHeight="1" outlineLevel="1" collapsed="1" ` +
  `thickTop="1" thickBot="1" ph="1" x14ac:dyDescent="0.25"><c r="A1" s="1" t="s" cm="1" vm="1" ph="1"><v>0</v></c></row>`,
  `<row r="9"><row r="10"/></row>`,
  `<sheetData/>`,
  `<c r="A1" r="B1"/>`,
  `<c r='A1'/>`,
  `<c r="A&amp;1"/>`,
  `<c r="&bogus;"/>`,
  `<c><v>&lt;</v></c>`,
  `<c><v>&#0;</v></c>`,
  `<!-- <row/> -->`,
  `<![CDATA[</row>]]>`,
  `<?pi x?>`,
  `<x:row r="1"/>`,
  `<x:c r="A1"/>`,
  `<c r="A1"></c >`,
  `<c  r="A1"/>`,
  `<c r="A1" extra="1"/>`,
  `<c s="1" r="A1"/>`,
  `<c><v>1</v><v>2</v></c>`,
  `<c><is><t>a</t><t>b</t></is></c>`,
  `<extLst><row r="1"/></extLst>`,
  `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">` +
  `<mc:Choice Requires="zz"><row r="7"/></mc:Choice><mc:Fallback><row r="8"><c/></row></mc:Fallback></mc:AlternateContent>`,
  `<mergeCell ref="C3:D4"/>`,
  `<mergeCell ref="bad"/>`,
  `<cols><col min="1" max="2" hidden="1"/></cols>`,
  `<a><a><a><a><a/></a></a></a></a>`,
  `</c>`,
  `</row>`,
  `<c>`,
  `stray text`,
  `&amp;`,
  `&`,
  `< c/>`,
  `<1/>`,
  `<c r=A1/>`
]
const odd = fc.constantFrom(...ODD)
/** Valid in a row, but not taken by the cell pattern. */
const UNTAKEN = [
  `<!-- <row/> -->`,
  `<![CDATA[</row>]]>`,
  `<?pi x?>`,
  `<x:c r="A1"/>`,
  `<c r='A1'/>`,
  `<c r="A&amp;1"/>`,
  `<c  r="A1"/>`,
  `<c r="A1" extra="1"/>`,
  `<c s="1" r="A1"/>`,
  `<c><v>1</v><v>2</v></c>`,
  `<c r="A1"></c >`,
  `<extLst><row r="1"/></extLst>`,
  `<mergeCell ref="C3:D4"/>`
]
const cell = fc.oneof({ weight: 6, arbitrary: usualCell }, { weight: 1, arbitrary: odd })
const usualRow = fc.tuple(
  attributes([
    "r", "spans", "s", "customFormat", "ht", "hidden", "customHeight", "outlineLevel", "collapsed", "thickTop",
    "thickBot", "ph", "x14ac:dyDescent"
  ]),
  fc.array(fc.tuple(space, cell), { maxLength: 20 }),
  space
).map(([a, cells, s]) => (cells.length === 0 && s === "" ? `<row${a}/>` : `<row${a}>${cells.map((c) => c.join("")).join("")}${s}</row>`))
const row = fc.oneof({ weight: 6, arbitrary: usualRow }, { weight: 1, arbitrary: odd })
/** Past the characters a part is read tag by tag before the runs are tried, in values each shorter than `RUN_WINDOW`. */
const PAD = Array.from({ length: 3 }, () => `<pad a="${"a".repeat(12_000)}" b="${"b".repeat(12_000)}" c="${"c".repeat(12_000)}" d="${"d".repeat(12_000)}"/>`).join("")
const HEAD = enc.encode(`<worksheet xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac">${PAD}`)
/** A worksheet part after `HEAD`: layout around the sheet data, rows of the usual shapes with odd content among them. */
const sheet = fc.tuple(fc.array(fc.tuple(space, row), { maxLength: 30 }), space).map(([rows, s]) =>
  `<dimension ref="A1:C3"/><cols><col min="2" max="3" hidden="1"/></cols>` +
  `<sheetData>${rows.map((r) => r.join("")).join("")}${s}</sheetData>` +
  `<mergeCells><mergeCell ref="A1:B2"/></mergeCells></worksheet>`
)
const padded = (tail: Uint8Array): Uint8Array => {
  const out = new Uint8Array(HEAD.length + tail.length)
  out.set(HEAD)
  out.set(tail, HEAD.length)
  return out
}

/** Limits around the bounds the runs rely on. */
const LIMITS: ReadonlyArray<SpreadsheetLimits.Limits> = [
  SpreadsheetLimits.defaults,
  // the depth limit at and around the runs' depth (the rows are at depth 3)
  ...[4, 5, 6, 7, 8].map((maxXmlDepth) => ({ ...SpreadsheetLimits.defaults, maxXmlDepth })),
  // at the most attributes a tag of the runs has, and under it (runs off)
  ...[13, 12, 6].map((maxXmlAttributes) => ({ ...SpreadsheetLimits.defaults, maxXmlAttributes })),
  { ...SpreadsheetLimits.defaults, maxStringLength: RUN_WINDOW }
]

describe("xlsx sheetDetails: runs passed over by a pattern", () => {
  it("give the same layout or error as reading every element, however the part is cut", async () => {
    await fc.assert(
      fc.asyncProperty(sheet, fc.array(fc.nat(), { maxLength: 6 }), fc.constantFrom(...LIMITS), async (xml, cuts, limits) => {
        const { runs, plain } = await bothWays(padded(enc.encode(xml)), cuts, limits, HEAD.length)
        expect(runs).toEqual(plain)
      }),
      { numRuns: 300, seed: 1 }
    )
  })

  it("give the same result on cut, flipped and spliced parts", async () => {
    const mutated = fc.tuple(sheet, fc.nat(), fc.nat(), fc.nat(), fc.constantFrom("cut", "flip", "drop", "copy")).map(
      ([xml, a, b, c, how]) => {
        const bytes = enc.encode(xml)
        const at = a % bytes.length
        if (how === "cut") return bytes.subarray(0, at)
        if (how === "flip") {
          const copy = bytes.slice()
          copy[at] = copy[at]! ^ (1 << (b % 8))
          return copy
        }
        const to = Math.min(bytes.length, at + 1 + (b % 200))
        if (how === "drop") return new Uint8Array([...bytes.subarray(0, at), ...bytes.subarray(to)])
        const into = c % bytes.length
        return new Uint8Array([...bytes.subarray(0, into), ...bytes.subarray(at, to), ...bytes.subarray(into)])
      }
    )
    await fc.assert(
      fc.asyncProperty(mutated, fc.array(fc.nat(), { maxLength: 4 }), async (bytes, cuts) => {
        const { runs, plain } = await bothWays(padded(bytes), cuts, SpreadsheetLimits.defaults, HEAD.length)
        expect(runs).toEqual(plain)
      }),
      { numRuns: 400, seed: 2 }
    )
  })

  it("give the same result on parts many windows long, and pass over most of them", async () => {
    // rows of 1 to 40 cells (more than the rows pattern takes), with
    // content the patterns don't take now and then (all of it valid, so
    // the whole part is read), so that runs end at windows, pieces and misses
    const rows: Array<string> = []
    // progress: r increases up to 3000
    for (let r = 1; r <= 3000; r++) {
      const cells = Array.from({ length: 1 + ((r * 7) % 40) }, (_, c) =>
        r % 13 === c % 13 ? UNTAKEN[(r + c) % UNTAKEN.length] : `<c r="${c}:${r}" s="${c % 3}"${c % 5 === 0 ? ` t="s"` : ""}><v>${r * c}</v></c>`)
      rows.push(`<row r="${r}"${r % 10 === 0 ? ` hidden="1"` : ""}>${cells.join(r % 3 === 0 ? "\n  " : "")}</row>`)
    }
    const xml = `<worksheet><dimension ref="A1:AN3000"/><sheetData>${rows.join("\n")}</sheetData>` +
      `<mergeCells><mergeCell ref="A1:B2"/></mergeCells></worksheet>`
    const bytes = enc.encode(xml)
    expect(bytes.length).toBeGreaterThan(40 * RUN_WINDOW)
    for (const cuts of [[], [65_536, 131_072, 196_608], Array.from({ length: 50 }, (_, k) => k * 7919 + 13)]) {
      const { runs, plain } = await bothWays(bytes, cuts)
      expect(plain).toHaveProperty("ok")
      expect(runs).toEqual(plain)
    }
    // and the runs are passed over: fewer characters tokenized than without them
    const work = async (limits: SpreadsheetLimits.Limits) => {
      const meter = counters("characters")
      await Effect.runPromise(metered(meter, sheetDetails(Stream.make(bytes), PART, limits)))
      return meter.characters.total()
    }
    const runs = await work(SpreadsheetLimits.defaults)
    const plain = await work(withoutRuns(SpreadsheetLimits.defaults))
    expect(runs).toBeGreaterThanOrEqual(bytes.length)
    expect(runs).toBeLessThan(0.75 * plain)
  })

  it("pass over a part handed over as one piece far longer than one match may be", async () => {
    // V8's regexp engine throws (stack) on one match of these patterns past
    // about 20 million characters: the match is tried on a window of the piece
    const rows = "<row/>".repeat(7_000_000)
    const bytes = enc.encode(
      `<worksheet><sheetData>${rows}</sheetData><mergeCells><mergeCell ref="A1:B2"/></mergeCells></worksheet>`
    )
    const meter = counters("characters")
    const details = await Effect.runPromise(metered(meter, sheetDetails(Stream.make(bytes), PART, SpreadsheetLimits.defaults)))
    expect(details.merges).toHaveLength(1)
    // each character of the rows examined once
    expect(meter.characters.total()).toBeLessThan(1.1 * bytes.length)
  }, 60_000)
})
