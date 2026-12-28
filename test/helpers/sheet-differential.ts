/**
 * The worksheet rows pass with its cell path (whole cells read in place)
 * against the same pass without it (every cell through the tokenizer's
 * events and the rules), fed the same pieces in lockstep: the rows, the
 * errors and the work counted after each piece must be the same. Used by
 * the cell path's tests and by `scripts/xml-differential.ts`.
 */
import fc from "fast-check"
import type { Cell } from "../../src/Cell.ts"
import { cellStyles, classify, type NumberFormat } from "../../src/internal/numFmt.ts"
import { type SheetContext, SheetRows } from "../../src/internal/xlsx/sheet.ts"
import { XmlTokenizer } from "../../src/internal/xml/tokenizer.ts"
import type { SpreadsheetError } from "../../src/SpreadsheetError.ts"
import * as SpreadsheetLimits from "../../src/SpreadsheetLimits.ts"
import type { Row } from "../../src/Workbook.ts"

type Limits = SpreadsheetLimits.Limits
const defaults = SpreadsheetLimits.defaults

/** A value as text that tells every value apart (`-0`, a Date's time, a string from a number). */
const valueText = (value: unknown): string =>
  typeof value === "number"
    ? (Object.is(value, -0) ? "n-0" : `n${value}`)
    : value instanceof Date
    ? `D${value.getTime()}`
    : `${typeof value}:${JSON.stringify(value)}`

/** A cell as text: every own field, in order. */
const cellText = (cell: Cell): string =>
  Object.keys(cell).map((key) => `${key}=${valueText((cell as unknown as Record<string, unknown>)[key])}`).join(",")

/** Rows as text, every field of every cell included. */
export const rowsText = (rows: ReadonlyArray<Row>): string =>
  rows.map((row) => `${Object.keys(row).join(",")}|${row.index}|${row.hidden}|${row.cells.map(cellText).join(";")}`).join("\n")

/** Every field of an error, as text, so that a different reason, offset or count shows. */
const errorText = (error: SpreadsheetError | undefined): string => (error === undefined ? "none" : JSON.stringify({ ...error, _tag: error._tag }))

/** One rows pass, its tokenizer and its work count. */
const side = (context: SheetContext, wholeCells: boolean, fastPaths: boolean) => {
  const rows = new SheetRows(context, wholeCells)
  let work = 0
  const tokenizer = new XmlTokenizer(rows, context.limits, context.part, {
    add: (unit, count) => {
      if (unit === "characters") work += count
    },
    turn: () => {}
  }, fastPaths)
  return { rows, tokenizer, work: () => work }
}

/**
 * Feeds `pieces` to a rows pass with the cell path and to one without
 * (with the tokenizer's fast paths, or, with `fastPaths` false, without
 * them on that side), piece by piece, then ends both. Returns undefined if
 * the rows, errors and work counts matched after each piece, else what
 * differed first. `reads` counts the cells the cell path read.
 */
export const differSheet = (
  pieces: Iterable<string>,
  context: SheetContext,
  fastPaths = true,
  reads?: { cells: number; whole: number }
): string | undefined => {
  const whole = side(context, true, true)
  const usual = side(context, false, fastPaths)
  let index = 0
  const check = (step: string, a: SpreadsheetError | undefined, b: SpreadsheetError | undefined): string | undefined => {
    const taken = whole.rows.take()
    if (reads !== undefined) {
      // progress: one row per iteration
      for (const row of taken) reads.cells += row.cells.length
    }
    const left = rowsText(taken)
    const right = rowsText(usual.rows.take())
    if (left !== right) return `${step}: rows differ: whole ${left.slice(0, 400)} usual ${right.slice(0, 400)}`
    if (errorText(a) !== errorText(b)) return `${step}: errors differ: whole ${errorText(a)} usual ${errorText(b)}`
    if (whole.work() !== usual.work()) return `${step}: work differs: whole ${whole.work()} usual ${usual.work()}`
    return undefined
  }
  const done = (found: string | undefined) => {
    if (reads !== undefined) reads.whole += whole.rows.cellsReadWhole
    return found
  }
  // progress: one piece per iteration
  for (const piece of pieces) {
    const a = whole.tokenizer.feed(piece)
    const b = usual.tokenizer.feed(piece)
    const found = check(`piece ${index++}`, a, b)
    if (found !== undefined || a !== undefined) return done(found)
  }
  return done(check("end", whole.tokenizer.end(), usual.tokenizer.end()))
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

// The pieces of the documents: cells of the cell path's shape, and near
// misses, so that each of its checks meets both sides. Each cell is
// either clean (the shape, with values its type takes) or noisy (odd
// attributes, children, values and text anywhere).
const pick = <T>(...values: Array<T>) => fc.constantFrom(...values)
const COLUMN = pick("A", "B", "C", "D", "Z", "AA", "XFD")
const PREFIX = fc.oneof({ weight: 8, arbitrary: fc.constant("") }, { weight: 2, arbitrary: pick("x:", "ab1:") }, { weight: 1, arbitrary: pick("y:", "1:", ":", "abcdefghijklmnop:") })

/** A clean cell's type and a value it takes. */
const TYPED_VALUE = fc.oneof(
  fc.tuple(pick(undefined, "n"), pick("0", "1", "7", "12", "3.5", "-1e5", "1E+2", "0.0", "-0", "44197", "44197.5", "2958466", "-1")),
  fc.tuple(fc.constant("s"), pick("0", "1", "2", "7", "8", "12")),
  fc.tuple(fc.constant("b"), pick("0", "1")),
  fc.tuple(fc.constant("e"), pick("#N/A", "#DIV/0!")),
  fc.tuple(fc.constant("d"), pick("2020-01-01", "2020-01-01T10:00:00Z")),
  fc.tuple(pick("str", "inlineStr"), pick("x", "_x0041_b", "", "a\r\nb", "a &amp; b", "p".repeat(40)))
)
const FORMULA = fc.oneof(
  { weight: 3, arbitrary: fc.constant("") },
  { weight: 1, arbitrary: pick("<f>A1</f>", "<f t=\"shared\" ref=\"A1:A9\" si=\"0\">A1+1</f>", "<f t=\"shared\" si=\"0\"/>", "<f>\"a\"&amp;B1</f>", "<f/>") }
)
const INLINE = pick("<is><t>x</t></is>", "<is><t xml:space=\"preserve\"> a </t></is>", "<is><t>a</t><t>b</t></is>", "<is><t/></is>", "<is></is>", "<is><t>&lt;_x0042_</t></is>")
/** A clean cell in row `row` (1-based), with prefix `p`. */
const cleanCell = (row: number, p: string): fc.Arbitrary<string> =>
  fc.tuple(fc.option(COLUMN, { freq: 6, nil: undefined }), fc.option(pick("0", "1", "2", "3", "4"), { freq: 3, nil: undefined }), TYPED_VALUE, FORMULA, fc.option(INLINE, { nil: undefined }), fc.nat(5))
    .map(([column, style, [type, value], formula, inline, shape]) => {
      const attributes = `${column === undefined ? "" : ` r="${column}${row}"`}${style === undefined ? "" : ` s="${style}"`}${type === undefined ? "" : ` t="${type}"`}`
      const prefixed = (xml: string) => xml.replace(/<(\/?)([a-z])/g, `<$1${p}$2`)
      if (shape === 0) return prefixed(`<c${attributes}/>`)
      const is = type === "inlineStr" && inline !== undefined ? inline : ""
      const v = is !== "" ? "" : shape === 1 ? "<v/>" : `<v>${value}</v>`
      return prefixed(`<c${attributes}>${shape === 2 ? v + formula : formula + v}${is}</c>`)
    })

const SPACE = fc.oneof({ weight: 6, arbitrary: fc.constant(" ") }, { weight: 1, arbitrary: pick("", "  ", "\t", "\n") })
const ODD_REF = pick("XFE1", "AAA1", "AAAA1", "a1", "$A$1", "A0", "A01", "A", "1", "", "A1234567", "A12345678", "A&#49;", "A1 ", "B99")
const STYLE = fc.oneof({ weight: 3, arbitrary: pick("0", "1", "2", "3", "4") }, { weight: 1, arbitrary: pick("", "x", "01", "123456789", "1234567890", "&#49;", "-1", " 1", "5") })
const TYPE = fc.oneof({ weight: 3, arbitrary: pick("s", "n", "b", "e", "d", "str", "inlineStr") }, { weight: 1, arbitrary: pick("x", "", "S", "s ", "inlineSt", "&#115;") })
const QUOTE = fc.oneof({ weight: 5, arbitrary: fc.constant("\"") }, { weight: 1, arbitrary: fc.constant("'") })
const attr = (name: string, value: fc.Arbitrary<string>) =>
  fc.tuple(SPACE, QUOTE, value, fc.oneof({ weight: 6, arbitrary: fc.constant("") }, { weight: 1, arbitrary: fc.constant(" ") })).map(([space, q, v, gap]) => `${space}${name}${gap}=${q}${v}${q}`)
const ODD_ATTRIBUTE = pick(
  " cm=\"1\"", " vm=\"1\"", " xmlns:x=\"urn:a\"", " r", " =\"1\"", " 1r=\"A1\"", "/", " a&b=\"1\"", " r=\"A1\"", " s=\"1\"", " t=\"s\"", "r=\"A1\"",
  " ph=\"1\"", " x14ac:dyDescent=\"0.25\"", " cm='1'", " cm=\"&amp;\"", " vm=\"x>y\"", " a:b:c=\"1\"", " ref=\"A1\"", " ss=\"1\"", " te=\"s\"", " cm=\"\"",
  " cm =\"1\"", " xmlns=\"urn:a\""
)
/** A noisy cell's attributes, in row `row`: `r` (mostly its own row's), `s` and `t`, in any order, and maybe one or two odd ones. */
const noisyAttributes = (row: number) =>
  fc.tuple(
    fc.option(attr("r", fc.oneof({ weight: 4, arbitrary: COLUMN.map((c) => `${c}${row}`) }, { weight: 1, arbitrary: ODD_REF })), { freq: 4, nil: undefined }),
    fc.option(attr("s", STYLE), { freq: 2, nil: undefined }),
    fc.option(attr("t", TYPE), { freq: 2, nil: undefined }),
    fc.option(fc.array(ODD_ATTRIBUTE, { minLength: 1, maxLength: 2 }).map((odd) => odd.join("")), { freq: 2, nil: undefined })
  ).chain((list) => {
    const present = list.filter((a): a is string => a !== undefined)
    return fc.shuffledSubarray(present, { minLength: present.length })
  }).map((list) => list.join(""))
const VALUE_TEXT = pick(
  "0", "1", "2", "3", "7", "12", "999999999", "1234567890", "3.5", "-1e5", "1E+2", "1e400", "-0", "0.0", ".5", "5.", "1e", "+1",
  " 7 ", "abc", "", "&amp;", "1&#13;", "1\r\n", "TRUE", "true", "false", "2020-01-01", "2020-01-01T10:00:00Z", "#N/A",
  "_x0041_", "\u00A01", "\uFF11", "0x1", "1_000"
)
const FORMULA_TEXT = pick("A1", "SUM(A1:B2)", "\"a\"&amp;\"b\"", "&bad;", "_x0041_B", "x\r\ny", "", "&lt;&gt;", "a>b", "B".repeat(30))
const FORMULA_ATTRIBUTES = fc.array(pick(
  " t=\"shared\"", " ref=\"A1:B2\"", " si=\"0\"", " ca=\"1\"", " t=\"array\"", " xml:space=\"preserve\"", " xmlns:a=\"urn:a\"",
  " t='shared'", " 1a=\"1\"", " a:b:c=\"1\"", " a=\"&amp;\"", " a=\"x>y\"", " a=\"<\"", " a = \"1\"", "  b=\"2\"", " c=\"\t\"", " dt2D=\"1\"",
  " xmlnsx=\"1\"", " a=\"1\"a=\"2\"", " ref=\"A1:XFD1048576,B2:C3\"", ` a="${"v".repeat(30)}"`
), { maxLength: 4 }).map((list) => list.join(""))
const INLINE_TEXT = pick("x", "", " a ", "&amp;", "_x0042_", "b\r\nc", "&bad;", "\u00E9", "x".repeat(12), "y".repeat(25))
const TEXT_GAP = fc.oneof(
  { weight: 12, arbitrary: fc.constant("") },
  { weight: 2, arbitrary: pick(" ", "\n  ", " ".repeat(12), `\n${" ".repeat(30)}`) },
  { weight: 1, arbitrary: pick("x", "&amp;", "&bad;", "<!-- c -->", "<![CDATA[1]]>", "<?p?>", "\r\n") }
)

/** A noisy cell's content, with prefix `p`: some `<v>`, `<f>`, `<is>` and other children, with text between them. */
const content = (p: string) => {
  const v = fc.oneof(
    { weight: 6, arbitrary: VALUE_TEXT.map((t) => `<${p}v>${t}</${p}v>`) },
    { weight: 1, arbitrary: pick(`<${p}v/>`, `<${p}v a="1">1</${p}v>`, `<${p}v >1</${p}v>`, `<${p}v>1</${p}v >`, `<${p}v>1<x/></${p}v>`, `<${p}v>1</v>`, `<${p}v>1`) }
  )
  const f = fc.oneof(
    { weight: 4, arbitrary: fc.tuple(FORMULA_ATTRIBUTES, FORMULA_TEXT).map(([a, t]) => `<${p}f${a}>${t}</${p}f>`) },
    { weight: 2, arbitrary: FORMULA_ATTRIBUTES.map((a) => `<${p}f${a}/>`) },
    { weight: 1, arbitrary: pick(`<${p}f>A1<g/></${p}f>`, `<${p}fx/>`, `<${p}f>A1</f>`) }
  )
  const t = fc.oneof(
    { weight: 4, arbitrary: INLINE_TEXT.map((x) => `<${p}t>${x}</${p}t>`) },
    { weight: 2, arbitrary: INLINE_TEXT.map((x) => `<${p}t xml:space="preserve">${x}</${p}t>`) },
    { weight: 1, arbitrary: pick(`<${p}t/>`, `<${p}r><${p}t>r</${p}t></${p}r>`, `<${p}rPh><${p}t>ph</${p}t></${p}rPh>`, `<${p}t a="1" a="2">d</${p}t>`, `<${p}t><b/></${p}t>`) }
  )
  const is = fc.tuple(fc.array(fc.tuple(TEXT_GAP, t), { maxLength: 3 }), TEXT_GAP).map(([ts, gap]) =>
    `<${p}is>${ts.map(([g, x]) => g + x).join("")}${gap}</${p}is>`
  )
  const other = pick(`<${p}extLst><x/></${p}extLst>`, "<x/>", `<${p}c/>`, `<${p}row/>`, "<is/>", `<${p}v></${p}v><${p}v>2</${p}v>`)
  const child = fc.oneof({ weight: 6, arbitrary: v }, { weight: 3, arbitrary: f }, { weight: 2, arbitrary: is }, { weight: 1, arbitrary: other })
  return fc.tuple(fc.array(fc.tuple(TEXT_GAP, child), { maxLength: 3 }), TEXT_GAP).map(([children, gap]) => children.map(([g, c]) => g + c).join("") + gap)
}

/** A noisy cell in row `row`, with prefix `p`. */
const noisyCell = (row: number, p: string): fc.Arbitrary<string> =>
  fc.tuple(noisyAttributes(row), SPACE, fc.boolean(), content(p), fc.oneof({ weight: 6, arbitrary: fc.constant(`</${p}c>`) }, { weight: 1, arbitrary: pick(`</${p}c >`, "</c>", "</x:c>") }))
    .map(([attributes, space, empty, inner, end]) => `<${p}c${attributes}${space.trim() === "" ? space : " "}${empty ? "/>" : `>${inner}${end}`}`)

/** A cell in row `row` (1-based). */
const cell = (row: number): fc.Arbitrary<string> =>
  PREFIX.chain((p) => fc.oneof({ weight: 3, arbitrary: cleanCell(row, p) }, { weight: 2, arbitrary: noisyCell(row, p) }))

const ROW_ATTRIBUTES = fc.oneof(
  { weight: 4, arbitrary: fc.constant("") },
  { weight: 2, arbitrary: pick(" spans=\"1:3\"", " hidden=\"1\"", " spans=\"1:3\" ht=\"15\"", " spans=\"1:3\" x14ac:dyDescent=\"0.25\"") },
  // LibreOffice's, on every row
  {
    weight: 2,
    arbitrary: pick(
      " customFormat=\"false\" ht=\"12.8\" hidden=\"false\" customHeight=\"false\" outlineLevel=\"0\" collapsed=\"false\"",
      " s=\"1\" customFormat=\"true\" ht=\"12.8\" hidden=\"true\" customHeight=\"false\" outlineLevel=\"0\" collapsed=\"false\""
    )
  },
  {
    weight: 1,
    arbitrary: pick(
      " r=\"x\"", " r=\"0\"", " r=\"007\"", " hidden=\"0\"", " hidden=\"TRUE\"", " hidden=\"\"", " hidden=\"t&#114;ue\"", " hidden=\"1\t\"",
      " ht='1'", " ht=\"1\" ht=\"2\"", " xmlns:x=\"urn:a\"", " a&b=\"1\"", " ht=\"&amp;\"", " a:b:c=\"1\"", " ht =\"1\"", "\tht=\"1\"",
      " a=\"1\" b=\"2\" c=\"3\" d=\"4\" e=\"5\" f=\"6\" g=\"7\""
    )
  }
)
/** A row numbered `index` (1-based), written with its `r` or without. */
const row = (index: number): fc.Arbitrary<string> =>
  fc.oneof(
    {
      weight: 8,
      arbitrary: fc.tuple(fc.option(fc.constant(` r="${index}"`), { freq: 6, nil: "" }), ROW_ATTRIBUTES, fc.nat(7), fc.array(fc.tuple(TEXT_GAP, cell(index)), { maxLength: 6 }))
        .map(([r, a, order, cells]) => `<row${order === 0 ? a + r : r + a}>${cells.map(([g, c]) => g + c).join("")}</row>`)
    },
    { weight: 1, arbitrary: ROW_ATTRIBUTES.map((a) => `<row r="${index}"${a}/>`) },
    { weight: 1, arbitrary: pick("<c r=\"A1\"><v>1</v></c>", `<x:row r="${index}"><x:c><x:v>1</x:v></x:c></x:row>`, "<row><row/></row>", " ") }
  )

/** A small change to a document: a character deleted, inserted or replaced. */
const MUTATION = fc.tuple(fc.nat(), fc.constantFrom("delete", "insert", "replace"), fc.constantFrom("<", ">", "/", "\"", "'", "=", " ", "c", "v", "&", ";", "\n", "1", "A"))
const mutate = (doc: string, mutations: ReadonlyArray<readonly [number, string, string]>): string => {
  let out = doc
  // progress: one mutation per iteration
  for (const [at, kind, c] of mutations) {
    const p = out.length === 0 ? 0 : at % out.length
    out = kind === "delete" ? out.slice(0, p) + out.slice(p + 1) : kind === "insert" ? out.slice(0, p) + c + out.slice(p) : out.slice(0, p) + c + out.slice(p + 1)
  }
  return out
}

/** Random worksheets of cells near and on the cell path's shape, with up to 2 random mutations. */
export const SHEET_DOCUMENT: fc.Arbitrary<string> = fc.tuple(
  fc.integer({ min: 0, max: 6 }).chain((count) => fc.tuple(...Array.from({ length: count }, (_, k) => row(k + 1)))),
  fc.oneof({ weight: 3, arbitrary: fc.constant([]) }, { weight: 2, arbitrary: fc.array(MUTATION, { minLength: 1, maxLength: 2 }) }),
  fc.boolean()
)
  .map(([rows, mutations, wrapped]) =>
    mutate(wrapped ? `<worksheet><sheetData>${rows.join("")}</sheetData></worksheet>` : `<sheetData>${rows.join("")}</sheetData>`, mutations)
  )

/** Cut positions for `splitAt`. */
export const CUTS: fc.Arbitrary<Array<number>> = fc.array(fc.nat(3000), { maxLength: 8 })

/** The default limits, or small ones that the documents reach. */
export const SHEET_LIMITS: fc.Arbitrary<Limits> = fc.oneof(
  { weight: 2, arbitrary: fc.constant(defaults) },
  { weight: 1, arbitrary: fc.record({
    maxStringLength: fc.oneof(fc.integer({ min: 0, max: 40 }), fc.constant(2000)),
    maxXmlAttributes: fc.oneof(fc.integer({ min: 0, max: 4 }), fc.constant(512)),
    maxXmlDepth: fc.oneof(fc.integer({ min: 1, max: 6 }), fc.constant(128)),
    maxColumns: fc.oneof(fc.integer({ min: 1, max: 30 }), fc.constant(16_384)),
    maxRows: fc.oneof(fc.integer({ min: 1, max: 12 }), fc.constant(1_048_576)),
    maxCellsPerSheet: fc.oneof(fc.integer({ min: 0, max: 20 }), fc.constant(defaults.maxCellsPerSheet))
  }).map((small) => ({ ...defaults, ...small })) }
)

const FORMATS = new Map<number, NumberFormat>([[164, classify("0.00")], [165, classify("yyyy-mm-dd")]])
/**
 * Styles 0 to 4: General, a date, a time, a custom number format and a
 * custom date format; or the same with a date first, so that style 0 and
 * no style differ.
 */
const STYLES = [cellStyles([0, 14, 21, 164, 165], 5, FORMATS), cellStyles([14, 0, 21, 164, 165], 5, FORMATS)]

/** A worksheet's context: some shared strings or none (strings 0 to `count` - 1), styles above, either date system, the limits. */
export const SHEET_CONTEXT: fc.Arbitrary<SheetContext> = fc.tuple(fc.option(fc.integer({ min: 0, max: 8 }), { nil: undefined }), fc.nat(1), fc.boolean(), SHEET_LIMITS)
  .map(([count, styles, date1904, limits]) => ({
    part: "xl/worksheets/sheet1.xml",
    strings: count === undefined ? undefined : Array.from({ length: count }, (_, k) => `string ${k}`),
    styles: STYLES[styles]!,
    date1904,
    limits
  }))
