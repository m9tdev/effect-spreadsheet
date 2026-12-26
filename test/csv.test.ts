import { readFileSync } from "node:fs"
import { assert, describe, expect, it } from "@effect/vitest"
import { Effect, Stream } from "effect"
import * as Cell from "../src/Cell.ts"
import * as Csv from "../src/csv/index.ts"
import * as Spreadsheet from "../src/Spreadsheet.ts"
import * as SpreadsheetLimits from "../src/SpreadsheetLimits.ts"
import * as Workbook from "../src/Workbook.ts"
import { chunksOf, csvAoa, csvExit, csvRows, csvUntilError, enc, failureOf, toAoa } from "./helpers/run.ts"
import { infer } from "../src/internal/csv/parser.ts"
import { countYields } from "./helpers/yields.ts"
import fc from "fast-check"

describe("csv: structure", () => {
  it("empty input gives no rows", async () => {
    assert.deepStrictEqual(await csvAoa(""), [])
  })

  it("only a BOM gives no rows (UTF-8, UTF-16LE, UTF-16BE)", async () => {
    assert.deepStrictEqual(await csvAoa(new Uint8Array([0xEF, 0xBB, 0xBF])), [])
    assert.deepStrictEqual(await csvAoa(new Uint8Array([0xFF, 0xFE])), [])
    assert.deepStrictEqual(await csvAoa(new Uint8Array([0xFE, 0xFF])), [])
  })

  it("basic rows, trailing line break does not add a row", async () => {
    assert.deepStrictEqual(await csvAoa("a,b,c\n1,2,3\n"), [["a", "b", "c"], ["1", "2", "3"]])
    assert.deepStrictEqual(await csvAoa("a,b,c\n1,2,3"), [["a", "b", "c"], ["1", "2", "3"]])
  })

  it("LF, CRLF and CR line breaks", async () => {
    const expected = [["a", "b"], ["c", "d"], ["e", "f"]]
    assert.deepStrictEqual(await csvAoa("a,b\nc,d\ne,f"), expected)
    assert.deepStrictEqual(await csvAoa("a,b\r\nc,d\r\ne,f\r\n"), expected)
    assert.deepStrictEqual(await csvAoa("a,b\rc,d\re,f\r"), expected)
    assert.deepStrictEqual(await csvAoa("a,b\r\nc,d\re,f\n"), expected)
  })

  it("blank lines are rows without cells; indexes count every record", async () => {
    const rows = await Effect.runPromise(csvRows("a\n\n\nb\n"))
    assert.deepStrictEqual(rows.map((r) => [r.index, r.cells.length]), [[0, 1], [1, 0], [2, 0], [3, 1]])
    assert.isTrue(rows.every((r) => r.hidden === false))
  })

  it("ragged rows and empty fields (sparse cells keep their column)", async () => {
    const rows = await Effect.runPromise(csvRows("a,,c\n,x\n1,2,3,4,5\n,,\n"))
    assert.deepStrictEqual(rows.map((r) => r.cells.map((c) => [c.column, Cell.value(c)])), [
      [[0, "a"], [2, "c"]],
      [[1, "x"]],
      [[0, "1"], [1, "2"], [2, "3"], [3, "4"], [4, "5"]],
      []
    ])
  })

  it("RFC 4180 quoting: escaped quotes, delimiters and line breaks inside quotes", async () => {
    assert.deepStrictEqual(await csvAoa('"a,b","c""d","e\nf","g\r\nh",""\n"x"'), [
      ["a,b", 'c"d', "e\nf", "g\r\nh"],
      ["x"]
    ])
    assert.deepStrictEqual(await csvAoa('""""'), [['"']])
  })

  it("quote inside an unquoted field is literal", async () => {
    assert.deepStrictEqual(await csvAoa('ab"c,d"\n'), [['ab"c', 'd"']])
  })

  it("text after a closing quote is appended (lenient) or rejected (strict)", async () => {
    assert.deepStrictEqual(await csvAoa('"ab"c,d'), [["abc", "d"]])
    const exit = await csvExit('"ab"c,d', { strict: true })
    const error = failureOf(exit)
    assert.strictEqual(error?._tag, "MalformedFile")
    if (error?._tag === "MalformedFile") assert.strictEqual(error.offset, 4)
  })

  it("unterminated quote at EOF keeps the rest (lenient) or fails (strict)", async () => {
    assert.deepStrictEqual(await csvAoa('a,"b\nc,d'), [["a", "b\nc,d"]])
    const error = failureOf(await csvExit('a,"b\nc,d', { strict: true }))
    assert.strictEqual(error?._tag, "MalformedFile")
    if (error?._tag === "MalformedFile") assert.match(error.reason, /unterminated/)
    // a properly closed quote at EOF is fine in strict mode
    assert.deepStrictEqual(await csvAoa('a,"b"', { strict: true }), [["a", "b"]])
    // so is a delimiter or a line break right after the closing quote
    assert.deepStrictEqual(await csvAoa('"a",b\n', { strict: true }), [["a", "b"]])
    assert.deepStrictEqual(await csvAoa('"a"\r\n"b";"c"\n', { strict: true, delimiter: ";" }), [["a"], ["b", "c"]])
  })

  it("whitespace is kept", async () => {
    assert.deepStrictEqual(await csvAoa(" a , b \n"), [[" a ", " b "]])
  })
})

describe("csv: delimiters", () => {
  it("explicit delimiter", async () => {
    assert.deepStrictEqual(await csvAoa("a;b,c\n", { delimiter: ";" }), [["a", "b,c"]])
  })

  it("sniffs , ; tab |", async () => {
    assert.deepStrictEqual(await csvAoa("a;b;c\n1;2;3\n"), [["a", "b", "c"], ["1", "2", "3"]])
    assert.deepStrictEqual(await csvAoa("a\tb\n1\t2\n"), [["a", "b"], ["1", "2"]])
    assert.deepStrictEqual(await csvAoa("a|b\n1|2\n"), [["a", "b"], ["1", "2"]])
    assert.deepStrictEqual(await csvAoa("a,b\n1,2\n"), [["a", "b"], ["1", "2"]])
  })

  it("sniffing prefers a delimiter with a consistent count per line", async () => {
    // commas inside values (European decimals) but 2 semicolons on every line
    assert.deepStrictEqual(await csvAoa("x;y;z\n1,5;2,25,1;3\n4;5;6\n"), [["x", "y", "z"], ["1,5", "2,25,1", "3"], ["4", "5", "6"]])
  })

  it("sniffing ignores delimiters inside quotes", async () => {
    assert.deepStrictEqual(await csvAoa('"a;b;c";"d"\n"e;f";"g"\n'), [["a;b;c", "d"], ["e;f", "g"]])
  })

  it("sniffing skips quoted delimiters (only `;` is outside quotes here)", async () => {
    assert.deepStrictEqual(await csvAoa('"a,b,c";d\n"e,f,g";h\n'), [["a,b,c", "d"], ["e,f,g", "h"]])
  })

  it("sniffing: a literal quote inside an unquoted field doesn't hide lines", async () => {
    // `5"` and `6"` are inch marks; read with `;` every line has exactly two `;`
    const text = 'a;b;c,d\n5" f;e;g\nh;i;j,k\nl;6" m;n,o\n'
    assert.deepStrictEqual(await csvAoa(text), await csvAoa(text, { delimiter: ";" }))
    assert.deepStrictEqual((await csvAoa(text))[1], ['5" f', "e", "g"])
  })

  it("sniffing: a quote after a closing quote is literal", async () => {
    // `"x"y"z` is the field `xy"z`: its third quote doesn't open a quoted part
    const text = '"x"y"z;1;2,3\na;b;c,d\ne;f;g"h,i\nj;k;l,m\n'
    assert.deepStrictEqual(await csvAoa(text), await csvAoa(text, { delimiter: ";" }))
    assert.deepStrictEqual((await csvAoa(text))[0], ['xy"z', "1", "2,3"])
  })

  it("sniffing: an empty quoted field `\"\"` is closed, so a later quote in it is literal", async () => {
    const text = '"" 5" x;a;b,c\nd;e;f,g\nh;i" j;k,l\nm;n;o,p\n'
    assert.deepStrictEqual(await csvAoa(text), await csvAoa(text, { delimiter: ";" }))
    assert.deepStrictEqual((await csvAoa(text))[0], [' 5" x', "a", "b,c"])
  })

  it("sniffing: a quote right after any candidate opens a quoted field", async () => {
    for (const d of [",", "\t", ";", "|"]) {
      const o = d === "," ? ";" : ","
      // read with `d`, every line has two `d` and one `o` outside quotes; the
      // first line's quoted field hides a third `d`, and `5"` and `6"` are
      // literal quotes
      const text = `a${d}"p${d}q"${d}b${o}c\n5" f${d}e${d}g${o}h\ni${d}j${d}k${o}l\nm${d}6" n${d}o${o}p\n`
      const rows = await csvAoa(text)
      assert.deepStrictEqual([d, rows], [d, await csvAoa(text, { delimiter: d })])
      assert.deepStrictEqual([d, rows[0]], [d, ["a", `p${d}q`, `b${o}c`]])
    }
  })

  it("sniffing ignores a line cut off at the end of the 16 Ki sample", async () => {
    // 297-char lines with 1 `,` and 2 `;`: the sample ends 49 chars into a
    // line holding only the `,`, which would make `;` look inconsistent.
    const line = "a," + "x".repeat(290) + ";c;d\n"
    expect(line.length).toBe(297)
    expect(16 * 1024 % 297).toBe(49)
    const rows = await csvAoa(line.repeat(60))
    assert.deepStrictEqual(rows[0], ["a," + "x".repeat(290), "c", "d"])
  })

  it("sniffing counts an unterminated last line when the whole text fits the 16 Ki sample", async () => {
    // two `;` lines, then one long line of `x,x,…` with no line break: `;`
    // is consistent only if the last line is left out, so the guess shows
    // whether it was counted
    const text = (n: number) => ("a;b\nc;d\n" + "x,".repeat(n)).slice(0, n)
    // a detected encoding hands over the text at the end of input; a given
    // one hands it over before the end is known
    for (const encoding of [undefined, "utf-8"] as const) {
      const cellsPerRow = async (n: number) =>
        [encoding, (await csvAoa(text(n), encoding === undefined ? {} : { encoding })).map((row) => row.length)]
      // the whole text is in the sample: its last line counts and `,` wins
      // (at 16 Ki the text ends in a `,`, which adds no cell)
      assert.deepStrictEqual(await cellsPerRow(16 * 1024 - 1), [encoding, [1, 1, 8188]])
      assert.deepStrictEqual(await cellsPerRow(16 * 1024), [encoding, [1, 1, 8188]])
      // one more character: the sample may end inside a line, so its last
      // line is left out and `;` wins
      assert.deepStrictEqual(await cellsPerRow(16 * 1024 + 1), [encoding, [2, 2, 1]])
    }
  })

  it("equal consistent counts: the tie-break order , \\t ; | decides", async () => {
    assert.deepStrictEqual(await csvAoa("a,b;c\nd,e;f\n"), [["a", "b;c"], ["d", "e;f"]])
    assert.deepStrictEqual(await csvAoa("a;b|c\nd;e|f\n"), [["a", "b|c"], ["d", "e|f"]])
    assert.deepStrictEqual(await csvAoa("a|b\tc\nd|e\tf\n"), [["a|b", "c"], ["d|e", "f"]])
  })

  it("no candidate: comma", async () => {
    assert.deepStrictEqual(await csvAoa("abc\ndef\n"), [["abc"], ["def"]])
  })

  it("sniffing: a line without a candidate counts as a line, a blank line doesn't", async () => {
    // `x` has no `;`, so `;` is not consistent; then `,` and `;` tie (2 each) and `,` comes first
    assert.deepStrictEqual(await csvAoa("a;b,c,d\nx\ne;f\n"), [["a;b", "c", "d"], ["x"], ["e;f"]])
    // an empty quoted field is a character too
    assert.deepStrictEqual(await csvAoa('""\na;b,c,d\ne;f\n'), [[], ["a;b", "c", "d"], ["e;f"]])
    // a blank line is skipped: `;` is consistent (1 per line)
    assert.deepStrictEqual(await csvAoa("a;b,c,d\n\ne;f\n"), [["a", "b,c,d"], [], ["e", "f"]])
  })

  it("sniffing looks at the first 64 lines only", async () => {
    // 64 lines with one `;`, then a line of 100 `,`: past the 64 lines, so `;` is consistent
    const commas = ",".repeat(100) + "\n"
    assert.deepStrictEqual((await csvAoa("a;b\n".repeat(64) + commas))[0], ["a", "b"])
    // with 63 lines the comma line is the 64th: `;` is not consistent and `,` is more frequent
    assert.deepStrictEqual((await csvAoa("a;b\n".repeat(63) + commas))[0], ["a;b"])
  })

  it("sniffing: the most frequent candidate counts a line cut off at the end of the sample", async () => {
    // no consistent candidate (2 `;`, then 1 `,`); the cut-off line's commas make `,` the most frequent
    const rows = await csvAoa("a;b;c\nd,e\n" + ",".repeat(16_380) + "\n")
    assert.deepStrictEqual(rows.slice(0, 2), [["a;b;c"], ["d", "e"]])
  })

  it("Excel sep= line sets the delimiter and is not a row", async () => {
    assert.deepStrictEqual(await csvAoa("sep=;\r\na;b,c\n"), [["a", "b,c"]])
    assert.deepStrictEqual(await csvAoa("sep=|\na|b\n"), [["a", "b"]])
    // an explicit delimiter wins and the line stays data
    assert.deepStrictEqual(await csvAoa("sep=;\na,b\n", { delimiter: "," }), [["sep=;"], ["a", "b"]])
  })

  it("a sep= line naming a character that can't delimit (a quote) is data, as that delimiter option is invalid", async () => {
    assert.deepStrictEqual(await csvAoa('sep="\na;b\n'), [['sep="'], ["a", "b"]])
    const error = failureOf(await csvExit("a", { delimiter: '"' }))
    assert.deepStrictEqual(error?._tag === "InvalidOption" && error.reason, '"\\"" must be one character other than a quote, CR or LF')
  })

  it("invalid delimiter option is an InvalidOption error", async () => {
    for (const delimiter of ['"', ";;", "", "\n", "\r"]) {
      const error = failureOf(await csvExit("a", { delimiter }))
      assert.deepStrictEqual(error?._tag === "InvalidOption" && error.option, "delimiter")
    }
    const atRead = await Effect.runPromise(Effect.flip(Csv.read(enc("a"), { delimiter: ";;" })))
    assert.deepStrictEqual(atRead._tag === "InvalidOption" && atRead.option, "delimiter")
  })

  it("a delimiter that is not a string (plain JavaScript) is an InvalidOption error, when streaming and at read", async () => {
    const invalid: ReadonlyArray<unknown> = [
      null,
      true,
      false,
      0,
      59,
      NaN,
      10n,
      Symbol(","),
      {},
      { length: 1 },
      [","],
      [],
      new String(","),
      () => ","
    ]
    for (const delimiter of invalid) {
      const options = { delimiter } as unknown as Csv.ReadOptions
      const label = typeof delimiter === "symbol" ? "symbol" : String(delimiter)
      const streamed = failureOf(await csvExit("a,b\n", options))
      assert.deepStrictEqual(streamed?._tag === "InvalidOption" && streamed.option, "delimiter", label)
      const atRead = failureOf(await Effect.runPromise(Effect.exit(Csv.read(enc("a,b\n"), options))))
      assert.deepStrictEqual(atRead?._tag === "InvalidOption" && atRead.option, "delimiter", label)
      const viaSpreadsheet = failureOf(
        await Effect.runPromise(Effect.exit(Spreadsheet.read(enc("a,b\n"), { csv: options })))
      )
      assert.deepStrictEqual(viaSpreadsheet?._tag === "InvalidOption" && viaSpreadsheet.option, "delimiter", label)
    }
    // the wording names what was passed
    const reasons: ReadonlyArray<[unknown, string]> = [
      [null, "must be a one-character string, not null"],
      [[","], "must be a one-character string, not an array"],
      [{}, "must be a one-character string, not an object"],
      [59, "must be a one-character string, not a number"],
      [10n, "must be a one-character string, not a bigint"]
    ]
    for (const [delimiter, reason] of reasons) {
      const error = failureOf(await csvExit("a", { delimiter } as unknown as Csv.ReadOptions))
      assert.deepStrictEqual(error?._tag === "InvalidOption" && error.reason, reason, String(delimiter))
    }
    // an absent or undefined delimiter is still guessed
    const guessed = [["a", "b"]]
    assert.deepStrictEqual(await csvAoa("a;b\n", { delimiter: undefined }), guessed)
    assert.deepStrictEqual(await csvAoa("a;b\n", {}), guessed)
    const wb = await Effect.runPromise(Csv.read(enc("a;b\n"), { delimiter: undefined }))
    assert.deepStrictEqual(toAoa(await Effect.runPromise(Stream.runCollect(Workbook.rows(wb, 0)))), guessed)
  })
})

describe("csv: encodings", () => {
  const text = "név,ár\nÉva,€5\n"
  const expected = [["név", "ár"], ["Éva", "€5"]]
  const utf16 = (s: string, be: boolean, bom: boolean) => {
    const out = new Uint8Array((s.length + (bom ? 1 : 0)) * 2)
    const all = (bom ? "\uFEFF" : "") + s
    for (let i = 0; i < all.length; i++) {
      const c = all.charCodeAt(i)
      out[2 * i + (be ? 1 : 0)] = c & 0xFF
      out[2 * i + (be ? 0 : 1)] = c >> 8
    }
    return out
  }

  it("UTF-8 with and without BOM", async () => {
    assert.deepStrictEqual(await csvAoa(text), expected)
    assert.deepStrictEqual(await csvAoa(new Uint8Array([0xEF, 0xBB, 0xBF, ...enc(text)])), expected)
  })

  it("UTF-16LE/BE with BOM, and without BOM (NUL pattern)", async () => {
    assert.deepStrictEqual(await csvAoa(utf16(text, false, true)), expected)
    assert.deepStrictEqual(await csvAoa(utf16(text, true, true)), expected)
    assert.deepStrictEqual(await csvAoa(utf16(text, false, false)), expected)
    assert.deepStrictEqual(await csvAoa(utf16(text, true, false)), expected)
  })

  it("invalid UTF-8 falls back to windows-1252", async () => {
    // "név,€" in windows-1252: é = 0xE9, € = 0x80
    const bytes = new Uint8Array([0x6E, 0xE9, 0x76, 0x2C, 0x80, 0x0A])
    assert.deepStrictEqual(await csvAoa(bytes), [["név", "€"]])
  })

  it("explicit encoding", async () => {
    const bytes = new Uint8Array([0x6E, 0xE9, 0x76])
    assert.deepStrictEqual(await csvAoa(bytes, { encoding: "windows-1252" }), [["név"]])
    assert.deepStrictEqual(await csvAoa(new Uint8Array([0xEF, 0xBB, 0xBF, 0x61]), { encoding: "utf-8" }), [["a"]])
    assert.deepStrictEqual(await csvAoa(utf16("a,b", false, true), { encoding: "utf-16le" }), [["a", "b"]])
  })

  it("a BOM wins over a requested encoding (and is dropped)", async () => {
    const utf8Bom = new Uint8Array([0xEF, 0xBB, 0xBF, ...enc("név,a\n")])
    assert.deepStrictEqual(await csvAoa(utf8Bom, { encoding: "windows-1252" }), [["név", "a"]])
    assert.deepStrictEqual(await csvAoa(utf16("név,a", false, true), { encoding: "utf-8" }), [["név", "a"]])
    // split right inside the BOM, with a forced encoding
    assert.deepStrictEqual(
      await csvAoa(Stream.make(utf8Bom.subarray(0, 1), utf8Bom.subarray(1, 2), utf8Bom.subarray(2)), { encoding: "windows-1252" }),
      [["név", "a"]]
    )
    // without a BOM the requested encoding is used
    assert.deepStrictEqual(await csvAoa(enc("név"), { encoding: "windows-1252" }), [["nÃ©v"]])
    // inputs shorter than a BOM still decode
    assert.deepStrictEqual(await csvAoa(enc("a"), { encoding: "windows-1252" }), [["a"]])
  })

  it("unknown encoding label is an InvalidOption error (when streaming and at read)", async () => {
    const error = failureOf(await csvExit("a", { encoding: "klingon" }))
    assert.deepStrictEqual(error?._tag === "InvalidOption" && error.option, "encoding")
    const atRead = await Effect.runPromise(Effect.flip(Csv.read(enc("a"), { encoding: "klingon" })))
    assert.deepStrictEqual(atRead._tag === "InvalidOption" && atRead.option, "encoding")
  })

  it("an encoding JSON can't show (a BigInt, a cycle) is an InvalidOption naming it, not a defect", async () => {
    const cycle: { self?: unknown } = {}
    cycle.self = cycle
    const cases: ReadonlyArray<[unknown, string]> = [
      [10n, "text encoding 10 is not supported"],
      [cycle, "text encoding [object Object] is not supported"],
      [Symbol("x"), "text encoding undefined is not supported"],
      [5, "text encoding 5 is not supported"]
    ]
    for (const [encoding, reason] of cases) {
      const options = { encoding } as unknown as Csv.ReadOptions
      const streamed = failureOf(await csvExit("abc", options))
      assert.deepStrictEqual(streamed?._tag === "InvalidOption" && streamed.reason, reason, String(reason))
      const atRead = failureOf(await Effect.runPromise(Effect.exit(Csv.read(enc("abc"), options))))
      assert.deepStrictEqual(atRead?._tag === "InvalidOption" && atRead.reason, reason, String(reason))
      const viaSpreadsheet = failureOf(await Effect.runPromise(Effect.exit(Spreadsheet.read(enc("abc"), { csv: options }))))
      assert.deepStrictEqual(viaSpreadsheet?._tag === "InvalidOption" && viaSpreadsheet.reason, reason, String(reason))
    }
  })

  it("rows: an unknown encoding fails before any input is read, ahead of the input's errors and the size limit", async () => {
    const encoding = "klingon"
    let pulled = 0
    const failing = (pieces: ReadonlyArray<string>) =>
      Stream.concat(
        Stream.fromIterable(pieces.map(enc)).pipe(Stream.tap(() => Effect.sync(() => pulled++))),
        Stream.fail({ _tag: "Upstream" as const })
      )
    const tagOf = async (input: Stream.Stream<Uint8Array, { readonly _tag: "Upstream" }>, options: Csv.ReadOptions) =>
      (await Effect.runPromise(Effect.flip(Stream.runCollect(Csv.rows(input, options)))))._tag
    // the encoding is the error, whatever the input does, and none of it is read
    assert.strictEqual(await tagOf(failing([]), { encoding }), "InvalidOption")
    assert.strictEqual(await tagOf(failing(["a", "b"]), { encoding }), "InvalidOption")
    assert.strictEqual(await tagOf(failing(["a", "bc", "d"]), { encoding }), "InvalidOption")
    assert.strictEqual(pulled, 0)
    assert.strictEqual(await tagOf(Stream.empty, { encoding }), "InvalidOption")
    assert.strictEqual(await tagOf(Stream.make(enc("a")), { encoding }), "InvalidOption")
    // before the size limit too
    assert.strictEqual(await tagOf(Stream.make(enc("abc")), { encoding, limits: { maxInputBytes: 2 } }), "InvalidOption")
    const bytes = failureOf(await csvExit("abc", { encoding, limits: { maxInputBytes: 2 } }))
    assert.strictEqual(bytes?._tag === "InvalidOption" && bytes.reason, 'text encoding "klingon" is not supported')
    // the delimiter is checked first, before any input
    const both = await Effect.runPromise(Effect.flip(Stream.runCollect(Csv.rows(failing([]), { encoding, delimiter: ";;" }))))
    assert.strictEqual(both._tag === "InvalidOption" && both.option, "delimiter")
    // at read, both are checked before any row
    const atRead = await Effect.runPromise(Effect.flip(Csv.read(Stream.empty, { encoding })))
    assert.strictEqual(atRead._tag === "InvalidOption" && atRead.reason, 'text encoding "klingon" is not supported')
    const bothAtRead = await Effect.runPromise(Effect.flip(Csv.read(Stream.empty, { encoding, delimiter: ";;" })))
    assert.strictEqual(bothAtRead._tag === "InvalidOption" && bothAtRead.option, "delimiter")
  })

  it("a workbook's rows use the options as checked when it was read", async () => {
    const options: { delimiter?: string; encoding?: string; inferTypes?: boolean } = { delimiter: ";", inferTypes: true }
    const workbook = await Effect.runPromise(Csv.read(enc("1;2\n"), options))
    options.delimiter = ";;"
    options.encoding = "klingon"
    options.inferTypes = false
    assert.deepStrictEqual(toAoa(await Effect.runPromise(Stream.runCollect(Workbook.rows(workbook, 0)))), [[1, 2]])
  })

  it("encoding is decided on the 64 KiB from the first non-ASCII byte: an invalid byte near 70 000 is U+FFFD, however chunked", async () => {
    const head = enc("a,é\n".repeat(14_000)) // 70 000 bytes of valid UTF-8
    const bytes = new Uint8Array([...head, 0xFF, ...enc(",x\n")])
    expect(bytes.length).toBeGreaterThan(70_000)
    const expected = [...Array.from({ length: 14_000 }, () => ["a", "é"]), ["\uFFFD", "x"]]
    expect(await csvAoa(bytes)).toEqual(expected)
    const twoChunks = Stream.make(bytes.subarray(0, 40 * 1024), bytes.subarray(40 * 1024))
    expect(await csvAoa(twoChunks)).toEqual(expected)
  })

  it("truncated multibyte character at EOF: U+FFFD in UTF-8, windows-1252 if it makes the whole input invalid", async () => {
    const truncated = new Uint8Array([0x61, 0x2C, 0xE2, 0x82])
    assert.deepStrictEqual(await csvAoa(truncated, { encoding: "utf-8" }), [["a", "\uFFFD"]])
    assert.deepStrictEqual(await csvAoa(truncated), [["a", "\u00E2\u201A"]])
    // more than 64 KiB after the first non-ASCII byte the decision is UTF-8 already
    const long = new Uint8Array([...enc("é".repeat(40_000) + ","), 0xE2, 0x82])
    const rows = await csvAoa(long)
    assert.strictEqual(rows[0]![1], "\uFFFD")
  })
})

describe("csv: type inference", () => {
  it("off by default: all text", async () => {
    const rows = await Effect.runPromise(csvRows("1,TRUE,#N/A,x\n"))
    assert.deepStrictEqual(rows[0]!.cells.map((c) => c._tag), ["Text", "Text", "Text", "Text"])
  })

  it("numbers, booleans, errors with inferTypes", async () => {
    const rows = await Effect.runPromise(
      csvRows("1,-2.5,.5,1e3,+7,0,0.25,TRUE,false,True,#N/A,#DIV/0!,x,\"3\"\n", { inferTypes: true })
    )
    assert.deepStrictEqual(rows[0]!.cells.map((c) => [c._tag, Cell.value(c)]), [
      ["Number", 1],
      ["Number", -2.5],
      ["Number", 0.5],
      ["Number", 1000],
      ["Number", 7],
      ["Number", 0],
      ["Number", 0.25],
      ["Boolean", true],
      ["Boolean", false],
      ["Boolean", true],
      ["Error", "#N/A"],
      ["Error", "#DIV/0!"],
      ["Text", "x"],
      ["Number", 3]
    ])
  })

  it("booleans only from the ASCII words: a long s (U+017F) in false, or a combining accent after true, stays text", async () => {
    const rows = await Effect.runPromise(csvRows("fal\u017Fe,FAL\u017FE,tru\u017F,true\u0301,FALSE,True\n", { inferTypes: true }))
    assert.deepStrictEqual(rows[0]!.cells.map((c) => [c._tag, Cell.value(c)]), [
      ["Text", "fal\u017Fe"],
      ["Text", "FAL\u017FE"],
      ["Text", "tru\u017F"],
      ["Text", "true\u0301"],
      ["Boolean", false],
      ["Boolean", true]
    ])
  })

  it("booleans: no UTF-16 unit but the ASCII letter, in either case, fits any position of true or false", () => {
    const wrong: Array<string> = []
    for (const word of ["true", "false"]) {
      for (const base of [word, word.toUpperCase()]) {
        // progress: pos and u increase to fixed bounds
        for (let pos = 0; pos < word.length; pos++) {
          const letter = word.charCodeAt(pos)
          for (let u = 0; u <= 0xFFFF; u++) {
            const value = base.slice(0, pos) + String.fromCharCode(u) + base.slice(pos + 1)
            const isBoolean = infer(0, value)._tag === "Boolean"
            if (isBoolean !== (u === letter || u === letter - 0x20)) wrong.push(`${value} (U+${u.toString(16)})`)
          }
        }
      }
    }
    assert.deepStrictEqual(wrong, [])
  })

  it("number inference as documented in the README: exponents, bare fractions, -0, finite only", async () => {
    const inputs = ["1e21", "1E-3", "-0", "1.", ".5", "+5", "0.5", "1e999", "007", "0x10", "1_000", "1234567890123456"]
    const rows = await Effect.runPromise(csvRows(inputs.join(",") + "\n", { inferTypes: true }))
    assert.deepStrictEqual(rows[0]!.cells.map((c) => [c._tag, Cell.value(c)]), [
      ["Number", 1e21],
      ["Number", 0.001],
      ["Number", 0],
      ["Number", 1],
      ["Number", 0.5],
      ["Number", 5],
      ["Number", 0.5],
      ["Text", "1e999"],
      ["Text", "007"],
      ["Text", "0x10"],
      ["Text", "1_000"],
      ["Text", "1234567890123456"]
    ])
  })

  it("at most 15 digits before the exponent, not counting zeros before the first non-zero digit", async () => {
    const inputs = ["1000000000000000", "1.000000000000000", "100000000000000", "1.00000000000000", "0.000000000000001", "-0.00000000000000123456789012345"]
    const rows = await Effect.runPromise(csvRows(inputs.join(",") + "\n", { inferTypes: true }))
    assert.deepStrictEqual(rows[0]!.cells.map((c) => [c._tag, Cell.value(c)]), [
      ["Text", "1000000000000000"],
      ["Text", "1.000000000000000"],
      ["Number", 100000000000000],
      ["Number", 1],
      ["Number", 1e-15],
      ["Number", -1.23456789012345e-15]
    ])
    // exponent digits don't count toward the 15
    const exp = await Effect.runPromise(csvRows("123456789012345e10,1234567890123456e-10\n", { inferTypes: true }))
    assert.deepStrictEqual(exp[0]!.cells.map((c) => [c._tag, Cell.value(c)]), [
      ["Number", 1.23456789012345e+24],
      ["Text", "1234567890123456e-10"]
    ])
  })

  // The error-literal scan looks only at the inferTypes text: the README's
  // inferTypes bullet and the JSDoc block above `inferTypes`, so a literal
  // mentioned anywhere else (say, a future note on #SPILL!) doesn't count.
  const listedLiterals = (text: string) => [...text.matchAll(/`(#[A-Z0-9/!?_]+)`/g)].map((m) => m[1])
  const inferTypesBullet = (readme: string): string => {
    const start = readme.indexOf("- `inferTypes`")
    expect(start, "README inferTypes bullet").toBeGreaterThanOrEqual(0)
    const end = readme.indexOf("\n", start)
    return readme.slice(start, end < 0 ? undefined : end)
  }
  const inferTypesJsdoc = (source: string): string => {
    const field = source.indexOf("readonly inferTypes?:")
    expect(field, "inferTypes field").toBeGreaterThanOrEqual(0)
    const start = source.lastIndexOf("/**", field)
    return source.slice(start, field)
  }

  it("the error-literal scan ignores literals outside the inferTypes text", () => {
    const readme = "intro mentions `#SPILL!`\n- `inferTypes`: only `#N/A` here\n- other: `#CALC!`\n"
    expect(listedLiterals(inferTypesBullet(readme))).toEqual(["#N/A"])
    const source = "/** see `#SPILL!` */\nconst x = 1\n  /**\n   * `#REF!` only\n   */\n  readonly inferTypes?: boolean\n  /** `#CALC!` */"
    expect(listedLiterals(inferTypesJsdoc(source))).toEqual(["#REF!"])
    // and the real files still list exactly the eight
    const real = readFileSync(new URL("../README.md", import.meta.url), "utf8") + "\n\nLater: `#SPILL!` is not inferred.\n"
    expect(listedLiterals(inferTypesBullet(real))).toHaveLength(8)
  })

  it("the README and the inferTypes doc list exactly the parser's error literals", () => {
    const literals = ["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA"]
    const parser = readFileSync(new URL("../src/internal/csv/parser.ts", import.meta.url), "utf8")
    const set = /const ERRORS = new Set\(\[([^\]]*)\]\)/.exec(parser)![1]!
    expect(set.split(",").map((s) => JSON.parse(s.trim()))).toEqual(literals)
    const jsdoc = readFileSync(new URL("../src/csv/index.ts", import.meta.url), "utf8")
    const readme = readFileSync(new URL("../README.md", import.meta.url), "utf8")
    expect(listedLiterals(inferTypesJsdoc(jsdoc))).toEqual(literals)
    expect(listedLiterals(inferTypesBullet(readme))).toEqual(literals)
    for (const text of [jsdoc, readme]) {
      expect(text).toMatch(/case-sensitive/)
      expect(text).toMatch(/surrounding whitespace stay text/)
      expect(text).toMatch(/quoted\s+\*?\s*values are inferred too/)
      expect(text).toMatch(/rounds to 0 as a double/)
      expect(text).not.toMatch(/too small for a double|Spaces around/)
    }
  })

  it("error literals are case-sensitive and limited to the listed ones; surrounding whitespace keeps text, quotes don't", async () => {
    const literals = ["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA"]
    const others = ["#n/a", "#div/0!", "#SPILL!", "#CALC!", "#N/A "]
    const rows = await Effect.runPromise(csvRows([...literals, ...others.map((o) => `"${o}"`)].join(",") + "\n", { inferTypes: true }))
    assert.deepStrictEqual(
      rows[0]!.cells.map((c) => [c._tag, Cell.value(c)]),
      [...literals.map((l) => ["Error", l]), ...others.map((o) => ["Text", o])]
    )
    const padded = await Effect.runPromise(csvRows('" 1","1 ","1",2\n', { inferTypes: true }))
    assert.deepStrictEqual(padded[0]!.cells.map((c) => [c._tag, Cell.value(c)]), [
      ["Text", " 1"],
      ["Text", "1 "],
      ["Number", 1],
      ["Number", 2]
    ])
  })

  it("values that round to 0 as a double become the Number 0", async () => {
    const rows = await Effect.runPromise(csvRows("1e-999,-1e-400,5e-324\n", { inferTypes: true }))
    const cells = rows[0]!.cells
    assert.deepStrictEqual(cells.map((c) => c._tag), ["Number", "Number", "Number"])
    assert.isTrue(Object.is(Cell.value(cells[0]!), 0))
    assert.isTrue(Object.is(Cell.value(cells[1]!), 0))
    assert.strictEqual(Cell.value(cells[2]!), 5e-324)
  })

  it("negative zero is inferred as 0", async () => {
    const rows = await Effect.runPromise(csvRows("-0,-0.0,-0e5,+0\n", { inferTypes: true }))
    for (const cell of rows[0]!.cells) assert.isTrue(Object.is(Cell.value(cell), 0), String(Cell.value(cell)))
  })

  // The documented number syntax, as one regular expression, and the
  // platform's correctly rounded parser: what the inference must agree with.
  const NUMBER_SYNTAX = /^[+-]?(?:(?:0|[1-9]\d*)(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/
  const significant = (s: string) => (/^[^eE]*/.exec(s)![0].replace(/\D/g, "").replace(/^0+/, "")).length
  const documented = (s: string): number | undefined => {
    if (!NUMBER_SYNTAX.test(s) || significant(s) > 15) return undefined
    const n = Number(s)
    return Number.isFinite(n) ? (n === 0 ? 0 : n) : undefined
  }
  const inferred = (s: string): number | undefined => {
    const cell = infer(0, s)
    return cell._tag === "Number" ? cell.value : undefined
  }

  it("numbers: the same value as Number gives, for up to 15 significant digits and any number of digits after the point", () => {
    // digits before and after the point, with runs of zeros (leading,
    // trailing, after the point), so the place of the point and the count
    // of fraction digits both vary, past the 22 digits of exact powers of ten
    const digits = (max: number) => fc.array(fc.constantFrom("0", "0", "0", "1", "5", "9", "3", "7"), { maxLength: max }).map((d) => d.join(""))
    fc.assert(
      fc.property(fc.constantFrom("", "-", "+"), digits(16), fc.boolean(), digits(30), (sign, int, dot, fraction) => {
        const s = sign + int + (dot ? "." + fraction : "")
        const value = inferred(s)
        const expected = documented(s)
        if (!Object.is(value, expected)) throw new Error(`${s}: ${value} instead of ${expected}`)
      }),
      { numRuns: 20_000 }
    )
  })

  it("numbers: the documented syntax, on strings of signs, digits, points and exponents", () => {
    const text = fc.array(fc.constantFrom("0", "1", "9", "0", "+", "-", ".", "e", "E", " ", "x"), { minLength: 1, maxLength: 12 }).map((c) => c.join(""))
    fc.assert(
      fc.property(text, (s) => {
        const value = inferred(s)
        const expected = documented(s)
        if (!Object.is(value, expected)) throw new Error(`${JSON.stringify(s)}: ${value} instead of ${expected}`)
      }),
      { numRuns: 50_000 }
    )
  })

  it("numbers: exact at the edge of the exact powers of ten and of 15 digits", () => {
    const cases: Array<[string, number | undefined]> = [
      ["0.0000000000000000000001", 1e-22],
      ["0.00000000000000000000001", 1e-23],
      ["-0.000000000000000000000123", -1.23e-22],
      ["999999999999999", 999999999999999],
      ["9999999999999999", undefined],
      ["99999999999999.9", 99999999999999.9],
      ["0.1", 0.1],
      ["0.3", 0.3],
      ["123.456", 123.456],
      ["-.5", -0.5],
      ["+.5e1", 5],
      ["1.e2", 100],
      ["1e", undefined],
      ["1e+", undefined],
      ["1.2.3", undefined],
      ["+-1", undefined],
      ["00.5", undefined],
      ["0.", 0]
    ]
    assert.deepStrictEqual(cases.map(([s]) => [s, inferred(s)]), cases)
  })

  it("keeps as text: leading zeros, long digit strings, separators, dates, formulas, padding", async () => {
    const values = ["007", "1234567890123456", "1,000", "$5", "50%", "2024-01-02", "=SUM(A1)", " 1", "1 ", "1e999", "-", "."]
    const rows = await Effect.runPromise(csvRows(values.map((v) => `"${v}"`).join(",") + "\n", { inferTypes: true }))
    assert.deepStrictEqual(rows[0]!.cells.map((c) => [c._tag, Cell.value(c)]), values.map((v) => ["Text", v]))
  })
})

describe("csv: limits", () => {
  it("maxColumns: a huge single row fails with LimitExceeded", async () => {
    const row = Array.from({ length: 20_000 }, (_, i) => String(i)).join(",")
    const error = failureOf(await csvExit(row))
    assert.strictEqual(error?._tag, "LimitExceeded")
    if (error?._tag === "LimitExceeded") {
      assert.strictEqual(error.limit, "maxColumns")
      assert.strictEqual(error.max, 16_384)
      assert.strictEqual(error.actual, 16_385)
    }
    // empty fields count as columns too
    const empties = failureOf(await csvExit(",".repeat(100), { limits: { maxColumns: 50 } }))
    assert.strictEqual(empties?._tag === "LimitExceeded" && empties.limit, "maxColumns")
  })

  it("maxStringLength: a 1M-char field fails by default and passes when raised", async () => {
    const big = "x".repeat(1_000_000)
    const error = failureOf(await csvExit(`a,${big},b\n`))
    assert.strictEqual(error?._tag === "LimitExceeded" && error.limit, "maxStringLength")
    const quoted = failureOf(await csvExit(`"${big}"`))
    assert.strictEqual(quoted?._tag === "LimitExceeded" && quoted.limit, "maxStringLength")
    const rows = await Effect.runPromise(csvRows(`a,${big},b\n`, { limits: { maxStringLength: 2_000_000 } }))
    assert.strictEqual((Cell.value(rows[0]!.cells[1]!) as string).length, 1_000_000)
  })

  it("maxRows and maxCellsPerSheet", async () => {
    const rowsError = failureOf(await csvExit("a\nb\nc\n", { limits: { maxRows: 2 } }))
    assert.deepStrictEqual(
      rowsError?._tag === "LimitExceeded" ? [rowsError.limit, rowsError.max, rowsError.actual] : undefined,
      ["maxRows", 2, 3]
    )
    assert.strictEqual((await csvAoa("a\nb\n", { limits: { maxRows: 2 } })).length, 2)
    const cellsError = failureOf(await csvExit("a,b\nc,d\n", { limits: { maxCellsPerSheet: 3 } }))
    assert.strictEqual(cellsError?._tag === "LimitExceeded" && cellsError.limit, "maxCellsPerSheet")
    // empty fields don't count as cells
    assert.strictEqual((await csvAoa("a,,,\n,,b\n", { limits: { maxCellsPerSheet: 2 } })).length, 2)
  })

  it("maxInputBytes for arrays (at read) and streams (while reading)", async () => {
    const wbError = await Effect.runPromise(Effect.flip(Csv.read(enc("abcdef"), { limits: { maxInputBytes: 3 } })))
    assert.strictEqual(wbError._tag === "LimitExceeded" && wbError.limit, "maxInputBytes")
    const stream = Stream.fromIterable([enc("ab\n"), enc("cd\n"), enc("ef\n")])
    const error = failureOf(await csvExit(stream, { limits: { maxInputBytes: 5 } }))
    assert.strictEqual(error?._tag === "LimitExceeded" && error.limit, "maxInputBytes")
  })

  it("maxInputBytes counts a stream's whole chunk before any of it is parsed", async () => {
    // one chunk of 188 889 bytes, more than two 64 KiB slices, over a 100 000-byte limit
    const chunk = enc("abcdefgh,ijklmnop\n".repeat(10_500)).subarray(0, 188_889)
    const { rows, error } = await csvUntilError(Stream.make(chunk), { limits: { maxInputBytes: 100_000 } })
    assert.strictEqual(rows.length, 0)
    assert.deepStrictEqual(
      error?._tag === "LimitExceeded" ? [error.limit, error.max, error.actual] : undefined,
      ["maxInputBytes", 100_000, 188_889]
    )
  })

  it.effect("limits come from the layer, per-call overrides win", () =>
    Effect.gen(function*() {
      const e = yield* Effect.flip(csvRows("a,b,c"))
      assert.strictEqual(e._tag === "LimitExceeded" && e.max, 2)
      const ok = yield* csvRows("a,b,c", { limits: { maxColumns: 3 } })
      assert.strictEqual(ok.length, 1)
    }).pipe(Effect.provide(SpreadsheetLimits.layer({ maxColumns: 2 }))))
})

describe("csv: streaming", () => {
  it.effect("byte stream input with chunks splitting a multibyte char, a quote pair and CRLF", () =>
    Effect.gen(function*() {
      const bytes = enc('é,"a""b"\r\n€,x\r\n')
      // é = C3 A9; cut inside it, inside "", and between CR and LF
      const cuts = [1, 6, 7, 11, 12]
      const chunks: Array<Uint8Array> = []
      let last = 0
      for (const c of cuts) {
        chunks.push(bytes.subarray(last, c))
        last = c
      }
      chunks.push(bytes.subarray(last))
      const rows = yield* csvRows(Stream.fromIterable(chunks))
      assert.deepStrictEqual(toAoa(rows), [["é", 'a"b'], ["€", "x"]])
    }))

  it.effect("rows come out in several chunks for large input", () =>
    Effect.gen(function*() {
      const line = "abcdefgh,ijklmnop,qrstuvwx\n"
      const bytes = enc(line.repeat(20_000)) // ~540 KB
      const chunks = yield* Stream.runCollect(Csv.rows(bytes).pipe(Stream.chunks))
      const sizes = Array.from(chunks).map((c) => c.length)
      assert.isAbove(sizes.length, 5)
      assert.strictEqual(sizes.reduce((a, b) => a + b, 0), 20_000)
    }))

  it("the event loop runs while a large input is parsed", async () => {
    // ~2.7 MB = ~42 pieces of 64 KiB, with a yield before each; counted in
    // event-loop turns, which machine load doesn't change. The work per
    // stretch is bounded by the rows one piece can give: each pull emits
    // the rows of at most one 64 KiB piece (27-byte lines: at most
    // ceil(65536 / 27) + 1). Rows per turn can't be used here, because Effect
    // also yields on its own after 2048 operations.
    const line = "abcdefgh,ijklmnop,qrstuvwx\n"
    const bytes = enc(line.repeat(100_000))
    let count = 0
    let maxChunk = 0
    const { yields } = await countYields(() =>
      Effect.runPromise(Stream.runForEachArray(Csv.rows(bytes), (chunk) =>
        Effect.sync(() => {
          count += chunk.length
          maxChunk = Math.max(maxChunk, chunk.length)
        })))
    )
    assert.strictEqual(count, 100_000)
    assert.isAtLeast(yields, 20)
    assert.isAtMost(maxChunk, Math.ceil(65536 / line.length) + 1)
  })

  it.effect("the error of the input stream passes through", () =>
    Effect.gen(function*() {
      const input = Stream.concat(Stream.make(enc("a\n")), Stream.fail("boom" as const))
      const error = yield* Effect.flip(Stream.runCollect(Csv.rows(input)))
      assert.strictEqual(error, "boom")
    }))

  it.effect("rows of a Uint8Array can be streamed twice", () =>
    Effect.gen(function*() {
      const s = Csv.rows(enc("a,b\n"))
      assert.deepStrictEqual(toAoa(Array.from(yield* Stream.runCollect(s))), toAoa(Array.from(yield* Stream.runCollect(s))))
    }))
})

describe("csv: rows before an error", () => {
  // Chunk sizes from one byte to more than a 64 KiB parsing step, and the
  // whole input as one Uint8Array.
  const sizes = [1, 2, 3, 5, 7, 64, 4096, 65_536, 65_537]
  // A given encoding decodes each chunk at once; a detected one waits for
  // 4096 bytes or the end. A given delimiter parses at once; a sniffed one
  // waits for more than 16 Ki characters or the end.
  const settings: Array<[string | undefined, Csv.Encoding | undefined]> = [
    [",", "utf-8"],
    [undefined, "utf-8"],
    [",", undefined],
    [undefined, undefined]
  ]
  const everyChunking = (bytes: Uint8Array): Array<[string, Uint8Array | Stream.Stream<Uint8Array>]> => [
    ["whole", bytes],
    ...sizes.map((n): [string, Stream.Stream<Uint8Array>] => [`chunks of ${n}`, Stream.fromIterable(chunksOf(bytes, n))])
  ]

  it("a malformed field in strict mode: the rows before it come out, then the error, however chunked", async () => {
    const bytes = enc('a\nb\nc\n"x"y\nd\n')
    for (const [delimiter, encoding] of settings) {
      for (const [label, input] of everyChunking(bytes)) {
        const { error, rows } = await csvUntilError(input, { strict: true, delimiter, encoding })
        expect([label, delimiter, encoding, rows]).toEqual([label, delimiter, encoding, [["a"], ["b"], ["c"]]])
        expect([label, error?._tag === "MalformedFile" && error.offset]).toEqual([label, 9])
      }
    }
  })

  it("an unterminated quote at the end in strict mode: the rows before it come out, then the error", async () => {
    const bytes = enc('a\nb\n"c')
    for (const [delimiter, encoding] of settings) {
      for (const [label, input] of everyChunking(bytes)) {
        const { error, rows } = await csvUntilError(input, { strict: true, delimiter, encoding })
        expect([label, delimiter, encoding, rows]).toEqual([label, delimiter, encoding, [["a"], ["b"]]])
        expect([label, error?._tag === "MalformedFile" && error.reason]).toEqual([label, "unterminated quoted field in row 3"])
      }
    }
  })

  it("limits hit in the middle of a step: the rows within the limit come out, then the limit error", async () => {
    const bytes = enc("a,b\nc,d\ne,f\ng,h\n")
    const cases: Array<[Csv.ReadOptions, number, string]> = [
      [{ limits: { maxRows: 2 } }, 2, "maxRows"],
      [{ limits: { maxCellsPerSheet: 5 } }, 2, "maxCellsPerSheet"],
      [{ limits: { maxColumns: 1 } }, 0, "maxColumns"],
      [{ limits: { maxStringLength: 1 } }, 4, "maxStringLength"]
    ]
    const longer = enc("a,b\nc,d\ne,f\ng,h\nxy\n")
    for (const [options, count, limit] of cases) {
      const input = limit === "maxStringLength" ? longer : bytes
      for (const [delimiter, encoding] of settings) {
        for (const [label, chunked] of everyChunking(input)) {
          const { error, rows } = await csvUntilError(chunked, { ...options, delimiter, encoding })
          expect([label, delimiter, encoding, limit, rows.length]).toEqual([label, delimiter, encoding, limit, count])
          expect([label, error?._tag === "LimitExceeded" && error.limit]).toEqual([label, limit])
        }
      }
    }
  })

  it("more than one 64 KiB step of rows before the error all come out, however chunked", async () => {
    const lines = Array.from({ length: 10_000 }, (_, i) => `row,${i}`)
    const bytes = enc(lines.join("\n") + '\n"x"y\n')
    for (const [label, input] of everyChunking(bytes)) {
      // tiny chunks of 90 KB are slow and add nothing over the small inputs above
      if (label === "chunks of 1" || label === "chunks of 2" || label === "chunks of 3") continue
      const { error, rows } = await csvUntilError(input, { strict: true })
      expect([label, rows.length, rows[9_999]]).toEqual([label, 10_000, ["row", "9999"]])
      expect([label, error?._tag]).toEqual([label, "MalformedFile"])
    }
  })

  it("the parse error stays the error even if the input stream would fail next", async () => {
    // after the rows before the error come out, the next pull must report
    // the parse error, not read more input
    const input = Stream.concat(Stream.make(enc('a\n"x"y\n')), Stream.fail("boom" as const))
    const seen: Array<Workbook.Row> = []
    const error = await Effect.runPromise(Effect.flip(
      Stream.runForEach(Csv.rows(input, { strict: true, delimiter: ",", encoding: "utf-8" }), (row) => Effect.sync(() => seen.push(row)))
    ))
    expect(toAoa(seen)).toEqual([["a"]])
    expect(error !== "boom" && error._tag).toBe("MalformedFile")
  })
})

describe("csv: workbook", () => {
  it.effect("read gives one sheet, rows by name or index", () =>
    Effect.gen(function*() {
      const wb = yield* Csv.read(enc("a,b\n1,2\n"), { sheetName: "Data", inferTypes: true })
      assert.strictEqual(wb.format, "csv")
      assert.deepStrictEqual(wb.sheets, [{ name: "Data", index: 0, visibility: "visible" }])
      const rows = Array.from(yield* Stream.runCollect(Workbook.rows(wb, "Data")))
      assert.deepStrictEqual(toAoa(rows), [["a", "b"], [1, 2]])
      const again = Array.from(yield* Stream.runCollect(Workbook.rows(wb, 0, { limits: { maxRows: 5 } })))
      assert.deepStrictEqual(toAoa(again), toAoa(rows))
      const e = yield* Effect.flip(Stream.runCollect(Workbook.rows(wb, 0, { limits: { maxRows: 1 } })))
      assert.strictEqual(e._tag === "LimitExceeded" && e.limit, "maxRows")
    }))

  it.effect("limits from the layer at read time stay with the workbook (rows streamed outside that scope)", () =>
    Effect.gen(function*() {
      const bytes = enc("1\n2\n3\n4\n5\n6\n7\n8\n9\n10\n")
      for (const open of [Csv.read(bytes), Spreadsheet.read(bytes)]) {
        const wb = yield* open.pipe(Effect.provide(SpreadsheetLimits.layer({ maxRows: 3 })))
        assert.strictEqual(wb.limits.maxRows, 3)
        const error = yield* Effect.flip(Stream.runCollect(Workbook.rows(wb, 0)))
        assert.deepStrictEqual(error._tag === "LimitExceeded" && [error.limit, error.max], ["maxRows", 3])
        // a different layer at streaming time doesn't change them
        const still = yield* Effect.flip(Stream.runCollect(Workbook.rows(wb, 0))).pipe(
          Effect.provide(SpreadsheetLimits.layer({ maxRows: 100 }))
        )
        assert.strictEqual(still._tag === "LimitExceeded" && still.max, 3)
        // rows options apply on top
        const raised = yield* Stream.runCollect(Workbook.rows(wb, 0, { limits: { maxRows: 10 } }))
        assert.strictEqual(Array.from(raised).length, 10)
      }
      // read-call overrides are kept too
      const wb = yield* Csv.read(bytes, { limits: { maxColumns: 1, maxRows: 4 } })
      assert.deepStrictEqual([wb.limits.maxColumns, wb.limits.maxRows], [1, 4])
    }))

  it.effect("Spreadsheet.read dispatches text to CSV with csv options", () =>
    Effect.gen(function*() {
      const wb = yield* Spreadsheet.read(enc("x;1\n"), { csv: { inferTypes: true } })
      assert.strictEqual(wb.format, "csv")
      const rows = Array.from(yield* Stream.runCollect(Workbook.rows(wb, 0)))
      assert.deepStrictEqual(toAoa(rows), [["x", 1]])
      const viaReadCsv = yield* Spreadsheet.readCsv(enc("a"))
      assert.strictEqual(viaReadCsv.sheets[0]!.name, "Sheet1")
    }))
})
