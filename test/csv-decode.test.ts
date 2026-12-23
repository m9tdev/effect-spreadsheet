import { describe, expect, it } from "@effect/vitest"
import { Stream } from "effect"
import * as Result from "effect/Result"
import { csvText } from "../src/internal/csv/decode.ts"
import { type Decoding, parseEncoding } from "../src/internal/csv/options.ts"
import { InvalidOption } from "../src/SpreadsheetError.ts"
import { chunksOf, csvUntilError, enc } from "./helpers/run.ts"

const utf8Bom = new Uint8Array([0xEF, 0xBB, 0xBF])

/** The text of a decoder step (CSV decoding never fails). */
const textOf = (text: Result.Result<string, never>): string => Result.merge(text)

/** The decoding for a label that must be known. */
const decoding = (label: string): Decoding => {
  const parsed = parseEncoding(label)
  if (Result.isFailure(parsed)) throw new Error(`unexpected ${parsed.failure._tag}`)
  return parsed.success
}

describe("csv: byte decoder", () => {
  it("a BOM split across pushes (1 + 2 bytes) is still found and dropped, auto or requested", () => {
    // é in windows-1252 would be "Ã©"; the UTF-8 BOM has to win
    const body = enc("né")
    const auto = csvText("auto")
    expect(textOf(auto.push(utf8Bom.subarray(0, 1)))).toBe("")
    expect(textOf(auto.push(utf8Bom.subarray(1)))).toBe("")
    expect(textOf(auto.push(body))).toBe("")
    expect(textOf(auto.end())).toBe("né")

    const requested = csvText(decoding("windows-1252"))
    expect(textOf(requested.push(utf8Bom.subarray(0, 1)))).toBe("")
    // 3 bytes held: the encoding is decided here
    expect(textOf(requested.push(utf8Bom.subarray(1)))).toBe("")
    expect(textOf(requested.push(body))).toBe("né")
    expect(textOf(requested.end())).toBe("")
  })

  it("auto detection holds the first 4096 bytes back, then hands ASCII on as it comes, then holds 64 KiB back from the first non-ASCII byte", () => {
    const decoder = csvText("auto")
    expect(textOf(decoder.push(new Uint8Array(4095).fill(0x61)))).toBe("")
    expect(textOf(decoder.push(enc("b")))).toBe("a".repeat(4095) + "b")
    expect(textOf(decoder.push(enc("c")))).toBe("c")
    // é in UTF-8: 2 of the 64 Ki bytes
    expect(textOf(decoder.push(enc("dé")))).toBe("d")
    expect(textOf(decoder.push(new Uint8Array(64 * 1024 - 3).fill(0x65)))).toBe("")
    expect(textOf(decoder.push(enc("f"))).length).toBe(64 * 1024 - 1)
    // chosen: nothing is held back any more
    expect(textOf(decoder.push(enc("g€")))).toBe("g€")
    expect(textOf(decoder.end())).toBe("")
  })

  it("input shorter than the detection window is decoded at the end", () => {
    const decoder = csvText("auto")
    expect(textOf(decoder.push(enc("a,")))).toBe("")
    expect(textOf(decoder.push(enc("b")))).toBe("")
    expect(textOf(decoder.end())).toBe("a,b")
    expect(textOf(csvText("auto").end())).toBe("")
  })

  it("an unknown encoding is an InvalidOption when parsed, with the label in the reason; known labels give the encoding's name", () => {
    const unknown = parseEncoding("klingon")
    if (Result.isSuccess(unknown)) throw new Error("expected an error")
    expect(unknown.failure).toBeInstanceOf(InvalidOption)
    expect(unknown.failure.option).toBe("encoding")
    expect(unknown.failure.reason).toBe('text encoding "klingon" is not supported')
    expect(parseEncoding("auto")).toEqual(Result.succeed("auto"))
    expect(decoding("latin1")).toEqual({ encoding: "windows-1252" })
  })

  it("a U+FEFF after a 4-byte first character stays in the cell when the first 3 bytes come alone", async () => {
    const input = enc("😀\uFEFF,b\n")
    for (const encoding of ["utf-8", "auto"]) {
      const { error, rows } = await csvUntilError(Stream.fromIterable([input.subarray(0, 3), input.subarray(3)]), { encoding })
      expect(error).toBeUndefined()
      expect(rows).toEqual([["😀\uFEFF", "b"]])
    }
  })

  it("an unknown encoding through rows on a multi-chunk stream fails with InvalidOption and no rows", async () => {
    const input = Stream.fromIterable(chunksOf(enc("a\nb\nc\n"), 1))
    const { error, rows } = await csvUntilError(input, { encoding: "klingon" })
    expect(rows).toEqual([])
    expect(error?._tag === "InvalidOption" && error.option).toBe("encoding")
  })
})
