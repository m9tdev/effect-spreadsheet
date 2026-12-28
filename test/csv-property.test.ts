import { describe, it } from "@effect/vitest"
import { Effect, Stream } from "effect"
import fc from "fast-check"
import { expect } from "vitest"
import { csvAoa, csvExit, csvRows, csvUntilError, enc, failureOf, splitAt } from "./helpers/run.ts"

/** Independent, naive reference for the lenient parser (whole string at once). */
const reference = (text: string, delimiter: string): Array<Array<string | undefined>> => {
  const rows: Array<Array<string | undefined>> = []
  let row: Array<string | undefined> = []
  let field = ""
  let started = false
  let i = 0
  const pushField = () => {
    row.push(field === "" ? undefined : field)
    field = ""
  }
  const pushRow = () => {
    // trailing empty fields produce no cells
    while (row.length > 0 && row[row.length - 1] === undefined) row.pop()
    rows.push(row)
    row = []
    started = false
  }
  while (i < text.length) {
    started = true
    if (text[i] === '"') {
      i++
      while (i < text.length) {
        if (text[i] === '"') {
          if (text[i + 1] === '"') {
            field += '"'
            i += 2
          } else {
            i++
            break
          }
        } else field += text[i++]
      }
    }
    while (i < text.length && text[i] !== delimiter && text[i] !== "\n" && text[i] !== "\r") field += text[i++]
    if (i >= text.length) break
    const c = text[i++]
    pushField()
    if (c !== delimiter) {
      if (c === "\r" && text[i] === "\n") i++
      pushRow()
    }
  }
  if (started) {
    pushField()
    pushRow()
  }
  return rows
}

const csvText = fc
  .array(fc.constantFrom("a", "b", "1", " ", "é", "€", "😀", ",", ",", ";", '"', '"', "\r", "\n", "\n", "\r\n", '""'), {
    maxLength: 200
  })
  .map((parts) => parts.join(""))

const dense = (aoa: Array<Array<unknown>>) =>
  aoa.map((row) => {
    const out = [...row]
    while (out.length > 0 && out[out.length - 1] === undefined) out.pop()
    return out
  })

const cutsFor = (length: number) => fc.array(fc.integer({ min: 0, max: Math.max(0, length) }), { maxLength: 12 })

describe("csv properties", () => {
  it("matches a naive reference parser", async () => {
    await fc.assert(
      fc.asyncProperty(csvText, async (text) => {
        const ours = await csvAoa(text, { delimiter: "," })
        expect(dense(ours)).toEqual(reference(text, ","))
      }),
      { numRuns: 300 }
    )
  })

  it("matches the reference over several 64 KiB pieces, also where the parser searches for field ends", async () => {
    // Pieces after the first are lexed by searching when the cells before
    // were long, so each text is long and mostly long cells, in any mix.
    const long = "abcdefghijklmnopqrstuvwxyz"
    const part = fc.constantFrom(long, long, long, long, "1234567", "a", "é", ",", ",", ";", '"', '""', "\r", "\n", "\r\n")
    const text = fc.array(part, { minLength: 1, maxLength: 400 }).map((parts) => {
      const unit = parts.join("")
      return unit.repeat(Math.ceil((200 * 1024) / Math.max(1, unit.length)))
    })
    await fc.assert(
      fc.asyncProperty(text, async (text) => {
        const ours = await csvAoa(text, { delimiter: ",", limits: { maxColumns: Infinity } })
        expect(dense(ours)).toEqual(reference(text, ","))
      }),
      { numRuns: 25 }
    )
  })

  it("maxCellsPerSheet counts exactly the emitted cells", async () => {
    await fc.assert(
      fc.asyncProperty(csvText, async (text) => {
        const rows = await Effect.runPromise(csvRows(text))
        const cells = rows.reduce((n, r) => n + r.cells.length, 0)
        // exactly enough passes, one less fails with maxCellsPerSheet
        const ok = await csvExit(text, { limits: { maxCellsPerSheet: cells } })
        expect(ok._tag).toBe("Success")
        if (cells > 0) {
          const error = failureOf(await csvExit(text, { limits: { maxCellsPerSheet: cells - 1 } }))
          expect(error?._tag === "LimitExceeded" && error.limit).toBe("maxCellsPerSheet")
        }
      }),
      { numRuns: 200 }
    )
  })

  it("any chunking of the bytes gives identical rows (multibyte chars, quotes, CRLF split anywhere)", async () => {
    await fc.assert(
      fc.asyncProperty(
        csvText.chain((text) => fc.tuple(fc.constant(text), cutsFor(enc(text).length))),
        fc.boolean(),
        async ([text, cuts], inferTypes) => {
          const bytes = enc(text)
          const whole = await csvAoa(bytes, { inferTypes })
          const chunked = await csvAoa(Stream.fromIterable(splitAt(bytes, cuts)), { inferTypes })
          expect(chunked).toEqual(whole)
        }
      ),
      { numRuns: 300 }
    )
  })

  it("on maxRows, any chunking gives the rows within the limit, then the limit error", async () => {
    await fc.assert(
      fc.asyncProperty(
        csvText.chain((text) => fc.tuple(fc.constant(text), cutsFor(enc(text).length))),
        fc.nat(20),
        async ([text, cuts], maxRows) => {
          const bytes = enc(text)
          // given encoding and delimiter: each chunk is parsed as it comes
          const options = { delimiter: ",", encoding: "utf-8" } as const
          const all = await csvAoa(bytes, options)
          fc.pre(all.length > maxRows)
          const expected = all.slice(0, maxRows)
          for (const input of [bytes, Stream.fromIterable(splitAt(bytes, cuts))]) {
            const { error, rows } = await csvUntilError(input, { ...options, limits: { maxRows } })
            expect(rows).toEqual(expected)
            expect(error?._tag === "LimitExceeded" && error.limit).toBe("maxRows")
          }
        }
      ),
      { numRuns: 200 }
    )
  })

  it("chunking invariance also holds with UTF-16 and a BOM", async () => {
    await fc.assert(
      fc.asyncProperty(csvText.chain((text) => fc.tuple(fc.constant(text), cutsFor(text.length * 2 + 2))), async ([text, cuts]) => {
        const bytes = new Uint8Array(text.length * 2 + 2)
        bytes[0] = 0xFF
        bytes[1] = 0xFE
        for (let i = 0; i < text.length; i++) {
          bytes[2 + 2 * i] = text.charCodeAt(i) & 0xFF
          bytes[3 + 2 * i] = text.charCodeAt(i) >> 8
        }
        const whole = await csvAoa(bytes)
        const chunked = await csvAoa(Stream.fromIterable(splitAt(bytes, cuts)))
        expect(chunked).toEqual(whole)
        expect(whole).toEqual(await csvAoa(text))
      }),
      { numRuns: 150 }
    )
  })

  it("chunking invariance across the 64 KiB detection window and 16 Ki sniff window", async () => {
    const big = ('x;"y\r\n";é€\r\n').repeat(9000) // ~117 KB, ; delimiter by sniffing
    const bytes = enc(big)
    const whole = await csvAoa(bytes)
    expect(whole.length).toBe(9000)
    expect(whole[0]).toEqual(["x", "y\r\n", "é€"])
    await fc.assert(
      fc.asyncProperty(cutsFor(bytes.length), async (cuts) => {
        expect(await csvAoa(Stream.fromIterable(splitAt(bytes, cuts)))).toEqual(whole)
      }),
      { numRuns: 20 }
    )
    // one byte at a time
    const oneByOne = Stream.fromIterable(Array.from({ length: 3000 }, (_, i) => bytes.subarray(i, i + 1))).pipe(
      Stream.concat(Stream.make(bytes.subarray(3000)))
    )
    expect(await csvAoa(oneByOne)).toEqual(whole)
  })
})
