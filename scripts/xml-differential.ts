/**
 * Checks the XML tokenizer's fast paths against its general scan at scale:
 * the same handler calls, errors (tag, reason, offset, limit numbers) and
 * work counts, piece by piece (see `test/helpers/xml-differential.ts`).
 *
 * - `corpus DIR...`: every XML part (`.xml` and `.rels` entries, so also
 *   `[Content_Types].xml`) of every zip file under the folders, in the
 *   pieces the reader feeds (its decoded slices of the inflated part), in
 *   1 KiB pieces, and in random pieces of 1 to 8192 characters; each with
 *   a handler that asks for nothing, one that asks for what the sheet
 *   readers ask for (`reader`), one that skips cells as the sheet-details
 *   reader does (`details`), and one that skips everything below the root
 *   (`skipRoot`). Also prints how many attributes the
 *   start tags have, for the fast path's bound.
 * - `fuzz [CASES] [SEED]`: random and mutated XML-ish documents (default
 *   1 000 000 cases, seed 1), each whole and split at random places,
 *   under random limits and handlers.
 *
 * Prints one JSON line per run and a summary; the exit code is 1 if
 * anything differed. Run: node scripts/xml-differential.ts corpus
 * test/corpus/generated test/corpus/hidden-rows test/corpus/.cache/sheetjs/test_files
 * or: node scripts/xml-differential.ts fuzz 1000000 1
 */
import { readdirSync, readFileSync, statSync } from "node:fs"
import { join } from "node:path"
import { Effect, Stream } from "effect"
import * as Result from "effect/Result"
import fc from "fast-check"
import { xmlText } from "../src/internal/xml/parse.ts"
import { open } from "../src/internal/zip/archive.ts"
import * as SpreadsheetLimits from "../src/SpreadsheetLimits.ts"
import { CUTS, differ, DOCUMENT, HANDLER_MODE, LIMITS, splitAt } from "../test/helpers/xml-differential.ts"

const limits = SpreadsheetLimits.defaults

/** A small seeded random generator (mulberry32), so that a run can be repeated. */
const random = (seed: number) => () => {
  seed = (seed + 0x6D2B79F5) | 0
  let t = Math.imul(seed ^ (seed >>> 15), 1 | seed)
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
  return ((t ^ (t >>> 14)) >>> 0) / 4294967296
}

/** Every file under `dir`, recursively (symbolic links followed). */
const files = (dir: string): Array<string> => {
  const out: Array<string> = []
  // progress: one directory entry per iteration; the tree is finite
  for (const name of readdirSync(dir).sort()) {
    const path = join(dir, name)
    const stat = statSync(path)
    if (stat.isDirectory()) out.push(...files(path))
    else if (stat.isFile()) out.push(path)
  }
  return out
}

/** The text pieces the reader feeds the tokenizer for a part, or undefined if it doesn't read or decode. */
const readerPieces = async (bytes: Stream.Stream<Uint8Array, unknown>): Promise<Array<string> | undefined> => {
  const chunks = await Effect.runPromise(Effect.result(Stream.runCollect(bytes)))
  if (Result.isFailure(chunks)) return undefined
  const decoder = xmlText("part")
  const pieces: Array<string> = []
  // progress: one chunk per iteration
  for (const chunk of chunks.success) {
    const text = decoder.push(chunk)
    if (Result.isFailure(text)) return undefined
    pieces.push(text.success)
  }
  const rest = decoder.end()
  if (Result.isFailure(rest)) return undefined
  pieces.push(rest.success)
  return pieces
}

/** `text` in pieces of `size` characters. */
function* fixed(text: string, size: number): Generator<string> {
  // progress: at increases by size up to text.length
  for (let at = 0; at < text.length; at += size) yield text.slice(at, at + size)
}

/** `text` in pieces of 1 to 8192 characters, from `next`. */
function* randomPieces(text: string, next: () => number): Generator<string> {
  let at = 0
  // progress: at increases by at least 1 up to text.length
  while (at < text.length) {
    const size = 1 + Math.floor(next() * 8192)
    yield text.slice(at, at + size)
    at += size
  }
}

const corpus = async (dirs: ReadonlyArray<string>) => {
  const next = random(1)
  let zips = 0
  let parts = 0
  let unread = 0
  let characters = 0
  let runs = 0
  let differences = 0
  // start tags by attribute count (index 64: 64 or more), from the reader's events
  const histogram = new Array<number>(65).fill(0)
  // progress: one file per iteration
  for (const path of dirs.flatMap(files)) {
    const bytes = new Uint8Array(readFileSync(path))
    if (!(bytes[0] === 0x50 && bytes[1] === 0x4B)) continue
    const archive = open(bytes, limits)
    if (Result.isFailure(archive)) continue
    zips++
    // progress: one entry per iteration
    for (const entry of archive.success.entries) {
      if (!/\.(xml|rels)$/i.test(entry.name)) continue
      const pieces = await readerPieces(archive.success.read(entry, "differential"))
      if (pieces === undefined) {
        unread++
        continue
      }
      parts++
      const text = pieces.join("")
      characters += text.length
      // progress: k increases by its match's length; a start tag's attributes are counted by its '="' and "='" pairs
      for (const tag of text.matchAll(/<[^!?/][^>]*>/g)) {
        const count = (tag[0].match(/=\s*["']/g) ?? []).length
        histogram[Math.min(64, count)]!++
      }
      const splits: Array<readonly [string, Iterable<string>]> = [
        ["reader", pieces],
        ["1k", fixed(text, 1024)],
        ["random", [...randomPieces(text, next)]]
      ]
      // progress: one split per iteration (3)
      for (const [split, list] of splits) {
        const materialized = [...list]
        // progress: one handler mode per iteration (4)
        for (const mode of ["events", "reader", "details", "skipRoot"] as const) {
          runs++
          const found = differ(materialized, limits, mode)
          if (found !== undefined) {
            differences++
            console.log(JSON.stringify({ path, part: entry.name, split, mode, found }))
          }
        }
      }
    }
  }
  const tags = histogram.reduce((a, b) => a + b, 0)
  const over = (n: number) => histogram.slice(n + 1).reduce((a, b) => a + b, 0)
  console.log(JSON.stringify({
    mode: "corpus",
    zips,
    parts,
    unread,
    characters,
    runs,
    differences,
    startTags: tags,
    startTagsOver8Attributes: over(8),
    startTagsOver16Attributes: over(16),
    startTagsOver32Attributes: over(32),
    mostAttributes: histogram.findLastIndex((n) => n > 0)
  }))
  return differences
}

const fuzz = (cases: number, seed: number) => {
  let differences = 0
  let shown = 0
  fc.check(
    fc.property(DOCUMENT, CUTS, fc.option(LIMITS, { nil: undefined }), HANDLER_MODE, (doc, cuts, small, mode) => {
      const l = small ?? limits
      // progress: two runs (whole, split)
      for (const pieces of [[doc], splitAt(doc, cuts)]) {
        const found = differ(pieces, l, mode)
        if (found !== undefined) {
          differences++
          if (shown++ < 20) console.log(JSON.stringify({ doc, pieces, limits: small, mode, found }))
        }
      }
      return true
    }),
    { numRuns: cases, seed }
  )
  console.log(JSON.stringify({ mode: "fuzz", cases, seed, runs: 2 * cases, differences }))
  return differences
}

const [command, ...rest] = process.argv.slice(2)
const differences = command === "corpus"
  ? await corpus(rest)
  : command === "fuzz"
  ? fuzz(Number(rest[0] ?? 1_000_000), Number(rest[1] ?? 1))
  : (console.error("usage: node scripts/xml-differential.ts corpus DIR... | fuzz [CASES] [SEED]"), 2)
process.exit(differences === 0 ? 0 : 1)
