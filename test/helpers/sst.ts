/**
 * The shared strings of an XLS workbook stream read two ways, to compare
 * them: as the reader decodes them (`readGlobals`, then `sharedStrings`:
 * a small SST decoded at open, a larger one from the places the open
 * noted), and by one walk that decodes every string with `readRichString`
 * as it reads it, as the reader did before it noted places.
 */
import { Effect, Result } from "effect"
import { readRichString, RecordCursor } from "../../src/internal/biff/cursor.ts"
import { readGlobals, sharedStrings, type SstPlace } from "../../src/internal/xls/globals.ts"
import type { Limits } from "../../src/SpreadsheetLimits.ts"

/**
 * The strings of the SST whose record and CONTINUEs `place` gives, by one
 * decoding walk, as the reader read them before: as many as the SST's
 * header declares, or up to where they stop. Only where the SST is comes
 * from `place`, not how many strings it holds.
 */
export const walkedStrings = (stream: Uint8Array, place: SstPlace, limits: Limits): Array<string> => {
  const segments = new RecordCursor(stream, place.record, place.end)
  segments.u32() // total count
  const unique = segments.u32()
  const out: Array<string> = []
  // progress: out grows by one per iteration, up to unique, or the loop ends
  while (out.length < unique) {
    const read = readRichString(segments, limits.maxStringLength)
    if (read._tag !== "Ok") break
    out.push(read.value)
  }
  return out
}

/** How the open split the strings: empty ones (kept as their text), one run of bytes each (`runs`), or over a CONTINUE (`continued`). */
export const spanKinds = (place: SstPlace): { readonly empty: number; readonly runs: number; readonly continued: number } => {
  let runs = 0
  // progress: k up to spans.length
  for (let k = 0; k < place.spans.length; k++) if ((place.spans.info[k]! & 0x20000) !== 0) runs++
  return { empty: place.count - place.spans.length, runs, continued: place.spans.length - runs }
}

export type Compared =
  | { readonly _tag: "NoSst" }
  | { readonly _tag: "OpenFailed"; readonly error: unknown }
  | {
    readonly _tag: "Compared"
    /** Decoded from the places the open noted (every SST deferred, however small). */
    readonly deferred: ReadonlyArray<string>
    /** As the reader gives them: a small SST decoded at open, a larger one deferred. */
    readonly decoded: ReadonlyArray<string>
    readonly walked: ReadonlyArray<string>
    readonly empty: number
    readonly runs: number
    readonly continued: number
  }

/**
 * Opens the globals of `stream` and reads its SST three ways: deferred
 * (`readGlobals` told to decode no SST at open), as the reader does, and
 * by the decoding walk (see the module's comment).
 */
export const compareSst = async (stream: Uint8Array, limits: Limits): Promise<Compared> => {
  const run = <A, E>(effect: Effect.Effect<A, E>) => Effect.runPromise(Effect.result(effect))
  const globals = await run(readGlobals(stream, limits, 0))
  if (Result.isFailure(globals)) return { _tag: "OpenFailed", error: globals.failure }
  const place = globals.success.sst
  if (place === undefined) return { _tag: "NoSst" }
  const deferred = await run(Effect.flatten(sharedStrings(stream, place, limits)))
  const opened = await run(Effect.flatMap(readGlobals(stream, limits), (g) => Effect.flatten(sharedStrings(stream, g.sst, limits))))
  if (Result.isFailure(deferred)) return { _tag: "OpenFailed", error: deferred.failure }
  if (Result.isFailure(opened)) return { _tag: "OpenFailed", error: opened.failure }
  return { _tag: "Compared", deferred: deferred.success, decoded: opened.success, walked: walkedStrings(stream, place, limits), ...spanKinds(place) }
}
