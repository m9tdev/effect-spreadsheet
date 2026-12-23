/**
 * XML bytes -> tokenizer events. The encoding is UTF-8 unless the part
 * starts with a UTF-16 byte-order mark; invalid bytes are `MalformedFile`.
 * Multibyte characters split across chunks are carried over.
 *
 * @internal
 */
import type { Effect, Stream } from "effect"
import * as Result from "effect/Result"
import { MalformedFile, type SpreadsheetError } from "../../SpreadsheetError.ts"
import { drained, type PushDecoder, stopped } from "../decode.ts"
import type { Meter } from "../meter.ts"
import { TextInput } from "../text.ts"
import { type XmlHandler, type XmlLimits, XmlTokenizer } from "./tokenizer.ts"

/**
 * A part's text decoder: UTF-8, or UTF-16 after a UTF-16 byte-order mark.
 * Invalid bytes are the `MalformedFile` that `wrap` gets, with the byte
 * offset in the part of the first invalid UTF-8 sequence (UTF-16 errors
 * have no offset), and the text before it that wasn't returned yet.
 */
const xmlInput = <E>(part: string | undefined, wrap: (error: MalformedFile, before: string) => E): TextInput<E> =>
  new TextInput({
    detect: "bom-only",
    encoding: "utf-8",
    fatal: true,
    invalid: (offset, before) =>
      wrap(
        new MalformedFile({
          format: "xml",
          reason: "invalid text encoding",
          ...(part === undefined ? {} : { part }),
          ...(offset === undefined ? {} : { offset })
        }),
        before
      )
  })

/**
 * Decodes a part's bytes incrementally: UTF-8, or UTF-16 after a UTF-16
 * byte-order mark. Invalid bytes are `MalformedFile`, with the byte offset
 * in the part of the first invalid UTF-8 sequence (UTF-16 errors have no
 * offset).
 */
export const xmlText = (part: string | undefined): TextInput<MalformedFile> => xmlInput(part, (error) => error)

/**
 * The push decoder of an XML part: its bytes go through the text decoder,
 * then the tokenizer, which calls `handler` and hands its work to `meter`.
 * A step's error is the first one in the part: on invalid UTF-8, the text
 * before it is tokenized first, so what it completes is handled however
 * the bytes are split, and an error the tokenizer or the handler finds in
 * it comes before the encoding error. (In a UTF-16 part the text before
 * the invalid bytes in their piece is not tokenized: see `OnInvalid`.)
 */
export const xmlDecoder = (
  handler: XmlHandler,
  limits: XmlLimits,
  part: string | undefined,
  meter: Meter
): PushDecoder<never> => {
  const decoder = xmlInput(part, (error, before) => ({ error, before }))
  const tokenizer = new XmlTokenizer(handler, limits, part, meter)
  return {
    feed: (piece) => {
      const text = decoder.push(piece)
      return stopped(
        Result.isSuccess(text) ? tokenizer.feed(text.success) : (tokenizer.feed(text.failure.before) ?? text.failure.error)
      )
    },
    end: () => {
      const rest = decoder.end()
      return stopped(
        Result.isSuccess(rest)
          ? (tokenizer.feed(rest.success) ?? tokenizer.end())
          // as in feed; no result depends on it: `end` pushes no bytes, so
          // `before` is "" here unless the part is under 3 bytes (all still
          // held back), and then it is one character at most, which can
          // neither complete an element nor fail the tokenizer before its end
          : (tokenizer.feed(rest.failure.before) ?? rest.failure.error)
      )
    }
  }
}

/**
 * Tokenizes a byte stream with `handler`. Fails with the first error (from
 * the input stream, the decoder, the tokenizer or the handler). The
 * tokenizer hands its work to the work meter.
 */
export const parse = <E, R>(
  bytes: Stream.Stream<Uint8Array, E, R>,
  handler: XmlHandler,
  limits: XmlLimits,
  part?: string
): Effect.Effect<void, E | SpreadsheetError, R> => drained(bytes, (meter) => xmlDecoder(handler, limits, part, meter))
