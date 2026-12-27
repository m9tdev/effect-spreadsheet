/**
 * CRC-32 (IEEE 802.3, reflected polynomial 0xEDB88320), as used by zip.
 *
 * @internal
 */

/**
 * Lookup tables for "slicing by 16", in one flat array of 16 × 256 entries.
 * Table k sits at offset 256 * k: entry n is the CRC of byte n followed by
 * k zero bytes. Table 0 is the classic byte table. Sixteen bytes are folded
 * per step: byte j of a block goes through table 15 - j.
 *
 * The entries are kept as signed 32-bit integers (the same bits): the
 * folding only XORs and shifts them, and a load from an `Int32Array` is
 * always a 32-bit integer, where a `Uint32Array` entry of 2^31 or more is
 * not. Bun (JavaScriptCore) speculates on that: with a
 * `Uint32Array` the loop often stayed slow, from as fast as four bytes per
 * step to 8 times slower (a 110 MB part: 79 to 661 ms in Bun, against a
 * steady 43 with an `Int32Array`). Firefox runs it twice as fast too;
 * Node, Chromium and Bun's best case are unchanged.
 */
const T = (() => {
  const t = new Int32Array(16 * 256)
  // progress: n increases up to 256; k up to 8
  for (let n = 0; n < 256; n++) {
    let c = n
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1
    t[n] = c >>> 0
  }
  // progress: i increases up to 16 * 256; each entry extends the one 256 before it by a zero byte
  for (let i = 256; i < 16 * 256; i++) {
    const prev = t[i - 256]!
    t[i] = (t[prev & 0xFF]! ^ (prev >>> 8)) >>> 0
  }
  return t
})()

/** The initial running value. */
export const CRC32_START = 0xFFFFFFFF

/** Updates a running value with `bytes`. */
export const crc32Update = (running: number, bytes: Uint8Array): number => {
  const t = T
  let c = running
  const n = bytes.length
  let i = 0
  // progress: i increases by 16 up to n - 15
  for (; i + 16 <= n; i += 16) {
    c ^= bytes[i]! | (bytes[i + 1]! << 8) | (bytes[i + 2]! << 16) | (bytes[i + 3]! << 24)
    c = t[3840 + (c & 0xFF)]! ^ t[3584 + ((c >>> 8) & 0xFF)]! ^ t[3328 + ((c >>> 16) & 0xFF)]! ^
      t[3072 + (c >>> 24)]! ^
      t[2816 + bytes[i + 4]!]! ^ t[2560 + bytes[i + 5]!]! ^ t[2304 + bytes[i + 6]!]! ^ t[2048 + bytes[i + 7]!]! ^
      t[1792 + bytes[i + 8]!]! ^ t[1536 + bytes[i + 9]!]! ^ t[1280 + bytes[i + 10]!]! ^ t[1024 + bytes[i + 11]!]! ^
      t[768 + bytes[i + 12]!]! ^ t[512 + bytes[i + 13]!]! ^ t[256 + bytes[i + 14]!]! ^ t[bytes[i + 15]!]!
  }
  // progress: i increases up to n
  for (; i < n; i++) c = t[(c ^ bytes[i]!) & 0xFF]! ^ (c >>> 8)
  return c >>> 0
}

/** The final CRC from a running value. */
export const crc32Final = (running: number): number => (running ^ 0xFFFFFFFF) >>> 0

/** CRC-32 of `bytes`. */
export const crc32 = (bytes: Uint8Array): number => crc32Final(crc32Update(CRC32_START, bytes))
