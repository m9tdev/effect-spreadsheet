/**
 * The workbook globals substream of a BIFF8 or BIFF5 workbook stream: sheet
 * list (BOUNDSHEET), code page, date system, number formats (FORMAT) and
 * cell styles (XF), the shared-string table (SST with CONTINUE), defined
 * names (NAME with EXTERNSHEET and SUPBOOK) and encryption (FILEPASS).
 *
 * The walk reads records from the first BOF to its EOF; every record
 * advances the reader. It is a generator driven by `drive`, which yields to
 * the event loop after at most `BATCH_RECORDS` records, CONTINUEs or
 * strings or about `BATCH_BYTES` bytes of them, so a file that is nearly
 * all globals (format, style or name floods, a huge SST) doesn't block it.
 * Limits: sheets (and VB modules), defined names, shared strings, string
 * lengths, and the SST's and each SUPBOOK's total size
 * (maxDecompressedBytes).
 *
 * @internal
 */
import { absurd, Effect, Result } from "effect"
import { Encrypted, LimitExceeded, MalformedFile, type SpreadsheetError, UnsupportedFormat } from "../../SpreadsheetError.ts"
import type { Limits } from "../../SpreadsheetLimits.ts"
import type { DefinedName } from "../../Workbook.ts"
import { type CharsRun, compressed, readRichString, RecordCursor, utf16 } from "../biff/cursor.ts"
import { type BiffRecord, BOF_BIFF5_8, CONTINUE, EOF, RecordReader, readBof } from "../biff/records.ts"
import { FixedReader } from "../binary/layout.ts"
import { type Meter, WorkMeter } from "../meter.ts"
import { addFormat, cellStyles, type CellStyles, type NumberFormat } from "../numFmt.ts"
import { areaText, BIFF8_GRID, cellText, sheetPrefix } from "../refText.ts"
import { uniqueSheetNames } from "../sheetNames.ts"
import { drive, type Turn, type Walk } from "../walk.ts"
import { type DefinedNameEntry, toDefinedNames } from "../workbook.ts"
import { codepageLabel, readString, type Text, textDecoder } from "./fields.ts"
import { BATCH_CELLS, BATCH_RECORDS } from "./sheet.ts"

const BOUNDSHEET = 0x0085
const CODEPAGE = 0x0042
const DATEMODE = 0x0022
const FORMAT = 0x041E
const XF = 0x00E0
const SST = 0x00FC
const FILEPASS = 0x002F
const NAME = 0x0018
const EXTERNSHEET = 0x0017
const SUPBOOK = 0x01AE

/*
 * The declared minimum lengths of the fixed fields each record is read
 * with (MS-XLS 2.4): a record is checked once against its minimum, then its
 * fields are read without a check each. Strings after them check their own.
 */
/** CODEPAGE, DATEMODE: one u16. */
const U16_RECORD_MIN = 2
/** BOUNDSHEET: lbPlyPos u32, hsState u8, dt u8, then the name. */
const BOUNDSHEET_MIN = 6
/** FORMAT: ifmt u16, then the format code. */
const FORMAT_MIN = 2
/** XF: ifnt u16, ifmt u16 (the rest isn't read). */
const XF_MIN = 4
/** SUPBOOK: ctab u16, then a marker u16 and nothing else (this workbook, add-ins), or the path and sheet names. */
const SUPBOOK_CTAB = 2
const SUPBOOK_MARKER_LENGTH = 4
/** SST: cstTotal u32, cstUnique u32, then the strings. */
const SST_HEADER = 8
/** EXTERNSHEET: cXTI u16, then 6-byte XTIs (iSupBook, itabFirst, itabLast: u16 each). */
const EXTERNSHEET_COUNT = 2
const XTI_SIZE = 6
/**
 * NAME: grbit u16, chKey u8, cch u8, cce u16, reserved u16, itab u16,
 * 4 reserved bytes, then the name's option byte (its characters and the
 * formula follow).
 */
const NAME_HEADER = 15
/** A name formula of one PtgRef3d / PtgRefErr3d: ptg u8, ixti u16, row u16, column u16. */
const REF3D_LENGTH = 7
/** A name formula of one PtgArea3d / PtgAreaErr3d: ptg u8, ixti u16, rows u16 x2, columns u16 x2. */
const AREA3D_LENGTH = 11

export type SheetKind = "worksheet" | "macrosheet" | "chartsheet" | "other"

/**
 * Where a sheet's records are: its substream, which ends at `end` (the next
 * substream's offset, in offset order whatever the BOUNDSHEET order, or the
 * stream's end; substreams don't overlap, so all sheets together read the
 * stream at most once), or `Broken` when its offset is no substream start
 * (see `substreams`): reading that sheet fails with `error`, while the
 * workbook and its other sheets still read.
 */
export type SheetStart =
  | { readonly _tag: "Substream"; readonly end: number }
  | { readonly _tag: "Broken"; readonly error: MalformedFile }

export interface SheetEntry {
  readonly name: string
  readonly visibility: "visible" | "hidden" | "veryHidden"
  /** Offset of the sheet's BOF in the workbook stream, as its BOUNDSHEET gives it. */
  readonly offset: number
  readonly start: SheetStart
  readonly kind: SheetKind
}

export interface Globals {
  readonly biff8: boolean
  readonly text: Text
  readonly date1904: boolean
  readonly sheets: ReadonlyArray<SheetEntry>
  /** Number formats by XF index (a cell's `ixfe`). */
  readonly styles: CellStyles
  /**
   * The shared-string table (the last SST), checked but not decoded: its
   * strings are decoded with the first rows that need them (`decodeSst`).
   * None in BIFF5, or without an SST.
   */
  readonly sst: SstPlace | undefined
  /** The defined names (`scope` only when the name is local to a sheet). */
  readonly definedNames: ReadonlyArray<DefinedName>
}

/** `StringSpans.info`: the character count (u16), then these flags. */
const SPAN_WIDE = 0x10000
const SPAN_DIRECT = 0x20000

/**
 * Where the strings with characters the globals walk checked are, for
 * their decode: one entry each (at most maxSharedStrings), with its index
 * among all the SST's strings; the empty ones between them have no entry,
 * their text is "". A string whose characters are one run of bytes in one
 * segment has that run's offset in the stream, its count and width; one
 * over a CONTINUE has the offset of its header in the SST's data (as
 * `RecordCursor.consumed` counts it), to be read again from there.
 */
export class StringSpans {
  /** Each entry's string (its index in the SST), place and `SPAN_` info. */
  index = new Uint32Array(64)
  pos = new Uint32Array(64)
  info = new Uint32Array(64)
  length = 0

  push(index: number, pos: number, info: number): void {
    if (this.length === this.pos.length) {
      this.index = grown(this.index)
      this.pos = grown(this.pos)
      this.info = grown(this.info)
    }
    this.index[this.length] = index
    this.pos[this.length] = pos
    this.info[this.length++] = info
  }
}

/** `array` copied into one twice its size. */
const grown = (array: Uint32Array<ArrayBuffer>): Uint32Array<ArrayBuffer> => {
  const out = new Uint32Array(array.length * 2)
  out.set(array)
  return out
}

/**
 * Where an SST and its CONTINUEs are (a cursor over them reads the same
 * bytes again), and the strings the globals walk checked (`spans`): as
 * many as it declares (within maxSharedStrings), or fewer when its data
 * ends first. Those are the strings a cell can refer to.
 */
export interface SstPlace {
  readonly record: { readonly offset: number; readonly data: Uint8Array }
  /** Where the SST's CONTINUEs end (the cursor's `end`). */
  readonly end: number
  readonly count: number
  readonly spans: StringSpans
  /** The strings, when the open decoded them (a small SST, see `SMALL_SST`): then `spans` is empty. */
  readonly decoded: ReadonlyArray<string> | undefined
}

/** A string longer than maxStringLength: `actual` is its character count. */
const tooLong = (limits: Limits, actual: number) => new LimitExceeded({ limit: "maxStringLength", max: limits.maxStringLength, actual })

const malformed = (reason: string, offset?: number) =>
  new MalformedFile({ format: "xls", part: "workbook globals", reason, ...(offset === undefined ? {} : { offset }) })

/** Built-in defined names (NAME with fBuiltin): one character code each (MS-XLS 2.5.164 Lbl). */
const BUILTIN_NAMES = [
  "Consolidate_Area", "Auto_Open", "Auto_Close", "Extract", "Database", "Criteria", "Print_Area",
  "Print_Titles", "Recorder", "Data_Form", "Auto_Activate", "Auto_Deactivate", "Sheet_Title", "_FilterDatabase"
]

/**
 * A SUPBOOK record: the workbook itself, an add-in's functions, or an
 * external workbook (or DDE/OLE link). `link` numbers the external ones
 * from 1, in record order, as XLSX numbers its external links (`[1]`).
 */
type Book =
  | { readonly kind: "self" }
  | { readonly kind: "addin" }
  | { readonly kind: "external"; readonly link: number; readonly sheets: ReadonlyArray<string> }

const SELF: Book = { kind: "self" }

/** An EXTERNSHEET entry (XTI): a SUPBOOK and a range of its sheets. */
interface Xti {
  readonly book: number
  readonly first: number
  readonly last: number
}

/**
 * The formula of a defined name, for the forms names usually take: a
 * single 3-D reference or area, written as Excel writes it in XLSX
 * (`Sheet!$A$1`, `'My Sheet'!$A$1:$B$2`, `Jan:Mar!$A$1`, `[1]Data!$A:$A`).
 * A reference to a deleted or missing sheet gives `#REF!$A$1`; one to
 * deleted cells (PtgRefErr3d, PtgAreaErr3d) `Sheet!#REF!`, or `#REF!` when
 * its sheet is gone too; one whose
 * EXTERNSHEET entry is missing gives `""`, like anything else (formulas
 * aren't decompiled). With no SUPBOOK at all (writers that leave it out),
 * the entries of SUPBOOK 0 are taken to point at this workbook.
 */
const nameFormula = (
  reader: FixedReader,
  rgce: Uint8Array,
  xtis: ReadonlyArray<Xti>,
  books: ReadonlyArray<Book>,
  sheetNames: ReadonlyArray<string>
): string => {
  const prefix = (ixti: number): string | undefined => {
    const xti = xtis[ixti]
    if (xti === undefined) return undefined
    const book = books.length === 0 && xti.book === 0 ? SELF : books[xti.book]
    if (book === undefined || book.kind === "addin") return "#REF!"
    const names = book.kind === "self" ? sheetNames : book.sheets
    const first = names[xti.first]
    const last = names[xti.last]
    if (first === undefined || last === undefined || xti.last < xti.first) return "#REF!"
    return sheetPrefix(book.kind === "self" ? "" : `[${book.link}]`, xti.first === xti.last ? [first] : [first, last])
  }
  // only a formula of exactly one of these tokens is read: its length is the token's
  const f = reader.fixed(rgce, REF3D_LENGTH)
  if (f === undefined) return ""
  const ptg = f.u8(0)
  if ((ptg === 0x3A || ptg === 0x5A || ptg === 0x7A) && rgce.length === REF3D_LENGTH) {
    const sheet = prefix(f.u16(1))
    return sheet === undefined ? "" : sheet + cellText(f.u16(3), f.u16(5))
  }
  if ((ptg === 0x3B || ptg === 0x5B || ptg === 0x7B) && rgce.length === AREA3D_LENGTH) {
    const sheet = prefix(f.u16(1))
    return sheet === undefined ? "" : sheet + areaText(f.u16(3), f.u16(5), f.u16(7), f.u16(9), BIFF8_GRID)
  }
  // PtgRefErr3d / PtgAreaErr3d: a reference whose cells were deleted
  if (
    ((ptg === 0x3C || ptg === 0x5C || ptg === 0x7C) && rgce.length === REF3D_LENGTH) ||
    ((ptg === 0x3D || ptg === 0x5D || ptg === 0x7D) && rgce.length === AREA3D_LENGTH)
  ) {
    const sheet = prefix(f.u16(1))
    return sheet === undefined ? "" : sheet === "#REF!" ? sheet : `${sheet}#REF!`
  }
  return ""
}

/** The part a sheet's errors name. */
export const sheetPart = (name: string): string => `sheet ${JSON.stringify(name)}`

/** A MalformedFile in the sheet `name`, at `offset` if given. */
const sheetError = (name: string, reason: string, offset?: number) =>
  new MalformedFile({ format: "xls", part: sheetPart(name), reason, ...(offset === undefined ? {} : { offset }) })

/**
 * Each sheet's substream (see `SheetStart`). A substream starts at a BOF
 * record past the globals (which end at `globalsEnd`), seen by a peek at
 * the offset's record type, not by a walk over the stream. A sheet whose
 * offset is past the stream, inside the globals, not at a BOF, or another
 * sheet's (the first in BOUNDSHEET order keeps it) is `Broken`: the same
 * records read once per sheet would let a small file make the reader walk
 * them many times, and an offset that is no start doesn't end the
 * substream before it. VB module offsets count as substream starts only
 * where they point at a BOF past the globals (they are often 0 or stale: a
 * module's code lives outside the workbook stream).
 */
const substreams = (
  stream: Uint8Array,
  globalsEnd: number,
  sheets: ReadonlyArray<Omit<SheetEntry, "start">>,
  modules: ReadonlyArray<number>
): Array<SheetEntry> => {
  const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength)
  const atBof = (offset: number) => offset + 4 <= stream.length && view.getUint16(offset, true) === BOF_BIFF5_8
  const owner = new Map<number, string>()
  const broken = (name: string, offset: number): MalformedFile | undefined => {
    if (offset + 4 > stream.length) return sheetError(name, `sheet offset ${offset} is outside the workbook stream`)
    if (offset < globalsEnd) {
      return sheetError(name, `sheet ${JSON.stringify(name)} starts at ${offset}, inside the workbook globals (which end at ${globalsEnd})`)
    }
    if (!atBof(offset)) return sheetError(name, "the sheet doesn't start with a BOF", offset)
    const other = owner.get(offset)
    if (other !== undefined) return sheetError(name, `sheets ${JSON.stringify(other)} and ${JSON.stringify(name)} both start at ${offset}`)
    owner.set(offset, name)
    return undefined
  }
  // progress: one sheet per iteration (at most maxSheets)
  const errors = sheets.map((sheet) => broken(sheet.name, sheet.offset))
  const unique = new Set(owner.keys())
  // progress: one module per iteration (bounded by the BOUNDSHEET records read)
  for (const offset of modules) {
    if (offset >= globalsEnd && atBof(offset)) unique.add(offset)
  }
  const starts = Float64Array.from(unique).sort()
  const ends = new Map<number, number>()
  // progress: k up to starts.length
  for (let k = 0; k < starts.length; k++) ends.set(starts[k]!, k + 1 < starts.length ? starts[k + 1]! : stream.length)
  return sheets.map((sheet, k) => {
    const error = errors[k]
    return { ...sheet, start: error === undefined ? { _tag: "Substream", end: ends.get(sheet.offset)! } : { _tag: "Broken", error } }
  })
}

/**
 * The walk's budget per turn (see `Turn`), in bytes: a record, CONTINUE,
 * string or defined name costs its bytes of data plus `UNIT`, so a turn
 * reads at most `BATCH_RECORDS` of them, or about `BATCH_BYTES` bytes of
 * their data. Records of up to 8 224 bytes each, and an SST or SUPBOOK of
 * up to `maxDecompressedBytes`, would otherwise make a turn of
 * `BATCH_RECORDS` of them cost megabytes of decoding.
 */
export const BATCH_BYTES = 16 * BATCH_CELLS

/** What a record, CONTINUE, string or defined name costs besides its bytes: `BATCH_RECORDS` of them fill a turn. */
const UNIT = BATCH_BYTES / BATCH_RECORDS

/**
 * An SST whose decode costs at most this (as `richStrings` counts it: each
 * string a step plus its bytes; one turn's budget) is decoded at open, as
 * it is checked: deferring it would save less than one turn, and cost the
 * deferral's own set-up on every read of a small workbook.
 */
export const SMALL_SST = BATCH_BYTES

/** A record the walk reads with its CONTINUEs. */
type ContinuedKind = "Sst" | "Supbook" | "ExternSheet" | "Name"

/** Part of the walk (see `Walk`): yields when the turn's budget is spent. */
type Steps<A> = Generator<void, A, void>

/**
 * What the globals walk gathers, and the steps it takes over the globals
 * substream, from the first BOF to its EOF (`records`). Every step (a
 * record, a run of CONTINUEs, a string) advances the record reader or a
 * string reader, and counts its cost on the turn.
 */
class GlobalsWalk {
  readonly stream: Uint8Array
  readonly reader: RecordReader
  readonly limits: Limits
  readonly turn: Turn
  /** Takes the work of classifying number formats. */
  readonly meter: Meter
  /** An SST costing at most this is decoded at open (`SMALL_SST`). */
  readonly smallSst: number
  biff8 = true
  text: Text
  date1904 = false
  readonly sheets: Array<Omit<SheetEntry, "start">> = []
  /** Offsets of VB module BOUNDSHEETs: not sheets, but they may start a substream. */
  readonly modules: Array<number> = []
  /** Custom number formats by id, classified as their FORMAT is read. */
  readonly custom = new Map<number, NumberFormat>()
  readonly xfFormats: Array<number> = []
  sst: SstPlace | undefined
  readonly names: Array<{ name: string; hidden: boolean; scope: number | undefined; rgce: Uint8Array }> = []
  readonly books: Array<Book> = []
  externalBooks = 0
  xtis: Array<Xti> = []
  /** Pointed at each record whose fixed fields are read. */
  private readonly fields = new FixedReader()

  constructor(stream: Uint8Array, limits: Limits, turn: Turn, meter: Meter, smallSst: number) {
    this.smallSst = smallSst
    this.stream = stream
    this.reader = new RecordReader(stream, "workbook globals")
    this.limits = limits
    this.turn = turn
    this.meter = meter
    this.text = { biff8: true, decoder: textDecoder("windows-1252"), maxLength: limits.maxStringLength }
  }

  /** Reads the workbook BOF. */
  start(): SpreadsheetError | undefined {
    const first = this.reader.next()
    if (first === undefined) return malformed("empty workbook stream")
    if (first instanceof MalformedFile) return first
    const bof = readBof(first)
    if (bof === undefined || bof.kind !== 0x0005) return malformed("the workbook stream doesn't start with a workbook BOF", 0)
    // BIFF5 writers put 0x0500 or another 0x05xx (e.g. 0x0580) here
    if (bof.version !== 0x0600 && (bof.version & 0xFF00) !== 0x0500) {
      return new UnsupportedFormat({ format: "xls", reason: `BIFF version 0x${bof.version.toString(16)} in a BIFF5/8 BOF` })
    }
    this.biff8 = bof.version === 0x0600
    this.text = { ...this.text, biff8: this.biff8 }
    return undefined
  }

  /**
   * The records after the BOF, up to the EOF: one step each, and an SST,
   * SUPBOOK, EXTERNSHEET or NAME goes on with its CONTINUEs and then its
   * strings or entries.
   */
  *records(): Steps<SpreadsheetError | undefined> {
    const { reader, biff8, turn } = this
    // progress: every iteration reads a record (the reader advances) and
    // goes on past its CONTINUEs, or returns
    for (;;) {
      const record = reader.next()
      if (record === undefined) return malformed("the workbook globals have no EOF")
      if (record instanceof MalformedFile) return record
      let cost = UNIT + 4 + record.data.length
      let continued: ContinuedKind | undefined
      switch (record.type) {
        case EOF:
          return undefined
        case FILEPASS:
          return new Encrypted({ format: "xls" })
        case SST:
          continued = "Sst"
          break
        case SUPBOOK:
          continued = "Supbook"
          break
        case EXTERNSHEET:
          continued = "ExternSheet"
          break
        case NAME:
          continued = "Name"
          break
        default: {
          const read = this.record(record)
          if (typeof read !== "number") return read
          cost += read
        }
      }
      if (turn.spend(cost)) yield
      // BIFF5 has no SST; its EXTERNSHEETs and NAMEs aren't read, so neither are its SUPBOOKs
      if (continued === undefined || !biff8) continue
      // most of these records have no CONTINUE: their cursor is made at once
      const segments = reader.peekType() === CONTINUE ? yield* this.continues(record) : new RecordCursor(this.stream, record, reader.offset)
      if (!(segments instanceof RecordCursor)) return segments
      // then an EXTERNSHEET or NAME is read whole, an SST's or SUPBOOK's strings in steps
      let failed: SpreadsheetError | undefined
      switch (continued) {
        case "ExternSheet":
          this.externSheet(segments)
          break
        case "Name":
          failed = this.name(segments)
          break
        case "Sst":
          failed = yield* this.readSst(record, segments)
          break
        case "Supbook":
          failed = yield* this.supbook(record, segments)
          break
        default:
          return absurd(continued)
      }
      if (failed !== undefined) return failed
    }
  }

  /**
   * Reads a record that isn't continued: its cost besides the record's own
   * (a FORMAT's code is scanned), or an error.
   */
  private record(record: BiffRecord): number | SpreadsheetError {
    const { limits, biff8 } = this
    const { data } = record
    switch (record.type) {
      case CODEPAGE: {
        // a cut CODEPAGE is ignored
        const f = this.fields.fixed(data, U16_RECORD_MIN)
        if (f !== undefined) this.text = { ...this.text, decoder: textDecoder(codepageLabel(f.u16(0))) }
        return 0
      }
      case DATEMODE: {
        // a cut DATEMODE means the 1900 system
        const f = this.fields.fixed(data, U16_RECORD_MIN)
        this.date1904 = f !== undefined && f.u16(0) === 1
        return 0
      }
      case BOUNDSHEET:
        return this.boundSheet(record) ?? 0
      case FORMAT: {
        // a cut FORMAT is ignored; a code over the limit is not
        const f = this.fields.fixed(data, FORMAT_MIN)
        if (f === undefined) return 0
        const id = f.u16(0)
        const code = readString(data, FORMAT_MIN, this.text, biff8 ? 2 : 1)
        if (code._tag === "TooLong") return tooLong(limits, code.count)
        if (code._tag !== "Ok") return 0
        // classified here (a later FORMAT with the same id wins); the scan
        // costs the code's length
        addFormat(this.custom, id, code.value, this.meter)
        return code.value.length
      }
      case XF: {
        // a cut XF still takes its index, with the General format
        const f = this.fields.fixed(data, XF_MIN)
        this.xfFormats.push(f === undefined ? 0 : f.u16(2))
        return 0
      }
      default:
        return 0
    }
  }

  /** A BOUNDSHEET: a sheet, or a VB module's offset. A cut one is MalformedFile. */
  private boundSheet(record: BiffRecord): SpreadsheetError | undefined {
    const { limits } = this
    const f = this.fields.fixed(record.data, BOUNDSHEET_MIN)
    if (f === undefined) return malformed("truncated BOUNDSHEET", record.offset)
    const offset = f.u32(0)
    const state = f.u8(4)
    const dt = f.u8(5)
    const name = readString(record.data, BOUNDSHEET_MIN, this.text, 1)
    if (name._tag === "TooLong") return tooLong(limits, name.count)
    if (name._tag === "Truncated") return malformed("truncated BOUNDSHEET", record.offset)
    if (dt === 6) {
      // a VB module, not a sheet; real workbooks have a few, so they share maxSheets' bound
      if (this.modules.length >= limits.maxSheets) {
        return new LimitExceeded({ limit: "maxSheets", max: limits.maxSheets, actual: this.modules.length + 1 })
      }
      this.modules.push(offset)
      return undefined
    }
    if (this.sheets.length >= limits.maxSheets) {
      return new LimitExceeded({ limit: "maxSheets", max: limits.maxSheets, actual: this.sheets.length + 1 })
    }
    this.sheets.push({
      name: name.value,
      visibility: (state & 0x03) === 1 ? "hidden" : (state & 0x03) === 2 ? "veryHidden" : "visible",
      offset,
      kind: dt === 0 ? "worksheet" : dt === 1 ? "macrosheet" : dt === 2 ? "chartsheet" : "other"
    })
    return undefined
  }

  /**
   * Moves past the CONTINUEs after `record` and checks them (all of them
   * together within maxDecompressedBytes), in runs of as many as the turn
   * has room for (one at least), each one step; then a cursor over the
   * record's data and theirs.
   */
  private *continues(record: BiffRecord): Steps<RecordCursor | SpreadsheetError> {
    const { reader, limits, turn } = this
    // progress: every run moves past at least one CONTINUE (one is next
    // when the walk comes here, and after a run that says "more"), or is
    // the last
    for (;;) {
      const before = reader.records
      const at = reader.offset
      const room = Math.max(1, Math.floor(turn.left / UNIT))
      const run = reader.continues(record, room, limits.maxDecompressedBytes, "maxDecompressedBytes")
      if (run !== "more" && run !== "done") return run
      const read = reader.records - before
      if (turn.spend(read * UNIT + reader.offset - at)) yield
      // the CONTINUEs end where the reader is: the cursor reads up to there
      if (run === "done") return new RecordCursor(this.stream, record, reader.offset)
    }
  }

  /**
   * An EXTERNSHEET (with its CONTINUEs): the XTIs, as many as declared and
   * present. A few hundred kilobytes at most (65 535 entries of 6 bytes),
   * all counted in the cost of its CONTINUEs.
   */
  private externSheet(segments: RecordCursor): void {
    const count = segments.has(EXTERNSHEET_COUNT) ? segments.u16() : 0
    this.xtis = []
    // progress: k up to count; each entry reads 6 of the bytes left
    for (let k = 0; k < count && segments.has(XTI_SIZE); k++) {
      this.xtis.push({ book: segments.u16(), first: segments.u16(), last: segments.u16() })
    }
  }

  /**
   * A NAME (with its CONTINUEs): its name and formula. One whose header,
   * name or formula is cut short is skipped. Name characters continued in a
   * CONTINUE start with their own option byte there, as other strings do.
   */
  private name(segments: RecordCursor): LimitExceeded | undefined {
    const { limits } = this
    if (!segments.has(NAME_HEADER)) return undefined
    const grbit = segments.u16()
    segments.u8() // keyboard shortcut
    const cch = segments.u8()
    const cce = segments.u16()
    segments.skip(2)
    const itab = segments.u16()
    segments.skip(4)
    const flags = segments.u8()
    if (cch > limits.maxStringLength) return tooLong(limits, cch)
    const chars = segments.chars(cch, (flags & 0x01) !== 0)
    if (chars._tag !== "Ok" || !segments.has(cce)) return undefined
    if (this.names.length >= limits.maxDefinedNames) {
      return new LimitExceeded({ limit: "maxDefinedNames", max: limits.maxDefinedNames, actual: this.names.length + 1 })
    }
    const rgce = new Uint8Array(cce)
    // progress: k up to cce, with at least cce bytes left
    for (let k = 0; k < cce; k++) rgce[k] = segments.u8()
    const builtin = (grbit & 0x20) !== 0
    const text = chars.value
    const name = builtin ? `_xlnm.${BUILTIN_NAMES[text.charCodeAt(0)] ?? text}` : text
    this.names.push({ name, hidden: (grbit & 0x01) !== 0, scope: itab > 0 ? itab - 1 : undefined, rgce })
    return undefined
  }

  /**
   * An SST (with its CONTINUEs): its strings, as many as declared and
   * present, checked (lengths, limits, where the data ends) and passed over
   * without decoding them; `decodeSst` decodes them later. Every error an
   * SST can give comes from here, at open.
   */
  private *readSst(record: BiffRecord, segments: RecordCursor): Steps<SpreadsheetError | undefined> {
    const { limits } = this
    if (!segments.has(SST_HEADER)) return malformed("truncated SST", record.offset)
    segments.u32() // total count
    const unique = segments.u32()
    if (unique > limits.maxSharedStrings) {
      return new LimitExceeded({ limit: "maxSharedStrings", max: limits.maxSharedStrings, actual: unique })
    }
    const spans = new StringSpans()
    const end = this.reader.offset
    // a small one is decoded now, with the same steps and checks
    const decoded = unique * UNIT + end - record.offset <= this.smallSst ? new Array<string>() : undefined
    const count = yield* richStrings(segments, unique, limits, this.turn, decoded ?? spans)
    if (typeof count !== "number") return count
    this.sst = { record, end, count, spans, decoded }
    return undefined
  }

  /**
   * A SUPBOOK (with its CONTINUEs): this workbook, an add-in's functions,
   * or an external workbook with its path and sheet names.
   */
  private *supbook(record: BiffRecord, segments: RecordCursor): Steps<SpreadsheetError | undefined> {
    const { limits } = this
    // this workbook and add-ins are exactly ctab + marker (4 bytes); an
    // external book's path can have a character count equal to a marker
    const head = record.data.length === SUPBOOK_MARKER_LENGTH ? this.fields.fixed(record.data, SUPBOOK_MARKER_LENGTH) : undefined
    const marker = head?.u16(2)
    if (marker === 0x0401 || marker === 0x3A01) {
      this.books.push(marker === 0x0401 ? SELF : { kind: "addin" })
      return undefined
    }
    const ctab = segments.has(SUPBOOK_CTAB) ? segments.u16() : 0
    const path = readRichString(segments, limits.maxStringLength) // the path's character count is the marker's place
    if (path._tag === "TooLong") return tooLong(limits, path.count)
    const sheets: Array<string> = []
    // without a path, no sheet names follow
    const read = yield* richStrings(segments, path._tag === "Truncated" ? 0 : ctab, limits, this.turn, sheets)
    if (typeof read !== "number") return read
    this.externalBooks++
    this.books.push({ kind: "external", link: this.externalBooks, sheets })
    return undefined
  }

}

/**
 * Reads up to `count` XLUnicodeRichExtendedStrings (an SST's, a SUPBOOK's
 * sheet names), one step each: fewer when the data ends first. Into a
 * list, each string is decoded; into `StringSpans`, the strings are checked
 * and passed over (`readRichString` with `decode` false), an empty one
 * kept as its text and where each other one is noted. How many were read, or the first one over maxStringLength.
 *
 * Both ways take the same steps over the same bytes: `decode` only says
 * whether the characters are turned into text, never where a read ends or
 * whether it fails. So decoding strings that were checked here before
 * (`decodeSst`) reads them all, and fails nowhere.
 */
function* richStrings(
  segments: RecordCursor,
  count: number,
  limits: Limits,
  turn: Turn,
  into: Array<string> | StringSpans
): Steps<number | LimitExceeded> {
  const spans = into instanceof StringSpans ? into : undefined
  const decode = spans === undefined
  /** Where the characters of the string just checked are (strings into spans only). */
  const run: CharsRun = { at: -1, count: 0, wide: false }
  let read = 0
  // progress: read grows by one per iteration, up to count, or the loop ends
  while (read < count) {
    const at = segments.consumed()
    const string = readRichString(segments, limits.maxStringLength, decode, decode ? undefined : run)
    if (string._tag === "TooLong") return tooLong(limits, string.count)
    if (string._tag === "Truncated") break
    if (spans === undefined) (into as Array<string>).push(string.value)
    else if (run.count > 0) {
      // an empty one's text is "", whatever its segments: nothing to note
      if (run.at >= 0) spans.push(read, run.at, run.count | (run.wide ? SPAN_WIDE : 0) | SPAN_DIRECT)
      else spans.push(read, at, 0)
    }
    read++
    if (turn.spend(UNIT + segments.consumed() - at)) yield
  }
  return read
}

/**
 * The globals walk (see `Walk`): the records up to the EOF, then the sheets'
 * substreams (sheet names made unique, `uniqueSheetNames`), the cell
 * styles and the defined names, one step each.
 */
function* globalsWalk(stream: Uint8Array, limits: Limits, turn: Turn, meter: Meter, smallSst: number): Walk<Globals, SpreadsheetError> {
  const walk = new GlobalsWalk(stream, limits, turn, meter, smallSst)
  const started = walk.start()
  if (started !== undefined) return Result.fail(started)
  const failed = yield* walk.records()
  if (failed !== undefined) return Result.fail(failed)
  const { sheets, xtis, books, custom } = walk
  const unique = uniqueSheetNames(sheets.map((s) => s.name))
  const ended = substreams(stream, walk.reader.offset, sheets.map((s, k) => ({ ...s, name: unique[k]! })), walk.modules)

  // a lookup per cell: the codes were classified as their FORMATs were read
  const styles = cellStyles(walk.xfFormats, walk.xfFormats.length, custom)
  const definedNames: Array<DefinedNameEntry> = []
  const sheetNames = ended.map((s) => s.name) // once, not per name
  const formulas = new FixedReader()
  // progress: k up to names.length (at most maxDefinedNames)
  for (let k = 0; k < walk.names.length; k++) {
    const n = walk.names[k]!
    const formula = nameFormula(formulas, n.rgce, xtis, books, sheetNames)
    definedNames.push({ name: n.name, formula, hidden: n.hidden, scope: n.scope })
    if (turn.spend(UNIT)) yield
  }
  return Result.succeed({
    biff8: walk.biff8,
    text: walk.text,
    date1904: walk.date1904,
    sheets: ended,
    styles,
    sst: walk.sst,
    definedNames: toDefinedNames(definedNames, sheets.length)
  })
}

/**
 * Reads the globals of a workbook stream (its first substream), driven in
 * turns of at most `BATCH_BYTES` of cost with a yield to the event loop
 * between them (`drive`). Each turn counts one batch on the work meter, and
 * the number formats classified count there too.
 */
export const readGlobals = (stream: Uint8Array, limits: Limits, smallSst = SMALL_SST): Effect.Effect<Globals, SpreadsheetError> =>
  Effect.flatMap(WorkMeter, (meter) => drive((turn) => globalsWalk(stream, limits, turn, meter, smallSst), BATCH_BYTES, "batches"))

/**
 * The strings of an SST the globals walk checked (`SstPlace`), decoded in
 * turns of at most `BATCH_BYTES` of cost with a yield to the event loop
 * between them (`drive`), each counting one batch on the work meter. It
 * decodes them from where the check at open noted them (`decodeInto`),
 * bytes that check read whole, so it can't fail: all `place.count`
 * strings decode.
 */
export const decodeSst = (stream: Uint8Array, place: SstPlace, limits: Limits): Effect.Effect<ReadonlyArray<string>> =>
  place.decoded !== undefined ? Effect.succeed(place.decoded) : drive((turn) => decodeWalk(stream, place, limits, turn), BATCH_BYTES, "batches")

function* decodeWalk(stream: Uint8Array, place: SstPlace, limits: Limits, turn: Turn): Walk<ReadonlyArray<string>, never> {
  const strings: Array<string> = []
  yield* decodeInto(stream, place, limits, turn, strings)
  return Result.succeed(strings)
}

/**
 * Decodes the strings the globals walk checked into `strings`, in order,
 * from where it noted them (`StringSpans`): the empty ones between and
 * after the noted ones are "". A string whose characters are one run of
 * bytes is that run decoded, as `RecordCursor.chars` decodes a run in one
 * segment; one over a CONTINUE is read again from its header by
 * `readRichString`, as the check read it. Each costs on the turn what it
 * cost the check, about; empty strings `EMPTY_PER_STEP` to a step.
 */
function* decodeInto(stream: Uint8Array, place: SstPlace, limits: Limits, turn: Turn, strings: Array<string>): Steps<void> {
  const { spans } = place
  /** Reads the strings over a CONTINUE, moving forward to each one's header. */
  const segments = new RecordCursor(stream, place.record, place.end)
  // progress: k up to spans.length (at most maxSharedStrings); the cursor only moves forward
  for (let k = 0; k < spans.length; k++) {
    // the empty strings before this one, if any (most strings have none)
    const index = spans.index[k]!
    if (strings.length < index) yield* emptyUpTo(strings, index, turn)
    const pos = spans.pos[k]!
    const info = spans.info[k]!
    let cost: number
    if ((info & SPAN_DIRECT) !== 0) {
      const wide = (info & SPAN_WIDE) !== 0
      const run = stream.subarray(pos, pos + (info & 0xFFFF) * (wide ? 2 : 1))
      strings.push(wide ? utf16.decode(run) : compressed(run))
      cost = run.length
    } else {
      segments.skip(pos - segments.consumed())
      const read = readRichString(segments, limits.maxStringLength)
      // always Ok: the check read these bytes the same way
      strings.push(read._tag === "Ok" ? read.value : "")
      cost = segments.consumed() - pos
    }
    if (turn.spend(UNIT + cost)) yield
  }
  if (strings.length < place.count) yield* emptyUpTo(strings, place.count, turn)
}

/** Empty strings a step of the decode holds: each is one store of "". */
const EMPTY_PER_STEP = 64

/** Adds empty strings to `strings` up to `length` of them, `EMPTY_PER_STEP` a step. */
function* emptyUpTo(strings: Array<string>, length: number, turn: Turn): Steps<void> {
  // progress: strings grows by at least one per pass, up to length
  while (strings.length < length) {
    const end = Math.min(length, strings.length + EMPTY_PER_STEP)
    // progress: strings grows by one per iteration, up to end
    while (strings.length < end) strings.push("")
    if (turn.spend(UNIT)) yield
  }
}

const NO_STRINGS: ReadonlyArray<string> = []

/**
 * The shared strings of a workbook: an effect that makes the effect giving
 * them, once per workbook. A small SST was decoded at open. A larger one
 * is decoded when first run (by `decodeSst`, in turns) and then kept,
 * through `Effect.cached`: concurrent first reads share one decode, and an
 * interrupted decode is not kept and starts again next time (each run
 * fills a list of its own).
 */
export const sharedStrings = (
  stream: Uint8Array,
  place: SstPlace | undefined,
  limits: Limits
): Effect.Effect<Effect.Effect<ReadonlyArray<string>>> => {
  if (place === undefined) return Effect.succeed(Effect.succeed(NO_STRINGS))
  if (place.decoded !== undefined) return Effect.succeed(Effect.succeed(place.decoded))
  return Effect.cached(decodeSst(stream, place, limits))
}
