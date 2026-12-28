/**
 * Opening a zip package workbook (XLSX, XLSB): the walk both formats share,
 * from the package relationships to a `Workbook`. A format gives its part
 * readers (`PackageFormat`); this module finds the workbook part, reads the
 * styles and defined names, resolves each sheet to its part once, at open,
 * and builds the workbook from one source per sheet. The shared strings are
 * read later, once per workbook, when a sheet's rows are first read: opening
 * a workbook, listing its sheets or reading their details never reads them.
 *
 * @internal
 */
import { Effect, Stream } from "effect"
import { MalformedFile, type SpreadsheetError } from "../SpreadsheetError.ts"
import type { Limits } from "../SpreadsheetLimits.ts"
import type { DefinedName, Row, SheetDetails, Visibility, Workbook } from "../Workbook.ts"
import { type CellStyles, NO_STYLES } from "./numFmt.ts"
import { KEPT_LAYOUT_ELEMENTS, type KeptLayout } from "./sheet/layout.ts"
import { lookup, type Named, packageRels, partRels, readers, type Rels } from "./opc.ts"
import { fromSources, type SheetSource } from "./workbook.ts"
import type { Archive, LocatedEntry } from "./zip/archive.ts"

/** A `MalformedFile` maker for one package format. */
export const malformedIn = (format: "xlsx" | "xlsb") => (reason: string, part?: string, offset?: number) =>
  new MalformedFile({
    format,
    reason,
    ...(part === undefined ? {} : { part }),
    ...(offset === undefined ? {} : { offset })
  })

/** A sheet as the workbook part lists it. */
export interface SheetEntry {
  readonly name: string
  readonly visibility: Visibility
  /** The relationship that leads to the sheet's part. */
  readonly relationshipId: string | undefined
}

/**
 * A sheet's visibility from its state: XLSX's `state` attribute
 * (`hidden`, `veryHidden`) or XLSB's code (1 hidden, 2 very hidden).
 * Anything else is visible.
 */
export const sheetVisibility = (state: string | number | undefined): Visibility =>
  state === "hidden" || state === 1 ? "hidden" : state === "veryHidden" || state === 2 ? "veryHidden" : "visible"

/** What a sheet's rows are read with, besides its bytes. */
export interface SheetContext {
  readonly part: string
  readonly strings: ReadonlyArray<string> | undefined
  readonly styles: CellStyles
  readonly date1904: boolean
  readonly limits: Limits
}

/**
 * A package format's own part readers. `readWorkbook`, `readStyles` and
 * `definedNames` run at open, so their errors fail the open. `readStrings`
 * runs once, with the open's limits and reader, when the first rows of any
 * sheet are read: its error fails that read, and every later rows read
 * fails the same way, while the open and sheet details still succeed.
 */
export interface PackageFormat<W extends { readonly sheets: ReadonlyArray<SheetEntry>; readonly date1904: boolean }> {
  readonly format: "xlsx" | "xlsb"
  readonly malformed: (reason: string, part?: string) => MalformedFile
  readonly readWorkbook: (archive: Archive, entry: LocatedEntry, limits: Limits) => Effect.Effect<W, SpreadsheetError>
  readonly readStrings: (archive: Archive, entry: LocatedEntry, limits: Limits) => Effect.Effect<ReadonlyArray<string>, SpreadsheetError>
  readonly readStyles: (archive: Archive, entry: LocatedEntry, limits: Limits) => Effect.Effect<CellStyles, SpreadsheetError>
  /** The defined names, read after the styles; `rels` are the workbook part's. */
  readonly definedNames: (
    workbook: W,
    rels: Rels,
    archive: Archive,
    limits: Limits
  ) => Effect.Effect<ReadonlyArray<DefinedName>, SpreadsheetError>
  /** `keep` gets the sheet's layout once a run has read the whole part without an error (`LayoutTap`), unless the tap gave up. */
  readonly rows: (
    bytes: Stream.Stream<Uint8Array, SpreadsheetError>,
    context: SheetContext,
    keep: (layout: KeptLayout) => void
  ) => Stream.Stream<Row, SpreadsheetError>
  readonly details: (
    bytes: Stream.Stream<Uint8Array, SpreadsheetError>,
    part: string,
    limits: Limits
  ) => Effect.Effect<SheetDetails, SpreadsheetError>
}

/**
 * Where a sheet's cells are, resolved once at open: its worksheet part, a
 * worksheet part the package lacks, no cells at all (a chart, dialog or
 * macro sheet), or why it can't be read.
 */
type SheetPart =
  | { readonly _tag: "Part"; readonly entry: LocatedEntry }
  | { readonly _tag: "Missing"; readonly name: string }
  | Extract<SheetSource, { readonly _tag: "NoCells" | "Broken" }>

const NO_CELLS: SheetSource = { _tag: "NoCells" }

/**
 * The most layout elements the sheets of one workbook keep together
 * (`LayoutTap` keeps at most `KEPT_LAYOUT_ELEMENTS` per sheet): a sheet
 * whose layout would take the workbook past it keeps nothing, and its
 * details read its part again.
 */
export const KEPT_WORKBOOK_ELEMENTS = 16 * KEPT_LAYOUT_ELEMENTS

/** Whether two limits are the same, field by field. */
const sameLimits = (a: Limits, b: Limits): boolean => {
  if (a === b) return true
  const keys = Object.keys(a) as Array<keyof Limits>
  return keys.length === Object.keys(b).length && keys.every((key) => a[key] === b[key])
}

/** A copy of `details`, so callers never share its arrays or ranges. */
const copyDetails = (details: SheetDetails): SheetDetails => ({
  hiddenColumns: details.hiddenColumns.map((span) => ({ ...span })),
  merges: details.merges.map((range) => ({ ...range })),
  ...(details.dimension === undefined ? {} : { dimension: { ...details.dimension } })
})

/**
 * Where each format keeps its workbook part when the package relationships
 * name none (or there are none).
 */
export const fixedWorkbook = { xlsx: "xl/workbook.xml", xlsb: "xl/workbook.bin" } as const

/**
 * The workbook part of a package: the target of the package's
 * `officeDocument` relationship, else `fallback`. It may be missing from the
 * archive; reading the workbook then fails.
 */
export const workbookPart = (archive: Archive, fallback: string, limits: Limits): Effect.Effect<Named, SpreadsheetError> =>
  Effect.map(packageRels(archive, limits), (rels) => rels.named("officeDocument") ?? lookup(archive, fallback))

/**
 * Opens the workbook of a package from its workbook part (`workbookPart`):
 * the part, its relationships, styles and defined names, and one source per
 * sheet. The shared strings are read on the first rows read of any sheet,
 * once. A sheet whose part is missing or can't be named still opens;
 * reading it fails.
 */
export const readPackage = <W extends { readonly sheets: ReadonlyArray<SheetEntry>; readonly date1904: boolean }>(
  archive: Archive,
  workbookTarget: Named,
  limits: Limits,
  f: PackageFormat<W>
): Effect.Effect<Workbook, SpreadsheetError> =>
  Effect.gen(function*() {
    if (workbookTarget._tag === "Missing") return yield* f.malformed(`workbook part ${workbookTarget.name} is missing`)
    const workbookEntry = workbookTarget.entry
    const workbook = yield* f.readWorkbook(archive, workbookEntry, limits)
    const rels = yield* partRels(archive, workbookEntry, limits)
    const broken = (reason: string): SheetPart => ({ _tag: "Broken", error: f.malformed(reason, workbookEntry.name) })

    const sheetPart = (sheet: SheetEntry): SheetPart => {
      const rel = sheet.relationshipId === undefined ? undefined : rels.byId(sheet.relationshipId)
      if (rel === undefined) return broken(`sheet ${JSON.stringify(sheet.name)} has no part`)
      const target = rel.target
      if (target._tag === "External") return broken(`sheet ${JSON.stringify(sheet.name)} has an external target`)
      if (target._tag === "Invalid") return broken(`sheet ${JSON.stringify(sheet.name)} has a bad target: ${target.reason}`)
      if (rel.kind !== "worksheet") return NO_CELLS
      return target
    }
    const sheets = workbook.sheets.map((sheet) => ({ sheet, part: sheetPart(sheet) }))

    const stringsEntry = rels.part("sharedStrings")
    const stylesEntry = rels.part("styles")
    // Read on the first rows read of any sheet, with the open's limits and
    // reader (`readStrings` reads as `readers.open`), and kept for the
    // workbook's life. A failure is kept too, so every rows read fails the
    // same way; an interrupted read is not kept and starts again next time,
    // suspended so each run fills a list of its own.
    const strings: Effect.Effect<ReadonlyArray<string> | undefined, SpreadsheetError> = stringsEntry === undefined
      ? Effect.undefined
      : yield* Effect.cached(Effect.suspend(() => f.readStrings(archive, stringsEntry, limits)))
    const styles: CellStyles = stylesEntry === undefined ? NO_STYLES : yield* f.readStyles(archive, stylesEntry, limits)
    const definedNames = yield* f.definedNames(workbook, rels, archive, limits)

    // Each sheet reads its part as its own reader: reading it again is free,
    // and sheets that share a part (Excel never writes this) each pay for it.
    // The layout elements the sheets keep, together (KEPT_WORKBOOK_ELEMENTS).
    let keptElements = 0
    const sourceOf = (part: SheetPart, index: number): SheetSource => {
      switch (part._tag) {
        case "NoCells":
        case "Broken":
          return part
        case "Missing":
          return { _tag: "Broken", error: f.malformed(`sheet part ${part.name} is missing`, workbookEntry.name) }
        case "Part": {
          const entry = part.entry
          const reader = readers.sheet(index)
          // The layout the last rows run that read the whole part without an
          // error kept, with the limits it ran under. A details call with the
          // same limits gives it instead of reading the part again, and gives
          // what that read would: the rows run read the same bytes (an entry's
          // bytes don't change, and a re-read by this reader costs no inflate
          // budget and skips the checked CRC-32) through the same tokenizer or
          // record splitter, with the same limits; and those check skipped
          // content (the cells the details pass skips) as they do read content.
          // The details pass meets the same layout elements in the same order
          // (the XLSX rules table and the XLSB scope are shared), and the rows
          // run handed each to the details pass's own code (`LayoutTap`), none
          // of which failed. So the only errors the details pass can find, in
          // the part, a layout element, or at its end, are ones the rows run
          // would have found first. Kept for the workbook's life, or until a
          // later complete run replaces it: at most KEPT_LAYOUT_ELEMENTS
          // elements' spans and merges, and KEPT_WORKBOOK_ELEMENTS over all
          // sheets.
          let kept: { readonly limits: Limits; readonly layout: KeptLayout } | undefined
          const keep = (limits: Limits) => (layout: KeptLayout): void => {
            const total = keptElements - (kept?.layout.elements ?? 0) + layout.elements
            if (total > KEPT_WORKBOOK_ELEMENTS) return
            keptElements = total
            kept = { limits, layout }
          }
          return {
            _tag: "Cells",
            rows: (effective) =>
              Stream.unwrap(Effect.map(strings, (strings) =>
                f.rows(archive.read(entry, reader, effective), {
                  part: entry.name,
                  strings,
                  styles,
                  date1904: workbook.date1904,
                  limits: effective
                }, keep(effective)))),
            details: (effective) => {
              const found = kept
              if (found !== undefined && sameLimits(found.limits, effective)) return Effect.sync(() => copyDetails(found.layout.builder.result()))
              return f.details(archive.read(entry, reader, effective), entry.name, effective)
            }
          }
        }
      }
    }

    return fromSources({
      format: f.format,
      sheets: sheets.map(({ sheet, part }, index) => ({ name: sheet.name, visibility: sheet.visibility, source: sourceOf(part, index) })),
      definedNames,
      limits
    })
  })
