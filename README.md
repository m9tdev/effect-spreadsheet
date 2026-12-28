# effect-spreadsheet

Effect v4 library for reading spreadsheet files (CSV, XLSX, XLS, XLSB, ...) with its own pure-TypeScript parsers. Work in progress; see PLAN.md. Today CSV/delimited text, XLSX/XLSM, XLS (BIFF8 and BIFF5) and XLSB read; the other formats are detected and fail with `UnsupportedFormat`.

It runs in Node, workers and browsers, on web-standard APIs (in Node it also inflates small zip entries with Node's own zlib, which it reaches without an import). Every loop has a progress measure, every resource has a limit, and bad input fails with a typed `SpreadsheetError`.

## Usage

```ts
import { Effect, Stream } from "effect"
import { Spreadsheet, SpreadsheetLimits, Workbook } from "effect-spreadsheet"
import * as Csv from "effect-spreadsheet/csv"

// Any file: the format comes from the bytes, never from a file name.
const program = Effect.gen(function*() {
  const workbook = yield* Spreadsheet.read(bytes, { csv: { inferTypes: true } })
  console.log(workbook.format, workbook.sheets.map((s) => s.name))

  // Rows stream lazily, in bounded chunks; the event loop runs between them.
  const records = yield* Workbook.rows(workbook, 0).pipe(
    (rows) => Spreadsheet.toRecords(rows, { header: "first-row" }),
    Stream.runCollect
  )
  return records // [{ name: "ann", age: 31 }, ...]
}).pipe(
  // Tighter limits for this program (per-call `limits` options win over this).
  Effect.provide(SpreadsheetLimits.layer({ maxRows: 100_000 }))
)

// CSV straight from a byte stream (e.g. an upload), any chunking.
const rows = Csv.rows(Stream.fromReadableStream({ evaluate: () => body, onError: (e) => e }), { delimiter: ";" })
```

A `Row` is `{ index, hidden, cells }`; each cell is a tagged object
(`Empty | Text | Number | Boolean | Date | Error`) with its own `column`, plus
`formula` / `numFmt` when the file has them.

Sheet names are unique in a workbook, compared without case (as Excel compares them, and as
`Workbook.rows` and `Workbook.sheetDetails` look a name up), so every sheet can be found by
name. Files that break this keep all their sheets: the first sheet with a name keeps it, and a
later sheet with the same name in any case (in XLSX also after `_xHHHH_` decoding: `A` and
`_x0041_`) becomes `Name (2)`, or the first of `Name (3)`, `Name (4)`, ... that no other sheet
has. An XLSX sheet without a `name` becomes `Sheet<n>`, `n` its position (from 1), or the next
`Sheet<n>` that no other sheet has. Defined names keep their `scope` index; XLS and XLSB
defined names refer to a renamed sheet by its new name (XLSX formula text is kept as stored).

Errors: `UnsupportedFormat { format, reason }`, `MalformedFile { format, part?, offset?, reason }`,
`LimitExceeded { limit, max, actual }`, `Encrypted { format }`, `SheetNotFound { sheet }`,
`InvalidOption { option, reason }` (e.g. a bad delimiter, encoding label or records header).

Formats are typed by what can happen to them. `workbook.format` is a `ReadableFormat`
(`"csv"`, `"xlsx"`, `"xlsb"`, `"xls"`). `Spreadsheet.detectFormat` gives a `Format`: a
`ReadableFormat` or an `UnreadableFormat`, which names what was found (`"ods"`, `"cfb"`,
`"zip"`, `"pdf"`, `"unknown"`, ...). `UnsupportedFormat.format` is an `UnreadableFormat`, a
BIFF version that isn't read (`"biff2"`, `"biff3"`, `"biff4"`), or `"xls"` for an unknown BIFF
version in an XLS workbook stream. `MalformedFile.format` names the layer that found the
damage: a reader's format (`"csv"`, `"xlsx"`, `"xlsb"`, `"xls"`) or the layer under it (`"zip"`,
`"xml"`, `"cfb"`). `Encrypted.format` is `"xls"` (a password to open), `"xlsx"` (an encrypted
OOXML package in a compound file, XLSB too) or `"zip"` (an encrypted zip entry). A `switch`
over any of them can be exhaustive.

Bad input and bad reader options are typed errors; bad limits are not. A delimiter that isn't
one usable character, an unknown encoding label or a `toRecords` `header` other than
`"first-row"`, a row index or an array of names fails with `InvalidOption`, but a limit that
isn't a non-negative integer or `Infinity` (e.g. `maxRows: NaN`) is a defect (it dies), because
it would otherwise silently switch the check off.

`Spreadsheet.toRecords` takes its limits (`maxCellsPerSheet` for cells, `maxRecordFields` for
`defval` fills) from the context where the records are produced, plus its own `limits` option,
not from the workbook the rows were read from.

The bytes passed to `read` stay in use after it returns: the workbook keeps views of them, not
copies (XLSX and XLSB zip entries, a bare BIFF stream, and an XLS workbook stream laid out in consecutive
sectors of its compound file), and sheets are read from them when their rows are. Don't change
those bytes while the workbook is in use; pass a copy if the buffer is reused. A zip entry's
CRC-32 is checked only until one read of it has matched, so a later change to its bytes is not
caught by the CRC-32.

## CSV behaviour

- Encoding: a BOM (UTF-8, UTF-16LE/BE) always wins, even over a forced `encoding`, and is dropped; otherwise `"auto"` looks for UTF-16 by its NUL pattern in the first 4 KiB, else chooses at the first non-ASCII byte, wherever it is: UTF-8 if the 64 KiB from there are valid UTF-8, else windows-1252. An invalid byte after those 64 KiB is read as U+FFFD. Until those 64 KiB (or the end of the input) are read, their rows are held back, so a stream that fails there gives only the rows before them. `encoding` forces any `TextDecoder` label for input without a BOM.
- Delimiter: `delimiter` option, else an Excel `sep=X` first line, else sniffed among `,` `\t` `;` `|` (a count consistent across lines wins, then frequency).
- RFC 4180 quoting; LF / CRLF / CR line breaks; ragged rows; blank lines are empty rows; empty fields produce no cell.
- Lenient by default: text after a closing quote is appended (`"ab"c` → `abc`), an unterminated quote runs to end of input. `strict: true` makes both `MalformedFile`.
- `inferTypes` (default `false`): booleans (`true` and `false` in any ASCII case: `TRUE`, `True`), decimal numbers, Excel error literals. A number is an optional sign, an integer part without extra leading zeros (`0.5` is fine, `007` stays text), an optional fraction (`1.`, `.5`) and an optional exponent (`1e21`, `1E-3`), with at most 15 digits before the exponent, not counting zeros before the first non-zero digit (`0.000000000000001` is fine; `1000000000000000`, `1.000000000000000` and `1234567890123456e-10` stay text; `123456789012345e10` is a number), and a finite value (`1e999` stays text); `-0` becomes `0`, and so does any value that rounds to 0 as a double (`1e-999` and `-1e-400` become the Number `0`). Values with surrounding whitespace stay text (`" 1"`), and quoted values are inferred too (`"1"` gives the Number `1`). Error literals are case-sensitive and recognised only as `#NULL!`, `#DIV/0!`, `#VALUE!`, `#REF!`, `#NAME?`, `#NUM!`, `#N/A` and `#GETTING_DATA` (`#n/a` stays text). Never dates, `%`, currency, thousands separators, hex or formulas.

## XLSX behaviour

- `effect-spreadsheet/xlsx` (`Xlsx.read(bytes)`), or `Spreadsheet.read`, which detects XLSX/XLSM from the workbook part the package relationships name (`xl/workbook.xml`, or a part elsewhere by its content type). `.xlsm` reads like `.xlsx`; macros are ignored.
- The workbook part is found through the package relationships. `workbook.sheets` gives names and visibility (`visible`, `hidden`, `veryHidden`); `workbook.definedNames` the defined names (`name`, `formula` text, `scope` sheet index, `hidden`), as metadata only. `_xHHHH_` escapes are decoded in sheet names, defined names and their formula text.
- Sheets are read lazily: each `Workbook.rows` run inflates and parses that sheet as a stream, in bounded pieces. Hidden rows are emitted with `hidden: true`. Rows the file leaves out are not emitted (rows are sparse); nothing is sized by the declared dimension.
- The shared strings are read once per workbook, by the first `Workbook.rows` run of any sheet, never by the open or `Workbook.sheetDetails`. So a broken or over-limit shared-strings part doesn't fail the open: every `Workbook.rows` run fails with its error, while the sheet list and `Workbook.sheetDetails` still work.
- Values: shared, inline and formula strings are `Text` (`_xHHHH_` escapes decoded, phonetic runs skipped); booleans, error codes and numbers keep their type. A number whose number format shows a date or time is a `Date` (the wall-clock time as UTC, rounded to the millisecond, 1900 or 1904 date system), as is an ISO-dated cell (`t="d"`: without a zone the wall clock as UTC, with an offset the instant it names). Serials that are no real date (negative, past 9999-12-31, or the 1900 system's fictional 29 February 1900) stay numbers; the range and that day are checked after rounding to the millisecond, so `2958465.999999999` stays a number and `60.9999999999` is 1900-03-01 in the 1900 system. Cells without a value are `Empty`.
- `numFmt` is the number-format code for numbers and dates (built-in ids as ECMA-376 lists them; custom codes as written, `_x` escapes included, since `_` is padding syntax in a format code); `formula` is the formula text as stored (a shared formula only on its first cell). Formulas are not evaluated.
- Zip bombs: all entries of an archive share one inflate budget, `max(inflateFloorBytes, maxInflateRatio × archive size)` (64 MiB and 200 by default), never more than `maxDecompressedBytes` (1 GiB). Reading a sheet again doesn't spend the budget again, while two sheets that point at the same part each pay for what they read of it. Inflate limits given to `Workbook.rows` or `Workbook.sheetDetails` set that call's budget, counted against the same total; a lower one doesn't stop a re-read of bytes the sheet already inflated, as those aren't counted again.

## XLS behaviour

- `effect-spreadsheet/xls` (`Xls.read(bytes)`), or `Spreadsheet.read`, which detects an `.xls` from its compound file's workbook stream. BIFF8 (Excel 97-2003) and BIFF5 (Excel 5/95) workbooks read, also as a bare workbook stream. BIFF2, BIFF3 and BIFF4 files (Excel 2.x-4.x) fail with `UnsupportedFormat` naming the version (`biff2`, `biff3`, `biff4`).
- The same `Workbook` API as XLSX: `workbook.sheets` (names, visibility), `workbook.definedNames` (BIFF8; a single 3-D reference or area is written as Excel writes it in XLSX: `Sheet!$A$1`, `'My Sheet'!$A$1:$B$2`, `Jan:Mar!$A$1`, whole rows `$1:$2` and columns `$A:$C`, `[1]Sheet!$A$1` for an external workbook, `#REF!` forms for deleted sheets or cells; other formulas `""`), `Workbook.rows` (hidden rows flagged, never skipped; chart and macro sheets have no rows), `Workbook.sheetDetails` (hidden columns, merges, the declared DIMENSIONS).
- Values: shared strings and labels are `Text` (BIFF5 strings in the workbook's code page via `TextDecoder`; unknown code pages as windows-1252); numbers (NUMBER, RK, MULRK), booleans and error codes keep their type (NaN and infinities are `#NUM!` errors, unknown error codes `#N/A`); formula cells give their cached result (formula text isn't decompiled). Dates and `numFmt` work as in XLSX. Styled blanks are `Empty`.
- A password-protected workbook, or an encrypted OOXML package in a compound file, fails with `Encrypted`.
- A row's cells may come in several places (a row split apart, or rows out of order); they are merged in stream order. Each cell record out of its row's place costs an offset kept until the sheet's rows are emitted, so past `maxDisplacedRecords` (1 048 576) of them in one sheet the read fails with `LimitExceeded`.

## XLSB behaviour

- `effect-spreadsheet/xlsb` (`Xlsb.read(bytes)`), or `Spreadsheet.read`, which detects an `.xlsb` from the workbook part the package relationships name (`xl/workbook.bin`, or a part elsewhere by its content type). Macro-enabled workbooks read the same way; macros are ignored. XLSB files with hidden rows read like any other (they are why this project exists: a widely used JavaScript reader never finishes streaming them).
- The same `Workbook` API as XLSX and XLS: `workbook.sheets` (names, visibility), `workbook.definedNames` (a single 3-D reference or area written as Excel writes it in XLSX, as for XLS, with `[1]Sheet!$A$1` naming the sheet from the external link part; built-in names as `_xlnm.Print_Area`; other formulas `""`), `Workbook.rows` (hidden rows flagged, never skipped; chart, dialog and macro sheets have no rows), `Workbook.sheetDetails` (hidden columns, merges, the declared BrtWsDim). Names are UTF-16 text as stored: `_xHHHH_` is an XML escape, so it stays as written here.
- The shared strings are read as in XLSX: once, by the first `Workbook.rows` run of any sheet, so their errors fail the rows runs, not the open.
- Values: shared, inline and rich strings and a formula's string result are `Text`; numbers (real, RK, formula results), booleans and error codes keep their type (NaN and infinities are `#NUM!`, unknown error codes `#N/A`); the short cell records MS-XLSB defines (no column field) read too. Formula cells give their cached result (formulas are stored as tokens and aren't decompiled). Dates and `numFmt` work as in XLSX. Styled blanks are `Empty`.
- Each part is read as a stream of BIFF12 records in 64 KiB slices, with a yield to the event loop before each slice; a record over `maxRecordBytes` (4 MiB) fails with `LimitExceeded` from its header alone. The zip limits are XLSX's.

### Comparison with other readers

The test suite compares CSV results with a widely used JavaScript spreadsheet library as a
test-only oracle. The intended differences are listed in
[docs/csv-oracle-differences.md](https://github.com/m9tdev/effect-spreadsheet/blob/main/docs/csv-oracle-differences.md) (CSV reading) and
[docs/records-oracle-differences.md](https://github.com/m9tdev/effect-spreadsheet/blob/main/docs/records-oracle-differences.md) (`toRecords`) and
[docs/xlsx-oracle-differences.md](https://github.com/m9tdev/effect-spreadsheet/blob/main/docs/xlsx-oracle-differences.md) (XLSX) and
[docs/xls-oracle-differences.md](https://github.com/m9tdev/effect-spreadsheet/blob/main/docs/xls-oracle-differences.md) (XLS) and
[docs/xlsb-oracle-differences.md](https://github.com/m9tdev/effect-spreadsheet/blob/main/docs/xlsb-oracle-differences.md) (XLSB).
