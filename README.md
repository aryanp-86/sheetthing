# sheetthing

Read and write xlsx and ods spreadsheets as plain values.

sheetthing turns a spreadsheet file into rows of plain JavaScript values and back. It runs in browsers, web workers and Node 20.19 or later. It does not use the DOM or any Node-only API and it is ESM only

It handles values only. Formulas are never calculated, and styles, charts and images are not read or written.

## Install

```sh
npm install sheetthing
```

## Quick start

Read an xlsx file in Node and print every row.

```js
import { readFile } from "node:fs/promises";
import { readXlsx } from "sheetthing";

const workbook = readXlsx(await readFile("report.xlsx"));
for (const sheet of workbook.sheets) {
  console.log(sheet.name, sheet.hidden ? "(hidden)" : "");
  for (const row of sheet.rows) console.log(row);
}
```

Write a workbook as ods.

```js
import { writeFile } from "node:fs/promises";
import { writeOds } from "sheetthing";

const { bytes, warnings } = writeOds({
  sheets: [
    {
      name: "Sales",
      rows: [
        ["Item", "Qty", "Shipped on"],
        ["Chai", 3, { date: "2026-12-28" }],
      ],
      merges: [],
      hidden: false,
    },
  ],
});
await writeFile("sales.ods", bytes);
console.log(warnings);
```

Read a file chosen in the browser. The same code works inside a web worker, which keeps large files off the main thread.

```js
import { readXlsx } from "sheetthing";

const input = document.querySelector("input[type=file]");
input.addEventListener("change", async () => {
  const file = input.files[0];
  const workbook = readXlsx(new Uint8Array(await file.arrayBuffer()));
  console.log(workbook.sheets.map((sheet) => sheet.name));
});
```

## API

All four functions are synchronous and take or return a `Uint8Array`. A Node `Buffer` works as input.

### readXlsx(bytes, options?)

Reads an xlsx file and returns a `Workbook`. Pass `ReadOptions` to change the limits.

### readOds(bytes, options?)

Reads an ods file and returns a `Workbook`. It also accepts ods templates.

### writeXlsx(workbook)

Returns `{ bytes, warnings }`. See [Writing](#writing).

### writeOds(workbook)

Returns `{ bytes, warnings }`. See [Writing](#writing).

### Types

```ts
type Cell =
  | string
  | number
  | boolean
  | null
  | { date: string }
  | { error: string };
type Position = { row: number; col: number }; // zero-based
type Range = { start: Position; end: Position }; // inclusive
type Sheet = { name: string; rows: Cell[][]; merges: Range[]; hidden: boolean };
type Workbook = { sheets: Sheet[] };
type ReadOptions = {
  maxCells?: number;
  maxUnzippedBytes?: number;
  maxEntries?: number;
};
type WriteResult = { bytes: Uint8Array; warnings: string[] };
```

The package also exports the `CellDate` (`{ date: string }`) and `CellError` (`{ error: string }`) types.

`isDate(cell)` and `isError(cell)` narrow a `Cell` to `CellDate` and `CellError`.

```js
import { isDate, isError } from "sheetthing";

for (const cell of workbook.sheets[0].rows[0]) {
  if (isDate(cell)) console.log("date", cell.date);
  else if (isError(cell)) console.log("error", cell.error);
}
```

### DEFAULT_LIMITS

```js
{ maxCells: 5_000_000, maxUnzippedBytes: 209_715_200, maxEntries: 10_000 }
```

`maxUnzippedBytes` is 200 MiB. See [Limits and safety](#limits-and-safety).

## Values

Rows are arrays of cells. Positions are zero-based and ranges are inclusive. A row only runs as far as its last cell with a value, so trailing empty cells are not stored. Empty cells before that point are `null`. In ods, cells covered by a merge are `null` too. An empty sheet has no rows, and a row with no values is an empty array.

| Cell kind     | Representation                                                                                                                 |
| ------------- | ------------------------------------------------------------------------------------------------------------------------------ |
| Text          | `string`. Rich text runs are joined. Phonetic hints are dropped.                                                               |
| Number        | `number`, rounded to 15 significant digits, the most Excel shows. `0.30000000000000004` reads as `0.3`, and `-0` reads as `0`. |
| Boolean       | `boolean`                                                                                                                      |
| Empty         | `null`                                                                                                                         |
| Date          | `{ date: "YYYY-MM-DD" }`                                                                                                       |
| Date and time | `{ date: "YYYY-MM-DDTHH:MM:SS" }`                                                                                              |
| Time of day   | `{ date: "HH:MM:SS" }`                                                                                                         |
| Error         | `{ error: "#DIV/0!" }`                                                                                                         |

Date strings have no time zone. They carry a `.mmm` suffix only when the milliseconds are not zero.

### Formulas

Formulas are never calculated. The readers return the cached result that the application saved with the file. A formula cell with no cached result reads as `null`.

### Dates in xlsx

Excel stores dates as numbers, so the reader decides from the cell's number format. It checks the built-in format ids for dates and times, and it reads custom format codes such as `yyyy-mm-dd` or `dd/mm/yyyy hh:mm`. A format with both date and time parts gives a date and time, and a format with only one kind of part gives a date or a time. Quoted text, escaped characters and color or locale tokens such as `[Red]` and `[$-409]` are ignored. Only the first section of a format code is used.

- Both the 1900 and the 1904 date systems are supported. The workbook's `date1904` setting picks one.
- Serial 60, Excel's non-existent 1900-02-29, stays a number. Negative serials and serials past 9999-12-31 also stay numbers.
- Elapsed-time formats such as `[h]:mm:ss` stay numbers, so a duration of 36 hours reads as `1.5`.
- Cells stored as ISO text with the `d` type are read as dates.

### Dates in ods

An ods date cell is read as a date, a date and time, or a time of day, depending on its number style. The reader looks at the cell's own style, its parent styles, and the row and column defaults, in both `styles.xml` and `content.xml`. Without a usable style, a value with a time part reads as a date and time and a value without one reads as a date.

An ods time cell holds a duration. A duration under 24 hours reads as a time of day. A negative duration or one of 24 hours or more reads as a number of days, so `PT36H` reads as `1.5`.

### Structure

- `merges` lists merged ranges. Invalid ranges are skipped.
- `hidden` is `true` for hidden sheets, including xlsx "very hidden" sheets. Hidden rows and columns are read like any other.
- Chart sheets, dialog sheets and macro sheets in xlsx files have no cells and are skipped. The other sheets keep their order.
- In ods, errors saved by LibreOffice and by Excel both read as `{ error }`.
- ods files that pad a sheet with a million repeated empty rows or columns read quickly, and the padding does not count against `maxCells`.

## Writing

`writeXlsx` and `writeOds` write values only. The only formatting is the number format of date cells, which shows `yyyy-mm-dd`, `yyyy-mm-dd hh:mm:ss` or `hh:mm:ss`. Dates are always written in the 1900 system. A workbook with no sheets throws a `SheetError` with the code `unsupported`.

Problems the writers can fix are repaired, and each repair adds a plain-English line to `warnings`. Repeats of the same repair on one sheet are combined into one line with a count. A clean write returns an empty array.

```js
const { bytes, warnings } = writeXlsx(workbook);
for (const warning of warnings) console.warn(warning);
```

The writers repair these problems:

- Sheet names that Excel or the writer cannot use are renamed. Both writers replace `[ ] : * ? / \` with `_`, strip leading and trailing apostrophes, replace an empty name with `Sheet<n>`, and make names unique ignoring case by adding ` (2)`, ` (3)` and so on. The xlsx writer also cuts names to 31 characters and renames `History` to `History_`.
- If every sheet is hidden, the first one is made visible.
- Merged ranges are clipped to the grid. Single-cell merges are dropped without a warning. Invalid ranges, ranges that overlap an earlier merge and ranges that would push a workbook past 5,000,000 merged cells in total are dropped with a warning.
- A number that is `NaN` or infinite is written as the error `#NUM!`.
- An error cell whose text is not a known Excel error is written as plain text. The known errors are `#NULL!`, `#DIV/0!`, `#VALUE!`, `#REF!`, `#NAME?`, `#NUM!`, `#N/A`, `#GETTING_DATA`, `#SPILL!`, `#CALC!`, `#FIELD!`, `#BLOCKED!`, `#UNKNOWN!`, `#BUSY!` and `#CONNECT!`.
- A date cell whose text is not a real date in one of the three forms above is written as plain text. So is a date before 1899-12-31 or after 9999-12-31.
- In xlsx, text longer than 32,767 UTF-16 code units is cut, without splitting a surrogate pair. Control characters and carriage returns are escaped so that they read back unchanged. Unpaired surrogates cannot be stored and are removed.
- In ods, characters that XML cannot hold are removed. Values under a merged range other than its top-left cell are dropped, because ods cannot hold them.

A sheet with more than 1,048,576 rows or more than 16,384 columns throws a `SheetError` with the code `unsupported`.

## Errors

Every error the library throws on purpose is a `SheetError`. Its `message` is a sentence you can show to a user. Its optional `detail` holds technical text for logs, and it is only set when there is something more to say.

```js
import { readXlsx, SheetError } from "sheetthing";

try {
  readXlsx(bytes);
} catch (error) {
  if (!(error instanceof SheetError)) throw error;
  console.error(error.code, error.message);
  if (error.detail) console.debug(error.detail);
}
```

| Code          | When                                                                                                                                                                     |
| ------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `unreadable`  | The file is not a spreadsheet of that type, or it is damaged. A damaged file has the message "This spreadsheet is damaged and can't be read" and a `detail`.             |
| `unsupported` | The file is a legacy .xls or an .xlsb file, uses a compression method that is not supported, or a workbook cannot be written (no sheets, or a sheet over the grid size). |
| `encrypted`   | The file is password protected.                                                                                                                                          |
| `too_large`   | The file went past one of the read limits.                                                                                                                               |

Invalid `ReadOptions` values throw a `RangeError`.

## Limits and safety

A spreadsheet file is a zip archive, so a small file can expand into a huge one. The readers guard against this.

- `maxUnzippedBytes` caps the bytes produced by decompression, 200 MiB by default. The reader counts the bytes it actually produces and stops as soon as the total passes the limit. It ignores the sizes the file declares. The total covers every part read from one file.
- `maxEntries` caps the number of entries in the archive, 10,000 by default.
- `maxCells` caps the memory a workbook can use, 5,000,000 by default. The cost of a sheet is its number of rows plus the length of every row, and the total is shared by all sheets in the workbook. A sheet with one cell at A1 and one at XFD1048576 is checked before anything is allocated.

Each option must be a positive, finite number. When a limit is passed, the reader throws a `SheetError` with the code `too_large`.

XML parts that contain a DOCTYPE are rejected as damaged, so entity expansion attacks do not work. The zip reader checks every offset and length against the file and does not verify CRC checksums.

## Not supported

- Legacy .xls files and binary .xlsb files. The readers throw `unsupported`.
- Password-protected files. The readers throw `encrypted`.
- Evaluating formulas. Only cached results are read.
- Styles, conditional formatting, charts, images, comments and data validation. They are not read and not written.

## License

MIT
