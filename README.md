# xlsx

[![BloodPkg](https://bloodpkg.org/badge/sv1ffff/xlsx.svg)](https://bloodpkg.org/pkg/sv1ffff/xlsx/)

Writes an Excel workbook from Blood: sheets, text, numbers, formulas.

The output is a real `.xlsx`. The test for it is not "the bytes look like a
zip": it is opening the file in a spreadsheet program and reading the cells
back. The example below, converted with LibreOffice:

```
"Region","Revenue"
"مصر",1200
"Germany",980.5
"Total",2180.5
```

The last row is a `SUM` formula, and 2180.5 is what the spreadsheet computed.

## Install

```sh
blood pkg add xlsx
```

## Use it

This program writes `/tmp/out.xlsx` with one sheet, two rows of numbers, a
formula and an Arabic label. It runs as written, in a package whose `entry` is
`xlsx.main`.

```blood
namespace xlsx

pub fn main() -> u8 needs { std.sys.Fs } fails { std.sys.IoError, Error } {
    let w = Workbook.new()
    let s = Sheet.new("Sales")

    let head = Vec.new<Cell>()
    head.push(Cell.text("Region"))
    head.push(Cell.text("Revenue"))
    s.row(move head)

    let egypt = Vec.new<Cell>()
    egypt.push(Cell.text("مصر"))
    egypt.push(Cell.number(1200.0))
    s.row(move egypt)

    let germany = Vec.new<Cell>()
    germany.push(Cell.text("Germany"))
    germany.push(Cell.number(980.5))
    s.row(move germany)

    let total = Vec.new<Cell>()
    total.push(Cell.text("Total"))
    total.push(Cell.formula("SUM(B2:B3)"))
    s.row(move total)

    w.sheet(move s)
    Workbook.save(w, "/tmp/out.xlsx")?
    0
}
```

Opened in LibreOffice, that file reads:

```
Region   Revenue
مصر      1200
Germany  980.5
Total    2180.5
```

## The pieces

```blood
let w = Workbook.new()
let s = Sheet.new("Sales")

s.row(cells)                  // one row, in order
w.sheet(move s)               // add a sheet

Cell.text("anything")         // a string, escaped for you
Cell.number(1200.0)           // a number
Cell.formula("SUM(B2:B3)")    // a formula, without the leading =
Cell.Empty                    // a gap
```

```blood
Workbook.to_bytes(w)          // the file as bytes, nothing touches the disk
Workbook.save(w, path)        // ...or write it
cell_ref(0, 0)                // "A1"
column_name(26)               // "AA"
```

`to_bytes` is the one a web handler wants: it returns the bytes and never
touches the filesystem, which is also why the tests can assert on the package
contents without a temp directory.

## What it gets right

- Text is stored inline, so a cell reads back exactly as written, Arabic
  included.
- XML characters in a cell are escaped; the rest of a UTF-8 sequence is copied
  byte for byte rather than mangled.
- A whole number is written as `1200`, not `1200.0`.
- Column references go past Z: AA, AB, and on to ZZ and beyond.
- Every sheet gets its own part, its own relationship and its own content type
  entry, which is what makes a second sheet work instead of just existing.
- A cell that is `Empty` writes nothing at all, so the sheet stays small.

## Tests

```sh
blood test
```

Eight tests, offline. They cover the A1 references including two-letter
columns, escaping with Arabic passing through untouched, the shape of a row
with text, numbers and formulas, an empty cell writing nothing, the sheet list
in a two sheet workbook, and that the package contains every part it declares.

## Limits

- Writing only. This does not read an `.xlsx` back.
- No styling: no bold headers, no column widths, no number formats, no
  colours, no merged cells. The styles part is the minimum Excel accepts.
- No charts, no pivot tables, no images.
- Strings are inline rather than shared. For a very large sheet that costs
  size; correctness comes first.
- Dates are numbers. A date cell is a number with a format, and formats are
  not supported, so write the date as text if you need it to read back as a
  date.
- Everything is built in memory before it is written.

## License

MIT. See LICENSE.
