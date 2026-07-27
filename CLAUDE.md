# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working
with code in this repository.

## About this package

This directory is the source tree of **`unexcel`**, an R package that
reverses spreadsheet date auto-conversion: it recovers the numbers a
user typed (`30.3`) from the date serials a spreadsheet stored instead
(`45746`). The package root is this directory (not a subfolder).

The organising principle is **evidence over heuristics**. An `.xlsx`
file states its own date system and records which cells are formatted as
dates and in which field order. Any change that can be justified from
the file must be; only the fallback path, for data already imported, is
allowed to infer anything, and it has to say so in its documentation.

## Architecture (3 layers)

    Layer 3  unexcel_xlsx()          read a sheet and undo the auto-conversion
             excel_date_system()     the date system the workbook declares
             excel_date_cells()      per-cell audit trail
             excel_date_columns()    per-column summary, for other readers
             excel_sheets()
    Layer 2  serial_to_day_month()   the exact conversion
             excel_origin()          origin date per system
             restore_day_month()     value-driven fallback (heuristic selection)
             fix_serial_columns()    the same, across a data frame
    Layer 1  xlsx_cells()            worksheet -> long data frame of cells
             xlsx_styles()           cellXfs + numFmts -> is_date, field_order
             xlsx_sheets()           sheet names, parts, and the date1904 flag

### Source map (`R/`)

| File | Purpose |
|----|----|
| `unexcel-package.R` | Package-level docs (`"_PACKAGE"`), `@importFrom` tags |
| `xlsx-parse.R` | Unexported zip/XML layer: `xlsx_entries()`, `xlsx_part()`, `xlsx_styles()`, `xlsx_cells()`, `is_date_format()`, `format_field_order()` |
| `xlsx-api.R` | Exported file-driven functions and `build_column()` |
| `serial.R` | [`serial_to_day_month()`](https://drhrf.github.io/unexcel/reference/serial_to_day_month.md), [`excel_origin()`](https://drhrf.github.io/unexcel/reference/excel_origin.md) |
| `restore.R` | [`restore_day_month()`](https://drhrf.github.io/unexcel/reference/restore_day_month.md), [`fix_serial_columns()`](https://drhrf.github.io/unexcel/reference/fix_serial_columns.md), and the retained 0.1.0 heuristic |

## Key implementation notes

- **Never widen the fallback heuristics to cover a file-driven case.**
  If a workbook is available, the answer comes from `xl/workbook.xml`
  and `xl/styles.xml`. `low_serial`, `high_serial`, `year_window` and
  `pmin` exist only for input that has already lost its formatting.
- **The 1900 origin is 1899-12-30**, absorbing Excel’s phantom
  1900-02-29. The two systems are 1462 days apart, so getting the system
  wrong shifts every value by four years and a day — which is why
  `origin_mode = "auto"` warns.
- **`m` is ambiguous in a format code**: months in `d/m/yyyy`, minutes
  in `h:mm`. `is_date_format()` reads it as a month unless `h` or `s`
  appears alongside. Time-only built-in ids (18:21, 45:47) are excluded
  deliberately.
- **Strip before matching format codes.** Quoted literals, `\`-escapes,
  bracketed sections (`[Red]`, `[<100]`, `[$-409]`) and width/fill
  placeholders are removed, and only the first `;`-separated section is
  read. Otherwise `"day "0.0` classifies as a date.
- **XML namespaces are stripped**
  ([`xml2::xml_ns_strip()`](http://xml2.r-lib.org/reference/xml_ns_strip.md))
  so plain xpath works regardless of how the writing application
  declared them. Do not hard-code a namespace prefix.
- **Cell `r` attributes are optional.** `xlsx_cells()` falls back to the
  parent row’s `r` and to document order within the row.
- **`inst/extdata/` workbooks are hand-built** by
  `data-raw/make-extdata.R` (Rbuildignored). They encode the exact
  number format ids the tests assert against, so regenerate them only
  alongside the tests.

## Common commands

``` r

devtools::load_all()                 # load for interactive work
devtools::test()                     # run testthat suite (tests/testthat/)
devtools::document()                 # regenerate man/*.Rd + NAMESPACE from roxygen
devtools::build_readme()             # README.md from README.Rmd
```

``` bash
R CMD build .                        # build source tarball
_R_CHECK_FORCE_SUGGESTS_=false \
  R CMD check --as-cran unexcel_*.tar.gz
```

`R CMD check` should be run on the built tarball, not the directory.

## Key references

- ECMA-376 Part 1, §18.8.30 (`numFmt`) — the number format grammar
- Microsoft: “Differences between the 1900 and the 1904 date system in
  Excel”
- R Packages book: <https://r-pkgs.org/>
