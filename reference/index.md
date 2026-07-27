# Package index

## Reading the workbook

The recommended path. Everything here is read from the ‘.xlsx’ file, so
nothing is inferred.

- [`unexcel_xlsx()`](https://drhrf.github.io/unexcel/reference/unexcel_xlsx.md)
  :

  Read an `.xlsx` sheet and undo its date auto-conversion

- [`excel_date_system()`](https://drhrf.github.io/unexcel/reference/excel_date_system.md)
  : Read the date system a workbook declares

- [`excel_date_cells()`](https://drhrf.github.io/unexcel/reference/excel_date_cells.md)
  : Find the cells a workbook formats as dates

- [`excel_date_columns()`](https://drhrf.github.io/unexcel/reference/excel_date_columns.md)
  : Summarise date-formatted cells by column

- [`excel_sheets()`](https://drhrf.github.io/unexcel/reference/excel_sheets.md)
  : List the sheets in a workbook

## The conversion

Exact, given a date system and a field order.

- [`serial_to_day_month()`](https://drhrf.github.io/unexcel/reference/serial_to_day_month.md)
  :

  Convert Excel date serials to `day.month` values

- [`excel_origin()`](https://drhrf.github.io/unexcel/reference/excel_origin.md)
  : The origin date behind each Excel date system

## Working from imported values

For when the workbook is gone and guardrails have to stand in for it.

- [`restore_day_month()`](https://drhrf.github.io/unexcel/reference/restore_day_month.md)
  : Revert Excel date serials in an already-imported vector
- [`fix_serial_columns()`](https://drhrf.github.io/unexcel/reference/fix_serial_columns.md)
  : Revert Excel date serials across a data frame
