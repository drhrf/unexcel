# Read the date system a workbook declares

Excel stores dates as a day count, but from one of two origins. Which
one is recorded in the workbook itself, in the `date1904` attribute of
`xl/workbook.xml` – so it can be read rather than inferred. Passing the
result to
[`serial_to_day_month()`](https://drhrf.github.io/unexcel/reference/serial_to_day_month.md)
or
[`restore_day_month()`](https://drhrf.github.io/unexcel/reference/restore_day_month.md)
removes the only assumption that can silently shift every restored value
by four years and one day.

## Usage

``` r
excel_date_system(path)
```

## Arguments

- path:

  Path to an `.xlsx` file.

## Value

`"1900"` or `"1904"`.

## See also

[`excel_origin()`](https://drhrf.github.io/unexcel/reference/excel_origin.md),
[`excel_date_cells()`](https://drhrf.github.io/unexcel/reference/excel_date_cells.md),
[`unexcel_xlsx()`](https://drhrf.github.io/unexcel/reference/unexcel_xlsx.md).

## Examples

``` r
path <- system.file("extdata", "typed-numbers.xlsx", package = "unexcel")
excel_date_system(path)
#> [1] "1900"
```
