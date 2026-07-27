## R CMD check results

0 errors | 0 warnings | 0 notes

## Test environments

* Local macOS (aarch64), R 4.4.1, `R CMD check --as-cran`
* win-builder, R-devel
* GitHub Actions:
  * macOS-latest, R release
  * windows-latest, R release
  * ubuntu-latest, R devel, release, and oldrel-1

## Notes for the reviewer

* This is an update of an existing package (0.1.0 -> 0.2.0).

* The release adds a file-driven route: rather than inferring which imported
  numbers are date serials, the package now reads the workbook's own
  `date1904` flag and cell number formats out of the `.xlsx` parts, so the
  values to repair are identified from the file. `xml2` is a new dependency
  for that.

* One user-visible behaviour change, documented in NEWS.md: the `origin_mode`
  argument of `restore_day_month()` is deprecated in favour of `date_system`.
  `"1900"` and `"1904"` are still accepted and forwarded; `origin_mode =
  "auto"` still works but now warns, because it selected the date system by a
  proximity heuristic that can be wrong by four years and a day. Calls that
  relied on the old default now use the 1900 system.

* `inst/extdata/` contains two small (< 3 KB) example workbooks used by the
  examples, tests and vignettes.

## Downstream dependencies

There are no reverse dependencies.
