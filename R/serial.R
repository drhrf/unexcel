#' Convert Excel date serials to `day.month` values
#'
#' The deterministic core of the package: given a serial, a date system and a
#' field order, there is exactly one answer and no inference takes place. Every
#' other function in `unexcel` reduces to this one once it has established
#' those three things -- from the workbook itself
#' ([excel_date_system()], [excel_date_cells()]) when the `.xlsx` file is
#' available, or from the arguments you supply when it is not.
#'
#' @param x A numeric vector of Excel date serials (or anything coercible to
#'   one). Non-finite values and values that are not whole numbers are returned
#'   as `NA`, since a fractional serial is a time of day, not a mistyped
#'   `day.month`.
#' @param date_system Either `"1900"` or `"1904"`. Read it from the workbook
#'   with [excel_date_system()] rather than guessing; the default is `"1900"`,
#'   which is what every current version of Excel writes.
#' @param order `"dm"` for `day.month` (a value typed as `30.3` in a
#'   day-first locale) or `"md"` for `month.day`. [unexcel_xlsx()] takes this
#'   from each cell's number format code, so it need not be assumed.
#' @param output `"numeric"` (the default) returns `30.3`; `"character"`
#'   returns `"30.3"`. Use `"character"` when trailing zeros matter -- a value
#'   typed as `3.10` (3 October) is the number `3.1`, and only the character
#'   form can tell it apart from a value typed as `3.1`.
#'
#' @return A numeric or character vector the same length as `x`.
#'
#' @seealso [excel_date_system()] to read the date system from a workbook,
#'   [unexcel_xlsx()] to do the whole job from the file.
#'
#' @examples
#' # 45746 is 2025-03-30 in the 1900 system
#' serial_to_day_month(45746)
#'
#' # The same serial means a different date under the 1904 system
#' serial_to_day_month(45746, date_system = "1904")
#'
#' # Month-first workbooks
#' serial_to_day_month(45746, order = "md")
#'
#' # Keep the trailing zero of a value typed as "3.10"
#' serial_to_day_month(45933, output = "character")
#' @export
serial_to_day_month <- function(x,
                                date_system = c("1900", "1904"),
                                order = c("dm", "md"),
                                output = c("numeric", "character")) {
  date_system <- match.arg(as.character(date_system), c("1900", "1904"))
  order <- match.arg(order)
  output <- match.arg(output)

  num <- suppressWarnings(as.numeric(x))
  ok <- !is.na(num) & is.finite(num) & abs(num - round(num)) < 1e-8

  out <- rep(NA_character_, length(num))
  if (any(ok)) {
    d <- as.Date(round(num[ok]), origin = excel_origin(date_system))
    day <- sub("^0", "", format(d, "%d"))
    mon <- sub("^0", "", format(d, "%m"))
    out[ok] <- if (order == "dm") paste0(day, ".", mon) else paste0(mon, ".", day)
  }
  if (output == "numeric") suppressWarnings(as.numeric(out)) else out
}

#' The origin date behind each Excel date system
#'
#' @param date_system `"1900"` or `"1904"`.
#' @return A length-one `Date`.
#' @details
#' Excel's 1900 system counts 1900-01-01 as day 1 but also includes the
#' non-existent 1900-02-29, so an origin of 1899-12-30 reproduces what Excel
#' displays for every serial from 61 onward. The 1904 system, inherited from
#' early Macintosh versions, counts 1904-01-01 as day 0.
#' @examples
#' excel_origin("1900")
#' as.Date(45746, origin = excel_origin("1900"))
#' @export
excel_origin <- function(date_system = c("1900", "1904")) {
  date_system <- match.arg(as.character(date_system), c("1900", "1904"))
  if (date_system == "1904") as.Date("1904-01-01") else as.Date("1899-12-30")
}
