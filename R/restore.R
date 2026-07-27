#' Revert Excel date serials in an already-imported vector
#'
#' Restores the `day.month` values a spreadsheet auto-converted to dates,
#' working from the imported numbers alone. Use this when the original `.xlsx`
#' is gone -- a CSV export, a legacy `.xls`, a data frame handed over by a
#' collaborator. When the workbook *is* available, use [unexcel_xlsx()]
#' instead: it reads the date system and the date formatting out of the file,
#' so it needs none of the guardrails below.
#'
#' # What is inferred, and what is not
#'
#' Given a serial, a date system and a field order the conversion is exact (see
#' [serial_to_day_month()]). Without the file, one thing cannot be known: which
#' numbers *are* serials. That is what `low_serial`, `high_serial` and
#' `year_window` decide, and they are deliberately conservative -- a value is
#' converted only if it is a whole number, falls inside the serial range, and
#' resolves to a year inside the window. Everything else is returned untouched.
#'
#' The other two facts should be supplied rather than inferred. `date_system`
#' defaults to `"1900"`, which is what every current Excel writes; read the true
#' value with [excel_date_system()] if you still have the workbook. `order`
#' defaults to `"dm"`, the locale convention under which `30.3` is turned into
#' a date in the first place.
#'
#' @param x A numeric, integer, character or `Date` vector.
#' @param low_serial,high_serial Bounds, inclusive, on what counts as a
#'   plausible serial. The defaults span roughly 1954 to 2078.
#' @param year_window Years that a converted serial may resolve to. A serial
#'   landing outside the window is left alone.
#' @param date_system `"1900"` or `"1904"`; see [excel_date_system()].
#' @param order `"dm"` or `"md"`; see [serial_to_day_month()].
#' @param output `"numeric"` or `"character"`; see [serial_to_day_month()].
#'   `"character"` preserves a trailing zero, so a value typed as `3.10`
#'   survives as `"3.10"` rather than `3.1`.
#' @param origin_mode Deprecated. `"1900"` and `"1904"` are passed to
#'   `date_system`. `"auto"` re-enables the 0.1.0 behaviour of picking the date
#'   system by comparing candidate dates against `ref_date`, with a warning:
#'   that comparison is a heuristic and can shift every restored value by four
#'   years and a day.
#' @param ref_date Reference date used only by `origin_mode = "auto"`.
#'
#' @return A vector the same length as `x`: numeric when every value can be
#'   represented as a number, character otherwise.
#'
#' @seealso [unexcel_xlsx()] for the file-driven path,
#'   [fix_serial_columns()] for whole data frames.
#'
#' @examples
#' # 45746 is 2025-03-30; 12.5 is not a whole number, so it is left alone
#' restore_day_month(c(45746, 12.5, 45823))
#'
#' # Month-first workbooks
#' restore_day_month(45746, order = "md")
#'
#' # Take the date system from the file rather than the default
#' path <- system.file("extdata", "typed-numbers.xlsx", package = "unexcel")
#' restore_day_month(45746, date_system = excel_date_system(path))
#' @export
restore_day_month <- function(x,
                              low_serial = 20000,
                              high_serial = 65000,
                              year_window = 1990:2035,
                              date_system = c("1900", "1904"),
                              order = c("dm", "md"),
                              output = c("numeric", "character"),
                              origin_mode = NULL,
                              ref_date = Sys.Date()) {
  order <- match.arg(order)
  output <- match.arg(output)
  auto <- FALSE

  if (!is.null(origin_mode)) {
    origin_mode <- match.arg(origin_mode, c("auto", "1900", "1904"))
    if (identical(origin_mode, "auto")) {
      warning(
        "origin_mode = \"auto\" guesses the date system from how close the ",
        "resulting dates fall to ref_date, which can be wrong by four years ",
        "and a day. Read the true value with excel_date_system(), or pass ",
        "date_system = explicitly.",
        call. = FALSE
      )
      auto <- TRUE
    } else {
      date_system <- origin_mode
    }
  }
  if (!auto) {
    date_system <- match.arg(as.character(date_system), c("1900", "1904"))
  }

  if (inherits(x, "Date")) {
    return(restore_from_date(x, year_window, order, output))
  }

  num <- suppressWarnings(as.numeric(x))
  is_num <- !is.na(num) & is.finite(num)
  candidate <- is_num &
    abs(num - round(num)) < 1e-8 &
    num >= low_serial &
    num <= high_serial

  chr <- as.character(x)
  if (any(candidate)) {
    if (auto) {
      date_system <- guess_date_system(num[candidate], ref_date)
    }
    d <- as.Date(round(num[candidate]), origin = excel_origin(date_system))
    year <- as.integer(format(d, "%Y"))
    keep <- !is.na(year) & year %in% year_window
    if (any(keep)) {
      chr[which(candidate)[keep]] <- serial_to_day_month(
        num[candidate][keep], date_system, order, output = "character"
      )
    }
  }

  finalise_output(chr, x, output)
}

restore_from_date <- function(x, year_window, order, output) {
  year <- as.integer(format(x, "%Y"))
  keep <- !is.na(year) & year %in% year_window
  out <- as.character(x)
  if (any(keep)) {
    day <- sub("^0", "", format(x[keep], "%d"))
    mon <- sub("^0", "", format(x[keep], "%m"))
    out[keep] <- if (order == "dm") paste0(day, ".", mon) else paste0(mon, ".", day)
  }
  finalise_output(out, x, output)
}

# Return numbers when the result is fully numeric, otherwise keep the character
# form so that untouched, non-numeric entries survive intact.
finalise_output <- function(chr, x, output) {
  if (identical(output, "character")) {
    return(chr)
  }
  num <- suppressWarnings(as.numeric(chr))
  if (all(is.na(num) == is.na(chr))) num else chr
}

# The 0.1.0 heuristic, retained only for origin_mode = "auto".
guess_date_system <- function(serials, ref_date) {
  d1900 <- as.Date(serials, origin = excel_origin("1900"))
  d1904 <- as.Date(serials, origin = excel_origin("1904"))
  m1900 <- stats::median(abs(as.numeric(d1900 - ref_date)), na.rm = TRUE)
  m1904 <- stats::median(abs(as.numeric(d1904 - ref_date)), na.rm = TRUE)
  if (isTRUE(m1900 <= m1904)) "1900" else "1904"
}

#' Revert Excel date serials across a data frame
#'
#' Applies [restore_day_month()] to the columns that look dominated by Excel
#' serials, leaving the rest of the frame alone. Column selection is a
#' heuristic, controlled by `pmin`: it is the price of working from imported
#' values. If the original workbook is available, [unexcel_xlsx()] selects
#' columns from the file's own date formatting instead, and
#' [excel_date_columns()] reports that selection for a frame imported by any
#' other reader.
#'
#' @param df A data frame.
#' @param pmin Minimum fraction of a column's values that must be in-range
#'   whole numbers before the column is treated as serials.
#' @param cols Optional column names or indices to restrict the operation to.
#'   Supplying this turns off the `pmin` scan, so nothing is selected by
#'   guesswork; pair it with [excel_date_columns()] for a fully determined
#'   result.
#' @inheritParams restore_day_month
#'
#' @return The data frame, with the selected columns restored.
#'
#' @seealso [unexcel_xlsx()], [excel_date_columns()].
#'
#' @examples
#' df <- data.frame(a = c(45746, 45823), b = c(1.2, 3.4))
#' fix_serial_columns(df)
#'
#' # Name the columns yourself and nothing is inferred
#' fix_serial_columns(df, cols = "a")
#' @export
fix_serial_columns <- function(df,
                               pmin = 0.8,
                               cols = NULL,
                               low_serial = 20000,
                               high_serial = 65000,
                               year_window = 1990:2035,
                               date_system = c("1900", "1904"),
                               order = c("dm", "md"),
                               output = c("numeric", "character"),
                               origin_mode = NULL,
                               ref_date = Sys.Date()) {
  if (!is.data.frame(df)) {
    stop("`df` must be a data frame.", call. = FALSE)
  }

  if (is.null(cols)) {
    selected <- vapply(df, function(col) {
      num <- suppressWarnings(as.numeric(col))
      ok <- !is.na(num) & is.finite(num)
      if (!any(ok)) {
        return(FALSE)
      }
      num <- num[ok]
      mean(abs(num - round(num)) < 1e-8 & num >= low_serial & num <= high_serial) >= pmin
    }, logical(1))
    selected <- names(df)[selected]
  } else {
    selected <- if (is.character(cols)) cols else names(df)[cols]
    unknown <- setdiff(selected, names(df))
    if (length(unknown)) {
      stop("Column(s) not found in `df`: ", paste(unknown, collapse = ", "), call. = FALSE)
    }
  }

  if (!length(selected)) {
    return(df)
  }
  df[selected] <- lapply(
    df[selected], restore_day_month,
    low_serial = low_serial, high_serial = high_serial,
    year_window = year_window, date_system = date_system, order = order,
    output = output, origin_mode = origin_mode, ref_date = ref_date
  )
  df
}
