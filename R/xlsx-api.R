#' Read the date system a workbook declares
#'
#' Excel stores dates as a day count, but from one of two origins. Which one is
#' recorded in the workbook itself, in the `date1904` attribute of
#' `xl/workbook.xml` -- so it can be read rather than inferred. Passing the
#' result to [serial_to_day_month()] or [restore_day_month()] removes the only
#' assumption that can silently shift every restored value by four years and
#' one day.
#'
#' @param path Path to an `.xlsx` file.
#'
#' @return `"1900"` or `"1904"`.
#'
#' @seealso [excel_origin()], [excel_date_cells()], [unexcel_xlsx()].
#'
#' @examples
#' path <- system.file("extdata", "typed-numbers.xlsx", package = "unexcel")
#' excel_date_system(path)
#' @export
excel_date_system <- function(path) {
  entries <- xlsx_entries(path)
  xlsx_sheets(path, entries)$date_system
}

#' List the sheets in a workbook
#'
#' @inheritParams excel_date_system
#' @return A character vector of sheet names, in workbook order.
#' @examples
#' path <- system.file("extdata", "typed-numbers.xlsx", package = "unexcel")
#' excel_sheets(path)
#' @export
excel_sheets <- function(path) {
  entries <- xlsx_entries(path)
  xlsx_sheets(path, entries)$name
}

#' Find the cells a workbook formats as dates
#'
#' Reports every cell whose style resolves to a date number format, together
#' with the serial it stores and the `day.month` value that serial restores to.
#' This is the audit trail behind [unexcel_xlsx()]: nothing here is a guess, so
#' the output can be checked cell by cell before any value is changed.
#'
#' A cell is reported when its number format is one of Excel's built-in date
#' formats, or a custom format whose code contains date tokens, *and* it holds a
#' number. Text that merely looks like a date is left alone.
#'
#' @inheritParams excel_date_system
#' @param sheet Sheet name, or its index in the workbook. Defaults to the first
#'   sheet.
#'
#' @return A data frame with one row per date-formatted cell and the columns
#'   `ref`, `row`, `col`, `serial`, `date`, `num_fmt_id`, `format_code`,
#'   `field_order` and `day_month`. The `date_system` attribute records the
#'   system the workbook declares. Zero rows means the workbook formats nothing
#'   as a date -- there is nothing to restore.
#'
#' @seealso [unexcel_xlsx()] to apply the restoration, [excel_date_columns()]
#'   to summarise this by column.
#'
#' @examples
#' path <- system.file("extdata", "typed-numbers.xlsx", package = "unexcel")
#' excel_date_cells(path)
#' @export
excel_date_cells <- function(path, sheet = 1) {
  cells <- xlsx_cells(path, sheet)
  date_system <- attr(cells, "date_system")
  cells <- cells[cells$is_date, , drop = FALSE]

  serial <- suppressWarnings(as.numeric(cells$value))
  order <- cells$field_order
  order[is.na(order)] <- "dm"

  out <- data.frame(
    ref = cells$ref,
    row = cells$row,
    col = cells$col,
    serial = serial,
    date = as.Date(round(serial), origin = excel_origin(date_system)),
    num_fmt_id = cells$num_fmt_id,
    format_code = cells$format_code,
    field_order = order,
    day_month = NA_real_,
    stringsAsFactors = FALSE
  )
  if (nrow(out)) {
    for (o in unique(order)) {
      sel <- order == o
      out$day_month[sel] <- serial_to_day_month(serial[sel], date_system, o)
    }
  }
  rownames(out) <- NULL
  structure(out, date_system = date_system, sheet = attr(cells, "sheet"))
}

#' Summarise date-formatted cells by column
#'
#' A column-level view of [excel_date_cells()], for when a workbook has already
#' been imported with another reader and only the *metadata* is needed. The
#' `name` and `field_order` columns say which imported columns to repair and in
#' which order to read the fields, so [restore_day_month()] can be applied to
#' exactly those columns with nothing left to infer.
#'
#' @inheritParams excel_date_cells
#' @param col_names If `TRUE` (default), the first row of the sheet holds
#'   column names, as it would for [utils::read.csv()] or `readxl::read_excel()`.
#'
#' @return A data frame with one row per column containing at least one
#'   date-formatted cell: `col` (index), `name`, `n_date` (date-formatted
#'   cells), `n_values` (populated cells below the header), `prop_date`,
#'   `field_order`, and `format_code`.
#'
#' @examples
#' path <- system.file("extdata", "typed-numbers.xlsx", package = "unexcel")
#' cols <- excel_date_columns(path)
#' cols
#'
#' # Repair a frame imported by any other reader, with no guessing left:
#' df <- unexcel_xlsx(path, restore = FALSE)
#' for (i in seq_len(nrow(cols))) {
#'   df[[cols$name[i]]] <- restore_day_month(
#'     df[[cols$name[i]]],
#'     date_system = excel_date_system(path),
#'     order = cols$field_order[i]
#'   )
#' }
#' @export
excel_date_columns <- function(path, sheet = 1, col_names = TRUE) {
  cells <- xlsx_cells(path, sheet)
  date_system <- attr(cells, "date_system")

  header_row <- if (col_names && nrow(cells)) min(cells$row) else NA_integer_
  names_by_col <- sheet_col_names(cells, col_names)

  body <- cells[is.na(header_row) | cells$row != header_row, , drop = FALSE]
  if (!nrow(body)) {
    return(structure(empty_date_columns(), date_system = date_system))
  }

  split_by <- factor(body$col, levels = sort(unique(body$col)))
  parts <- split(body, split_by)
  rows <- lapply(parts, function(p) {
    if (!any(p$is_date)) {
      return(NULL)
    }
    d <- p[p$is_date, , drop = FALSE]
    ord <- d$field_order[!is.na(d$field_order)]
    data.frame(
      col = p$col[1],
      name = names_by_col[as.character(p$col[1])],
      n_date = nrow(d),
      n_values = nrow(p),
      prop_date = nrow(d) / nrow(p),
      field_order = if (length(ord)) names(sort(table(ord), decreasing = TRUE))[1] else "dm",
      format_code = names(sort(table(d$format_code), decreasing = TRUE))[1],
      stringsAsFactors = FALSE
    )
  })
  rows <- rows[!vapply(rows, is.null, logical(1))]
  out <- if (length(rows)) do.call(rbind, rows) else empty_date_columns()
  rownames(out) <- NULL
  structure(out, date_system = date_system, sheet = attr(cells, "sheet"))
}

empty_date_columns <- function() {
  data.frame(
    col = integer(0), name = character(0), n_date = integer(0),
    n_values = integer(0), prop_date = numeric(0),
    field_order = character(0), format_code = character(0),
    stringsAsFactors = FALSE
  )
}

sheet_col_names <- function(cells, col_names) {
  cols <- sort(unique(cells$col))
  default <- paste0("V", cols)
  if (!col_names || !nrow(cells)) {
    return(stats::setNames(default, as.character(cols)))
  }
  header <- cells[cells$row == min(cells$row), , drop = FALSE]
  nm <- default
  hit <- match(cols, header$col)
  nm[!is.na(hit)] <- header$value[hit[!is.na(hit)]]
  nm[is.na(nm) | !nzchar(nm)] <- default[is.na(nm) | !nzchar(nm)]
  stats::setNames(make.unique(nm), as.character(cols))
}

#' Read an `.xlsx` sheet and undo its date auto-conversion
#'
#' Reads a worksheet and restores the values a spreadsheet turned into dates,
#' using only what the file states about itself: the date system from
#' `xl/workbook.xml`, and each cell's number format from `xl/styles.xml`.
#' A cell is restored when the workbook says it is formatted as a date -- not
#' when its magnitude happens to fall in a plausible range -- so no threshold,
#' year window or reference date is involved, and an ordinary number that
#' happens to look like a serial is never touched.
#'
#' Compared with [restore_day_month()], which works on values already imported
#' and must therefore infer all three of those things, this function has nothing
#' left to infer. Prefer it whenever the original `.xlsx` is at hand.
#'
#' @inheritParams excel_date_columns
#' @param restore If `TRUE` (default), date-formatted cells come back as
#'   `day.month` numerics. If `FALSE`, they come back as `Date` values, giving
#'   a plain read of the sheet.
#' @param order `"format"` (default) takes the day/month order from each
#'   column's number format code, so a `d/m/yyyy` column restores as
#'   `day.month` and an `m/d/yyyy` column as `month.day`. Use `"dm"` or `"md"`
#'   to override.
#' @param output `"numeric"` or `"character"` for the restored columns; see
#'   [serial_to_day_month()].
#' @param na Strings to read as `NA`.
#'
#' @return A data frame. The `unexcel` attribute holds the
#'   [excel_date_columns()] report for the columns that were restored, and
#'   `date_system` records the system the workbook declares.
#'
#' @seealso [excel_date_cells()] to inspect what would change before changing
#'   it; [restore_day_month()] when only the imported values survive.
#'
#' @examples
#' path <- system.file("extdata", "typed-numbers.xlsx", package = "unexcel")
#'
#' # What the spreadsheet stored
#' unexcel_xlsx(path, restore = FALSE)
#'
#' # What was typed
#' unexcel_xlsx(path)
#'
#' # Which columns were touched, and why
#' attr(unexcel_xlsx(path), "unexcel")
#' @export
unexcel_xlsx <- function(path, sheet = 1, col_names = TRUE, restore = TRUE,
                         order = c("format", "dm", "md"),
                         output = c("numeric", "character"),
                         na = "") {
  order <- match.arg(order)
  output <- match.arg(output)

  cells <- xlsx_cells(path, sheet)
  date_system <- attr(cells, "date_system")
  report <- excel_date_columns(path, sheet, col_names)

  if (!nrow(cells)) {
    return(structure(
      data.frame(), unexcel = report, date_system = date_system,
      sheet = attr(cells, "sheet")
    ))
  }

  nm <- sheet_col_names(cells, col_names)
  header_row <- if (col_names) min(cells$row) else NA_integer_
  body <- cells[is.na(header_row) | cells$row != header_row, , drop = FALSE]

  cols <- sort(unique(cells$col))
  rows <- sort(unique(body$row))
  out <- lapply(cols, function(cc) {
    part <- body[body$col == cc, , drop = FALSE]
    value <- rep(NA_character_, length(rows))
    is_date <- rep(FALSE, length(rows))
    pos <- match(part$row, rows)
    value[pos] <- part$value
    is_date[pos] <- part$is_date
    value[!is.na(value) & value %in% na] <- NA_character_
    build_column(value, is_date, part, date_system, restore, order, output)
  })
  names(out) <- unname(nm[as.character(cols)])

  df <- as.data.frame(out, stringsAsFactors = FALSE, optional = TRUE)
  names(df) <- unname(nm[as.character(cols)])
  rownames(df) <- NULL
  structure(df, unexcel = report, date_system = date_system,
            sheet = attr(cells, "sheet"))
}

# Turn one column of raw cell text into a typed vector, restoring the
# date-formatted entries when asked.
build_column <- function(value, is_date, part, date_system, restore, order, output) {
  serial <- suppressWarnings(as.numeric(value))

  if (any(is_date)) {
    ord <- if (order == "format") {
      seen <- part$field_order[!is.na(part$field_order)]
      if (length(seen)) names(sort(table(seen), decreasing = TRUE))[1] else "dm"
    } else {
      order
    }
    if (!restore) {
      out <- rep(as.Date(NA), length(value))
      out[is_date] <- as.Date(round(serial[is_date]), origin = excel_origin(date_system))
      # A date-formatted column may still hold stray non-date cells; those can
      # only be carried as text alongside dates, so they are dropped to NA.
      return(out)
    }
    restored <- serial_to_day_month(serial[is_date], date_system, ord, output)
    if (output == "character" || any(is.na(serial) & !is.na(value))) {
      out <- value
      out[is_date] <- as.character(restored)
      return(out)
    }
    out <- serial
    out[is_date] <- restored
    return(out)
  }

  # No date formatting in this column: numeric when every value is a number.
  if (all(is.na(serial) == is.na(value))) serial else value
}
