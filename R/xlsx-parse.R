# Low-level '.xlsx' inspection -------------------------------------------
#
# An .xlsx file is a zip archive of XML parts. Everything unexcel needs in
# order to avoid guessing lives in three of them:
#
#   xl/workbook.xml  <workbookPr date1904="1"/>  -> the date system, stated
#   xl/styles.xml    numFmts + cellXfs           -> which cells are formatted
#                                                   as dates, and in which
#                                                   field order (d/m vs m/d)
#   xl/worksheets/*  <c r="B7" s="3"><v>45812</v>-> the stored serial
#
# None of these functions are exported; they back excel_date_system(),
# excel_date_cells() and unexcel_xlsx().

# Built-in number format ids that Excel reserves for dates (ECMA-376 18.8.30).
# 18:21 and 45:47 are time-only formats and are deliberately excluded: a
# duration is not a mistyped 'day.month'.
builtin_date_fmts <- c(14:17, 22, 27:36, 50:58)

xlsx_entries <- function(path) {
  if (!file.exists(path)) {
    stop("File not found: ", path, call. = FALSE)
  }
  head_bytes <- readBin(path, "raw", n = 2L)
  if (length(head_bytes) < 2L || !identical(head_bytes, as.raw(c(0x50, 0x4b)))) {
    stop(
      "'", basename(path), "' is not an .xlsx file. Legacy .xls workbooks and ",
      "CSV exports carry no cell formatting, so the date system cannot be read ",
      "from them; re-save as .xlsx, or use restore_day_month() on the ",
      "imported values.",
      call. = FALSE
    )
  }
  utils::unzip(path, list = TRUE)$Name
}

# Read one part of the archive. SpreadsheetML allows the same element names
# with a default namespace or an explicit prefix, so the XPath expressions
# below match local names along known paths. Parts such as sharedStrings.xml
# are optional.
xlsx_part <- function(path, entries, part) {
  hit <- entries[tolower(entries) == tolower(part)]
  if (!length(hit)) {
    return(NULL)
  }
  tmp <- tempfile()
  on.exit(unlink(tmp, recursive = TRUE), add = TRUE)
  utils::unzip(path, files = hit[1], exdir = tmp)
  xml2::read_xml(file.path(tmp, hit[1]))
}

# Does a number format code describe a date?
#
# The code is stripped of everything that cannot be a date token -- quoted
# literals, escaped characters, bracketed colours/conditions/locales and
# width placeholders -- and only the first (positive-number) section is
# considered. What remains is a date format when it contains a year or day
# token, or a month token unaccompanied by hours or seconds ("mmm" alone is a
# month name; the "m" in "h:mm" is minutes).
is_date_format <- function(code) {
  if (is.na(code) || !nzchar(code)) {
    return(FALSE)
  }
  code <- strip_format_literals(code)
  if (!nzchar(code)) {
    return(FALSE)
  }
  has_ymd <- grepl("[yd]", code)
  has_m <- grepl("m", code)
  has_hs <- grepl("[hs]", code)
  has_ymd || (has_m && !has_hs)
}

strip_format_literals <- function(code) {
  code <- gsub('"[^"]*"', "", code)   # quoted literal text
  code <- gsub("\\\\.", "", code)     # backslash-escaped character
  code <- gsub("\\[[^]]*\\]", "", code) # [Red], [<100], [$-409], [h]
  code <- gsub("_.", "", code)        # width placeholder
  code <- gsub("\\*.", "", code)      # fill character
  code <- strsplit(code, ";", fixed = TRUE)[[1]][1] # positive section only
  if (is.na(code)) code <- ""
  tolower(code)
}

# Which of day and month comes first in the format code? This is what makes
# the d/m vs m/d decision a fact about the file rather than a guess.
# Returns "dm", "md", or NA when the code names only one of the two.
format_field_order <- function(code) {
  if (is.na(code) || !nzchar(code)) {
    return(NA_character_)
  }
  code <- strip_format_literals(code)
  # A run of 'm' is a month here; minutes were ruled out by is_date_format().
  tokens <- regmatches(code, gregexpr("d+|m+|y+", code))[[1]]
  tokens <- substr(tokens, 1L, 1L)
  tokens <- tokens[tokens %in% c("d", "m")]
  if (length(tokens) < 2L) {
    return(NA_character_)
  }
  if (tokens[1] == "d") "dm" else "md"
}

# Resolve every cell style index (the `s` attribute) to a format code, and
# from there to "is this a date, and in what order".
xlsx_styles <- function(path, entries) {
  doc <- xlsx_part(path, entries, "xl/styles.xml")
  codes <- stats::setNames(character(0), character(0))
  if (!is.null(doc)) {
    fmts <- xml2::xml_find_all(doc, "/*/*[local-name()='numFmts']/*[local-name()='numFmt']")
    if (length(fmts)) {
      codes <- stats::setNames(
        xml2::xml_attr(fmts, "formatCode"),
        xml2::xml_attr(fmts, "numFmtId")
      )
    }
  }

  xfs <- if (is.null(doc)) NULL else {
    xml2::xml_find_all(doc, "/*/*[local-name()='cellXfs']/*[local-name()='xf']")
  }
  ids <- if (length(xfs)) suppressWarnings(as.integer(xml2::xml_attr(xfs, "numFmtId"))) else integer(0)
  ids[is.na(ids)] <- 0L

  code <- unname(codes[as.character(ids)])
  code[is.na(code)] <- builtin_format_code(ids[is.na(code)])

  is_date <- ids %in% builtin_date_fmts |
    (ids >= 164L & vapply(code, is_date_format, logical(1), USE.NAMES = FALSE))
  # Built-in ids may also be overridden by an explicit numFmt entry.
  explicit <- as.character(ids) %in% names(codes)
  is_date[explicit] <- vapply(code[explicit], is_date_format, logical(1), USE.NAMES = FALSE)

  order <- vapply(code, format_field_order, character(1), USE.NAMES = FALSE)
  order[!is_date] <- NA_character_

  list(
    num_fmt_id = ids,
    format_code = code,
    is_date = is_date,
    field_order = order
  )
}

# Format codes for the built-in ids unexcel cares about, so that reports can
# show a format code even when the workbook stores only the id.
builtin_format_code <- function(ids) {
  known <- c(
    "14" = "mm-dd-yy", "15" = "d-mmm-yy", "16" = "d-mmm", "17" = "mmm-yy",
    "18" = "h:mm AM/PM", "19" = "h:mm:ss AM/PM", "20" = "h:mm",
    "21" = "h:mm:ss", "22" = "m/d/yy h:mm",
    "45" = "mm:ss", "46" = "[h]:mm:ss", "47" = "mmss.0"
  )
  out <- unname(known[as.character(ids)])
  out[is.na(out)] <- ""
  out
}

xlsx_shared_strings <- function(path, entries) {
  doc <- xlsx_part(path, entries, "xl/sharedStrings.xml")
  if (is.null(doc)) {
    return(character(0))
  }
  items <- xml2::xml_find_all(doc, "/*/*[local-name()='si']")
  vapply(
    items,
    function(si) {
      fragments <- xml2::xml_find_all(si, ".//*[local-name()='t']")
      paste0(xml2::xml_text(fragments), collapse = "")
    },
    character(1)
  )
}

#' @rdname unexcel-internals
#' @noRd
xlsx_sheets <- function(path, entries) {
  wb <- xlsx_part(path, entries, "xl/workbook.xml")
  if (is.null(wb)) {
    stop("'", basename(path), "' has no xl/workbook.xml part.", call. = FALSE)
  }
  nodes <- xml2::xml_find_all(wb, "/*/*[local-name()='sheets']/*[local-name()='sheet']")
  names <- xml2::xml_attr(nodes, "name")
  rid <- xml2::xml_text(xml2::xml_find_first(nodes, "./@*[local-name()='id']"))

  rels <- xlsx_part(path, entries, "xl/_rels/workbook.xml.rels")
  target <- rep(NA_character_, length(names))
  if (!is.null(rels)) {
    rnodes <- xml2::xml_find_all(rels, "/*/*[local-name()='Relationship']")
    map <- stats::setNames(xml2::xml_attr(rnodes, "Target"), xml2::xml_attr(rnodes, "Id"))
    target <- unname(map[rid])
  }
  target <- sub("^/xl/", "", target)
  target <- ifelse(grepl("^xl/", target), target, paste0("xl/", target))
  # Fall back to positional sheet files when the rels part is unusable.
  missing <- is.na(target) | !tolower(target) %in% tolower(entries)
  target[missing] <- sprintf("xl/worksheets/sheet%d.xml", seq_along(names))[missing]

  properties <- xml2::xml_find_first(wb, "/*/*[local-name()='workbookPr']")
  date1904 <- xml2::xml_attr(properties, "date1904")
  list(
    name = names,
    part = target,
    date_system = if (isTRUE(date1904 %in% c("1", "true", "TRUE"))) "1904" else "1900"
  )
}

resolve_sheet <- function(sheets, sheet) {
  if (is.character(sheet)) {
    idx <- match(sheet, sheets$name)
    if (is.na(idx)) {
      stop(
        "Sheet '", sheet, "' not found. Available: ",
        paste0("'", sheets$name, "'", collapse = ", "),
        call. = FALSE
      )
    }
    return(idx)
  }
  idx <- as.integer(sheet)
  if (is.na(idx) || idx < 1L || idx > length(sheets$name)) {
    stop(
      "Sheet index ", sheet, " is out of range; the workbook has ",
      length(sheets$name), " sheet(s).",
      call. = FALSE
    )
  }
  idx
}

col_ref_to_index <- function(ref) {
  letters_only <- toupper(gsub("[^A-Za-z]", "", ref))
  vapply(
    strsplit(letters_only, ""),
    function(ch) {
      if (!length(ch)) {
        return(NA_integer_)
      }
      sum((utf8ToInt(paste0(ch, collapse = "")) - 64L) *
        26L^rev(seq_along(ch) - 1L))
    },
    numeric(1)
  )
}

index_to_col_ref <- function(i) {
  vapply(i, function(n) {
    out <- ""
    while (n > 0) {
      r <- (n - 1L) %% 26L
      out <- paste0(LETTERS[r + 1L], out)
      n <- (n - 1L) %/% 26L
    }
    out
  }, character(1))
}

# Read a worksheet into a long data frame of cells, one row per populated
# cell, carrying the style information each cell resolves to.
xlsx_cells <- function(path, sheet = 1) {
  entries <- xlsx_entries(path)
  sheets <- xlsx_sheets(path, entries)
  idx <- resolve_sheet(sheets, sheet)

  doc <- xlsx_part(path, entries, sheets$part[idx])
  if (is.null(doc)) {
    stop("Worksheet part '", sheets$part[idx], "' is missing from the archive.", call. = FALSE)
  }
  styles <- xlsx_styles(path, entries)
  strings <- xlsx_shared_strings(path, entries)

  nodes <- xml2::xml_find_all(
    doc,
    "/*/*[local-name()='sheetData']/*[local-name()='row']/*[local-name()='c']"
  )
  empty <- data.frame(
    row = integer(0), col = integer(0), ref = character(0),
    value = character(0), type = character(0), is_date = logical(0),
    num_fmt_id = integer(0), format_code = character(0),
    field_order = character(0), stringsAsFactors = FALSE
  )
  if (!length(nodes)) {
    return(structure(empty, date_system = sheets$date_system, sheet = sheets$name[idx]))
  }

  ref <- xml2::xml_attr(nodes, "r")
  type <- xml2::xml_attr(nodes, "t")
  type[is.na(type)] <- "n"
  s <- suppressWarnings(as.integer(xml2::xml_attr(nodes, "s")))
  s[is.na(s)] <- 0L

  value <- xml2::xml_text(xml2::xml_find_first(nodes, "./*[local-name()='v']"))
  inline <- xml2::xml_text(xml2::xml_find_first(nodes, "./*[local-name()='is']"))
  value[type == "inlineStr"] <- inline[type == "inlineStr"]
  shared <- type == "s" & !is.na(value)
  if (any(shared)) {
    si <- suppressWarnings(as.integer(value[shared])) + 1L
    value[shared] <- ifelse(si >= 1L & si <= length(strings), strings[si], NA_character_)
  }

  # `r` is optional; when absent, fall back to document order within the row.
  row <- suppressWarnings(as.integer(gsub("[^0-9]", "", ref)))
  col <- col_ref_to_index(ref)
  if (anyNA(row) || anyNA(col)) {
    parent_row <- xml2::xml_attr(xml2::xml_parent(nodes), "r")
    row_fallback <- suppressWarnings(as.integer(parent_row))
    row[is.na(row)] <- row_fallback[is.na(row)]
    col[is.na(col)] <- stats::ave(seq_along(col), row, FUN = seq_along)[is.na(col)]
  }

  sidx <- s + 1L
  n_styles <- length(styles$is_date)
  in_range <- sidx >= 1L & sidx <= n_styles
  pick <- function(v, default) {
    out <- rep(default, length(sidx))
    out[in_range] <- v[sidx[in_range]]
    out
  }

  is_date <- pick(styles$is_date, FALSE)
  # Only numeric cells can hold a serial; a date-formatted text cell is text.
  is_date <- is_date & type %in% c("n", "d") & !is.na(suppressWarnings(as.numeric(value)))

  out <- data.frame(
    row = row,
    col = col,
    ref = ifelse(is.na(ref), paste0(index_to_col_ref(col), row), ref),
    value = value,
    type = type,
    is_date = is_date,
    num_fmt_id = pick(styles$num_fmt_id, 0L),
    format_code = pick(styles$format_code, ""),
    field_order = pick(styles$field_order, NA_character_),
    stringsAsFactors = FALSE
  )
  out$field_order[!out$is_date] <- NA_character_
  out <- out[order(out$row, out$col), , drop = FALSE]
  rownames(out) <- NULL
  structure(out, date_system = sheets$date_system, sheet = sheets$name[idx])
}
