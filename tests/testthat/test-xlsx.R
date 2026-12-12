book <- function(name = "typed-numbers.xlsx") {
  system.file("extdata", name, package = "unexcel")
}

test_that("the date system is read from the workbook, not inferred", {
  expect_identical(excel_date_system(book()), "1900")
  expect_identical(excel_date_system(book("legacy-1904.xlsx")), "1904")
})

test_that("sheets are listed and can be selected by name or index", {
  expect_identical(excel_sheets(book()), c("day-first", "month-first"))
  expect_identical(
    unexcel_xlsx(book(), sheet = "month-first"),
    unexcel_xlsx(book(), sheet = 2)
  )
  expect_error(unexcel_xlsx(book(), sheet = "no-such-sheet"), "not found")
  expect_error(unexcel_xlsx(book(), sheet = 99), "out of range")
})

test_that("only date-formatted cells are reported", {
  cells <- excel_date_cells(book())
  expect_s3_class(cells, "data.frame")
  expect_equal(nrow(cells), 10L)          # 5 in `dose`, 5 in `visit`
  expect_setequal(unique(cells$col), c(2L, 5L))
  expect_identical(attr(cells, "date_system"), "1900")

  # `reading` holds ordinary numbers inside the plausible serial range and is
  # correctly absent -- the whole point of reading the file
  expect_false(4L %in% cells$col)
})

test_that("the field order comes from each cell's number format code", {
  cells <- excel_date_cells(book())
  expect_identical(unique(cells$field_order[cells$col == 2]), "dm") # d/m/yyyy
  expect_identical(unique(cells$field_order[cells$col == 5]), "md") # mm-dd-yy
})

test_that("excel_date_columns summarises by column with header names", {
  cols <- excel_date_columns(book())
  expect_identical(cols$name, c("dose", "visit"))
  expect_identical(cols$n_date, c(5L, 5L))
  expect_identical(cols$prop_date, c(1, 1))
  expect_identical(cols$field_order, c("dm", "md"))
  expect_false("reading" %in% cols$name)
})

test_that("unexcel_xlsx restores what was typed and leaves the rest alone", {
  df <- unexcel_xlsx(book())
  expect_identical(names(df), c("sample", "dose", "weight", "reading", "visit"))
  expect_equal(df$dose, c(30.3, 15.6, 3.1, 1.12, 28.2))
  expect_equal(df$weight, c(70.5, 62.1, 80.0, 55.4, 91.2))
  # untouched, despite looking exactly like serials
  expect_equal(df$reading, c(45000, 45120, 45230, 45310, 45400))
  expect_identical(df$sample, c("S1", "S2", "S3", "S4", "S5"))
})

test_that("restore = FALSE gives a plain read of the sheet", {
  df <- unexcel_xlsx(book(), restore = FALSE)
  expect_s3_class(df$dose, "Date")
  expect_equal(df$dose[1], as.Date("2025-03-30"))
  expect_equal(df$reading, c(45000, 45120, 45230, 45310, 45400))
})

test_that("a month-first column restores as month.day", {
  df <- unexcel_xlsx(book())
  expect_equal(df$visit, c(1.7, 2.11, 3.4, 4.9, 5.6))

  # and the format-derived order can be overridden
  expect_equal(unexcel_xlsx(book(), order = "dm")$visit, c(7.1, 11.2, 4.3, 9.4, 6.5))
})

test_that("the 1904 workbook restores to the same typed values as the 1900 one", {
  expect_equal(unexcel_xlsx(book("legacy-1904.xlsx"))$dose, c(30.3, 15.6, 3.1))
})

test_that("prefixed SpreadsheetML elements are read like a default namespace", {
  original <- book("legacy-1904.xlsx")
  prefixed <- book("prefixed-1904.xlsx")
  expect_identical(excel_date_system(prefixed), "1904")
  expect_identical(excel_sheets(prefixed), "doses")
  expect_identical(excel_date_cells(prefixed), excel_date_cells(original))
  expect_identical(unexcel_xlsx(prefixed, restore = FALSE),
                   unexcel_xlsx(original, restore = FALSE))
})

test_that("character output preserves a trailing zero", {
  df <- unexcel_xlsx(book(), output = "character")
  expect_identical(df$dose, c("30.3", "15.6", "3.10", "1.12", "28.2"))
})

test_that("col_names = FALSE keeps the header row as data", {
  df <- unexcel_xlsx(book(), col_names = FALSE)
  expect_identical(names(df), paste0("V", 1:5))
  expect_equal(nrow(df), 6L)
  expect_identical(df$V1[1], "sample")
})

test_that("the report travels with the result", {
  df <- unexcel_xlsx(book())
  expect_identical(attr(df, "date_system"), "1900")
  expect_identical(attr(df, "unexcel")$name, c("dose", "visit"))
})

test_that("non-xlsx input fails with an explanatory error", {
  csv <- tempfile(fileext = ".csv")
  on.exit(unlink(csv))
  write.csv(data.frame(a = 1), csv, row.names = FALSE)
  expect_error(excel_date_system(csv), "not an .xlsx file")
  expect_error(excel_date_system(tempfile()), "File not found")
})

test_that("date format codes are classified correctly", {
  expect_true(is_date_format("d/m/yyyy"))
  expect_true(is_date_format("dd-mmm-yy"))
  expect_true(is_date_format("mmm"))
  expect_true(is_date_format("[$-409]d/m/yyyy;@"))
  expect_true(is_date_format('yyyy" at "hh:mm'))

  expect_false(is_date_format("0.00"))
  expect_false(is_date_format("h:mm"))          # minutes, not months
  expect_false(is_date_format("h:mm:ss"))
  expect_false(is_date_format('#,##0.00" units"'))
  expect_false(is_date_format('"day "0.0'))     # 'd' only inside a literal
  expect_false(is_date_format(NA_character_))
})

test_that("field order is read out of the format code", {
  expect_identical(format_field_order("d/m/yyyy"), "dm")
  expect_identical(format_field_order("mm-dd-yy"), "md")
  expect_identical(format_field_order("yyyy-mm-dd"), "md")
  expect_true(is.na(format_field_order("mmm-yy")))  # no day field at all
})

test_that("column references convert both ways", {
  expect_equal(col_ref_to_index(c("A1", "B2", "Z9", "AA1", "AB10")), c(1, 2, 26, 27, 28))
  expect_identical(index_to_col_ref(c(1, 26, 27, 28)), c("A", "Z", "AA", "AB"))
})
