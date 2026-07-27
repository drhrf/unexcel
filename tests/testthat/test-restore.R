test_that("in-range whole numbers are restored and nothing else is", {
  expect_equal(restore_day_month(c(45746, 12.5, 45823)), c(30.3, 12.5, 15.6))
  expect_equal(restore_day_month(c(1, 2, 3)), c(1, 2, 3))
  expect_equal(restore_day_month(45746.5), 45746.5)
})

test_that("the guardrails are respected", {
  # below low_serial
  expect_equal(restore_day_month(19999), 19999)
  # above high_serial
  expect_equal(restore_day_month(65001), 65001)
  # in range but resolving outside year_window
  expect_equal(restore_day_month(45746, year_window = 1990:2000), 45746)
  # 19999 is 1954-10-02, outside both the serial range and the year window;
  # it takes widening both to restore it
  expect_equal(restore_day_month(19999, low_serial = 10000), 19999)
  expect_equal(
    restore_day_month(19999, low_serial = 10000, year_window = 1950:2035),
    2.1
  )
})

test_that("date_system is honoured", {
  expect_equal(restore_day_month(45746, date_system = "1900"), 30.3)
  expect_equal(restore_day_month(44284, date_system = "1904"), 30.3)
  # the same serial is 2021-03-29 under the 1900 system: four years and a day off
  expect_equal(restore_day_month(44284, date_system = "1900"), 29.3)
})

test_that("order swaps day and month", {
  expect_equal(restore_day_month(45746, order = "md"), 3.3)
  expect_equal(restore_day_month(45992, order = "md"), 12.1)
})

test_that("character output preserves trailing zeros and non-numeric entries", {
  expect_identical(
    restore_day_month(c(45933, 12.5), output = "character"),
    c("3.10", "12.5")
  )
  expect_identical(
    restore_day_month(c("45746", "n/a", "45823")),
    c("30.3", "n/a", "15.6")
  )
})

test_that("Date input is converted directly", {
  d <- as.Date(c("2025-03-30", "2025-06-15"))
  expect_equal(restore_day_month(d), c(30.3, 15.6))
  expect_equal(restore_day_month(d, order = "md"), c(3.3, 6.15))
  # outside the year window, the date is left as its character form
  expect_identical(restore_day_month(as.Date("1950-01-02")), "1950-01-02")
})

test_that("NA and empty input survive", {
  expect_true(is.na(restore_day_month(NA)))
  expect_equal(restore_day_month(numeric(0)), numeric(0))
  expect_equal(restore_day_month(c(45746, NA)), c(30.3, NA))
})

test_that("origin_mode is accepted but auto-detection now warns", {
  expect_equal(restore_day_month(45746, origin_mode = "1900"), 30.3)
  expect_equal(restore_day_month(44284, origin_mode = "1904"), 30.3)
  expect_warning(restore_day_month(45746, origin_mode = "auto"), "guesses the date system")
  expect_equal(
    suppressWarnings(
      restore_day_month(45746, origin_mode = "auto", ref_date = as.Date("2025-06-01"))
    ),
    30.3
  )
})

test_that("fix_serial_columns picks serial-dominated columns only", {
  df <- data.frame(a = c(45746, 45823), b = c(1.2, 3.4), c = c("x", "y"))
  out <- fix_serial_columns(df)
  expect_equal(out$a, c(30.3, 15.6))
  expect_equal(out$b, c(1.2, 3.4))
  expect_identical(out$c, c("x", "y"))
})

test_that("pmin controls how eagerly a column is selected", {
  df <- data.frame(a = c(45746, 45823, 1.5, 2.5))
  expect_equal(fix_serial_columns(df, pmin = 0.9)$a, c(45746, 45823, 1.5, 2.5))
  expect_equal(fix_serial_columns(df, pmin = 0.4)$a, c(30.3, 15.6, 1.5, 2.5))
})

test_that("naming cols removes the selection heuristic", {
  df <- data.frame(a = c(45746, 45823), b = c(45000, 45120))
  # both columns look like serials, but only `a` is meant
  expect_equal(fix_serial_columns(df, cols = "a")$b, c(45000, 45120))
  expect_equal(fix_serial_columns(df, cols = 1)$a, c(30.3, 15.6))
  expect_error(fix_serial_columns(df, cols = "zzz"), "not found")
  expect_error(fix_serial_columns(list(a = 1)), "must be a data frame")
})

test_that("a frame with nothing to fix comes back unchanged", {
  df <- data.frame(a = 1:3, b = letters[1:3])
  expect_identical(fix_serial_columns(df), df)
})

test_that("the file-driven and value-driven paths agree when both apply", {
  path <- system.file("extdata", "typed-numbers.xlsx", package = "unexcel")
  from_file <- unexcel_xlsx(path)
  raw <- unexcel_xlsx(path, restore = FALSE)
  expect_equal(
    restore_day_month(raw$dose, date_system = excel_date_system(path)),
    from_file$dose
  )
})
