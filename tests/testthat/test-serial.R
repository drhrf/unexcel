test_that("serial_to_day_month is exact given a system and an order", {
  # 45746 is 2025-03-30 under the 1900 system
  expect_equal(serial_to_day_month(45746), 30.3)
  expect_equal(serial_to_day_month(45823), 15.6)
  expect_equal(serial_to_day_month(45992), 1.12)

  # The same serial is 2029-03-31 under the 1904 system
  expect_equal(serial_to_day_month(45746, date_system = "1904"), 31.3)
})

test_that("order swaps the fields", {
  expect_equal(serial_to_day_month(45746, order = "dm"), 30.3)
  expect_equal(serial_to_day_month(45746, order = "md"), 3.3)
  expect_equal(serial_to_day_month(45933, order = "md"), 10.3)
})

test_that("character output keeps a trailing zero that numeric cannot", {
  expect_identical(serial_to_day_month(45933, output = "character"), "3.10")
  expect_equal(serial_to_day_month(45933), 3.1)
})

test_that("non-whole and non-finite values give NA", {
  expect_true(is.na(serial_to_day_month(45746.5)))
  expect_true(is.na(serial_to_day_month(NA)))
  expect_true(is.na(serial_to_day_month(Inf)))
  expect_true(is.na(serial_to_day_month("not a number")))
})

test_that("vectorisation preserves length and order", {
  x <- c(45746, NA, 45823, 45933)
  expect_length(serial_to_day_month(x), 4L)
  expect_equal(serial_to_day_month(x)[c(1, 3)], c(30.3, 15.6))
  expect_true(is.na(serial_to_day_month(x)[2]))
})

test_that("excel_origin reproduces the systems Excel uses", {
  expect_equal(excel_origin("1900"), as.Date("1899-12-30"))
  expect_equal(excel_origin("1904"), as.Date("1904-01-01"))
  # The 1900 origin compensates for Excel's phantom 1900-02-29
  expect_equal(as.Date(45746, origin = excel_origin("1900")), as.Date("2025-03-30"))
  # The two systems are exactly 1462 days apart
  expect_equal(
    as.numeric(excel_origin("1904") - excel_origin("1900")),
    1462
  )
})

test_that("invalid arguments are rejected", {
  expect_error(serial_to_day_month(45746, date_system = "2000"))
  expect_error(serial_to_day_month(45746, order = "ymd"))
})
