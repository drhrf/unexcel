# Build the example workbooks shipped in inst/extdata.
# Hand-written so that the number formats and the date1904 flag are exactly
# what the package's tests need to assert against.

serial <- function(d, system = "1900") {
  origin <- if (system == "1904") as.Date("1904-01-01") else as.Date("1899-12-30")
  as.numeric(as.Date(d) - origin)
}

esc <- function(x) {
  x <- gsub("&", "&amp;", x, fixed = TRUE)
  x <- gsub("<", "&lt;", x, fixed = TRUE)
  gsub(">", "&gt;", x, fixed = TRUE)
}

col_ref <- function(i) {
  out <- ""
  while (i > 0) {
    r <- (i - 1L) %% 26L
    out <- paste0(LETTERS[r + 1L], out)
    i <- (i - 1L) %/% 26L
  }
  out
}

# cells: list of rows; each row a list of list(v=, style=, type=)
sheet_xml <- function(rows) {
  body <- vapply(seq_along(rows), function(ri) {
    cells <- rows[[ri]]
    cx <- vapply(seq_along(cells), function(ci) {
      cell <- cells[[ci]]
      if (is.null(cell)) return("")
      s <- if (is.null(cell$style)) 0L else cell$style
      ref <- paste0(col_ref(ci), ri)
      if (identical(cell$type, "inlineStr")) {
        sprintf('<c r="%s" s="%d" t="inlineStr"><is><t>%s</t></is></c>',
                ref, s, esc(cell$v))
      } else {
        sprintf('<c r="%s" s="%d"><v>%s</v></c>', ref, s, format(cell$v, scientific = FALSE))
      }
    }, character(1))
    sprintf('<row r="%d">%s</row>', ri, paste0(cx, collapse = ""))
  }, character(1))

  paste0(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
    "<sheetData>", paste0(body, collapse = ""), "</sheetData></worksheet>"
  )
}

styles_xml <- paste0(
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
  '<numFmts count="2">',
  '<numFmt numFmtId="164" formatCode="d/m/yyyy"/>',
  '<numFmt numFmtId="165" formatCode="m/d/yy"/>',
  "</numFmts>",
  '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>',
  '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>',
  '<borders count="1"><border/></borders>',
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>',
  '<cellXfs count="5">',
  '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>',
  '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
  '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
  '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
  '<xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
  "</cellXfs>",
  '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>',
  "</styleSheet>"
)

workbook_xml <- function(sheets, date1904 = FALSE) {
  pr <- if (date1904) '<workbookPr date1904="1"/>' else "<workbookPr/>"
  tags <- vapply(seq_along(sheets), function(i) {
    sprintf('<sheet name="%s" sheetId="%d" r:id="rId%d"/>', esc(sheets[i]), i, i)
  }, character(1))
  paste0(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"',
    ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
    pr, "<sheets>", paste0(tags, collapse = ""), "</sheets></workbook>"
  )
}

wb_rels_xml <- function(n) {
  tags <- vapply(seq_len(n), function(i) {
    sprintf(paste0('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/',
                   'officeDocument/2006/relationships/worksheet" Target="worksheets/sheet%d.xml"/>'),
            i, i)
  }, character(1))
  paste0(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
    paste0(tags, collapse = ""),
    sprintf(paste0('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/',
                   'officeDocument/2006/relationships/styles" Target="styles.xml"/>'), n + 1),
    "</Relationships>"
  )
}

content_types_xml <- function(n) {
  tags <- vapply(seq_len(n), function(i) {
    sprintf(paste0('<Override PartName="/xl/worksheets/sheet%d.xml" ContentType=',
                   '"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'), i)
  }, character(1))
  paste0(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
    '<Default Extension="xml" ContentType="application/xml"/>',
    '<Override PartName="/xl/workbook.xml" ContentType=',
    '"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
    paste0(tags, collapse = ""),
    '<Override PartName="/xl/styles.xml" ContentType=',
    '"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    "</Types>"
  )
}

root_rels_xml <- paste0(
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/',
  'relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
)

write_xlsx <- function(path, sheet_names, sheet_docs, date1904 = FALSE, transform = identity) {
  dir <- tempfile()
  dir.create(file.path(dir, "_rels"), recursive = TRUE)
  dir.create(file.path(dir, "xl", "_rels"), recursive = TRUE)
  dir.create(file.path(dir, "xl", "worksheets"), recursive = TRUE)

  writeLines(content_types_xml(length(sheet_docs)), file.path(dir, "[Content_Types].xml"), useBytes = TRUE)
  writeLines(root_rels_xml, file.path(dir, "_rels", ".rels"), useBytes = TRUE)
  writeLines(transform(workbook_xml(sheet_names, date1904)), file.path(dir, "xl", "workbook.xml"), useBytes = TRUE)
  writeLines(wb_rels_xml(length(sheet_docs)), file.path(dir, "xl", "_rels", "workbook.xml.rels"), useBytes = TRUE)
  writeLines(transform(styles_xml), file.path(dir, "xl", "styles.xml"), useBytes = TRUE)
  for (i in seq_along(sheet_docs)) {
    writeLines(transform(sheet_docs[[i]]), file.path(dir, "xl", "worksheets", sprintf("sheet%d.xml", i)), useBytes = TRUE)
  }

  path <- file.path(normalizePath(dirname(path)), basename(path))
  if (file.exists(path)) unlink(path)
  old <- setwd(dir)
  on.exit(setwd(old), add = TRUE)
  files <- list.files(".", recursive = TRUE, all.files = TRUE, no.. = TRUE)
  utils::zip(path, files, flags = "-Xq")
  invisible(path)
}

txt <- function(v) list(v = v, type = "inlineStr")
num <- function(v, style = 0L) list(v = v, style = style)

# ---- typed-numbers.xlsx --------------------------------------------------
# `dose` was typed as 30.3, 15.6, 3.10, 1.12, 28.2 and auto-converted by a
# day-first locale. `reading` holds ordinary numbers that fall squarely inside
# the plausible serial range -- the case a magnitude heuristic gets wrong.
dose_dates <- c("2025-03-30", "2025-06-15", "2025-10-03", "2025-12-01", "2025-02-28")
visit_dates <- c("2025-01-07", "2025-02-11", "2025-03-04", "2025-04-09", "2025-05-06")

s1 <- list(
  list(txt("sample"), txt("dose"), txt("weight"), txt("reading"), txt("visit")),
  list(txt("S1"), num(serial(dose_dates[1]), 1L), num(70.5, 4L), num(45000), num(serial(visit_dates[1]), 3L)),
  list(txt("S2"), num(serial(dose_dates[2]), 1L), num(62.1, 4L), num(45120), num(serial(visit_dates[2]), 3L)),
  list(txt("S3"), num(serial(dose_dates[3]), 1L), num(80.0, 4L), num(45230), num(serial(visit_dates[3]), 3L)),
  list(txt("S4"), num(serial(dose_dates[4]), 1L), num(55.4, 4L), num(45310), num(serial(visit_dates[4]), 3L)),
  list(txt("S5"), num(serial(dose_dates[5]), 1L), num(91.2, 4L), num(45400), num(serial(visit_dates[5]), 3L))
)

# A month-first sheet: the same underlying serials, formatted "m/d/yy".
s2 <- list(
  list(txt("sample"), txt("dose")),
  list(txt("S1"), num(serial(dose_dates[1]), 2L)),
  list(txt("S2"), num(serial(dose_dates[2]), 2L)),
  list(txt("S3"), num(serial(dose_dates[3]), 2L))
)

write_xlsx(
  "inst/extdata/typed-numbers.xlsx",
  c("day-first", "month-first"),
  list(sheet_xml(s1), sheet_xml(s2))
)

# ---- legacy-1904.xlsx ----------------------------------------------------
# The same typed values in a workbook that declares the 1904 system, so the
# serials differ by 1462 days. Reading date1904 gets it right; guessing from
# magnitude alone does not.
s3 <- list(
  list(txt("sample"), txt("dose")),
  list(txt("S1"), num(serial(dose_dates[1], "1904"), 1L)),
  list(txt("S2"), num(serial(dose_dates[2], "1904"), 1L)),
  list(txt("S3"), num(serial(dose_dates[3], "1904"), 1L))
)

write_xlsx("inst/extdata/legacy-1904.xlsx", "doses", list(sheet_xml(s3)), date1904 = TRUE)

# ---- prefixed-1904.xlsx --------------------------------------------------
# The same values with an explicit SpreadsheetML namespace prefix.
prefix_spreadsheetml <- function(doc) {
  doc <- sub('xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"',
             'xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"',
             doc, fixed = TRUE)
  gsub("(<\\/?)([[:alpha:]])", "\\1x:\\2", doc)
}
write_xlsx("inst/extdata/prefixed-1904.xlsx", "doses", list(sheet_xml(s3)),
           date1904 = TRUE, transform = prefix_spreadsheetml)

cat("wrote:\n")
print(file.info(list.files("inst/extdata", full.names = TRUE))["size"])
cat("1900 dose serials:", serial(dose_dates), "\n")
cat("1904 dose serials:", serial(dose_dates, "1904"), "\n")
cat("visit serials:", serial(visit_dates), "\n")
