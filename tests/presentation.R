was_python_active <- reticulate::py_available(initialize = FALSE)
library(rpptx)
stopifnot(identical(reticulate::py_available(initialize = FALSE), was_python_active))

example_template <- system.file("examples", "survey-template.pptx", package = "rpptx",
                                mustWork = TRUE)

expect_equal <- function(actual, expected) {
  difference <- all.equal(actual, expected)
  if (!isTRUE(difference)) {
    stop(paste(deparse(substitute(actual)), collapse = " "), ": ",
         paste(difference, collapse = "; "), call. = FALSE)
  }
}

expect_error <- function(expr, pattern) {
  error <- tryCatch({
    force(expr)
    NULL
  }, error = identity)
  if (is.null(error)) {
    stop("Expected an error from ", deparse(substitute(expr)), call. = FALSE)
  }
  if (!grepl(pattern, conditionMessage(error), ignore.case = TRUE)) {
    stop("Unexpected error from ", deparse(substitute(expr)), ": ",
         conditionMessage(error), call. = FALSE)
  }
}

test_presentation <- function() {
  fixture <- new.env()
  reticulate::source_python("fixtures.py", envir = fixture)

  files <- tempfile("rpptx-")
  dir.create(files)
  on.exit(unlink(files, recursive = TRUE))
  template <- file.path(files, "template.pptx")
  output <- file.path(files, "output.pptx")
  tall <- file.path(files, "tall.png")
  wide <- file.path(files, "wide.png")
  fixture$make_fixture(template, tall, wide)

  example <- presentation(example_template)
  replace_text(example, "overview-title", "Updated survey overview")
  stopifnot(get_slide_id(example, 1) > 0)
  expect_error(get_slide_id(presentation(NULL), 1), "slide")

  pres <- presentation(template)
  slide_ids <- c(get_slide_id(pres, 1), get_slide_id(pres, 2L))
  stopifnot(length(unique(slide_ids)) == 2L, all(slide_ids > 0))
  expect_error(get_slide_id(pres, 0), "slide_num")
  expect_error(get_slide_id(pres, 1.5), "slide_num")
  expect_error(get_slide_id(pres, 3), "slide")

  expect_error(replace_text(pres, "missing", "Ignored"), "label")
  expect_error(replace_text(pres, "duplicate", "Ignored"), "more than one|duplicate")
  expect_error(replace_text(pres, "portrait", "Ignored"), "text")
  replace_text(pres, "heading", "R\u00e9sum\u00e9\nSecond line")
  replace_text(pres, "empty text", "Added to empty text box")
  replace_text(pres, "caption", "Updated inside group")

  expect_error(replace_table(pres, "scores", data.frame(Team = "A")), "rows|column")
  replace_table(pres, "scores", data.frame(
    Team = factor(c("North", "South")), Score = c(10, NA_real_)
  ))
  replace_table(pres, "merged scores", matrix(
    c("Shared", "Covered slot", "Left", "Right"), nrow = 2L, byrow = TRUE
  ), col_names = FALSE)

  initial_picture <- fixture$inspect_picture(pres, tall)
  expect_error(replace_image(pres, "portrait", file.path(files, "missing.png")),
               "file|image")
  expect_equal(fixture$inspect_picture(pres, tall), initial_picture)
  replace_image(pres, "portrait", tall, new_height = FALSE)
  tall_picture <- fixture$inspect_picture(pres, tall)
  expect_equal(tall_picture$geometry, initial_picture$geometry)
  stopifnot(tall_picture$matches)
  replace_image(pres, "portrait", wide)

  original_chart <- fixture$inspect_chart(pres, "columns")
  replace_category_plot(pres, "columns", data.frame(
    Category = c("Q1", "Q2"), North = c(4, 6), South = c(NA_real_, 9)
  ))
  chart <- fixture$inspect_chart(pres, "columns")
  expect_equal(chart$type, original_chart$type)
  expect_equal(unlist(chart$categories), c("Q1", "Q2"))
  expect_equal(unlist(chart$series), c("North", "South"))
  expect_equal(unlist(chart$values[[1]]), c(4, 6))
  stopifnot(is.null(chart$values[[2]][[1]]))
  expect_equal(chart$values[[2]][[2]], 9)
  expect_error(replace_category_plot(pres, "columns", data.frame(
    Category = "Q3", Count = Inf
  )), "data|finite")
  expect_error(replace_donut_plot(pres, "columns", 0.5), "doughnut|donut")
  expect_equal(fixture$inspect_chart(pres, "columns"), chart)
  singleton <- data.frame(Category = "=1+1", Count = 12)
  names(singleton)[2L] <- "{=2+2}"
  expect_error(replace_category_plot(pres, "scatter", singleton), "category chart")
  replace_category_plot(pres, "columns", singleton)
  expect_error(replace_donut_plot(pres, "donut", 1.5), "percent_favorable")
  replace_donut_plot(pres, "donut", 0.7)

  expect_error(save_pres(pres, file.path(files, "missing", "deck.pptx")), "save|path|directory")
  save_pres(pres, output)
  stopifnot(file.exists(output))

  saved <- presentation(output)
  expect_equal(c(get_slide_id(saved, 1), get_slide_id(saved, 2)), slide_ids)
  heading <- fixture$inspect_text(saved, 0L, "heading")
  expect_equal(heading$text, "R\u00e9sum\u00e9\vSecond line")
  expect_equal(heading$paragraphs, 1)
  stopifnot(heading$first_bold)
  expect_equal(fixture$inspect_text(saved, 0L, "empty text")$text,
               "Added to empty text box")
  expect_equal(fixture$inspect_text(saved, 0L, "caption", "text group")$text,
               "Updated inside group")
  expect_equal(fixture$inspect_text(saved, 0L, "duplicate")$text, "First duplicate")
  expect_equal(fixture$inspect_text(saved, 1L, "duplicate")$text, "Second duplicate")
  original <- presentation(template)
  expect_equal(fixture$inspect_text(original, 0L, "heading")$text,
               "Original heading\nOld paragraph")

  table <- fixture$inspect_table(saved, "scores")
  expect_equal(unlist(table$cells), c("Team", "Score", "North", "10", "South", ""))
  stopifnot(table$first_italic)
  merged <- fixture$inspect_table(saved, "merged scores")
  expect_equal(unlist(merged$cells), c("Shared", "", "Left", "Right"))
  stopifnot(merged$first_merge_origin, merged$second_spanned)

  picture <- fixture$inspect_picture(saved, wide)
  expect_equal(picture$geometry[1:3], initial_picture$geometry[1:3])
  expect_equal(picture$geometry[[4]], initial_picture$geometry[[3]] / 4)
  expect_equal(picture$rotation, initial_picture$rotation)
  expect_equal(picture$shape_id, initial_picture$shape_id)
  expect_equal(picture$shape_order, initial_picture$shape_order)
  expect_equal(picture$crop_top, 0)
  stopifnot(picture$matches)

  chart <- fixture$inspect_chart(saved, "columns")
  expect_equal(unlist(chart$categories), "=1+1")
  expect_equal(unlist(chart$series), "{=2+2}")
  expect_equal(unlist(chart$values[[1]]), 12)
  expect_equal(unlist(fixture$inspect_chart_workbook_labels(saved, "columns")),
               c("=1+1", "{=2+2}"))
  donut <- fixture$inspect_chart(saved, "donut")
  expect_equal(unlist(donut$categories), c("Favorable", "Unfavorable"))
  expect_equal(unlist(donut$values[[1]]), c(0.7, 0.3))
}

# An R package check should use an available interpreter without provisioning one.
if (!nzchar(Sys.getenv("RETICULATE_USE_MANAGED_VENV"))) {
  Sys.setenv(RETICULATE_USE_MANAGED_VENV = "no")
}
if (reticulate::py_module_available("pptx")) {
  test_presentation()
} else {
  message("Skipping PowerPoint integration tests because python-pptx is unavailable.")
}
