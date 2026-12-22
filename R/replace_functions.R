#' Replace an embedded picture
#'
#' @param pres Presentation object returned by [presentation()].
#' @param label The picture's unique name in PowerPoint's Selection Pane.
#' @param new_image Path to the replacement image.
#' @param new_height If `TRUE` (the default), calculate the replacement height
#'   from its aspect ratio. If `FALSE`, retain the original height, which
#'   may stretch the new image.
#'
#' @details The picture keeps its name, width, position, rotation, and stacking
#'   order. Replacing the picture resets its crop, image-specific effects,
#'   and alternate image sources, such as an embedded SVG.
#'
#' @return Invisibly returns `NULL` after editing `pres` in place.
#' @export
replace_image <- function(pres, label, new_image, new_height = TRUE) {
  check_string(label, "label")
  check_string(new_image, "new_image")
  check_flag(new_height, "new_height")
  invisible(rpptx_py$py_replace_image(
    pres, label, path.expand(new_image), new_height
  ))
}

#' Replace the contents of a PowerPoint table
#'
#' @param pres Presentation object returned by [presentation()].
#' @param label The table shape's unique name in PowerPoint's Selection Pane.
#' @param new_table A data frame or matrix whose values can be converted to
#'   text. Missing cells become empty strings.
#' @param col_names If `TRUE` (the default), use the column names of
#'   `new_table` as the first row.
#'
#' @details The resulting rows and columns, including any header row, must
#'   match the template table's dimensions. Each cell retains the formatting
#'   of its first paragraph and first text run when present. For merged cells,
#'   the value at the top left of the merged area is used.
#'
#' @return Invisibly returns `NULL` after editing `pres` in place.
#' @export
replace_table <- function(pres, label, new_table, col_names = TRUE) {
  check_string(label, "label")
  check_flag(col_names, "col_names")
  columns <- get_data_columns(new_table, "new_table")
  if (length(columns) == 0L || nrow(new_table) + col_names == 0L) {
    stop("`new_table` must provide at least one row and one column.", call. = FALSE)
  }

  headers <- colnames(new_table)
  if (col_names && is.null(headers)) {
    stop("`col_names = TRUE` requires column names in `new_table`.", call. = FALSE)
  }

  text_columns <- lapply(columns, function(column) {
    values <- as.character(column)
    values[is.na(column)] <- ""
    values
  })
  cells <- do.call(cbind, text_columns)
  if (col_names) {
    headers[is.na(headers)] <- ""
    cells <- rbind(headers, cells)
  }

  invisible(rpptx_py$py_replace_table(
    pres, label, as.list(t(cells)), as.list(dim(cells))
  ))
}

#' Replace text in a PowerPoint shape
#'
#' @param pres Presentation object returned by [presentation()].
#' @param label The text shape's unique name in PowerPoint's Selection Pane.
#' @param new_text A string with the replacement text. Use `""` to clear the
#'   shape or include newlines to insert line breaks.
#'
#' @details The replacement uses the shape's first paragraph and the
#'   formatting of its first text run when present.
#'
#' @return Invisibly returns `NULL` after editing `pres` in place.
#' @export
replace_text <- function(pres, label, new_text) {
  check_string(label, "label")
  check_string(new_text, "new_text", allow_empty = TRUE)
  invisible(rpptx_py$py_replace_text(pres, label, new_text))
}

#' Replace data in a PowerPoint category chart
#'
#' @param pres Presentation object returned by [presentation()].
#' @param label The chart shape's unique name in PowerPoint's Selection Pane.
#' @param data A data frame or matrix with at least one row and two columns.
#'   The first column contains category labels. Each remaining column is a
#'   numeric series whose column name becomes its legend label. Use `NA`
#'   for missing values.
#'
#' @details Use this function with a single-plot chart that uses category
#'   data, such as a column, bar, line, pie, or doughnut chart. The chart
#'   stays editable in PowerPoint.
#'
#' @return Invisibly returns `NULL` after editing `pres` in place.
#' @export
replace_category_plot <- function(pres, label, data) {
  check_string(label, "label")
  columns <- get_data_columns(data, "data")
  if (length(columns) < 2L || nrow(data) == 0L) {
    stop("`data` must contain at least one row, a category column, and a series.", call. = FALSE)
  }

  categories <- as.character(columns[[1L]])
  if (anyNA(categories)) {
    stop("The category column in `data` must contain non-missing labels.", call. = FALSE)
  }

  series_names <- colnames(data)[-1L]
  if (is.null(series_names) || anyNA(series_names) || any(!nzchar(series_names))) {
    stop("Each series column in `data` must have a non-empty name.", call. = FALSE)
  }

  series_values <- lapply(columns[-1L], function(series) {
    if (!(is.numeric(series) && !is.complex(series)) &&
        !(is.logical(series) && all(is.na(series)))) {
      stop("Each series column in `data` must contain numeric values.", call. = FALSE)
    }
    if (any(is.infinite(series))) {
      stop("Series in `data` must contain finite numbers or missing values.", call. = FALSE)
    }
    lapply(series, function(value) if (is.na(value)) NULL else value)
  })

  invisible(rpptx_py$py_replace_category_plot(
    pres, label, as.list(categories), as.list(series_names), series_values
  ))
}

#' Replace data in a PowerPoint doughnut chart
#'
#' @param pres Presentation object returned by [presentation()].
#' @param label The chart shape's unique name in PowerPoint's Selection Pane.
#' @param percent_favorable The favorable proportion, a single number between
#'   zero and one.
#'
#' @details Creates a single series named `Series1` with the categories
#'   `Favorable` and `Unfavorable`. The second value is one minus
#'   `percent_favorable`.
#'
#' @return Invisibly returns `NULL` after editing `pres` in place.
#' @export
replace_donut_plot <- function(pres, label, percent_favorable) {
  check_string(label, "label")
  if (!is.numeric(percent_favorable) || is.complex(percent_favorable) ||
      !is.null(dim(percent_favorable)) || length(percent_favorable) != 1L ||
      !is.finite(percent_favorable) ||
      percent_favorable < 0 || percent_favorable > 1) {
    stop("`percent_favorable` must be a number between 0 and 1.", call. = FALSE)
  }

  invisible(rpptx_py$py_replace_category_plot(
    pres, label,
    categories = list("Favorable", "Unfavorable"),
    series_levels = list("Series1"),
    series_values = list(list(percent_favorable, 1 - percent_favorable)),
    donut_only = TRUE
  ))
}

#' Get the persistent ID of a slide
#'
#' @param pres Presentation object returned by [presentation()].
#' @param slide_num Position of the slide in the presentation, counting from
#'   one.
#'
#' @return Integer slide ID stored in the presentation.
#' @export
get_slide_id <- function(pres, slide_num) {
  if (!is.numeric(slide_num) || is.complex(slide_num) ||
      !is.null(dim(slide_num)) || length(slide_num) != 1L ||
      !is.finite(slide_num) || slide_num < 1 || slide_num > .Machine$integer.max ||
      slide_num != trunc(slide_num)) {
    stop("`slide_num` must be a positive whole number.", call. = FALSE)
  }
  rpptx_py$get_slide_id(pres, as.integer(slide_num))
}

check_flag <- function(value, argument) {
  if (!is.logical(value) || !is.null(dim(value)) || length(value) != 1L ||
      is.na(value)) {
    stop("`", argument, "` must be TRUE or FALSE.", call. = FALSE)
  }
}

get_data_columns <- function(data, argument) {
  if (is.data.frame(data)) {
    columns <- unname(as.list(data))
  } else if (is.matrix(data)) {
    columns <- lapply(seq_len(ncol(data)), function(column) data[, column])
  } else {
    stop("`", argument, "` must be a data frame or matrix.", call. = FALSE)
  }
  column_is_vector <- vapply(
    columns, function(column) is.atomic(column) && is.null(dim(column)), logical(1)
  )
  if (!all(column_is_vector)) {
    stop("`", argument, "` must have columns of individual values.", call. = FALSE)
  }
  columns
}
