#' Edit PowerPoint templates in R
#'
#' Open a `.pptx` template, update the contents of named shapes, and save a
#' customized presentation. The package uses python-pptx through reticulate.
#'
#' @details In PowerPoint, use the Selection Pane to assign a unique name to
#'   each shape you plan to edit. The replacement functions use this name to
#'   find the shape anywhere in the presentation, including within groups.
#'   Each replacement edits the open presentation in memory.
#'
#' @seealso [presentation()], [save_pres()], [replace_text()], [replace_image()],
#'   [replace_table()], [replace_category_plot()], [replace_donut_plot()],
#'   [install_pptx()]
#' @keywords internal
"_PACKAGE"
