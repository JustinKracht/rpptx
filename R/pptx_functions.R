#' Open a PowerPoint presentation
#'
#' @param path Path to an existing `.pptx` file. Use `NULL` to create a new
#'   presentation from python-pptx's built-in template.
#'
#' @return A Python Presentation object. Replacement functions modify this
#'   object in memory. Use [save_pres()] to write the changes to disk.
#' @export
presentation <- function(path) {
  if (!is.null(path)) {
    check_string(path, "path")
    path <- path.expand(path)
  }
  pptx$Presentation(path)
}

#' Save a PowerPoint presentation
#'
#' @param pres Presentation object returned by [presentation()].
#' @param path Destination file path, conventionally ending in `.pptx`. An
#'   existing file at this path is overwritten.
#'
#' @return Invisibly returns `NULL`.
#' @export
save_pres <- function(pres, path) {
  check_string(path, "path")
  path <- path.expand(path)
  tryCatch(
    pres$save(path),
    error = function(e) {
      stop(
        "Could not save the presentation to ", shQuote(path), ". ",
        conditionMessage(e), call. = FALSE
      )
    }
  )
  invisible(NULL)
}

check_string <- function(value, argument, allow_empty = FALSE) {
  if (!is.character(value) || !is.null(dim(value)) || length(value) != 1L ||
      is.na(value) ||
      (!allow_empty && !nzchar(value))) {
    requirement <- if (allow_empty) "a single string" else "a non-empty string"
    stop("`", argument, "` must be ", requirement, ".", call. = FALSE)
  }
}
