#' Install the python-pptx dependency
#'
#' Install the Python library used by rpptx into a virtual environment or
#' Conda environment. Reticulate can also provision the dependency when it
#' selects a managed environment.
#'
#' @param method Installation method passed to [reticulate::py_install()].
#'   Use `"auto"` to let reticulate choose, `"virtualenv"` to use a virtual
#'   environment where supported, or `"conda"` to use Conda.
#' @param conda Path to the Conda executable, or `"auto"` to let reticulate
#'   locate it.
#'
#' @details The destination follows [reticulate::py_install()]. It defaults to
#'   the `r-reticulate` environment unless `RETICULATE_PYTHON_ENV` names an
#'   environment. To use a specific Python environment, select it before the
#'   first Python-backed operation with [reticulate::use_python()] or
#'   `RETICULATE_PYTHON`. The selected environment needs Python 3.8 or later
#'   and python-pptx 1.0.2 or later.
#'
#' @return Called for its side effect of installing the dependency.
#' @export
install_pptx <- function(method = "auto", conda = "auto") {
  reticulate::py_install(
    python_pptx_requirement, method = method, conda = conda, pip = TRUE
  )
}
