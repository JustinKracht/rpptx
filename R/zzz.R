rpptx_py <- NULL
pptx <- NULL
python_pptx_requirement <- "python-pptx>=1.0.2"

.onLoad <- function(libname, pkgname) {
  reticulate::py_require(python_pptx_requirement, python_version = ">=3.8")
  pptx <<- reticulate::import("pptx", delay_load = TRUE)
  rpptx_py <<- reticulate::import_from_path(
    "rpptx_py",
    path = system.file("python", package = pkgname, mustWork = TRUE),
    delay_load = TRUE
  )
}
