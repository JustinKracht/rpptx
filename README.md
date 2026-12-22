<img src="man/figures/logo.svg" alt="rpptx hex sticker" width="136" align="right">

# rpptx

**Create tailored PowerPoint decks from an existing design.** Start with a `.pptx` that has the layout you need. Name the shapes you want to update once in PowerPoint, then use R to fill them and save a separate deck for each team, audience, or reporting period.

rpptx was built to produce customized engagement survey decks for more than 90 leaders from a template designed by another team. Each leader’s plots were generated in R and swapped into the template’s picture placeholders with `replace_image()`. The package can also update text, table cells, and the data behind editable PowerPoint charts.

## Installation

```r
# install.packages("remotes")
remotes::install_github("JustinKracht/rpptx")
```

rpptx uses the Python library [python-pptx](https://python-pptx.readthedocs.io/) through [reticulate](https://rstudio.github.io/reticulate/). It can edit files without opening PowerPoint. Reticulate can provision a managed Python environment on first use. For an existing Python environment, install `python-pptx` 1.0.2 or later there and set `RETICULATE_PYTHON` to that environment's Python executable before starting R. You can also install the dependency from R with `rpptx::install_pptx()`.

## Quick start

```r
library(rpptx)

template <- system.file("examples", "survey-template.pptx", package = "rpptx")
pres <- presentation(template)

replace_text(pres, "overview-title", "July survey overview")
replace_table(pres, "summary-table", data.frame(
  Team = c("North", "South"),
  Responses = c(41, 52)
))
replace_category_plot(pres, "region-chart", data.frame(
  Region = c("North", "South"),
  Responses = c(41, 52)
))
replace_donut_plot(pres, "response-mix", 0.72)

output <- tempfile(fileext = ".pptx")
save_pres(pres, output)
output
```

In your own template, open PowerPoint's **Selection Pane** and rename the shapes you want to update. The functions match those names exactly across the deck. Use a unique name for each target. Each replacement edits the presentation in memory. Call `save_pres()` with an output path to write the result.

| Function | Template target |
| --- | --- |
| `replace_text()` | A shape with a text frame |
| `replace_image()` | An embedded picture |
| `replace_table()` | A PowerPoint table of matching dimensions |
| `replace_category_plot()` | An editable, single-plot category chart |
| `replace_donut_plot()` | An editable doughnut chart |
| `get_slide_id()` | A 1-based slide position |

See the [quick-start vignette](vignettes/quick-start.Rmd) for an image example, formatting behavior, and a batch workflow. Open it from R with `vignette("quick-start", package = "rpptx")` when the vignette has been built.
