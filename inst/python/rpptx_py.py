"""Find and edit named PowerPoint shapes for the R package."""

from copy import deepcopy
from functools import cached_property
from io import BytesIO
from math import isfinite
from numbers import Real
from operator import index

from lxml.etree import Element
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.oxml.ns import qn
from pptx.shapes.group import GroupShape
from pptx.shapes.picture import Picture
from xlsxwriter import Workbook


class _LiteralCategoryChartData(CategoryChartData):
    @cached_property
    def xlsx_blob(self):
        """Write chart labels as literal strings in the embedded workbook."""
        buffer = BytesIO()
        with Workbook(buffer, {"in_memory": True}) as workbook:
            worksheet = workbook.add_worksheet()
            # Match python-pptx's layout for a single level of categories.
            for row, category in enumerate(self.categories, start=1):
                worksheet.write_string(row, 0, category.label)
            for column, series in enumerate(self, start=1):
                worksheet.write_string(0, column, series.name)
                worksheet.write_column(1, column, series.values)
        return buffer.getvalue()


def _slide_index(pres, slide_num):
    """Convert a valid 1-based slide number to a Python index."""
    slide_num = index(slide_num)
    if not 1 <= slide_num <= len(pres.slides):
        raise ValueError(f"Slide number {slide_num} is out of range.")
    return slide_num - 1


def get_slide_id(pres, slide_num):
    """Return the stable ID of a slide given its 1-based position."""
    return pres.slides[_slide_index(pres, slide_num)].slide_id


def _named_shapes(shapes, label):
    """Yield shapes whose exact names match, including shapes in groups."""
    for shape in shapes:
        if shape.name == label:
            yield shape
        if isinstance(shape, GroupShape):
            yield from _named_shapes(shape.shapes, label)


def get_shape_with_label(pres, label, slide_num=None):
    """Find a single named shape, optionally within a 1-based slide number."""
    slides = (
        pres.slides
        if slide_num is None
        else [pres.slides[_slide_index(pres, slide_num)]]
    )
    matches = (
        shape for slide in slides for shape in _named_shapes(slide.shapes, label)
    )
    shape = next(matches, None)
    if shape is None:
        raise ValueError(f"No object with the specified label {label!r} was found.")
    if next(matches, None) is not None:
        raise ValueError(f"More than one shape with that label was found ({label!r}).")
    return shape


def get_slide_index_with_label(pres, label):
    """Find the 0-based index of the single slide containing a named shape."""
    matches = [
        slide_idx
        for slide_idx, slide in enumerate(pres.slides)
        if next(_named_shapes(slide.shapes, label), None) is not None
    ]
    if not matches:
        raise ValueError(f"No object with the specified label {label!r} was found.")
    if len(matches) > 1:
        raise ValueError(f"More than one slide contains an object named {label!r}.")
    return matches[0]


def py_replace_category_plot(
    pres, label, categories, series_levels, series_values, donut_only=False
):
    """Replace data in a single-plot category chart."""
    shape = get_shape_with_label(pres, label)
    if not shape.has_chart:
        raise ValueError(f"Shape {label!r} is not a chart.")
    chart = shape.chart
    if len(chart.plots) != 1 or not len(chart.series):
        raise ValueError(
            f"Chart {label!r} must have a single plot with existing series."
        )

    chart_type = chart.chart_type
    if chart_type.name.startswith(("XY_SCATTER", "BUBBLE")):
        raise ValueError(f"Chart {label!r} must be a category chart.")
    if donut_only and chart_type not in (
        XL_CHART_TYPE.DOUGHNUT,
        XL_CHART_TYPE.DOUGHNUT_EXPLODED,
    ):
        raise ValueError(f"Chart {label!r} must be a doughnut chart.")
    if "PIE" in chart_type.name and len(series_levels) != 1:
        raise ValueError(f"Pie chart {label!r} must have one series.")

    if not categories or not series_levels or len(series_levels) != len(series_values):
        raise ValueError(
            "Chart data must contain categories and matching series names and values."
        )
    if any(len(values) != len(categories) for values in series_values):
        raise ValueError("Each chart series must have one value per category.")
    if any(
        value is not None
        and (
            isinstance(value, bool)
            or not isinstance(value, Real)
            or not isfinite(value)
        )
        for values in series_values
        for value in values
    ):
        raise ValueError("Chart values must be finite numbers or missing.")

    # Validate text before python-pptx starts changing the chart XML.
    xml_label = Element("label")
    for text in (*categories, *series_levels):
        xml_label.text = text

    data = _LiteralCategoryChartData()
    data.categories = categories
    for series_name, values in zip(series_levels, series_values):
        data.add_series(series_name, values)

    # Generate the worksheet before mutating the chart, in case the input cannot be written.
    _ = data.xlsx_blob
    chart.replace_data(data)


def py_replace_image(pres, label, new_image, new_height=True):
    """Replace an embedded picture in place, resetting its source crop."""
    picture = get_shape_with_label(pres, label)
    if not isinstance(picture, Picture) or picture._element.blip_rId is None:
        raise ValueError(f"Shape {label!r} is not an embedded picture image.")

    fill = picture._element.blipFill
    old_blip = fill.blip
    old_links = set(old_blip.xpath(".//@r:*"))
    slide_part = picture.part
    image_part, rel_id = slide_part.get_or_add_image_part(new_image)

    if new_height:
        _, height = image_part.scale(picture.width, None)
        # Picture placeholders can inherit their transform from the layout.
        # Read those dimensions before creating a slide-local transform.
        left, top, width = picture.left, picture.top, picture.width
        picture.left, picture.top, picture.width, picture.height = (
            left,
            top,
            width,
            height,
        )

    # A PowerPoint-generated image can have an extension with a second source, such as SVG.
    # Replacing the blip also removes any alternate sources associated with the old image.
    fill.remove(old_blip)
    fill.get_or_add_blip().rEmbed = rel_id
    if fill.srcRect is not None:
        fill.remove(fill.srcRect)

    used_links = set(slide_part._element.xpath("//@r:*"))
    for old_link in old_links - used_links:
        if old_link in slide_part.rels:
            slide_part.drop_rel(old_link)


def _replace_text_frame(text_frame, text):
    """Replace all text using the first paragraph and its first run's styling."""
    paragraph = text_frame.paragraphs[0]
    first_run = next(iter(paragraph.runs), None)
    run_style = None if first_run is None else first_run._r.rPr
    lines = (
        text.replace("\r\n", "\n").replace("\r", "\n").replace("\v", "\n").split("\n")
    )
    text_frame.clear()

    for line_number, line in enumerate(lines):
        if line_number:
            paragraph.add_line_break()
        run = paragraph.add_run()
        if run_style is not None:
            run._r.insert(0, deepcopy(run_style))
        run.text = line


def py_replace_table(pres, label, new_table, new_table_shape):
    """Replace table cells in row-major order without changing the table layout."""
    shape = get_shape_with_label(pres, label)
    if not shape.has_table:
        raise ValueError(f"Shape {label!r} is not a table.")
    table = shape.table
    table_dims = (len(table.rows), len(table.columns))
    if table_dims != tuple(new_table_shape):
        raise ValueError(
            "The number of rows and columns in the new table does not match the old table."
        )
    if len(new_table) != table_dims[0] * table_dims[1]:
        raise ValueError("Replacement data must contain one value per table cell.")
    if any(not isinstance(value, str) for value in new_table):
        raise ValueError("Replacement table values must be strings.")

    for cell, value in zip(table.iter_cells(), new_table):
        if not cell.is_spanned:
            _replace_text_frame(cell.text_frame, value)


def py_replace_text(pres, label, new_text):
    """Replace the contents of a named shape with a text frame."""
    shape = get_shape_with_label(pres, label)
    if not shape.has_text_frame:
        raise ValueError(f"Shape {label!r} does not have a text frame.")
    _replace_text_frame(shape.text_frame, new_text)
