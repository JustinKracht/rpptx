"""Build and inspect a small presentation for the R integration tests."""

from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZipFile

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches


def make_fixture(deck_path, tall_path, wide_path):
    """Write a template and replacement images without external fixtures."""
    original_path = Path(deck_path).with_name("original.png")
    Image.new("RGB", (160, 80), "white").save(original_path)
    Image.new("RGB", (40, 80), "red").save(tall_path)
    Image.new("RGB", (160, 40), "blue").save(wide_path)

    deck = Presentation()
    for _ in range(2):
        deck.slides.add_slide(deck.slide_layouts[6])
    first, second = deck.slides

    heading = add_text(first, "heading")
    paragraph = heading.text_frame.paragraphs[0]
    run = paragraph.add_run()
    run.text = "Original"
    run.font.bold = True
    paragraph.add_run().text = " heading"
    heading.text_frame.add_paragraph().text = "Old paragraph"
    add_text(first, "empty text")
    add_text(first, "duplicate").text = "First duplicate"
    add_text(second, "duplicate").text = "Second duplicate"
    group = first.shapes.add_group_shape()
    group.name = "text group"
    grouped_text = group.shapes.add_textbox(Inches(0), Inches(1), Inches(2), Inches(1))
    grouped_text.name = "caption"
    grouped_text.text = "Old caption"

    table = first.shapes.add_table(3, 2, Inches(0), Inches(2), Inches(4), Inches(2))
    table.name = "scores"
    paragraph = table.table.cell(0, 0).text_frame.paragraphs[0]
    run = paragraph.add_run()
    run.text = "Old"
    run.font.italic = True
    paragraph.add_run().text = " header"
    table.table.cell(1, 1).text = "Old number"

    merged = first.shapes.add_table(2, 2, Inches(0), Inches(4), Inches(4), Inches(2))
    merged.name = "merged scores"
    merged.table.cell(0, 0).merge(merged.table.cell(0, 1))

    picture = second.shapes.add_picture(
        str(original_path), Inches(1), Inches(1), Inches(2), Inches(1)
    )
    picture.name = "portrait"
    picture.rotation = 17
    picture.crop_top = 0.1
    add_text(second, "after image")

    labels = CategoryChartData()
    labels.categories = ["Old A", "Old B"]
    labels.add_series("Old Series", (0.25, 0.75))
    for index, (name, kind) in enumerate(
        [
            ("columns", XL_CHART_TYPE.COLUMN_CLUSTERED),
            ("donut", XL_CHART_TYPE.DOUGHNUT),
        ]
    ):
        chart = second.shapes.add_chart(
            kind, Inches(1 + 4 * index), Inches(3), Inches(4), Inches(3), labels
        )
        chart.name = name

    xy_values = XyChartData()
    xy_values.add_series("Measurements").add_data_point(1, 2)
    second.shapes.add_chart(
        XL_CHART_TYPE.XY_SCATTER, Inches(0), Inches(0), Inches(2), Inches(1), xy_values
    ).name = "scatter"

    deck.save(deck_path)


def add_text(slide, name):
    shape = slide.shapes.add_textbox(Inches(0), Inches(0), Inches(2), Inches(1))
    shape.name = name
    return shape


def inspect_text(deck, slide_index, name, group_name=None):
    if group_name is None:
        shape = find_shape(deck, slide_index, name)
    else:
        group = find_shape(deck, slide_index, group_name)
        shape = next(shape for shape in group.shapes if shape.name == name)
    frame = shape.text_frame
    runs = frame.paragraphs[0].runs
    return {
        "text": frame.text,
        "paragraphs": len(frame.paragraphs),
        "first_bold": bool(runs and runs[0].font.bold),
    }


def inspect_table(deck, name):
    table = find_shape(deck, 0, name).table
    first = table.cell(0, 0)
    runs = first.text_frame.paragraphs[0].runs
    return {
        "cells": [cell.text for cell in table.iter_cells()],
        "first_italic": bool(runs and runs[0].font.italic),
        "first_merge_origin": first.is_merge_origin,
        "second_spanned": table.cell(0, 1).is_spanned,
    }


def inspect_picture(deck, expected_path):
    shapes = deck.slides[1].shapes
    shape = find_shape(deck, 1, "portrait")
    return {
        "geometry": [
            int(shape.left),
            int(shape.top),
            int(shape.width),
            int(shape.height),
        ],
        "rotation": shape.rotation,
        "crop_top": shape.crop_top,
        "shape_id": shape.shape_id,
        "shape_order": [item.name for item in shapes],
        "matches": shape.image.blob == Path(expected_path).read_bytes(),
    }


def inspect_chart(deck, name):
    chart = find_shape(deck, 1, name).chart
    return {
        "type": int(chart.chart_type),
        "categories": [category.label for category in chart.plots[0].categories],
        "series": [series.name for series in chart.series],
        "values": [[value for value in series.values] for series in chart.series],
    }


def inspect_chart_workbook_labels(deck, name):
    chart = find_shape(deck, 1, name).chart
    xlsx = chart.part.chart_workbook.xlsx_part.blob
    ns = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with ZipFile(BytesIO(xlsx)) as workbook:
        sheet = ElementTree.fromstring(workbook.read("xl/worksheets/sheet1.xml"))
        strings = ElementTree.fromstring(workbook.read("xl/sharedStrings.xml"))
        labels = []
        for reference in ("A2", "B1"):
            cell = sheet.find(f".//x:c[@r='{reference}']", ns)
            if cell.get("t") != "s":
                labels.append(None)
                continue
            position = int(cell.findtext("x:v", namespaces=ns))
            labels.append(strings[position].findtext("x:t", namespaces=ns))
        return labels


def find_shape(deck, slide_index, name):
    return next(
        shape for shape in deck.slides[slide_index].shapes if shape.name == name
    )
