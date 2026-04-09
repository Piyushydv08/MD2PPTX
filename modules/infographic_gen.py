"""Infographic generation module.

This module renders process flows, timelines, and comparisons using
python-pptx native shapes only.
"""

from __future__ import annotations

from typing import Any

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Pt

PRIMARY_PURPLE = RGBColor(0x7C, 0x3A, 0xED)  # #7C3AED
DARK_PURPLE = RGBColor(0x1E, 0x1B, 0x4B)  # #1E1B4B
WHITE = RGBColor(0xFF, 0xFF, 0xFF)  # #FFFFFF
DEFAULT_FONT = "Calibri"


def _style_text_frame(
    text_frame,
    text: str,
    *,
    size: int,
    bold: bool = False,
    color: RGBColor = WHITE,
    align: PP_ALIGN = PP_ALIGN.CENTER,
    bullets: bool = False,
) -> None:
    """Apply consistent text styling to a text frame."""
    text_frame.clear()

    if bullets:
        lines = [line for line in text.splitlines() if line.strip()]
        if not lines:
            lines = [""]
        for idx, line in enumerate(lines):
            p = text_frame.paragraphs[0] if idx == 0 else text_frame.add_paragraph()
            p.text = line
            p.level = 0
            p.font.name = DEFAULT_FONT
            p.font.size = Pt(size)
            p.font.bold = bold
            p.font.color.rgb = color
            p.alignment = PP_ALIGN.LEFT
        return

    paragraph = text_frame.paragraphs[0]
    paragraph.text = text
    paragraph.font.name = DEFAULT_FONT
    paragraph.font.size = Pt(size)
    paragraph.font.bold = bold
    paragraph.font.color.rgb = color
    paragraph.alignment = align


def generate_process_flow(slide, steps: list[str], left, top, width, height) -> list[Any]:
    """Draw a left-to-right process flow of rounded boxes connected by arrows."""
    if not steps:
        return []

    shapes: list[Any] = []
    count = len(steps)
    gap = width * 0.03
    box_width = (width - gap * (count - 1)) / count
    box_height = height * 0.58
    box_top = top + (height - box_height) / 2

    box_centers: list[tuple[float, float]] = []

    for i, step in enumerate(steps):
        box_left = left + i * (box_width + gap)
        box = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            int(box_left),
            int(box_top),
            int(box_width),
            int(box_height),
        )
        box.fill.solid()
        box.fill.fore_color.rgb = PRIMARY_PURPLE
        box.line.color.rgb = DARK_PURPLE
        box.line.width = Pt(1.2)

        _style_text_frame(
            box.text_frame,
            str(step),
            size=13,
            bold=True,
            color=WHITE,
            align=PP_ALIGN.CENTER,
        )
        shapes.append(box)

        box_centers.append((box_left + box_width / 2, box_top + box_height / 2))

    for i in range(count - 1):
        start_x = box_centers[i][0] + box_width / 2
        end_x = box_centers[i + 1][0] - box_width / 2
        y = box_centers[i][1]

        connector = slide.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT,
            int(start_x),
            int(y),
            int(end_x),
            int(y),
        )
        connector.line.color.rgb = DARK_PURPLE
        connector.line.width = Pt(2)
        connector.line.end_arrowhead = True
        shapes.append(connector)

    return shapes


def generate_timeline(slide, events: list[dict], left, top, width, height) -> list[Any]:
    """Draw a horizontal timeline with circular markers, year above, label below."""
    if not events:
        return []

    shapes: list[Any] = []
    count = len(events)
    line_y = top + height * 0.5
    margin = width * 0.06
    usable_width = max(width - margin * 2, 1)

    base_line = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        int(left + margin),
        int(line_y),
        int(left + margin + usable_width),
        int(line_y),
    )
    base_line.line.color.rgb = DARK_PURPLE
    base_line.line.width = Pt(2.5)
    shapes.append(base_line)

    marker_diameter = min(height * 0.18, width * 0.06)
    for idx, event in enumerate(events):
        x = left + margin if count == 1 else left + margin + (usable_width * idx / (count - 1))

        marker = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            int(x - marker_diameter / 2),
            int(line_y - marker_diameter / 2),
            int(marker_diameter),
            int(marker_diameter),
        )
        marker.fill.solid()
        marker.fill.fore_color.rgb = PRIMARY_PURPLE
        marker.line.color.rgb = DARK_PURPLE
        marker.line.width = Pt(1.2)
        shapes.append(marker)

        year_text = str(event.get("year", ""))
        label_text = str(event.get("label", ""))

        year_box = slide.shapes.add_textbox(
            int(x - width * 0.06),
            int(top + height * 0.05),
            int(width * 0.12),
            int(height * 0.18),
        )
        _style_text_frame(
            year_box.text_frame,
            year_text,
            size=12,
            bold=True,
            color=DARK_PURPLE,
            align=PP_ALIGN.CENTER,
        )
        shapes.append(year_box)

        label_box = slide.shapes.add_textbox(
            int(x - width * 0.10),
            int(top + height * 0.64),
            int(width * 0.20),
            int(height * 0.28),
        )
        _style_text_frame(
            label_box.text_frame,
            label_text,
            size=12,
            bold=False,
            color=DARK_PURPLE,
            align=PP_ALIGN.CENTER,
        )
        shapes.append(label_box)

    return shapes


def generate_comparison(slide, items: list[dict], left, top, width, height) -> list[Any]:
    """Draw side-by-side comparison columns with headers and bullet lists."""
    if not items:
        return []

    shapes: list[Any] = []
    count = len(items)
    gap = width * 0.03
    col_width = (width - gap * (count - 1)) / count
    header_height = height * 0.22
    body_top = top + header_height + height * 0.03
    body_height = height - (body_top - top)

    for idx, item in enumerate(items):
        col_left = left + idx * (col_width + gap)
        label = str(item.get("label", f"Item {idx + 1}"))
        points = item.get("points", [])
        if not isinstance(points, list):
            points = [str(points)]

        header = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            int(col_left),
            int(top),
            int(col_width),
            int(header_height),
        )
        header.fill.solid()
        header.fill.fore_color.rgb = PRIMARY_PURPLE
        header.line.color.rgb = DARK_PURPLE
        header.line.width = Pt(1.2)
        _style_text_frame(
            header.text_frame,
            label,
            size=14,
            bold=True,
            color=WHITE,
            align=PP_ALIGN.CENTER,
        )
        shapes.append(header)

        body = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            int(col_left),
            int(body_top),
            int(col_width),
            int(body_height),
        )
        body.fill.solid()
        body.fill.fore_color.rgb = WHITE
        body.line.color.rgb = DARK_PURPLE
        body.line.width = Pt(1)

        bullet_lines = "\n".join(f"• {str(point)}" for point in points[:6])
        _style_text_frame(
            body.text_frame,
            bullet_lines,
            size=12,
            bold=False,
            color=DARK_PURPLE,
            align=PP_ALIGN.LEFT,
            bullets=False,
        )
        body.text_frame.margin_left = Pt(8)
        body.text_frame.margin_right = Pt(8)
        body.text_frame.margin_top = Pt(6)
        body.text_frame.margin_bottom = Pt(6)
        shapes.append(body)

    return shapes
