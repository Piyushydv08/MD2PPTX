"""Chart and table generation module.

Provides:
- Chart rendering to PNG with a consistent professional style.
- Direct table insertion and formatting on a python-pptx slide.
"""

from __future__ import annotations

from pathlib import Path
from typing import Sequence

import matplotlib.pyplot as plt
from matplotlib.ticker import MaxNLocator
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml import OxmlElement
from pptx.oxml.ns import qn
from pptx.util import Pt

PURPLE_DARK = "#6B21A8"
PURPLE_VIOLET = "#7C3AED"
PURPLE_LIGHT = "#A78BFA"
WHITE = "#FFFFFF"

_PALETTE = [PURPLE_DARK, PURPLE_VIOLET, PURPLE_LIGHT]


def _clean_axes(ax: plt.Axes) -> None:
    """Apply minimal, presentation-friendly axis styling."""
    for side in ("top", "right", "left", "bottom"):
        ax.spines[side].set_visible(False)
    ax.grid(axis="y", linestyle="--", linewidth=0.8, alpha=0.25, color=PURPLE_DARK)
    ax.tick_params(axis="both", length=0, labelsize=10, colors="#2F2340")


def _normalize_inputs(data: Sequence[dict]) -> tuple[list[str], list[float]]:
    """Validate and normalize incoming chart records.

    Each item must contain keys: label and value.
    """
    if not data:
        raise ValueError("data must contain at least one record")

    labels: list[str] = []
    values: list[float] = []
    for idx, item in enumerate(data, start=1):
        if not isinstance(item, dict):
            raise ValueError(f"data item {idx} must be a dict")
        if "label" not in item or "value" not in item:
            raise ValueError(f"data item {idx} must include 'label' and 'value'")

        label = str(item["label"]).strip()
        if not label:
            raise ValueError(f"data item {idx} has an empty label")

        try:
            value = float(item["value"])
        except (TypeError, ValueError) as exc:
            raise ValueError(f"data item {idx} value must be numeric") from exc

        labels.append(label)
        values.append(value)

    return labels, values


def generate_chart(chart_type: str, data: list[dict], title: str, output_path: str) -> str:
    """Generate a styled chart and save it as a PNG.

    Args:
        chart_type: One of bar, pie, line, area.
        data: List of dict records with keys label and value.
        title: Chart title displayed above the plot.
        output_path: Destination PNG file path.

    Returns:
        The output path string.
    """
    chart = chart_type.strip().lower()
    if chart not in {"bar", "pie", "line", "area"}:
        raise ValueError("chart_type must be one of: bar, pie, line, area")

    labels, values = _normalize_inputs(data)

    # Keep typography modern and readable for slides.
    plt.rcParams["font.family"] = "DejaVu Sans"
    plt.rcParams["figure.facecolor"] = WHITE
    plt.rcParams["axes.facecolor"] = WHITE

    fig, ax = plt.subplots(figsize=(10, 5.6))

    if chart == "bar":
        colors = [_PALETTE[i % len(_PALETTE)] for i in range(len(labels))]
        bars = ax.bar(labels, values, color=colors, edgecolor="none")
        for bar in bars:
            h = bar.get_height()
            ax.text(
                bar.get_x() + bar.get_width() / 2,
                h,
                f"{h:g}",
                ha="center",
                va="bottom",
                fontsize=9,
                color="#2F2340",
            )
        ax.yaxis.set_major_locator(MaxNLocator(nbins=6))

    elif chart == "pie":
        colors = [_PALETTE[i % len(_PALETTE)] for i in range(len(labels))]
        wedges, texts, autotexts = ax.pie(
            values,
            labels=labels,
            colors=colors,
            startangle=90,
            autopct="%1.1f%%",
            wedgeprops={"linewidth": 0},
            textprops={"fontsize": 10},
        )
        for t in texts:
            t.set_color("#2F2340")
            t.set_fontfamily("DejaVu Sans")
        for t in autotexts:
            t.set_color(WHITE)
            t.set_fontfamily("DejaVu Sans")
        ax.axis("equal")

    elif chart == "line":
        ax.plot(labels, values, color=PURPLE_DARK, marker="o", linewidth=2.4, markersize=6)
        ax.fill_between(labels, values, color=PURPLE_LIGHT, alpha=0.15)
        ax.yaxis.set_major_locator(MaxNLocator(nbins=6))

    elif chart == "area":
        ax.plot(labels, values, color=PURPLE_VIOLET, linewidth=2.2)
        ax.fill_between(labels, values, color=PURPLE_LIGHT, alpha=0.35)
        ax.yaxis.set_major_locator(MaxNLocator(nbins=6))

    ax.set_title(title or "Chart", fontsize=16, pad=18, color="#1E1430", fontweight="semibold")

    if chart != "pie":
        _clean_axes(ax)

    fig.tight_layout()

    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(output, format="png", dpi=150, bbox_inches="tight", facecolor=WHITE)
    plt.close(fig)

    return str(output)


def _set_cell_border(cell, color: RGBColor, width: int = 12700) -> None:
    """Set thin, clean borders around a table cell using OOXML."""
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()

    for edge in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        ln = OxmlElement(edge)
        ln.set("w", str(width))
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")

        solid_fill = OxmlElement("a:solidFill")
        srgb_clr = OxmlElement("a:srgbClr")
        srgb_clr.set("val", f"{color[0]:02X}{color[1]:02X}{color[2]:02X}")
        solid_fill.append(srgb_clr)
        ln.append(solid_fill)

        prst_dash = OxmlElement("a:prstDash")
        prst_dash.set("val", "solid")
        ln.append(prst_dash)

        round_join = OxmlElement("a:round")
        ln.append(round_join)

        head_end = OxmlElement("a:headEnd")
        head_end.set("type", "none")
        head_end.set("w", "med")
        head_end.set("len", "med")
        ln.append(head_end)

        tail_end = OxmlElement("a:tailEnd")
        tail_end.set("type", "none")
        tail_end.set("w", "med")
        tail_end.set("len", "med")
        ln.append(tail_end)

        # Remove existing border if present, then append a clean one.
        existing = tc_pr.find(qn(edge))
        if existing is not None:
            tc_pr.remove(existing)
        tc_pr.append(ln)


def generate_pptx_table(slide, data_rows, headers, left, top, width, height):
    """Insert a formatted table into a python-pptx slide.

    Args:
        slide: python-pptx slide object.
        data_rows: Sequence of row sequences.
        headers: Sequence of header labels.
        left, top, width, height: Positioning/sizing values for slide.shapes.add_table.

    Returns:
        The created table object.
    """
    if not headers:
        raise ValueError("headers must not be empty")

    row_count = len(data_rows) + 1
    col_count = len(headers)

    shape = slide.shapes.add_table(row_count, col_count, left, top, width, height)
    table = shape.table

    # Header styling.
    for col_idx, header in enumerate(headers):
        cell = table.cell(0, col_idx)
        cell.text = str(header)
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor(0x6B, 0x21, 0xA8)

        tf = cell.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        p.text = str(header)
        p.alignment = PP_ALIGN.CENTER
        p.font.bold = True
        p.font.size = Pt(12)
        p.font.name = "Calibri"
        p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

        _set_cell_border(cell, RGBColor(0xC4, 0xB5, 0xFD))

    # Body rows with alternating shading.
    for row_idx, row in enumerate(data_rows, start=1):
        row_color = RGBColor(0xFF, 0xFF, 0xFF) if row_idx % 2 == 1 else RGBColor(0xF5, 0xF3, 0xFF)

        for col_idx in range(col_count):
            value = ""
            if col_idx < len(row):
                value = row[col_idx]

            cell = table.cell(row_idx, col_idx)
            cell.text = str(value)
            cell.fill.solid()
            cell.fill.fore_color.rgb = row_color

            tf = cell.text_frame
            tf.clear()
            p = tf.paragraphs[0]
            p.text = str(value)
            p.alignment = PP_ALIGN.LEFT
            p.font.size = Pt(11)
            p.font.name = "Calibri"
            p.font.color.rgb = RGBColor(0x2F, 0x23, 0x40)

            _set_cell_border(cell, RGBColor(0xDD, 0xD6, 0xFE))

    return table
