"""Slide builder for markdown-to-pptx.

Builds a presentation from a validated slide plan and a slide master template.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.util import Pt

from modules.chart_engine import generate_chart, generate_pptx_table
from modules.infographic_gen import generate_comparison, generate_process_flow, generate_timeline


class PresentationBuilder:
    """Small builder wrapper around python-pptx Presentation.

    python-pptx does not expose a public runtime layout creation API. This helper
    provides a single entrypoint for loading a master and creating slides using
    closest layouts while preserving the template theme/background.
    """

    def __init__(self, slide_master_path: str) -> None:
        path = Path(slide_master_path)
        if not path.exists() or not path.is_file():
            raise FileNotFoundError(f"Slide master not found: {slide_master_path}")
        self.presentation = Presentation(str(path))


_LAYOUT_HINTS: dict[str, list[str]] = {
    "title": ["title slide", "title"],
    "agenda": ["title and content", "agenda", "content"],
    "section_header": ["section header", "section"],
    "content": ["title and content", "content"],
    "chart": ["two content", "content", "title and content"],
    "table": ["title and content", "content", "two content"],
    "infographic": ["blank", "content", "title and content"],
    "conclusion": ["title and content", "content"],
}


def _normalize_name(name: str) -> str:
    return re.sub(r"\s+", " ", name.strip().lower())


def _closest_layout(prs: Presentation, layout_type: str):
    """Pick the closest layout by name; fallback to virtual layout creation.

    Runtime creation of true new slide layouts is not supported by public
    python-pptx APIs, so the fallback uses a blank/theme layout which still
    inherits the master's background, fonts, and color scheme.
    """
    if len(prs.slide_layouts) == 0:
        raise ValueError("Presentation has no slide layouts")

    targets = [_normalize_name(t) for t in _LAYOUT_HINTS.get(layout_type, [layout_type])]

    best = None
    best_score = -1
    for layout in prs.slide_layouts:
        layout_name = _normalize_name(getattr(layout, "name", ""))
        score = 0
        for target in targets:
            if target and target in layout_name:
                score += len(target)
            if layout_name == target:
                score += 100
        if score > best_score:
            best = layout
            best_score = score

    if best is not None and best_score > 0:
        return best

    # Virtual new-layout fallback: choose a blank layout if present.
    for layout in prs.slide_layouts:
        if _normalize_name(getattr(layout, "name", "")) == "blank":
            return layout

    return prs.slide_layouts[min(1, len(prs.slide_layouts) - 1)]


def _get_title_shape(slide):
    if getattr(slide.shapes, "title", None) is not None:
        return slide.shapes.title

    sw = slide.part.slide_layout.part.slide_master.part.presentation.slide_width
    sh = slide.part.slide_layout.part.slide_master.part.presentation.slide_height
    return slide.shapes.add_textbox(int(sw * 0.06), int(sh * 0.05), int(sw * 0.88), int(sh * 0.12))


def _get_body_shape(slide):
    for shape in slide.placeholders:
        if hasattr(shape, "text_frame") and shape is not slide.shapes.title:
            return shape

    sw = slide.part.slide_layout.part.slide_master.part.presentation.slide_width
    sh = slide.part.slide_layout.part.slide_master.part.presentation.slide_height
    return slide.shapes.add_textbox(int(sw * 0.08), int(sh * 0.22), int(sw * 0.84), int(sh * 0.68))


def _set_title(slide, text: str) -> None:
    title_shape = _get_title_shape(slide)
    tf = title_shape.text_frame
    tf.clear()
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = (text or "Untitled").strip()
    p.alignment = PP_ALIGN.LEFT


def _set_bullets(
    slide,
    bullets: list[str],
    *,
    numbered: bool = False,
    max_items: int = 4,
    min_font_pt: int = 18,
) -> None:
    """Write bullets safely into body placeholder with overflow mitigation."""
    body = _get_body_shape(slide)
    tf = body.text_frame
    tf.clear()
    tf.word_wrap = True

    cleaned = [str(b).strip() for b in bullets if str(b).strip()]
    cleaned = cleaned[:max_items]

    if not cleaned:
        cleaned = ["No content available"]

    for idx, text in enumerate(cleaned):
        paragraph = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        paragraph.level = 0
        paragraph.text = f"{idx + 1}. {text}" if numbered else text
        paragraph.font.size = Pt(min_font_pt)

    # Extra guard against overflow in narrow placeholders.
    if len(" ".join(cleaned)) > 650:
        for p in tf.paragraphs:
            p.font.size = Pt(min_font_pt)
            p.text = p.text[:180]


def _extract_chart_data(slide_spec: dict[str, Any]) -> list[dict[str, float | str]]:
    """Extract chart-ready data from slide spec; fallback to synthetic values."""
    numeric_data = slide_spec.get("numeric_data", [])
    if isinstance(numeric_data, list):
        for entry in numeric_data:
            values = entry.get("values") if isinstance(entry, dict) else None
            if isinstance(values, list) and values:
                cleaned = []
                for item in values:
                    if not isinstance(item, dict):
                        continue
                    label = str(item.get("label", "")).strip()
                    value = item.get("value")
                    if not label:
                        continue
                    try:
                        cleaned.append({"label": label, "value": float(value)})
                    except (TypeError, ValueError):
                        continue
                if cleaned:
                    return cleaned

    bullets = [str(b).strip() for b in slide_spec.get("bullets", []) if str(b).strip()]
    if bullets:
        return [{"label": f"Item {i + 1}", "value": max(1, 100 - i * 10)} for i, _ in enumerate(bullets[:5])]

    return [
        {"label": "A", "value": 35},
        {"label": "B", "value": 28},
        {"label": "C", "value": 22},
        {"label": "D", "value": 15},
    ]


def _render_chart_slide(prs: Presentation, slide, slide_spec: dict[str, Any], image_output_dir: Path) -> None:
    _set_title(slide, slide_spec.get("title", "Chart"))
    chart_type = str(slide_spec.get("chart_type", "bar") or "bar").lower()
    if chart_type == "none":
        chart_type = "bar"

    chart_data = _extract_chart_data(slide_spec)

    filename = f"chart_{slide_spec.get('slide_number', len(prs.slides))}.png"
    image_path = image_output_dir / filename
    generate_chart(chart_type=chart_type, data=chart_data, title=slide_spec.get("title", "Chart"), output_path=str(image_path))

    sw, sh = prs.slide_width, prs.slide_height
    left = int(sw * 0.08)
    top = int(sh * 0.22)
    width = int(sw * 0.84)
    height = int(sh * 0.68)
    slide.shapes.add_picture(str(image_path), left, top, width=width, height=height)


def _render_table_slide(prs: Presentation, slide, slide_spec: dict[str, Any]) -> None:
    _set_title(slide, slide_spec.get("title", "Table"))

    headers = ["Metric", "Value"]
    rows: list[list[str]] = []

    numeric_data = slide_spec.get("numeric_data", [])
    if isinstance(numeric_data, list):
        for entry in numeric_data:
            values = entry.get("values") if isinstance(entry, dict) else None
            if isinstance(values, list):
                for item in values:
                    if isinstance(item, dict):
                        rows.append([str(item.get("label", "")), str(item.get("value", ""))])

    if not rows:
        for b in slide_spec.get("bullets", [])[:6]:
            rows.append([str(b), "-"])

    if not rows:
        rows = [["No data", "-"]]

    sw, sh = prs.slide_width, prs.slide_height
    generate_pptx_table(
        slide,
        data_rows=rows[:8],
        headers=headers,
        left=int(sw * 0.08),
        top=int(sh * 0.24),
        width=int(sw * 0.84),
        height=int(sh * 0.62),
    )


def _render_infographic_slide(prs: Presentation, slide, slide_spec: dict[str, Any]) -> None:
    _set_title(slide, slide_spec.get("title", "Infographic"))
    sw, sh = prs.slide_width, prs.slide_height
    left = int(sw * 0.07)
    top = int(sh * 0.22)
    width = int(sw * 0.86)
    height = int(sh * 0.70)

    info_type = str(slide_spec.get("infographic_type", "none") or "none").lower()
    bullets = [str(b) for b in slide_spec.get("bullets", []) if str(b).strip()]

    if info_type == "timeline":
        events = [{"year": str(2020 + i), "label": b} for i, b in enumerate(bullets[:6])]
        if not events:
            events = [{"year": "2026", "label": "Milestone"}, {"year": "2027", "label": "Scale"}]
        generate_timeline(slide, events, left, top, width, height)
        return

    if info_type == "comparison":
        mid = max(1, len(bullets) // 2)
        items = [
            {"label": "Option A", "points": bullets[:mid] or ["Point 1", "Point 2"]},
            {"label": "Option B", "points": bullets[mid:] or ["Point 1", "Point 2"]},
        ]
        generate_comparison(slide, items, left, top, width, height)
        return

    steps = bullets or ["Input", "Processing", "Output"]
    generate_process_flow(slide, steps[:6], left, top, width, height)


def build_presentation(slide_plan: list[dict[str, Any]], slide_master_path: str, output_path: str) -> None:
    """Build and save a presentation from slide plan entries.

    Args:
        slide_plan: List of slide dictionaries from structurer.
        slide_master_path: Path to a .pptx master/template.
        output_path: Final .pptx destination path.
    """
    if not isinstance(slide_plan, list):
        raise ValueError("slide_plan must be a list of slide dictionaries")

    builder = PresentationBuilder(slide_master_path)
    prs = builder.presentation

    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)
    image_output_dir = output.parent / "_charts"
    image_output_dir.mkdir(parents=True, exist_ok=True)

    for slide_spec in slide_plan:
        if not isinstance(slide_spec, dict):
            continue

        layout_type = str(slide_spec.get("layout_type", "content") or "content").lower()
        layout = _closest_layout(prs, layout_type)
        slide = prs.slides.add_slide(layout)

        try:
            if layout_type == "title":
                _set_title(slide, slide_spec.get("title", "Title"))
                _set_bullets(slide, [slide_spec.get("notes", "")], numbered=False, max_items=1, min_font_pt=18)

            elif layout_type == "agenda":
                _set_title(slide, slide_spec.get("title", "Agenda"))
                _set_bullets(slide, slide_spec.get("bullets", []), numbered=True, max_items=8, min_font_pt=18)

            elif layout_type in {"content", "section_header"}:
                _set_title(slide, slide_spec.get("title", "Content"))
                _set_bullets(slide, slide_spec.get("bullets", []), numbered=False, max_items=4, min_font_pt=18)

            elif layout_type == "chart":
                _render_chart_slide(prs, slide, slide_spec, image_output_dir)

            elif layout_type == "table":
                _render_table_slide(prs, slide, slide_spec)

            elif layout_type == "infographic":
                _render_infographic_slide(prs, slide, slide_spec)

            elif layout_type == "conclusion":
                _set_title(slide, slide_spec.get("title", "Conclusion"))
                takeaways = [str(b) for b in slide_spec.get("bullets", []) if str(b).strip()]
                if len(takeaways) < 3:
                    takeaways.extend(["Decision summary", "Key risk", "Next action"])
                _set_bullets(slide, takeaways[:5], numbered=False, max_items=5, min_font_pt=18)

            else:
                _set_title(slide, slide_spec.get("title", "Slide"))
                _set_bullets(slide, slide_spec.get("bullets", []), numbered=False, max_items=4, min_font_pt=18)

        except Exception:
            # Keep generation resilient; fall back to minimal content on failures.
            _set_title(slide, slide_spec.get("title", "Slide"))
            _set_bullets(slide, ["Content unavailable due to rendering error"], numbered=False, max_items=1, min_font_pt=18)

    prs.save(str(output))

    # Validate that output is a readable PPTX package.
    Presentation(str(output))
