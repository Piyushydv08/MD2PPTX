"""CLI entrypoint for Markdown to PPTX generation."""

from __future__ import annotations

import argparse
import logging
from pathlib import Path
import tempfile
from typing import Any

from modules import structurer
from modules.chart_engine import generate_chart
from modules.parser import parse_markdown
from modules.slide_builder import build_presentation


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Convert Markdown documents into PPTX slides.")
    parser.add_argument("--input", type=Path, required=True, help="Path to input Markdown file")
    parser.add_argument(
        "--master",
        type=Path,
        default=Path("assets/slide_master.pptx"),
        help="Path to slide master/template PPTX",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=Path("outputs/presentation.pptx"),
        help="Output PPTX path",
    )
    return parser.parse_args()


def _resolve_slide_plan_fn():
    """Prefer generate_slide_plan if available, fallback to build_slide_plan."""
    if hasattr(structurer, "generate_slide_plan"):
        return structurer.generate_slide_plan
    if hasattr(structurer, "build_slide_plan"):
        return structurer.build_slide_plan
    raise AttributeError("No slide-plan function found in modules.structurer")


def _extract_chart_data(slide: dict[str, Any]) -> list[dict[str, float | str]]:
    """Build chart data from slide fields with safe defaults."""
    numeric_data = slide.get("numeric_data", [])
    if isinstance(numeric_data, list):
        for entry in numeric_data:
            values = entry.get("values") if isinstance(entry, dict) else None
            if isinstance(values, list) and values:
                cleaned: list[dict[str, float | str]] = []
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

    bullets = [str(b).strip() for b in slide.get("bullets", []) if str(b).strip()]
    if bullets:
        return [{"label": f"Item {i + 1}", "value": float(max(1, 100 - i * 10))} for i, _ in enumerate(bullets[:5])]

    return [
        {"label": "A", "value": 40.0},
        {"label": "B", "value": 30.0},
        {"label": "C", "value": 20.0},
        {"label": "D", "value": 10.0},
    ]


def main() -> int:
    logging.basicConfig(level=logging.INFO, format="%(asctime)s | %(levelname)s | %(message)s")
    logger = logging.getLogger("md-to-pptx")

    try:
        args = parse_args()

        if not args.input.exists() or not args.input.is_file():
            logger.error("Input markdown not found: %s", args.input)
            return 1
        if not args.master.exists() or not args.master.is_file():
            logger.error("Slide master not found: %s", args.master)
            return 1

        logger.info("Step 1/4: Parsing markdown")
        structured_json = parse_markdown(args.input)

        logger.info("Step 2/4: Generating slide plan")
        generate_slide_plan = _resolve_slide_plan_fn()
        slide_plan = generate_slide_plan(structured_json)
        if not isinstance(slide_plan, list):
            logger.error("Slide planner returned invalid type: %s", type(slide_plan).__name__)
            return 1

        logger.info("Step 3/4: Pre-generating chart images to temp directory")
        tmp_dir = Path(tempfile.gettempdir()) / "md-to-pptx"
        tmp_dir.mkdir(parents=True, exist_ok=True)

        for slide in slide_plan:
            if not isinstance(slide, dict):
                continue
            if str(slide.get("layout_type", "")).lower() != "chart":
                continue

            chart_type = str(slide.get("chart_type", "bar") or "bar").lower()
            if chart_type == "none":
                chart_type = "bar"

            slide_number = int(slide.get("slide_number", 0) or 0)
            chart_file = tmp_dir / f"slide_{slide_number or 'x'}_chart.png"
            chart_data = _extract_chart_data(slide)

            try:
                image_path = generate_chart(
                    chart_type=chart_type,
                    data=chart_data,
                    title=str(slide.get("title", "Chart")),
                    output_path=str(chart_file),
                )
                slide["chart_path"] = image_path
            except Exception:
                logger.exception("Chart generation failed for slide %s", slide_number or "?")

        logger.info("Step 4/4: Building presentation")
        args.output.parent.mkdir(parents=True, exist_ok=True)
        build_presentation(slide_plan, str(args.master), str(args.output))

        print(f"✅ PPTX saved to {args.output}")
        return 0

    except Exception:
        logger.exception("Pipeline failed")
        return 1

if __name__ == "__main__":
    raise SystemExit(main())
