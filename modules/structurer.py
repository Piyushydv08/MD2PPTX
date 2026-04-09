"""LLM-backed slide structuring module.

Builds a validated 10-15 slide plan using Anthropic Claude.
"""

from __future__ import annotations

import json
from pathlib import Path
import re
from typing import Any

from anthropic import Anthropic
from dotenv import load_dotenv

ROOT_DIR = Path(__file__).resolve().parent.parent
load_dotenv(ROOT_DIR / ".env")

SYSTEM_PROMPT = (
    "You are a presentation architect. Given structured document content, "
    "create a slide-by-slide plan for a 10–15 slide PowerPoint. "
    "Output ONLY valid JSON."
)
MODEL_NAME = "claude-sonnet-4-20250514"

ALLOWED_LAYOUT_TYPES = {
    "title",
    "agenda",
    "section_header",
    "content",
    "chart",
    "table",
    "infographic",
    "conclusion",
}
ALLOWED_CHART_TYPES = {"bar", "pie", "line", "area", "none"}
ALLOWED_INFOGRAPHIC_TYPES = {"timeline", "process", "comparison", "none"}


def _extract_json_payload(text: str) -> dict[str, Any]:
    """Extract JSON from raw LLM text, handling fenced blocks if present."""
    text = text.strip()
    fenced = re.search(r"```(?:json)?\s*(.*?)\s*```", text, flags=re.DOTALL | re.IGNORECASE)
    candidate = fenced.group(1).strip() if fenced else text
    return json.loads(candidate)


def _validate_slide(slide: Any, index: int) -> tuple[bool, str]:
    """Validate a single slide schema and constraints."""
    if not isinstance(slide, dict):
        return False, f"Slide {index + 1} must be an object"

    required_keys = {
        "slide_number",
        "layout_type",
        "title",
        "bullets",
        "chart_type",
        "has_table",
        "has_infographic",
        "infographic_type",
        "notes",
    }
    missing = required_keys.difference(slide.keys())
    if missing:
        return False, f"Slide {index + 1} missing keys: {sorted(missing)}"

    if not isinstance(slide["slide_number"], int):
        return False, f"Slide {index + 1} slide_number must be int"
    if slide["layout_type"] not in ALLOWED_LAYOUT_TYPES:
        return False, f"Slide {index + 1} has invalid layout_type"
    if not isinstance(slide["title"], str) or not slide["title"].strip():
        return False, f"Slide {index + 1} title must be non-empty string"
    if not isinstance(slide["bullets"], list) or len(slide["bullets"]) > 4:
        return False, f"Slide {index + 1} bullets must be list with max 4 entries"
    if any(not isinstance(b, str) for b in slide["bullets"]):
        return False, f"Slide {index + 1} bullets must contain strings"
    if slide["chart_type"] not in ALLOWED_CHART_TYPES:
        return False, f"Slide {index + 1} has invalid chart_type"
    if not isinstance(slide["has_table"], bool):
        return False, f"Slide {index + 1} has_table must be bool"
    if not isinstance(slide["has_infographic"], bool):
        return False, f"Slide {index + 1} has_infographic must be bool"
    if slide["infographic_type"] not in ALLOWED_INFOGRAPHIC_TYPES:
        return False, f"Slide {index + 1} has invalid infographic_type"
    if not isinstance(slide["notes"], str):
        return False, f"Slide {index + 1} notes must be string"

    return True, ""


def _find_index(slides: list[dict[str, Any]], predicate: Any, start: int = 0) -> int:
    """Find first index matching predicate starting at start or return -1."""
    for i in range(start, len(slides)):
        if predicate(slides[i]):
            return i
    return -1


def _validate_flow(slides: list[dict[str, Any]]) -> tuple[bool, str]:
    """Validate required slide flow order.

    Required sequence:
    Title -> Agenda -> Executive Summary -> Section content -> Charts/Data -> Conclusion
    """
    if not slides:
        return False, "slides cannot be empty"

    title_i = _find_index(slides, lambda s: s.get("layout_type") == "title")
    agenda_i = _find_index(slides, lambda s: s.get("layout_type") == "agenda", start=max(title_i + 1, 0))
    exec_i = _find_index(
        slides,
        lambda s: isinstance(s.get("title"), str) and "executive summary" in s["title"].lower(),
        start=max(agenda_i + 1, 0),
    )
    section_i = _find_index(
        slides,
        lambda s: s.get("layout_type") in {"section_header", "content"},
        start=max(exec_i + 1, 0),
    )
    data_i = _find_index(
        slides,
        lambda s: s.get("layout_type") in {"chart", "table", "infographic"},
        start=max(section_i + 1, 0),
    )
    conclusion_i = _find_index(
        slides,
        lambda s: s.get("layout_type") == "conclusion",
        start=max(data_i + 1, 0),
    )

    indices = [title_i, agenda_i, exec_i, section_i, data_i, conclusion_i]
    if any(i < 0 for i in indices):
        return False, "slide flow is missing one or more required stages"
    if conclusion_i != len(slides) - 1:
        return False, "conclusion slide must be the final slide"

    return True, ""


def _validate_plan(plan: dict[str, Any]) -> tuple[bool, str]:
    """Validate overall plan schema, range constraints, and flow."""
    if not isinstance(plan, dict):
        return False, "Plan must be an object"
    if "slide_count" not in plan or "slides" not in plan:
        return False, "Plan must include slide_count and slides"
    if not isinstance(plan["slide_count"], int):
        return False, "slide_count must be int"
    if not (10 <= plan["slide_count"] <= 15):
        return False, "slide_count must be between 10 and 15"
    if not isinstance(plan["slides"], list):
        return False, "slides must be a list"
    if len(plan["slides"]) != plan["slide_count"]:
        return False, "slides length must match slide_count"

    for i, slide in enumerate(plan["slides"]):
        is_valid, message = _validate_slide(slide, i)
        if not is_valid:
            return False, message
        if slide.get("slide_number") != i + 1:
            return False, "slide_number must be sequential starting at 1"

    flow_ok, flow_error = _validate_flow(plan["slides"])
    if not flow_ok:
        return False, flow_error

    return True, ""


def _build_user_prompt(parsed_document: dict[str, Any]) -> str:
    """Build a deterministic user prompt from parser output JSON."""
    payload = json.dumps(parsed_document, ensure_ascii=True)
    return (
        "Create a slide plan from this structured document JSON. "
        "Return only valid JSON with keys: slide_count and slides. "
        "Each slide must include: slide_number, layout_type, title, bullets, "
        "chart_type, has_table, has_infographic, infographic_type, notes. "
        "Enforce 10-15 slides and required flow order.\n\n"
        f"Document JSON:\n{payload}"
    )


def _call_claude(client: Anthropic, parsed_document: dict[str, Any]) -> str:
    """Call Claude and return plain text output."""
    response = client.messages.create(
        model=MODEL_NAME,
        system=SYSTEM_PROMPT,
        max_tokens=3500,
        temperature=0.2,
        messages=[
            {
                "role": "user",
                "content": _build_user_prompt(parsed_document),
            }
        ],
    )

    parts: list[str] = []
    for block in response.content:
        text = getattr(block, "text", None)
        if isinstance(text, str) and text.strip():
            parts.append(text)
    return "\n".join(parts).strip()


def _fallback_plan(parsed_document: dict[str, Any]) -> list[dict[str, Any]]:
    """Build a safe default plan if LLM call/validation fails."""
    title = str(parsed_document.get("title") or "Untitled Presentation")
    sections = parsed_document.get("sections") or []
    section_titles = [s.get("heading", "Section") for s in sections if isinstance(s, dict)]
    if not section_titles:
        section_titles = ["Key Topics", "Insights", "Recommendations"]

    slides: list[dict[str, Any]] = []

    def add(
        layout_type: str,
        slide_title: str,
        bullets: list[str] | None = None,
        chart_type: str = "none",
        has_table: bool = False,
        has_infographic: bool = False,
        infographic_type: str = "none",
        notes: str = "",
    ) -> None:
        slides.append(
            {
                "slide_number": len(slides) + 1,
                "layout_type": layout_type,
                "title": slide_title,
                "bullets": (bullets or [])[:4],
                "chart_type": chart_type,
                "has_table": has_table,
                "has_infographic": has_infographic,
                "infographic_type": infographic_type,
                "notes": notes,
            }
        )

    add("title", title, ["Generated slide architecture"], notes="Opening slide")
    add("agenda", "Agenda", ["Executive Summary", "Core Sections", "Data Highlights", "Conclusion"])
    add("content", "Executive Summary", ["Objectives", "Key findings", "Risks", "Decision points"])

    for heading in section_titles[:6]:
        add("content", heading, ["Context", "Insight", "Implication", "Action"])

    add("chart", "Data Highlights", ["Trend overview", "Segment performance"], chart_type="bar")
    add("table", "Detailed Metrics", ["KPI breakdown", "Period comparison"], has_table=True)
    add(
        "infographic",
        "Process Overview",
        ["Current state", "Future state"],
        has_infographic=True,
        infographic_type="process",
    )
    add("conclusion", "Conclusion", ["Summary", "Next steps", "Owners", "Timeline"])

    # Ensure 10-15 slides while preserving required flow and final conclusion.
    while len(slides) < 10:
        slides.insert(
            len(slides) - 1,
            {
                "slide_number": 0,
                "layout_type": "content",
                "title": "Additional Insight",
                "bullets": ["Supporting detail", "Implication", "Recommendation"],
                "chart_type": "none",
                "has_table": False,
                "has_infographic": False,
                "infographic_type": "none",
                "notes": "Fallback expansion slide",
            },
        )

    if len(slides) > 15:
        slides = slides[:14] + [slides[-1]]

    for idx, slide in enumerate(slides, start=1):
        slide["slide_number"] = idx

    return slides


def build_slide_plan(parsed_document: dict[str, Any]) -> list[dict[str, Any]]:
    """Create and validate a slide plan using Claude, retrying once if invalid.

    Args:
        parsed_document: Structured JSON from parser module.

    Returns:
        A list of slide dictionaries.
    """
    if not isinstance(parsed_document, dict):
        return _fallback_plan({})

    try:
        client = Anthropic()
    except Exception:
        return _fallback_plan(parsed_document)

    last_error = ""
    for _attempt in range(2):
        try:
            raw_text = _call_claude(client, parsed_document)
            parsed_plan = _extract_json_payload(raw_text)
            valid, error = _validate_plan(parsed_plan)
            if valid:
                return parsed_plan["slides"]
            last_error = error
        except Exception as exc:
            last_error = str(exc)

    fallback = _fallback_plan(parsed_document)
    if fallback and isinstance(fallback[-1], dict):
        fallback[-1]["notes"] = (
            f"Fallback plan used after invalid/failed LLM response. {last_error}".strip()
        )
    return fallback
