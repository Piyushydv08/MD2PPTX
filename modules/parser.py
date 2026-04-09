"""Markdown parser module.

Parses a markdown file into a structured JSON-like dictionary.
Uses Mistune AST parsing to handle mixed and irregular markdown safely.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import mistune

MAX_FILE_SIZE_BYTES = 5 * 1024 * 1024
DEFAULT_TITLE = "Untitled Document"


def _empty_result() -> dict[str, Any]:
    """Create a schema-stable empty parse result."""
    return {
        "title": DEFAULT_TITLE,
        "sections": [],
        "tables": [],
        "numeric_data": [],
    }


def _new_section(heading: str = "General", level: int = 2) -> dict[str, Any]:
    """Create a section object with required keys and fallback defaults."""
    return {
        "heading": heading or "General",
        "level": level,
        "content": [],
        "bullets": [],
        "tables": [],
        "code_blocks": [],
        "numeric_data": [],
    }


def _extract_text(node: Any) -> str:
    """Extract plain text from a Mistune AST node recursively."""
    if node is None:
        return ""
    if isinstance(node, str):
        return node
    if isinstance(node, list):
        return " ".join(_extract_text(item) for item in node).strip()
    if not isinstance(node, dict):
        return ""

    node_type = node.get("type")
    if node_type == "text":
        return str(node.get("raw", ""))
    if node_type in {"codespan", "inline_code"}:
        return str(node.get("raw", ""))
    if node_type == "linebreak":
        return "\n"

    return " ".join(_extract_text(child) for child in node.get("children", [])).strip()


def _to_number(value: str) -> float | int | None:
    """Best-effort conversion of numeric strings to int/float."""
    cleaned = value.strip().replace(",", "").replace("$", "")
    is_percent = cleaned.endswith("%")
    if is_percent:
        cleaned = cleaned[:-1]

    try:
        numeric_value: float | int
        if "." in cleaned:
            numeric_value = float(cleaned)
        else:
            numeric_value = int(cleaned)
        return numeric_value
    except ValueError:
        return None


def _extract_numeric_pairs(text: str) -> list[dict[str, Any]]:
    """Extract (label, value) pairs from free text.

    Supports patterns such as:
    - Revenue: 1200
    - Growth 18%
    - Margin = 32.5
    """
    if not text:
        return []

    pattern = re.compile(
        r"(?P<label>[A-Za-z][A-Za-z0-9 _/\-]{0,60}?)\s*(?::|=)?\s*(?P<value>\$?[-+]?\d[\d,]*(?:\.\d+)?%?)"
    )

    values: list[dict[str, Any]] = []
    for match in pattern.finditer(text):
        label = match.group("label").strip()
        raw_value = match.group("value").strip()
        parsed_value = _to_number(raw_value)
        if not label or parsed_value is None:
            continue
        values.append({"label": label, "value": parsed_value})
    return values


def _add_numeric_entry(container: dict[str, Any], context: str, text: str) -> list[dict[str, Any]]:
    """Extract numeric pairs from text and append as a numeric_data record."""
    values = _extract_numeric_pairs(text)
    if values:
        entry = {"context": context or "general", "values": values}
        container["numeric_data"].append(entry)
        return [entry]
    return []


def _parse_table(token: dict[str, Any]) -> dict[str, Any]:
    """Parse a Mistune table token into {caption, headers, rows}."""
    caption = ""
    headers: list[str] = []
    rows: list[list[str]] = []

    # Mistune table structure can differ slightly between versions.
    for child in token.get("children", []):
        child_type = child.get("type")
        if child_type == "table_head":
            for cell in child.get("children", []):
                headers.append(_extract_text(cell))
        elif child_type == "table_body":
            for row in child.get("children", []):
                if row.get("type") != "table_row":
                    continue
                rows.append([_extract_text(cell) for cell in row.get("children", [])])
        elif child_type == "table_caption":
            caption = _extract_text(child)

    return {
        "caption": caption,
        "headers": headers,
        "rows": rows,
    }


def _collect_bullets(list_token: dict[str, Any], section: dict[str, Any], depth: int = 0) -> None:
    """Collect list items, including nested bullets, from list tokens."""
    for item in list_token.get("children", []):
        if item.get("type") != "list_item":
            continue

        text_parts: list[str] = []
        for child in item.get("children", []):
            child_type = child.get("type")
            if child_type in {"block_text", "paragraph"}:
                text_parts.append(_extract_text(child))
            elif child_type == "list":
                _collect_bullets(child, section, depth + 1)

        bullet_text = " ".join(part for part in text_parts if part).strip()
        if bullet_text:
            prefixed = f"{'  ' * depth}{bullet_text}"
            section["bullets"].append(prefixed)
            _add_numeric_entry(section, f"{section['heading']} bullet", bullet_text)


def parse_markdown(file_path: str | Path) -> dict[str, Any]:
    """Parse markdown file into a structured JSON-compatible dictionary.

    Args:
        file_path: Path to a markdown file. File size limit is 5MB.

    Returns:
        A dictionary with keys: title, sections, tables, numeric_data.
    """
    result = _empty_result()

    try:
        path = Path(file_path)
        if not path.exists() or not path.is_file():
            return result

        if path.stat().st_size > MAX_FILE_SIZE_BYTES:
            return result

        markdown_text = path.read_text(encoding="utf-8", errors="replace")

        markdown = mistune.create_markdown(renderer="ast", plugins=["table"])
        tokens = markdown(markdown_text)

        title = ""
        sections: list[dict[str, Any]] = []
        current_section = _new_section()
        root_tables: list[dict[str, Any]] = []
        root_numeric_data: list[dict[str, Any]] = []

        for token in tokens:
            token_type = token.get("type")

            if token_type == "heading":
                level = int(token.get("attrs", {}).get("level", 2))
                heading_text = _extract_text(token).strip() or "Section"

                if level == 1 and not title:
                    title = heading_text
                    continue

                if current_section["content"] or current_section["bullets"] or current_section["tables"] or current_section["code_blocks"]:
                    sections.append(current_section)

                current_section = _new_section(heading=heading_text, level=level)
                continue

            if token_type == "paragraph":
                paragraph_text = _extract_text(token).strip()
                if paragraph_text:
                    current_section["content"].append(paragraph_text)
                    root_numeric_data.extend(
                        _add_numeric_entry(current_section, current_section["heading"], paragraph_text)
                    )
                continue

            if token_type == "list":
                before_count = len(current_section["numeric_data"])
                _collect_bullets(token, current_section)
                # Collect only newly added section numeric entries.
                root_numeric_data.extend(current_section["numeric_data"][before_count:])
                continue

            if token_type == "table":
                parsed_table = _parse_table(token)
                current_section["tables"].append(parsed_table)
                root_tables.append(parsed_table)

                table_text = " ".join(parsed_table["headers"] + [" ".join(r) for r in parsed_table["rows"]])
                root_numeric_data.extend(
                    _add_numeric_entry(current_section, f"{current_section['heading']} table", table_text)
                )
                continue

            if token_type in {"block_code", "fence"}:
                code_text = str(token.get("raw", ""))
                language = str(token.get("attrs", {}).get("info", "") or "")
                if code_text:
                    current_section["code_blocks"].append({"language": language, "code": code_text})
                continue

        if (
            current_section["content"]
            or current_section["bullets"]
            or current_section["tables"]
            or current_section["code_blocks"]
        ):
            sections.append(current_section)

        if not sections:
            sections = [_new_section()]

        # Deduplicate root numeric_data conservatively by serialized tuple key.
        deduped_numeric: list[dict[str, Any]] = []
        seen: set[tuple[Any, ...]] = set()
        for entry in root_numeric_data + [e for sec in sections for e in sec["numeric_data"]]:
            key = (
                entry.get("context", ""),
                tuple((v.get("label", ""), v.get("value")) for v in entry.get("values", [])),
            )
            if key in seen:
                continue
            seen.add(key)
            deduped_numeric.append(entry)

        result["title"] = title or DEFAULT_TITLE
        result["sections"] = sections
        result["tables"] = root_tables
        result["numeric_data"] = deduped_numeric
        return result

    except Exception:
        # Never crash caller on malformed markdown or parse errors.
        return result
