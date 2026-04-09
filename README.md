# MD2PPTX

## 1. Overview

MD2PPTX converts Markdown files into structured, visually appealing PowerPoint presentations with minimal manual formatting. The system combines deterministic parsing/rendering with Claude AI-driven slide planning to preserve narrative quality while accelerating deck creation. It is designed for hackathon-speed iteration, producing polished slides from plain text and data inputs.

## 2. System Architecture

MD2PPTX follows a modular 5-stage pipeline:

1. **Parser** (`modules/parser.py`)  
	Reads Markdown and extracts headings, bullets, paragraphs, code blocks, and numeric/table-like content into normalized intermediate data.
2. **LLM Structurer** (`modules/structurer.py`)  
	Uses Claude AI to transform raw content into a coherent slide plan (titles, sections, flow, and content allocation per slide).
3. **Chart Engine** (`modules/chart_engine.py`)  
	Detects numeric patterns and generates chart/table specifications, including **bar**, **pie**, **line**, and **area** visual options.
4. **Infographic Generator** (`modules/infographic_gen.py`)  
	Produces programmatic infographic payloads for **process flows**, **timelines**, and **comparisons**.
5. **Slide Builder** (`modules/slide_builder.py`)  
	Renders the final `.pptx` using `python-pptx`, inheriting styles from a Slide Master to ensure consistent branding and layout quality.

### End-to-End Flow

`Markdown Input` → `Parser` → `Claude Structurer` → `Chart Engine` → `Infographic Gen` → `Slide Builder` → `PowerPoint Output`

## 3. Setup Instructions

### Prerequisites

- Python **3.10+**
- pip

### Install Dependencies

```bash
pip install -r requirements.txt
```

### Configure Environment

Set your Claude API key as an environment variable:

```bash
# macOS / Linux
export ANTHROPIC_API_KEY="your_api_key_here"

# Windows PowerShell
$env:ANTHROPIC_API_KEY="your_api_key_here"
```

## 4. Run Steps

```bash
python main.py --input sample.md --output output.pptx --master slide_master.pptx
```

Suggested workspace paths:

- Input: `tests/test_cases/sample.md`
- Master template: `assets/slide_master.pptx`
- Output: `outputs/output.pptx`

Example:

```bash
python main.py --input tests/test_cases/sample.md --output outputs/output.pptx --master assets/slide_master.pptx
```

## 5. Key Design Decisions

- **Modular pipeline architecture**  
  Each responsibility is isolated by module, making the system easier to test, extend, and debug under hackathon time constraints.
- **LLM for intelligent structuring**  
  Claude AI is used specifically for high-level story and slide-planning decisions where semantic understanding matters most.
- **Programmatic visuals only**  
  Charts, tables, and infographics are generated through code for deterministic behavior, reproducibility, and no manual editing dependency.
- **Slide Master inheritance**  
  Final rendering inherits typography, spacing, and theme tokens from a provided master template to maintain visual consistency.

## 6. Edge Case Handling

- Graceful fallback when content is sparse or unevenly distributed across sections.
- Defensive handling for malformed Markdown structures and mixed heading depths.
- Numeric validation before chart synthesis to avoid invalid visualizations.
- Intelligent fallback from chart to table when chart requirements are not met.
- Long-text handling through slide splitting/truncation strategies to preserve readability.
- Predictable output generation even when optional assets or style cues are missing.

## 7. Tech Stack

- **Language:** Python 3.10+
- **Presentation Rendering:** `python-pptx`
- **AI Planning Layer:** Claude (Anthropic API)
- **Data Visualization:** Programmatic chart/table generation in pipeline
- **CLI Orchestration:** Python-based command-line entrypoint (`main.py`)

---

MD2PPTX demonstrates how AI-assisted planning plus deterministic rendering can turn lightweight Markdown authoring into presentation-ready output suitable for rapid demos, product storytelling, and hackathon finals.
