# MD2PPTX

## 1. Overview

MD2PPTX converts Markdown files into structured, visually appealing PowerPoint presentations with minimal manual formatting. The platform combines deterministic rendering with Claude AI slide planning to produce clean narrative flow, automatic visualizations, and presentation-ready output. It is designed for fast iteration in hackathons and product demo workflows.

## 2. System Architecture

MD2PPTX uses a modular 5-stage pipeline:

1. Parser ([modules/parser.py](modules/parser.py))
Reads Markdown and extracts headings, bullets, paragraphs, code blocks, tables, and numeric content into a normalized intermediate form.
2. LLM Structurer ([modules/structurer.py](modules/structurer.py))
Uses Claude AI to generate an intelligent slide plan (story flow, titles, sectioning, and content allocation).
3. Chart Engine ([modules/chart_engine.py](modules/chart_engine.py))
Creates chart/table specifications and assets from numeric data, including bar, pie, line, and area chart types.
4. Infographic Generator ([modules/infographic_gen.py](modules/infographic_gen.py))
Builds programmatic visuals such as process flows, timelines, and comparisons.
5. Slide Builder ([modules/slide_builder.py](modules/slide_builder.py))
Renders the final PPTX and applies template styling from the Slide Master.

Pipeline flow:
Markdown Input -> Parser -> LLM Structurer -> Chart Engine -> Infographic Gen -> Slide Builder -> PPTX Output

## 3. Setup Instructions

Prerequisites:
1. Python 3.10+
2. pip

Install dependencies:

```bash
pip install -r requirements.txt
```

Set your Claude API key:

```bash
# Windows PowerShell
$env:ANTHROPIC_API_KEY="your_api_key_here"

# macOS / Linux
export ANTHROPIC_API_KEY="your_api_key_here"
```

Or use a local `.env` file (recommended):

```bash
ANTHROPIC_API_KEY=your_api_key_here
```

The app now auto-loads `.env` from the project root.

## 4. Run Steps

### A) Run the core pipeline from CLI

Command:

```bash
python main.py --input sample.md --output output.pptx --master slide_master.pptx
```

Repo example:

```bash
python main.py --input tests/test_cases/sample.md --output outputs/output.pptx --master assets/slide_master.pptx
```

### B) Run the new frontend with your Flask/FastAPI backend

Frontend file:
1. [index.html](index.html)

The frontend expects these backend endpoints:
1. POST /convert (multipart form with file field named file)
2. GET /status/<job_id>
3. GET /download/<job_id>

What the frontend now does:
1. Uploads Markdown to POST /convert
2. Polls GET /status/<job_id> every 1.5 seconds
3. Drives real progress bar and pipeline step states from backend status
4. On done, enables download via /download/<job_id>
5. On error, shows toast and returns to upload stage
6. Times out at 30 seconds with a user-friendly message

How to run end-to-end locally:
1. Start your Flask/FastAPI API server on your local host (for example http://127.0.0.1:8000).
2. Serve [index.html](index.html) from the same origin as the API, or configure CORS/proxy if hosted separately.
3. Open the frontend in a browser and upload a .md file.
4. Convert, monitor live status, then download generated PPTX.

## 5. Key Design Decisions

1. Modular pipeline
Each stage has one responsibility, improving testability and maintainability.
2. LLM-driven structuring
Claude is used for semantic planning and narrative quality, where deterministic logic is weakest.
3. Programmatic visuals only
Charts and infographics are generated entirely in code for reproducibility and consistent outputs.
4. Slide Master inheritance
Final decks inherit template typography/layout rules for polished, brand-consistent design.

## 6. Edge Case Handling

1. Invalid or unsupported Markdown files are rejected in the UI with toast feedback.
2. Large file uploads are blocked by frontend size checks before conversion.
3. Backend processing errors are surfaced in UI and safely reset to upload state.
4. A hard 30-second conversion timeout prevents indefinite loading states.
5. Chart generation gracefully falls back when numeric data is incomplete or malformed.
6. Output generation remains deterministic even with sparse content sections.

## 7. Tech Stack

1. Python 3.10+
2. Anthropic Claude API
3. python-pptx
4. matplotlib
5. mistune
6. Vanilla HTML/CSS/JS frontend ([index.html](index.html))

---

MD2PPTX demonstrates an AI-assisted authoring workflow that transforms plain Markdown into polished, presentation-ready decks suitable for demos, technical storytelling, and hackathon finals.
