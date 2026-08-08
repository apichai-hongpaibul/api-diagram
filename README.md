# api-diagram

Programmatic PowerPoint diagram generation built on python-pptx. A single reusable utility (`archdiagram`) renders declarative diagram definitions into `.pptx` files with hardened rules baked in: WCAG-compliant text contrast, auto-fitting font sizes, orthogonal connector routing, and strict validation that rejects a diagram before writing it if it violates any rule.

Decks in this repo are built **from `API.md`** — the Fraud Detection API reference — so diagrams stay in sync with the contract.

## What's here

| Tool | Purpose |
|------|---------|
| `archdiagram` | Reusable diagram utility: data model, renderer, auto-router, strict validator. |
| `test_archdiagram` | Plain-assert test suite for the utility. |
| `create_architecture_v2` | Dev-environment architecture diagram (single slide). |
| `create_athena_ai_fraud_deck` | Athena ↔ AI Team fraud deck (two slides) generated from `API.md`. |

## Setup

```bash
python -m venv .venv
.venv/bin/pip install python-pptx
```

Everything runs through the venv interpreter:

```bash
.venv/bin/python test_archdiagram.py          # run the test suite
.venv/bin/python create_architecture_v2.py    # rebuild the dev-environment diagram
.venv/bin/python create_athena_ai_fraud_deck.py  # rebuild the fraud deck from API.md
```

Each build prints `Saved: <path>` and **raises `DiagramError` instead of writing a file** if the diagram violates a hardened rule (overlapping shapes, off-slide elements, non-orthogonal connectors, arrow tips off their target, shared edge segments). The build scripts double as smoke tests.

## The `archdiagram` utility

Declarative elements are collected on a `Diagram` and rendered on `save()`. All coordinates are absolute inches on a 13.33 × 7.5 slide by default.

### Data model

- **`Line(text, bold, bullet, indent)`** — a text line in a box. Plain strings are coerced automatically.
- **`Box(id, left, top, width, height, content, fill, border_color, border_width, shape, align, fixed_font_size, fixed_font_color)`** — a shape with text. Text color and font size are computed automatically (WCAG contrast from the fill; largest font that fits within a 12 pt padding) unless fixed.
- **`Label(id, text, left, top, width, height, font_size, color, bold, align)`** — a transparent text box (use for titles, captions, footnotes). `text` supports `\n`.
- **`Container(id, left, top, width, height, fill, border_color, border_width, title)`** — a grouping box with an optional bold title. Containers are exempt from collision checks, so boxes and edges may live inside them.
- **`Edge(from_id, to_id, label, color, width, from_port, to_port, waypoints, points, both_ends)`** — a connector between two elements. Ports default to `auto`; the router picks the shortest clean orthogonal route (straight → L → Z → around blockers). `waypoints` forces a full polyline (still validated); `points` is a full override that skips routing; `both_ends` draws arrowheads at both ends. Edge labels render as a white badge centered on the longest horizontal segment.

### Building a diagram

```python
from archdiagram import (Diagram, Line, GREEN, GRAY, SLIDE_BG)

d = Diagram(background=SLIDE_BG)
d.add_box("pos", 0.4, 1.2, 3.2, 1.5,
          [Line("Athena POS", bold=True), "2,300 stations"],
          fill=GREEN, border_color=GREEN)
d.add_box("api", 4.2, 1.4, 3.2, 0.8, ["Fraud API"], fill=GRAY, border_color=GRAY)
d.add_edge("pos", "api", label="POST /api/v1/check")
d.save("output/my_deck.pptx")
```

Layout helpers `stack_v`, `stack_h`, and `align` position elements in columns/rows; `add_slide()` starts a new slide (element ids may be reused across slides — edges always resolve within their own slide).

### Hardened rules

- **WCAG 2.1 AA** — text color is chosen so contrast against the box fill is ≥ 4.5:1 (`best_text_color`).
- **Auto-fit font** — largest font size (6–18 pt) that fits every line inside the box after 12 pt padding (`calc_max_font_size`).
- **Orthogonal routing** — connectors only turn at right angles; freeform paths never emit a close element.
- **Strict validation** — `validate()` returns every violation; `save()` raises `DiagramError` listing them rather than producing a broken file.

## Decks from `API.md`

### Dev-environment architecture (`create_architecture_v2`)

Single-slide PTT Digital dev-environment topology (station → RabbitMQ/MongoDB → AI services). The 48-shape census is stable across rebuilds.

### Athena ↔ AI Team fraud deck (`create_athena_ai_fraud_deck`)

Two slides derived from `API.md`:

1. **System architecture** — Athena column, neutral Core Infra (Kong / Redis / Queue), red AI Team (Fraud API, Rule + Anomaly Engines, Worker, Webhook Dispatcher), grouped periphery, and the async `§1.8` flow with a sync `§1.3` footnote.
2. **Multi-Athena async activity** — Athena and AI Team swimlanes showing the `/check → queue → worker → webhook` flow with retry, HMAC, and `webhook_id` idempotency footnotes.

## Output

Built decks land in the `output/` directory and are regenerable with the commands above.
