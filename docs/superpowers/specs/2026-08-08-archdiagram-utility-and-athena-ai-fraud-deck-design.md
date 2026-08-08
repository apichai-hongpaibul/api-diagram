# Design: `archdiagram.py` Utility + Athena ↔ AI Team (Fraud) Deck

Date: 2026-08-08
Status: Approved (user) · pending spec review

## Background

The repo contains two monolithic python-pptx scripts (`create_architecture_pptx.py` v1,
`create_architecture_v2.py` v2) that each bundle style helpers with one hardcoded diagram.
v2 hardens a set of rendering rules (WCAG 2.1 text color, auto-fit font sizing, orthogonal
connectors, route-around-shapes, uniform line weight, 15–20px text padding). This work:

1. Extracts those rules into a reusable utility module, `archdiagram.py`.
2. Migrates the v2 diagram onto the utility (proving the utility on real hard cases).
3. Adds a new two-slide deck from `API.md`: a fraud-detection system architecture diagram
   and an activity diagram of the Athena ↔ AI Team (fraud) async flow.

## Resolved decisions (grill)

| # | Question | Decision |
|---|----------|----------|
| Q1 | Utility form | **C — Hybrid**: declarative node/edge model + escape-hatch helpers |
| Q2 | Routing | **B — Auto-route simple cases, manual override** |
| Q3 | Content model | **B — Structured lines** (`str \| Line(text, bold, bullet, indent)`) |
| Q4 | Rule enforcement | **A — Strict fail** (raise `DiagramError` on violation) |
| Q5 | Existing scripts | **A — Migrate v2 onto utility, delete v1** |
| Q6 | Coordinates | **C — Absolute inches + layout helpers** (`stack_v/h`, `align`) |
| Q7 | Theme | **A — Module defaults** (no Theme object) |
| Q8 | Edge ports | **C — Auto side with override** (`from_port`/`to_port`, default `"auto"`) |

Deck decisions (grill round 2):

| # | Question | Decision |
|---|----------|----------|
| D1 | Deliverable | **C — Both**: architecture + activity diagrams |
| D2 | Team representation | Color-coded boxes (v2 team-tag style), no swimlanes on architecture |
| D3 | Activity representation | **B — Swimlanes** tinted with the same team colors |
| D4 | Architecture scope | **C — Core in detail + grouped periphery** |
| D5 | Primary flow | **B — Async multi-Athena (§1.8)**; sync noted on architecture slide |
| D6 | Fraud API detail | **B — Engine sub-boxes** (Rule Engine, Anomaly Engine) |
| D7 | Team colors | **B — AI team red, Athena team green** |
| D8 | Arrow annotation | **B — Moderate** (endpoint + one payload hint; retry in footnote) |
| D9 | Output | **A — One `.pptx`, two slides** |
| D10 | Shared infra | **A + label "Core Infra"** — neutral gray for Kong/Redis/queue |
| D11 | Branding | **B — Bare titles** (no logo/copyright) |
| D12 | Kong in activity | **C — Omitted, "via Kong" label on the arrow** |

## Part 1 — `archdiagram.py` utility

### Data model

- `Line(text, bold=False, bullet=False, indent=0)` — `str` accepted as shorthand. Renderer
  auto-adds the `•` glyph and indents continuation lines.
- `Box(id, left, top, width, height, content=(), fill=None, border_color=None,
  border_width=Pt(1.5), shape=ROUNDED_RECTANGLE, align=CENTER, fixed_font_size=None,
  fixed_font_color=None)` — text color (WCAG 4.5) and font size (auto-fit) computed unless fixed.
- `Label(text, left, top, width, height, font_size, color, bold, align)` — freeform textbox
  (no background); the escape hatch for floating tags.
- `Container(id, left, top, width, height, fill=None, border_color=None)` — group box; lines
  may cross its border (validated as a container, not an obstacle).
- `Edge(from, to, label="", color=None, width=Pt(1.5), from_port="auto", to_port="auto",
  waypoints=None, points=None, both_ends=False)` — `waypoints` = manual orthogonal route
  override (absolute inches); `points` = full custom polyline override (no port computation,
  used for the v2 1:1 migration); `both_ends` renders arrowheads at both ends.
- `Container(id, left, top, width, height, fill=None, border_color=None, title="")` — `title`
  is a bold header rendered inside the container's top-left corner.

### `Diagram` builder

`Diagram(slide_w=13.33, slide_h=7.5)` collects every element so the router and validator
share full visibility.

- `.add_box(...)`, `.add_label(...)`, `.add_container(...)`, `.add_edge(...)`, `.save(path)`
- Helpers: `.stack_v(x, y, heights, gap)`, `.stack_h(...)`, `.align()` for grid alignment.
- Module-level defaults: padding 12pt (16px), connector weight 1.5pt, arrow size `med`,
  fonts Open Sans / Sarabun, contrast target 4.5:1.

### Auto-router (per edge)

1. Resolve ports: `"auto"` picks the cheapest side; forced ports respected.
2. Candidate paths in order: straight → single-bend L → double-bend Z → route-around blockers.
3. First candidate that passes validation wins.
4. If edge has `waypoints`, validate those instead of routing.
5. No clean route and no valid waypoints → raise (strict).

### Validator — strict fail

Raised in `.save()` before writing; also exposed as `.validate()`.

Errors (`DiagramError`): segment crossing a box/label interior (containers exempt),
point off-slide, non-orthogonal joints, two edges sharing a segment (crossing),
arrow tip not on the target box boundary, colliding manual waypoints.

Contrast and font-fit cannot fail — both are computed (auto-fit prevents overflow).

### Migration

- Rewrite `create_architecture_v2.py` to consume `archdiagram.py`; output path and filename
  unchanged (`output/PTT_Digital_Dev_Architecture_v2.pptx`).
- Delete `create_architecture_pptx.py` (superseded).

## Part 2 — Athena ↔ AI Team (Fraud) deck

Source: `API.md`. One `.pptx`, two slides, bare titles.

### Slide 1 — System Architecture (Athena ↔ AI Team)

Ownership coloring (box fills):

- **Athena Team** (green `#2E7D32`): Athena POS (2,300 stations; webhook endpoint).
- **AI Team (fraud)** (red `#E53935`): Fraud API container → [Rule Engine, Anomaly Engine],
  Background Worker, Webhook Dispatcher.
- **Core Infra** (neutral gray): Kong Gateway, Redis (`velocity:*` + idem keys), Queue.
- **Grouped periphery** (single containers, no internals): Dashboard/Management API,
  Noise Reduction (Suppression), Context Ingestion + external systems (CRM / Pricing / HR / IoT).

Layout: three columns (Athena | Core Infra | AI team) with periphery grouped at the bottom.

Edges:
- Athena POS → Kong → Fraud API (`POST /api/v1/check`, via Kong)
- Fraud API ↔ Redis (`velocity:*`, idem keys)
- Fraud API → Queue → Worker → Webhook Dispatcher → Athena POS (webhook back)
- External systems → API module → Noise Reduction (context ingestion / suppression)

Footnotes: **sync mode (§1.3) also exists**; retry schedule + dead-letter summary.

### Slide 2 — Activity: Multi-Athena `/check` (Async)

Two swimlanes tinted with team colors (green top = Athena Team, red bottom = AI Team),
time flowing left→right.

Steps (arrow-annotated):
1. Athena POS → `POST /check` *(via Kong)* → Fraud API
2. Fraud API → `200 {"status":"ok"}` (immediate, no fraud result)
3. Fraud API → push to queue → Worker
4. Worker → run detection (Rule + Anomaly) → anomaly found
5. Worker → webhook `POST /alert` → Athena POS webhook endpoint
6. Athena POS → `200 {received}`

Footnote: retry schedule (`+30s, +2m, +5m, +10m` → dead-letter), HMAC signature,
`webhook_id` idempotency.

### Utility fit

Uses only Part 1 primitives: `Container` (swimlanes, periphery groups), `Box` (engine
sub-boxes), `Edge(from, to, label, color, ports)`, `stack_v/h/align`. No new capabilities.

## Testing

- Strict validation runs at build time — every generated deck is a smoke test.
- `test_archdiagram.py` (plain asserts, no new deps): collision detection, off-slide,
  route cleanup (no `<a:close/>`, absolute-coordinate geometry), edge labels, WCAG pick.
- Rebuild check: v2 migration and the new deck both save without errors.

## Out of scope

- Sequence-diagram primitives (timeline boxes); activity is expressed via swimlanes + arrows.
- Full payloads on arrows; `API.md` remains the source of detail.
- Theme/branding system; module defaults suffice.
