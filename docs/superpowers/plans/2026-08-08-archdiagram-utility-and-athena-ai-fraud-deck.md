# `archdiagram.py` Utility + Athena ↔ AI Team (Fraud) Deck Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Extract v2's hardened rendering rules into a reusable `archdiagram.py` utility, migrate the v2 diagram onto it, and generate a two-slide Athena ↔ AI Team (fraud) deck from `API.md`.

**Architecture:** A single `archdiagram.py` module holds the declarative data model (`Line`/`Box`/`Label`/`Container`/`Edge`), a `Diagram` builder that renders a python-pptx presentation, an auto-router that produces orthogonal connectors, and a strict validator that raises `DiagramError` at `.save()` on any violation. Deck builders (`create_architecture_v2.py` migrated, `create_athena_ai_fraud_deck.py` new) are thin declarative scripts on top.

**Tech Stack:** Python 3, python-pptx 1.0.2 (already in `.venv/`), lxml, plain-assert tests (no pytest dependency). Run everything with `.venv/bin/python`.

**Source of truth:** `docs/superpowers/specs/2026-08-08-archdiagram-utility-and-athena-ai-fraud-deck-design.md` (committed `cbb1c59`). Wire rules carried over from `create_architecture_v2.py` (WCAG 4.5 text color, auto-fit font with 12pt padding, orthogonal freeform connectors with absolute EMU coordinates and `close=False`).

---

## File Structure

| File | Responsibility |
|------|----------------|
| `archdiagram.py` | New utility module. Constants, WCAG/autofit helpers, data model, `Diagram` builder (render + router + validator). |
| `test_archdiagram.py` | New plain-assert test suite for the utility. |
| `create_architecture_v2.py` | Rewritten: same output (`output/PTT_Digital_Dev_Architecture_v2.pptx`), now consuming `archdiagram.py`. |
| `create_architecture_pptx.py` | Deleted after migration (superseded). |
| `create_athena_ai_fraud_deck.py` | New deck builder: two slides, saved to `output/Athena_AI_Fraud_Deck.pptx`. |
| `docs/superpowers/specs/2026-08-08-...-design.md` | Already committed; contains uncommitted refinement (see Task 1). |

Run tests: `.venv/bin/python test_archdiagram.py` — expected output ends with `all tests passed`, exit 0.

---

### Task 1: Commit pending spec refinement + this plan

**Files:**
- Modify: `docs/superpowers/specs/2026-08-08-archdiagram-utility-and-athena-ai-fraud-deck-design.md` (already edited: `Edge.points`/`both_ends`, `Container.title`)
- Create: `docs/superpowers/plans/2026-08-08-archdiagram-utility-and-athena-ai-fraud-deck.md` (this file)

- [ ] **Step 1: Commit**

```bash
cd /Users/toktak/workspace/api-diagram
git add docs/superpowers/specs/2026-08-08-archdiagram-utility-and-athena-ai-fraud-deck-design.md \
        docs/superpowers/plans/2026-08-08-archdiagram-utility-and-athena-ai-fraud-deck.md
git commit -m "docs: refine archdiagram spec (points/both_ends/container title) and add implementation plan"
```

Expected: commit succeeds; `git log --oneline -2` shows it.

---

### Task 2: `archdiagram.py` — constants, WCAG, auto-fit, data model

**Files:**
- Create: `archdiagram.py`
- Create: `test_archdiagram.py`

- [ ] **Step 1: Write the failing tests** — create `test_archdiagram.py`:

```python
"""Plain-assert tests for archdiagram (run: .venv/bin/python test_archdiagram.py)."""
import os
import tempfile

from archdiagram import (Diagram, Line, DiagramError,
                         best_text_color, calc_max_font_size,
                         WHITE, BLACK, GREEN, AI_RED, GRAY)


def assert_raises(exc_type, fn):
    try:
        fn()
    except exc_type:
        return
    raise AssertionError("expected %s" % exc_type.__name__)


def test_best_text_color():
    assert best_text_color(GREEN) is WHITE    # 5.13:1
    assert best_text_color(AI_RED) is BLACK   # 4.97:1
    assert best_text_color(GRAY) is WHITE     # 6.19:1
    assert best_text_color(WHITE) is BLACK


def test_calc_max_font_size():
    assert calc_max_font_size(2.0, 0.8, ["Rule Engine"]) == 18
    assert calc_max_font_size(1.0, 0.3, ["X"]) == 6          # clamped to min
    assert calc_max_font_size(3.2, 1.5,
                              ["Athena POS", "2,300 stations", "webhook endpoint"]) == 18
    assert calc_max_font_size(2.0, 1.0, []) == 18            # no lines -> max


def test_line_coerce():
    assert Line.coerce("hello") == Line(text="hello")
    line = Line("x", bold=True)
    assert Line.coerce(line) is line
    assert isinstance(Line.coerce("hi"), Line)


if __name__ == "__main__":
    for name, fn in sorted(globals().items()):
        if name.startswith("test_") and callable(fn):
            fn()
            print("PASS %s" % name)
    print("all tests passed")
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `.venv/bin/python test_archdiagram.py`
Expected: `ModuleNotFoundError: No module named 'archdiagram'`

- [ ] **Step 3: Implement** — create `archdiagram.py` with everything below. Header/imports, module defaults, colors, `DiagramError`, WCAG helpers, auto-fit, and the data model:

```python
"""Reusable python-pptx diagram utility.

Hardened rendering rules baked in:
- WCAG 2.1 AA text color (>= 4.5:1) picked from the box fill
- Auto-fit font size (largest size that fits inside the box + 12pt padding)
- Orthogonal connectors routed around shapes; strict validation on save
- Absolute-inch coordinates throughout; freeforms never call add_line_segments(close=True)
"""

from dataclasses import dataclass, field

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from lxml import etree

# --- module defaults -----------------------------------------------------
FONT_EN = "Open Sans"
FONT_TH = "Sarabun"
DEFAULT_PADDING_PT = 12.0
DEFAULT_EDGE_WIDTH = 1.5
CONTRAST_TARGET = 4.5
AUTOFIT_MIN_SIZE = 6
AUTOFIT_MAX_SIZE = 18

# Colors
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x00, 0x00, 0x00)
CYAN = RGBColor(0x00, 0xBF, 0xD8)
DARK_CYAN = RGBColor(0x00, 0x8B, 0xA3)
LIGHT_CYAN_BG = RGBColor(0xE0, 0xF7, 0xFA)
ORANGE = RGBColor(0xFF, 0xA5, 0x00)
DARK_ORANGE = RGBColor(0xFF, 0x8C, 0x00)
GREEN = RGBColor(0x2E, 0x7D, 0x32)
RED = RGBColor(0xCC, 0x00, 0x00)
PINK = RGBColor(0xE9, 0x1E, 0x63)
MAGENTA = RGBColor(0xAD, 0x14, 0x57)
DARK_BLUE = RGBColor(0x0D, 0x47, 0xA1)
DOCKER_BLUE = RGBColor(0x00, 0x96, 0xED)
GRAY = RGBColor(0x61, 0x61, 0x61)
LIGHT_GRAY = RGBColor(0xF5, 0xF5, 0xF5)
AI_RED = RGBColor(0xE5, 0x39, 0x35)
GREEN_TINT = RGBColor(0xE8, 0xF5, 0xE9)
RED_TINT = RGBColor(0xFF, 0xEB, 0xEE)
GRAY_TINT = RGBColor(0xEE, 0xEE, 0xEE)
SLIDE_BG = RGBColor(0xF5, 0xFA, 0xFF)


class DiagramError(Exception):
    """Raised when the diagram violates a hardened rule."""


# --- WCAG 2.1 contrast ---------------------------------------------------
def relative_luminance(rgb):
    """Relative luminance per WCAG 2.1."""
    r, g, b = rgb[0] / 255.0, rgb[1] / 255.0, rgb[2] / 255.0
    r = r / 12.92 if r <= 0.03928 else ((r + 0.055) / 1.055) ** 2.4
    g = g / 12.92 if g <= 0.03928 else ((g + 0.055) / 1.055) ** 2.4
    b = b / 12.92 if b <= 0.03928 else ((b + 0.055) / 1.055) ** 2.4
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def contrast_ratio(rgb1, rgb2):
    l1, l2 = relative_luminance(rgb1), relative_luminance(rgb2)
    lighter, darker = max(l1, l2), min(l1, l2)
    return (lighter + 0.05) / (darker + 0.05)


def best_text_color(bg_rgb):
    """Pick WHITE or BLACK text color with >= 4.5:1 contrast (WCAG 2.1 AA)."""
    bg = (bg_rgb[0], bg_rgb[1], bg_rgb[2])
    white_ratio = contrast_ratio(bg, (255, 255, 255))
    black_ratio = contrast_ratio(bg, (0, 0, 0))
    if white_ratio >= CONTRAST_TARGET and white_ratio >= black_ratio:
        return WHITE
    if black_ratio >= CONTRAST_TARGET and black_ratio >= white_ratio:
        return BLACK
    return WHITE if white_ratio >= black_ratio else BLACK


# --- auto-fit font -------------------------------------------------------
def calc_max_font_size(box_w_inches, box_h_inches, lines,
                       min_size=AUTOFIT_MIN_SIZE, max_size=AUTOFIT_MAX_SIZE,
                       padding_pt=DEFAULT_PADDING_PT):
    """Largest font size (pt) that fits all lines in the box given 12pt padding."""
    usable_w_pt = (box_w_inches * 72) - 2 * padding_pt
    usable_h_pt = (box_h_inches * 72) - 2 * padding_pt
    num_lines = len(lines)
    if num_lines == 0:
        return max_size
    max_line_len = max(len(line) for line in lines)
    if max_line_len == 0:
        return max_size
    h_limit = usable_h_pt / (num_lines * 1.3)
    w_limit = usable_w_pt / (max_line_len * 0.52)
    optimal = max(min_size, min(max_size, int(min(h_limit, w_limit))))
    return optimal


# --- data model ----------------------------------------------------------
@dataclass
class Line:
    text: str
    bold: bool = False
    bullet: bool = False
    indent: int = 0

    @classmethod
    def coerce(cls, value):
        if isinstance(value, str):
            return cls(text=value)
        return value


@dataclass
class Box:
    id: str
    left: float
    top: float
    width: float
    height: float
    content: list = field(default_factory=list)  # list[Line]
    fill: RGBColor = None
    border_color: RGBColor = None
    border_width: float = 1.5
    shape: MSO_SHAPE = MSO_SHAPE.ROUNDED_RECTANGLE
    align: PP_ALIGN = PP_ALIGN.CENTER
    fixed_font_size: int = None
    fixed_font_color: RGBColor = None
    font_name: str = FONT_EN


@dataclass
class Label:
    id: str
    text: str
    left: float
    top: float
    width: float
    height: float
    font_size: float = 8
    color: RGBColor = BLACK
    bold: bool = False
    align: PP_ALIGN = PP_ALIGN.LEFT
    font_name: str = FONT_EN


@dataclass
class Container:
    id: str
    left: float
    top: float
    width: float
    height: float
    fill: RGBColor = None
    border_color: RGBColor = None
    border_width: float = 1.5
    title: str = ""


@dataclass
class Edge:
    from_id: str
    to_id: str
    label: str = ""
    color: RGBColor = BLACK
    width: float = DEFAULT_EDGE_WIDTH
    from_port: str = "auto"
    to_port: str = "auto"
    waypoints: list = None      # full polyline in absolute inches (bypasses routing)
    points: list = None         # full polyline override (no port computation)
    both_ends: bool = False
    id: str = None
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `.venv/bin/python test_archdiagram.py`
Expected: prints `PASS test_best_text_color`, `PASS test_calc_max_font_size`, `PASS test_line_coerce`, then `all tests passed`, exit 0.

- [ ] **Step 5: Commit**

```bash
cd /Users/toktak/workspace/api-diagram
git add archdiagram.py test_archdiagram.py
git commit -m "feat: archdiagram constants, WCAG contrast, auto-fit font, data model"
```

---

### Task 3: `Diagram` builder — pages, adders, render primitives

**Files:**
- Modify: `archdiagram.py` (append `Diagram` class and render methods)
- Modify: `test_archdiagram.py` (append rendering tests)

- [ ] **Step 1: Write the failing tests** — append to `test_archdiagram.py`:

```python
from pptx import Presentation
from pptx.util import Inches


def _tmp_path():
    fd, path = tempfile.mkstemp(suffix=".pptx")
    os.close(fd)
    return path


def _build_doc():
    d = Diagram()
    d.add_box("a", 1, 1, 1, 1, ["A"])
    d.add_box("b", 4, 1, 1, 1, ["B"])
    d.add_edge("a", "b")
    return d


def test_two_slides_one_file():
    path = _tmp_path()
    d = Diagram()
    d.add_box("a", 1, 1, 1, 1, ["A"])
    d.add_box("b", 4, 1, 1, 1, ["B"])
    d.add_edge("a", "b")
    d.add_slide()
    d.add_box("a2", 1, 1, 1, 1, ["A2"])
    d.save(path)
    prs = Presentation(path)
    assert len(prs.slides) == 2
    os.remove(path)


def test_route_cleanup_no_close():
    path = _tmp_path()
    _build_doc().save(path)
    prs = Presentation(path)
    xml = prs.slides[0]._element.xml
    assert "<a:close" not in xml
    assert "Freeform" in xml
    os.remove(path)


def test_route_absolute_coordinates():
    path = _tmp_path()
    _build_doc().save(path)
    prs = Presentation(path)
    root = prs.slides[0]._element
    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
          "p": "http://schemas.openxmlformats.org/presentationml/2006/main"}
    off = root.find(".//p:spPr/a:xfrm/a:off", ns)
    path_el = root.find(".//p:spPr/a:custGeom/a:pathLst/a:path", ns)
    pt = path_el.findall("./a:lnTo/a:pt", ns)[-1]
    abs_x = int(off.get("x")) + int(pt.get("x"))
    abs_y = int(off.get("y")) + int(pt.get("y"))
    assert (abs_x, abs_y) == (int(Inches(4.0)), int(Inches(1.5))), (abs_x, abs_y)
    os.remove(path)


def test_container_title_rendered():
    path = _tmp_path()
    d = Diagram()
    d.add_container("c", 1, 1, 4, 3, title="Group\nsubtitle")
    d.save(path)
    prs = Presentation(path)
    xml = prs.slides[0]._element.xml
    assert "Group" in xml
    assert "subtitle" in xml
    os.remove(path)
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `.venv/bin/python test_archdiagram.py`
Expected: fails — `AttributeError: 'Diagram' object has no attribute 'add_box'`

- [ ] **Step 3: Implement** — append to `archdiagram.py`:

```python
class Diagram:
    """Collects elements across one or more slides and renders/validates them."""

    _EPS = 0.001

    def __init__(self, slide_w=13.33, slide_h=7.5, background=None):
        self.slide_w = slide_w
        self.slide_h = slide_h
        self.background = background
        self._pages = [self._new_page()]
        self._edge_counter = 0

    # --- page / element management --------------------------------------
    @staticmethod
    def _new_page():
        return {"boxes": {}, "labels": {}, "containers": {}, "edges": []}

    @property
    def _page(self):
        return self._pages[-1]

    def add_slide(self):
        self._pages.append(self._new_page())

    def add_box(self, id, left, top, width, height, content=(), **kw):
        box = Box(id=id, left=left, top=top, width=width, height=height,
                  content=[Line.coerce(c) for c in content], **kw)
        self._page["boxes"][id] = box
        return box

    def add_label(self, id, text, left, top, width, height, **kw):
        label = Label(id=id, text=text, left=left, top=top,
                      width=width, height=height, **kw)
        self._page["labels"][id] = label
        return label

    def add_container(self, id, left, top, width, height, **kw):
        container = Container(id=id, left=left, top=top,
                              width=width, height=height, **kw)
        self._page["containers"][id] = container
        return container

    def add_edge(self, from_id, to_id, **kw):
        self._edge_counter += 1
        edge = Edge(from_id=from_id, to_id=to_id,
                    id="edge%d" % self._edge_counter, **kw)
        self._page["edges"].append(edge)
        return edge

    # --- geometry helpers ------------------------------------------------
    def rect(self, el):
        return (el.left, el.top, el.left + el.width, el.top + el.height)

    def element(self, eid):
        for page in self._pages:
            for key in ("boxes", "labels", "containers"):
                if eid in page[key]:
                    return page[key][eid]
        raise DiagramError("unknown element id %r" % (eid,))

    @staticmethod
    def _kind(el):
        if isinstance(el, Box):
            return "box"
        if isinstance(el, Label):
            return "label"
        return "container"

    def _obstacles(self, page):
        obs = list(page["boxes"].values())
        obs.extend(page["labels"].values())
        return obs

    @staticmethod
    def _segments_of(points):
        return [(points[i], points[i + 1]) for i in range(len(points) - 1)]

    @staticmethod
    def _segments_overlap(a, b):
        (x1, y1), (x2, y2) = a
        (x3, y3), (x4, y4) = b
        if y1 == y2 and y3 == y4 and y1 == y3:
            lo, hi = max(min(x1, x2), min(x3, x4)), min(max(x1, x2), max(x3, x4))
            return hi - lo > 1e-6
        if x1 == x2 and x3 == x4 and x1 == x3:
            lo, hi = max(min(y1, y2), min(y3, y4)), min(max(y1, y2), max(y3, y4))
            return hi - lo > 1e-6
        return False

    # --- layout helpers --------------------------------------------------
    def stack_v(self, x, start_y, heights, gap=0.2):
        """Return [(x, top), ...] stacking boxes of the given heights at column x."""
        out = []
        y = start_y
        for h in heights:
            out.append((x, y))
            y += h + gap
        return out

    def stack_h(self, y, start_x, widths, gap=0.2):
        """Return [(left, y), ...] stacking boxes of the given widths at row y."""
        out = []
        x = start_x
        for w in widths:
            out.append((x, y))
            x += w + gap
        return out

    def align(self, ids, top=None, left=None):
        """Move boxes/labels so all share the given top and/or left."""
        for eid in ids:
            el = self.element(eid)
            if top is not None:
                el.top = top
            if left is not None:
                el.left = left

    # --- rendering -------------------------------------------------------
    def _new_slide(self, prs):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        if self.background is not None:
            fill = slide.background.fill
            fill.solid()
            fill.fore_color.rgb = self.background
        return slide

    def _fill_text(self, tf, texts, font_size, color, align, font_name, bold=None):
        tf.word_wrap = True
        tf.auto_size = None
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Pt(DEFAULT_PADDING_PT)
        tf.margin_right = Pt(DEFAULT_PADDING_PT)
        tf.margin_top = Pt(DEFAULT_PADDING_PT)
        tf.margin_bottom = Pt(DEFAULT_PADDING_PT)
        for i, text in enumerate(texts):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.text = text
            p.font.size = Pt(font_size)
            p.font.name = font_name
            p.font.color.rgb = color
            p.alignment = align
            if bold and bold[i]:
                p.font.bold = True

    def _render_box(self, slide, box):
        shape = slide.shapes.add_shape(box.shape, Inches(box.left), Inches(box.top),
                                       Inches(box.width), Inches(box.height))
        if box.fill is not None:
            shape.fill.solid()
            shape.fill.fore_color.rgb = box.fill
        else:
            shape.fill.background()
        if box.border_color is not None:
            shape.line.color.rgb = box.border_color
            shape.line.width = Pt(box.border_width)
        else:
            shape.line.fill.background()
        texts = ["    " * l.indent + ("\u2022 " if l.bullet else "") + l.text
                 for l in box.content]
        text_color = box.fixed_font_color or (best_text_color(box.fill) if box.fill else BLACK)
        font_size = box.fixed_font_size or calc_max_font_size(box.width, box.height, texts)
        self._fill_text(shape.text_frame, texts, font_size, text_color,
                        box.align, box.font_name, bold=[l.bold for l in box.content])
        return shape

    def _render_label(self, slide, label):
        txBox = slide.shapes.add_textbox(Inches(label.left), Inches(label.top),
                                         Inches(label.width), Inches(label.height))
        tf = txBox.text_frame
        tf.word_wrap = True
        for i, text in enumerate(label.text.split("\n")):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.text = text
            p.font.size = Pt(label.font_size)
            p.font.name = label.font_name
            p.font.bold = label.bold
            p.font.color.rgb = label.color
            p.alignment = label.align
        return txBox

    def _render_container(self, slide, container):
        shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                       Inches(container.left), Inches(container.top),
                                       Inches(container.width), Inches(container.height))
        if container.fill is not None:
            shape.fill.solid()
            shape.fill.fore_color.rgb = container.fill
        else:
            shape.fill.background()
        if container.border_color is not None:
            shape.line.color.rgb = container.border_color
            shape.line.width = Pt(container.border_width)
        else:
            shape.line.fill.background()
        if container.title:
            color = best_text_color(container.fill) if container.fill else BLACK
            txBox = slide.shapes.add_textbox(
                Inches(container.left + 0.15), Inches(container.top + 0.08),
                Inches(container.width - 0.3), Inches(0.5))
            tf = txBox.text_frame
            tf.word_wrap = True
            for i, text in enumerate(container.title.split("\n")):
                p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                p.text = text
                p.font.size = Pt(12 if i == 0 else 10)
                p.font.name = FONT_EN
                p.font.bold = i == 0
                p.font.color.rgb = color
                p.alignment = PP_ALIGN.LEFT
        return shape

    def _draw_polyline(self, slide, points, color, width_pt,
                       arrow_start=False, arrow_end=True):
        emu_points = [(Inches(x), Inches(y)) for x, y in points]
        builder = slide.shapes.build_freeform(*emu_points[0])
        builder.add_line_segments(emu_points[1:], close=False)
        shape = builder.convert_to_shape()
        shape.fill.background()
        shape.line.color.rgb = color
        shape.line.width = Pt(width_pt)
        ln = shape.line._ln
        if arrow_end:
            t = etree.SubElement(ln, qn("a:tailEnd"))
            t.set("type", "triangle")
            t.set("w", "med")
            t.set("len", "med")
        if arrow_start:
            h = etree.SubElement(ln, qn("a:headEnd"))
            h.set("type", "triangle")
            h.set("w", "med")
            h.set("len", "med")
        return shape

    # --- placeholders filled in later tasks ------------------------------
    def _route_edge(self, edge, placed, page):           # Task 5
        raise NotImplementedError

    def _validate_page(self, page):                      # Task 4
        raise NotImplementedError

    def validate(self):                                  # Task 4
        raise NotImplementedError

    def _render_edge(self, slide, edge, points):         # Task 5
        raise NotImplementedError

    def save(self, path):                                # Task 4 wiring
        raise NotImplementedError
```

- [ ] **Step 4: Run the tests that can pass now**

Run: `.venv/bin/python test_archdiagram.py`
Expected: `test_two_slides_one_file`, `test_container_title_rendered` still fail via `NotImplementedError` from `save`. To isolate rendering, temporarily set `save` to render only (skip validation) — **do this now**:

Replace the `save` placeholder with:

```python
    def save(self, path):
        prs = Presentation()
        prs.slide_width = Inches(self.slide_w)
        prs.slide_height = Inches(self.slide_h)
        for page in self._pages:
            slide = self._new_slide(prs)
            for container in page["containers"].values():
                self._render_container(slide, container)
            for box in page["boxes"].values():
                self._render_box(slide, box)
            for label in page["labels"].values():
                self._render_label(slide, label)
            for edge in page["edges"]:
                points = self._route_edge(edge, [], page)
                self._render_edge(slide, edge, points)
        prs.save(path)
```

Run: `.venv/bin/python test_archdiagram.py`
Expected: `test_route_cleanup_no_close`, `test_route_absolute_coordinates`, `test_container_title_rendered` PASS; `test_two_slides_one_file` PASS.

- [ ] **Step 5: Commit**

```bash
cd /Users/toktak/workspace/api-diagram
git add archdiagram.py test_archdiagram.py
git commit -m "feat: Diagram builder pages, render primitives, orthogonal freeform"
```

---

### Task 4: Strict validator

**Files:**
- Modify: `archdiagram.py` (implement `_validate_page`, `validate`, finish `save`)
- Modify: `test_archdiagram.py` (append validator tests)

- [ ] **Step 1: Write the failing tests** — append to `test_archdiagram.py`:

```python
def test_collision_detected():
    d = Diagram()
    d.add_box("a", 1, 1, 2, 2, ["A"])
    d.add_box("b", 2, 1, 2, 2, ["B"])
    errors = d.validate()
    assert any("overlaps" in e for e in errors), errors


def test_off_slide_detected():
    d = Diagram()
    d.add_box("a", 13.0, 7.2, 1.0, 1.0, ["A"])
    errors = d.validate()
    assert any("off-slide" in e for e in errors), errors


def test_non_orthogonal_detected():
    d = Diagram()
    d.add_box("a", 1, 1, 1, 1, ["A"])
    d.add_box("b", 4, 1, 1, 1, ["B"])
    d.add_edge("a", "b", waypoints=[(2.0, 1.5), (3.0, 2.2), (4.0, 1.5)])
    errors = d.validate()
    assert any("non-orthogonal" in e for e in errors), errors


def test_arrow_tip_off_target_detected():
    d = Diagram()
    d.add_box("a", 1, 1, 1, 1, ["A"])
    d.add_box("b", 4, 1, 1, 1, ["B"])
    d.add_edge("a", "b", waypoints=[(2.0, 1.5), (4.5, 1.5)])
    errors = d.validate()
    assert any("arrow tip" in e for e in errors), errors


def test_shared_segment_detected():
    d = Diagram()
    d.add_box("a", 1, 1, 1, 1, ["A"])
    d.add_box("b", 4, 1, 1, 1, ["B"])
    path = [(2.0, 1.5), (3.0, 1.5), (4.0, 1.5)]
    d.add_edge("a", "b", waypoints=path)
    d.add_edge("a", "b", waypoints=path)
    errors = d.validate()
    assert any("shares a segment" in e for e in errors), errors


def test_waypoint_collision_detected():
    d = Diagram()
    d.add_box("a", 1, 1, 1, 1, ["A"])
    d.add_box("b", 4, 1, 1, 1, ["B"])
    d.add_box("c", 2.5, 1, 1, 1, ["C"])
    d.add_edge("a", "b", waypoints=[(2.0, 1.5), (3.0, 1.5), (4.0, 1.5)])
    errors = d.validate()
    assert any("crosses interior" in e or "lies inside" in e for e in errors), errors


def test_container_exempt_from_collision():
    d = Diagram()
    d.add_container("c", 2.5, 1, 1, 3, title="Group")
    d.add_box("a", 1, 1.8, 1, 1, ["A"])
    d.add_box("b", 4, 1.8, 1, 1, ["B"])
    d.add_edge("a", "b")
    assert d.validate() == [], d.validate()
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `.venv/bin/python test_archdiagram.py`
Expected: fails — `NotImplementedError` from `validate`.

- [ ] **Step 3: Implement** — in `archdiagram.py`, replace the `_validate_page`, `validate`, and `save` placeholders:

```python
    def _on_boundary(self, el, x, y, eps=0.02):
        l, t, r, b = self.rect(el)
        return ((abs(x - l) <= eps and t - eps <= y <= b + eps) or
                (abs(x - r) <= eps and t - eps <= y <= b + eps) or
                (abs(y - t) <= eps and l - eps <= x <= r + eps) or
                (abs(y - b) <= eps and l - eps <= x <= r + eps))

    def _inside(self, el, x, y, eps=None):
        if eps is None:
            eps = self._EPS
        l, t, r, b = self.rect(el)
        return l + eps < x < r - eps and t + eps < y < b - eps

    def _segment_hits(self, el, seg):
        """True if the axis-aligned segment crosses the interior of el."""
        (x1, y1), (x2, y2) = seg
        l, t, r, b = self.rect(el)
        if x1 == x2:
            if not (l + self._EPS < x1 < r - self._EPS):
                return False
            return min(y1, y2) < b - self._EPS and max(y1, y2) > t + self._EPS
        if y1 == y2:
            if not (t + self._EPS < y1 < b - self._EPS):
                return False
            return min(x1, x2) < r - self._EPS and max(x1, x2) > l + self._EPS
        return True  # diagonal: caller flags orthogonality too

    def _validate_edge(self, edge, points, page):
        errors = []
        if len(points) < 2:
            errors.append("edge has fewer than 2 points")
            return errors
        for i in range(len(points) - 1):
            (x1, y1), (x2, y2) = points[i], points[i + 1]
            if x1 != x2 and y1 != y2:
                errors.append("non-orthogonal segment %s -> %s" % (points[i], points[i + 1]))
        for x, y in points:
            if (x < -1e-6 or y < -1e-6 or
                    x > self.slide_w + 1e-6 or y > self.slide_h + 1e-6):
                errors.append("point (%.2f,%.2f) is off-slide" % (x, y))
        try:
            src = self.element(edge.from_id)
            dst = self.element(edge.to_id)
        except DiagramError as exc:
            errors.append(str(exc))
            return errors
        if not self._on_boundary(src, *points[0]):
            errors.append("start point %s not on source %r boundary"
                          % (points[0], edge.from_id))
        if not self._on_boundary(dst, *points[-1]):
            errors.append("arrow tip %s not on target %r boundary"
                          % (points[-1], edge.to_id))
        for el in self._obstacles(page):
            for seg in self._segments_of(points):
                if self._segment_hits(el, seg):
                    errors.append("segment %s crosses interior of %r" % (seg, el.id))
            for x, y in points[1:-1]:
                if self._inside(el, x, y):
                    errors.append("point (%.2f,%.2f) lies inside %r" % (x, y, el.id))
        return errors

    def _route_edge(self, edge, placed, page):           # kept simple here; Task 5 upgrades it
        if edge.points is not None:
            return [tuple(p) for p in edge.points]
        if edge.waypoints is not None:
            return [tuple(p) for p in edge.waypoints]
        return self._auto_route(edge, placed, page)      # Task 5 implements

    def _auto_route(self, edge, placed, page):           # placeholder, Task 5
        raise NotImplementedError

    def _validate_page(self, page):
        errors = []
        elements = list(page["boxes"].values()) + list(page["labels"].values())
        for el in elements:
            l, t, r, b = self.rect(el)
            if (l < -1e-6 or t < -1e-6 or
                    r > self.slide_w + 1e-6 or b > self.slide_h + 1e-6):
                errors.append("%s %r is off-slide (%.2f,%.2f,%.2f,%.2f)"
                              % (self._kind(el), el.id, l, t, r, b))
        for i in range(len(elements)):
            for j in range(i + 1, len(elements)):
                a, b_el = elements[i], elements[j]
                l1, t1, r1, b1 = self.rect(a)
                l2, t2, r2, b2 = self.rect(b_el)
                if (l1 < r2 - self._EPS and l2 < r1 - self._EPS and
                        t1 < b2 - self._EPS and t2 < b1 - self._EPS):
                    errors.append("%s %r overlaps %s %r"
                                  % (self._kind(a), a.id, self._kind(b_el), b_el.id))
        placed = []
        for edge in page["edges"]:
            try:
                points = self._route_edge(edge, placed, page)
            except DiagramError as exc:
                errors.append("%s: %s" % (edge.id, exc))
                continue
            for e in self._validate_edge(edge, points, page):
                errors.append("%s: %s" % (edge.id, e))
            for seg in self._segments_of(points):
                for other in placed:
                    if self._segments_overlap(seg, other):
                        errors.append("%s: shares a segment with another edge" % edge.id)
            placed.extend(self._segments_of(points))
        return errors

    def validate(self):
        errors = []
        for i, page in enumerate(self._pages, start=1):
            for e in self._validate_page(page):
                errors.append("slide %d: %s" % (i, e))
        return errors

    def save(self, path):
        errors = self.validate()
        if errors:
            raise DiagramError("\n".join(errors))
        prs = Presentation()
        prs.slide_width = Inches(self.slide_w)
        prs.slide_height = Inches(self.slide_h)
        for page in self._pages:
            slide = self._new_slide(prs)
            for container in page["containers"].values():
                self._render_container(slide, container)
            for box in page["boxes"].values():
                self._render_box(slide, box)
            for label in page["labels"].values():
                self._render_label(slide, label)
            placed = []
            for edge in page["edges"]:
                points = self._route_edge(edge, placed, page)
                self._render_edge(slide, edge, points)
                placed.extend(self._segments_of(points))
        prs.save(path)
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `.venv/bin/python test_archdiagram.py`
Expected: all current tests PASS. (`test_route_*` tests use waypoints-free edges → still `NotImplementedError` from `_auto_route`; `test_container_exempt_from_collision`, `test_waypoint_collision_detected`, etc. that use `waypoints=` or `d.validate()` without auto-routing pass. Leave the auto-route-dependent tests failing until Task 5 — run the file and confirm the **only** failures are `NotImplementedError` from `_auto_route`.)

- [ ] **Step 5: Commit**

```bash
cd /Users/toktak/workspace/api-diagram
git add archdiagram.py test_archdiagram.py
git commit -m "feat: strict validator (collision, off-slide, orthogonality, shared segments)"
```

---

### Task 5: Auto-router + edge labels

**Files:**
- Modify: `archdiagram.py` (implement `_auto_route`, `_render_edge`, `_render_edge_label`)
- Modify: `test_archdiagram.py` (append router + label tests)

- [ ] **Step 1: Write the failing tests** — append to `test_archdiagram.py`:

```python
def test_route_around_blocker():
    d = Diagram()
    d.add_box("a", 1, 3, 1, 1, ["A"])
    d.add_box("b", 8, 3, 1, 1, ["B"])
    d.add_box("wall", 4, 2, 2, 3, ["W"])
    d.add_edge("a", "b")
    assert d.validate() == [], d.validate()


def test_no_clean_route_raises():
    d = Diagram()
    d.add_box("a", 1, 3, 1, 1, ["A"])
    d.add_box("b", 8, 3, 1, 1, ["B"])
    d.add_box("wall", 4, 0, 2, 8, ["W"])
    d.add_edge("a", "b")
    assert_raises(DiagramError, lambda: d.save(_tmp_path()))


def test_forced_ports():
    d = Diagram()
    d.add_box("a", 1, 1, 2, 2, ["A"])
    d.add_box("b", 4, 3, 2, 2, ["B"])
    d.add_edge("a", "b", from_port="bottom")
    assert d.validate() == [], d.validate()


def test_waypoints_override():
    d = Diagram()
    d.add_box("a", 1, 1, 1, 1, ["A"])
    d.add_box("b", 4, 1, 1, 1, ["B"])
    d.add_edge("a", "b", waypoints=[(2.0, 1.5), (2.0, 2.5), (4.0, 2.5), (4.0, 1.5)])
    assert d.validate() == [], d.validate()


def test_points_override_skips_routing():
    d = Diagram()
    d.add_box("a", 1, 1, 1, 1, ["A"])
    d.add_box("b", 4, 1, 1, 1, ["B"])
    d.add_edge("a", "b", points=[(2.0, 1.5), (3.0, 1.5), (3.0, 2.5), (4.0, 2.5)])
    assert d.validate() == [], d.validate()


def test_edge_label_rendered():
    path = _tmp_path()
    d = Diagram()
    d.add_box("a", 1, 1, 1, 1, ["A"])
    d.add_box("b", 4, 1, 1, 1, ["B"])
    d.add_edge("a", "b", label="hello label")
    d.save(path)
    prs = Presentation(path)
    xml = prs.slides[0]._element.xml
    assert "hello label" in xml
    os.remove(path)


def test_stack_align_helpers():
    d = Diagram()
    assert d.stack_v(1.0, 1.0, [1, 1, 1], gap=0.2) == [(1.0, 1.0), (1.0, 2.2), (1.0, 3.4)]
    assert d.stack_h(2.0, 0.5, [1, 1], gap=0.1) == [(0.5, 2.0), (1.6, 2.0)]
    d.add_box("x", 0, 0, 1, 1, ["X"])
    d.add_box("y", 2, 2, 1, 1, ["Y"])
    d.align(["x", "y"], top=3.0)
    assert d.element("x").top == 3.0
    assert d.element("y").top == 3.0
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `.venv/bin/python test_archdiagram.py`
Expected: fails — `NotImplementedError` from `_auto_route` / `_render_edge`.

- [ ] **Step 3: Implement** — in `archdiagram.py`, replace the `_auto_route` placeholder and add `_render_edge`/`_render_edge_label`:

```python
    def _side_points(self, el, side):
        """Candidate exit/entry points on the requested side(s) of el (absolute inches)."""
        l, t, r, b = self.rect(el)
        ys = [(t + b) / 2] if b - t < 0.31 else [t + 0.15, (t + b) / 2, b - 0.15]
        xs = [(l + r) / 2] if r - l < 0.31 else [l + 0.15, (l + r) / 2, r - 0.15]
        pts = []
        if side in ("auto", "right"):
            pts += [(r, y) for y in ys]
        if side in ("auto", "left"):
            pts += [(l, y) for y in ys]
        if side in ("auto", "top"):
            pts += [(x, t) for x in xs]
        if side in ("auto", "bottom"):
            pts += [(x, b) for x in xs]
        return pts

    def _candidate_offsets(self, page):
        xs = {0.0, self.slide_w}
        ys = {0.0, self.slide_h}
        for el in self._obstacles(page):
            l, t, r, b = self.rect(el)
            xs.update((l - 0.15, l, r, r + 0.15))
            ys.update((t - 0.15, t, b, b + 0.15))
        return sorted(xs), sorted(ys)

    def _straight_paths(self, edge, src, dst):
        paths = []
        l1, t1, r1, b1 = self.rect(src)
        l2, t2, r2, b2 = self.rect(dst)

        def overlap(a1, a2, c1, c2):
            lo, hi = max(a1, c1), min(a2, c2)
            return (lo, hi) if hi - lo > 0.01 else None

        ov = overlap(t1, b1, t2, b2)
        if r1 <= l2 and ov:
            y = (ov[0] + ov[1]) / 2
            paths.append([(r1, y), (l2, y)])
        if r2 <= l1 and ov:
            y = (ov[0] + ov[1]) / 2
            paths.append([(l1, y), (r2, y)])
        ov = overlap(l1, r1, l2, r2)
        if b1 <= t2 and ov:
            x = (ov[0] + ov[1]) / 2
            paths.append([(x, b1), (x, t2)])
        if b2 <= t1 and ov:
            x = (ov[0] + ov[1]) / 2
            paths.append([(x, t1), (x, b2)])
        return paths

    def _bend_paths(self, edge, src, dst, xs, ys):
        paths = []
        for s in self._side_points(src, edge.from_port):
            for e in self._side_points(dst, edge.to_port):
                x1, y1 = s
                x2, y2 = e
                paths.append([(x1, y1), (x1, y2), (x2, y2)])  # V-H (1 bend)
                paths.append([(x1, y1), (x2, y1), (x2, y2)])  # H-V (1 bend)
                for mx in xs:
                    paths.append([(x1, y1), (mx, y1), (mx, y2), (x2, y2)])  # H-V-H
                for my in ys:
                    paths.append([(x1, y1), (x1, my), (x2, my), (x2, y2)])  # V-H-V
        return paths

    def _auto_route(self, edge, placed, page):
        src = self.element(edge.from_id)
        dst = self.element(edge.to_id)
        xs, ys = self._candidate_offsets(page)
        candidates = self._straight_paths(edge, src, dst)
        candidates += self._bend_paths(edge, src, dst, xs, ys)
        best = None
        best_len = None
        for path in candidates:
            if self._validate_edge(edge, path, page):
                continue
            if any(self._segments_overlap(seg, other)
                   for seg in self._segments_of(path)
                   for other in placed):
                continue
            length = sum(abs(x2 - x1) + abs(y2 - y1)
                         for (x1, y1), (x2, y2) in self._segments_of(path))
            if best is None or length < best_len:
                best, best_len = path, length
        if best is None:
            raise DiagramError("no clean orthogonal route from %r to %r"
                               % (edge.from_id, edge.to_id))
        return best

    def _render_edge(self, slide, edge, points):
        self._draw_polyline(slide, points, edge.color, edge.width,
                            arrow_start=edge.both_ends, arrow_end=True)
        if edge.label:
            self._render_edge_label(slide, edge, points)

    def _render_edge_label(self, slide, edge, points):
        segs = self._segments_of(points)
        if not segs:
            return
        horizontal = [s for s in segs if s[0][1] == s[1][1]]
        if horizontal:
            (x1, y1), (x2, y2) = max(horizontal, key=lambda s: abs(s[0][0] - s[1][0]))
            cx, cy = (x1 + x2) / 2, y1
        else:
            (x1, y1), (x2, y2) = max(segs, key=lambda s: abs(s[0][1] - s[1][1]))
            cx, cy = x1 + 0.3, (y1 + y2) / 2
        w = 0.11 * len(edge.label) + 0.35
        h = 0.28
        shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                       Inches(cx - w / 2), Inches(cy - h / 2),
                                       Inches(w), Inches(h))
        shape.fill.solid()
        shape.fill.fore_color.rgb = WHITE
        shape.line.color.rgb = GRAY
        shape.line.width = Pt(0.5)
        tf = shape.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = edge.label
        p.font.size = Pt(8)
        p.font.name = FONT_EN
        p.font.color.rgb = BLACK
        p.alignment = PP_ALIGN.CENTER
        return shape
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `.venv/bin/python test_archdiagram.py`
Expected: **all** tests PASS, ends with `all tests passed`, exit 0.

- [ ] **Step 5: Commit**

```bash
cd /Users/toktak/workspace/api-diagram
git add archdiagram.py test_archdiagram.py
git commit -m "feat: auto-router (straight/L/Z/around), waypoints/points overrides, edge labels"
```

---

### Task 6: Migrate v2 onto the utility

**Files:**
- Rewrite: `create_architecture_v2.py`

This rewrites the file with identical output (`output/PTT_Digital_Dev_Architecture_v2.pptx`, 48 shapes = 20 autoshapes + 16 textboxes + 12 freeforms).

- [ ] **Step 1: Verify the parity target on the current output**

Run: `.venv/bin/python - <<'PY'
from pptx import Presentation
p = Presentation("output/PTT_Digital_Dev_Architecture_v2.pptx")
s = p.slides[0]
from collections import Counter
c = Counter(str(sh.shape_type) for sh in s.shapes)
print(len(s.shapes), c)
PY`
Expected: `48 Counter({'AUTO_SHAPE (1)': 20, 'TEXT_BOX (17)': 16, 'FREEFORM (5)': 12})`

- [ ] **Step 2: Rewrite `create_architecture_v2.py`** (complete file):

```python
"""
PTT Digital Dev Environment Architecture Diagram - v2.
Rebuilt on archdiagram.py; output is equivalent to the standalone version
(output/PTT_Digital_Dev_Architecture_v2.pptx, 48 shapes).
"""
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN

from archdiagram import (
    Diagram, Line, SLIDE_BG, WHITE, BLACK, GREEN, RED, ORANGE, MAGENTA,
    CYAN, DARK_CYAN, DARK_ORANGE, DARK_BLUE, DOCKER_BLUE, GRAY, LIGHT_GRAY,
    LIGHT_CYAN_BG, AI_RED, FONT_EN,
)


def create_diagram():
    d = Diagram(background=SLIDE_BG)

    # ==================== TITLE & BRANDING ====================
    d.add_label("title", "To be (dev environment)", 0.3, 0.1, 4.5, 0.6,
                font_size=22, bold=True, color=BLACK, font_name=FONT_EN)
    d.add_label("brand", "ptt DIGITAL", 11.0, 0.1, 2.0, 0.5,
                font_size=14, bold=True, color=DARK_ORANGE,
                align=PP_ALIGN.RIGHT, font_name=FONT_EN)
    d.add_label("copyright", "Copyright\u00a9 2025 by PTT Digital Solutions Company Limited. All rights reserved.",
                0.3, 7.05, 5.5, 0.35, font_size=6, color=GREEN)

    # ==================== TOP SECTION ====================
    d.add_label("docker1", "\U0001f433 docker", 5.9, 0.55, 0.9, 0.25,
                font_size=6, color=DOCKER_BLUE)
    d.add_label("docker2", "\U0001f433 docker", 9.0, 0.55, 0.9, 0.25,
                font_size=6, color=DOCKER_BLUE)
    d.add_box("ticket_mgmt", 5.3, 0.85, 2.3, 1.15,
              [Line("Ticket", bold=True), "management", "website", "10.224.183.63"],
              fill=CYAN, border_color=DARK_CYAN, border_width=2)
    d.add_box("ai", 8.7, 0.85, 1.5, 1.0,
              [Line("AI", bold=True), "10.224.247.63"],
              fill=CYAN, border_color=DARK_CYAN, border_width=2)
    d.add_box("ai_icon", 10.3, 0.95, 0.5, 0.5, [Line("AI", bold=True)], fill=AI_RED)

    # ==================== API LABELS ====================
    d.add_label("api_label", "API : Post update status", 0.3, 0.8, 2.2, 0.3,
                font_size=8, color=ORANGE, bold=True)

    # ==================== STATION (LEFT) ====================
    d.add_box("station", 0.3, 2.7, 2.2, 1.2,
              [Line("\u26fd Lavender station", bold=True),
               "SITE CODE : T999", "IP SIM : 10.125.31.63"],
              fill=WHITE, border_color=ORANGE, border_width=2.5,
              fixed_font_color=BLACK)
    d.add_box("lavga", 0.8, 3.95, 1.1, 0.35, [Line("LAVGA", bold=True)],
              fill=RGBColor(0x33, 0x33, 0x33))
    d.add_label("station_data_right", "- Dispenser\n- Tank gauge\n- Web Config",
                2.6, 2.95, 1.4, 0.8, font_size=7, color=BLACK)
    d.add_label("station_data_up", "- Pump real time\n- Commands bk\n- Transactions",
                1.3, 1.7, 1.6, 0.9, font_size=7, color=BLACK)

    # ==================== CENTER ZONE (RabbitMQ, MongoDB, GAIA) ====================
    d.add_container("center_zone", 3.7, 3.1, 6.0, 2.9,
                    fill=LIGHT_CYAN_BG, border_color=CYAN, border_width=2)
    d.add_box("rabbitmq", 3.9, 3.3, 1.6, 1.1,
              [Line("\U0001f430 RabbitMQ", bold=True), "", "10.224.183.20",
               "gaia-", "dev.pttdigital.com"],
              fill=WHITE, border_color=GRAY, border_width=1,
              fixed_font_color=BLACK, align=PP_ALIGN.CENTER)
    d.add_label("mongodb_label", "\U0001f343 mongoDB", 6.3, 3.0, 1.2, 0.25,
                font_size=7, color=GREEN)
    d.add_box("mongodb", 5.7, 3.3, 2.2, 2.5,
              [Line("10.224.185.40:27017", bold=True),
               "LAVGA - DB Collection",
               Line("DATA_Lavga_Config", bullet=True),
               Line("DATA_Lavga_Dispenser", bullet=True),
               Line("DATA_Lavga_Tank", bullet=True),
               Line("Lavga_metric", bullet=True),
               "GAIA - DB Collection",
               Line("Master Station (COCO,", bullet=True),
               Line("Dealer)", indent=1)],
              fill=DARK_BLUE, border_color=DARK_BLUE,
              fixed_font_color=BLACK, align=PP_ALIGN.LEFT,
              shape=MSO_SHAPE.RECTANGLE)
    d.add_box("gaia_features", 8.1, 3.3, 1.5, 1.5,
              [Line("Features", bold=True),
               Line("Realtime (Dispenser,", bullet=True),
               Line("Transaction )", indent=1),
               Line("Station monitoring", bullet=True),
               Line("(Metric Logs)", indent=1),
               Line("Config log", bullet=True)],
              fill=WHITE, border_color=GRAY, border_width=1,
              fixed_font_color=BLACK, align=PP_ALIGN.LEFT,
              shape=MSO_SHAPE.RECTANGLE)
    d.add_label("gaia", "gaia", 8.5, 3.0, 0.8, 0.25, font_size=9, color=GREEN, bold=True)

    # ==================== DATA FLOW LABELS ====================
    d.add_label("flow_labels", "- Pump log\n- Transactions bk\n- tanks\n- hoses\n- Station",
                4.3, 2.0, 1.6, 1.1, font_size=7, color=BLACK)
    d.add_box("add_ticket", 7.3, 2.2, 1.0, 0.3, ["Add Ticket"],
              fill=RGBColor(0xE8, 0xFF, 0xE8), border_color=GREEN,
              border_width=1, fixed_font_color=BLACK, fixed_font_size=7)
    d.add_label("ai_inputs", "- Pump log\n- Transactions bk\n- tanks\n- hoses\n- Pump real time\n- Commands bk\n- Transactions",
                10.6, 1.6, 2.0, 1.9, font_size=7, color=BLACK)

    # ==================== BOTTOM SECTION ====================
    d.add_box("service_xx_left", 0.3, 4.95, 1.3, 0.4, [Line("Service XX", bold=True)],
              fill=ORANGE)
    d.add_box("service_tracking", 0.3, 5.75, 1.9, 0.4,
              [Line("Service Tracking", bold=True)], fill=MAGENTA)
    d.add_box("service_tracking_db", 0.3, 6.35, 1.9, 0.4,
              [Line("Service Tracking DB", bold=True)], fill=MAGENTA)
    d.add_box("service_xx_mid", 3.0, 5.75, 1.4, 0.4, [Line("Service XX", bold=True)],
              fill=ORANGE)
    d.add_box("ai_ps", 3.0, 6.3, 1.6, 0.7,
              [Line("AI (PS,P-H-G)", bold=True), "10.224.187.54"],
              fill=AI_RED, border_color=RED, border_width=1.5)
    d.add_label("docker_ai_ps", "\U0001f433 docker", 4.5, 6.3, 0.8, 0.25,
                font_size=6, color=DOCKER_BLUE)
    d.add_label("write_ticket", "Write new ticket", 4.6, 5.65, 1.5, 0.3,
                font_size=7, color=GREEN, bold=True)
    d.add_label("api_post_ticket", "API : Post new ticket", 2.0, 5.4, 1.8, 0.3,
                font_size=7, color=ORANGE, bold=True)
    d.add_box("database_ai", 7.5, 5.7, 2.2, 0.85,
              [Line("\U0001f5c4 Database AI", bold=True), "10.224.186.42"],
              fill=LIGHT_GRAY, border_color=GRAY, border_width=1.5,
              fixed_font_color=BLACK)
    d.add_label("mongodb_db_ai", "\U0001f343 mongoDB", 9.7, 5.6, 1.0, 0.25,
                font_size=6, color=GREEN)

    # ==================== TEAM LABELS ====================
    d.add_box("team_tracking", 11.3, 5.2, 1.6, 0.32, [Line("Service Tracking", bold=True)], fill=MAGENTA)
    d.add_box("team_ai", 11.3, 5.6, 1.6, 0.32, [Line("AI Team", bold=True)], fill=AI_RED)
    d.add_box("team_gaia", 11.3, 6.0, 1.6, 0.32, [Line("GAIA Team", bold=True)], fill=GREEN)
    d.add_box("team_lavender", 11.3, 6.4, 1.6, 0.32, [Line("Lavender Team", bold=True)], fill=ORANGE)

    # ==================== CONNECTIONS (Orthogonal with joints) ====================
    d.add_edge("station", "ticket_mgmt", color=BLACK,
               points=[(2.5, 2.7), (3.0, 2.7), (3.0, 1.4), (5.3, 1.4)])
    d.add_edge("api_label", "ticket_mgmt", color=ORANGE,
               points=[(2.5, 0.95), (5.3, 0.95), (5.3, 1.1)])
    d.add_edge("ticket_mgmt", "ai", color=BLACK,
               points=[(7.6, 1.4), (8.7, 1.4)])
    d.add_edge("station", "rabbitmq", color=BLACK,
               points=[(2.5, 3.85), (3.9, 3.85)])
    d.add_edge("rabbitmq", "mongodb", color=BLACK,
               points=[(5.5, 3.9), (5.7, 3.9)])
    d.add_edge("mongodb", "ticket_mgmt", color=BLACK,
               points=[(6.2, 3.3), (6.2, 2.0)])
    d.add_edge("service_tracking", "service_xx_mid", color=BLACK,
               points=[(2.2, 5.95), (3.0, 5.95)])
    d.add_edge("service_xx_mid", "database_ai", color=GREEN,
               points=[(4.4, 6.0), (6.0, 6.0), (6.0, 6.1), (7.5, 6.1)])
    d.add_edge("ai_ps", "database_ai", color=RED,
               points=[(4.6, 6.65), (6.0, 6.65), (6.0, 6.3), (7.5, 6.3)])
    d.add_edge("station", "service_xx_left", color=BLACK,
               points=[(2.0, 3.9), (2.0, 4.6), (0.95, 4.6), (0.95, 4.95)])
    d.add_edge("ai", "database_ai", color=BLACK,
               points=[(9.5, 1.85), (10.0, 1.85), (10.0, 5.4), (9.5, 5.4), (9.5, 5.7)])
    d.add_edge("database_ai", "team_gaia", color=GRAY,
               points=[(9.7, 6.1), (11.3, 6.1)])

    return d


if __name__ == "__main__":
    d = create_diagram()
    out = "output/PTT_Digital_Dev_Architecture_v2.pptx"
    d.save(out)
    print("Saved: %s" % out)
```

- [ ] **Step 3: Rebuild and verify parity**

Run: `.venv/bin/python create_architecture_v2.py`
Expected: prints `Saved: output/PTT_Digital_Dev_Architecture_v2.pptx` (strict validation passes — no `DiagramError`).

Run:
```bash
.venv/bin/python - <<'PY'
from pptx import Presentation
from collections import Counter
new = Presentation("output/PTT_Digital_Dev_Architecture_v2.pptx")
s = new.slides[0]
print(len(s.shapes), Counter(str(sh.shape_type) for sh in s.shapes))
PY
```
Expected: `48 Counter({'AUTO_SHAPE (1)': 20, 'TEXT_BOX (17)': 16, 'FREEFORM (5)': 12})` — identical to Step 1.

- [ ] **Step 4: Commit**

```bash
cd /Users/toktak/workspace/api-diagram
git add create_architecture_v2.py output/PTT_Digital_Dev_Architecture_v2.pptx
git commit -m "refactor: migrate v2 diagram onto archdiagram utility (48-shape parity)"
```

---

### Task 7: Delete v1

**Files:**
- Delete: `create_architecture_pptx.py`

- [ ] **Step 1: Delete and commit**

```bash
cd /Users/toktak/workspace/api-diagram
git rm create_architecture_pptx.py
git commit -m "chore: delete superseded v1 diagram script"
```

Expected: `create_architecture_pptx.py` gone from the repo; tests still pass (`all tests passed`).

---

### Task 8: Fraud deck — architecture slide (slide 1)

**Files:**
- Create: `create_athena_ai_fraud_deck.py` (slide 1 first)

Geometry (slide 13.33 × 7.5): three columns — Athena (green, x 0.4–3.6) | Core Infra (gray, container x 4.0–7.6) | AI Team (red, container x 7.9–12.9) — periphery containers across the bottom (y 5.6–7.0), footnote at y 7.15.

- [ ] **Step 1: Create `create_athena_ai_fraud_deck.py` with slide 1**:

```python
"""Athena POS <-> AI Team (Fraud) deck: architecture + async activity.

One .pptx, two slides, bare titles, team-color coded. Built on archdiagram.
"""
from archdiagram import (Diagram, Line, FONT_EN, WHITE, BLACK, GREEN, AI_RED,
                         GRAY, GREEN_TINT, RED_TINT, GRAY_TINT, SLIDE_BG)


def build_architecture_slide(d):
    d.add_label("title1", "Fraud Detection - System Architecture",
                0.4, 0.1, 12.5, 0.5, font_size=20, bold=True, color=BLACK)

    # Athena column
    d.add_box("athena_pos", 0.4, 1.2, 3.2, 1.5,
              [Line("Athena POS", bold=True), "2,300 stations", "POST /alert webhook"],
              fill=GREEN, border_color=GREEN)

    # Core Infra (neutral gray)
    d.add_container("core_infra", 4.0, 1.0, 3.6, 3.9, title="Core Infra",
                    fill=GRAY_TINT, border_color=GRAY)
    d.add_box("kong", 4.2, 1.4, 3.2, 0.8, ["Kong Gateway"], fill=GRAY, border_color=GRAY)
    d.add_box("redis", 4.2, 2.45, 3.2, 1.1,
              ["Redis", "velocity:* \u00b7 idem keys"], fill=GRAY, border_color=GRAY)
    d.add_box("queue", 4.2, 3.8, 3.2, 0.8, ["Queue"], fill=GRAY, border_color=GRAY)

    # AI Team (fraud)
    d.add_container("ai_team", 7.9, 1.0, 5.0, 3.9, title="AI Team (Fraud)",
                    fill=RED_TINT, border_color=AI_RED)
    d.add_container("fraud_api", 8.1, 1.35, 4.6, 1.6, title="Fraud API",
                    fill=WHITE, border_color=AI_RED)
    d.add_box("rule_engine", 8.3, 2.0, 2.0, 0.8, ["Rule Engine"],
              fill=AI_RED, border_color=AI_RED)
    d.add_box("anomaly_engine", 10.5, 2.0, 2.0, 0.8, ["Anomaly Engine"],
              fill=AI_RED, border_color=AI_RED)
    d.add_box("worker", 8.1, 3.2, 2.2, 1.4,
              ["Background Worker", "Rule + Anomaly"], fill=AI_RED, border_color=AI_RED)
    d.add_box("dispatcher", 10.5, 3.2, 2.2, 1.4, ["Webhook Dispatcher"],
              fill=AI_RED, border_color=AI_RED)

    # Grouped periphery
    d.add_container("external", 0.4, 5.6, 2.5, 1.4,
                    title="External Systems\nCRM \u00b7 Pricing \u00b7 HR \u00b7 IoT",
                    fill=WHITE, border_color=GRAY)
    d.add_container("ctx_ingest", 3.3, 5.6, 2.7, 1.4, title="Context Ingestion",
                    fill=WHITE, border_color=GRAY)
    d.add_container("noise", 6.4, 5.6, 2.8, 1.4,
                    title="Noise Reduction\n(Suppression)", fill=WHITE, border_color=GRAY)
    d.add_container("dashboard", 9.6, 5.6, 3.3, 1.4,
                    title="Dashboard /\nManagement API", fill=WHITE, border_color=GRAY)

    # Edges
    d.add_edge("athena_pos", "kong", label="POST /api/v1/check")
    d.add_edge("kong", "fraud_api", label="via Kong")
    d.add_edge("fraud_api", "redis", label="velocity:* \u00b7 idem keys", both_ends=True)
    d.add_edge("fraud_api", "queue",
               waypoints=[(8.1, 2.2), (7.6, 2.2), (7.6, 4.2), (7.4, 4.2)])
    d.add_edge("queue", "worker", waypoints=[(7.4, 4.2), (7.4, 3.9), (8.1, 3.9)])
    d.add_edge("worker", "dispatcher")
    d.add_edge("dispatcher", "athena_pos", label="POST /alert",
               waypoints=[(10.5, 4.35), (10.5, 5.25), (2.0, 5.25), (2.0, 2.7)])
    d.add_edge("external", "ctx_ingest", label="threshold overrides")
    d.add_edge("ctx_ingest", "noise", label="context")
    d.add_edge("dashboard", "noise", label="suppression rules")

    d.add_label("footnote1",
                "Sync mode (\u00a71.3) also exists: POST /check \u2192 200, <200ms   \u00b7   "
                "Webhook retry +30s, +2m, +5m, +10m \u2192 dead-letter",
                0.4, 7.15, 12.5, 0.3, font_size=7, color=BLACK)


if __name__ == "__main__":
    d = Diagram(background=SLIDE_BG)
    build_architecture_slide(d)
    out = "output/Athena_AI_Fraud_Deck.pptx"
    d.save(out)
    print("Saved: %s" % out)
```

- [ ] **Step 2: Build slide 1**

Run: `.venv/bin/python create_athena_ai_fraud_deck.py`
Expected: prints `Saved: output/Athena_AI_Fraud_Deck.pptx` — **no `DiagramError`**. If `DiagramError` names an edge, add/replace a `waypoints` detour for that edge and rerun (the error message lists the failing edge id and the violation).

- [ ] **Step 3: Commit**

```bash
cd /Users/toktak/workspace/api-diagram
git add create_athena_ai_fraud_deck.py output/Athena_AI_Fraud_Deck.pptx
git commit -m "feat: fraud deck slide 1 - system architecture (Athena/Core Infra/AI Team)"
```

---

### Task 9: Fraud deck — activity slide (slide 2)

**Files:**
- Modify: `create_athena_ai_fraud_deck.py` (add `build_activity_slide`; two-slide save)

- [ ] **Step 1: Add slide 2** — append `build_activity_slide` and update the `__main__` block:

```python
def build_activity_slide(d):
    d.add_label("title2", "Multi-Athena /check - Async Webhook Activity",
                0.4, 0.1, 12.5, 0.5, font_size=20, bold=True, color=BLACK)

    d.add_container("athena_lane", 0.4, 0.7, 12.5, 2.6, title="Athena Team",
                    fill=GREEN_TINT, border_color=GREEN)
    d.add_container("ai_lane", 0.4, 3.5, 12.5, 3.0, title="AI Team (Fraud)",
                    fill=RED_TINT, border_color=AI_RED)

    d.add_box("athena_check", 1.0, 1.2, 2.2, 1.1,
              ["Athena POS", "POST /api/v1/check"], fill=GREEN, border_color=GREEN)
    d.add_box("athena_webhook", 10.2, 1.2, 2.3, 1.1,
              ["Athena POS", "webhook receiver"], fill=GREEN, border_color=GREEN)
    d.add_box("fraud_api", 2.6, 4.0, 2.0, 1.2, ["Fraud API", "/api/v1/check"],
              fill=AI_RED, border_color=AI_RED)
    d.add_box("queue", 5.2, 4.0, 1.6, 1.2, ["Queue"], fill=AI_RED, border_color=AI_RED)
    d.add_box("worker", 7.2, 4.0, 2.2, 1.2,
              ["Background Worker", "Rule + Anomaly"], fill=AI_RED, border_color=AI_RED)
    d.add_box("dispatcher", 10.2, 4.0, 2.3, 1.2, ["Webhook Dispatcher"],
              fill=AI_RED, border_color=AI_RED)

    d.add_edge("athena_check", "fraud_api", label="POST /api/v1/check \u00b7 via Kong",
               waypoints=[(3.2, 1.75), (3.2, 4.0)])
    d.add_edge("fraud_api", "athena_check", label='200 {"status":"ok"}',
               waypoints=[(3.9, 4.0), (3.9, 1.4), (3.2, 1.4)])
    d.add_edge("fraud_api", "queue", label="push (async)")
    d.add_edge("queue", "worker")
    d.add_edge("worker", "dispatcher", label="fraud detected")
    d.add_edge("dispatcher", "athena_webhook", label="POST /alert (HMAC)",
               waypoints=[(10.8, 4.0), (10.8, 2.3)])
    d.add_edge("athena_webhook", "dispatcher", label="200 {received}",
               waypoints=[(11.8, 2.3), (11.8, 4.0)])

    d.add_label("footnote2",
                "Retry: +30s, +2m, +5m, +10m \u2192 dead-letter   \u00b7   "
                "HMAC-signed   \u00b7   webhook_id idempotency",
                0.4, 6.85, 12.5, 0.35, font_size=7, color=BLACK)


if __name__ == "__main__":
    d = Diagram(background=SLIDE_BG)
    build_architecture_slide(d)
    d.add_slide()
    build_activity_slide(d)
    out = "output/Athena_AI_Fraud_Deck.pptx"
    d.save(out)
    print("Saved: %s" % out)
```

- [ ] **Step 2: Build both slides**

Run: `.venv/bin/python create_athena_ai_fraud_deck.py`
Expected: prints `Saved: output/Athena_AI_Fraud_Deck.pptx` — no `DiagramError`. Then verify:

Run: `.venv/bin/python - <<'PY'
from pptx import Presentation
p = Presentation("output/Athena_AI_Fraud_Deck.pptx")
print("slides:", len(p.slides))
for i, s in enumerate(p.slides, start=1):
    print("slide", i, "shapes:", len(s.shapes))
PY`
Expected: `slides: 2`, `slide 1 shapes: 27`, `slide 2 shapes: 22` (counts include edge-label badges).

- [ ] **Step 3: Commit**

```bash
cd /Users/toktak/workspace/api-diagram
git add create_athena_ai_fraud_deck.py output/Athena_AI_Fraud_Deck.pptx
git commit -m "feat: fraud deck slide 2 - multi-Athena async activity (swimlanes)"
```

---

### Task 10: Final verification

- [ ] **Step 1: Run the full test suite**

Run: `.venv/bin/python test_archdiagram.py`
Expected: every `test_*` prints `PASS`, ends `all tests passed`, exit 0.

- [ ] **Step 2: Rebuild both decks cleanly**

Run:
```bash
.venv/bin/python create_architecture_v2.py
.venv/bin/python create_athena_ai_fraud_deck.py
```
Expected: both print `Saved: ...` with no traceback (validation is a build-time smoke test).

- [ ] **Step 3: Confirm file set and status**

Run:
```bash
ls -la output/
git status --short
```
Expected: `output/PTT_Digital_Dev_Architecture_v2.pptx` and `output/Athena_AI_Fraud_Deck.pptx` exist; `git status` clean (nothing uncommitted beyond `__pycache__/`, `.DS_Store`, `fonts/`, `reference/` — leave those untracked).

---

## Self-Review

**Spec coverage:**
- Part 1 data model (`Line`/`Box`/`Label`/`Container`/`Edge` incl. `points`, `both_ends`, `title`, `waypoints`) → Task 2.
- `Diagram` builder, `add_box/label/container/edge`, `save`, `stack_v/h`, `align` → Tasks 3, 5.
- Module defaults (12pt padding, 1.5pt connectors, Open Sans/Sarabun, 4.5 target) → Task 2.
- Auto-router: port resolution, straight → L → Z → around, waypoints/points override, strict no-route → Task 5.
- Validator: off-slide, box overlap, interior crossing (containers exempt), non-orthogonal joints, shared segments, tip-on-boundary, waypoint collision → Task 4.
- Migration (rewrite v2, delete v1, unchanged output path, parity) → Tasks 6, 7.
- Fraud deck: slide 1 three columns + grouped periphery + all spec edges/footnotes → Task 8; slide 2 swimlanes + 6-step async flow + footnote → Task 9.
- Testing: `test_archdiagram.py` plain asserts + build-time smoke → Tasks 2–5, 10.

**Placeholder scan:** none — every code step shows full code; expected outputs are concrete.

**Type consistency:** `Diagram.add_edge` auto-ids edges (`edge1`, `edge2`, …); `waypoints`/`points` are full absolute-inch polylines; `Container.title` supports `\n`; `Box.content` accepts `str` or `Line`; `Label.text` supports `\n`. Deck code uses `Line("X", bold=True)` for first-line bold, matching v2's `bold_first`.
