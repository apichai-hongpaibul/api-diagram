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
    def _page_element(page, eid):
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
            out.append((x, round(y, 4)))
            y += h + gap
        return out

    def stack_h(self, y, start_x, widths, gap=0.2):
        """Return [(left, y), ...] stacking boxes of the given widths at row y."""
        out = []
        x = start_x
        for w in widths:
            out.append((round(x, 4), y))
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
            src = self._page_element(page, edge.from_id)
            dst = self._page_element(page, edge.to_id)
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
        src = self._page_element(page, edge.from_id)
        dst = self._page_element(page, edge.to_id)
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
