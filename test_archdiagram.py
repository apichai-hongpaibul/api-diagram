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
    spPr = root.find(".//p:spPr[a:custGeom]", ns)
    off = spPr.find("a:xfrm/a:off", ns)
    path_el = spPr.find("a:custGeom/a:pathLst/a:path", ns)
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
    d.add_edge("a", "b", points=[(2.0, 1.5), (3.0, 1.5), (3.0, 2.5), (4.0, 2.5), (4.0, 1.5)])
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


def test_edges_resolve_within_own_slide():
    d = Diagram()
    d.add_box("a", 1, 1, 1, 1, ["A"])
    d.add_box("b", 10, 1, 1, 1, ["B"])
    d.add_edge("a", "b")
    d.add_slide()
    d.add_box("a", 5, 5, 1, 1, ["A2"])
    d.add_box("b", 6, 5, 1, 1, ["B2"])
    d.add_edge("a", "b")
    assert d.validate() == [], d.validate()


def test_stack_align_helpers():
    d = Diagram()
    assert d.stack_v(1.0, 1.0, [1, 1, 1], gap=0.2) == [(1.0, 1.0), (1.0, 2.2), (1.0, 3.4)]
    assert d.stack_h(2.0, 0.5, [1, 1], gap=0.1) == [(0.5, 2.0), (1.6, 2.0)]
    d.add_box("x", 0, 0, 1, 1, ["X"])
    d.add_box("y", 2, 2, 1, 1, ["Y"])
    d.align(["x", "y"], top=3.0)
    assert d.element("x").top == 3.0
    assert d.element("y").top == 3.0


if __name__ == "__main__":
    for name, fn in sorted(globals().items()):
        if name.startswith("test_") and callable(fn):
            fn()
            print("PASS %s" % name)
    print("all tests passed")
