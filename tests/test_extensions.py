# -*- coding: utf-8 -*-
"""Offline unit tests for extended KOMPAS-3D MCP tools."""
import json
import pytest

import api_index
import ext_assembly
import ext_draw2d
import ext_part
import ext_sheet_spec
import server


EXPECTED_NEW_TOOLS = {
    "kompas_part_tree",
    "kompas_topology",
    "kompas_manage_feature",
    "kompas_aux_geometry",
    "kompas_hole",
    "kompas_shell",
    "kompas_pattern",
    "kompas_advanced_op",
    "kompas_mate",
    "kompas_assembly_ops",
    "kompas_draw_2d",
    "kompas_drawing_manage",
    "kompas_sheet_metal",
    "kompas_specification",
}


def test_extensions_registered_and_batchable():
    for name in EXPECTED_NEW_TOOLS:
        assert name in server._REGISTERED_TOOLS, f"{name} missing from _REGISTERED_TOOLS"
        assert hasattr(server, name), f"{name} missing from server module"
        assert name in server.BATCHABLE, f"{name} missing from BATCHABLE"
        assert callable(server._unwrapped(name)), f"{name} not unwrapped cleanly"


def test_auto_detect_kompas_bin():
    assert api_index.KOMPAS_BIN, "KOMPAS_BIN should be resolved"


def test_validate_aux_args():
    k, p = ext_part.validate_aux_args("offset_plane", '{"plane":"xoy","offset":10}')
    assert k == "offset_plane" and p["offset"] == 10
    with pytest.raises(ValueError):
        ext_part.validate_aux_args("bad_kind", "{}")
    with pytest.raises(ValueError):
        ext_part.validate_aux_args("point", "[1,2,3]")


def test_validate_hole_args():
    pt, dia, dep, thr, ht, prm = ext_part.validate_hole_args(
        "[10, 20, 12]", 8.0, 10.0, False, "counterbore", '{"counterbore_d":14,"counterbore_depth":5}'
    )
    assert pt == [10.0, 20.0, 12.0] and dia == 8.0 and ht == "counterbore"
    with pytest.raises(ValueError):
        ext_part.validate_hole_args("[10,20]", 8.0, 10.0, False, "simple", "{}")
    with pytest.raises(ValueError):
        ext_part.validate_hole_args("[10,20,0]", -5.0, 10.0, False, "simple", "{}")
    with pytest.raises(ValueError):
        ext_part.validate_hole_args("[10,20,0]", 8.0, 0.0, False, "simple", "{}")
    with pytest.raises(ValueError):
        ext_part.validate_hole_args("[10,20,0]", 8.0, 10.0, False, "unknown_type", "{}")


def test_validate_pattern_and_advanced_args():
    k, targets, prm = ext_part.validate_pattern_args("circular", "#2", '{"axis":"z","count":6}')
    assert k == "circular" and targets == ["#2"] and prm["count"] == 6
    k2, targets2, _ = ext_part.validate_pattern_args("linear", '["Отверстие:1","Отверстие:2"]', "{}")
    assert k2 == "linear" and targets2 == ["Отверстие:1", "Отверстие:2"]
    with pytest.raises(ValueError):
        ext_part.validate_pattern_args("spiral", "#2", "{}")
    with pytest.raises(ValueError):
        ext_part.validate_pattern_args("linear", "", "{}")
    with pytest.raises(ValueError):
        ext_part.validate_pattern_args("linear", "[]", "{}")

    op, prm = ext_part.validate_advanced_op_args("sweep_boss", '{"profile":[],"path":[]}')
    assert op == "sweep_boss"
    with pytest.raises(ValueError):
        ext_part.validate_advanced_op_args("magic_op", "{}")
    with pytest.raises(ValueError):
        ext_part.validate_advanced_op_args("sweep_boss", '{"profile":[]}')
    with pytest.raises(ValueError):
        ext_part.validate_advanced_op_args("loft_boss", '{"sections":[1]}')
    with pytest.raises(ValueError):
        ext_part.validate_advanced_op_args("draft", '{"plane":"xoy"}')
    with pytest.raises(ValueError):
        ext_part.validate_advanced_op_args("boolean", '{"type":"xor"}')


def test_validate_mate_and_assembly_ops():
    act, prm = ext_assembly.validate_mate_args("create", '{"type":"concentric"}')
    assert act == "create"
    with pytest.raises(ValueError):
        ext_assembly.validate_mate_args("create", '{"type":"weld"}')
    with pytest.raises(ValueError):
        ext_assembly.validate_mate_args("nope", "{}")

    act, tgt, prm = ext_assembly.validate_assembly_ops_args("measure_gap", "", '{"part1":"#0","part2":"#1"}')
    assert act == "measure_gap"
    with pytest.raises(ValueError):
        ext_assembly.validate_assembly_ops_args("delete", "", "{}")


def test_validate_draw_2d_and_manage():
    items = ext_draw2d.validate_draw_2d_args(json.dumps([
        {"type": "line", "x1": 0, "y1": 0, "x2": 10, "y2": 10},
        {"type": "circle", "xc": 5, "yc": 5, "r": 3},
        {"type": "leader", "x0": 20, "y0": 20, "xt": 10, "yt": 10, "text": "1"},
        {"type": "hatch", "points": [[0, 0], [10, 0], [10, 10]]},
        {"type": "hatch", "circle": [5, 5, 3]},
        {"type": "spline", "points": [[0, 0], [5, 5], [10, 0]]},
    ]))
    assert len(items) == 6
    items2 = ext_draw2d.validate_draw_2d_args('{"type":"rectangle","x":0,"y":0,"w":20,"h":10}')
    assert len(items2) == 1
    with pytest.raises(ValueError):
        ext_draw2d.validate_draw_2d_args('[{"type":"bogus"}]')
    with pytest.raises(ValueError):
        ext_draw2d.validate_draw_2d_args('[{"type":"line","x1":0}]')
    with pytest.raises(ValueError):
        ext_draw2d.validate_draw_2d_args('[{"type":"hatch"}]')
    with pytest.raises(ValueError):
        ext_draw2d.validate_draw_2d_args('[{"type":"leader","x0":0,"y0":0}]')
    with pytest.raises(ValueError):
        ext_draw2d.validate_draw_2d_args('[]')

    for act_name in ("set_stamp", "get_sheet_format", "set_sheet_format", "zoom_all", "clear_view"):
        act, _ = ext_draw2d.validate_drawing_manage_args(act_name, '{}')
        assert act == act_name
    with pytest.raises(ValueError):
        ext_draw2d.validate_drawing_manage_args("bad_action", "{}")


def test_greek_font_detection_and_text_style(monkeypatch):
    assert ext_draw2d._has_greek("ω1 = 1500 об/мин")
    assert ext_draw2d._has_greek("ΔΦ")
    assert not ext_draw2d._has_greek("Вал Ø20 ±0.05")
    assert not ext_draw2d._has_greek("Motor M1")

    assert ext_draw2d._resolve_text_font("α + β") == "Times New Roman"
    assert ext_draw2d._resolve_text_font("α + β", font="Arial") == "Arial"
    assert ext_draw2d._resolve_text_font("α + β", font="   ") == "Times New Roman"
    assert ext_draw2d._resolve_text_font("ГОСТ 2.304") is None
    assert ext_draw2d._resolve_text_font("ГОСТ 2.304", font="Arial") == "Arial"

    class DummyItem:
        def __init__(self):
            self.Height = None
            self.FontName = None
            self.Italic = None
            self.Bold = None
            self.updated = False

        def Update(self):
            self.updated = True

    class DummyLine:
        def __init__(self, items):
            self._items = items
            self.Count = len(items)

        def TextItem(self, i):
            return self._items[i]

    class DummyText:
        def __init__(self, lines):
            self._lines = lines
            self.Count = len(lines)

        def TextLine(self, i):
            return self._lines[i]

    monkeypatch.setattr(ext_draw2d, "CastTo", lambda obj, iface: obj)

    # Plain ASCII with no overrides -> untouched (zero unnecessary updates)
    it0 = DummyItem()
    ext_draw2d._apply_text_style(DummyText([DummyLine([it0])]), "Plain 123")
    assert not it0.updated and it0.FontName is None

    # Greek auto-switches to Times New Roman + applies height/italic/bold
    it1 = DummyItem()
    ext_draw2d._apply_text_style(
        DummyText([DummyLine([it1])]), "ω = 2πn", height=4.5, italic=True, bold=True
    )
    assert it1.updated
    assert it1.FontName == "Times New Roman"
    assert it1.Height == 4.5
    assert it1.Italic is True
    assert it1.Bold is True


def test_collect_view_objects_filter(monkeypatch):
    class DummyObj:
        def __init__(self, ref, layer, obj_type=1):
            self.Reference = ref
            self.LayerNumber = layer
            self.DrawingObjectType = obj_type

    class DummyContainer:
        def __init__(self, objs):
            self._objs = objs

        def Objects(self, _type):
            return self._objs

    sys_obj = DummyObj(99, 0, obj_type=89)
    o1, o2, o3 = DummyObj(101, 0), DummyObj(102, 1), DummyObj(103, 0)
    cont = DummyContainer([sys_obj, o1, o2, o3])
    monkeypatch.setattr(ext_draw2d, "CastTo", lambda v, iface: cont)

    all_objs = ext_draw2d._collect_view_objects(object(), layer=-1)
    assert [o.Reference for o in all_objs] == [99, 101, 102, 103]

    user_objs = ext_draw2d._collect_view_objects(object(), layer=-1, exclude_system=True)
    assert [o.Reference for o in user_objs] == [101, 102, 103]

    layer0 = ext_draw2d._collect_view_objects(object(), layer=0, exclude_system=True)
    assert [o.Reference for o in layer0] == [101, 103]

    layer1 = ext_draw2d._collect_view_objects(object(), layer=1, exclude_system=True)
    assert [o.Reference for o in layer1] == [102]


def test_mcp_instructions_present():
    assert server.mcp.instructions and "kompas_export_raster" in server.mcp.instructions
    assert "clear_view" in server.mcp.instructions


def test_validate_sheet_metal_and_spec():
    act, prm = ext_sheet_spec.validate_sheet_metal_args("create_body", '{"thickness":2}')
    assert act == "create_body"
    with pytest.raises(ValueError):
        ext_sheet_spec.validate_sheet_metal_args("punch_it", "{}")

    act, prm = ext_sheet_spec.validate_spec_args("add_row", '{"section":20,"name":"Винт"}')
    assert act == "add_row"
    with pytest.raises(ValueError):
        ext_sheet_spec.validate_spec_args("drop_table", "{}")


def test_draw_profile_rect_and_arc():
    calls = []

    class DummyDoc2D:
        def ksLineSeg(self, *a):
            calls.append(("line", a))

        def ksArcByAngle(self, *a):
            calls.append(("arc", a))

    n = server._draw_profile(DummyDoc2D(), [{"rect": [0, 0, 10, 20]}, {"arc": [5, 5, 3, 0, 180]}])
    assert n == 2
    assert len([c for c in calls if c[0] == "line"]) == 4
    assert len([c for c in calls if c[0] == "arc"]) == 1
