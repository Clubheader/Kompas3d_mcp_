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

    for act_name in ("set_stamp", "get_sheet_format", "set_sheet_format", "zoom_all", "clear_view", "delete_view", "set_view_angle", "unlink_view", "create_section_view", "view_bbox"):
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
    assert ext_draw2d._format_gost_str("Вал Ø20 45°") == "Вал @2~20 45@1~"
    assert ext_draw2d._format_gost_str("Вал Ø20", font="Arial") == "Вал Ø20"
    assert ext_draw2d._format_gost_str("α = 45°") == "α = 45°"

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
    assert "frameless" in server.mcp.instructions
    assert ".pdf" in server.mcp.instructions


def test_layout_style_and_sheet_format_helpers():
    assert ext_draw2d.SHEET_FORMATS["custom"] == 6
    assert ext_draw2d._resolve_layout_style("none") == 0
    assert ext_draw2d._resolve_layout_style("frameless") == 0
    assert ext_draw2d._resolve_layout_style("без рамки") == 0
    assert ext_draw2d._resolve_layout_style("Без оформления") == 0
    assert ext_draw2d._resolve_layout_style("gost_first") == 1
    assert ext_draw2d._resolve_layout_style("ГОСТ") == 1
    assert ext_draw2d._resolve_layout_style("gost_next") == 2
    assert ext_draw2d._resolve_layout_style("text_first") == 3
    assert ext_draw2d._resolve_layout_style(25) == 25
    assert ext_draw2d._resolve_layout_style("42") == 42
    assert ext_draw2d._resolve_layout_style(False) == 0
    assert ext_draw2d._resolve_layout_style(True) == 1
    with pytest.raises(ValueError):
        ext_draw2d._resolve_layout_style("unknown_layout")


def test_pdf_export_silent_handles_kompas_false_return(tmp_path):
    pdf_out = tmp_path / "sheet.pdf"

    class DummyApp:
        HideMessage = 0

    class DummyDoc:
        DocumentType = 1
        PathName = ""
        Changed = False

        def SaveAs(self, p):
            # Reproduce KOMPAS v23 behavior: writes valid %PDF- file yet returns False
            with open(p, "wb") as f:
                f.write(b"%PDF-1.6\n%test-content-0123456789\n%%EOF\n")
            return False

    app = DummyApp()
    ok = ext_draw2d.export_2d_silent(app, DummyDoc(), str(pdf_out))
    assert ok is True
    assert app.HideMessage == 0
    assert ext_draw2d._is_valid_pdf(str(pdf_out))

    # Non-PDF garbage must be rejected
    bad_pdf = tmp_path / "bad.pdf"
    bad_pdf.write_bytes(b"not a pdf at all here")
    assert not ext_draw2d._is_valid_pdf(str(bad_pdf))


def test_dim_validation_orientation_and_options(monkeypatch):
    # angle_dim accepts either x1..y2 or a1/a2
    a_pts = ext_draw2d.validate_draw_2d_args('{"type":"angle_dim","xc":0,"yc":0,"x1":10,"y1":0,"x2":0,"y2":10}')
    assert len(a_pts) == 1
    a_ang = ext_draw2d.validate_draw_2d_args('{"type":"angle_dim","xc":0,"yc":0,"a1":0,"a2":45}')
    assert len(a_ang) == 1
    with pytest.raises(ValueError):
        ext_draw2d.validate_draw_2d_args('{"type":"angle_dim","xc":0,"yc":0,"r":20}')

    # Smart default orientation + named aliases
    assert ext_draw2d._resolve_dim_orientation(None, 0, 0, 50, 0) == 1      # horizontal
    assert ext_draw2d._resolve_dim_orientation(None, 10, 0, 10, 40) == 2    # vertical
    assert ext_draw2d._resolve_dim_orientation(None, 0, 0, 30, 40) == 0     # parallel
    assert ext_draw2d._resolve_dim_orientation("horizontal", 0, 0, 30, 40) == 1
    assert ext_draw2d._resolve_dim_orientation("vertical", 0, 0, 30, 40) == 2
    assert ext_draw2d._resolve_dim_orientation("aligned", 0, 0, 30, 40) == 0
    with pytest.raises(ValueError):
        ext_draw2d._resolve_dim_orientation("diagonal", 0, 0, 10, 10)

    class StrBox:
        def __init__(self):
            self.Str = ""

    class DummyDim:
        def __init__(self):
            self.ShelfX = None
            self.ShelfY = None
            self.Prefix = StrBox()
            self.Suffix = StrBox()
            self.TextUnder = StrBox()
            self.HighDeviation = StrBox()
            self.LowDeviation = StrBox()
            self.DeviationOn = False
            self.Rectangle = False
            self.Brackets = False
            self.AutoNominalValue = True
            self.NominalValue = 100.0

    monkeypatch.setattr(ext_draw2d, "CastTo", lambda obj, iface: obj)
    d = DummyDim()
    ext_draw2d._apply_dim_options(d, {
        "prefix": "L=",
        "suffix": "*",
        "tol_upper": "+0,1",
        "tol_lower": "-0,2",
        "frame": True,
        "brackets": True,
        "shelf": [120, 45],
    })
    assert d.ShelfX == 120.0 and d.ShelfY == 45.0
    assert d.Prefix.Str == "L=" and d.Suffix.Str == "*"
    assert d.DeviationOn is True and d.HighDeviation.Str == "+0,1" and d.LowDeviation.Str == "-0,2"
    assert d.Rectangle is True and d.Brackets is True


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


# --- raster export panel of KOMPAS v23 (untitled ownerdraw window) ----------

def _fake_win32(monkeypatch, windows, posted, alive=True):
    """windows: list of dicts hwnd/title/cls/size/pid/visible."""
    import sys
    import types

    gui = types.SimpleNamespace()
    proc = types.SimpleNamespace()
    con = types.SimpleNamespace(WM_KEYDOWN=0x100, WM_KEYUP=0x101, WM_CLOSE=0x10,
                                VK_RETURN=0x0D, BM_CLICK=0xF5)
    by_hwnd = {w["hwnd"]: w for w in windows}

    gui.IsWindowVisible = lambda h: by_hwnd.get(h, {}).get("visible", True)
    gui.GetWindowText = lambda h: by_hwnd.get(h, {}).get("title", "")
    gui.GetClassName = lambda h: by_hwnd.get(h, {}).get("cls", "")
    gui.GetWindowRect = lambda h: (0, 0, by_hwnd[h]["size"][0], by_hwnd[h]["size"][1])
    proc.GetWindowThreadProcessId = lambda h: (0, by_hwnd.get(h, {}).get("pid", 0))

    def EnumWindows(cb, _):
        for w in windows:
            cb(w["hwnd"], None)
    gui.EnumWindows = EnumWindows
    gui.EnumChildWindows = lambda h, cb, _: None
    gui.IsWindow = lambda h: alive
    gui.PostMessage = lambda h, msg, wp, lp: posted.append((h, msg))

    monkeypatch.setitem(sys.modules, "win32gui", gui)
    monkeypatch.setitem(sys.modules, "win32process", proc)
    monkeypatch.setitem(sys.modules, "win32con", con)


def test_raster_dialog_candidates_pick_untitled_panel(monkeypatch):
    windows = [
        {"hwnd": 1, "title": "КОМПАС-3D v23", "cls": "HwndWrapper[DefaultDomain;;a]", "size": (1714, 1249), "pid": 7},
        {"hwnd": 2, "title": "RoamingWindow", "cls": "HwndWrapper[DefaultDomain;;b]", "size": (1714, 1249), "pid": 7},
        {"hwnd": 3, "title": "", "cls": "HwndWrapper[DefaultDomain;;c]", "size": (618, 406), "pid": 7},
        {"hwnd": 4, "title": "", "cls": "HwndWrapper[DefaultDomain;;d]", "size": (285, 100), "pid": 7},
        {"hwnd": 5, "title": "Настройка записи в формат PNG", "cls": "#32770", "size": (700, 500), "pid": 7},
        {"hwnd": 6, "title": "", "cls": "HwndWrapper[DefaultDomain;;e]", "size": (620, 400), "pid": 99},
    ]
    _fake_win32(monkeypatch, windows, [])
    hits = server._raster_dialog_candidates(7)
    # titled dialog first, then the untitled ownerdraw panel; nothing else
    assert hits == [5, 3]


def test_confirm_raster_dialog_presses_enter(monkeypatch):
    import threading
    windows = [{"hwnd": 3, "title": "", "cls": "HwndWrapper[DefaultDomain;;c]",
                "size": (618, 406), "pid": 7}]
    posted = []
    _fake_win32(monkeypatch, windows, posted, alive=False)
    monkeypatch.setattr(server, "_kompas_pid", lambda: 7)

    out = server._confirm_raster_dialog(threading.Event(), timeout=2.0)
    assert "confirmed via Enter" in out
    assert any(msg == 0x100 and h == 3 for h, msg in posted)


def test_confirm_raster_dialog_closes_stuck_panel(monkeypatch):
    import threading
    windows = [{"hwnd": 3, "title": "", "cls": "HwndWrapper[DefaultDomain;;c]",
                "size": (618, 406), "pid": 7}]
    posted = []
    _fake_win32(monkeypatch, windows, posted, alive=True)
    monkeypatch.setattr(server, "_kompas_pid", lambda: 7)
    monkeypatch.setattr(server, "RASTER_PANEL_CLOSE_AFTER", 0.0)

    out = server._confirm_raster_dialog(threading.Event(), timeout=3.0)
    assert "WM_CLOSE" in out
    assert any(msg == 0x10 for _, msg in posted)


def test_3d_raster_params_fill_fields():
    class DummyRP:
        def __init__(self):
            self.inited = False

        def Init(self):
            self.inited = True

    class DummyDoc3D:
        def RasterFormatParam(self):
            return DummyRP()

    rp = server._3d_raster_params(DummyDoc3D(), 3, 200, 2.5)
    assert rp.inited is True
    assert (rp.format, rp.colorBPP, rp.colorType) == (3, 24, 3)
    assert (rp.extResolution, rp.extScale) == (200, 2.5)
    assert rp.greyScale is False and rp.onlyThinLine is False
    assert rp.multiPageOutput is False and rp.rangeIndex == 0


def test_addition_format_code_mapping():
    assert server._addition_format_code(".STEP") == 3
    assert server._addition_format_code(".stp") == 3
    assert server._addition_format_code(".iges") == 4
    assert server._addition_format_code(".stl") == 6
    assert server._addition_format_code(".pdf") == 0


def test_save_as_addition_sets_format_and_step_ap():
    class RP:
        format = 0
        inited = False

        def Init(self):
            self.inited = True

    class Doc5:
        def __init__(self, ok=True):
            self.ok = ok
            self.calls = []

        def AdditionFormatParam(self):
            return RP()

        def SaveAsToAdditionFormat(self, path, rp):
            self.calls.append((path, rp.format, rp.inited))
            return self.ok

    d = Doc5()
    assert server._save_as_addition(d, "x.step", ".step") == "SaveAsToAdditionFormat(format=3)"
    assert d.calls[-1] == ("x.step", 3, True)

    d2 = Doc5()
    server._save_as_addition(d2, "x.step", ".step", step_ap=203)
    assert d2.calls[-1][1] == 203

    d3 = Doc5()
    assert server._save_as_addition(d3, "x.pdf", ".pdf") == ""
    assert d3.calls == []

    d4 = Doc5(ok=False)
    assert server._save_as_addition(d4, "x.stl", ".stl") == ""


def test_hole_end_face_defaults_and_override():
    from kompas_mcp.tools.part_ext import hole_end_face
    # КОМПАС по умолчанию даёт конус 118°, но мы задаём это ЯВНО
    assert hole_end_face({}) == (1, 118.0)
    assert hole_end_face({"end_face": "flat"}) == (0, 0.0)
    assert hole_end_face({"end_face": "плоское"}) == (0, 0.0)
    assert hole_end_face({"end_angle": 90}) == (1, 90.0)
    # end_angle перекрывает end_face
    assert hole_end_face({"end_face": "flat", "end_angle": 90}) == (1, 90.0)


def test_opened_doc_note_activates_and_warns():
    class Doc:
        def __init__(self, name, path):
            self.Name, self.PathName = name, path
            self.Active = False

    class App:
        def __init__(self, opened, active):
            self._opened, self._active = opened, active

        @property
        def ActiveDocument(self):
            return self._opened if self._opened.Active else self._active

    doc = Doc("part.m3d", r"D:\x\part.m3d")
    other = Doc("other.cdw", r"D:\x\other.cdw")
    # документ становится активным -> предупреждения нет
    assert server._opened_doc_note(App(doc, other), doc, doc.PathName) == ""
    assert doc.Active is True

    # активация не сработала -> явное предупреждение, а не тихий успех
    class Stubborn(Doc):
        @property
        def Active(self):
            return False

        @Active.setter
        def Active(self, v):
            pass

    stuck = Stubborn("part.m3d", r"D:\x\part.m3d")
    note = server._opened_doc_note(App(stuck, other), stuck, stuck.PathName)
    assert "ВНИМАНИЕ" in note


def test_describe_document_unsaved_is_not_phantom():
    """Несохранённый документ (name='' path='') — реальный, не фантом."""
    class Unsaved:
        Name = ""
        PathName = ""
        DocumentType = 4

    info = server.describe_document(Unsaved())
    assert info.get("unsaved") is True
    assert not info.get("fake")
    assert info["type"]  # тип известен

    # пустая запись коллекции — вот это фантом
    assert server.describe_document(None).get("fake") is True

    class Saved:
        Name = "plate40.m3d"
        PathName = r"D:\x\plate40.m3d"
        DocumentType = 4

    saved = server.describe_document(Saved())
    assert not saved.get("unsaved") and not saved.get("fake")


def test_circular_params_forces_full_circle_angle():
    from kompas_mcp.tools.part_ext import circular_params
    # full_circle=true + angle=90 раньше давало битую геометрию -> угол 360
    assert circular_params({"count": 4, "angle": 90, "full_circle": True}) == (4, 360.0, True)
    # без full_circle угол сохраняется как задан
    assert circular_params({"count": 4, "angle": 90}) == (4, 90.0, False)
    # angle=360 -> full_circle подразумевается
    assert circular_params({"count": 6, "angle": 360}) == (6, 360.0, True)
    assert circular_params({}) == (4, 360.0, True)


def test_gap_note_when_kompas_leaves_lmax_zero():
    from kompas_mcp.tools.assembly_ext import gap_note
    # замер: две пластины с зазором 30 мм -> Lmin=30, Lmax=0, Gap=0
    assert "lmin_mm" in gap_note(30.0, 0.0, 0.0)
    # касание/перекрытие (Lmin=0) или посчитанный максимум — пометка не нужна
    assert gap_note(0.0, 0.0, 0.0) == ""
    assert gap_note(30.0, 45.0, 0.0) == ""
    assert gap_note(30.0, 0.0, 2.5) == ""


def test_revolve_requires_axis_line():
    from kompas_mcp.tools.part_ext import revolve_needs_axis
    # без осевой линии КОМПАС строит пустую операцию -> отказываем заранее
    assert revolve_needs_axis([{"poly": [[5, 0], [10, 0], [10, 20], [5, 20]]}]) is True
    assert revolve_needs_axis({"plane": "xoy",
                               "profile": [{"poly": [[5, 0], [10, 0], [10, 20], [5, 20]]}]}) is True
    # с осью — строим
    assert revolve_needs_axis([{"poly": [[5, 0], [10, 0], [10, 20], [5, 20]]},
                               {"axis": [0, 0, 0, 20]}]) is False
    # готовый эскиз по имени не проверяем — ось может быть внутри
    assert revolve_needs_axis("Эскиз:1") is False
