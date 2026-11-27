# -*- coding: utf-8 -*-
"""Extended 2D Drawing & Fragment tools for KOMPAS-3D MCP server.

Brings the direct interactive 2D drafting capabilities highlighted in Habr 987312
plus full drawing management (views, associative standard views, layers,
title block / stamp, technical demand, rebuild, DXF/DWG/PDF export):
- kompas_draw_2d: batch or single interactive 2D primitives & dimensions
- kompas_drawing_manage: manage views, layers, objects, stamp, tech demand, exports
"""
import json
import os
import tempfile
from win32com.client import CastTo

import api_index


def export_2d_silent(app7, doc7, out_path: str, doc5=None) -> bool:
    """Export an open 2D drawing/fragment to .dxf/.dwg/.pdf without modal dialogs.
    For DXF prefers native API5 ksSaveToDXF (zero temp files, does not alter doc7.PathName).
    Falls back to IApplication.Converter(Libs\\ImpExp\\dwgdxfExp.rtw) with ShowParam=False."""
    out_path = os.path.abspath(out_path)
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    ext = os.path.splitext(out_path)[1].lower()
    prev_hide = getattr(app7, "HideMessage", 0)
    try:
        app7.HideMessage = 1  # ksHideMessageYes
    except Exception:
        pass
    tmp_src = None
    try:
        if ext == ".dxf" and doc5 is not None:
            try:
                if bool(doc5.ksSaveToDXF(out_path)) and os.path.isfile(out_path):
                    return True
            except Exception:
                pass
        if ext in (".dxf", ".dwg"):
            kompas_root = os.path.dirname(api_index.KOMPAS_BIN.rstrip("\\/"))
            rtw = os.path.join(kompas_root, "Libs", "ImpExp", "dwgdxfExp.rtw")
            if os.path.isfile(rtw):
                src_path = doc7.PathName
                if not src_path or not os.path.isfile(src_path):
                    fd, tmp_src = tempfile.mkstemp(suffix=".cdw" if doc7.DocumentType == 1 else ".frw")
                    os.close(fd)
                    doc7.SaveAs(tmp_src)
                    src_path = tmp_src
                elif getattr(doc7, "Changed", False):
                    doc7.Save()
                conv = app7.Converter(rtw)
                fmt_code = 1 if ext == ".dxf" else 2  # FORMAT_DXF=1, FORMAT_DWG=2
                flt_res = conv.GetFilter(fmt_code, True)
                cmd_id = flt_res[1] if isinstance(flt_res, (list, tuple)) and len(flt_res) > 1 else fmt_code
                ok = bool(conv.Convert(src_path, out_path, int(cmd_id), False))
                return ok and os.path.isfile(out_path)
        ok = bool(doc7.SaveAs(out_path))
        return ok and os.path.isfile(out_path)
    finally:
        if tmp_src and os.path.isfile(tmp_src):
            try:
                os.remove(tmp_src)
            except OSError:
                pass
        try:
            app7.HideMessage = prev_hide
        except Exception:
            pass

LINE_STYLES = {
    "main": 1,         # Основная
    "thin": 2,         # Тонкая
    "axis": 3,         # Осевая
    "dashed": 4,       # Штриховая
    "thick": 5,        # Утолщённая
    "dash_dot": 6,     # Штрихпунктирная утолщённая
    "wave": 7,         # Волнистая
}

DRAW_2D_KINDS = (
    "line", "circle", "arc", "arc_3pt", "rectangle", "rect",
    "polyline", "polygon", "ellipse", "spline", "point", "text",
    "leader", "hatch",
    "linear_dim", "diam_dim", "rad_dim", "angle_dim",
)

LEADER_ARROWS = {"none": 0, "dot": 1, "arrow": 2}
SHEET_FORMATS = {"a0": 0, "a1": 1, "a2": 2, "a3": 3, "a4": 4, "a5": 5}
SHEET_FORMAT_NAMES = {v: k.upper() for k, v in SHEET_FORMATS.items()}

DRAWING_MANAGE_ACTIONS = (
    "list_views", "create_view", "create_std_views", "edit_view", "set_active_view", "rebuild_views",
    "clear_view",
    "list_layers", "create_layer", "set_active_layer",
    "list_objects", "delete_object",
    "get_stamp", "set_stamp",
    "get_tech_demand", "set_tech_demand",
    "get_sheet_format", "set_sheet_format", "zoom_all",
    "export",
)


def _has_greek(text: str) -> bool:
    """True if text contains Greek Unicode characters (GOST type A lacks Greek glyphs)."""
    return any(("\u0370" <= ch <= "\u03ff") or ("\u1f00" <= ch <= "\u1fff") for ch in text)


def _resolve_text_font(text: str, font=None) -> str | None:
    """Return explicit font name if provided, else 'Times New Roman' when Greek glyphs appear."""
    if font is not None and str(font).strip():
        return str(font).strip()
    if _has_greek(text):
        return "Times New Roman"
    return None


def _apply_text_style(itxt, text_str: str, height=None, font=None, italic=None, bold=None) -> None:
    """Apply optional height/font/italic/bold to all TextItems of an IText object."""
    resolved_font = _resolve_text_font(text_str, font)
    if height is None and resolved_font is None and italic is None and bold is None:
        return
    try:
        for li in range(itxt.Count):
            ln = itxt.TextLine(li)
            for ii in range(ln.Count):
                item = ln.TextItem(ii)
                tf = CastTo(item, "ITextFont")
                if height is not None:
                    tf.Height = float(height)
                if resolved_font is not None:
                    tf.FontName = resolved_font
                if italic is not None:
                    tf.Italic = bool(italic)
                if bold is not None:
                    tf.Bold = bool(bold)
                item.Update()
    except Exception:
        pass


_SYSTEM_VIEW_OBJ_TYPES = frozenset({89})  # KOMPAS internal view CS/system marker


def _collect_view_objects(v, layer: int = -1, exclude_system: bool = False) -> list:
    """Collect 2D objects from a view's IDrawingContainer (includes lines, circles, texts, leaders, dims).
    Avoids per-object COM round-trips when layer < 0 and exclude_system is False."""
    try:
        dc = CastTo(v, "IDrawingContainer")
        raw = dc.Objects(0)
    except Exception:
        return []
    if raw is None:
        return []
    seq = list(raw) if isinstance(raw, (list, tuple)) else [raw]
    if layer < 0 and not exclude_system:
        return seq
    result = []
    for o in seq:
        if exclude_system:
            try:
                if int(getattr(o, "DrawingObjectType", 0)) in _SYSTEM_VIEW_OBJ_TYPES:
                    continue
            except Exception:
                pass
        if layer >= 0:
            try:
                if int(getattr(o, "LayerNumber", -1)) != layer:
                    continue
            except Exception:
                continue
        result.append(o)
    return result


def _style_id(val, default=1) -> int:
    if isinstance(val, int):
        return val
    if isinstance(val, str):
        s = val.strip().lower()
        if s.isdigit():
            return int(s)
        return LINE_STYLES.get(s, default)
    return default


_REQUIRED_2D_KEYS = {
    "line": ("x1", "y1", "x2", "y2"),
    "circle": ("xc", "yc", "r"),
    "arc": ("xc", "yc", "r", "a1", "a2"),
    "arc_3pt": ("x1", "y1", "x2", "y2", "x3", "y3"),
    "rectangle": ("x", "y", "w", "h"),
    "rect": ("x", "y", "w", "h"),
    "polyline": ("points",),
    "polygon": ("xc", "yc", "r"),
    "ellipse": ("xc", "yc", "a", "b"),
    "spline": ("points",),
    "point": ("x", "y"),
    "text": ("x", "y", "text"),
    "leader": ("x0", "y0", "xt", "yt", "text"),
    "hatch": (),
    "linear_dim": ("x1", "y1", "x2", "y2"),
    "diam_dim": ("xc", "yc", "r"),
    "rad_dim": ("xc", "yc", "r"),
    "angle_dim": ("xc", "yc", "x1", "y1", "x2", "y2"),
}


def validate_draw_2d_args(primitives: str):
    items = json.loads(primitives) if isinstance(primitives, str) else primitives
    if isinstance(items, dict):
        items = [items]
    if not isinstance(items, list) or not items:
        raise ValueError("primitives должен быть непустым JSON-списком примитивов.")
    for i, it in enumerate(items):
        if not isinstance(it, dict) or "type" not in it:
            raise ValueError(f"элемент {i}: нужен объект с ключом 'type' ({', '.join(DRAW_2D_KINDS)}).")
        t = str(it["type"]).strip().lower()
        if t not in DRAW_2D_KINDS:
            raise ValueError(f"элемент {i}: неизвестный type={t!r}. Допустимые: {', '.join(DRAW_2D_KINDS)}.")
        miss = [k for k in _REQUIRED_2D_KEYS[t] if k not in it]
        if miss:
            raise ValueError(f"элемент {i} ({t}): отсутствуют обязательные ключи: {', '.join(miss)}.")
        if t == "hatch" and "points" not in it and "circle" not in it:
            raise ValueError(f"элемент {i} (hatch): нужен ключ 'points' ([[x,y],...]) или 'circle' ([xc,yc,r]).")
    return items


def validate_drawing_manage_args(action: str, params_json: str):
    act = (action or "").strip().lower()
    if act not in DRAWING_MANAGE_ACTIONS:
        raise ValueError(f"action должен быть одним из: {', '.join(DRAWING_MANAGE_ACTIONS)}")
    prm = json.loads(params_json) if params_json else {}
    if not isinstance(prm, dict):
        raise ValueError("params должен быть JSON-объектом.")
    return act, prm


def _active_2d(kompas, app7):
    doc7 = app7.ActiveDocument
    if doc7 is None or doc7.DocumentType not in (1, 2):
        raise RuntimeError("Активный документ не является 2D-чертежом (.cdw) или фрагментом (.frw).")
    d2 = CastTo(doc7, "IKompasDocument2D")
    doc5 = kompas.ActiveDocument2D()
    return doc7, d2, doc5


def _get_view(d2, view_num: int):
    vlm = d2.ViewsAndLayersManager
    views = vlm.Views
    if view_num >= 0:
        v = views.ViewByNumber(int(view_num))
        if v is None:
            raise ValueError(f"Вид с номером {view_num} не найден.")
        v.Current = True
        v.Update()
        return CastTo(v, "IView")
    v = views.ActiveView
    if v is None and views.Count > 0:
        v = views.View(0)
    return CastTo(v, "IView")


def register(mcp, srv):
    """Register direct 2D drafting & drawing management tools."""

    @mcp.tool()
    def kompas_draw_2d(primitives: str = "", view: int = -1, layer: int = -1, document: str = "",
                       primitives_file: str = "", compact: bool = True, zoom_all: bool = False) -> str:
        """Прямое интерактивное 2D-черчение в активном чертеже (.cdw) или фрагменте (.frw).
        primitives: JSON-список (или один объект) примитивов (либо укажи primitives_file — путь к JSON-файлу):
          - {"type":"line", "x1":0,"y1":0,"x2":100,"y2":0, "style"?:"main"|"thin"|"axis"|"dashed"|1}
          - {"type":"circle", "xc":50,"yc":50,"r":20, "style"?:1}
          - {"type":"arc", "xc":50,"yc":50,"r":20,"a1":0,"a2":90,"dir"?:1,"style"?:1}
          - {"type":"arc_3pt", "x1":0,"y1":0,"x2":10,"y2":10,"x3":20,"y3":0,"style"?:1}
          - {"type":"rectangle", "x":0,"y":0,"w":100,"h":50,"angle"?:0,"style"?:1}
          - {"type":"polyline", "points":[[0,0],[50,0],[50,30]],"closed"?:true,"style"?:1}
          - {"type":"polygon", "xc":0,"yc":0,"r":25,"sides":6,"angle"?:0,"describe"?:false,"style"?:1}
          - {"type":"ellipse", "xc":0,"yc":0,"a":30,"b":15,"angle"?:0,"style"?:1}
          - {"type":"spline", "points":[[0,0],[20,15],[40,0]],"closed"?:false,"style"?:1}
          - {"type":"point", "x":10,"y":20,"style"?:0}
          - {"type":"text", "x":10,"y":10,"text":"Надпись","height"?:5.0,"angle"?:0,"font"?:"Times New Roman","italic"?:false,"bold"?:false}
            (при наличии греческих букв α, β, ω, Ω… шрифт автоматически переключается на Times New Roman, если font не задан)
          - {"type":"leader", "x0":120,"y0":90,"xt":100,"yt":70,"text":"1","under"?:"...","arrow"?:"arrow"|"dot"|"none","font"?:...,"italic"?:...}
          - {"type":"hatch", "points":[[0,0],[40,0],[40,20],[0,20]]|"circle":[50,50,15],"angle"?:45,"step"?:2.5,"style"?:0,"keep_boundary"?:false}
          - {"type":"linear_dim", "x1":0,"y1":0,"x2":100,"y2":0,"x3"?:50,"y3"?:-15,"orientation"?:0}
          - {"type":"diam_dim", "xc":50,"yc":50,"r":20,"angle"?:45}
          - {"type":"rad_dim", "xc":50,"yc":50,"r":20,"angle"?:45}
          - {"type":"angle_dim", "xc":0,"yc":0,"x1":20,"y1":0,"x2":0,"y2":20,"r"?:15}
        view: номер вида (-1 = текущий активный вид).
        layer: номер слоя (-1 = текущий активный слой).
        primitives_file: путь к JSON-файлу со списком примитивов (альтернатива длинному аргументу primitives).
        compact: при >20 элементах возвращать сводку вместо полного списка refs (экономия контекста).
        zoom_all: True — показать лист целиком после построения."""
        try:
            raw_prims = primitives
            if primitives_file and primitives_file.strip():
                fp = os.path.abspath(primitives_file.strip())
                if not os.path.isfile(fp):
                    return f"Failed: файл primitives_file не найден: {fp}"
                with open(fp, encoding="utf-8") as f:
                    raw_prims = f.read()
            items = validate_draw_2d_args(raw_prims)
        except Exception as e:
            return f"Failed: {e}"

        with srv.com_context():
            try:
                kompas, app7 = srv.get_typed_api()
                with srv._active_guard(app7):
                    err = srv._activate(app7, document)
                    if err:
                        return err
                    doc7, d2, doc5 = _active_2d(kompas, app7)
                    v = _get_view(d2, view)
                    if layer >= 0:
                        lyr = v.Layers.LayerByNumber(int(layer))
                        if lyr is None:
                            return f"Failed: слой {layer} не найден в виде {v.Number}."
                        lyr.Current = True
                        lyr.Update()

                    dc = CastTo(v, "IDrawingContainer")
                    sym = CastTo(v, "ISymbols2DContainer")
                    created = []

                    for idx, it in enumerate(items):
                        t = str(it["type"]).strip().lower()
                        st = _style_id(it.get("style", 1))

                        if t == "line":
                            ref = int(doc5.ksLineSeg(
                                float(it["x1"]), float(it["y1"]),
                                float(it["x2"]), float(it["y2"]), st,
                            ))
                            created.append({"i": idx, "type": t, "ref": ref, "ok": ref != 0})

                        elif t == "circle":
                            ref = int(doc5.ksCircle(
                                float(it["xc"]), float(it["yc"]), float(it["r"]), st,
                            ))
                            created.append({"i": idx, "type": t, "ref": ref, "ok": ref != 0})

                        elif t == "arc":
                            ref = int(doc5.ksArcByAngle(
                                float(it["xc"]), float(it["yc"]), float(it["r"]),
                                float(it["a1"]), float(it["a2"]), int(it.get("dir", 1)), st,
                            ))
                            created.append({"i": idx, "type": t, "ref": ref, "ok": ref != 0})

                        elif t == "arc_3pt":
                            ref = int(doc5.ksArcBy3Points(
                                float(it["x1"]), float(it["y1"]),
                                float(it["x2"]), float(it["y2"]),
                                float(it["x3"]), float(it["y3"]), st,
                            ))
                            created.append({"i": idx, "type": t, "ref": ref, "ok": ref != 0})

                        elif t in ("rectangle", "rect"):
                            obj = dc.Rectangles.Add()
                            obj.X = float(it["x"])
                            obj.Y = float(it["y"])
                            obj.Width = float(it["w"])
                            obj.Height = float(it["h"])
                            obj.Angle = float(it.get("angle", 0.0))
                            obj.Style = st
                            ok = bool(obj.Update())
                            created.append({"i": idx, "type": "rectangle", "ref": int(obj.Reference), "ok": ok})

                        elif t == "polyline":
                            pts = it.get("points") or []
                            if len(pts) < 2:
                                return f"Failed: polyline (элемент {idx}) требует >= 2 точек."
                            closed = bool(it.get("closed", False))
                            refs = []
                            for j in range(len(pts) - 1):
                                refs.append(int(doc5.ksLineSeg(
                                    float(pts[j][0]), float(pts[j][1]),
                                    float(pts[j + 1][0]), float(pts[j + 1][1]), st,
                                )))
                            if closed and pts[0] != pts[-1]:
                                refs.append(int(doc5.ksLineSeg(
                                    float(pts[-1][0]), float(pts[-1][1]),
                                    float(pts[0][0]), float(pts[0][1]), st,
                                )))
                            created.append({"i": idx, "type": t, "segments": len(refs), "refs": refs, "ok": all(r != 0 for r in refs)})

                        elif t == "polygon":
                            obj = dc.RegularPolygons.Add()
                            obj.Xc, obj.Yc = float(it["xc"]), float(it["yc"])
                            obj.Radius = float(it["r"])
                            obj.Count = int(it.get("sides", 6))
                            obj.Angle = float(it.get("angle", 0.0))
                            obj.Describe = bool(it.get("describe", False))
                            obj.Style = st
                            ok = bool(obj.Update())
                            created.append({"i": idx, "type": t, "ref": int(obj.Reference), "ok": ok})

                        elif t == "ellipse":
                            obj = dc.Ellipses.Add()
                            obj.Xc, obj.Yc = float(it["xc"]), float(it["yc"])
                            obj.SemiAxisA = float(it["a"])
                            obj.SemiAxisB = float(it["b"])
                            obj.Angle = float(it.get("angle", 0.0))
                            obj.Style = st
                            ok = bool(obj.Update())
                            created.append({"i": idx, "type": t, "ref": int(obj.Reference), "ok": ok})

                        elif t == "spline":
                            pts = [[float(p[0]), float(p[1])] for p in (it.get("points") or [])]
                            if len(pts) < 2:
                                return f"Failed: spline (элемент {idx}) требует >= 2 точек."
                            closed = bool(it.get("closed", False))
                            bz = CastTo(dc.Beziers.Add(), "IBezier")
                            bz.Closed = closed
                            bz.Style = st
                            n_p = len(pts)
                            for j in range(n_p):
                                x, y = pts[j]
                                if closed:
                                    px, py = pts[(j - 1) % n_p]
                                    nx, ny = pts[(j + 1) % n_p]
                                else:
                                    px, py = pts[j - 1] if j > 0 else pts[j]
                                    nx, ny = pts[j + 1] if j < n_p - 1 else pts[j]
                                tx, ty = (nx - px) / 6.0, (ny - py) / 6.0
                                bz.AddPoint(-1, x, y, x - tx, y - ty, x + tx, y + ty)
                            ok = bool(bz.Update())
                            created.append({"i": idx, "type": t, "ref": int(bz.Reference), "ok": ok})

                        elif t == "leader":
                            ldr = sym.Leaders.Add(20)  # ksDrLeader
                            br = CastTo(ldr, "IBranchs")
                            x0, y0 = float(it["x0"]), float(it["y0"])
                            xt, yt = float(it["xt"]), float(it["yt"])
                            br.X0, br.Y0 = x0, y0
                            br.AddBranchByPoint(0, xt, yt)
                            il = CastTo(ldr, "ILeader")
                            il.ShelfDirection = -1 if (x0 - xt) < -1e-9 else 1
                            t_on = str(it["text"])
                            il.TextOnShelf.Str = t_on
                            _apply_text_style(
                                il.TextOnShelf, t_on,
                                height=it.get("height"),
                                font=it.get("font"),
                                italic=it.get("italic"),
                                bold=it.get("bold"),
                            )
                            if it.get("under"):
                                t_un = str(it["under"])
                                il.TextUnderShelf.Str = t_un
                                _apply_text_style(
                                    il.TextUnderShelf, t_un,
                                    height=it.get("height"),
                                    font=it.get("font"),
                                    italic=it.get("italic"),
                                    bold=it.get("bold"),
                                )
                            arr_spec = it.get("arrow", "arrow")
                            CastTo(ldr, "IBaseLeader").ArrowType = (
                                LEADER_ARROWS.get(str(arr_spec).lower(), 2)
                                if isinstance(arr_spec, str) else int(arr_spec)
                            )
                            ok = bool(CastTo(ldr, "IDrawingObject").Update())
                            created.append({"i": idx, "type": t, "ref": int(ldr.Reference), "ok": ok})

                        elif t == "hatch":
                            keep_b = bool(it.get("keep_boundary", False))
                            if "circle" in it:
                                c = it["circle"]
                                bnd = dc.Circles.Add()
                                bnd.Xc, bnd.Yc, bnd.Radius = float(c[0]), float(c[1]), float(c[2])
                                bnd.Style = _style_id(it.get("boundary_style", 1))
                                bnd.Update()
                            else:
                                pts = [[float(p[0]), float(p[1])] for p in (it.get("points") or [])]
                                if len(pts) < 3:
                                    return f"Failed: hatch (элемент {idx}) требует >= 3 точек контура."
                                bnd = CastTo(dc.PolyLines2D.Add(), "IPolyLine2D")
                                bnd.Closed = True
                                bnd.Style = _style_id(it.get("boundary_style", 1))
                                for px, py in pts:
                                    bnd.AddPoint(-1, px, py)
                                bnd.Update()
                            h = dc.Hatches.Add()
                            hp = CastTo(h, "IHatchParam")
                            hp.Style = int(it.get("style", 0))
                            hp.HatchAngle = float(it.get("angle", 45.0))
                            hp.Step = float(it.get("step", 2.5))
                            bo = CastTo(h, "IBoundariesObject")
                            bo.AddBoundaries([bnd], not keep_b)
                            ok = bool(h.Update())
                            created.append({"i": idx, "type": t, "ref": int(h.Reference), "ok": ok})

                        elif t == "point":
                            ref = int(doc5.ksPoint(float(it["x"]), float(it["y"]), int(it.get("style", 0))))
                            created.append({"i": idx, "type": t, "ref": ref, "ok": ref != 0})

                        elif t == "text":
                            txt_obj = dc.DrawingTexts.Add()
                            txt_obj.X, txt_obj.Y = float(it["x"]), float(it["y"])
                            txt_obj.Angle = float(it.get("angle", 0.0))
                            itxt = CastTo(txt_obj, "IText")
                            txt_str = str(it.get("text", ""))
                            itxt.Str = txt_str
                            _apply_text_style(
                                itxt, txt_str,
                                height=it.get("height"),
                                font=it.get("font"),
                                italic=it.get("italic"),
                                bold=it.get("bold"),
                            )
                            ok = bool(txt_obj.Update())
                            created.append({"i": idx, "type": t, "ref": int(txt_obj.Reference), "ok": ok})

                        elif t == "linear_dim":
                            dim = sym.LineDimensions.Add()
                            dim.X1, dim.Y1 = float(it["x1"]), float(it["y1"])
                            dim.X2, dim.Y2 = float(it["x2"]), float(it["y2"])
                            dim.X3 = float(it.get("x3", 0.5 * (float(it["x1"]) + float(it["x2"]))))
                            dim.Y3 = float(it.get("y3", min(float(it["y1"]), float(it["y2"])) - 12.0))
                            if "orientation" in it:
                                dim.Orientation = int(it["orientation"])
                            ok = bool(dim.Update())
                            created.append({"i": idx, "type": t, "ref": int(dim.Reference), "ok": ok})

                        elif t == "diam_dim":
                            dim = sym.DiametralDimensions.Add()
                            dim.Xc, dim.Yc = float(it["xc"]), float(it["yc"])
                            dim.Radius = float(it["r"])
                            dim.Angle = float(it.get("angle", 45.0))
                            dim.DimensionType = bool(it.get("full", True))
                            ok = bool(dim.Update())
                            created.append({"i": idx, "type": t, "ref": int(dim.Reference), "ok": ok})

                        elif t == "rad_dim":
                            dim = sym.RadialDimensions.Add()
                            dim.Xc, dim.Yc = float(it["xc"]), float(it["yc"])
                            dim.Radius = float(it["r"])
                            dim.Angle = float(it.get("angle", 45.0))
                            ok = bool(dim.Update())
                            created.append({"i": idx, "type": t, "ref": int(dim.Reference), "ok": ok})

                        elif t == "angle_dim":
                            dim = CastTo(sym.AngleDimensions.Add(10), "IAngleDimension")  # ksDrADimension = 10
                            xc, yc = float(it["xc"]), float(it["yc"])
                            x1, y1 = float(it["x1"]), float(it["y1"])
                            x2, y2 = float(it["x2"]), float(it["y2"])
                            dim.Xc, dim.Yc = xc, yc
                            dim.X1, dim.Y1 = x1, y1
                            dim.X2, dim.Y2 = x2, y2
                            dim.Radius = float(it.get("r", 15.0))
                            dim.Direction = bool(it.get("direction", False))
                            ok = bool(dim.Update())
                            created.append({"i": idx, "type": t, "ref": int(dim.Reference), "ok": ok})

                    if zoom_all:
                        try:
                            doc5.ksZoomPrevNextOrAll(2)
                        except Exception:
                            pass

                    ok_count = sum(1 for c in created if c.get("ok"))
                    out_payload = {
                        "document": doc7.PathName or doc7.Name,
                        "view": int(v.Number),
                        "created_ok": ok_count,
                        "total": len(created),
                    }
                    if compact and len(created) > 20:
                        failed_items = [c for c in created if not c.get("ok")]
                        if failed_items:
                            out_payload["failed_items"] = failed_items[:20]
                        out_payload["compact"] = True
                    else:
                        out_payload["items"] = created
                    return json.dumps(out_payload, ensure_ascii=False)
            except Exception as e:
                return f"Failed: {srv.format_error(e)}"

    @mcp.tool()
    def kompas_drawing_manage(action: str, params: str = "{}", document: str = "") -> str:
        """Управление 2D-чертежом (.cdw) или фрагментом (.frw):
        - list_views:      список видов (номер, имя, тип, масштаб, X, Y, число объектов)
        - create_view:     {"name"?: "Вид 1", "x"?: 100, "y"?: 100, "scale"?: 1.0}
        - create_std_views: ассоциативные стандартные виды по 3D-модели:
                           {"model": "C:\\...\\part.m3d", "x"?: 100, "y"?: 180, "scale"?: 1.0, "dx"?: 40, "dy"?: 40, "projection"?: "#Спереди"}
        - edit_view:       {"view": 1, "scale"?: 0.5, "x"?: 120, "y"?: 150, "name"?: "..."}
        - set_active_view: {"view": 0}
        - rebuild_views:   перестроить ассоциативные виды чертежа после изменения 3D-модели
        - clear_view:      {"view"?: -1, "layer"?: -1} — быстро очистить все объекты вида (или одного слоя) за один вызов
        - list_layers:     {"view"?: -1} — список слоёв вида
        - create_layer:    {"view"?: -1, "number": 1, "name"?: "Размеры", "color"?: 0}
        - set_active_layer:{"view"?: -1, "number": 0}
        - list_objects:    {"view"?: -1, "limit"?: 100} — список объектов в виде (ref, type)
        - delete_object:   {"ref": 12345} — удалить 2D-объект по его Reference
        - get_stamp:       {"sheet"?: 0, "cells"?: [1,2,3,4,5,9,110,...]} — прочитать ячейки основной надписи
        - set_stamp:       {"sheet"?: 0, "cells": {"1": "Наименование", "2": "АБВГ.001", "3": "Сталь 45", "9": "ООО..."}}
        - get_tech_demand: прочитать технические требования чертежа
        - set_tech_demand: {"text": "1. Неуказанные предельные отклонения..."}
        - get_sheet_format:{"sheet"?: 0} — формат и ориентация листа чертежа
        - set_sheet_format:{"sheet"?: 0, "format": "A3"|"A4"|"A2"|"A1"|"A0"|3, "orientation"?: "landscape"|"portrait", "multiplicity"?: 1}
        - zoom_all:        показать лист целиком в окне КОМПАС
        - export:          {"path": "C:\\...\\out.dxf" | ".dwg" | ".pdf" | ".png" | ".jpg", "resolution"?: 200, "max_px"?: 1400}"""
        try:
            act, prm = validate_drawing_manage_args(action, params)
        except Exception as e:
            return f"Failed: {e}"

        with srv.com_context():
            try:
                kompas, app7 = srv.get_typed_api()
                with srv._active_guard(app7):
                    err = srv._activate(app7, document)
                    if err:
                        return err
                    doc7, d2, doc5 = _active_2d(kompas, app7)
                    vlm = d2.ViewsAndLayersManager
                    views = vlm.Views

                    if act == "list_views":
                        rows = []
                        for i in range(views.Count):
                            v = CastTo(views.View(i), "IView")
                            rows.append({
                                "number": int(v.Number),
                                "name": v.Name or "",
                                "view_type": int(v.ViewType),
                                "scale": round(float(v.Scale), 6),
                                "x": round(float(v.X), 3),
                                "y": round(float(v.Y), 3),
                                "current": bool(v.Current),
                                "objects": int(v.ObjectCount),
                            })
                        return json.dumps({"document": doc7.PathName or doc7.Name, "views": rows}, ensure_ascii=False)

                    if act == "create_view":
                        v = CastTo(views.Add(1), "IView")  # vt_Normal = 1
                        if "name" in prm:
                            v.Name = str(prm["name"])
                        if "x" in prm:
                            v.X = float(prm["x"])
                        if "y" in prm:
                            v.Y = float(prm["y"])
                        if "scale" in prm:
                            v.Scale = float(prm["scale"])
                        v.Current = True
                        ok = bool(v.Update())
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "number": int(v.Number),
                            "name": v.Name,
                            "scale": float(v.Scale),
                            "ok": ok,
                        }, ensure_ascii=False)

                    if act == "create_std_views":
                        raw_model = str(prm.get("model", "")).strip()
                        if not raw_model:
                            return "Failed: укажи model (путь к .m3d/.a3d) в params."
                        model_path = os.path.abspath(raw_model)
                        if not os.path.isfile(model_path):
                            return f"Failed: 3D-модель не найдена: {model_path}"
                        proj = str(prm.get("projection", "#Спереди"))
                        # ProjectionsTypes: list of standard view codes (1=main, 2=top, 4=left, 8=right, etc.)
                        ptypes = prm.get("projections", [1, 2, 4])
                        if isinstance(ptypes, int):
                            ptypes = [ptypes]
                        x = float(prm.get("x", 120.0))
                        y = float(prm.get("y", 180.0))
                        scale = float(prm.get("scale", 1.0))
                        dx = float(prm.get("dx", 40.0))
                        dy = float(prm.get("dy", 40.0))
                        cnt0 = views.Count
                        prev_hide = getattr(app7, "HideMessage", 0)
                        try:
                            app7.HideMessage = 1
                            views.AddStandartViews(model_path, proj, ptypes, x, y, scale, dx, dy)
                        finally:
                            try:
                                app7.HideMessage = prev_hide
                            except Exception:
                                pass
                        d21 = CastTo(doc7, "IKompasDocument2D1")
                        d21.RebuildDocument()
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "model": model_path,
                            "views_count": [cnt0, views.Count],
                        }, ensure_ascii=False)

                    if act == "edit_view":
                        v = _get_view(d2, int(prm.get("view", -1)))
                        if "scale" in prm:
                            v.Scale = float(prm["scale"])
                        if "x" in prm:
                            v.X = float(prm["x"])
                        if "y" in prm:
                            v.Y = float(prm["y"])
                        if "name" in prm:
                            v.Name = str(prm["name"])
                        ok = bool(v.Update())
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "number": int(v.Number),
                            "name": v.Name,
                            "scale": float(v.Scale),
                            "x": float(v.X),
                            "y": float(v.Y),
                            "ok": ok,
                        }, ensure_ascii=False)

                    if act == "set_active_view":
                        v = _get_view(d2, int(prm["view"]))
                        return json.dumps({"document": doc7.PathName or doc7.Name, "active_view": int(v.Number)}, ensure_ascii=False)

                    if act == "rebuild_views":
                        d21 = CastTo(doc7, "IKompasDocument2D1")
                        d21.RebuildDocument()
                        return json.dumps({"document": doc7.PathName or doc7.Name, "rebuilt": True}, ensure_ascii=False)

                    if act == "clear_view":
                        v = _get_view(d2, int(prm.get("view", -1)))
                        layer_flt = int(prm.get("layer", -1))
                        # Fast path (~7 ms for 600+ objects): when clearing whole view and no
                        # other view holds user geometry, use single-call API5 ksSelectGroup + ksDeleteObj(0).
                        other_has_objs = False
                        if layer_flt < 0 and views.Count > 1:
                            for i in range(views.Count):
                                ov = CastTo(views.View(i), "IView")
                                if int(ov.Number) != int(v.Number) and int(ov.ObjectCount) > 1:
                                    other_has_objs = True
                                    break
                        if layer_flt < 0 and not other_has_objs:
                            before_cnt = max(0, int(v.ObjectCount) - 1)
                            if before_cnt > 0:
                                doc5.ksClearGroup(0, False)
                                doc5.ksSelectGroup(0, 3, -1e6, -1e6, 1e6, 1e6)
                                doc5.ksDeleteObj(0)
                                doc5.ksClearGroup(0, False)
                            after_cnt = max(0, int(v.ObjectCount) - 1)
                            return json.dumps({
                                "document": doc7.PathName or doc7.Name,
                                "view": int(v.Number),
                                "layer": layer_flt,
                                "before": before_cnt,
                                "after": after_cnt,
                                "deleted": max(0, before_cnt - after_cnt),
                                "fast_path": True,
                                "ok": after_cnt == 0,
                            }, ensure_ascii=False)

                        # Scoped path (specific layer or multi-view drawing with geometry in other views)
                        objs = _collect_view_objects(v, layer=layer_flt, exclude_system=True)
                        before_cnt = len(objs)
                        if objs:
                            d21 = CastTo(doc7, "IKompasDocument2D1")
                            sel = d21.SelectionManager
                            try:
                                sel.UnselectAll()
                                sel.Select(objs[0] if len(objs) == 1 else objs)
                                doc5.ksDeleteObj(0)
                            finally:
                                try:
                                    sel.UnselectAll()
                                except Exception:
                                    pass
                        after_cnt = len(_collect_view_objects(v, layer=layer_flt, exclude_system=True))
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "view": int(v.Number),
                            "layer": layer_flt,
                            "before": before_cnt,
                            "after": after_cnt,
                            "deleted": max(0, before_cnt - after_cnt),
                            "fast_path": False,
                            "ok": after_cnt == 0,
                        }, ensure_ascii=False)

                    if act == "list_layers":
                        v = _get_view(d2, int(prm.get("view", -1)))
                        lyrs = v.Layers
                        rows = []
                        for i in range(lyrs.Count):
                            l = CastTo(lyrs.Layer(i), "ILayer")
                            rows.append({
                                "number": int(l.LayerNumber),
                                "name": l.Name or "",
                                "current": bool(l.Current),
                                "visible": bool(l.Visible),
                                "objects": int(l.ObjectCount),
                            })
                        return json.dumps({"document": doc7.PathName or doc7.Name, "view": int(v.Number), "layers": rows}, ensure_ascii=False)

                    if act == "create_layer":
                        v = _get_view(d2, int(prm.get("view", -1)))
                        l = CastTo(v.Layers.Add(), "ILayer")
                        if "number" in prm:
                            l.LayerNumber = int(prm["number"])
                        if "name" in prm:
                            l.Name = str(prm["name"])
                        if "color" in prm:
                            l.Color = int(prm["color"])
                        ok = bool(l.Update())
                        return json.dumps({"document": doc7.PathName or doc7.Name, "number": int(l.LayerNumber), "name": l.Name, "ok": ok}, ensure_ascii=False)

                    if act == "set_active_layer":
                        v = _get_view(d2, int(prm.get("view", -1)))
                        l = v.Layers.LayerByNumber(int(prm["number"]))
                        if l is None:
                            return f"Failed: слой {prm['number']} не найден."
                        l.Current = True
                        l.Update()
                        return json.dumps({"document": doc7.PathName or doc7.Name, "active_layer": int(l.LayerNumber)}, ensure_ascii=False)

                    if act == "list_objects":
                        v = _get_view(d2, int(prm.get("view", -1)))
                        limit = int(prm.get("limit", 100))
                        layer_flt = int(prm.get("layer", -1))
                        objs = _collect_view_objects(v, layer=layer_flt)
                        rows = []
                        for o in objs[:limit]:
                            try:
                                rows.append({
                                    "ref": int(o.Reference),
                                    "type": int(getattr(o, "DrawingObjectType", getattr(o, "Type", 0))),
                                    "layer": int(getattr(o, "LayerNumber", 0)),
                                })
                            except Exception:
                                continue
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "view": int(v.Number),
                            "total": len(objs),
                            "objects": rows,
                        }, ensure_ascii=False)

                    if act == "delete_object":
                        ref = int(prm["ref"])
                        ok = bool(doc5.ksDeleteObj(ref))
                        return json.dumps({"document": doc7.PathName or doc7.Name, "ref": ref, "deleted": ok}, ensure_ascii=False)

                    if act in ("get_stamp", "set_stamp"):
                        if doc7.DocumentType != 1:
                            return "Failed: основная надпись (штамп) есть только в чертеже (.cdw)."
                        sheet_idx = int(prm.get("sheet", 0))
                        ls = d2.LayoutSheets.Item(sheet_idx)
                        stamp = CastTo(ls.Stamp, "IStamp")
                        if act == "get_stamp":
                            cell_ids = prm.get("cells") or [1, 2, 3, 4, 5, 6, 7, 8, 9, 110, 111, 112, 114, 115]
                            vals = {}
                            for cid in cell_ids:
                                try:
                                    t = stamp.Text(int(cid))
                                    s = (t.Str or "").strip() if t is not None else ""
                                    if s:
                                        vals[str(cid)] = s
                                except Exception:
                                    pass
                            return json.dumps({"document": doc7.PathName or doc7.Name, "sheet": sheet_idx, "cells": vals}, ensure_ascii=False)
                        else:
                            cells = prm.get("cells") or {}
                            if not isinstance(cells, dict) or not cells:
                                return "Failed: set_stamp требует cells={'1': '...', '2': '...'}."
                            written = {}
                            for cid, text in cells.items():
                                t = stamp.Text(int(cid))
                                t.Str = str(text)
                                written[str(cid)] = str(text)
                            stamp.Update()
                            # Read back to verify (IStamp.Update() bool is unreliable in KOMPAS)
                            readback = {}
                            for cid in written:
                                try:
                                    readback[cid] = (stamp.Text(int(cid)).Str or "").strip()
                                except Exception:
                                    pass
                            mismatched = {
                                k: {"wanted": v.strip(), "actual": readback.get(k, "")}
                                for k, v in written.items()
                                if readback.get(k, "") != v.strip()
                            }
                            out_stamp = {
                                "document": doc7.PathName or doc7.Name,
                                "sheet": sheet_idx,
                                "ok": not mismatched,
                                "cells": readback,
                            }
                            if mismatched:
                                out_stamp["mismatched"] = mismatched
                                out_stamp["hint"] = "Некоторые ячейки (напр. 1/2/3) могли быть перезаписаны синхронизацией с ассоциативной 3D-моделью."
                            return json.dumps(out_stamp, ensure_ascii=False)

                    if act in ("get_tech_demand", "set_tech_demand"):
                        if doc7.DocumentType != 1:
                            return "Failed: технические требования есть только в чертеже (.cdw)."
                        dd = CastTo(doc7, "IDrawingDocument")
                        td = CastTo(dd.TechnicalDemand, "ITechnicalDemand")
                        if act == "get_tech_demand":
                            return json.dumps({
                                "document": doc7.PathName or doc7.Name,
                                "is_created": bool(td.IsCreated),
                                "text": td.Text.Str or "",
                            }, ensure_ascii=False)
                        else:
                            txt = str(prm.get("text", ""))
                            td.Text.Str = txt
                            ok = bool(td.Update())
                            return json.dumps({
                                "document": doc7.PathName or doc7.Name,
                                "updated": ok,
                                "is_created": bool(td.IsCreated),
                                "text": td.Text.Str or "",
                            }, ensure_ascii=False)

                    if act in ("get_sheet_format", "set_sheet_format"):
                        if doc7.DocumentType != 1:
                            return "Failed: формат листа доступен только в чертеже (.cdw)."
                        sheet_idx = int(prm.get("sheet", 0))
                        ls = d2.LayoutSheets.Item(sheet_idx)
                        fmt = ls.Format
                        if act == "get_sheet_format":
                            return json.dumps({
                                "document": doc7.PathName or doc7.Name,
                                "sheet": sheet_idx,
                                "format": SHEET_FORMAT_NAMES.get(int(fmt.Format), str(fmt.Format)),
                                "format_code": int(fmt.Format),
                                "orientation": "portrait" if bool(fmt.VerticalOrientation) else "landscape",
                                "multiplicity": int(getattr(fmt, "FormatMultiplicity", 1)),
                            }, ensure_ascii=False)
                        if "format" in prm:
                            f_val = prm["format"]
                            if isinstance(f_val, str):
                                f_code = SHEET_FORMATS.get(f_val.strip().lower())
                                if f_code is None:
                                    return f"Failed: неизвестный формат {f_val!r} (используй A0..A5)."
                            else:
                                f_code = int(f_val)
                            fmt.Format = f_code
                        if "orientation" in prm:
                            ori = str(prm["orientation"]).strip().lower()
                            if ori in ("portrait", "vertical", "v", "вертикальная"):
                                fmt.VerticalOrientation = True
                            elif ori in ("landscape", "horizontal", "h", "горизонтальная"):
                                fmt.VerticalOrientation = False
                            else:
                                return f"Failed: orientation должна быть landscape | portrait, получено {ori!r}."
                        if "multiplicity" in prm:
                            fmt.FormatMultiplicity = int(prm["multiplicity"])
                        ls.Update()
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "sheet": sheet_idx,
                            "format": SHEET_FORMAT_NAMES.get(int(fmt.Format), str(fmt.Format)),
                            "format_code": int(fmt.Format),
                            "orientation": "portrait" if bool(fmt.VerticalOrientation) else "landscape",
                            "multiplicity": int(getattr(fmt, "FormatMultiplicity", 1)),
                            "ok": True,
                        }, ensure_ascii=False)

                    if act == "zoom_all":
                        doc5.ksZoomPrevNextOrAll(2)
                        return json.dumps({"document": doc7.PathName or doc7.Name, "zoomed": True}, ensure_ascii=False)

                    if act == "export":
                        raw_path = str(prm.get("path", "")).strip()
                        if not raw_path:
                            return "Failed: укажи path для экспорта (.dxf / .dwg / .pdf / .png / .jpg)."
                        out_path = os.path.abspath(raw_path)
                        ext = os.path.splitext(out_path)[1].lower()
                        if ext in (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff"):
                            res_str = srv._unwrapped("kompas_export_raster")(
                                path=out_path,
                                fit=bool(prm.get("fit", True)),
                                resolution=int(prm.get("resolution", 200)),
                                max_px=int(prm.get("max_px", 1400)),
                                page=int(prm.get("page", 0)),
                                document=document,
                            )
                            ok_r = not res_str.startswith("Failed") and os.path.isfile(out_path)
                            return json.dumps({
                                "document": doc7.PathName or doc7.Name,
                                "path": out_path,
                                "exists": os.path.isfile(out_path),
                                "size_bytes": os.path.getsize(out_path) if os.path.isfile(out_path) else 0,
                                "ok": ok_r,
                                "detail": res_str,
                            }, ensure_ascii=False)
                        if ext in (".dxf", ".dwg", ".pdf"):
                            ok = export_2d_silent(app7, doc7, out_path, doc5=doc5)
                            return json.dumps({
                                "document": doc7.PathName or doc7.Name,
                                "path": out_path,
                                "exists": os.path.isfile(out_path),
                                "size_bytes": os.path.getsize(out_path) if os.path.isfile(out_path) else 0,
                                "ok": ok,
                            }, ensure_ascii=False)
                        return f"Failed: неподдерживаемое расширение {ext!r} (используй .dxf, .dwg, .pdf, .png или .jpg)."
            except Exception as e:
                return f"Failed: {srv.format_error(e)}"

    return ["kompas_draw_2d", "kompas_drawing_manage"]
