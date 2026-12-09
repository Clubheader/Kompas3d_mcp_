# -*- coding: utf-8 -*-
"""Extended 2D Drawing & Fragment tools for KOMPAS-3D MCP server.

Brings the direct interactive 2D drafting capabilities highlighted in Habr 987312
plus full drawing management (views, associative standard views, layers,
title block / stamp, technical demand, rebuild, DXF/DWG/PDF export):
- kompas_draw_2d: batch or single interactive 2D primitives & dimensions
- kompas_drawing_manage: manage views, layers, objects, stamp, tech demand, exports
"""
import json
import math
import os
import tempfile
from win32com.client import CastTo

import api_index


def _is_valid_pdf(path: str) -> bool:
    if not os.path.isfile(path) or os.path.getsize(path) < 16:
        return False
    try:
        with open(path, "rb") as f:
            return f.read(5) == b"%PDF-"
    except OSError:
        return False


def export_2d_silent(app7, doc7, out_path: str, doc5=None) -> bool:
    """Export an open 2D drawing/fragment to .dxf/.dwg/.pdf without modal dialogs.
    For DXF prefers native API5 ksSaveToDXF (zero temp files, does not alter doc7.PathName).
    For PDF uses doc7.SaveAs under HideMessage=1 and validates the written %PDF- header
    (KOMPAS v23 SaveAs returns False for .pdf even when export succeeds).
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
        if ext == ".pdf":
            if os.path.isfile(out_path):
                try:
                    os.remove(out_path)
                except OSError:
                    pass
            doc7.SaveAs(out_path)
            return _is_valid_pdf(out_path)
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
    "line", "circle", "center_mark", "arc", "arc_3pt", "rectangle", "rect",
    "polyline", "polygon", "ellipse", "spline", "point", "text",
    "leader", "hatch",
    "linear_dim", "diam_dim", "rad_dim", "angle_dim",
)

LEADER_ARROWS = {"none": 0, "dot": 1, "arrow": 2}
SHEET_FORMATS = {"a0": 0, "a1": 1, "a2": 2, "a3": 3, "a4": 4, "a5": 5, "custom": 6}
SHEET_FORMAT_NAMES = {0: "A0", 1: "A1", 2: "A2", 3: "A3", 4: "A4", 5: "A5", 6: "custom"}

LAYOUT_STYLES = {
    "none": 0,
    "frameless": 0,
    "blank": 0,
    "empty": 0,
    "без_рамки": 0,
    "без рамки": 0,
    "без_оформления": 0,
    "без оформления": 0,
    "gost_first": 1,
    "gost": 1,
    "eskd": 1,
    "eskd_first": 1,
    "гост": 1,
    "гост_1": 1,
    "первый_лист": 1,
    "gost_next": 2,
    "eskd_next": 2,
    "гост_посл": 2,
    "последующий_лист": 2,
    "text_first": 3,
    "текст_1": 3,
    "text_next": 4,
    "текст_посл": 4,
}
LAYOUT_STYLE_NAMES = {
    0: "none",
    1: "gost_first",
    2: "gost_next",
    3: "text_first",
    4: "text_next",
}

DIM_ORIENTATIONS = {
    "parallel": 0, "aligned": 0, "p": 0,
    "horizontal": 1, "horiz": 1, "h": 1,
    "vertical": 2, "vert": 2, "v": 2,
}


def _resolve_layout_style(val) -> int:
    """Resolve sheet layout style preset name or integer style ID."""
    if isinstance(val, bool):
        return 0 if not val else 1
    if isinstance(val, (int, float)):
        return int(val)
    if isinstance(val, str):
        s = val.strip().lower()
        if s.isdigit():
            return int(s)
        if s in LAYOUT_STYLES:
            return LAYOUT_STYLES[s]
    raise ValueError(
        f"неизвестный layout_style={val!r}. Используй none|frameless|'без рамки'|gost_first|gost_next|text_first|text_next или целое число."
    )


def _resolve_layout_library(val: str) -> str:
    """Resolve .lyt library path (accepts bare name like 'SPDS_GR.LYT' -> <KOMPAS_ROOT>\\Sys\\...)."""
    s = (val or "").strip()
    if not s:
        return ""
    if os.path.isabs(s) or os.path.isfile(s):
        return os.path.abspath(s)
    kompas_root = os.path.dirname(api_index.KOMPAS_BIN.rstrip("\\/"))
    cand = os.path.join(kompas_root, "Sys", s)
    if os.path.isfile(cand):
        return cand
    return s


def _default_graphic_lyt() -> str:
    kompas_root = os.path.dirname(api_index.KOMPAS_BIN.rstrip("\\/"))
    return os.path.join(kompas_root, "Sys", "GRAPHIC.LYT")


def _resolve_dim_orientation(val, x1: float, y1: float, x2: float, y2: float) -> int:
    """Resolve linear dimension orientation: 0=parallel/aligned, 1=horizontal, 2=vertical."""
    if val is None:
        dx, dy = abs(x2 - x1), abs(y2 - y1)
        if dx < 1e-6 and dy >= 1e-6:
            return 2  # vertical
        if dy < 1e-6 and dx >= 1e-6:
            return 1  # horizontal
        return 0      # parallel/aligned
    if isinstance(val, (int, float)):
        return int(val)
    s = str(val).strip().lower()
    if s.isdigit():
        return int(s)
    if s in DIM_ORIENTATIONS:
        return DIM_ORIENTATIONS[s]
    raise ValueError(f"неизвестная orientation={val!r} (используй parallel|horizontal|vertical или 0|1|2).")


def _apply_dim_options(dim, it: dict) -> None:
    """Apply optional prefix/suffix/tolerances/text/frame/brackets/shelf to any KOMPAS 2D dimension."""
    if "shelf" in it and it["shelf"] is not None:
        sh = it["shelf"]
        if isinstance(sh, (list, tuple)) and len(sh) >= 2:
            try:
                dim.ShelfX = float(sh[0])
                dim.ShelfY = float(sh[1])
            except Exception:
                pass
    has_text_opts = any(
        k in it for k in ("prefix", "suffix", "text", "tol_upper", "tol_lower", "high_dev", "low_dev", "frame", "brackets", "under")
    )
    if not has_text_opts:
        return
    try:
        dt = CastTo(dim, "IDimensionText")
        if "prefix" in it and it["prefix"] is not None:
            dt.Prefix.Str = _format_gost_str(str(it["prefix"]))
        if "suffix" in it and it["suffix"] is not None:
            dt.Suffix.Str = _format_gost_str(str(it["suffix"]))
        if "under" in it and it["under"] is not None:
            try:
                dt.TextUnder.Str = _format_gost_str(str(it["under"]))
            except Exception:
                pass
        if "text" in it and it["text"] is not None:
            dt.AutoNominalValue = False
            try:
                dt.NominalValue = float(it["text"])
            except (TypeError, ValueError):
                dt.Prefix.Str = str(it["text"])
                dt.NominalValue = 0.0
        hi = it.get("tol_upper", it.get("high_dev"))
        lo = it.get("tol_lower", it.get("low_dev"))
        if hi is not None or lo is not None:
            dt.DeviationOn = True
            if hi is not None:
                dt.HighDeviation.Str = str(hi)
            if lo is not None:
                dt.LowDeviation.Str = str(lo)
        if "frame" in it:
            dt.Rectangle = bool(it["frame"])
        if "brackets" in it:
            dt.Brackets = bool(it["brackets"])
    except Exception:
        pass


def _read_dim_nominal(dim):
    try:
        return round(float(CastTo(dim, "IDimensionText").NominalValue), 4)
    except Exception:
        return None

DRAWING_MANAGE_ACTIONS = (
    "list_views", "create_view", "create_std_views", "edit_view", "set_active_view", "rebuild_views",
    "delete_view", "set_view_angle", "unlink_view", "create_section_view", "view_bbox",
    "clear_view", "audit_2d",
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


def _format_gost_str(text: str, font=None) -> str:
    """Convert Unicode symbols misrendered by KOMPAS GOST type A (Ø/⌀ -> 'Ш') into
    KOMPAS native special-symbol tokens (@2~ for Ø, @1~ for °) when using default GOST font."""
    s = str(text)
    if _resolve_text_font(s, font) is None:
        s = s.replace("Ø", "@2~").replace("⌀", "@2~").replace("°", "@1~")
    return s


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
    "center_mark": ("xc", "yc", "r"),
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
    "angle_dim": ("xc", "yc"),
}


def _validate_hatch_contour(spec, label: str) -> None:
    """Проверяет формат одного контура штриховки (внешнего или выреза из ``holes``)."""
    if isinstance(spec, dict):
        if "circle" in spec:
            c = spec["circle"]
            if not isinstance(c, (list, tuple)) or len(c) != 3 or float(c[2]) <= 0:
                raise ValueError(f"{label}: circle должен быть [xc, yc, r] с r > 0.")
            return
        if "rect" in spec:
            rc = spec["rect"]
            if not isinstance(rc, (list, tuple)) or len(rc) != 4 or abs(float(rc[2])) <= 0 or abs(float(rc[3])) <= 0:
                raise ValueError(f"{label}: rect должен быть [x, y, w, h] с ненулевыми w и h.")
            return
        if "points" in spec:
            pts = spec["points"]
            if not isinstance(pts, list) or len(pts) < 3:
                raise ValueError(f"{label}: points должен содержать >= 3 точек [[x,y],...].")
            return
        raise ValueError(f"{label}: нужен ключ 'points' ([[x,y],...]), 'rect' ([x,y,w,h]) или 'circle' ([xc,yc,r]).")
    if isinstance(spec, list) and len(spec) >= 3 and isinstance(spec[0], (list, tuple)):
        return
    raise ValueError(f"{label}: ожидался список точек [[x,y],...] либо объект {{'rect'|'circle'|'points': ...}}.")


def _build_hatch_boundary(dc, spec, bnd_style: int):
    """Создаёт 2D-границу штриховки (окружность или замкнутую полилинию) по описанию контура."""
    if isinstance(spec, dict) and "circle" in spec:
        c = spec["circle"]
        bnd = dc.Circles.Add()
        bnd.Xc, bnd.Yc, bnd.Radius = float(c[0]), float(c[1]), float(c[2])
        bnd.Style = bnd_style
        bnd.Update()
        return bnd
    if isinstance(spec, dict) and "rect" in spec:
        rx, ry, rw, rh = [float(v) for v in spec["rect"]]
        pts = [[rx, ry], [rx + rw, ry], [rx + rw, ry + rh], [rx, ry + rh]]
    elif isinstance(spec, dict) and "points" in spec:
        pts = [[float(p[0]), float(p[1])] for p in spec["points"]]
    else:
        pts = [[float(p[0]), float(p[1])] for p in spec]
    bnd = CastTo(dc.PolyLines2D.Add(), "IPolyLine2D")
    bnd.Closed = True
    bnd.Style = bnd_style
    for px, py in pts:
        bnd.AddPoint(-1, px, py)
    bnd.Update()
    return bnd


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
        if t == "hatch":
            _validate_hatch_contour(it, f"элемент {i} (hatch)")
            if "holes" in it and it["holes"] is not None:
                if not isinstance(it["holes"], list):
                    raise ValueError(f"элемент {i} (hatch): 'holes' должен быть списком внутренних контуров.")
                for hi, hole in enumerate(it["holes"]):
                    _validate_hatch_contour(hole, f"элемент {i} (hatch.holes[{hi}])")
        if t == "angle_dim":
            has_pts = all(k in it for k in ("x1", "y1", "x2", "y2"))
            has_angs = all(k in it for k in ("a1", "a2"))
            if not (has_pts or has_angs):
                raise ValueError(f"элемент {i} (angle_dim): нужны либо x1,y1,x2,y2, либо углы a1,a2.")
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
          - {"type":"circle", "xc":50,"yc":50,"r":20, "style"?:1, "center"?:false, "center_ext"?:3.0}
            (center=true сразу строит центровые линии ГОСТ 2.303 стиля 3)
          - {"type":"center_mark", "xc":50,"yc":50,"r":20, "ext"?:3.0} — отдельный центровой крест стиля 3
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
          - {"type":"hatch", "points":[[0,0],[40,0],[40,20],[0,20]]|"rect":[0,0,40,20]|"circle":[50,50,15],
             "holes"?:[{"rect":[10,0,8,20]},{"circle":[30,10,4]}], "angle"?:45,"step"?:2.5,"style"?:0,"keep_boundary"?:false}
            (holes — внутренние вырезы под болты/отверстия/пружины, чтобы штриховка их обходила по ЕСКД)
          - {"type":"linear_dim", "x1":0,"y1":0,"x2":100,"y2":0,"x3"?:50,"y3"?:-15,"orientation"?:"parallel"|"horizontal"|"vertical"|0|1|2,"prefix"?:...,"suffix"?:...,"tol_upper"?:...,"tol_lower"?:...,"frame"?:false,"brackets"?:false,"shelf"?:[sx,sy]}
          - {"type":"diam_dim", "xc":50,"yc":50,"r":20,"angle"?:45,"full"?:true,"prefix"?:...,"suffix"?:...,"tol_upper"?:...,"tol_lower"?:...}
          - {"type":"rad_dim", "xc":50,"yc":50,"r":20,"angle"?:45,"from_center"?:true,"shelf"?:[sx,sy],"prefix"?:...,"suffix"?:...}
          - {"type":"angle_dim", "xc":0,"yc":0,"x1":20,"y1":0,"x2":0,"y2":20,"r"?:15,"dim_type"?:0,"direction"?:false} (или вместо x1..y2 — "a1":0,"a2":90)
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
                    # Ленивый кэш COM-коллекций вида: экономит повторные COM-вызовы свойства на каждом примитиве
                    _cols = {}
                    def _dc_col(attr_name: str):
                        c = _cols.get(attr_name)
                        if c is None:
                            c = getattr(dc, attr_name)
                            _cols[attr_name] = c
                        return c
                    def _sym_col(attr_name: str):
                        key = "sym_" + attr_name
                        c = _cols.get(key)
                        if c is None:
                            c = getattr(sym, attr_name)
                            _cols[key] = c
                        return c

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
                            xc, yc, r = float(it["xc"]), float(it["yc"]), float(it["r"])
                            ref = int(doc5.ksCircle(xc, yc, r, st))
                            rec = {"i": idx, "type": t, "ref": ref, "ok": ref != 0}
                            # Опция center=True: сразу строим центровой крест стиля 3 по ГОСТ 2.303
                            if it.get("center"):
                                ext = float(it.get("center_ext", max(2.5, min(6.0, r * 0.18))))
                                r_h = int(doc5.ksLineSeg(xc - r - ext, yc, xc + r + ext, yc, 3))
                                r_v = int(doc5.ksLineSeg(xc, yc - r - ext, xc, yc + r + ext, 3))
                                rec["center_refs"] = [r_h, r_v]
                            created.append(rec)

                        elif t == "center_mark":
                            xc, yc, r = float(it["xc"]), float(it["yc"]), float(it["r"])
                            ext = float(it.get("ext", max(2.5, min(6.0, r * 0.18))))
                            r_h = int(doc5.ksLineSeg(xc - r - ext, yc, xc + r + ext, yc, 3))
                            r_v = int(doc5.ksLineSeg(xc, yc - r - ext, xc, yc + r + ext, 3))
                            created.append({"i": idx, "type": t, "refs": [r_h, r_v], "ok": r_h != 0 and r_v != 0})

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
                            obj = _dc_col("Rectangles").Add()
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
                            obj = _dc_col("RegularPolygons").Add()
                            obj.Xc, obj.Yc = float(it["xc"]), float(it["yc"])
                            obj.Radius = float(it["r"])
                            obj.Count = int(it.get("sides", 6))
                            obj.Angle = float(it.get("angle", 0.0))
                            obj.Describe = bool(it.get("describe", False))
                            obj.Style = st
                            ok = bool(obj.Update())
                            created.append({"i": idx, "type": t, "ref": int(obj.Reference), "ok": ok})

                        elif t == "ellipse":
                            obj = _dc_col("Ellipses").Add()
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
                            bz = CastTo(_dc_col("Beziers").Add(), "IBezier")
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
                            ldr = _sym_col("Leaders").Add(20)  # ksDrLeader
                            br = CastTo(ldr, "IBranchs")
                            x0, y0 = float(it["x0"]), float(it["y0"])
                            xt, yt = float(it["xt"]), float(it["yt"])
                            br.X0, br.Y0 = x0, y0
                            br.AddBranchByPoint(0, xt, yt)
                            il = CastTo(ldr, "ILeader")
                            il.ShelfDirection = -1 if (x0 - xt) < -1e-9 else 1
                            t_on = str(it["text"])
                            il.TextOnShelf.Str = _format_gost_str(t_on, it.get("font"))
                            _apply_text_style(
                                il.TextOnShelf, t_on,
                                height=it.get("height"),
                                font=it.get("font"),
                                italic=it.get("italic"),
                                bold=it.get("bold"),
                            )
                            if it.get("under"):
                                t_un = str(it["under"])
                                il.TextUnderShelf.Str = _format_gost_str(t_un, it.get("font"))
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
                            bnd_st = _style_id(it.get("boundary_style", 1))
                            bnds = [_build_hatch_boundary(dc, it, bnd_st)]
                            # Внутренние вырезы (острова): болты, отверстия, пружины, каналы
                            holes = it.get("holes") or []
                            for hole in holes:
                                bnds.append(_build_hatch_boundary(dc, hole, bnd_st))
                            h = dc.Hatches.Add()
                            hp = CastTo(h, "IHatchParam")
                            hp.Style = int(it.get("style", 0))
                            hp.HatchAngle = float(it.get("angle", 45.0))
                            hp.Step = float(it.get("step", 2.5))
                            bo = CastTo(h, "IBoundariesObject")
                            bo.AddBoundaries(bnds, not keep_b)
                            ok = bool(h.Update())
                            created.append({
                                "i": idx, "type": t, "ref": int(h.Reference),
                                "holes": len(holes), "ok": ok,
                            })

                        elif t == "point":
                            ref = int(doc5.ksPoint(float(it["x"]), float(it["y"]), int(it.get("style", 0))))
                            created.append({"i": idx, "type": t, "ref": ref, "ok": ref != 0})

                        elif t == "text":
                            txt_obj = _dc_col("DrawingTexts").Add()
                            txt_obj.X, txt_obj.Y = float(it["x"]), float(it["y"])
                            txt_obj.Angle = float(it.get("angle", 0.0))
                            itxt = CastTo(txt_obj, "IText")
                            txt_str = str(it.get("text", ""))
                            itxt.Str = _format_gost_str(txt_str, it.get("font"))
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
                            x1, y1 = float(it["x1"]), float(it["y1"])
                            x2, y2 = float(it["x2"]), float(it["y2"])
                            ori = _resolve_dim_orientation(it.get("orientation"), x1, y1, x2, y2)
                            dim.X1, dim.Y1 = x1, y1
                            dim.X2, dim.Y2 = x2, y2
                            dim.Orientation = ori
                            if "x3" in it:
                                dim.X3 = float(it["x3"])
                            else:
                                dim.X3 = (max(x1, x2) + 12.0) if ori == 2 else 0.5 * (x1 + x2)
                            if "y3" in it:
                                dim.Y3 = float(it["y3"])
                            else:
                                dim.Y3 = 0.5 * (y1 + y2) if ori == 2 else (min(y1, y2) - 12.0)
                            _apply_dim_options(dim, it)
                            ok = bool(dim.Update())
                            created.append({
                                "i": idx, "type": t, "ref": int(dim.Reference),
                                "ok": ok, "nominal": _read_dim_nominal(dim),
                            })

                        elif t == "diam_dim":
                            dim = sym.DiametralDimensions.Add()
                            dim.Xc, dim.Yc = float(it["xc"]), float(it["yc"])
                            dim.Radius = float(it["r"])
                            dim.Angle = float(it.get("angle", 45.0))
                            # KOMPAS API7: DimensionType False = full (two arrows), True = broken/half (one arrow)
                            dim.DimensionType = not bool(it.get("full", True))
                            _apply_dim_options(dim, it)
                            ok = bool(dim.Update())
                            created.append({
                                "i": idx, "type": t, "ref": int(dim.Reference),
                                "ok": ok, "nominal": _read_dim_nominal(dim),
                            })

                        elif t == "rad_dim":
                            dim = sym.RadialDimensions.Add()
                            dim.Xc, dim.Yc = float(it["xc"]), float(it["yc"])
                            dim.Radius = float(it["r"])
                            dim.Angle = float(it.get("angle", 45.0))
                            dim.DimensionType = bool(it.get("from_center", True))
                            _apply_dim_options(dim, it)
                            ok = bool(dim.Update())
                            created.append({
                                "i": idx, "type": t, "ref": int(dim.Reference),
                                "ok": ok, "nominal": _read_dim_nominal(dim),
                            })

                        elif t == "angle_dim":
                            dim = CastTo(sym.AngleDimensions.Add(10), "IAngleDimension")  # ksDrADimension = 10
                            xc, yc = float(it["xc"]), float(it["yc"])
                            r_dim = float(it.get("r", 15.0))
                            if all(k in it for k in ("x1", "y1", "x2", "y2")):
                                x1, y1 = float(it["x1"]), float(it["y1"])
                                x2, y2 = float(it["x2"]), float(it["y2"])
                                a1 = math.degrees(math.atan2(y1 - yc, x1 - xc)) % 360.0
                                a2 = math.degrees(math.atan2(y2 - yc, x2 - xc)) % 360.0
                            else:
                                a1 = float(it["a1"]) % 360.0
                                a2 = float(it["a2"]) % 360.0
                                x1 = xc + r_dim * math.cos(math.radians(a1))
                                y1 = yc + r_dim * math.sin(math.radians(a1))
                                x2 = xc + r_dim * math.cos(math.radians(a2))
                                y2 = yc + r_dim * math.sin(math.radians(a2))
                            # Must set DimensionType before angles/points in KOMPAS v23
                            dim.DimensionType = int(it.get("dim_type", 0))
                            dim.Xc, dim.Yc = xc, yc
                            dim.X1, dim.Y1 = x1, y1
                            dim.X2, dim.Y2 = x2, y2
                            dim.Angle1 = a1
                            dim.Angle2 = a2
                            dim.Radius = r_dim
                            dim.Direction = bool(it.get("direction", False))
                            if "x3" in it and "y3" in it:
                                dim.X3, dim.Y3 = float(it["x3"]), float(it["y3"])
                            _apply_dim_options(dim, it)
                            ok = bool(dim.Update())
                            created.append({
                                "i": idx, "type": t, "ref": int(dim.Reference),
                                "ok": ok, "nominal": _read_dim_nominal(dim),
                            })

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
        - delete_view:     {"view": 2} — удалить вид через IView.Delete() (системный вид 0 — нельзя)
        - set_view_angle:  {"view": 2, "angle": 90} — поворот вида; для ассоциативного вида угол
                           задаётся моделью, инструмент честно сообщит, если не сохранилось
        - unlink_view:     {"view": 3} — ksDestroyObjects: снять связь вида с 3D-моделью
                           (вид остаётся, становится произвольным — НЕ удаление)
        - create_section_view: {"view": 3, "x1":100,"y1":150,"x2":100,"y2":210,"label":"А","x":140,"y":80,"scale":0.5}
                           — ассоциативный разрез по линии разреза (v23 создаёт вид, но часто пустой:
                           возвращает failed с числом объектов, а не тихий ok)
        - view_bbox:       {"view"?: 1} — габарит содержимого вида в координатах листа (GetObjectsGabarit):
                           x1,y1,x2,y2 + ширина/высота + inside_frame и выход за рамку (по умолчанию 20..415 / 5..292,
                           переопределяется frame_x1/frame_y1/frame_x2/frame_y2). Без view — габарит всех видов, кроме системного.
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
        - get_sheet_format:{"sheet"?: 0} — формат, размеры, ориентация и стиль оформления листа
        - set_sheet_format:{"sheet"?: 0, "format"?: "A3"|"A4"|"A2"|"A1"|"A0"|"A5"|"custom"|3, "width"?: 300, "height"?: 200, "orientation"?: "landscape"|"portrait", "multiplicity"?: 1, "frameless"?: true|false, "layout_style"?: "none"|"frameless"|"без рамки"|"gost_first"|"gost_next"|"text_first"|"text_next"|0|1|2, "layout_library"?: "GRAPHIC.LYT"|"SPDS_GR.LYT"|"C:\\...\\custom.lyt"}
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

                    if act == "delete_view":
                        num = int(prm.get("view", -1))
                        if num <= 0:
                            return "Failed: системный вид (0) удалить нельзя; укажи вид 1 или больше."
                        before = [int(CastTo(views.View(i), "IView").Number) for i in range(views.Count)]
                        if num not in before:
                            return f"Failed: вид {num} не найден; есть {before}."
                        v = _get_view(d2, num)
                        objects = int(v.ObjectCount)
                        v.Delete()
                        after = [int(CastTo(views.View(i), "IView").Number) for i in range(views.Count)]
                        ok = num not in after
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "view": num, "objects": objects,
                            "before": before, "after": after, "deleted": ok,
                            "note": "проекционные виды, базировавшиеся на удалённом, стали произвольными",
                        }, ensure_ascii=False)

                    if act == "set_view_angle":
                        num = int(prm.get("view", -1))
                        angle = float(prm.get("angle", 0.0))
                        v = _get_view(d2, num)
                        v.Angle = angle
                        ok = bool(v.Update())
                        readback = float(_get_view(d2, num).Angle)
                        kept = abs(readback - angle) < 0.01
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "view": num, "angle": angle, "readback": readback,
                            "updated": ok, "kept": kept,
                            "note": "" if kept else "угол не сохранён: у ассоциативного вида ориентацию задаёт модель",
                        }, ensure_ascii=False)

                    if act == "unlink_view":
                        num = int(prm.get("view", -1))
                        v = _get_view(d2, num)
                        before = int(v.ObjectCount)
                        removed = bool(doc5.ksDestroyObjects(doc5.ksGetViewReference(num)))
                        after = int(_get_view(d2, num).ObjectCount)
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "view": num, "association_removed": removed,
                            "objects_before": before, "objects_after": after,
                            "note": "вид остался в чертеже и стал произвольным",
                        }, ensure_ascii=False)

                    if act == "create_section_view":
                        model = str(prm.get("model", "")).strip()
                        if not model:
                            return "Failed: для create_section_view нужен model (путь к .m3d/.a3d)."
                        model = os.path.abspath(model)
                        if not os.path.isfile(model):
                            return f"Failed: 3D-модель не найдена: {model}"
                        base = int(prm.get("view", 1))
                        x1, y1 = float(prm.get("x1", 100)), float(prm.get("y1", 150))
                        x2, y2 = float(prm.get("x2", 100)), float(prm.get("y2", 210))
                        label = str(prm.get("label", "А"))
                        clp = kompas.GetParamStruct(65)   # ko_CutLineParam
                        clp.Init()
                        setattr(clp, "type", 0)
                        clp.x1, clp.y1, clp.x2, clp.y2 = x1, y1, x2, y2
                        clp.right = int(prm.get("arrow_right", 1))
                        clp.str = label + "$;1$"
                        pts = clp.GetpMathPoint()
                        for xx, yy in ((x1, y1), (x2, y2)):
                            mp = kompas.GetParamStruct(14)  # ko_MathPointParam
                            mp.Init()
                            mp.x, mp.y = xx, yy
                            pts.ksAddArrayItem(-1, mp)
                        cut = doc5.ksCutLine(clp)
                        doc5.ksSetObjParam(cut, clp, -1)     # ALLPARAM
                        ap = kompas.GetParamStruct(122)      # ko_AssociationViewParam в v23 (в справке 121)
                        ap.Init()
                        ap.fileName = model
                        ap.projBodies = True
                        ap.projThreads = True
                        ap.visibleLinesStyle = 1
                        ap.section = False
                        vp = ap.GetViewParam()
                        vp.Init()
                        vp.name = str(prm.get("name", "Разрез"))
                        vp.x = float(prm.get("x", 140))
                        vp.y = float(prm.get("y", 80))
                        vp.scale_ = float(prm.get("scale", 0.5))
                        num = int(prm.get("number", 0))
                        made = doc5.ksCreateSheetSectionView(ap, num, cut)
                        CastTo(doc7, "IKompasDocument2D1").RebuildDocument()
                        nums = [int(CastTo(views.View(i), "IView").Number) for i in range(views.Count)]
                        newnum = num if num in nums else (max(nums) if nums else 0)
                        obj_count = int(_get_view(d2, newnum).ObjectCount) if newnum in nums else 0
                        payload = {
                            "document": doc7.PathName or doc7.Name, "base_view": base,
                            "view": newnum, "ref": int(made), "objects": obj_count,
                            "note": "",
                        }
                        if not made or obj_count == 0:
                            payload["note"] = ("вид разреза создан, но пуст — в v23 ассоциативное "
                                               "построение разреза через API не даёт геометрии; "
                                               "используй 2D-разрез через kompas_draw_2d")
                            return "Failed: " + json.dumps(payload, ensure_ascii=False)
                        return json.dumps(payload, ensure_ascii=False)

                    if act == "view_bbox":
                        num = int(prm.get("view", -1))
                        if num == 0:
                            return "Failed: системный вид не содержит геометрии чертежа."
                        d21 = CastTo(doc7, "IKompasDocument2D1")
                        if num > 0:
                            targets = [_get_view(d2, num)]
                        else:
                            targets = [CastTo(views.View(i), "IView") for i in range(views.Count)
                                       if int(CastTo(views.View(i), "IView").Number) != 0]
                        boxes = []
                        for v in targets:
                            res = d21.GetObjectsGabarit(v)
                            if not res or not res[0]:
                                continue
                            boxes.append({
                                "view": int(v.Number),
                                "x1": round(float(res[1]), 3), "y1": round(float(res[2]), 3),
                                "x2": round(float(res[3]), 3), "y2": round(float(res[4]), 3),
                                "anchor_x": round(float(v.X), 3), "anchor_y": round(float(v.Y), 3),
                            })
                        if not boxes:
                            return "Failed: не удалось получить габарит ни одного вида."
                        fx1 = float(prm.get("frame_x1", 20)); fy1 = float(prm.get("frame_y1", 5))
                        fx2 = float(prm.get("frame_x2", 415)); fy2 = float(prm.get("frame_y2", 292))
                        x1 = min(b["x1"] for b in boxes); y1 = min(b["y1"] for b in boxes)
                        x2 = max(b["x2"] for b in boxes); y2 = max(b["y2"] for b in boxes)
                        over = {
                            "left": round(max(0, fx1 - x1), 3), "bottom": round(max(0, fy1 - y1), 3),
                            "right": round(max(0, x2 - fx2), 3), "top": round(max(0, y2 - fy2), 3),
                        }
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "frame": [fx1, fy1, fx2, fy2],
                            "x1": x1, "y1": y1, "x2": x2, "y2": y2,
                            "width": round(x2 - x1, 3), "height": round(y2 - y1, 3),
                            "inside_frame": not any(over.values()),
                            "overshoot_mm": over,
                            "views": boxes,
                        }, ensure_ascii=False)

                    if act == "set_active_view":
                        v = _get_view(d2, int(prm.get("view", -1)))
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
                            return "Failed: формат и оформление листа доступны только в чертеже (.cdw)."
                        sheet_idx = int(prm.get("sheet", 0))
                        ls = d2.LayoutSheets.Item(sheet_idx)
                        fmt = ls.Format

                        def _sheet_snapshot():
                            sid = int(round(float(getattr(ls, "LayoutStyleNumber", 0) or 0)))
                            lib = str(getattr(ls, "LayoutLibraryFileName", "") or "")
                            fcode = int(fmt.Format)
                            return {
                                "document": doc7.PathName or doc7.Name,
                                "sheet": sheet_idx,
                                "sheets_count": int(d2.LayoutSheets.Count),
                                "format": SHEET_FORMAT_NAMES.get(fcode, str(fcode)),
                                "format_code": fcode,
                                "width": round(float(getattr(fmt, "FormatWidth", 0.0)), 2),
                                "height": round(float(getattr(fmt, "FormatHeight", 0.0)), 2),
                                "orientation": "portrait" if bool(fmt.VerticalOrientation) else "landscape",
                                "multiplicity": int(getattr(fmt, "FormatMultiplicity", 1)),
                                "layout_style": sid,
                                "layout_style_name": LAYOUT_STYLE_NAMES.get(sid, str(sid)),
                                "layout_library": lib,
                                "frameless": sid == 0 or not lib,
                            }

                        if act == "get_sheet_format":
                            return json.dumps(_sheet_snapshot(), ensure_ascii=False)

                        # 1. Sheet format & custom dimensions
                        has_custom_wh = ("width" in prm) or ("height" in prm)
                        if "format" in prm:
                            f_val = prm["format"]
                            if isinstance(f_val, str):
                                f_code = SHEET_FORMATS.get(f_val.strip().lower())
                                if f_code is None:
                                    return f"Failed: неизвестный формат {f_val!r} (используй A0..A5 или custom)."
                            else:
                                f_code = int(f_val)
                            fmt.Format = f_code
                        elif has_custom_wh:
                            fmt.Format = 6  # ksFormatUser

                        if has_custom_wh:
                            if "width" in prm:
                                fmt.FormatWidth = float(prm["width"])
                            if "height" in prm:
                                fmt.FormatHeight = float(prm["height"])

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

                        # 2. Layout library & style (оформление: без рамки / ГОСТ / заданный стиль .lyt)
                        lib_param = prm.get("layout_library", prm.get("library"))
                        if lib_param is not None:
                            ls.LayoutLibraryFileName = _resolve_layout_library(str(lib_param))

                        style_param = None
                        for k_st in ("layout_style", "style", "layout"):
                            if k_st in prm and prm[k_st] is not None:
                                style_param = prm[k_st]
                                break
                        if style_param is None and "frameless" in prm:
                            style_param = 0 if bool(prm["frameless"]) else 1

                        if style_param is not None:
                            sid_target = _resolve_layout_style(style_param)
                            if sid_target != 0 and not (getattr(ls, "LayoutLibraryFileName", "") or "").strip():
                                ls.LayoutLibraryFileName = _default_graphic_lyt()
                            ls.LayoutStyleNumber = sid_target

                        ls.Update()
                        snap = _sheet_snapshot()
                        snap["ok"] = True
                        return json.dumps(snap, ensure_ascii=False)

                    if act == "zoom_all":
                        doc5.ksZoomPrevNextOrAll(2)
                        return json.dumps({"document": doc7.PathName or doc7.Name, "zoomed": True}, ensure_ascii=False)

                    if act == "audit_2d":
                        from kompas_mcp.tools import audit_2d as _a2d
                        facts = _a2d.collect_2d_facts(doc7, d2, kompas=kompas, doc5=doc5)
                        report = _a2d.evaluate_2d_facts(facts)
                        report["document"] = facts["document"]
                        return json.dumps(report, ensure_ascii=False)

                    if act == "export":
                        raw_path = str(prm.get("path", "")).strip()
                        if not raw_path:
                            return "Failed: укажи path для экспорта (.dxf / .dwg / .pdf / .png / .jpg)."
                        out_path = os.path.abspath(raw_path)
                        ext = os.path.splitext(out_path)[1].lower()
                        if ext in (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff"):
                            crop_arg = prm.get("crop", "")
                            if isinstance(crop_arg, (list, tuple)):
                                crop_arg = json.dumps(crop_arg)
                            res_str = srv._unwrapped("kompas_export_raster")(
                                path=out_path,
                                fit=bool(prm.get("fit", True)),
                                resolution=int(prm.get("resolution", 200)),
                                max_px=int(prm.get("max_px", 1400)),
                                page=int(prm.get("page", 0)),
                                crop=str(crop_arg or ""),
                                quadrants=bool(prm.get("quadrants", False)),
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
