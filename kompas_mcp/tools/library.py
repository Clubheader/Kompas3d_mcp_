# -*- coding: utf-8 -*-
"""Работа с библиотеками, каталогами и стандартными изделиями КОМПАС-3D (``kompas_library``).

Инструмент закрывает вставку деталей из библиотек/каталогов и автономную генерацию
стандартного крепежа и подшипников по ГОСТ без необходимости кликать диалоги Полинома:
- ``list_libraries``: поиск установленных библиотек КОМПАС (``.l3d``, ``.lfr``, ``.kle``,
  ``PolynomLib``, прикладных ``.rtw``) и пользовательских папок моделей ``.m3d``/``.a3d``;
- ``insert_3d``: вставка 3D-детали/сборки (``.m3d``/``.a3d``) в активную сборку по
  координатам ``(x, y, z)`` и углам Эйлера ``(rx, ry, rz)`` с проверкой вставки;
- ``insert_2d``: вставка 2D-фрагмента (``.frw``) в активный чертёж ``.cdw`` в заданную
  точку ``(x, y)`` с углом и масштабом;
- ``create_standard_part``: быстрая параметрическая генерация стандартного изделия ГОСТ
  (``bolt`` — болт ГОСТ 7798/7805, ``nut`` — гайка ГОСТ 5915, ``washer`` — шайба ГОСТ 11371,
  ``bearing`` — подшипник ГОСТ 8338) в файл ``.m3d`` с опциональной немедленной вставкой
  в активную сборку.
"""
import json
import math
import os
import tempfile
from win32com.client import CastTo

import api_index
from kompas_mcp.gost_db import tables as gost_tables

LIBRARY_ACTIONS = (
    "list_libraries",
    "insert_3d",
    "insert_2d",
    "create_standard_part",
)

STANDARD_PART_KINDS = ("bolt", "nut", "washer", "bearing")

# Базовые размеры стандартного крепежа (размер под ключ S, высота головки k, высота гайки m,
# наружный диаметр шайбы D_w, толщина шайбы h_w) по ГОСТ 7798 / 5915 / 11371
FASTENER_GEOM = {
    "M3":  {"d": 3.0,  "S": 5.5,  "k": 2.0,  "m": 2.4,  "Dw": 7.0,  "dw": 3.2,  "hw": 0.5},
    "M4":  {"d": 4.0,  "S": 7.0,  "k": 2.8,  "m": 3.2,  "Dw": 9.0,  "dw": 4.3,  "hw": 0.8},
    "M5":  {"d": 5.0,  "S": 8.0,  "k": 3.5,  "m": 4.0,  "Dw": 10.0, "dw": 5.3,  "hw": 1.0},
    "M6":  {"d": 6.0,  "S": 10.0, "k": 4.0,  "m": 5.0,  "Dw": 12.0, "dw": 6.4,  "hw": 1.6},
    "M8":  {"d": 8.0,  "S": 13.0, "k": 5.3,  "m": 6.5,  "Dw": 16.0, "dw": 8.4,  "hw": 1.6},
    "M10": {"d": 10.0, "S": 16.0, "k": 6.4,  "m": 8.0,  "Dw": 20.0, "dw": 10.5, "hw": 2.0},
    "M12": {"d": 12.0, "S": 18.0, "k": 7.5,  "m": 10.0, "Dw": 24.0, "dw": 13.0, "hw": 2.5},
    "M14": {"d": 14.0, "S": 21.0, "k": 8.8,  "m": 11.0, "Dw": 28.0, "dw": 15.0, "hw": 2.5},
    "M16": {"d": 16.0, "S": 24.0, "k": 10.0, "m": 13.0, "Dw": 30.0, "dw": 17.0, "hw": 3.0},
    "M20": {"d": 20.0, "S": 30.0, "k": 12.5, "m": 16.0, "Dw": 37.0, "dw": 21.0, "hw": 3.0},
    "M24": {"d": 24.0, "S": 36.0, "k": 15.0, "m": 19.0, "Dw": 44.0, "dw": 25.0, "hw": 4.0},
}


def validate_library_args(action: str, params_json: str):
    """Проверяет допустимость действия и JSON-параметров инструмента ``kompas_library``."""
    act = (action or "").strip().lower()
    if act not in LIBRARY_ACTIONS:
        raise ValueError(f"action должен быть одним из: {', '.join(LIBRARY_ACTIONS)}")
    prm = json.loads(params_json) if params_json else {}
    if not isinstance(prm, dict):
        raise ValueError("params должен быть JSON-объектом.")
    if act == "create_standard_part":
        kind = str(prm.get("kind", "")).strip().lower()
        if kind not in STANDARD_PART_KINDS:
            raise ValueError(f"kind должен быть одним из: {', '.join(STANDARD_PART_KINDS)}")
    return act, prm


def _kompas_libs_dir() -> str:
    """Возвращает путь к папке ``Libs`` установленного КОМПАС-3D."""
    root = os.path.dirname(api_index.KOMPAS_BIN.rstrip("\\/"))
    return os.path.join(root, "Libs")


def _hex_points(s_flat: float):
    """Возвращает 6 вершин правильного шестиугольника с размером под ключ ``s_flat``."""
    r_out = s_flat / math.sqrt(3.0)
    return [
        [round(r_out * math.cos(math.radians(60 * i)), 4), round(r_out * math.sin(math.radians(60 * i)), 4)]
        for i in range(6)
    ]


def _draw_polygon_profile(doc2d, pts, style: int = 1):
    """Рисует замкнутый контур по списку вершин ``[[x, y], ...]`` в эскизе API5."""
    n = len(pts)
    for i in range(n):
        x1, y1 = pts[i]
        x2, y2 = pts[(i + 1) % n]
        doc2d.ksLineSeg(float(x1), float(y1), float(x2), float(y2), style)


def _extrude_sketch(part5, kompas, plane_const: int, draw_fn, depth: float,
                    cut: bool = False, direction: int = 0, offset: float = 0.0):
    """Создаёт эскиз на базовой/смещённой плоскости и выдавливает (или вырезает) на ``depth``."""
    base_plane = part5.GetDefaultEntity(plane_const)
    if abs(offset) > 1e-9:
        pl = part5.NewEntity(14)  # o3d_planeOffset
        pl_def = pl.GetDefinition()
        pl_def.SetPlane(base_plane)
        pl_def.direction = offset > 0
        pl_def.offset = abs(offset)
        pl.Create()
        target_plane = pl
    else:
        target_plane = base_plane

    sk = part5.NewEntity(5)  # o3d_sketch
    sk_def = sk.GetDefinition()
    sk_def.SetPlane(target_plane)
    sk.Create()
    ed = sk_def.BeginEdit()
    try:
        draw_fn(ed)
    finally:
        sk_def.EndEdit()

    ent_type = 26 if cut else 24  # o3d_cutExtrusion / o3d_bossExtrusion
    op = part5.NewEntity(ent_type)
    op_def = op.GetDefinition()
    op_def.SetSketch(sk)
    op_def.directionType = direction  # 0 = dtNormal (прямое), 1 = dtReverse (обратное)
    # Для dtNormal параметры задаются для первой стороны (side=True), для dtReverse — для обратной (side=False)
    op_def.SetSideParam(direction == 0, 0, float(depth), 0.0, False)
    ok = bool(op.Create())
    if not ok:
        raise RuntimeError(f"Не удалось выполнить {'вырез' if cut else 'выдавливание'} стандартного элемента.")
    return op


def _build_standard_m3d(kompas, app7, kind: str, prm: dict, out_path: str) -> dict:
    """Строит 3D-модель стандартного изделия (болт/гайка/шайба/подшипник) и сохраняет в ``.m3d``."""
    docs = app7.Documents
    doc7 = docs.Add(4, True)  # 4 = ksDocumentPart; видимый, чтобы гарантированно стал ActiveDocument3D
    doc7.Active = True
    doc5 = kompas.ActiveDocument3D()
    part5 = doc5.GetPart(-1)  # pTop_Part
    d3 = CastTo(doc7, "IKompasDocument3D")
    top7 = d3.TopPart

    meta = {}
    try:
        if kind == "bolt":
            size = str(prm.get("size", "M10")).strip().upper().replace("М", "M")
            if not size.startswith("M"):
                size = "M" + size
            if size not in FASTENER_GEOM:
                raise ValueError(f"Размер {size!r} не поддерживается. Доступны: {', '.join(FASTENER_GEOM)}")
            g = FASTENER_GEOM[size]
            length = float(prm.get("length", max(20.0, g["d"] * 3.0)))
            pts = _hex_points(g["S"])
            # Шестигранная головка (Z: -k..0) и цилиндрический стержень (Z: 0..length)
            _extrude_sketch(part5, kompas, 1, lambda ed: _draw_polygon_profile(ed, pts), g["k"], direction=1)
            _extrude_sketch(part5, kompas, 1, lambda ed: ed.ksCircle(0.0, 0.0, g["d"] / 2.0, 1), length, direction=0)
            name = f"Болт {size}×{int(length) if length.is_integer() else length}"
            marking = "ГОСТ 7798-70"
            material, density = "Сталь 40Х ГОСТ 4543-2016", 7.85
            meta = {"size": size, "length_mm": length, "S_mm": g["S"], "head_h_mm": g["k"]}

        elif kind == "nut":
            size = str(prm.get("size", "M10")).strip().upper().replace("М", "M")
            if not size.startswith("M"):
                size = "M" + size
            if size not in FASTENER_GEOM:
                raise ValueError(f"Размер {size!r} не поддерживается. Доступны: {', '.join(FASTENER_GEOM)}")
            g = FASTENER_GEOM[size]
            pts = _hex_points(g["S"])
            drill = gost_tables.METRIC_THREADS[size]["drill"]
            _extrude_sketch(part5, kompas, 1, lambda ed: _draw_polygon_profile(ed, pts), g["m"], direction=0)
            _extrude_sketch(part5, kompas, 1, lambda ed: ed.ksCircle(0.0, 0.0, drill / 2.0, 1), g["m"] + 2.0, cut=True, direction=0)
            name = f"Гайка {size}"
            marking = "ГОСТ 5915-70"
            material, density = "Сталь 40Х ГОСТ 4543-2016", 7.85
            meta = {"size": size, "S_mm": g["S"], "m_mm": g["m"], "bore_d_mm": drill}

        elif kind == "washer":
            size = str(prm.get("size", "M10")).strip().upper().replace("М", "M")
            if not size.startswith("M"):
                size = "M" + size
            if size not in FASTENER_GEOM:
                raise ValueError(f"Размер {size!r} не поддерживается. Доступны: {', '.join(FASTENER_GEOM)}")
            g = FASTENER_GEOM[size]
            def _ring(ed):
                ed.ksCircle(0.0, 0.0, g["Dw"] / 2.0, 1)
                ed.ksCircle(0.0, 0.0, g["dw"] / 2.0, 1)
            _extrude_sketch(part5, kompas, 1, _ring, g["hw"], direction=0)
            name = f"Шайба {int(g['d'])}"
            marking = "ГОСТ 11371-78"
            material, density = "Сталь 20 ГОСТ 1050-2013", 7.85
            meta = {"size": size, "D_mm": g["Dw"], "d_mm": g["dw"], "h_mm": g["hw"]}

        elif kind == "bearing":
            b_code = str(prm.get("bearing", "")).strip()
            if b_code:
                info = gost_tables.lookup_bearing_fit(bearing=b_code)["bearing"]
                d_in, d_out, width = float(info["d"]), float(info["D"]), float(info["B"])
                gost_num = info["gost"]
            else:
                d_in = float(prm["d"])
                d_out = float(prm["D"])
                width = float(prm["B"])
                gost_num = f"{int(d_in)}x{int(d_out)}x{int(width)}"
            # Внутреннее и наружное кольца + сепараторная перемычка (узнаваемая сборная геометрия)
            t_ring = max(1.5, (d_out - d_in) * 0.16)
            def _rings(ed):
                ed.ksCircle(0.0, 0.0, d_out / 2.0, 1)
                ed.ksCircle(0.0, 0.0, d_out / 2.0 - t_ring, 1)
                ed.ksCircle(0.0, 0.0, d_in / 2.0 + t_ring, 1)
                ed.ksCircle(0.0, 0.0, d_in / 2.0, 1)
            _extrude_sketch(part5, kompas, 1, _rings, width, direction=0)
            # Центральная шайба-заглушка (имитация шариков/уплотнения внутри, утоплена на 15%)
            def _seal(ed):
                ed.ksCircle(0.0, 0.0, d_out / 2.0 - t_ring * 0.8, 1)
                ed.ksCircle(0.0, 0.0, d_in / 2.0 + t_ring * 0.8, 1)
            _extrude_sketch(part5, kompas, 1, _seal, width * 0.7, direction=0, offset=width * 0.15)
            name = f"Подшипник {b_code or gost_num}"
            marking = "ГОСТ 8338-75"
            material, density = "Сталь ШХ15 ГОСТ 801-78", 7.81
            meta = {"bearing": b_code or gost_num, "d_mm": d_in, "D_mm": d_out, "B_mm": width}

        top7.Name = name
        top7.Marking = marking
        try:
            top7.SetMaterial(material, density)
        except Exception:
            pass
        top7.Update()
        os.makedirs(os.path.dirname(out_path), exist_ok=True)
        prev_hide = getattr(app7, "HideMessage", 0)
        try:
            app7.HideMessage = 1
            doc7.SaveAs(out_path)
        finally:
            try:
                app7.HideMessage = prev_hide
            except Exception:
                pass
        return {
            "kind": kind,
            "name": name,
            "marking": marking,
            "material": material,
            "path": out_path,
            "exists": os.path.isfile(out_path),
            **meta,
        }
    finally:
        try:
            doc7.Close(0)  # kdDoNotSaveChanges — файл уже сохранён через SaveAs
        except Exception:
            pass


def register(mcp, srv):
    """Регистрирует инструмент ``kompas_library`` в MCP-сервере."""

    @mcp.tool()
    def kompas_library(action: str, params: str = "{}", document: str = "") -> str:
        """Работа с библиотеками, каталогами и стандартными изделиями КОМПАС-3D:
        - list_libraries:       {"extra_dir"?: "C:\\..."} — список установленных библиотек (.l3d/.lfr/.kle/Polynom) и локальных моделей
        - insert_3d:            {"file": "C:\\...\\part.m3d", "x"?: 0, "y"?: 0, "z"?: 0, "rx"?: 0, "ry"?: 0, "rz"?: 0, "fixed"?: false}
                                — вставить деталь/подсборку из каталога в активную сборку (.a3d)
        - insert_2d:            {"file": "C:\\...\\frag.frw", "x"?: 0, "y"?: 0, "angle"?: 0, "scale"?: 1.0}
                                — вставить 2D-фрагмент в активный чертёж (.cdw)
        - create_standard_part: {"kind": "bolt"|"nut"|"washer"|"bearing", "size"?: "M10", "length"?: 30,
                                 "bearing"?: "6205", "out_path"?: "C:\\...\\bolt.m3d",
                                 "insert_into_assembly"?: false, "x"?: 0, "y"?: 0, "z"?: 0}
                                — автономно построить стандартное изделие по ГОСТ и (опционально) вставить в сборку.
        """
        try:
            act, prm = validate_library_args(action, params)
        except Exception as e:
            return f"Failed: {e}"

        if act == "list_libraries":
            libs_dir = _kompas_libs_dir()
            found = {"libs_dir": libs_dir, "models_l3d": [], "fragments_lfr": [], "elements_kle": [], "apps": [], "polynom": False, "custom_models": []}
            if os.path.isdir(libs_dir):
                for entry in sorted(os.listdir(libs_dir)):
                    full = os.path.join(libs_dir, entry)
                    low = entry.lower()
                    if os.path.isdir(full):
                        if low == "polynomlib":
                            found["polynom"] = True
                        if any(os.path.exists(os.path.join(full, f)) for f in os.listdir(full) if f.lower().endswith(".rtw")):
                            found["apps"].append(entry)
                    elif low.endswith(".l3d"):
                        found["models_l3d"].append(full)
                    elif low.endswith(".lfr"):
                        found["fragments_lfr"].append(full)
                    elif low.endswith(".kle"):
                        found["elements_kle"].append(full)
            extra = str(prm.get("extra_dir", "")).strip()
            if extra and os.path.isdir(extra):
                for root, _, files in os.walk(extra):
                    for f in sorted(files):
                        if f.lower().endswith((".m3d", ".a3d", ".frw", ".l3d", ".lfr")):
                            found["custom_models"].append(os.path.join(root, f))
                            if len(found["custom_models"]) >= 200:
                                break
            found["standard_generator_kinds"] = list(STANDARD_PART_KINDS)
            found["standard_fastener_sizes"] = list(FASTENER_GEOM.keys())
            found["standard_bearings"] = list(gost_tables.BEARINGS_8338.keys())
            return json.dumps(found, ensure_ascii=False)

        with srv.com_context():
            try:
                kompas, app7 = srv.get_typed_api()
                with srv._active_guard(app7):
                    err = srv._activate(app7, document)
                    if err:
                        return err

                    if act == "insert_3d":
                        fpath = os.path.abspath(str(prm.get("file", "")).strip())
                        if not fpath or not os.path.isfile(fpath):
                            return f"Failed: файл модели не найден: {fpath}"
                        doc7, d3 = srv._active_3d(kompas, app7)
                        if doc7.DocumentType != 5:
                            return "Failed: insert_3d требует активную 3D-сборку (.a3d)."
                        top = d3.TopPart
                        parts = top.Parts
                        before = parts.Count
                        new_part = parts.AddFromFile(fpath, True, True)
                        if new_part is None:
                            return f"Failed: Parts.AddFromFile вернул None для {fpath}."
                        pl = new_part.Placement
                        x, y, z = float(prm.get("x", 0.0)), float(prm.get("y", 0.0)), float(prm.get("z", 0.0))
                        pl.SetOrigin(x, y, z)
                        rx, ry, rz = float(prm.get("rx", 0.0)), float(prm.get("ry", 0.0)), float(prm.get("rz", 0.0))
                        if any(abs(a) > 1e-9 for a in (rx, ry, rz)):
                            if abs(rx) > 1e-9:
                                pl.Rotate(x, y, z, 1.0, 0.0, 0.0, rx)
                            if abs(ry) > 1e-9:
                                pl.Rotate(x, y, z, 0.0, 1.0, 0.0, ry)
                            if abs(rz) > 1e-9:
                                pl.Rotate(x, y, z, 0.0, 0.0, 1.0, rz)
                        if "fixed" in prm:
                            new_part.Fixed = bool(prm["fixed"])
                        new_part.Update()
                        top.Update()
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "inserted_file": fpath,
                            "component_name": new_part.Name,
                            "position": [x, y, z],
                            "parts_count": [before, parts.Count],
                            "ok": parts.Count > before,
                        }, ensure_ascii=False)

                    if act == "insert_2d":
                        fpath = os.path.abspath(str(prm.get("file", "")).strip())
                        if not fpath or not os.path.isfile(fpath):
                            return f"Failed: файл 2D-фрагмента не найден: {fpath}"
                        doc7 = app7.ActiveDocument
                        if doc7 is None or doc7.DocumentType not in (1, 2):
                            return "Failed: insert_2d требует активный 2D-чертёж (.cdw) или фрагмент (.frw)."
                        doc5 = kompas.ActiveDocument2D()
                        frag = doc5.GetFragment()
                        p_def = frag.ksFragmentDefinition(fpath, os.path.splitext(os.path.basename(fpath))[0], 1)
                        if not p_def:
                            return f"Failed: не удалось загрузить определение фрагмента {fpath}."
                        pp = kompas.GetParamStruct(7)  # ko_PlacementParam = 7
                        pp.Init()
                        pp.xBase = float(prm.get("x", 0.0))
                        pp.yBase = float(prm.get("y", 0.0))
                        pp.angle = float(prm.get("angle", 0.0))
                        pp.scale_ = float(prm.get("scale", 1.0))
                        ref = int(frag.ksInsertFragment(p_def, False, pp))
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "file": fpath,
                            "ref": ref,
                            "position": [pp.xBase, pp.yBase],
                            "angle": pp.angle,
                            "scale": pp.scale_,
                            "ok": ref != 0,
                        }, ensure_ascii=False)

                    if act == "create_standard_part":
                        kind = str(prm["kind"]).strip().lower()
                        asm_doc = app7.ActiveDocument if bool(prm.get("insert_into_assembly", False)) else None
                        if prm.get("out_path"):
                            out_path = os.path.abspath(str(prm["out_path"]))
                        else:
                            base_dir = (
                                os.path.join(os.path.dirname(asm_doc.PathName), "std_parts")
                                if (asm_doc is not None and asm_doc.PathName)
                                else os.path.join(tempfile.gettempdir(), "kompas_std_parts")
                            )
                            tag = str(prm.get("bearing") or prm.get("size") or "M10").replace("×", "x").replace("/", "_")
                            ln_part = f"x{prm['length']}" if kind == "bolt" and "length" in prm else ""
                            out_path = os.path.join(base_dir, f"{kind}_{tag}{ln_part}.m3d")

                        built = _build_standard_m3d(kompas, app7, kind, prm, out_path)
                        if asm_doc is not None and asm_doc.DocumentType == 5 and built["exists"]:
                            asm_doc.Active = True
                            d3 = CastTo(asm_doc, "IKompasDocument3D")
                            top = d3.TopPart
                            new_p = top.Parts.AddFromFile(out_path, True, True)
                            if new_p is not None:
                                x, y, z = float(prm.get("x", 0.0)), float(prm.get("y", 0.0)), float(prm.get("z", 0.0))
                                new_p.Placement.SetOrigin(x, y, z)
                                new_p.Update()
                                top.Update()
                                built["inserted_into"] = asm_doc.PathName or asm_doc.Name
                                built["component_name"] = new_p.Name
                                built["position"] = [x, y, z]
                        return json.dumps(built, ensure_ascii=False)
            except Exception as e:
                return f"Failed: {srv.format_error(e)}"

    return ["kompas_library"]
