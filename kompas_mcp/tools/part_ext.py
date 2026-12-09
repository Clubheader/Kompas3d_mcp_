# -*- coding: utf-8 -*-
"""Extended 3D Part tools for KOMPAS-3D MCP server.

Adds capabilities missing from the base server:
- kompas_part_tree: inspect part feature tree, sketches, aux geometry, bodies
- kompas_topology: inspect bodies, faces (with type/area/center/normal/radius)
  and edges (with type/length/endpoints/midpoint for kompas_feature)
- kompas_manage_feature: suppress / unsuppress / delete / rename part features
- kompas_aux_geometry: create offset/angle planes, axes (2-point, conic, edge), 3D points
- kompas_hole: native API7 holes (simple, counterbore, countersunk, counterdrill, conic)
- kompas_shell: thin-walled shell with removed faces
- kompas_pattern: 3D patterns (linear/grid, circular, mirror)
- kompas_advanced_op: revolve_boss/revolve_cut, sweep_boss/sweep_cut, loft_boss/loft_cut,
  rib, draft (incline), helix (cylindrical spiral), boolean (union/subtract/intersect)
"""
import json
from win32com.client import CastTo

O3D_EXT = {
    "plane_xoy": 1,
    "plane_xoz": 2,
    "plane_yoz": 3,
    "sketch": 5,
    "face": 6,
    "edge": 7,
    "axis_2points": 10,
    "axis_conic": 11,
    "axis_edge": 12,
    "plane_offset": 14,
    "plane_angle": 15,
    "base_rotated": 27,
    "boss_rotated": 28,
    "cut_rotated": 29,
    "base_loft": 30,
    "boss_loft": 31,
    "cut_loft": 32,
    "mesh_copy": 35,
    "circular_copy": 36,
    "incline": 42,
    "rib": 44,
    "base_evolution": 45,
    "boss_evolution": 46,
    "cut_evolution": 47,
    "mirror": 48,
    "cylindric_spiral": 56,
    "axis_ox": 71,
    "axis_oy": 72,
    "axis_oz": 73,
}

PLANES_MAP = {"xoy": 1, "xoz": 2, "yoz": 3}
AXES_MAP = {"x": 71, "ox": 71, "y": 72, "oy": 72, "z": 73, "oz": 73}

HOLE_TYPES = {
    "simple": 0,       # ksHTBase
    "base": 0,
    "counterbore": 1,  # ksHTCounterbore
    "countersunk": 2,  # ksHTCountersinking
    "counterdrill": 3, # ksHTCounterdrill
    "conic": 4,        # ksHTConic
}


def circular_params(prm: dict) -> tuple:
    """(count, angle, full_circle) для кругового массива.

    `full_circle=true` означает «разложить по всему кругу», шаг = 360/count.
    Если при этом передан angle (напр. 90), КОМПАС молча строит битую геометрию:
    замер 4×90° с full_circle дал −12,3 % объёма и ни одного полного цилиндра
    Ø10×20, хотя без full_circle те же параметры дают 4 нормальных отверстия.
    Поэтому при full_circle угол принудительно 360.
    """
    count = int(prm.get("count", 4))
    angle = float(prm.get("angle", 360.0))
    full = bool(prm.get("full_circle", abs(angle - 360.0) < 1e-6))
    if full and abs(angle - 360.0) > 1e-9:
        angle = 360.0
    return count, angle, full


def hole_end_face(prm: dict) -> tuple:
    """Дно глухого отверстия: (ksEndFaceTypeEnum, угол).

    ksEndFaceTypeEnum: 0 = плоское, 1 = коническое, 2 = сферическое.
    Задаём ВСЕГДА явно: умолчание КОМПАСа — коническое дно 118° (проверено
    замером массы: к расчётному цилиндру добавляется конус πr²·(r/tg59°)/3),
    а зависеть от умолчаний сборки нельзя — иначе масса «плывёт».
    Приоритет: prm["end_angle"] (угол конуса) > prm["end_face"]="flat" → (0, 0.0)
    > по умолчанию (1, 118.0) — как в диалоге отверстия КОМПАСа.
    """
    if "end_angle" in prm:
        return 1, float(prm["end_angle"])
    face = str(prm.get("end_face", "")).strip().lower()
    if face in ("flat", "плоское", "плоский", "плоская"):
        return 0, 0.0
    return 1, 118.0

BOOLEAN_TYPES = {
    "intersect": 1,    # ksIntersect
    "subtract": 2,     # ksDifference
    "difference": 2,
    "union": 3,        # ksUnion
}


def _round_pt(pt, ndigits=3):
    return [round(float(c), ndigits) for c in pt]


def _pick_entity_by_point(part, obj_type: int, pt):
    """Select a single face (obj_type=6) or edge (obj_type=7) passing through pt=[x,y,z]."""
    x, y, z = float(pt[0]), float(pt[1]), float(pt[2])
    coll = part.EntityCollection(obj_type)
    coll.SelectByPoint(x, y, z)
    if coll.GetCount() == 0:
        what = "грани" if obj_type == 6 else "ребра"
        raise ValueError(f"Через точку ({x}, {y}, {z}) не проходит ни одной {what}. Проверь kompas_topology.")
    return coll.First()


def _find_plane(part, plane_spec):
    """Resolve a plane from 'xoy'/'xoz'/'yoz', a point on a planar face [x,y,z],
    or an existing plane name in the part."""
    if isinstance(plane_spec, list) and len(plane_spec) == 3:
        return _pick_entity_by_point(part, O3D_EXT["face"], plane_spec)
    low = str(plane_spec).strip().lower()
    if low in PLANES_MAP:
        return part.GetDefaultEntity(PLANES_MAP[low])
    for o3d in (14, 15, 16, 17, 18, 19, 20, 21, 22, 23):
        coll = part.EntityCollection(o3d)
        for i in range(coll.GetCount()):
            ent = coll.GetByIndex(i)
            if (getattr(ent, "name", "") or "").strip().lower() == low:
                return ent
    raise ValueError(f"Плоскость {plane_spec!r} не найдена (используй xoy/xoz/yoz, имя плоскости или точку [x,y,z] на грани).")


def _find_axis(part, axis_spec):
    """Resolve an axis from native coordinate axes 'x'/'y'/'z' (o3d_axisOX/OY/OZ = 71/72/73),
    a point on a straight edge [x,y,z], or an existing auxiliary axis name."""
    if isinstance(axis_spec, list) and len(axis_spec) == 3:
        return _pick_entity_by_point(part, O3D_EXT["edge"], axis_spec)
    low = str(axis_spec).strip().lower()
    if low in AXES_MAP:
        ent = part.GetDefaultEntity(AXES_MAP[low])
        if ent is not None:
            return ent
    for o3d in (9, 10, 11, 12, 13):
        coll = part.EntityCollection(o3d)
        for i in range(coll.GetCount()):
            ent = coll.GetByIndex(i)
            if (getattr(ent, "name", "") or "").strip().lower() == low:
                return ent
    raise ValueError(f"Ось {axis_spec!r} не найдена (используй x/y/z, имя вспомогательной оси или точку [x,y,z] на ребре).")


def _find_feature_by_target(top7, target: str):
    """Find a feature/sketch/aux entity by exact name, substring, or '#index'."""
    t = str(target).strip()
    if not t:
        raise ValueError("target не может быть пустым.")
    root_feat = CastTo(top7, "IFeature7")
    subs = root_feat.SubFeatures(0, True, True)
    if subs is None:
        subs = []
    elif not isinstance(subs, (list, tuple)):
        subs = [subs]

    if t.startswith("#") and t[1:].isdigit():
        idx = int(t[1:])
        if 0 <= idx < len(subs):
            return CastTo(subs[idx], "IFeature7")
        raise ValueError(f"Индекс #{idx} вне диапазона (всего {len(subs)} элементов).")

    low = t.lower()
    exact, partial = [], []
    for f in subs:
        try:
            f7 = CastTo(f, "IFeature7")
            nm = (f7.Name or "").strip()
            if nm.lower() == low:
                exact.append(f7)
            elif low in nm.lower():
                partial.append(f7)
        except Exception:
            continue
    if len(exact) == 1:
        return exact[0]
    if len(exact) > 1:
        return exact[-1]
    if len(partial) == 1:
        return partial[0]
    if len(partial) > 1:
        names = [f.Name for f in partial[:10]]
        raise ValueError(f"Найдено несколько элементов по {target!r}: {names}. Уточни имя или #индекс.")
    raise ValueError(f"Элемент {target!r} не найден в дереве детали. Проверь kompas_part_tree.")


def _safe_delete_api7(obj):
    if obj is None:
        return
    try:
        CastTo(obj, "IFeature7").Delete()
    except Exception:
        pass


def _find_sketch_entity(part, name_or_spec, draw_profile_fn, default_plane="xoy"):
    """Either resolve an existing sketch by name, or create a new sketch from a dict
    {'plane': 'xoy', 'offset': 0, 'profile': [...]} or a raw profile list."""
    if isinstance(name_or_spec, str):
        low = name_or_spec.strip().lower()
        coll = part.EntityCollection(O3D_EXT["sketch"])
        for i in range(coll.GetCount()):
            ent = coll.GetByIndex(i)
            if (getattr(ent, "name", "") or "").strip().lower() == low:
                return ent
        raise ValueError(f"Эскиз {name_or_spec!r} не найден в детали.")

    if isinstance(name_or_spec, list):
        spec = {"plane": default_plane, "offset": 0.0, "profile": name_or_spec}
    elif isinstance(name_or_spec, dict):
        spec = name_or_spec
    else:
        raise ValueError("Эскиз должен быть именем существующего эскиза, списком примитивов или объектом {plane, offset, profile}.")

    plane_spec = spec.get("plane", default_plane)
    offset = float(spec.get("offset", 0.0) or 0.0)
    profile = spec.get("profile")
    if not isinstance(profile, list) or not profile:
        raise ValueError("profile эскиза должен быть непустым списком примитивов.")

    base_plane = _find_plane(part, plane_spec)
    if abs(offset) > 1e-9:
        pl = part.NewEntity(O3D_EXT["plane_offset"])
        pd = pl.GetDefinition()
        pd.SetPlane(base_plane)
        pd.direction = bool(offset >= 0)
        pd.offset = abs(offset)
        if not pl.Create():
            raise RuntimeError(f"Не удалось создать смещённую плоскость на {offset} мм.")
        base_plane = pl

    sk = part.NewEntity(O3D_EXT["sketch"])
    sd = sk.GetDefinition()
    sd.SetPlane(base_plane)
    if not sk.Create():
        raise RuntimeError("Не удалось создать эскиз.")
    w = sd.BeginEdit()
    try:
        draw_profile_fn(w, profile)
    finally:
        sd.EndEdit()
    return sk


def revolve_needs_axis(profile_spec) -> bool:
    """Вращению нужна осевая линия в эскизе.

    Если эскиз задаётся списком примитивов и среди них нет {"axis": [x1,y1,x2,y2]},
    КОМПАС создаёт пустую операцию (замер: base 0 граней, масса 0). Инструмент
    должен сказать об этом прямо, а не отдавать «операция не построилась».
    """
    if isinstance(profile_spec, str):
        return False                    # готовый эскиз — ось уже может быть внутри
    prims = profile_spec
    if isinstance(profile_spec, dict):
        prims = profile_spec.get("profile")
    if not isinstance(prims, list):
        return False
    return not any(isinstance(p, dict) and "axis" in p for p in prims)


def _draw_extended_profile(w, profile, base_draw_fn):
    """Draw sketch profile supporting base primitives + open_poly."""
    n = 0
    for i, prim in enumerate(profile):
        if not isinstance(prim, dict) or len(prim) != 1:
            raise ValueError(f"element {i}: expected single-key dict")
        (kind, val), = prim.items()
        if kind == "open_poly":
            pts = [[float(a) for a in p] for p in val]
            for j in range(len(pts) - 1):
                w.ksLineSeg(pts[j][0], pts[j][1], pts[j + 1][0], pts[j + 1][1], 1)
            n += max(0, len(pts) - 1)
        else:
            n += base_draw_fn(w, [prim])
    return n


def validate_aux_args(kind: str, params_json: str):
    k = (kind or "").strip().lower()
    valid = ("offset_plane", "angle_plane", "axis_2points", "axis_conic", "axis_edge", "point")
    if k not in valid:
        raise ValueError(f"kind должен быть одним из: {', '.join(valid)}")
    prm = json.loads(params_json) if params_json else {}
    if not isinstance(prm, dict):
        raise ValueError("params должен быть JSON-объектом.")
    return k, prm


def validate_hole_args(at: str, diameter: float, depth: float, through: bool, hole_type: str, params_json: str):
    ht = (hole_type or "simple").strip().lower()
    if ht not in HOLE_TYPES:
        raise ValueError(f"hole_type должен быть одним из: {', '.join(HOLE_TYPES)}")
    pt = json.loads(at) if isinstance(at, str) else at
    if not (isinstance(pt, list) and len(pt) == 3 and all(isinstance(c, (int, float)) for c in pt)):
        raise ValueError("at должен быть JSON-точкой [x, y, z] на опорной грани (мм, СК детали).")
    if float(diameter) <= 0:
        raise ValueError("diameter должен быть > 0.")
    if not through and float(depth) <= 0:
        raise ValueError("depth должен быть > 0 (или задай through=True).")
    prm = json.loads(params_json) if params_json else {}
    if not isinstance(prm, dict):
        raise ValueError("params должен быть JSON-объектом.")
    return [float(c) for c in pt], float(diameter), float(depth), bool(through), ht, prm


def validate_pattern_args(kind: str, target: str, params_json: str):
    k = (kind or "").strip().lower()
    if k not in ("linear", "grid", "circular", "mirror"):
        raise ValueError("kind должен быть: linear | grid | circular | mirror")
    tgt_s = (target or "").strip()
    if not tgt_s:
        raise ValueError("target (имя или #индекс операции) обязателен.")
    if tgt_s.startswith("["):
        targets = json.loads(tgt_s)
        if not isinstance(targets, list) or not targets:
            raise ValueError("target JSON-список должен быть непустым.")
        targets = [str(t).strip() for t in targets]
    else:
        targets = [tgt_s]
    prm = json.loads(params_json) if params_json else {}
    if not isinstance(prm, dict):
        raise ValueError("params должен быть JSON-объектом.")
    return k, targets, prm


def validate_advanced_op_args(op: str, params_json: str):
    o = (op or "").strip().lower()
    valid = (
        "revolve_boss", "revolve_cut",
        "sweep_boss", "sweep_cut",
        "loft_boss", "loft_cut",
        "rib", "draft", "helix", "boolean",
    )
    if o not in valid:
        raise ValueError(f"op должен быть одним из: {', '.join(valid)}")
    prm = json.loads(params_json) if params_json else {}
    if not isinstance(prm, dict):
        raise ValueError("params должен быть JSON-объектом.")
    if o in ("revolve_boss", "revolve_cut", "rib") and "profile" not in prm:
        raise ValueError(f"Для op={o!r} требуется ключ 'profile' в params.")
    if o in ("sweep_boss", "sweep_cut") and ("profile" not in prm or "path" not in prm):
        raise ValueError(f"Для op={o!r} требуются ключи 'profile' и 'path' в params.")
    if o in ("loft_boss", "loft_cut") and len(prm.get("sections") or []) < 2:
        raise ValueError(f"Для op={o!r} требуется список 'sections' минимум из 2 сечений.")
    if o == "draft" and not (prm.get("faces") or []):
        raise ValueError("Для op='draft' требуется непустой список 'faces': [[x,y,z], ...].")
    if o == "boolean":
        bt = str(prm.get("type", "union")).strip().lower()
        if bt not in BOOLEAN_TYPES:
            raise ValueError(f"boolean type должен быть одним из: {', '.join(sorted(BOOLEAN_TYPES))}.")
    return o, prm


def register(mcp, srv):
    """Register extended 3D part tools on the FastMCP server."""

    @mcp.tool()
    def kompas_part_tree(document: str = "") -> str:
        """Дерево построения 3D-детали: операции, эскизы, вспомогательные плоскости/оси/точки и тела.
        Возвращает JSON с индексом (#i), именем, типом, статусом подавления (excluded) и ошибками.
        Используй индексы или имена из этого списка для kompas_manage_feature и kompas_pattern."""
        with srv.com_context():
            try:
                kompas, app7 = srv.get_typed_api()
                with srv._active_guard(app7):
                    err = srv._activate(app7, document)
                    if err:
                        return err
                    doc7, d3 = srv._active_3d(kompas, app7)
                    if doc7.DocumentType != 4:
                        return "Failed: нужна деталь (.m3d)."
                    part5 = kompas.ActiveDocument3D().GetPart(-1)
                    top7 = d3.TopPart
                    root_feat = CastTo(top7, "IFeature7")
                    subs = root_feat.SubFeatures(0, True, True)
                    if subs is None:
                        subs = []
                    elif not isinstance(subs, (list, tuple)):
                        subs = [subs]

                    items = []
                    for i, f in enumerate(subs):
                        try:
                            f7 = CastTo(f, "IFeature7")
                            items.append({
                                "index": f"#{i}",
                                "name": f7.Name or "",
                                "feature_type": int(f7.FeatureType),
                                "excluded": bool(f7.Excluded),
                                "valid": bool(f7.Valid),
                                "error": int(f7.ObjectError),
                            })
                        except Exception:
                            continue

                    bodies = []
                    bc = part5.BodyCollection()
                    for i in range(bc.GetCount()):
                        b = bc.GetByIndex(i)
                        ok, x1, y1, z1, x2, y2, z2 = b.GetGabarit(0., 0., 0., 0., 0., 0.)
                        bodies.append({
                            "index": i,
                            "solid": bool(b.IsSolid()),
                            "faces": b.FaceCollection().GetCount(),
                            "gabarit": [_round_pt([x1, y1, z1]), _round_pt([x2, y2, z2])] if ok else None,
                        })

                    return json.dumps({
                        "document": doc7.PathName or doc7.Name,
                        "features_count": len(items),
                        "features": items,
                        "bodies_count": len(bodies),
                        "bodies": bodies,
                    }, ensure_ascii=False)
            except Exception as e:
                return f"Failed: {srv.format_error(e)}"

    @mcp.tool()
    def kompas_topology(what: str = "all", document: str = "", max_items: int = 80) -> str:
        """Инспекция топологии конечных тел 3D-детали: тела, грани и рёбра (без эскизных кромок).
        what: all | bodies | faces | edges.
        Для каждой грани выдаёт тип (planar/cylinder/cone/sphere/torus/other), площадь, радиус,
        точку на грани и нормаль; для каждого ребра — тип (line/circle/arc/other), длину, концы
        и середину (point) — готовую координату [x,y,z] для kompas_feature, kompas_hole и kompas_shell."""
        w = (what or "all").strip().lower()
        if w not in ("all", "bodies", "faces", "edges"):
            return "Failed: what должен быть all | bodies | faces | edges."
        with srv.com_context():
            try:
                kompas, app7 = srv.get_typed_api()
                with srv._active_guard(app7):
                    err = srv._activate(app7, document)
                    if err:
                        return err
                    doc7, d3 = srv._active_3d(kompas, app7)
                    if doc7.DocumentType != 4:
                        return "Failed: нужна деталь (.m3d)."
                    part5 = kompas.ActiveDocument3D().GetPart(-1)
                    out = {"document": doc7.PathName or doc7.Name}

                    if w in ("all", "bodies"):
                        bc = part5.BodyCollection()
                        bodies = []
                        for i in range(bc.GetCount()):
                            b = bc.GetByIndex(i)
                            ok, x1, y1, z1, x2, y2, z2 = b.GetGabarit(0., 0., 0., 0., 0., 0.)
                            bodies.append({
                                "index": i,
                                "solid": bool(b.IsSolid()),
                                "faces": b.FaceCollection().GetCount(),
                                "bbox_min": _round_pt([x1, y1, z1]) if ok else None,
                                "bbox_max": _round_pt([x2, y2, z2]) if ok else None,
                            })
                        out["bodies"] = bodies

                    if w in ("all", "faces"):
                        fc = part5.EntityCollection(O3D_EXT["face"])
                        total_f = fc.GetCount()
                        faces = []
                        for i in range(min(total_f, max_items)):
                            ent = fc.GetByIndex(i)
                            fd = ent.GetDefinition()
                            if fd.IsPlanar():
                                kind = "planar"
                            elif fd.IsCylinder():
                                kind = "cylinder"
                            elif fd.IsCone():
                                kind = "cone"
                            elif fd.IsSphere():
                                kind = "sphere"
                            elif fd.IsTorus():
                                kind = "torus"
                            else:
                                kind = "other"
                            rec = {"index": i, "type": kind}
                            try:
                                rec["area_mm2"] = round(float(fd.GetArea(1)), 3)
                            except Exception:
                                pass
                            if kind == "cylinder":
                                try:
                                    ok_c, h, r = fd.GetCylinderParam(0.0, 0.0)
                                    if ok_c:
                                        rec["radius"] = round(float(r), 3)
                                        rec["height"] = round(float(h), 3)
                                except Exception:
                                    pass
                            try:
                                surf = fd.GetSurface()
                                umin, umax = surf.GetParamUMin(), surf.GetParamUMax()
                                vmin, vmax = surf.GetParamVMin(), surf.GetParamVMax()
                                um, vm = 0.5 * (umin + umax), 0.5 * (vmin + vmax)
                                ok_p, px, py, pz = surf.GetPoint(um, vm, 0., 0., 0.)
                                if ok_p:
                                    rec["point"] = _round_pt([px, py, pz])
                                ok_n, nx, ny, nz = surf.GetNormal(um, vm, 0., 0., 0.)
                                if ok_n:
                                    rec["normal"] = _round_pt([nx, ny, nz], 4)
                            except Exception:
                                pass
                            faces.append(rec)
                        out["faces_total"] = total_f
                        out["faces"] = faces

                    if w in ("all", "edges"):
                        ec = part5.EntityCollection(O3D_EXT["edge"])
                        total_e = ec.GetCount()
                        edges = []
                        seen = set()
                        for i in range(total_e):
                            if len(edges) >= max_items:
                                break
                            ent = ec.GetByIndex(i)
                            ed = ent.GetDefinition()
                            try:
                                if ed.sketchEdge:
                                    continue
                            except Exception:
                                pass
                            if ed.IsLineSeg():
                                kind = "line"
                            elif ed.IsCircle():
                                kind = "circle"
                            elif ed.IsArc():
                                kind = "arc"
                            elif ed.IsEllipse() or ed.IsEllipseArc():
                                kind = "ellipse"
                            else:
                                kind = "curve"
                            length = 0.0
                            try:
                                length = round(float(ed.GetLength(1)), 3)
                            except Exception:
                                pass
                            ends = []
                            for first in (True, False):
                                try:
                                    vx = ed.GetVertex(first)
                                    if vx is not None:
                                        ok_v, vx1, vy1, vz1 = vx.GetPoint(0., 0., 0.)
                                        if ok_v:
                                            ends.append(_round_pt([vx1, vy1, vz1]))
                                except Exception:
                                    pass
                            mid = None
                            try:
                                crv = ed.GetCurve3D()
                                tmin, tmax = crv.GetParamMin(), crv.GetParamMax()
                                ok_m, mx, my, mz = crv.GetPoint(0.5 * (tmin + tmax), 0., 0., 0.)
                                if ok_m:
                                    mid = _round_pt([mx, my, mz])
                            except Exception:
                                if len(ends) == 2:
                                    mid = _round_pt([(ends[0][k] + ends[1][k]) * 0.5 for k in range(3)])
                            sig = (kind, length, tuple(mid) if mid else ())
                            if sig in seen:
                                continue
                            seen.add(sig)
                            rec = {"index": i, "type": kind, "length": length}
                            if mid is not None:
                                rec["point"] = mid
                            if ends:
                                rec["ends"] = ends
                            edges.append(rec)
                        out["edges_total"] = total_e
                        out["edges"] = edges

                    return json.dumps(out, ensure_ascii=False)
            except Exception as e:
                return f"Failed: {srv.format_error(e)}"

    @mcp.tool()
    def kompas_manage_feature(action: str, target: str, new_name: str = "", document: str = "") -> str:
        """Управление элементом дерева 3D-детали (признаком, эскизом или вспомогательным объектом).
        action: suppress (подавить) | unsuppress (восстановить) | delete (удалить) | rename (переименовать).
        target: точное имя, уникальная подстрока или '#индекс' из kompas_part_tree.
        new_name: новое имя (только для action='rename').
        После изменения модель перестраивается, возвращается обновлённое число граней и габарит."""
        act = (action or "").strip().lower()
        if act not in ("suppress", "unsuppress", "delete", "rename"):
            return "Failed: action должен быть suppress | unsuppress | delete | rename."
        if act == "rename" and not (new_name or "").strip():
            return "Failed: для rename нужен непустой new_name."
        with srv.com_context():
            try:
                kompas, app7 = srv.get_typed_api()
                with srv._active_guard(app7):
                    err = srv._activate(app7, document)
                    if err:
                        return err
                    doc7, d3 = srv._active_3d(kompas, app7)
                    if doc7.DocumentType != 4:
                        return "Failed: нужна деталь (.m3d)."
                    doc5 = kompas.ActiveDocument3D()
                    part5 = doc5.GetPart(-1)
                    top7 = d3.TopPart
                    faces0 = part5.EntityCollection(6).GetCount()

                    feat = _find_feature_by_target(top7, target)
                    old_name = feat.Name
                    if act == "suppress":
                        feat.Excluded = True
                    elif act == "unsuppress":
                        feat.Excluded = False
                    elif act == "rename":
                        mo = CastTo(feat, "IModelObject")
                        mo.Name = new_name.strip()
                        try:
                            mo.Update()
                        except Exception:
                            pass
                    elif act == "delete":
                        feat.Delete()

                    doc5.RebuildDocument()
                    faces1 = part5.EntityCollection(6).GetCount()
                    ok_g, x1, y1, z1, x2, y2, z2 = part5.GetGabarit(0., 0., 0., 0., 0., 0., 0.)
                    res = {
                        "document": doc7.PathName or doc7.Name,
                        "action": act,
                        "target": old_name,
                        "faces": [faces0, faces1],
                        "gabarit": [_round_pt([x1, y1, z1]), _round_pt([x2, y2, z2])] if ok_g else None,
                    }
                    if act in ("suppress", "unsuppress"):
                        res["excluded"] = bool(feat.Excluded)
                    elif act == "rename":
                        res["new_name"] = feat.Name
                    return json.dumps(res, ensure_ascii=False)
            except Exception as e:
                return f"Failed: {srv.format_error(e)}"

    @mcp.tool()
    def kompas_aux_geometry(kind: str, params: str = "{}", document: str = "") -> str:
        """Создать вспомогательную 3D-геометрию в детали (плоскость, ось, точку).
        kind:
          - offset_plane: {"plane": "xoy"|[x,y,z]|"имя", "offset": 25.0, "name"?: "..."}
          - angle_plane:  {"plane": "xoy", "axis": "x"|"имя"|[x,y,z], "angle": 45.0, "name"?: "..."}
          - axis_2points: {"p1": [x1,y1,z1], "p2": [x2,y2,z2], "name"?: "..."}
          - axis_conic:   {"face": [x,y,z], "name"?: "..."}  (точка на цилиндрической/конической грани)
          - axis_edge:    {"edge": [x,y,z], "name"?: "..."}  (точка на прямолинейном ребре)
          - point:        {"xyz": [x,y,z], "name"?: "..."}"""
        try:
            k, prm = validate_aux_args(kind, params)
        except Exception as e:
            return f"Failed: {e}"
        with srv.com_context():
            try:
                kompas, app7 = srv.get_typed_api()
                with srv._active_guard(app7):
                    err = srv._activate(app7, document)
                    if err:
                        return err
                    doc7, d3 = srv._active_3d(kompas, app7)
                    if doc7.DocumentType != 4:
                        return "Failed: нужна деталь (.m3d)."
                    doc5 = kompas.ActiveDocument3D()
                    part5 = doc5.GetPart(-1)
                    top7 = d3.TopPart
                    created_name = ""

                    if k == "offset_plane":
                        base = _find_plane(part5, prm.get("plane", "xoy"))
                        off = float(prm.get("offset", 0.0))
                        ent = part5.NewEntity(O3D_EXT["plane_offset"])
                        d = ent.GetDefinition()
                        d.SetPlane(base)
                        d.direction = bool(off >= 0)
                        d.offset = abs(off)
                        if prm.get("name"):
                            ent.name = str(prm["name"])
                        if not ent.Create():
                            return "Failed: не удалось создать смещённую плоскость."
                        created_name = ent.name

                    elif k == "angle_plane":
                        base = _find_plane(part5, prm.get("plane", "xoy"))
                        ax = _find_axis(part5, prm.get("axis", "x"))
                        ang = float(prm.get("angle", 45.0))
                        ent = part5.NewEntity(O3D_EXT["plane_angle"])
                        d = ent.GetDefinition()
                        d.SetPlane(base)
                        d.SetAxis(ax)
                        d.angle = ang
                        if prm.get("name"):
                            ent.name = str(prm["name"])
                        if not ent.Create():
                            return "Failed: не удалось создать плоскость под углом."
                        created_name = ent.name

                    elif k == "point":
                        xyz = prm.get("xyz") or prm.get("point")
                        if not (isinstance(xyz, list) and len(xyz) == 3):
                            return "Failed: нужен xyz=[x, y, z]."
                        mc = CastTo(top7, "IModelContainer")
                        pt = mc.Points3D.Add()
                        pt.X, pt.Y, pt.Z = float(xyz[0]), float(xyz[1]), float(xyz[2])
                        if prm.get("name"):
                            pt.Name = str(prm["name"])
                        if not pt.Update():
                            _safe_delete_api7(pt)
                            return "Failed: не удалось создать 3D-точку."
                        created_name = pt.Name

                    elif k == "axis_2points":
                        p1, p2 = prm.get("p1"), prm.get("p2")
                        if not (isinstance(p1, list) and len(p1) == 3 and isinstance(p2, list) and len(p2) == 3):
                            return "Failed: нужны p1=[x,y,z] и p2=[x,y,z]."
                        mc = CastTo(top7, "IModelContainer")
                        pt1 = mc.Points3D.Add()
                        pt1.X, pt1.Y, pt1.Z = [float(c) for c in p1]
                        pt1.Update()
                        pt2 = mc.Points3D.Add()
                        pt2.X, pt2.Y, pt2.Z = [float(c) for c in p2]
                        pt2.Update()
                        aux = CastTo(top7, "IAuxiliaryGeomContainer")
                        ax = CastTo(aux.Axes3D.Add(O3D_EXT["axis_2points"]), "IAxis3DBy2Points")
                        ax.Point1 = pt1
                        ax.Point2 = pt2
                        if prm.get("name"):
                            ax.Name = str(prm["name"])
                        if not ax.Update():
                            _safe_delete_api7(ax)
                            _safe_delete_api7(pt1)
                            _safe_delete_api7(pt2)
                            return "Failed: не удалось создать ось по двум точкам."
                        created_name = ax.Name

                    elif k == "axis_conic":
                        fpt = prm.get("face")
                        if not (isinstance(fpt, list) and len(fpt) == 3):
                            return "Failed: нужен face=[x,y,z] на цилиндрической/конической грани."
                        face5 = _pick_entity_by_point(part5, O3D_EXT["face"], fpt)
                        ent = part5.NewEntity(O3D_EXT["axis_conic"])
                        d = ent.GetDefinition()
                        d.SetFace(face5)
                        if prm.get("name"):
                            ent.name = str(prm["name"])
                        if not ent.Create():
                            return "Failed: не удалось создать ось конической/цилиндрической поверхности."
                        created_name = ent.name

                    elif k == "axis_edge":
                        ept = prm.get("edge")
                        if not (isinstance(ept, list) and len(ept) == 3):
                            return "Failed: нужен edge=[x,y,z] на прямолинейном ребре."
                        edge5 = _pick_entity_by_point(part5, O3D_EXT["edge"], ept)
                        ent = part5.NewEntity(O3D_EXT["axis_edge"])
                        d = ent.GetDefinition()
                        d.SetEdge(edge5)
                        if prm.get("name"):
                            ent.name = str(prm["name"])
                        if not ent.Create():
                            return "Failed: не удалось создать ось по ребру."
                        created_name = ent.name

                    doc5.RebuildDocument()
                    return json.dumps({
                        "document": doc7.PathName or doc7.Name,
                        "kind": k,
                        "name": created_name,
                        "ok": True,
                    }, ensure_ascii=False)
            except Exception as e:
                return f"Failed: {srv.format_error(e)}"

    @mcp.tool()
    def kompas_hole(at: str, diameter: float, depth: float = 0.0, through: bool = False,
                    hole_type: str = "simple", params: str = "{}", document: str = "") -> str:
        """Создать родное 3D-отверстие КОМПАС (API7 IHole3D) на плоской грани детали.
        at: JSON-точка [x, y, z] в СК детали (мм) — центр отверстия на опорной плоской грани.
        diameter: диаметр отверстия (мм).
        depth: глубина (мм), игнорируется при through=True.
        through: True = сквозное отверстие, False = глухое на depth.
        hole_type: simple | counterbore (цековка) | countersunk (зенковка) | counterdrill (цековка+зенковка) | conic (коническое).
        params (JSON, опционально):
          - direction: bool (сменить направление сверления; если не задано — авто-инверсия при сверлении в воздух)
          - counterbore_d, counterbore_depth (для counterbore и counterdrill)
          - countersunk_d, countersunk_angle (для countersunk и counterdrill, угол в градусах, напр. 90)
          - cone_angle (для conic, угол конуса в градусах)
          - end_face: flat | conic — форма дна глухого отверстия (по умолчанию conic)
          - end_angle (угол конуса дна, град; по умолчанию 118 — как в диалоге
            отверстия КОМПАСа; перекрывает end_face). Плоское дно: end_face="flat"."""
        try:
            pt, dia, dep, thr, ht, prm = validate_hole_args(at, diameter, depth, through, hole_type, params)
        except Exception as e:
            return f"Failed: {e}"
        with srv.com_context():
            try:
                kompas, app7 = srv.get_typed_api()
                with srv._active_guard(app7):
                    err = srv._activate(app7, document)
                    if err:
                        return err
                    doc7, d3 = srv._active_3d(kompas, app7)
                    if doc7.DocumentType != 4:
                        return "Failed: нужна деталь (.m3d)."
                    doc5 = kompas.ActiveDocument3D()
                    part5 = doc5.GetPart(-1)
                    top7 = d3.TopPart

                    faces0 = part5.EntityCollection(6).GetCount()
                    mass0 = float(top7.Mass)

                    face5 = _pick_entity_by_point(part5, O3D_EXT["face"], pt)
                    face7 = kompas.TransferInterface(face5, 2, 0)  # ksAPI7Dual = 2
                    mc = CastTo(top7, "IModelContainer")

                    p3d = mc.Points3D.Add()
                    p3d.X, p3d.Y, p3d.Z = pt[0], pt[1], pt[2]
                    p3d.Update()

                    def _try_hole(reverse_dir: bool):
                        h = mc.Holes3D.Add()
                        h.HoleType = HOLE_TYPES[ht]
                        h.Diameter = dia
                        h.DepthType = 1 if thr else 0  # ksDTReachThrough=1, ksDTValue=0
                        if not thr:
                            h.Depth = dep
                        # Дно глухого отверстия задаём ЯВНО: если EndFaceType не
                        # тронуть, КОМПАС подставляет своё умолчание — конус 118°
                        # (проверено по массе: лишний объём πr²·(r/tg59°)/3).
                        etype, eangle = hole_end_face(prm)
                        h.EndFaceType = etype
                        h.EndFaceAngle = eangle
                        disp = CastTo(h, "IHoleDisposal")
                        disp.BaseSurface = face7
                        disp.AssociationVertex = p3d
                        disp.Direction = bool(reverse_dir)
                        disp.Perpendicular = True
                        hp = h.HoleParameters
                        if hp is not None:
                            if ht == "counterbore":
                                sf = CastTo(hp, "ISpotfacingHoleParameters")
                                if "counterbore_d" in prm:
                                    sf.SpotfacingDiameter = float(prm["counterbore_d"])
                                if "counterbore_depth" in prm:
                                    sf.SpotfacingDepth = float(prm["counterbore_depth"])
                            elif ht == "countersunk":
                                cs = CastTo(hp, "ICountersinkHoleParameters")
                                cs.CountersinkType = 0  # ksCTDiameterAngle
                                if "countersunk_d" in prm:
                                    cs.CountersinkDiameter = float(prm["countersunk_d"])
                                if "countersunk_angle" in prm:
                                    cs.CountersinkAngle = float(prm["countersunk_angle"])
                            elif ht == "counterdrill":
                                cd = CastTo(hp, "ICountersinkSpotfacingHoleParameters")
                                if "counterbore_d" in prm:
                                    cd.SpotfacingCountersinkDiameter = float(prm["counterbore_d"])
                                if "counterbore_depth" in prm:
                                    cd.SpotfacingDepth = float(prm["counterbore_depth"])
                                if "countersunk_angle" in prm:
                                    cd.CountersinkAngle = float(prm["countersunk_angle"])
                            elif ht == "conic":
                                cn = CastTo(hp, "IConicHoleParameters")
                                if "cone_angle" in prm:
                                    cn.ConicAngle = float(prm["cone_angle"])
                                if "conic_d" in prm:
                                    cn.ConicDiameter = float(prm["conic_d"])
                        ok = bool(h.Update())
                        doc5.RebuildDocument()
                        return h, ok

                    user_dir = prm.get("direction")
                    h_obj, ok = _try_hole(bool(user_dir) if user_dir is not None else False)
                    faces1 = part5.EntityCollection(6).GetCount()
                    mass1 = float(top7.Mass)

                    if user_dir is None and (not ok or (faces1 == faces0 and abs(mass1 - mass0) < 1e-6)):
                        _safe_delete_api7(h_obj)
                        h_obj, ok = _try_hole(True)
                        faces1 = part5.EntityCollection(6).GetCount()
                        mass1 = float(top7.Mass)

                    changed = (faces1 != faces0) or abs(mass1 - mass0) > 1e-6
                    res = {
                        "document": doc7.PathName or doc7.Name,
                        "hole_type": ht,
                        "name": getattr(h_obj, "Name", ""),
                        "at": pt,
                        "diameter": dia,
                        "depth": None if thr else dep,
                        "through": thr,
                        "created": ok,
                        "faces": [faces0, faces1],
                        "mass": [round(mass0, 4), round(mass1, 4)],
                    }
                    if not ok or not changed:
                        _safe_delete_api7(h_obj)
                        _safe_delete_api7(p3d)
                        doc5.RebuildDocument()
                        return "Failed: отверстие не изменило геометрию модели (проверь точку на грани и диаметр) — " + json.dumps(res, ensure_ascii=False)
                    return json.dumps(res, ensure_ascii=False)
            except Exception as e:
                return f"Failed: {srv.format_error(e)}"

    @mcp.tool()
    def kompas_shell(faces: str, thickness: float, outward: bool = False, document: str = "") -> str:
        """Создать тонкостенную оболочку 3D-детали (выборка внутреннего объёма с удалением указанных граней).
        faces: JSON-список точек [[x,y,z], ...] на удаляемых гранях (или "[]" для замкнутой полости).
        thickness: толщина стенки (мм, > 0).
        outward: False = толщина внутрь (по умолчанию), True = наружу."""
        try:
            pts = json.loads(faces) if faces else []
            if not isinstance(pts, list):
                raise ValueError("faces должен быть JSON-списком точек [[x,y,z], ...].")
            th = float(thickness)
            if th <= 0:
                raise ValueError("thickness должен быть > 0.")
        except Exception as e:
            return f"Failed: {e}"
        with srv.com_context():
            try:
                kompas, app7 = srv.get_typed_api()
                with srv._active_guard(app7):
                    err = srv._activate(app7, document)
                    if err:
                        return err
                    doc7, d3 = srv._active_3d(kompas, app7)
                    if doc7.DocumentType != 4:
                        return "Failed: нужна деталь (.m3d)."
                    doc5 = kompas.ActiveDocument3D()
                    part5 = doc5.GetPart(-1)
                    top7 = d3.TopPart

                    faces0 = part5.EntityCollection(6).GetCount()
                    mass0 = float(top7.Mass)

                    mc = CastTo(top7, "IModelContainer")
                    sh = mc.Shells.Add()
                    sh.ThinType = not bool(outward)  # True(1)=внутрь, False(0)=наружу
                    sh.Thickness = th
                    if pts:
                        f7_list = []
                        for p in pts:
                            f5 = _pick_entity_by_point(part5, O3D_EXT["face"], p)
                            f7_list.append(kompas.TransferInterface(f5, 2, 0))
                        sh.DeletedFaces = f7_list
                    ok = bool(sh.Update())
                    doc5.RebuildDocument()

                    faces1 = part5.EntityCollection(6).GetCount()
                    mass1 = float(top7.Mass)
                    changed = (faces1 != faces0) or abs(mass1 - mass0) > 1e-6
                    res = {
                        "document": doc7.PathName or doc7.Name,
                        "name": getattr(sh, "Name", ""),
                        "thickness": th,
                        "outward": bool(outward),
                        "removed_faces": len(pts),
                        "created": ok,
                        "faces": [faces0, faces1],
                        "mass": [round(mass0, 4), round(mass1, 4)],
                    }
                    if not ok or not changed:
                        _safe_delete_api7(sh)
                        doc5.RebuildDocument()
                        return "Failed: оболочка не построилась (возможно слишком большая толщина стенки) — " + json.dumps(res, ensure_ascii=False)
                    return json.dumps(res, ensure_ascii=False)
            except Exception as e:
                return f"Failed: {srv.format_error(e)}"

    @mcp.tool()
    def kompas_pattern(kind: str, target: str, params: str = "{}", document: str = "") -> str:
        """Создать 3D-массив (линейный, круговой или зеркальный) операции детали.
        kind: linear | grid | circular | mirror.
        target: имя или '#индекс' операции из kompas_part_tree (можно JSON-список имён для нескольких операций).
        params (JSON):
          - linear / grid: {"axis1": "x"|"y"|"z"|[x,y,z], "count1": 3, "step1": 20.0,
                            "axis2"?: "y", "count2"?: 2, "step2"?: 15.0}
          - circular:      {"axis": "z"|"x"|"y"|[x,y,z], "count": 6, "angle"?: 360.0, "full_circle"?: true}
                           full_circle=true всегда раскладывает по всему кругу (шаг 360/count),
                           переданный angle при этом игнорируется
          - mirror:        {"plane": "xoy"|"xoz"|"yoz"|"имя"|[x,y,z]}"""
        try:
            k, targets, prm = validate_pattern_args(kind, target, params)
        except Exception as e:
            return f"Failed: {e}"
        with srv.com_context():
            try:
                kompas, app7 = srv.get_typed_api()
                with srv._active_guard(app7):
                    err = srv._activate(app7, document)
                    if err:
                        return err
                    doc7, d3 = srv._active_3d(kompas, app7)
                    if doc7.DocumentType != 4:
                        return "Failed: нужна деталь (.m3d)."
                    doc5 = kompas.ActiveDocument3D()
                    part5 = doc5.GetPart(-1)
                    top7 = d3.TopPart

                    faces0 = part5.EntityCollection(6).GetCount()
                    mass0 = float(top7.Mass)

                    mc = CastTo(top7, "IModelContainer")
                    mc_all = mc.Objects(0)
                    if mc_all is None:
                        mc_all = []
                    elif not isinstance(mc_all, (list, tuple)):
                        mc_all = [mc_all]
                    by_name = {}
                    for o in mc_all:
                        try:
                            nm = (getattr(o, "Name", "") or "").strip().lower()
                            if nm:
                                by_name[nm] = o
                        except Exception:
                            continue

                    api7_ops = []
                    for t_item in targets:
                        f7 = _find_feature_by_target(top7, t_item)
                        nm_low = (f7.Name or "").strip().lower()
                        obj7 = by_name.get(nm_low)
                        if obj7 is None:
                            try:
                                obj7 = CastTo(f7, "IModelObject")
                            except Exception:
                                obj7 = f7
                        api7_ops.append(obj7)

                    pat = None
                    if k in ("linear", "grid"):
                        pat = CastTo(mc.FeaturePatterns.Add(O3D_EXT["mesh_copy"]), "ILinearPattern")
                        ax1_5 = _find_axis(part5, prm.get("axis1", prm.get("axis", "x")))
                        pat.Axis1 = kompas.TransferInterface(ax1_5, 2, 0)
                        pat.Count1 = int(prm.get("count1", prm.get("count", 2)))
                        pat.Step1 = float(prm.get("step1", prm.get("step", 20.0)))
                        user_dir1 = prm.get("direction1")
                        if user_dir1 is not None:
                            pat.Direction1 = bool(user_dir1)
                        if "axis2" in prm and int(prm.get("count2", 1)) > 1:
                            ax2_5 = _find_axis(part5, prm["axis2"])
                            pat.Axis2 = kompas.TransferInterface(ax2_5, 2, 0)
                            pat.Count2 = int(prm["count2"])
                            pat.Step2 = float(prm.get("step2", 20.0))
                            if "direction2" in prm:
                                pat.Direction2 = bool(prm["direction2"])
                        pat.InitialObjects = api7_ops
                        ok = bool(pat.Update())
                        doc5.RebuildDocument()
                        if user_dir1 is None and part5.EntityCollection(6).GetCount() == faces0 and abs(float(top7.Mass) - mass0) < 1e-6:
                            pat.Direction1 = not bool(pat.Direction1)
                            ok = bool(pat.Update())

                    elif k == "circular":
                        pat = CastTo(mc.FeaturePatterns.Add(O3D_EXT["circular_copy"]), "ICircularPattern")
                        ax_5 = _find_axis(part5, prm.get("axis", "z"))
                        pat.Axis = kompas.TransferInterface(ax_5, 2, 0)
                        cnt, ang, full = circular_params(prm)
                        pat.Count2 = cnt
                        pat.Step2 = ang
                        pat.BoundaryInstancesStepFactor2 = full
                        pat.InitialObjects = api7_ops
                        ok = bool(pat.Update())

                    elif k == "mirror":
                        pat = CastTo(mc.FeaturePatterns.Add(O3D_EXT["mirror"]), "IMirrorPattern")
                        pl_5 = _find_plane(part5, prm.get("plane", "yoz"))
                        pat.Plane = kompas.TransferInterface(pl_5, 2, 0)
                        pat.SaveInitialObjects = bool(prm.get("keep_original", True))
                        pat.InitialObjects = api7_ops
                        ok = bool(pat.Update())

                    doc5.RebuildDocument()
                    faces1 = part5.EntityCollection(6).GetCount()
                    mass1 = float(top7.Mass)
                    changed = (faces1 != faces0) or abs(mass1 - mass0) > 1e-6
                    res = {
                        "document": doc7.PathName or doc7.Name,
                        "kind": k,
                        "target": targets,
                        "name": getattr(pat, "Name", ""),
                        "created": ok,
                        "valid": bool(getattr(pat, "Valid", ok)),
                        "faces": [faces0, faces1],
                        "mass": [round(mass0, 4), round(mass1, 4)],
                    }
                    if not ok or not changed:
                        _safe_delete_api7(pat)
                        doc5.RebuildDocument()
                        return "Failed: массив не изменил модель — " + json.dumps(res, ensure_ascii=False)
                    return json.dumps(res, ensure_ascii=False)
            except Exception as e:
                return f"Failed: {srv.format_error(e)}"

    @mcp.tool()
    def kompas_advanced_op(op: str, params: str = "{}", document: str = "") -> str:
        """Продвинутые 3D-операции детали:
        - revolve_boss / revolve_cut: {"profile": [...], "plane"?: "xoy", "offset"?: 0, "angle"?: 360}
          ВНИМАНИЕ: в эскизе вращения обязательна осевая линия — добавь примитив
          {"axis": [x1, y1, x2, y2]} к profile, иначе КОМПАС построит пустую операцию
          (проверено: без оси base даёт 0 граней и массу 0; с осью труба r5..r10/h20 = 4712 мм3)
        - sweep_boss / sweep_cut:     {"profile": {...}|[...]|"Эскиз:1", "path": {...}|[...]|"Эскиз:2"}
        - loft_boss / loft_cut:       {"sections": [{"plane":"xoy","offset":0,"profile":[...]}, ...]}
        - rib:                        {"profile": [...], "plane"?: "xoz", "offset"?: 0, "thickness": 5.0, "symmetric"?: true}
        - draft:                      {"plane": "xoy", "faces": [[x,y,z],...], "angle": 5.0}
        - helix:                      {"plane"?: "xoy", "diameter": 20.0, "step": 4.0, "turns": 5, "right"?: true}
        - boolean:                    {"type": "union"|"subtract"|"intersect", "base_body": 0, "tool_bodies": [1]}"""
        try:
            o, prm = validate_advanced_op_args(op, params)
        except Exception as e:
            return f"Failed: {e}"

        def draw_fn(w, prof):
            return _draw_extended_profile(w, prof, srv._draw_profile)

        with srv.com_context():
            try:
                kompas, app7 = srv.get_typed_api()
                with srv._active_guard(app7):
                    err = srv._activate(app7, document)
                    if err:
                        return err
                    doc7, d3 = srv._active_3d(kompas, app7)
                    if doc7.DocumentType != 4:
                        return "Failed: нужна деталь (.m3d)."
                    doc5 = kompas.ActiveDocument3D()
                    part5 = doc5.GetPart(-1)
                    top7 = d3.TopPart

                    faces0 = part5.EntityCollection(6).GetCount()
                    bodies0 = part5.BodyCollection().GetCount()
                    mass0 = float(top7.Mass)
                    created_obj = None
                    is_api7_obj = False
                    ok = False

                    if o in ("revolve_boss", "revolve_cut"):
                        if revolve_needs_axis(prm["profile"]):
                            return ("Failed: для вращения в эскизе нужна осевая линия — добавь "
                                    'примитив {"axis": [x1, y1, x2, y2]} в profile (координаты в '
                                    "плоскости эскиза), иначе КОМПАС строит пустую операцию.")
                        sk = _find_sketch_entity(
                            part5,
                            {"plane": prm.get("plane", "xoy"), "offset": prm.get("offset", 0), "profile": prm["profile"]},
                            draw_fn,
                        )
                        if o == "revolve_boss":
                            o3d_id = O3D_EXT["base_rotated"] if bodies0 == 0 else O3D_EXT["boss_rotated"]
                        else:
                            o3d_id = O3D_EXT["cut_rotated"]
                        created_obj = part5.NewEntity(o3d_id)
                        d = created_obj.GetDefinition()
                        d.SetSketch(sk)
                        d.SetSideParam(True, float(prm.get("angle", 360.0)))
                        ok = bool(created_obj.Create())

                    elif o in ("sweep_boss", "sweep_cut"):
                        sk_prof = _find_sketch_entity(part5, prm["profile"], draw_fn, default_plane="xoy")
                        sk_path = _find_sketch_entity(part5, prm["path"], draw_fn, default_plane="xoz")
                        if o == "sweep_boss":
                            o3d_id = O3D_EXT["base_evolution"] if bodies0 == 0 else O3D_EXT["boss_evolution"]
                        else:
                            o3d_id = O3D_EXT["cut_evolution"]
                        created_obj = part5.NewEntity(o3d_id)
                        d = created_obj.GetDefinition()
                        d.SetSketch(sk_prof)
                        arr = d.PathPartArray()
                        arr.Add(sk_path)
                        ok = bool(created_obj.Create())

                    elif o in ("loft_boss", "loft_cut"):
                        sketches = [_find_sketch_entity(part5, s, draw_fn) for s in prm["sections"]]
                        if o == "loft_boss":
                            o3d_id = O3D_EXT["base_loft"] if bodies0 == 0 else O3D_EXT["boss_loft"]
                        else:
                            o3d_id = O3D_EXT["cut_loft"]
                        created_obj = part5.NewEntity(o3d_id)
                        d = created_obj.GetDefinition()
                        arr = d.Sketchs()
                        for sk in sketches:
                            arr.Add(sk)
                        ok = bool(created_obj.Create())

                    elif o == "rib":
                        sk = _find_sketch_entity(
                            part5,
                            {"plane": prm.get("plane", "xoz"), "offset": prm.get("offset", 0), "profile": prm["profile"]},
                            draw_fn,
                        )
                        created_obj = part5.NewEntity(O3D_EXT["rib"])
                        d = created_obj.GetDefinition()
                        d.SetSketch(sk)
                        th = float(prm.get("thickness", 5.0))
                        sym = bool(prm.get("symmetric", True))
                        d.SetThinParam(0 if sym else 1, th, th)
                        ok = bool(created_obj.Create())

                    elif o == "draft":
                        pl = _find_plane(part5, prm.get("plane", "xoy"))
                        created_obj = part5.NewEntity(O3D_EXT["incline"])
                        d = created_obj.GetDefinition()
                        d.SetPlane(pl)
                        d.angle = float(prm.get("angle", 5.0))
                        arr = d.FaceArray()
                        for pt in prm["faces"]:
                            arr.Add(_pick_entity_by_point(part5, O3D_EXT["face"], pt))
                        ok = bool(created_obj.Create())

                    elif o == "helix":
                        pl = _find_plane(part5, prm.get("plane", "xoy"))
                        created_obj = part5.NewEntity(O3D_EXT["cylindric_spiral"])
                        d = created_obj.GetDefinition()
                        d.SetPlane(pl)
                        d.diam = float(prm.get("diameter", 20.0))
                        d.step = float(prm.get("step", 5.0))
                        d.turn = float(prm.get("turns", 4.0))
                        d.buildMode = 0
                        d.buildDir = bool(prm.get("right", True))
                        if "center" in prm and len(prm["center"]) == 2:
                            d.SetLocation(float(prm["center"][0]), float(prm["center"][1]))
                        ok = bool(created_obj.Create())

                    elif o == "boolean":
                        btype = BOOLEAN_TYPES[str(prm.get("type", "union")).strip().lower()]
                        mc = CastTo(top7, "IModelContainer")
                        bc = part5.BodyCollection()
                        n_b = bc.GetCount()
                        base_idx = int(prm.get("base_body", 0))
                        tool_idxs = [int(i) for i in (prm.get("tool_bodies") if "tool_bodies" in prm else [1])]
                        if not tool_idxs or not (0 <= base_idx < n_b) or any(not (0 <= i < n_b) or i == base_idx for i in tool_idxs):
                            return f"Failed: некорректные индексы тел base={base_idx}, tools={tool_idxs} (всего тел: {n_b})."
                        b7_list = [kompas.TransferInterface(bc.GetByIndex(i), 2, 0) for i in range(n_b)]
                        bf = mc.Booleans.Add()
                        bf.BooleanType = btype
                        bf.BaseObject = b7_list[base_idx]
                        bf.ModifyObjects = [b7_list[i] for i in tool_idxs]
                        ok = bool(bf.Update())
                        created_obj = bf
                        is_api7_obj = True

                    doc5.RebuildDocument()
                    faces1 = part5.EntityCollection(6).GetCount()
                    bodies1 = part5.BodyCollection().GetCount()
                    mass1 = float(top7.Mass)
                    ok_g, x1, y1, z1, x2, y2, z2 = part5.GetGabarit(0., 0., 0., 0., 0., 0., 0.)

                    changed = (faces1 != faces0) or (bodies1 != bodies0) or abs(mass1 - mass0) > 1e-6
                    res = {
                        "document": doc7.PathName or doc7.Name,
                        "op": o,
                        "created": ok,
                        "faces": [faces0, faces1],
                        "bodies": [bodies0, bodies1],
                        "mass": [round(mass0, 4), round(mass1, 4)],
                        "gabarit": [_round_pt([x1, y1, z1]), _round_pt([x2, y2, z2])] if ok_g else None,
                    }
                    if not ok or (o != "helix" and not changed):
                        if is_api7_obj:
                            _safe_delete_api7(created_obj)
                        elif created_obj is not None:
                            try:
                                doc5.DeleteObject(created_obj)
                            except Exception:
                                pass
                        doc5.RebuildDocument()
                        return "Failed: операция не построилась или не изменила геометрию — " + json.dumps(res, ensure_ascii=False)
                    return json.dumps(res, ensure_ascii=False)
            except Exception as e:
                return f"Failed: {srv.format_error(e)}"

    @mcp.tool()
    def kompas_sketch(action: str, target: str = "", primitives: str = "[]",
                      document: str = "") -> str:
        """Эскизы детали: посмотреть, прочитать и ПРАВИТЬ существующий эскиз.

        action:
          - list:  все эскизы детали (имя, плоскость)
          - read:  содержимое эскиза `target`: число объектов, масса/грани модели
          - add:   добавить примитивы в эскиз `target` и перестроить модель
                   primitives — тот же JSON, что profile у kompas_shape:
                   [{"poly":[[x,y],...]}, {"circle":[x,y,r]}, {"line":[x1,y1,x2,y2]},
                    {"arc":[xc,yc,r,a1,a2]}, {"axis":[x1,y1,x2,y2]}, {"rect":[x1,y1,x2,y2]}]
          - clear: удалить все объекты эскиза `target`

        Правка идёт документированным путём ksSketchDefinition.BeginEdit() →
        ksDocument2D → EndEdit() (справка: kssketchdefinition_beginedit).
        После add/clear модель перестраивается, масса и число граней сверяются
        до/после; если эскиз не связан ни с одной операцией — это сообщается,
        а не выдаётся за успех."""
        act = (action or "").strip().lower()
        if act not in ("list", "read", "add", "clear"):
            return "Failed: action должен быть list | read | add | clear."
        try:
            prims = json.loads(primitives) if isinstance(primitives, str) else primitives
        except Exception as e:
            return f"Failed: primitives — не JSON: {e}"
        if act == "add" and not (isinstance(prims, list) and prims):
            return "Failed: для add нужен непустой список primitives."
        with srv.com_context():
            try:
                kompas, app7 = srv.get_typed_api()
                with srv._active_guard(app7):
                    err = srv._activate(app7, document)
                    if err:
                        return err
                    doc7, d3 = srv._active_3d(kompas, app7)
                    if doc7.DocumentType != 4:
                        return "Failed: нужна деталь (.m3d)."
                    doc5 = kompas.ActiveDocument3D()
                    part5 = doc5.GetPart(-1)
                    top7 = d3.TopPart
                    coll = part5.EntityCollection(O3D_EXT["sketch"])
                    doc_ref = doc7.PathName or doc7.Name

                    if act == "list":
                        items = []
                        for i in range(coll.GetCount()):
                            e = coll.GetByIndex(i)
                            plane = ""
                            try:
                                pl = e.GetDefinition().GetPlane()
                                plane = (getattr(pl, "name", "") or "")
                            except Exception:
                                pass
                            items.append({"index": i,
                                          "name": (getattr(e, "name", "") or "").strip(),
                                          "plane": plane})
                        return json.dumps({"document": doc_ref, "count": len(items),
                                           "sketches": items}, ensure_ascii=False)

                    if not target:
                        return ("Failed: укажи target — имя эскиза "
                                "(kompas_sketch action='list').")
                    sk = _find_sketch_entity(part5, target, srv._draw_profile)
                    sk_name = (getattr(sk, "name", "") or target)
                    sd = sk.GetDefinition()
                    m0 = float(top7.Mass)
                    f0 = part5.EntityCollection(O3D_EXT["face"]).GetCount()
                    n_before = n_after = None

                    if act == "clear":
                        # Перечислить объекты эскиза API5 не даёт (нет метода выдачи
                        # списка), ksDestroyObjects разрушает только составные объекты,
                        # ksDeleteObj(0) без выделения ничего не делает. Проверенный
                        # путь: удалить эскиз и создать пустой на той же плоскости
                        # (замер: DeleteObject=True, эскизов 0 -> 1, окон нет).
                        plane = sd.GetPlane()
                        keep_name = (getattr(sk, "name", "") or "Эскиз")
                        if not bool(doc5.DeleteObject(sk)):
                            return "Failed: не удалось удалить эскиз."
                        doc5.RebuildDocument()
                        ns = part5.NewEntity(O3D_EXT["sketch"])
                        nd = ns.GetDefinition()
                        nd.SetPlane(plane)
                        if not ns.Create():
                            return ("Failed: эскиз удалён, но новый пустой создать "
                                    "не удалось — деталь без эскиза.")
                        ns.name = keep_name
                        doc5.RebuildDocument()
                        m1 = float(top7.Mass)
                        invalid = []
                        try:
                            subs = CastTo(top7, "IFeature7").SubFeatures(0, True, True) or []
                            for f in subs:
                                f7 = CastTo(f, "IFeature7")
                                if not bool(f7.Valid):
                                    invalid.append(f7.Name)
                        except Exception:
                            pass
                        res = {"document": doc_ref, "action": "clear",
                               "sketch": keep_name, "recreated": True,
                               "mass": [round(m0, 3), round(m1, 3)],
                               "invalid_features": invalid}
                        if invalid:
                            res["warning"] = ("эскиз очищен; операции, которые его "
                                              "использовали, стали недействительными")
                        return json.dumps(res, ensure_ascii=False)

                    w = sd.BeginEdit()
                    try:
                        try:
                            n_before = int(w.ksGetViewObjCount(0))
                        except Exception:
                            pass
                        if act == "add":
                            _draw_extended_profile(w, prims, srv._draw_profile)
                        try:
                            n_after = int(w.ksGetViewObjCount(0))
                        except Exception:
                            pass
                    finally:
                        sd.EndEdit()

                    if act == "read":
                        return json.dumps({"document": doc_ref, "sketch": sk_name,
                                           "objects": n_before,
                                           "mass_g": round(m0, 3), "faces": f0},
                                          ensure_ascii=False)

                    doc5.RebuildDocument()
                    m1 = float(top7.Mass)
                    f1 = part5.EntityCollection(O3D_EXT["face"]).GetCount()
                    changed = (abs(m1 - m0) > 1e-6) or (f1 != f0)
                    res = {"document": doc_ref, "action": act, "sketch": sk_name,
                           "objects": [n_before, n_after],
                           "mass": [round(m0, 3), round(m1, 3)], "faces": [f0, f1],
                           "changed": changed}
                    if not changed:
                        res["warning"] = ("эскиз изменён, но модель не перестроилась — "
                                          "этот эскиз не связан ни с одной операцией")
                    return json.dumps(res, ensure_ascii=False)
            except Exception as e:
                return f"Failed: {srv.format_error(e)}"

    return [
        "kompas_part_tree",
        "kompas_topology",
        "kompas_manage_feature",
        "kompas_aux_geometry",
        "kompas_hole",
        "kompas_shell",
        "kompas_pattern",
        "kompas_advanced_op",
        "kompas_sketch",
    ]
