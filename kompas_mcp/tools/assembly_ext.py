# -*- coding: utf-8 -*-
"""Extended Assembly tools for KOMPAS-3D MCP server.

Adds capabilities missing from the base server:
- kompas_mate: list / create / set_param / delete assembly mate constraints
  (coincidence, concentric, parallel, perpendicular, distance, angle, tangent)
- kompas_assembly_ops: delete / replace / set_fixed / set_visibility / measure_gap / check_links
"""
import json
import os
from win32com.client import CastTo

MATE_TYPES = {
    "coincidence": 0,    # mc_Coincidence
    "parallel": 1,       # mc_Parallel
    "perpendicular": 2,  # mc_Perpendicular
    "tangent": 3,        # mc_Tangency
    "tangency": 3,
    "concentric": 4,     # mc_Concentric
    "distance": 5,       # mc_Distance
    "angle": 6,          # mc_Angle
    "in_place": 7,       # mc_InPlace
}
MATE_TYPE_NAMES = {v: k for k, v in MATE_TYPES.items()}


def gap_note(lmin: float, lmax: float, gap: float) -> str:
    """Пометка к measure_gap, когда КОМПАС не заполнил Lmax/Gap.

    Замер на двух пластинах 40x40x10 (зазор 30 мм): Lmin=30.0, Lmax=0, Gap=0.
    То есть Lmin — минимальное расстояние между телами, а Lmax/Gap КОМПАС
    оставляет нулями, когда тела не касаются и максимум не определён.
    Пользователь не должен принять gap=0 за «детали в контакте».
    """
    if lmax == 0 and gap == 0 and lmin != 0:
        return ("Lmax и Gap КОМПАС оставил нулями (максимум не определён, контакта нет) — "
                "зазор бери из lmin_mm")
    return ""


def validate_mate_args(action: str, params_json: str):
    act = (action or "").strip().lower()
    if act not in ("list", "create", "set_param", "delete"):
        raise ValueError("action должен быть: list | create | set_param | delete")
    prm = json.loads(params_json) if params_json else {}
    if not isinstance(prm, dict):
        raise ValueError("params должен быть JSON-объектом.")
    if act == "create":
        mt = str(prm.get("type", "")).strip().lower()
        if mt not in MATE_TYPES:
            raise ValueError(f"type должен быть одним из: {', '.join(MATE_TYPES)}")
    return act, prm


def validate_assembly_ops_args(action: str, target: str, params_json: str):
    act = (action or "").strip().lower()
    valid = ("delete", "replace", "set_fixed", "set_visibility", "measure_gap", "check_links")
    if act not in valid:
        raise ValueError(f"action должен быть одним из: {', '.join(valid)}")
    prm = json.loads(params_json) if params_json else {}
    if not isinstance(prm, dict):
        raise ValueError("params должен быть JSON-объектом.")
    if act in ("delete", "replace", "set_fixed", "set_visibility") and not (target or "").strip():
        raise ValueError(f"Для action={act!r} нужен target (имя или индекс компонента).")
    return act, (target or "").strip(), prm


def _find_top_part(top7, match: str):
    """Find a top-level component (IPart7) by exact name, substring, or '#index'."""
    parts = top7.Parts
    count = parts.Count
    m = match.strip()
    if m.startswith("#") and m[1:].isdigit():
        idx = int(m[1:])
        if 0 <= idx < count:
            return idx, CastTo(parts.Part(idx), "IPart7")
        raise ValueError(f"Индекс #{idx} вне диапазона (компонентов: {count}).")
    low = m.lower()
    exact, partial = [], []
    for i in range(count):
        p = CastTo(parts.Part(i), "IPart7")
        nm = (p.Name or "").strip()
        if nm.lower() == low:
            exact.append((i, p))
        elif low in nm.lower() or low in (p.FileName or "").lower():
            partial.append((i, p))
    if len(exact) == 1:
        return exact[0]
    if len(exact) > 1:
        raise ValueError(f"Найдено {len(exact)} компонентов с точным именем {match!r} (индексы: {[f'#{i}' for i, _ in exact[:10]]}). Укажи '#индекс'.")
    if len(partial) == 1:
        return partial[0]
    if len(partial) > 1:
        raise ValueError(f"Несколько компонентов подходят под {match!r}: {[p.Name for _, p in partial[:10]]}. Уточни имя или #индекс.")
    raise ValueError(f"Компонент {match!r} не найден среди компонентов верхнего уровня (всего {count}).")


def _resolve_mate_obj(kompas, doc5, top7, spec):
    """Resolve a mate reference object for a component:
    spec = {'part': 'name'|'#0', 'plane': 'xoy'|'xoz'|'yoz'} OR
           {'part': 'name'|'#0', 'face': [x, y, z]} (local part coords mm) OR
           {'part': 'name'|'#0', 'edge': [x, y, z]} (local part coords mm).
    Returns API7 object suitable for IMateConstraint3D.BaseObject1/2."""
    if not isinstance(spec, dict) or "part" not in spec:
        raise ValueError("Объект сопряжения должен быть dict с ключом 'part' и одним из 'plane'/'face'/'edge'.")
    idx, p7 = _find_top_part(top7, str(spec["part"]))
    p5 = doc5.GetPart(idx)
    if "plane" in spec:
        pl_map = {"xoy": 1, "xoz": 2, "yoz": 3}
        pl_name = str(spec["plane"]).strip().lower()
        if pl_name not in pl_map:
            raise ValueError("plane должен быть xoy | xoz | yoz.")
        ent5 = p5.GetDefaultEntity(pl_map[pl_name])
        return kompas.TransferInterface(ent5, 2, 0)
    if "face" in spec:
        x, y, z = [float(c) for c in spec["face"]]
        coll = p5.EntityCollection(6)
        coll.SelectByPoint(x, y, z)
        if coll.GetCount() == 0:
            raise ValueError(f"У компонента {p7.Name!r} нет грани в точке ({x}, {y}, {z}).")
        return kompas.TransferInterface(coll.First(), 2, 0)
    if "edge" in spec:
        x, y, z = [float(c) for c in spec["edge"]]
        coll = p5.EntityCollection(7)
        coll.SelectByPoint(x, y, z)
        if coll.GetCount() == 0:
            raise ValueError(f"У компонента {p7.Name!r} нет ребра в точке ({x}, {y}, {z}).")
        return kompas.TransferInterface(coll.First(), 2, 0)
    raise ValueError("Укажи 'plane', 'face' или 'edge' для объекта сопряжения.")


def register(mcp, srv):
    """Register extended assembly tools on the FastMCP server."""

    @mcp.tool()
    def kompas_mate(action: str, params: str = "{}", document: str = "") -> str:
        """Управление сопряжениями в сборке (.a3d).
        action:
          - list: список всех сопряжений сборки (индекс, имя, тип, значение, valid, fixed)
          - create: создать сопряжение:
              {"type": "coincidence"|"concentric"|"parallel"|"perpendicular"|"distance"|"angle"|"tangent",
               "obj1": {"part": "#0"|"имя", "plane": "xoy"|"face": [x,y,z]|"edge": [x,y,z]},
               "obj2": {"part": "#1"|"имя", "plane": "xoy"|"face": [x,y,z]|"edge": [x,y,z]},
               "value"?: 10.0 (для distance мм / angle град),
               "alignment"?: 0|1|2 (0=произвольно, 1=сонаправлено, 2=противоположно),
               "fixed"?: 0|1|2}
          - set_param: {"target": "#0"|"имя", "value": 15.0}
          - delete:    {"target": "#0"|"имя"}"""
        try:
            act, prm = validate_mate_args(action, params)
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
                    if doc7.DocumentType != 5:
                        return "Failed: нужна сборка (.a3d)."
                    doc5 = kompas.ActiveDocument3D()
                    top7 = d3.TopPart
                    mates = top7.MateConstraints

                    if act == "list":
                        rows = []
                        for i in range(mates.Count):
                            m = CastTo(mates.MateConstraint3D(i), "IMateConstraint3D")
                            rows.append({
                                "index": f"#{i}",
                                "name": m.Name or "",
                                "type": MATE_TYPE_NAMES.get(int(m.ConstraintType), str(m.ConstraintType)),
                                "value": round(float(m.ParamValue), 4) if m.ConstraintType in (5, 6) else None,
                                "alignment": int(m.Alignment),
                                "fixed": int(m.Fixed),
                                "valid": bool(m.Valid),
                            })
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "count": len(rows),
                            "mates": rows,
                        }, ensure_ascii=False)

                    if act == "create":
                        mt = MATE_TYPES[str(prm["type"]).strip().lower()]
                        o1 = _resolve_mate_obj(kompas, doc5, top7, prm.get("obj1"))
                        o2 = _resolve_mate_obj(kompas, doc5, top7, prm.get("obj2"))
                        m = CastTo(mates.Add(mt), "IMateConstraint3D")
                        m.BaseObject1 = o1
                        m.BaseObject2 = o2
                        if "alignment" in prm:
                            m.Alignment = int(prm["alignment"])
                        if "fixed" in prm:
                            m.Fixed = int(prm["fixed"])
                        if mt in (5, 6) and "value" in prm:
                            m.ParamValue = float(prm["value"])
                        ok = bool(m.Update())
                        doc5.RebuildDocument()
                        valid = bool(m.Valid)
                        res = {
                            "document": doc7.PathName or doc7.Name,
                            "name": m.Name,
                            "type": prm["type"],
                            "updated": ok,
                            "valid": valid,
                            "value": round(float(m.ParamValue), 4) if mt in (5, 6) else None,
                        }
                        if not ok or not valid:
                            try:
                                CastTo(m, "IFeature7").Delete()
                            except Exception:
                                try:
                                    doc5.DeleteObject(kompas.TransferInterface(m, 1, 0))
                                except Exception:
                                    pass
                            doc5.RebuildDocument()
                            return "Failed: сопряжение не валидно и удалено (проверь объекты и тип) — " + json.dumps(res, ensure_ascii=False)
                        return json.dumps(res, ensure_ascii=False)

                    # Find target mate for set_param / delete
                    tgt = str(prm.get("target", "")).strip()
                    if not tgt:
                        return "Failed: укажи target ('#0' или имя сопряжения)."
                    found_m = None
                    if tgt.startswith("#") and tgt[1:].isdigit():
                        idx = int(tgt[1:])
                        if 0 <= idx < mates.Count:
                            found_m = CastTo(mates.MateConstraint3D(idx), "IMateConstraint3D")
                    else:
                        for i in range(mates.Count):
                            cand = CastTo(mates.MateConstraint3D(i), "IMateConstraint3D")
                            if (cand.Name or "").strip().lower() == tgt.lower():
                                found_m = cand
                                break
                    if found_m is None:
                        return f"Failed: сопряжение {tgt!r} не найдено."

                    if act == "set_param":
                        if "value" not in prm:
                            return "Failed: укажи value."
                        found_m.ParamValue = float(prm["value"])
                        ok = bool(found_m.Update())
                        doc5.RebuildDocument()
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "name": found_m.Name,
                            "updated": ok,
                            "valid": bool(found_m.Valid),
                            "value": round(float(found_m.ParamValue), 4),
                        }, ensure_ascii=False)

                    if act == "delete":
                        nm = found_m.Name
                        try:
                            CastTo(found_m, "IFeature7").Delete()
                        except Exception:
                            ent5 = kompas.TransferInterface(found_m, 1, 0)
                            doc5.DeleteObject(ent5)
                        doc5.RebuildDocument()
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "deleted": nm,
                            "remaining_mates": mates.Count,
                        }, ensure_ascii=False)
            except Exception as e:
                return f"Failed: {srv.format_error(e)}"

    @mcp.tool()
    def kompas_assembly_ops(action: str, target: str = "", params: str = "{}", document: str = "") -> str:
        """Расширенные операции со сборкой (.a3d):
        - delete:         удалить компонент верхнего уровня (target = имя или '#индекс')
        - replace:        заменить файл-источник компонента с сохранением положения: params={"file": "C:\\...\\new.m3d"}
        - set_fixed:      зафиксировать/освободить компонент: params={"fixed": true|false}
        - set_visibility: скрыть/показать компонент: params={"hidden": true|false}
        - measure_gap:    измерить минимальное расстояние (зазор) и угол между двумя компонентами:
                          params={"part1": "#0"|"имя1", "part2": "#1"|"имя2"}
        - check_links:    проверить внешние ссылки всех компонентов сборки (существуют ли файлы на диске)."""
        try:
            act, tgt, prm = validate_assembly_ops_args(action, target, params)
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
                    if doc7.DocumentType != 5:
                        return "Failed: нужна сборка (.a3d)."
                    doc5 = kompas.ActiveDocument3D()
                    top7 = d3.TopPart

                    if act == "check_links":
                        ok_links, missing = [], []
                        def walk(parts):
                            for i in range(parts.Count):
                                p = CastTo(parts.Part(i), "IPart7")
                                fn = p.FileName or ""
                                if fn:
                                    rec = {"name": p.Name, "file": fn}
                                    if os.path.isfile(fn):
                                        ok_links.append(rec)
                                    else:
                                        missing.append(rec)
                                if not p.Detail:
                                    walk(p.Parts)
                        walk(top7.Parts)
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "ok_count": len(ok_links),
                            "missing_count": len(missing),
                            "missing": missing,
                        }, ensure_ascii=False)

                    if act == "measure_gap":
                        p1_spec = prm.get("part1") or tgt
                        p2_spec = prm.get("part2")
                        if not p1_spec or not p2_spec:
                            return "Failed: measure_gap требует part1 и part2 в params."
                        _, p1 = _find_top_part(top7, str(p1_spec))
                        _, p2 = _find_top_part(top7, str(p2_spec))
                        meas = CastTo(top7.Measurement3D, "IMeasurement3D")
                        meas.Object1 = p1
                        meas.Object2 = p2
                        ok = bool(meas.Calculate())
                        if not ok:
                            return "Failed: IMeasurement3D.Calculate() не смог вычислить расстояние."
                        res = {
                            "document": doc7.PathName or doc7.Name,
                            "part1": p1.Name,
                            "part2": p2.Name,
                            "lmin_mm": round(float(meas.Lmin), 4),
                            "lmax_mm": round(float(meas.Lmax), 4),
                            "gap_mm": round(float(meas.Gap), 4),
                            "angle_valid": bool(meas.IsAngleValid),
                            "angle_deg": round(float(meas.Angle), 4) if meas.IsAngleValid else None,
                        }
                        note = gap_note(res["lmin_mm"], res["lmax_mm"], res["gap_mm"])
                        if note:
                            res["note"] = note
                        return json.dumps(res, ensure_ascii=False)

                    idx, p7 = _find_top_part(top7, tgt)
                    p5 = doc5.GetPart(idx)

                    if act == "delete":
                        nm = p7.Name
                        cnt0 = top7.Parts.Count
                        doc5.DeleteObject(p5)
                        doc5.RebuildDocument()
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "deleted": nm,
                            "components": [cnt0, top7.Parts.Count],
                        }, ensure_ascii=False)

                    if act == "replace":
                        raw_file = str(prm.get("file", "")).strip()
                        if not raw_file:
                            return "Failed: укажи file в params."
                        new_file = os.path.abspath(raw_file)
                        if not os.path.isfile(new_file):
                            return f"Failed: файл замены не найден: {new_file}"
                        old_file = p7.FileName
                        p5.fileName = new_file
                        p5.Update()
                        doc5.RebuildDocument()
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "component": p7.Name,
                            "old_file": old_file,
                            "new_file": p7.FileName,
                        }, ensure_ascii=False)

                    if act == "set_fixed":
                        val = bool(prm.get("fixed", True))
                        p7.Fixed = val
                        p7.Update()
                        doc5.RebuildDocument()
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "component": p7.Name,
                            "fixed": bool(p7.Fixed),
                        }, ensure_ascii=False)

                    if act == "set_visibility":
                        val = bool(prm.get("hidden", True))
                        p7.Hidden = val
                        p7.Update()
                        doc5.RebuildDocument()
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "component": p7.Name,
                            "hidden": bool(p7.Hidden),
                        }, ensure_ascii=False)
            except Exception as e:
                return f"Failed: {srv.format_error(e)}"

    return ["kompas_mate", "kompas_assembly_ops"]
