# -*- coding: utf-8 -*-
"""Sheet Metal & Specifications / BOM export tools for KOMPAS-3D MCP server.

Adds capabilities missing from the base server:
- kompas_sheet_metal: info, create_body, create_bend, set_unfold, export_flat_dxf
- kompas_specification: list (model spec or .spw), add_row, edit_row, delete_row, export_bom (csv/json)
"""
import csv
import json
import os
from win32com.client import CastTo

from ext_draw2d import export_2d_silent
from ext_part import _draw_extended_profile, _find_sketch_entity, _pick_entity_by_point, O3D_EXT

SPEC_COLS = {
    "format": 1,
    "zone": 2,
    "position": 3,
    "marking": 4,
    "name": 5,
    "quantity": 6,
    "note": 7,
    "mass": 8,
    "material": 9,
}

SHEET_METAL_ACTIONS = ("info", "create_body", "create_bend", "set_unfold", "export_flat_dxf")
SPEC_ACTIONS = ("list", "add_row", "edit_row", "delete_row", "export_bom")


def validate_sheet_metal_args(action: str, params_json: str):
    act = (action or "").strip().lower()
    if act not in SHEET_METAL_ACTIONS:
        raise ValueError(f"action должен быть одним из: {', '.join(SHEET_METAL_ACTIONS)}")
    prm = json.loads(params_json) if params_json else {}
    if not isinstance(prm, dict):
        raise ValueError("params должен быть JSON-объектом.")
    return act, prm


def validate_spec_args(action: str, params_json: str):
    act = (action or "").strip().lower()
    if act not in SPEC_ACTIONS:
        raise ValueError(f"action должен быть одним из: {', '.join(SPEC_ACTIONS)}")
    prm = json.loads(params_json) if params_json else {}
    if not isinstance(prm, dict):
        raise ValueError("params должен быть JSON-объектом.")
    return act, prm


def _read_spec_row(obj):
    row = {
        "unique_number": int(getattr(obj, "UniqueNumber", 0)),
        "section": int(getattr(obj, "Section", 0)),
    }
    cols = obj.Columns
    for key, col_type in SPEC_COLS.items():
        try:
            col = cols.Column(col_type, 1, 0)
            if col is not None and col.Text is not None:
                val = (col.Text.Str or "").strip()
                if val:
                    row[key] = val
        except Exception:
            pass
    return row


def _write_spec_cols(obj, prm: dict):
    cols = obj.Columns
    written = []
    for key, col_type in SPEC_COLS.items():
        if key in prm and prm[key] is not None:
            try:
                col = cols.Column(col_type, 1, 0)
                if col is not None and col.Text is not None:
                    col.Text.Str = str(prm[key])
                    written.append(key)
            except Exception:
                pass
    return written


def register(mcp, srv):
    """Register sheet metal and specification tools."""

    @mcp.tool()
    def kompas_sheet_metal(action: str, params: str = "{}", document: str = "") -> str:
        """Работа с листовым металлом в 3D-детали (.m3d):
        - info:            состояние листового тела (толщина, радиус, число сгибов, статус развёртки)
        - create_body:     создать листовое тело из эскиза:
                           {"profile": [...], "plane"?: "xoy", "offset"?: 0,
                            "thickness": 2.0, "radius"?: 2.0, "k_factor"?: 0.4}
        - create_bend:     создать сгиб по ребру листового тела:
                           {"edge": [x,y,z], "length": 30.0, "angle"?: 90.0, "radius"?: 2.0, "direction"?: true}
        - set_unfold:      развернуть или согнуть обратно: {"unfold": true|false}
        - export_flat_dxf: выгрузить развёртку листовой детали в DXF:
                           {"path": "C:\\...\\flat.dxf"} (деталь должна быть сохранена на диске)"""
        try:
            act, prm = validate_sheet_metal_args(action, params)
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
                    smc = CastTo(top7, "ISheetMetalContainer")

                    if act == "info":
                        bodies = []
                        smb = smc.SheetMetalBodies
                        for i in range(smb.Count):
                            b = CastTo(smb.SheetMetalBody(i), "ISheetMetalBody")
                            bodies.append({
                                "index": i,
                                "name": b.Name or "",
                                "thickness": round(float(b.Thickness), 4),
                                "radius": round(float(b.Radius), 4),
                                "k_factor": round(float(b.BendCoefficient), 4),
                                "valid": bool(b.Valid),
                            })
                        bends_count = smc.SheetMetalBends.Count
                        unfold_info = {}
                        try:
                            up = smc.SheetMetalBendUnfoldParameters
                            if up is not None:
                                unfold_info = {
                                    "is_created": bool(up.IsCreated),
                                    "unfold": bool(up.Unfold),
                                }
                        except Exception:
                            pass
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "bodies": bodies,
                            "bends_count": bends_count,
                            "unfold": unfold_info,
                        }, ensure_ascii=False)

                    if act == "create_body":
                        if "profile" not in prm:
                            return "Failed: create_body требует 'profile' в params."
                        sk5 = _find_sketch_entity(
                            part5,
                            {"plane": prm.get("plane", "xoy"), "offset": prm.get("offset", 0), "profile": prm["profile"]},
                            draw_fn,
                        )
                        sk7 = kompas.TransferInterface(sk5, 2, 0)
                        body = CastTo(smc.SheetMetalBodies.Add(), "ISheetMetalBody")
                        body.Profile = sk7
                        th = float(prm.get("thickness", 2.0))
                        if th <= 0:
                            return "Failed: thickness должен быть > 0."
                        body.Thickness = th
                        body.Radius = float(prm.get("radius", th))
                        body.BendCoefficient = float(prm.get("k_factor", 0.4))
                        # ksDirectionTypeEnum: 0=dtNormal, 1=dtReverse, 2=dtBoth, 3=dtMiddlePlane
                        dir_val = prm.get("direction", 0)
                        if isinstance(dir_val, bool):
                            dir_val = 0 if dir_val else 1
                        body.Direction = int(dir_val)
                        ok = bool(body.Update())
                        doc5.RebuildDocument()
                        ok_g, x1, y1, z1, x2, y2, z2 = part5.GetGabarit(0., 0., 0., 0., 0., 0., 0.)
                        res = {
                            "document": doc7.PathName or doc7.Name,
                            "name": body.Name,
                            "thickness": float(body.Thickness),
                            "radius": float(body.Radius),
                            "created": ok,
                            "valid": bool(body.Valid),
                            "gabarit": [[round(x1, 3), round(y1, 3), round(z1, 3)],
                                        [round(x2, 3), round(y2, 3), round(z2, 3)]] if ok_g else None,
                        }
                        if not ok or not body.Valid:
                            try:
                                CastTo(body, "IFeature7").Delete()
                                doc5.RebuildDocument()
                            except Exception:
                                pass
                            return "Failed: листовое тело не построилось — " + json.dumps(res, ensure_ascii=False)
                        return json.dumps(res, ensure_ascii=False)

                    if act == "create_bend":
                        ept = prm.get("edge")
                        if not (isinstance(ept, list) and len(ept) == 3):
                            return "Failed: create_bend требует edge=[x, y, z] на ребре листового тела."
                        edge5 = _pick_entity_by_point(part5, O3D_EXT["edge"], ept)
                        edge7 = kompas.TransferInterface(edge5, 2, 0)
                        faces0 = part5.EntityCollection(6).GetCount()
                        bend = CastTo(smc.SheetMetalBends.Add(), "ISheetMetalBend")
                        bend.BendObject = edge7
                        bend.Length = float(prm.get("length", 25.0))
                        bend.Angle = float(prm.get("angle", 90.0))
                        if "radius" in prm:
                            bend.Radius = float(prm["radius"])
                        bend.Direction = bool(prm.get("direction", True))
                        ok = bool(bend.Update())
                        doc5.RebuildDocument()
                        faces1 = part5.EntityCollection(6).GetCount()
                        res = {
                            "document": doc7.PathName or doc7.Name,
                            "name": bend.Name,
                            "length": float(bend.Length),
                            "angle": float(bend.Angle),
                            "created": ok,
                            "valid": bool(bend.Valid),
                            "faces": [faces0, faces1],
                        }
                        if not ok or not bend.Valid or faces1 == faces0:
                            try:
                                CastTo(bend, "IFeature7").Delete()
                                doc5.RebuildDocument()
                            except Exception:
                                pass
                            return "Failed: сгиб не построился — " + json.dumps(res, ensure_ascii=False)
                        return json.dumps(res, ensure_ascii=False)

                    def _largest_planar_face7():
                        fc = part5.EntityCollection(6)
                        best_ent, best_area = None, -1.0
                        for i in range(fc.GetCount()):
                            ent = fc.GetByIndex(i)
                            fd = ent.GetDefinition()
                            if fd.IsPlanar():
                                try:
                                    ar = float(fd.GetArea(1))
                                except Exception:
                                    ar = 0.0
                                if ar > best_area:
                                    best_area, best_ent = ar, ent
                        if best_ent is None:
                            return None
                        return kompas.TransferInterface(best_ent, 2, 0)

                    if act == "set_unfold":
                        unfold = bool(prm.get("unfold", True))
                        up = smc.SheetMetalBendUnfoldParameters
                        if up is None:
                            return "Failed: у детали нет параметров развёртки листового тела."
                        if not up.IsCreated or "fixed_face" in prm:
                            if "fixed_face" in prm and isinstance(prm["fixed_face"], list):
                                f5 = _pick_entity_by_point(part5, O3D_EXT["face"], prm["fixed_face"])
                                f7 = kompas.TransferInterface(f5, 2, 0)
                            else:
                                f7 = _largest_planar_face7()
                            if f7 is None:
                                return "Failed: не найдена опорная плоская грань для развёртки."
                            up.FixedFaces = [f7]
                            up.UnfoldPlane = f7
                        up.Unfold = unfold
                        up.UpdateParam()
                        doc5.RebuildDocument()
                        actual_unfold = bool(up.Unfold)
                        ok_g, x1, y1, z1, x2, y2, z2 = part5.GetGabarit(0., 0., 0., 0., 0., 0., 0.)
                        res = {
                            "document": doc7.PathName or doc7.Name,
                            "unfold": actual_unfold,
                            "is_created": bool(up.IsCreated),
                            "matched": actual_unfold == unfold,
                            "gabarit": [[round(x1, 3), round(y1, 3), round(z1, 3)],
                                        [round(x2, 3), round(y2, 3), round(z2, 3)]] if ok_g else None,
                        }
                        if actual_unfold != unfold:
                            return "Failed: состояние развёртки не изменилось — " + json.dumps(res, ensure_ascii=False)
                        return json.dumps(res, ensure_ascii=False)

                    if act == "export_flat_dxf":
                        raw_path = str(prm.get("path", "")).strip()
                        if not raw_path or not raw_path.lower().endswith(".dxf"):
                            return "Failed: path должен быть непустым и заканчиваться на .dxf."
                        out_path = os.path.abspath(raw_path)
                        model_path = doc7.PathName
                        if not model_path or not os.path.isfile(model_path):
                            return "Failed: сначала сохрани листовую деталь (.m3d) на диск через kompas_save_document."
                        os.makedirs(os.path.dirname(out_path), exist_ok=True)
                        up = smc.SheetMetalBendUnfoldParameters
                        prev_unfold = bool(up.Unfold) if up is not None else False
                        if up is not None and not prev_unfold:
                            if not up.IsCreated:
                                f7 = _largest_planar_face7()
                                if f7 is not None:
                                    up.FixedFaces = [f7]
                                    up.UnfoldPlane = f7
                            up.Unfold = True
                            up.UpdateParam()
                            doc5.RebuildDocument()
                            doc7.Save()
                        prev_hide = getattr(app7, "HideMessage", 0)
                        try:
                            app7.HideMessage = 1
                        except Exception:
                            pass
                        tmp_doc = app7.Documents.Add(1, False)
                        try:
                            td2 = CastTo(tmp_doc, "IKompasDocument2D")
                            views = td2.ViewsAndLayersManager.Views
                            views.AddStandartViews(model_path, "Развертка", [1], 100.0, 150.0, 1.0, 20.0, 20.0)
                            # Explicitly set ProjectionName on every associative view (vt_Arbitrary=2, vt_Standart=3, vt_Projected=4)
                            for vi in range(views.Count):
                                vv = CastTo(views.View(vi), "IView")
                                if int(vv.Number) > 0:
                                    try:
                                        av = CastTo(vv, "IAssociationView")
                                        av.ProjectionName = "Развертка"
                                        av.Update()
                                    except Exception:
                                        pass
                            CastTo(tmp_doc, "IKompasDocument2D1").RebuildDocument()
                            tmp_doc5 = kompas.ActiveDocument2D()
                            ok_save = export_2d_silent(app7, tmp_doc, out_path, doc5=tmp_doc5)
                        finally:
                            tmp_doc.Close(0)
                            try:
                                app7.HideMessage = prev_hide
                            except Exception:
                                pass
                            if up is not None and not prev_unfold:
                                up.Unfold = False
                                up.UpdateParam()
                                doc5.RebuildDocument()
                        return json.dumps({
                            "document": model_path,
                            "dxf_path": out_path,
                            "exists": os.path.isfile(out_path),
                            "size_bytes": os.path.getsize(out_path) if os.path.isfile(out_path) else 0,
                            "ok": ok_save and os.path.isfile(out_path),
                        }, ensure_ascii=False)
            except Exception as e:
                return f"Failed: {srv.format_error(e)}"

    @mcp.tool()
    def kompas_specification(action: str, params: str = "{}", document: str = "") -> str:
        """Работа со спецификациями КОМПАС (модель .m3d/.a3d, чертёж .cdw, документ-спецификация .spw)
        и экспорт BOM сборки:
        - list:       прочитать строки родной спецификации активного документа
        - add_row:    добавить строку спецификации:
                      {"section": 20 (напр. 5=Документация, 15=Сборочные единицы, 20=Детали, 25=Стандартные изделия, 30=Прочие),
                       "marking"?: "АБВГ.001", "name": "Втулка", "quantity"?: 2, "note"?: "", "format"?: "А4"}
        - edit_row:   изменить строку по unique_number или index:
                      {"unique_number": 12345 | "index": 0, "name"?: "...", "marking"?: "...", "quantity"?: 4}
        - delete_row: удалить строку по unique_number или index: {"unique_number": 12345 | "index": 0}
        - export_bom: выгрузить состав сборки (BOM) в .csv или .json:
                      {"path": "C:\\...\\bom.csv" | ".json", "flat"?: false}"""
        try:
            act, prm = validate_spec_args(action, params)
        except Exception as e:
            return f"Failed: {e}"

        with srv.com_context():
            try:
                kompas, app7 = srv.get_typed_api()
                with srv._active_guard(app7):
                    err = srv._activate(app7, document)
                    if err:
                        return err
                    doc7 = app7.ActiveDocument
                    if doc7 is None:
                        return "Failed: нет активного документа."

                    if act == "export_bom":
                        raw_path = str(prm.get("path", "")).strip()
                        if not raw_path:
                            return "Failed: укажи path (.csv или .json) для export_bom."
                        out_path = os.path.abspath(raw_path)
                        ext = os.path.splitext(out_path)[1].lower()
                        if ext not in (".csv", ".json"):
                            return "Failed: export_bom поддерживает только расширения .csv и .json."
                        bom_raw = srv._unwrapped("kompas_bom")(document=document, flat=bool(prm.get("flat", False)))
                        if bom_raw.startswith("Failed"):
                            return bom_raw
                        bom_data = json.loads(bom_raw)
                        os.makedirs(os.path.dirname(out_path), exist_ok=True)
                        if ext == ".json":
                            with open(out_path, "w", encoding="utf-8") as f:
                                json.dump(bom_data, f, ensure_ascii=False, indent=2)
                        else:
                            rows = bom_data.get("rows", [])
                            fieldnames = ["kind", "name", "marking", "material", "qty", "mass_g", "file"]
                            with open(out_path, "w", encoding="utf-8-sig", newline="") as f:
                                w = csv.DictWriter(f, fieldnames=fieldnames, extrasaction="ignore")
                                w.writeheader()
                                for r in rows:
                                    w.writerow(r)
                        return json.dumps({
                            "document": bom_data.get("document"),
                            "path": out_path,
                            "rows": len(bom_data.get("rows", [])),
                            "size_bytes": os.path.getsize(out_path),
                            "ok": True,
                        }, ensure_ascii=False)

                    descs = doc7.SpecificationDescriptions
                    desc = descs.Active if descs is not None else None
                    if desc is None:
                        if act == "list":
                            return json.dumps({
                                "document": doc7.PathName or doc7.Name,
                                "count": 0,
                                "rows": [],
                                "note": "У документа пока нет описания спецификации.",
                            }, ensure_ascii=False)
                        if act == "add_row":
                            desc = descs.Add("", 0, "") if descs is not None else None
                            if desc is None:
                                return "Failed: не удалось создать описание спецификации по умолчанию."
                        else:
                            return "Failed: у документа нет описания спецификации (сначала добавь строку через add_row)."

                    base_objs = desc.BaseObjects

                    if act == "list":
                        rows = []
                        for i in range(base_objs.Count):
                            o = CastTo(base_objs.Item(i), "ISpecificationBaseObject")
                            r = _read_spec_row(o)
                            r["index"] = i
                            rows.append(r)
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "count": len(rows),
                            "rows": rows,
                        }, ensure_ascii=False)

                    if act == "add_row":
                        sec = int(prm.get("section", 20))
                        if sec <= 0:
                            return "Failed: section должен быть > 0 (напр. 20 = Детали, 25 = Стандартные изделия)."
                        o = base_objs.Add(sec, 0)
                        if o is None:
                            return f"Failed: BaseObjects.Add({sec}, 0) вернул None (проверь номер раздела)."
                        o = CastTo(o, "ISpecificationBaseObject")
                        _write_spec_cols(o, prm)
                        ok = bool(o.Update())
                        row = _read_spec_row(o)
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "created": ok,
                            "row": row,
                        }, ensure_ascii=False)

                    # Find row for edit_row / delete_row
                    target_obj = None
                    if "unique_number" in prm:
                        un = int(prm["unique_number"])
                        for i in range(base_objs.Count):
                            cand = CastTo(base_objs.Item(i), "ISpecificationBaseObject")
                            if int(cand.UniqueNumber) == un:
                                target_obj = cand
                                break
                    elif "index" in prm:
                        idx = int(prm["index"])
                        if 0 <= idx < base_objs.Count:
                            target_obj = CastTo(base_objs.Item(idx), "ISpecificationBaseObject")
                    if target_obj is None:
                        return "Failed: строка спецификации не найдена (укажи unique_number или index из action='list')."

                    if act == "edit_row":
                        _write_spec_cols(target_obj, prm)
                        ok = bool(target_obj.Update())
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "updated": ok,
                            "row": _read_spec_row(target_obj),
                        }, ensure_ascii=False)

                    if act == "delete_row":
                        un = int(target_obj.UniqueNumber)
                        cnt0 = base_objs.Count
                        target_obj.Delete()
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "deleted_unique_number": un,
                            "count": [cnt0, base_objs.Count],
                        }, ensure_ascii=False)
            except Exception as e:
                return f"Failed: {srv.format_error(e)}"

    return ["kompas_sheet_metal", "kompas_specification"]
