# -*- coding: utf-8 -*-
"""Расширенные инженерные операции 3D/сборок КОМПАС-3D (``kompas_cad_extra``).

Закрывает четыре важных инженерных сценария из стандартного набора КОМПАС-3D:
- ``mass_inertia``: полный расчёт массово-центровочных характеристик (``IMassInertiaParam7``) —
  масса, объём, площадь поверхности, координаты центра масс ``(Xc, Yc, Zc)``, осевые и
  главные центральные моменты инерции ``(Jx, Jy, Jz, Jx0, Jy0, Jz0)``;
- ``embodiments``: управление исполнениями детали/сборки (``IEmbodimentsManager`` —
  ``list``, ``create``, ``set_current``, ``delete``);
- ``import_cad``: тихий импорт внешних 3D-форматов (``.step``/``.stp``, ``.igs``/``.iges``,
  ``.x_t``/``.x_b``, ``.stl``, ``.sat``) в КОМПАС-3D с возвратом числа тел и габарита;
- ``assembly_pattern``: линейный или круговой массив компонентов прямо в сборке ``.a3d``
  (например, 8 болтов по окружности на ступице или ряд крепежа по фланцу) с проверкой позиций.
"""
import json
import math
import os
from win32com.client import CastTo

CAD_EXTRA_ACTIONS = (
    "mass_inertia",
    "embodiments",
    "import_cad",
    "assembly_pattern",
    "bolt_clearance",
)

IMPORT_EXTS = (".step", ".stp", ".igs", ".iges", ".x_t", ".x_b", ".stl", ".sat", ".jt")

_FASTENER_KEYWORDS = ("болт", "винт", "гайк", "шпильк", "bolt", "screw", "nut", "stud", "7798", "7805", "11738", "din")


def _boxes_overlap_3d(a, b, tol: float = 0.2) -> float:
    """Возвращает минимальную глубину пересечения двух 3D AABB ``[x0,y0,z0,x1,y1,z1]`` (> 0 если пересекаются)."""
    ox = min(a[3], b[3]) - max(a[0], b[0])
    oy = min(a[4], b[4]) - max(a[1], b[1])
    oz = min(a[5], b[5]) - max(a[2], b[2])
    m = min(ox, oy, oz)
    return m if m > tol else 0.0


def _part_world_bbox_and_axis(p):
    """Возвращает мировой AABB ``[x0,y0,z0,x1,y1,z1]`` и ось Z компонента в СК сборки.

    ``IPart7.GetGabarit`` возвращает габарит в локальной СК детали, поэтому все 8 вершин
    переводим в СК сборки через ``Placement`` (``Origin`` + базис ``AxisX/Y/Z``).
    """
    g = p.GetGabarit(True, True)
    if not (g and g[0]):
        return None, [0.0, 0.0, 1.0]
    lx0, ly0, lz0, lx1, ly1, lz1 = [float(v) for v in g[1:7]]
    ox = oy = oz = 0.0
    xx, xy, xz = 1.0, 0.0, 0.0
    yx, yy, yz = 0.0, 1.0, 0.0
    zx, zy, zz = 0.0, 0.0, 1.0
    try:
        pl = p.Placement
        ok_o, ox, oy, oz = pl.GetOrigin()
        if not ok_o:
            ox = oy = oz = 0.0
        ok_x, a, b, c = pl.GetAxisX()
        if ok_x:
            xx, xy, xz = float(a), float(b), float(c)
        ok_y, a, b, c = pl.GetAxisY()
        if ok_y:
            yx, yy, yz = float(a), float(b), float(c)
        ok_z, a, b, c = pl.GetAxisZ()
        if ok_z:
            zx, zy, zz = float(a), float(b), float(c)
    except Exception:
        pass
    wxs, wys, wzs = [], [], []
    for cx in (lx0, lx1):
        for cy in (ly0, ly1):
            for cz in (lz0, lz1):
                wxs.append(ox + cx * xx + cy * yx + cz * zx)
                wys.append(oy + cx * xy + cy * yy + cz * zy)
                wzs.append(oz + cx * xz + cy * yz + cz * zz)
    return [min(wxs), min(wys), min(wzs), max(wxs), max(wys), max(wzs)], [zx, zy, zz]


def evaluate_bolt_clearance(bolts: list, obstacles: list,
                            extra_pull_mm: float = 10.0,
                            wrench_margin_mm: float = 3.0) -> dict:
    """Чистая геометрическая проверка доступа ключа и хода выкручивания крепежа в 3D-сборке.

    Каждый элемент ``bolts``: ``{"name": str, "bbox": [x0,y0,z0,x1,y1,z1], "axis": [ax,ay,az]}``.
    Для каждого крепежа проверяются ОБА направления вдоль его оси (с отступом 2 мм от торца,
    чтобы не ложно срабатывать на резьбовой фланец). Если ОБЕ стороны перекрыты корпусом/лапами —
    крепёж физически невозможно вставить и закрутить (``blocked``).
    """
    blocked = []
    single_side_ok = []
    both_clear = []
    for bt in bolts:
        bx0, by0, bz0, bx1, by1, bz1 = [float(v) for v in bt["bbox"]]
        dx, dy, dz = bx1 - bx0, by1 - by0, bz1 - bz0
        ax, ay, az = [float(v) for v in bt.get("axis", [0.0, 0.0, 1.0])]
        # Определяем доминирующую ось крепежа
        dom = max((abs(ax), 0), (abs(ay), 1), (abs(az), 2))[1]
        bolt_len = (dx, dy, dz)[dom]
        pull = max(bolt_len * 0.8, 15.0) + float(extra_pull_mm)
        m = float(wrench_margin_mm)

        # Строим две зоны доступа: по +оси и по -оси с зазором 2 мм от габарита болта
        side_hits = []
        for sign in (+1, -1):
            zbox = [bx0 - m, by0 - m, bz0 - m, bx1 + m, by1 + m, bz1 + m]
            if sign > 0:
                zbox[dom] = (bx1, by1, bz1)[dom] + 2.0
                zbox[dom + 3] = zbox[dom] + pull
            else:
                zbox[dom + 3] = (bx0, by0, bz0)[dom] - 2.0
                zbox[dom] = zbox[dom + 3] - pull
            hits = []
            for obs in obstacles:
                ov = _boxes_overlap_3d(zbox, obs["bbox"])
                if ov > 0:
                    hits.append({"obstacle": obs["name"], "overlap_mm": round(ov, 2)})
            side_hits.append(hits)

        plus_hits, minus_hits = side_hits
        if plus_hits and minus_hits:
            blocked.append({
                "fastener": bt["name"],
                "axis": ("X", "Y", "Z")[dom],
                "pull_zone_mm": round(pull, 1),
                "blocked_plus": plus_hits[:3],
                "blocked_minus": minus_hits[:3],
                "message": f"Крепёж {bt['name']!r} перекрыт с ОБЕИХ сторон по оси {('X','Y','Z')[dom]} — невозможно вставить/закрутить!",
            })
        elif plus_hits or minus_hits:
            single_side_ok.append(bt["name"])
        else:
            both_clear.append(bt["name"])

    return {
        "ok": len(blocked) == 0,
        "fasteners_checked": len(bolts),
        "obstacles_checked": len(obstacles),
        "blocked_count": len(blocked),
        "blocked": blocked,
        "single_side_accessible": len(single_side_ok),
        "fully_clear": len(both_clear),
    }


def validate_cad_extra_args(action: str, params_json: str):
    """Проверяет допустимость действия и JSON-параметров ``kompas_cad_extra``."""
    act = (action or "").strip().lower()
    if act not in CAD_EXTRA_ACTIONS:
        raise ValueError(f"action должен быть одним из: {', '.join(CAD_EXTRA_ACTIONS)}")
    prm = json.loads(params_json) if params_json else {}
    if not isinstance(prm, dict):
        raise ValueError("params должен быть JSON-объектом.")
    if act == "assembly_pattern":
        mode = str(prm.get("mode", "circular")).strip().lower()
        if mode not in ("circular", "linear"):
            raise ValueError("assembly_pattern: mode должен быть 'circular' или 'linear'.")
        if int(prm.get("count", 0)) < 2:
            raise ValueError("assembly_pattern: count должен быть >= 2.")
    return act, prm


def register(mcp, srv):
    """Регистрирует инструмент ``kompas_cad_extra`` в MCP-сервере."""

    @mcp.tool()
    def kompas_cad_extra(action: str, params: str = "{}", document: str = "") -> str:
        """Расширенные инженерные операции КОМПАС-3D (МЦХ, исполнения, импорт CAD, массивы сборок):
        - mass_inertia:     {} — полный расчёт МЦХ активной 3D-детали/сборки (масса, объём,
                            площадь, центр масс [Xc,Yc,Zc], моменты инерции Jx/Jy/Jz и Jx0/Jy0/Jz0)
        - embodiments:      {"op": "list"|"create"|"set_current"|"delete", "index"?: 1,
                             "number"?: "01", "dependent"?: true} — управление исполнениями
        - import_cad:       {"file": "C:\\...\\model.step", "save_as"?: "C:\\...\\model.m3d"}
                            — тихий импорт STEP/IGES/Parasolid/STL в КОМПАС-3D
        - assembly_pattern: {"component": "Болт М10" | "#0", "mode": "circular"|"linear",
                             "count": 6, "axis"?: "z"|"x"|"y", "center"?: [0,0,0],
                             "angle_step"?: 60, "dx"?: 20, "dy"?: 0, "dz"?: 0, "rotate_copies"?: true}
                            — размножить компонент в активной сборке (.a3d) по окружности или прямой
        - bolt_clearance:   {"extra_pull_mm"?: 10, "wrench_margin_mm"?: 3}
                            — проверить в активной сборке (.a3d), не перекрыт ли доступ ключа и ход
                              вкручивания крепежа корпусом/лапами/фланцами
        """
        try:
            act, prm = validate_cad_extra_args(action, params)
        except Exception as e:
            return f"Failed: {e}"

        with srv.com_context():
            try:
                kompas, app7 = srv.get_typed_api()
                with srv._active_guard(app7):
                    if act != "import_cad":
                        err = srv._activate(app7, document)
                        if err:
                            return err

                    if act == "mass_inertia":
                        doc7, d3 = srv._active_3d(kompas, app7)
                        top = d3.TopPart
                        mip = CastTo(top, "IMassInertiaParam7")
                        # Явно задаём единицы: миллиметры (ksLUnMM=1) и килограммы (ksMUnKG=1),
                        # т.к. по умолчанию в API7 стоят сантиметры (0) и граммы (0)!
                        mip.LengthUnits = 1  # ksLUnMM (мм)
                        mip.MassUnits = 1    # ksMUnKG (кг)
                        calc_ok = bool(mip.Calculate())
                        ok = calc_ok or bool(mip.Actual)
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "calculated": ok,
                            "units": {"length": "mm", "mass": "kg", "inertia": "kg*mm^2"},
                            "material": str(getattr(mip, "Material", "") or ""),
                            "density": round(float(mip.Density), 4),
                            "mass_kg": round(float(mip.Mass), 6),
                            "volume_mm3": round(float(mip.Volume), 3),
                            "area_mm2": round(float(mip.Area), 3),
                            "center_of_mass_mm": [
                                round(float(mip.Xc), 4),
                                round(float(mip.Yc), 4),
                                round(float(mip.Zc), 4),
                            ],
                            "inertia_axis": {
                                "Jx": round(float(mip.Jx), 6),
                                "Jy": round(float(mip.Jy), 6),
                                "Jz": round(float(mip.Jz), 6),
                                "Jxy": round(float(mip.Jxy), 6),
                                "Jxz": round(float(mip.Jxz), 6),
                                "Jyz": round(float(mip.Jyz), 6),
                            },
                            "inertia_principal": {
                                "Jx0": round(float(mip.Jx0), 6),
                                "Jy0": round(float(mip.Jy0), 6),
                                "Jz0": round(float(mip.Jz0), 6),
                            },
                        }, ensure_ascii=False)

                    if act == "embodiments":
                        doc7, _ = srv._active_3d(kompas, app7)
                        em = CastTo(doc7, "IEmbodimentsManager")
                        op = str(prm.get("op", "list")).strip().lower()
                        if op == "list":
                            rows = []
                            for i in range(em.EmbodimentCount):
                                emb = CastTo(em.Embodiment(i), "IEmbodiment")
                                rows.append({
                                    "index": i,
                                    "marking": str(em.GetEmbodimentMarking(i, 0, True) or ""),
                                    "current": bool(emb.IsCurrent),
                                    "is_variant": bool(emb.IsVariant),
                                    "name": str(getattr(emb, "Name", "") or ""),
                                })
                            return json.dumps({
                                "document": doc7.PathName or doc7.Name,
                                "current_index": int(em.CurrentEmbodimentIndex),
                                "count": int(em.EmbodimentCount),
                                "embodiments": rows,
                            }, ensure_ascii=False)

                        if op == "create":
                            parent_idx = int(prm.get("parent_index", 0))
                            dep = bool(prm.get("dependent", True))
                            base_mark = str(prm.get("base_marking", "") or em.GetEmbodimentMarking(parent_idx, 0, False) or "")
                            num = str(prm.get("number", f"{em.EmbodimentCount:02d}"))
                            add_num = str(prm.get("additional_number", ""))
                            cnt0 = int(em.EmbodimentCount)
                            new_emb = em.AddEmbodiment(parent_idx, dep, base_mark, num, add_num)
                            return json.dumps({
                                "document": doc7.PathName or doc7.Name,
                                "created": new_emb is not None and int(em.EmbodimentCount) > cnt0,
                                "count": [cnt0, int(em.EmbodimentCount)],
                                "current_index": int(em.CurrentEmbodimentIndex),
                            }, ensure_ascii=False)

                        if op == "set_current":
                            idx = int(prm["index"])
                            ok = bool(em.SetCurrentEmbodiment(idx))
                            return json.dumps({
                                "document": doc7.PathName or doc7.Name,
                                "current_index": int(em.CurrentEmbodimentIndex),
                                "ok": ok,
                            }, ensure_ascii=False)

                        if op == "delete":
                            idx = int(prm["index"])
                            if idx == 0:
                                return "Failed: нельзя удалить базовое исполнение с индексом 0."
                            cnt0 = int(em.EmbodimentCount)
                            em.DeleteEmbodiment(idx)
                            cnt1 = int(em.EmbodimentCount)
                            return json.dumps({
                                "document": doc7.PathName or doc7.Name,
                                "deleted": cnt1 < cnt0,
                                "count": [cnt0, cnt1],
                            }, ensure_ascii=False)
                        return f"Failed: неизвестная операция embodiments op={op!r} (list|create|set_current|delete)."

                    if act == "import_cad":
                        fpath = os.path.abspath(str(prm.get("file", "")).strip())
                        if not fpath or not os.path.isfile(fpath):
                            return f"Failed: файл для импорта не найден: {fpath}"
                        ext = os.path.splitext(fpath)[1].lower()
                        if ext not in IMPORT_EXTS:
                            return f"Failed: неподдерживаемый формат {ext!r}. Допустимы: {', '.join(IMPORT_EXTS)}"
                        prev_hide = getattr(app7, "HideMessage", 0)
                        try:
                            app7.HideMessage = 1  # Подавляем модальные диалоги параметров импорта
                            doc7 = app7.Documents.Open(fpath, True, False)
                        finally:
                            try:
                                app7.HideMessage = prev_hide
                            except Exception:
                                pass
                        if doc7 is None:
                            return f"Failed: КОМПАС не смог импортировать {fpath}."
                        saved_to = ""
                        if prm.get("save_as"):
                            save_path = os.path.abspath(str(prm["save_as"]))
                            os.makedirs(os.path.dirname(save_path), exist_ok=True)
                            out_ext = os.path.splitext(save_path)[1].lower()
                            how = ""
                            # STEP/IGES/STL/... пишем документированным тихим методом,
                            # иначе SaveAs откроет панель «Запись файла формата …»
                            if out_ext in getattr(srv, "ADDITION_FORMATS", {}):
                                try:
                                    d5 = srv.get_app5().ActiveDocument3D()
                                    if d5 is not None and (d5.Name or "") == (doc7.Name or ""):
                                        how = srv._save_as_addition(d5, save_path, out_ext)
                                except Exception:
                                    how = ""
                            if not how:
                                doc7.SaveAs(save_path)
                            saved_to = save_path
                        # Числовой контроль импортированной геометрии (тела + габарит)
                        bodies = 0
                        bbox = None
                        if doc7.DocumentType in (4, 5):
                            d3 = CastTo(doc7, "IKompasDocument3D")
                            top = d3.TopPart
                            try:
                                rb = CastTo(top, "IFeature7").ResultBodies
                                if rb is None:
                                    bodies = 0
                                elif isinstance(rb, (list, tuple)):
                                    bodies = len(rb)
                                elif hasattr(rb, "Count"):
                                    bodies = int(rb.Count)
                                else:
                                    bodies = 1
                            except Exception:
                                pass
                            try:
                                g = top.GetGabarit(True, True)
                                if g and g[0]:
                                    bbox = [round(g[4] - g[1], 3), round(g[5] - g[2], 3), round(g[6] - g[3], 3)]
                            except Exception:
                                pass
                        return json.dumps({
                            "source": fpath,
                            "document": doc7.PathName or doc7.Name,
                            "doc_type": int(doc7.DocumentType),
                            "saved_as": saved_to,
                            "bodies": bodies,
                            "bbox_mm": bbox,
                            "ok": True,
                        }, ensure_ascii=False)

                    if act == "assembly_pattern":
                        doc7, d3 = srv._active_3d(kompas, app7)
                        if doc7.DocumentType != 5:
                            return "Failed: assembly_pattern требует активную сборку (.a3d)."
                        top = d3.TopPart
                        parts = top.Parts
                        target_spec = str(prm.get("component", "")).strip()
                        src_part = None
                        if target_spec.startswith("#"):
                            idx = int(target_spec[1:])
                            if 0 <= idx < parts.Count:
                                src_part = parts.Part(idx)
                        else:
                            for i in range(parts.Count):
                                p = parts.Part(i)
                                if target_spec.lower() in (p.Name or "").lower() or target_spec.lower() in (p.FileName or "").lower():
                                    src_part = p
                                    break
                        if src_part is None:
                            return f"Failed: компонент {target_spec!r} не найден в сборке."
                        src_file = src_part.FileName
                        if not src_file or not os.path.isfile(src_file):
                            return f"Failed: у компонента {src_part.Name!r} нет внешнего файла .m3d/.a3d для размножения."

                        ok_o, ox, oy, oz = src_part.Placement.GetOrigin()
                        if not ok_o:
                            ox, oy, oz = 0.0, 0.0, 0.0
                        mode = str(prm.get("mode", "circular")).strip().lower()
                        count = int(prm["count"])
                        created_names = []

                        if mode == "linear":
                            dx = float(prm.get("dx", 20.0))
                            dy = float(prm.get("dy", 0.0))
                            dz = float(prm.get("dz", 0.0))
                            for k in range(1, count):
                                cp = parts.AddFromFile(src_file, True, True)
                                cp.Placement.SetOrigin(ox + dx * k, oy + dy * k, oz + dz * k)
                                cp.Update()
                                created_names.append(cp.Name)
                        else:
                            # Круговой массив вокруг выбранной оси (по умолчанию Z через центр [0, 0, 0])
                            axis = str(prm.get("axis", "z")).strip().lower()
                            cx, cy, cz = [float(v) for v in prm.get("center", [0.0, 0.0, 0.0])]
                            step_deg = float(prm.get("angle_step", 360.0 / count))
                            rot_copies = bool(prm.get("rotate_copies", True))
                            ax_vec = {"x": (1.0, 0.0, 0.0), "y": (0.0, 1.0, 0.0), "z": (0.0, 0.0, 1.0)}.get(axis, (0.0, 0.0, 1.0))
                            for k in range(1, count):
                                ang_deg = step_deg * k
                                rad = math.radians(ang_deg)
                                vx, vy, vz = ox - cx, oy - cy, oz - cz
                                ca, sa = math.cos(rad), math.sin(rad)
                                if axis == "x":
                                    nx, ny, nz = vx, vy * ca - vz * sa, vy * sa + vz * ca
                                elif axis == "y":
                                    nx, ny, nz = vx * ca + vz * sa, vy, -vx * sa + vz * ca
                                else:
                                    nx, ny, nz = vx * ca - vy * sa, vx * sa + vy * ca, vz
                                cp = parts.AddFromFile(src_file, True, True)
                                cp.Placement.SetOrigin(cx + nx, cy + ny, cz + nz)
                                if rot_copies:
                                    cp.Placement.Rotate(cx + nx, cy + ny, cz + nz, ax_vec[0], ax_vec[1], ax_vec[2], ang_deg)
                                cp.Update()
                                created_names.append(cp.Name)
                        top.Update()
                        return json.dumps({
                            "document": doc7.PathName or doc7.Name,
                            "mode": mode,
                            "source": src_part.Name,
                            "added": len(created_names),
                            "total_instances": count,
                            "created": created_names,
                            "ok": len(created_names) == count - 1,
                        }, ensure_ascii=False)

                    if act == "bolt_clearance":
                        doc7, d3 = srv._active_3d(kompas, app7)
                        if doc7.DocumentType != 5:
                            return "Failed: bolt_clearance требует активную сборку (.a3d)."
                        top = d3.TopPart
                        parts = top.Parts
                        bolts, obstacles = [], []
                        for i in range(parts.Count):
                            p = parts.Part(i)
                            nm = str(getattr(p, "Name", "") or f"Part_{i}")
                            fn = str(getattr(p, "FileName", "") or "")
                            bbox, ax = _part_world_bbox_and_axis(p)
                            if bbox is None:
                                continue
                            low = (nm + " " + os.path.basename(fn)).lower()
                            if any(k in low for k in _FASTENER_KEYWORDS):
                                bolts.append({"name": nm, "bbox": bbox, "axis": ax})
                            else:
                                obstacles.append({"name": nm, "bbox": bbox})
                        res = evaluate_bolt_clearance(
                            bolts, obstacles,
                            extra_pull_mm=float(prm.get("extra_pull_mm", 10.0)),
                            wrench_margin_mm=float(prm.get("wrench_margin_mm", 3.0)),
                        )
                        res["document"] = doc7.PathName or doc7.Name
                        return json.dumps(res, ensure_ascii=False)
            except Exception as e:
                return f"Failed: {srv.format_error(e)}"

    return ["kompas_cad_extra"]
