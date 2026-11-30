# -*- coding: utf-8 -*-
"""Автоматический инженерный и ЕСКД-аудит 2D-чертежа (``audit_2d``).

Модуль разделён на две части:
1. Чистые геометрические проверки ``evaluate_2d_facts(facts)`` без COM —
   работают за миллисекунды и покрываются офлайн unit-тестами.
2. Сборщик фактов ``collect_2d_facts(doc7, d2)`` через API7 — обходит все виды
   активного ``.cdw``/``.frw`` (отрезки, окружности, дуги, прямоугольники, осевые,
   центровые маркеры, штриховки, тексты, выноски, линии разрезов ``ICutLine``).

Выявляемые классы дефектов:
- ``missing_centers``      — окружности/отверстия без центровых крестов или пересекающихся осевых (ГОСТ 2.303);
- ``dangling_endpoints``   — висящие (незамкнутые) концы основных линий (признак разорванной стенки/расточки);
- ``hatch_conflicts``      — одинаковый угол и шаг у всех/соседних штриховок в разрезе (ГОСТ 2.306);
- ``missing_cut_lines``    — есть заголовки разрезов ``А-А`` / ``Б-Б``, но отсутствуют линии разрезов ``ICutLine`` (ГОСТ 2.305);
- ``projection_alignment`` — рассогласование проекционной связи между видами по X или Y;
- ``text_overlaps``        — слишком близкие подписи/полки, склонные к наложению;
- ``contour_crossings``    — строго внутренние X-пересечения основных линий (признак 2D-коллизии
                             деталей: болт сквозь корпус, шестерня в стенке, необрезанный задний план).
"""
import math
import re
from win32com.client import CastTo

_SECTION_LABEL_RE = re.compile(r"^\s*([А-ЯA-Z])\s*[-–—]\s*\1\s*$")


def _pt_seg_dist(px: float, py: float, x1: float, y1: float, x2: float, y2: float) -> float:
    """Кратчайшее расстояние от точки ``(px, py)`` до отрезка ``(x1,y1)-(x2,y2)``."""
    dx, dy = x2 - x1, y2 - y1
    l2 = dx * dx + dy * dy
    if l2 <= 1e-12:
        return math.hypot(px - x1, py - y1)
    t = max(0.0, min(1.0, ((px - x1) * dx + (py - y1) * dy) / l2))
    return math.hypot(px - (x1 + t * dx), py - (y1 + t * dy))


def _pt_line_dist(px: float, py: float, x1: float, y1: float, x2: float, y2: float) -> float:
    """Расстояние от точки ``(px, py)`` до прямой, заданной отрезком (с проверкой попадания в расширенный диапазон)."""
    dx, dy = x2 - x1, y2 - y1
    ln = math.hypot(dx, dy)
    if ln <= 1e-9:
        return 1e9
    # Проверяем, что точка проецируется в пределы отрезка с запасом 2 мм
    t = ((px - x1) * dx + (py - y1) * dy) / (ln * ln)
    if t < -2.0 / ln or t > 1.0 + 2.0 / ln:
        return 1e9
    return abs(dy * px - dx * py + x2 * y1 - y2 * x1) / ln


def _seg_angle_deg(x1: float, y1: float, x2: float, y2: float) -> float:
    """Угол направления отрезка в диапазоне ``[0, 180)`` градусов."""
    return math.degrees(math.atan2(y2 - y1, x2 - x1)) % 180.0


def _angle_diff_deg(a: float, b: float) -> float:
    """Минимальный острый угол между двумя направлениями ``[0, 90]`` градусов."""
    d = abs((a - b) % 180.0)
    return min(d, 180.0 - d)


def _rect_to_segments(x: float, y: float, w: float, h: float, angle_deg: float = 0.0):
    """Раскладывает прямоугольник в 4 граничных отрезка (с учётом поворота)."""
    rad = math.radians(angle_deg)
    ca, sa = math.cos(rad), math.sin(rad)
    corners = [
        (x, y),
        (x + w * ca, y + w * sa),
        (x + w * ca - h * sa, y + w * sa + h * ca),
        (x - h * sa, y + h * ca),
    ]
    return [
        (corners[i][0], corners[i][1], corners[(i + 1) % 4][0], corners[(i + 1) % 4][1])
        for i in range(4)
    ]


def _strict_seg_crossing(s1, s2, end_margin: float = 0.8):
    """Возвращает точку ``(px, py)`` строго внутреннего X-пересечения двух отрезков или ``None``.

    Пересечение засчитывается только если оно отстоит минимум на ``end_margin`` мм
    от всех 4 концов (исключает нормальные L- и T-стыки) и угол между отрезками >= 10°.
    """
    x1, y1, x2, y2 = s1
    x3, y3, x4, y4 = s2
    # Быстрый отсев по AABB
    if max(x1, x2) < min(x3, x4) or max(x3, x4) < min(x1, x2):
        return None
    if max(y1, y2) < min(y3, y4) or max(y3, y4) < min(y1, y2):
        return None
    dx1, dy1 = x2 - x1, y2 - y1
    dx2, dy2 = x4 - x3, y4 - y3
    l1 = math.hypot(dx1, dy1)
    l2 = math.hypot(dx2, dy2)
    if l1 < 2.0 * end_margin or l2 < 2.0 * end_margin:
        return None
    denom = dx1 * dy2 - dy1 * dx2
    # Исключаем почти параллельные линии (sin(theta) < sin(10°) ≈ 0.1736)
    if abs(denom) < 0.1736 * l1 * l2:
        return None
    t = ((x3 - x1) * dy2 - (y3 - y1) * dx2) / denom
    u = ((x3 - x1) * dy1 - (y3 - y1) * dx1) / denom
    if not (0.0 < t < 1.0 and 0.0 < u < 1.0):
        return None
    if min(t * l1, (1.0 - t) * l1, u * l2, (1.0 - u) * l2) < end_margin:
        return None
    return (x1 + t * dx1, y1 + t * dy1)


def evaluate_2d_facts(facts: dict) -> dict:
    """Анализирует собранные факты 2D-чертежа и возвращает структурированный отчёт аудита."""
    errors = []
    warnings = []
    missing_centers = []
    dangling_endpoints = []
    contour_crossings = []
    hatch_issues = []
    text_overlaps = []
    section_titles_found = []
    total_cut_lines = int(facts.get("total_cut_lines", 0))

    views_data = facts.get("views") or []
    total_circles = 0
    total_hatches = 0

    for vd in views_data:
        vnum = vd.get("number", 0)
        vname = vd.get("name", "")
        if _SECTION_LABEL_RE.match(vname or ""):
            section_titles_found.append(vname.strip())

        circles = vd.get("circles") or []         # [{"xc", "yc", "r", "style"}]
        axis_segs = vd.get("axis_segs") or []     # [[x1, y1, x2, y2], ...] (стиль 3 + AxisLines)
        markers = vd.get("centre_markers") or []  # [[x, y], ...]
        main_segs = vd.get("main_segs") or []     # [[x1, y1, x2, y2], ...] (основная линия style == 1)
        arcs = vd.get("arcs") or []               # [{"xc", "yc", "r", "x1", "y1", "x2", "y2", "style"}]
        hatches = vd.get("hatches") or []         # [{"angle", "step", "style"}]
        texts = vd.get("texts") or []             # [{"x", "y", "text"}]

        # Поиск заголовков разрезов (А-А, Б-Б) в текстах вида
        for t in texts:
            s = (t.get("text") or "").strip()
            if _SECTION_LABEL_RE.match(s) and s not in section_titles_found:
                section_titles_found.append(s)

        # 1. Проверка центровки окружностей (r >= 1.5 мм, основная или тонкая линия)
        for c in circles:
            r = float(c.get("r", 0.0))
            st = int(c.get("style", 1))
            if r < 1.5 or st == 3:  # Мелкие точки/фаски и сами осевые окружности не судим
                continue
            total_circles += 1
            xc, yc = float(c["xc"]), float(c["yc"])
            tol = max(0.8, min(2.0, r * 0.06))

            # Есть ли готовый CentreMarker?
            has_center = any(math.hypot(xc - mx, yc - my) <= tol for mx, my in markers)
            if not has_center:
                # Проверяем наличие минимум двух пересекающихся (угол >= 45°) осевых через центр
                hit_angles = []
                for x1, y1, x2, y2 in axis_segs:
                    if _pt_line_dist(xc, yc, x1, y1, x2, y2) <= tol:
                        hit_angles.append(_seg_angle_deg(x1, y1, x2, y2))
                for i in range(len(hit_angles)):
                    for j in range(i + 1, len(hit_angles)):
                        if _angle_diff_deg(hit_angles[i], hit_angles[j]) >= 45.0:
                            has_center = True
                            break
                    if has_center:
                        break
            if not has_center:
                missing_centers.append({
                    "view": vnum,
                    "xc": round(xc, 2),
                    "yc": round(yc, 2),
                    "r": round(r, 2),
                })

        # 2. Поиск висящих концов основных линий (признак разорванных стенок/незамкнутых расточек)
        #    Ограничиваем проверку до 1200 отрезков на вид, чтобы аудит всегда был < 50 мс.
        if 0 < len(main_segs) <= 1200:
            snap_tol = 0.35
            # Считаем для каждого конца отрезка, состыкован ли он с другим отрезком, дугой или окружностью
            n_segs = len(main_segs)
            # Пространственная сетка (клетка 5 мм) для O(N) проверки без квадратичного тормоза
            grid = {}
            def _cell(px, py):
                return (int(math.floor(px / 5.0)), int(math.floor(py / 5.0)))
            for si, (x1, y1, x2, y2) in enumerate(main_segs):
                xlo, xhi = int(math.floor(min(x1, x2) / 5.0)) - 1, int(math.floor(max(x1, x2) / 5.0)) + 1
                ylo, yhi = int(math.floor(min(y1, y2) / 5.0)) - 1, int(math.floor(max(y1, y2) / 5.0)) + 1
                if (xhi - xlo) * (yhi - ylo) <= 200:
                    for gx in range(xlo, xhi + 1):
                        for gy in range(ylo, yhi + 1):
                            grid.setdefault((gx, gy), []).append(si)
                else:
                    # Очень длинный отрезок кладём в спец-список
                    grid.setdefault(("LONG", 0), []).append(si)

            long_segs = grid.get(("LONG", 0), [])
            for si, (x1, y1, x2, y2) in enumerate(main_segs):
                if math.hypot(x2 - x1, y2 - y1) < 0.5:
                    continue
                for px, py in ((x1, y1), (x2, y2)):
                    connected = False
                    cands = set(grid.get(_cell(px, py), ())) | set(long_segs)
                    for sj in cands:
                        if sj == si:
                            continue
                        ax1, ay1, ax2, ay2 = main_segs[sj]
                        if _pt_seg_dist(px, py, ax1, ay1, ax2, ay2) <= snap_tol:
                            connected = True
                            break
                    if not connected:
                        for c in circles:
                            if abs(math.hypot(px - float(c["xc"]), py - float(c["yc"])) - float(c["r"])) <= snap_tol:
                                connected = True
                                break
                    if not connected:
                        for a in arcs:
                            if abs(math.hypot(px - float(a["xc"]), py - float(a["yc"])) - float(a["r"])) <= snap_tol:
                                connected = True
                                break
                    if not connected:
                        dangling_endpoints.append({"view": vnum, "x": round(px, 2), "y": round(py, 2)})

            # 2b. Детектор 2D-коллизий: строго внутренние X-пересечения основных линий
            checked_pairs = set()
            seen_cross = []
            for bucket in grid.values():
                if len(bucket) > 80:
                    continue
                for bi in range(len(bucket)):
                    si = bucket[bi]
                    for bj in range(bi + 1, len(bucket)):
                        sj = bucket[bj]
                        pair = (si, sj) if si < sj else (sj, si)
                        if pair in checked_pairs:
                            continue
                        checked_pairs.add(pair)
                        pt = _strict_seg_crossing(main_segs[si], main_segs[sj])
                        if pt is not None:
                            px, py = pt
                            if not any(math.hypot(px - cx, py - cy) < 1.0 for cx, cy in seen_cross):
                                seen_cross.append((px, py))
                                contour_crossings.append({"view": vnum, "x": round(px, 2), "y": round(py, 2)})

        # 3. Проверка разнообразия штриховок в разрезе (ГОСТ 2.306)
        total_hatches += len(hatches)
        if len(hatches) >= 3:
            sigs = {(round(float(h.get("angle", 45.0)) % 180.0, 1), round(float(h.get("step", 2.5)), 2)) for h in hatches}
            if len(sigs) == 1:
                ang, stp = next(iter(sigs))
                hatch_issues.append({
                    "view": vnum,
                    "hatch_count": len(hatches),
                    "angle": ang,
                    "step": stp,
                    "message": (
                        f"Вид {vnum}: все {len(hatches)} штриховок имеют одинаковый угол {ang}° и шаг {stp} мм — "
                        "смежные детали в разрезе по ГОСТ 2.306 должны отличаться направлением (+45° / -45°) или шагом."
                    ),
                })

        # 4. Проверка наложений текстов в одном виде (< 3.5 мм между точками вставки)
        for i in range(len(texts)):
            for j in range(i + 1, len(texts)):
                ti, tj = texts[i], texts[j]
                if math.hypot(float(ti["x"]) - float(tj["x"]), float(ti["y"]) - float(tj["y"])) < 3.5:
                    text_overlaps.append({
                        "view": vnum,
                        "t1": (ti.get("text") or "")[:30],
                        "t2": (tj.get("text") or "")[:30],
                        "xy": [round(float(ti["x"]), 1), round(float(ti["y"]), 1)],
                    })

    # 5. Проверка наличия линий разрезов при наличии заголовков А-А / Б-Б
    if section_titles_found and total_cut_lines == 0:
        errors.append({
            "code": "A04_MISSING_CUT_LINES",
            "message": (
                f"На чертеже есть заголовки разрезов ({', '.join(section_titles_found)}), "
                "но отсутствуют линии разрезов (ICutLine). Добавь их через kompas_eskd_symbols('cut_line')."
            ),
        })

    # 6. Проверка проекционного выравнивания пользовательских видов (если >= 2 непустых видов)
    proj_views = [v for v in views_data if v.get("number", 0) > 0 and v.get("bbox_sheet")]
    alignment_issues = []
    for i in range(len(proj_views)):
        for j in range(i + 1, len(proj_views)):
            va, vb = proj_views[i], proj_views[j]
            ax0, ay0, ax1, ay1 = va["bbox_sheet"]
            bx0, by0, bx1, by1 = vb["bbox_sheet"]
            acx, acy = 0.5 * (ax0 + ax1), 0.5 * (ay0 + ay1)
            bcx, bcy = 0.5 * (bx0 + bx1), 0.5 * (by0 + by1)
            # Виды примерно друг под другом (перекрытие по X > 40%) -> проверяем смещение центров X
            ov_x = min(ax1, bx1) - max(ax0, bx0)
            min_w = max(1.0, min(ax1 - ax0, bx1 - bx0))
            if ov_x / min_w > 0.4 and abs(va.get("x", acx) - vb.get("x", bcx)) > 1.5:
                dx = round(va.get("x", acx) - vb.get("x", bcx), 2)
                if abs(dx) < 30.0:
                    alignment_issues.append(
                        f"Виды {va['number']} и {vb['number']} стоят вертикально, но их оси X смещены на {dx} мм."
                    )
            # Виды примерно рядом по горизонтали (перекрытие по Y > 40%) -> проверяем смещение Y
            ov_y = min(ay1, by1) - max(ay0, by0)
            min_h = max(1.0, min(ay1 - ay0, by1 - by0))
            if ov_y / min_h > 0.4 and abs(va.get("y", acy) - vb.get("y", bcy)) > 1.5:
                dy = round(va.get("y", acy) - vb.get("y", bcy), 2)
                if abs(dy) < 30.0:
                    alignment_issues.append(
                        f"Виды {va['number']} и {vb['number']} стоят горизонтально, но их оси Y смещены на {dy} мм."
                    )

    if missing_centers:
        errors.append({
            "code": "A01_MISSING_CENTERS",
            "count": len(missing_centers),
            "message": f"Найдено {len(missing_centers)} окружностей/отверстий без центровых крестов или пересекающихся осевых (ГОСТ 2.303).",
            "samples": missing_centers[:15],
        })
    if dangling_endpoints:
        warnings.append({
            "code": "A02_DANGLING_ENDPOINTS",
            "count": len(dangling_endpoints),
            "message": (
                f"Найдено {len(dangling_endpoints)} висящих концов основных линий — проверь замкнутость "
                "стенок корпуса, расточек подшипников и стыков деталей."
            ),
            "samples": dangling_endpoints[:15],
        })
    if contour_crossings:
        warnings.append({
            "code": "A07_CONTOUR_CROSSINGS",
            "count": len(contour_crossings),
            "message": (
                f"Найдено {len(contour_crossings)} X-пересечений основных линий — вероятные 2D-коллизии "
                "деталей (болт сквозь корпус, шестерня в стенке, прокладка в проёме или необрезанный задний план)."
            ),
            "samples": contour_crossings[:15],
        })
    for hi in hatch_issues:
        warnings.append({"code": "A03_UNIFORM_HATCH", **hi})
    for ai in alignment_issues:
        warnings.append({"code": "A05_PROJECTION_ALIGNMENT", "message": ai})
    if text_overlaps:
        warnings.append({
            "code": "A06_TEXT_OVERLAPS",
            "count": len(text_overlaps),
            "message": f"Найдено {len(text_overlaps)} пар слишком близких текстов (< 3.5 мм).",
            "samples": text_overlaps[:10],
        })

    return {
        "ok": len(errors) == 0,
        "errors_count": len(errors),
        "warnings_count": len(warnings),
        "errors": errors,
        "warnings": warnings,
        "stats": {
            "views": len(views_data),
            "circles_checked": total_circles,
            "missing_centers": len(missing_centers),
            "dangling_endpoints": len(dangling_endpoints),
            "contour_crossings": len(contour_crossings),
            "hatches": total_hatches,
            "cut_lines": total_cut_lines,
            "section_titles": section_titles_found,
        },
    }


def collect_2d_facts(doc7, d2) -> dict:
    """Собирает геометрические факты по всем видам открытого 2D-документа КОМПАС-3D."""
    views = d2.ViewsAndLayersManager.Views
    out_views = []
    total_cut_lines = 0

    for vi in range(views.Count):
        v = CastTo(views.View(vi), "IView")
        dc = CastTo(v, "IDrawingContainer")
        sym = CastTo(v, "ISymbols2DContainer")
        vx, vy, vsc = float(v.X), float(v.Y), float(v.Scale or 1.0)

        circles, axis_segs, main_segs, arcs, hatches, texts, markers = [], [], [], [], [], [], []
        xs, ys = [], []

        # Отрезки
        try:
            ls = dc.LineSegments
            for i in range(ls.Count):
                o = ls.LineSegment(i)
                x1, y1, x2, y2, st = float(o.X1), float(o.Y1), float(o.X2), float(o.Y2), int(o.Style)
                xs.extend((x1, x2))
                ys.extend((y1, y2))
                if st == 3:
                    axis_segs.append([x1, y1, x2, y2])
                elif st == 1:
                    main_segs.append([x1, y1, x2, y2])
        except Exception:
            pass

        # Прямоугольники раскладываем в 4 отрезка для проверки замкнутости стыков
        try:
            rects = dc.Rectangles
            for i in range(rects.Count):
                o = rects.Rectangle(i)
                st = int(o.Style)
                segs = _rect_to_segments(float(o.X), float(o.Y), float(o.Width), float(o.Height), float(o.Angle))
                for x1, y1, x2, y2 in segs:
                    xs.extend((x1, x2))
                    ys.extend((y1, y2))
                    if st == 1:
                        main_segs.append([x1, y1, x2, y2])
        except Exception:
            pass

        # Окружности
        try:
            cs = dc.Circles
            for i in range(cs.Count):
                o = cs.Circle(i)
                xc, yc, r, st = float(o.Xc), float(o.Yc), float(o.Radius), int(o.Style)
                circles.append({"xc": xc, "yc": yc, "r": r, "style": st})
                xs.extend((xc - r, xc + r))
                ys.extend((yc - r, yc + r))
        except Exception:
            pass

        # Дуги
        try:
            ar = dc.Arcs
            for i in range(ar.Count):
                o = ar.Arc(i)
                arcs.append({
                    "xc": float(o.Xc), "yc": float(o.Yc), "r": float(o.Radius),
                    "x1": float(o.X1), "y1": float(o.Y1), "x2": float(o.X2), "y2": float(o.Y2),
                    "style": int(o.Style),
                })
        except Exception:
            pass

        # Штриховки
        try:
            hs = dc.Hatches
            for i in range(hs.Count):
                h = hs.Hatch(i)
                hp = CastTo(h, "IHatchParam")
                hatches.append({
                    "angle": float(hp.HatchAngle),
                    "step": float(hp.Step),
                    "style": int(hp.Style),
                })
        except Exception:
            pass

        # Тексты
        try:
            tx = dc.DrawingTexts
            for i in range(tx.Count):
                t = tx.DrawingText(i)
                itxt = CastTo(t, "IText")
                texts.append({"x": float(t.X), "y": float(t.Y), "text": (itxt.Str or "").strip()})
        except Exception:
            pass

        # Центровые маркеры, осевые линии ISymbols2DContainer и линии разрезов
        try:
            cm = sym.CentreMarkers
            for i in range(cm.Count):
                m = cm.CentreMarker(i)
                markers.append([float(m.X), float(m.Y)])
        except Exception:
            pass
        try:
            al = sym.AxisLines
            for i in range(al.Count):
                a = al.AxisLine(i)
                axis_segs.append([float(a.X1), float(a.Y1), float(a.X2), float(a.Y2)])
        except Exception:
            pass
        try:
            total_cut_lines += int(sym.CutLines.Count)
        except Exception:
            pass

        bbox_sheet = None
        if xs and ys:
            bbox_sheet = [
                round(vx + min(xs) * vsc, 2),
                round(vy + min(ys) * vsc, 2),
                round(vx + max(xs) * vsc, 2),
                round(vy + max(ys) * vsc, 2),
            ]

        out_views.append({
            "number": int(v.Number),
            "name": v.Name or "",
            "x": vx, "y": vy, "scale": vsc,
            "bbox_sheet": bbox_sheet,
            "circles": circles,
            "axis_segs": axis_segs,
            "centre_markers": markers,
            "main_segs": main_segs,
            "arcs": arcs,
            "hatches": hatches,
            "texts": texts,
        })

    return {
        "document": doc7.PathName or doc7.Name,
        "total_cut_lines": total_cut_lines,
        "views": out_views,
    }
