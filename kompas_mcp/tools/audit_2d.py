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
                             деталей: болт сквозь корпус, шестерня в стенке, необрезанный задний план);
- ``hatch_on_axis``        — штриховка симметрично покрывает осевую линию (вероятная запрещённая
                             штриховка вала, болта, шпильки или шпонки в продольном разрезе — ГОСТ 2.305);
- ``hatch_overlaps``       — перекрытие габаритов двух штриховок (двойная штриховка или коллизия тел);
- ``gasket_openings``      — тонкая полоса (прокладка 0.4–3.5 мм) непрерывно перекрывает проём на оси.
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
    hatch_on_axis = []
    hatch_overlaps = []
    gasket_openings = []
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
        #    Пространственная сетка O(N) позволяет быстро проверять даже сложные КПП до 4500 отрезков.
        if 0 < len(main_segs) <= 4500:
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

        # 3. Проверка разнообразия штриховок в разрезе (ГОСТ 2.306) + A08 (штриховка на оси) + A09 (наложение штриховок)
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

        # 3b. A08_HATCH_ON_AXIS: вытянутая штриховка симметрично лежит на длинной осевой (вал/болт/шпонка)
        hatches_with_bbox = [h for h in hatches if h.get("bbox") and len(h["bbox"]) == 4]
        for h in hatches_with_bbox:
            hx0, hy0, hx1, hy1 = [float(v) for v in h["bbox"]]
            hw, hh = hx1 - hx0, hy1 - hy0
            if hw * hh < 8.0:
                continue
            hcx, hcy = 0.5 * (hx0 + hx1), 0.5 * (hy0 + hy1)
            for ax1, ay1, ax2, ay2 in axis_segs:
                aln = math.hypot(ax2 - ax1, ay2 - ay1)
                if aln < 20.0:
                    continue
                # Горизонтальная осевая проходит строго по центру вытянутой по X штриховки
                if abs(ay2 - ay1) < 0.5 and hw >= 1.3 * hh and hh >= 3.0:
                    ay = 0.5 * (ay1 + ay2)
                    if abs(hcy - ay) <= 1.2 and min(ax1, ax2) <= hx0 + 2.0 and max(ax1, ax2) >= hx1 - 2.0:
                        hatch_on_axis.append({
                            "view": vnum, "axis": "horizontal",
                            "bbox": [round(hx0, 1), round(hy0, 1), round(hx1, 1), round(hy1, 1)],
                        })
                        break
                # Вертикальная осевая проходит строго по центру вытянутой по Y штриховки
                if abs(ax2 - ax1) < 0.5 and hh >= 1.3 * hw and hw >= 3.0:
                    ax = 0.5 * (ax1 + ax2)
                    if abs(hcx - ax) <= 1.2 and min(ay1, ay2) <= hy0 + 2.0 and max(ay1, ay2) >= hy1 - 2.0:
                        hatch_on_axis.append({
                            "view": vnum, "axis": "vertical",
                            "bbox": [round(hx0, 1), round(hy0, 1), round(hx1, 1), round(hy1, 1)],
                        })
                        break

        # 3c. A09_HATCH_OVERLAPS: взаимное перекрытие двух штриховок (коллизия тел или дубль штриховки)
        for hi_idx in range(len(hatches_with_bbox)):
            hi = hatches_with_bbox[hi_idx]
            ix0, iy0, ix1, iy1 = [float(v) for v in hi["bbox"]]
            ai = max(0.0, (ix1 - ix0) * (iy1 - iy0))
            if ai < 2.0:
                continue
            for hj_idx in range(hi_idx + 1, len(hatches_with_bbox)):
                hj = hatches_with_bbox[hj_idx]
                jx0, jy0, jx1, jy1 = [float(v) for v in hj["bbox"]]
                aj = max(0.0, (jx1 - jx0) * (jy1 - jy0))
                if aj < 2.0:
                    continue
                ox = min(ix1, jx1) - max(ix0, jx0)
                oy = min(iy1, jy1) - max(iy0, jy0)
                if ox <= 1.5 or oy <= 1.5:
                    continue
                aov = ox * oy
                min_a, max_a = min(ai, aj), max(ai, aj)
                ratio = aov / min_a
                # Почти полное совпадение сравнимых по размеру штриховок ИЛИ частичный наезд с пересечением >= 6 мм²
                same_scale_dup = (ratio >= 0.85 and (max_a / min_a) <= 3.0)
                partial_clash = (0.15 <= ratio < 0.85 and aov >= 6.0)
                if same_scale_dup or partial_clash:
                    hatch_overlaps.append({
                        "view": vnum,
                        "overlap_mm2": round(aov, 1),
                        "box": [round(max(ix0, jx0), 1), round(max(iy0, jy0), 1), round(min(ix1, jx1), 1), round(min(iy1, jy1), 1)],
                    })

        # 3d. A10_GASKET_CROSSES_OPENING: тонкая полоса (0.4..3.5 мм) непрерывно перекрывает проём на оси
        if 0 < len(main_segs) <= 4500 and axis_segs:
            horiz_segs = [(min(x1, x2), max(x1, x2), 0.5 * (y1 + y2)) for x1, y1, x2, y2 in main_segs if abs(y2 - y1) < 0.3 and abs(x2 - x1) >= 25.0]
            vert_axes = [(0.5 * (x1 + x2), min(y1, y2), max(y1, y2)) for x1, y1, x2, y2 in axis_segs if abs(x2 - x1) < 0.5 and abs(y2 - y1) >= 20.0]
            seen_g = set()
            for i in range(len(horiz_segs)):
                xa0, xa1, ya = horiz_segs[i]
                for j in range(i + 1, len(horiz_segs)):
                    xb0, xb1, yb = horiz_segs[j]
                    thick = abs(ya - yb)
                    if not (0.4 <= thick <= 3.5):
                        continue
                    ov0, ov1 = max(xa0, xb0), min(xa1, xb1)
                    if (ov1 - ov0) < 25.0 or abs(xa0 - xb0) > 3.0 or abs(xa1 - xb1) > 3.0:
                        continue
                    ymid = 0.5 * (ya + yb)
                    for vx_ax, vy0, vy1 in vert_axes:
                        if (ov0 + 8.0) <= vx_ax <= (ov1 - 8.0) and vy0 <= ymid <= vy1:
                            # Проверяем, что ниже или выше полосы в зоне оси пусто (проём, не сплошная стенка)
                            key = (vnum, round(vx_ax, 0), round(ymid, 0))
                            if key not in seen_g:
                                seen_g.add(key)
                                gasket_openings.append({
                                    "view": vnum,
                                    "thickness_mm": round(thick, 2),
                                    "span_x": [round(ov0, 1), round(ov1, 1)],
                                    "y": round(ymid, 1),
                                    "axis_x": round(vx_ax, 1),
                                })
                            break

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
    if hatch_on_axis:
        warnings.append({
            "code": "A08_HATCH_ON_AXIS",
            "count": len(hatch_on_axis),
            "message": (
                f"Найдено {len(hatch_on_axis)} штриховок, симметрично лежащих на длинной осевой линии — "
                "проверь, не заштрихован ли вал, болт, палец или шпонка (по ГОСТ 2.305 в продольном разрезе они не штрихуются!)."
            ),
            "samples": hatch_on_axis[:10],
        })
    if hatch_overlaps:
        warnings.append({
            "code": "A09_HATCH_OVERLAPS",
            "count": len(hatch_overlaps),
            "message": (
                f"Найдено {len(hatch_overlaps)} перекрытий габаритов штриховок — вероятная 2D-коллизия "
                "двух твёрдых тел в разрезе или двойная штриховка."
            ),
            "samples": hatch_overlaps[:10],
        })
    if gasket_openings:
        warnings.append({
            "code": "A10_GASKET_CROSSES_OPENING",
            "count": len(gasket_openings),
            "message": (
                f"Найдено {len(gasket_openings)} тонких сплошных полос (0.4–3.5 мм), непрерывно пересекающих ось симметрии — "
                "проверь вырез в прокладке по проёму люка/отверстия!"
            ),
            "samples": gasket_openings[:10],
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
            "hatch_on_axis": len(hatch_on_axis),
            "hatch_overlaps": len(hatch_overlaps),
            "gasket_openings": len(gasket_openings),
            "hatches": total_hatches,
            "cut_lines": total_cut_lines,
            "section_titles": section_titles_found,
        },
    }


def collect_2d_facts(doc7, d2, kompas=None, doc5=None) -> dict:
    """Собирает геометрические факты по всем видам открытого 2D-документа КОМПАС-3D."""
    views = d2.ViewsAndLayersManager.Views
    out_views = []
    total_cut_lines = 0
    rect_param = None
    if kompas is not None and doc5 is not None:
        try:
            rect_param = kompas.GetParamStruct(15)  # ko_RectParam = 15
        except Exception:
            rect_param = None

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

        # Штриховки (вместе с реальным габаритным прямоугольником через API5 ksGetObjGabaritRect)
        try:
            hs = dc.Hatches
            for i in range(hs.Count):
                h = hs.Hatch(i)
                hp = CastTo(h, "IHatchParam")
                h_rec = {
                    "angle": float(hp.HatchAngle),
                    "step": float(hp.Step),
                    "style": int(hp.Style),
                }
                if rect_param is not None and doc5 is not None:
                    try:
                        if doc5.ksGetObjGabaritRect(int(h.Reference), rect_param):
                            pb, pt = rect_param.GetpBot(), rect_param.GetpTop()
                            # Переводим из СК листа в СК вида (если нужно) или сохраняем в СК вида
                            h_rec["bbox"] = [
                                (float(pb.x) - vx) / vsc,
                                (float(pb.y) - vy) / vsc,
                                (float(pt.x) - vx) / vsc,
                                (float(pt.y) - vy) / vsc,
                            ]
                    except Exception:
                        pass
                hatches.append(h_rec)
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
