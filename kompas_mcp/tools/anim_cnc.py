# -*- coding: utf-8 -*-
"""Анимация сборки и ЧПУ (G-код) для KOMPAS-3D MCP.

Чего в КОМПАСе нет (проверено по справке SDK):
  * анимации в API нет — есть только флаг ksRedrawAnimation (перерисовка сцены).
    Поэтому анимация делается покадрово: поворот компонента/перестроение модели →
    снимок окна → сборка GIF.
  * ЧПУ/CAM в API нет вообще (ни «траектория инструмента», ни «toolpath»;
    IMeate3DCamGear — это сопряжение кулачкового механизма, не фрезеровка).
    Поэтому G-код формируется здесь по 2.5D-контуру, а не берётся из КОМПАСа.

- kompas_animate:       покадровая анимация вращения компонента сборки → GIF
- kompas_cnc_contour:   2.5D-контур (фрезеровка/лазер/плазма) по полигону → G-код
"""
import json
import math
import os
import re
import time

DEG = math.pi / 180.0


# --------------------------------------------------------------------------- #
# Анимация
# --------------------------------------------------------------------------- #
def rotation_matrix(angle_deg: float, axis: str = "z", origin=(0.0, 0.0, 0.0)):
    """Матрица 4x4 (16 чисел, по строкам) — поворот вокруг оси через `origin`.

    origin по умолчанию — начало координат сборки; для вращения детали «на месте»
    передавай её собственное положение (animate берёт его из dry_run kompas_move).
    """
    a = angle_deg * DEG
    c, s = math.cos(a), math.sin(a)
    ox, oy, oz = (float(v) for v in origin)
    ax = (axis or "z").strip().lower()
    if ax == "z":
        m = [[c, -s, 0, ox], [s, c, 0, oy], [0, 0, 1, oz], [0, 0, 0, 1]]
    elif ax == "x":
        m = [[1, 0, 0, ox], [0, c, -s, oy], [0, s, c, oz], [0, 0, 0, 1]]
    elif ax == "y":
        m = [[c, 0, s, ox], [0, 1, 0, oy], [-s, 0, c, oz], [0, 0, 0, 1]]
    else:
        raise ValueError("axis должен быть x | y | z")
    return [round(v, 9) for row in m for v in row]


# --------------------------------------------------------------------------- #
# ЧПУ: контур → G-код
# --------------------------------------------------------------------------- #
def contour_length(points, closed=True):
    """Длина контура в мм (для оценки времени обработки)."""
    total = 0.0
    n = len(points)
    last = n if closed else n - 1
    for i in range(last):
        x1, y1 = points[i]
        x2, y2 = points[(i + 1) % n]
        total += math.hypot(x2 - x1, y2 - y1)
    return total


def offset_polygon(points, distance):
    """Смещение замкнутого контура наружу на `distance` (простое, по нормалям).

    Для выпуклых и слабо вогнутых контуров этого достаточно; самопересечения
    не устраняются — если контур с глубокими впадинами, строй смещённый контур
    в CAD и передавай его готовым (offset=0).
    """
    if abs(distance) < 1e-9:
        return [list(p) for p in points]
    n = len(points)
    out = []
    for i in range(n):
        x0, y0 = points[(i - 1) % n]
        x1, y1 = points[i]
        x2, y2 = points[(i + 1) % n]
        # единичные нормали соседних сегментов
        n1 = ((y1 - y0), -(x1 - x0))
        n2 = ((y2 - y1), -(x2 - x1))
        l1 = math.hypot(*n1) or 1.0
        l2 = math.hypot(*n2) or 1.0
        u1 = (n1[0] / l1, n1[1] / l1)
        u2 = (n2[0] / l2, n2[1] / l2)
        # miter-смещение: на прямом углу даёт полный сдвиг по обеим осям
        # (проверка: квадрат 100x60 со смещением 3 -> углы (-3,-3), а не (-2.12,-2.12))
        dot = u1[0] * u2[0] + u1[1] * u2[1]
        denom = 1.0 + dot
        if denom < 1e-6:            # разворот на 180° — смещать некуда
            denom = 1e-6
        dx = distance * (u1[0] + u2[0]) / denom
        dy = distance * (u1[1] + u2[1]) / denom
        out.append([x1 + dx, y1 + dy])
    return out


def contour_gcode(points, depth_total, depth_step, feed=400.0, plunge=120.0,
                  safe_z=5.0, spindle=8000, tool_d=6.0, climb=True,
                  coolant=True, decimals=3):
    """G-код 2.5D-контура: G21/G90, фреза идёт по контуру за N проходов.

    Коррекция на радиус инструмента НЕ применяется: контур должен быть уже
    смещён (offset) — либо включи G41/G42 в стойке.
    Возвращает (текст, сводка).
    """
    pts = [[float(p[0]), float(p[1])] for p in points]
    if len(pts) < 3:
        raise ValueError("контуру нужно минимум 3 точки")
    if depth_step <= 0 or depth_total <= 0:
        raise ValueError("depth_total и depth_step должны быть > 0")
    passes = max(1, int(math.ceil(abs(depth_total) / abs(depth_step))))
    if not climb:
        pts = list(reversed(pts))
    length = contour_length(pts)
    fmt = f"{{:.{decimals}f}}"
    L = ["%", "G21 G90 G94 G17", f"(KOMPAS-3D contour, tool D{tool_d:g} mm)",
         f"(contour length {length:.1f} mm, passes {passes})",
         f"G0 Z{fmt.format(safe_z)}", f"S{int(spindle)} M3"]
    if coolant:
        L.append("M8")
    for k in range(1, passes + 1):
        z = -abs(depth_total) * k / passes
        L.append(f"(pass {k}/{passes} Z{fmt.format(z)})")
        L.append(f"G0 X{fmt.format(pts[0][0])} Y{fmt.format(pts[0][1])}")
        L.append(f"G0 Z{fmt.format(safe_z)}")
        L.append(f"G1 Z{fmt.format(z)} F{plunge:g}")
        for x, y in pts[1:]:
            L.append(f"G1 X{fmt.format(x)} Y{fmt.format(y)} F{feed:g}")
        L.append(f"G1 X{fmt.format(pts[0][0])} Y{fmt.format(pts[0][1])} F{feed:g}")
    L.append(f"G0 Z{fmt.format(safe_z)}")
    if coolant:
        L.append("M9")
    L += ["M5", "G0 X0 Y0", "M30", "%"]
    total_len = length * passes
    summary = {"points": len(pts), "contour_length_mm": round(length, 2),
               "passes": passes, "depth_total_mm": depth_total,
               "total_cut_mm": round(total_len, 2),
               "feed_mm_min": feed, "est_minutes": round(total_len / feed, 2),
               "radius_comp": "нет — смещай контур (offset) или включи G41/G42"}
    return "\n".join(L) + "\n", summary


def register(mcp, srv):
    """Регистрация инструментов анимации и ЧПУ."""

    @mcp.tool()
    def kompas_animate(component: str = "#1", axis: str = "z", angle_total: float = 360.0,
                       frames: int = 24, gif_path: str = "", max_px: int = 700,
                       document: str = "") -> str:
        """Анимация сборки: поворот компонента покадрово → GIF.

        В API КОМПАСа анимации нет (есть только флаг перерисовки ksRedrawAnimation),
        поэтому кадры делаются честно: ставим компоненту новую матрицу поворота,
        перестраиваем, снимаем окно, собираем GIF.

        component — '#N' или часть имени; axis — x|y|z; angle_total — на сколько
        градусов крутим за всю анимацию; frames — число кадров (24 = плавно).
        Возвращает путь к GIF, число кадров, размер и время.
        """
        from PIL import Image

        frames = max(2, min(120, int(frames)))
        axis = (axis or "z").strip().lower()
        if axis not in ("x", "y", "z"):
            return "Failed: axis должен быть x | y | z."
        t0 = time.time()
        # '#N' kompas_move в match не понимает — для него индекс идёт в which
        comp = (component or "").strip()
        if comp.startswith("#") and comp[1:].isdigit():
            match, which = "", int(comp[1:])
        else:
            match, which = comp, "one"
        origin = (0.0, 0.0, 0.0)
        try:
            dry = srv.kompas_move(match=match, which=which, dry_run=True, document=document)
            m_origin = re.search(r"at \(([-\d.]+),\s*([-\d.]+),\s*([-\d.]+)\)", str(dry))
            if m_origin:
                origin = tuple(float(v) for v in m_origin.groups())
        except Exception:
            pass
        out_dir = os.path.dirname(os.path.abspath(gif_path)) if gif_path else ""
        if gif_path and out_dir:
            os.makedirs(out_dir, exist_ok=True)
        images, errors = [], []
        for i in range(frames):
            ang = float(angle_total) * i / (frames - 1)
            mat = ",".join(str(v) for v in rotation_matrix(ang, axis, origin))
            mv = srv.kompas_move(match=match, matrix=mat, which=which, document=document)
            if isinstance(mv, str) and mv.startswith("Failed"):
                return f"Failed: кадр {i}: {mv[:200]}"
            shot = srv.kompas_screenshot(region="window", max_px=int(max_px))
            path = None
            if isinstance(shot, str):
                for tok in shot.replace("\n", " ").split():
                    if tok.lower().endswith(".png") and os.path.exists(tok):
                        path = tok
                if path is None and os.path.exists(shot.strip()):
                    path = shot.strip()
            if path is None:
                errors.append(f"кадр {i}: не найден PNG в ответе screenshot")
                continue
            images.append(Image.open(path).convert("RGB"))
        if not images:
            return "Failed: ни один кадр не снят — " + "; ".join(errors[:3])
        if not gif_path:
            gif_path = os.path.join(os.environ.get("TEMP", "."), "kompas_animate.gif")
        images[0].save(gif_path, save_all=True, append_images=images[1:],
                       duration=int(1000 * 2 / frames), loop=0)
        return json.dumps({"gif": gif_path, "frames": len(images),
                           "size_bytes": os.path.getsize(gif_path),
                           "elapsed_s": round(time.time() - t0, 1),
                           "errors": errors[:3]}, ensure_ascii=False)

    @mcp.tool()
    def kompas_cnc_gcode(profile: str, depth_total: float, depth_step: float = 2.0,
                         tool_d: float = 6.0, feed: float = 400.0, plunge: float = 120.0,
                         safe_z: float = 5.0, spindle: int = 8000, climb: bool = True,
                         coolant: bool = True, out_path: str = "") -> str:
        """G-код 2.5D-контура по полигону (фрезеровка/лазер/плазма).

        В API КОМПАСа CAM нет (поиск по справке: «ЧПУ», «toolpath» — пусто),
        поэтому траектория считается здесь: контур за N проходов на глубину.

        profile — JSON: [[x,y],[x,y],...] или {"poly":[[x,y],...]} (замкнутый контур),
                  либо {"offset": 3.0, "points": [...]} — сместить контур наружу на 3 мм
                  (эквидистанта под радиус фрезы, простая, без устранения самопересечений).
        depth_total — общая глубина, depth_step — съём за проход.
        Коррекция на радиус в G-коде НЕ включается: либо смещай контур, либо G41/G42.

        Возвращает файл .nc, длину контура, число проходов и оценку времени.
        """
        try:
            data = json.loads(profile) if isinstance(profile, str) else profile
            if isinstance(data, dict):
                pts = data.get("points") or data.get("poly") or []
                off = float(data.get("offset", 0.0) or 0.0)
            else:
                pts, off = data, 0.0
            pts = [[float(p[0]), float(p[1])] for p in pts]
            if off:
                pts = offset_polygon(pts, off)
            text, summary = contour_gcode(pts, float(depth_total), float(depth_step),
                                         feed=float(feed), plunge=float(plunge),
                                         safe_z=float(safe_z), spindle=int(spindle),
                                         tool_d=float(tool_d), climb=bool(climb),
                                         coolant=bool(coolant))
        except Exception as e:
            return f"Failed: {e}"
        if not out_path:
            out_path = os.path.join(os.environ.get("TEMP", "."), "kompas_contour.nc")
        os.makedirs(os.path.dirname(os.path.abspath(out_path)) or ".", exist_ok=True)
        with open(out_path, "w", encoding="utf-8", newline="\n") as f:
            f.write(text)
        summary.update({"file": out_path, "lines": text.count("\n"),
                        "size_bytes": os.path.getsize(out_path)})
        return json.dumps(summary, ensure_ascii=False)

    return ["kompas_animate", "kompas_cnc_gcode"]
