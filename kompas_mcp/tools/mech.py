# -*- coding: utf-8 -*-
"""Зубчатые колёса и передачи для KOMPAS-3D MCP.

В API КОМПАСа шестерён НЕТ (поиск по справке: «шестерня», «зуб», «эвольвента» —
ничего). В КОМПАСе колесо строит приложение «Вал-шестерня», а через COM такого
интерфейса не выдают. Поэтому геометрия считается здесь по ГОСТ 16532 (передача
эвольвентная цилиндрическая) и строится обычным выдавливанием профиля.

Проверка результата двойная:
  1) расчётная масса = площадь профиля (формула шнурков) × ширина × плотность;
     её сверяем с массой, которую вернул КОМПАС (допуск 2 %);
  2) габарит по X и Y должен равняться диаметру вершин da = m·(z+2).

- kompas_gear:         одно колесо (эвольвентный профиль + выдавливание)
- kompas_transmission: расчёт передачи (i, a, da, df, шаг зацепления) + два колеса
"""
import json
import math
import re


# --------------------------------------------------------------------------- #
# Геометрия эвольвентного зуба
# --------------------------------------------------------------------------- #
def involute_gear_points(module_mm: float, teeth: int, pressure_deg: float = 20.0,
                         samples: int = 10, backlash_mm: float = 0.0,
                         addendum_factor: float = 1.0,
                         dedendum_factor: float = 1.25):
    """Замкнутый контур зубчатого колеса (список [x, y]) по ГОСТ 16532.

    Строится без зацепления с конкретной парой: половина угловой толщины зуба на
    делительной окружности = π/(2z), фланги — эвольвенты от основной окружности
    db = d·cos α до окружности вершин da = m(z+2).

    backlash_mm — боковой зазор: уменьшает толщину зуба на величину зазора.
    """
    m = float(module_mm)
    z = int(teeth)
    if m <= 0:
        raise ValueError("модуль должен быть > 0")
    if z < 6:
        raise ValueError("число зубьев должно быть >= 6 (меньше — подрезание)")
    alpha = math.radians(float(pressure_deg))
    d = m * z
    da = d + 2 * addendum_factor * m
    df = d - 2 * dedendum_factor * m
    db = d * math.cos(alpha)
    rb, ra, rf = db / 2.0, da / 2.0, max(df / 2.0, 0.05)
    inv_a = math.tan(alpha) - alpha

    pitch_half_angle = math.pi / (2 * z) - (backlash_mm / 2.0) / (d / 2.0)

    def half_angle(r):
        """Угол от оси зуба до эвольвенты на радиусе r."""
        if r <= rb:
            return pitch_half_angle + (inv_a - 0.0)
        ar = math.acos(min(1.0, rb / r))
        return pitch_half_angle + inv_a - (math.tan(ar) - ar)

    step = 2.0 * math.pi / z
    pts = []
    # Радиус начала фланга: основная окружность (ниже неё эвольвенты нет)
    r_start = max(rb, rf)
    for k in range(z):
        base = k * step
        # левая ножка: от окружности впадин вверх по радиусу
        pts.append([rf * math.cos(base - half_angle(r_start) - 0.15 * step / 2),
                    rf * math.sin(base - half_angle(r_start) - 0.15 * step / 2)])
        pts.append([r_start * math.cos(base - half_angle(r_start)),
                    r_start * math.sin(base - half_angle(r_start))])
        # левый фланг наружу
        for i in range(1, samples + 1):
            r = r_start + (ra - r_start) * i / samples
            a = base - half_angle(r)
            pts.append([r * math.cos(a), r * math.sin(a)])
        # дуга вершины
        for i in range(1, 4):
            a = base - half_angle(ra) + 2 * half_angle(ra) * i / 4
            pts.append([ra * math.cos(a), ra * math.sin(a)])
        # правый фланг внутрь
        for i in range(samples, 0, -1):
            r = r_start + (ra - r_start) * i / samples
            a = base + half_angle(r)
            pts.append([r * math.cos(a), r * math.sin(a)])
        # правая ножка
        pts.append([rf * math.cos(base + half_angle(r_start) + 0.15 * step / 2),
                    rf * math.sin(base + half_angle(r_start) + 0.15 * step / 2)])
    return pts


def polygon_area(points):
    """Площадь замкнутого контура (формула шнурков) — для проверки массы."""
    s = 0.0
    n = len(points)
    for i in range(n):
        x1, y1 = points[i]
        x2, y2 = points[(i + 1) % n]
        s += x1 * y2 - x2 * y1
    return abs(s) / 2.0


def gear_dimensions(module_mm: float, teeth: int, pressure_deg: float = 20.0):
    """Основные размеры колеса по ГОСТ 16532."""
    m, z = float(module_mm), int(teeth)
    d = m * z
    return {
        "module_mm": m, "teeth": z, "pressure_angle_deg": float(pressure_deg),
        "d_pitch_mm": round(d, 4),
        "d_base_mm": round(d * math.cos(math.radians(pressure_deg)), 4),
        "d_tip_mm": round(d + 2 * m, 4),
        "d_root_mm": round(d - 2.5 * m, 4),
        "circular_pitch_mm": round(math.pi * m, 4),
        "tooth_thickness_mm": round(math.pi * m / 2, 4),
    }


def transmission_check(module_mm: float, z1: int, z2: int,
                       pressure_deg: float = 20.0, center_mm=None):
    """Расчёт передачи: i, межосевое, суммарное перекрытие (по модулю)."""
    m = float(module_mm)
    d1, d2 = m * int(z1), m * int(z2)
    a = (d1 + d2) / 2.0
    al = math.radians(pressure_deg)
    da1, da2 = d1 + 2 * m, d2 + 2 * m
    db1, db2 = d1 * math.cos(al), d2 * math.cos(al)
    # коэффициент торцевого перекрытия для прямозубой передачи
    eps = (math.sqrt(da1 ** 2 - db1 ** 2) + math.sqrt(da2 ** 2 - db2 ** 2)
           - 2 * a * math.sin(al)) / (2 * math.pi * m * math.cos(al))
    res = {
        "module_mm": m, "z1": int(z1), "z2": int(z2),
        "ratio_i": round(int(z2) / int(z1), 4),
        "d1_mm": round(d1, 4), "d2_mm": round(d2, 4),
        "center_distance_mm": round(a, 4),
        "contact_ratio": round(eps, 3),
        "permissible": {
            "contact_ratio_ok": eps >= 1.2,
            "teeth_min_ok": min(int(z1), int(z2)) >= 17,
        },
    }
    if center_mm is not None:
        res["center_requested_mm"] = float(center_mm)
        res["center_delta_mm"] = round(float(center_mm) - a, 4)
    return res


def register(mcp, srv):
    """Регистрация инструментов шестерён и передач."""

    @mcp.tool()
    def kompas_gear(module: float, teeth: int, width: float, pressure_angle: float = 20.0,
                    bore: float = 0.0, backlash: float = 0.0, samples: int = 10,
                    density: float = 7.856, document: str = "", save_path: str = "") -> str:
        """Построить эвольвентное цилиндрическое зубчатое колесо в активной детали.

        module, teeth, width — модуль (мм), число зубьев, ширина венца (мм).
        pressure_angle — угол зацепления (по умолчанию 20° по ГОСТ 13755).
        bore — диаметр центрального отверстия (0 — без отверстия).
        backlash — боковой зазор (мм), уменьшает толщину зуба.
        samples — точек на фланг эвольвенты (10 хватает; больше — точнее, медленнее).

        В API КОМПАСа шестерён нет: профиль считается здесь по ГОСТ 16532 и
        выдавливается (kompas_shape). Проверка: масса модели сверяется с
        расчётной = площадь профиля × ширина × плотность (допуск 2 %), а габарит —
        с диаметром вершин m(z+2). Несовпадение — ошибка, а не тихий успех.
        """
        try:
            pts = involute_gear_points(module, teeth, pressure_angle, samples=samples,
                                       backlash_mm=backlash)
            dims = gear_dimensions(module, teeth, pressure_angle)
            area = polygon_area(pts)
            expect_g = area * float(width) * float(density) / 1000.0
        except Exception as e:
            return f"Failed: {e}"

        prims = [{"poly": [[round(x, 4), round(y, 4)] for x, y in pts]}]
        res = srv.kompas_shape(op="base", depth=float(width), profile=json.dumps(prims),
                               document=document)
        if isinstance(res, str) and res.startswith("Failed"):
            return res
        out = {"dimensions": dims, "profile": {"points": len(pts),
                                              "area_mm2": round(area, 1)},
               "expected_mass_g": round(expect_g, 2), "shape": str(res)[:300]}

        if float(bore) > 0:
            hole = srv.kompas_hole(at=f"[0,0,{float(width)}]", diameter=float(bore),
                                   through=True, document=document)
            out["bore"] = str(hole)[:200]
            # отверстие вычитает объём: учитываем это в ожидаемой массе
            expect_g -= math.pi * (float(bore) / 2.0) ** 2 * float(width) * float(density) / 1000.0
            out["expected_mass_g"] = round(expect_g, 2)

        meas = srv.kompas_measure()
        out["measure"] = str(meas)[:300]
        try:
            ms = str(meas)
            mass = float(ms.split("TopPart.Mass):")[1].split()[0])
            gab = ms.split("Gabarit:")[1].split("Mass")[0]
            spans = re.findall(r"(-?\d+\.?\d*)\.\.(-?\d+\.?\d*)", gab)
            dx = abs(float(spans[0][1]) - float(spans[0][0])) if spans else None
            da = dims["d_tip_mm"]
            ok_mass = abs(mass - expect_g) / expect_g < 0.02
            out["check"] = {"mass_g": round(mass, 2), "mass_expected_g": round(expect_g, 2),
                            "mass_ok": ok_mass,
                            "tip_diameter_mm": round(dx, 3) if dx else None,
                            "tip_expected_mm": da,
                            "tip_ok": bool(dx and abs(dx - da) < 0.2)}
            if not (ok_mass and out["check"]["tip_ok"]):
                out["check"]["hint"] = ("профиль не совпал с расчётом — проверь модуль, "
                                        "число зубьев и samples")
        except Exception as e:
            out["check"] = {"error": f"не удалось прочитать замер: {e}"}

        if save_path:
            out["saved"] = str(srv.kompas_save_document(path=save_path))[:200]
        return json.dumps(out, ensure_ascii=False)

    @mcp.tool()
    def kompas_transmission(module: float, z1: int, z2: int, width: float = 10.0,
                            pressure_angle: float = 20.0, build: bool = False,
                            out_dir: str = "") -> str:
        """Расчёт зубчатой передачи + (по желанию) построение обоих колёс.

        Считает: передаточное i, делительные диаметры, межосевое расстояние,
        коэффициент торцевого перекрытия (норма ≥ 1,2) и минимальное число зубьев
        без подрезания (17 при 20°). build=True — создаёт два документа-детали
        (если задан out_dir — сохраняет туда .m3d)."""
        info = transmission_check(module, z1, z2, pressure_angle)
        res = {"calculation": info, "built": []}
        if not build:
            return json.dumps(res, ensure_ascii=False)
        for idx, z in enumerate((z1, z2), start=1):
            srv.kompas_create_document(doc_type="part")
            path = ""
            if out_dir:
                import os
                path = os.path.join(out_dir, f"gear_z{z}_m{module:g}.m3d")
            one = kompas_gear(module=module, teeth=int(z), width=float(width),
                              pressure_angle=float(pressure_angle), save_path=path)
            srv.kompas_close_document(save=False)
            res["built"].append({"z": int(z), "result": one[:400]})
        return json.dumps(res, ensure_ascii=False)

    return ["kompas_gear", "kompas_transmission"]
