# -*- coding: utf-8 -*-
"""Офлайн-проверки геометрии шестерён и передач (без COM)."""
import math

from kompas_mcp.tools.mech import (
    gear_dimensions,
    involute_gear_points,
    polygon_area,
    transmission_check,
)


def test_polygon_area_square():
    assert polygon_area([[0, 0], [10, 0], [10, 10], [0, 10]]) == 100.0


def test_involute_profile_fits_dimensions():
    m, z = 2.0, 20
    pts = involute_gear_points(m, z)
    dims = gear_dimensions(m, z)
    r_max = max(math.hypot(x, y) for x, y in pts)
    r_min = min(math.hypot(x, y) for x, y in pts)
    # вершины — по диаметру вершин da = m(z+2), впадины — не глубже df
    assert abs(r_max * 2 - dims["d_tip_mm"]) < 0.05
    assert r_min * 2 >= dims["d_root_mm"] - 0.5
    assert r_min * 2 < dims["d_pitch_mm"]


def test_involute_area_between_root_and_tip_circles():
    m, z = 2.0, 20
    pts = involute_gear_points(m, z)
    area = polygon_area(pts)
    a_tip = math.pi * (m * (z + 2) / 2) ** 2
    a_root = math.pi * (m * (z - 2.5) / 2) ** 2
    assert a_root < area < a_tip
    # у зуба площадь ближе к середине, чем к вершинам окружностей
    assert 0.35 * (a_tip - a_root) < area - a_root < 0.75 * (a_tip - a_root)


def test_gear_points_closed_and_scaled_by_teeth():
    m = 2.0
    n20 = len(involute_gear_points(m, 20))
    n40 = len(involute_gear_points(m, 40))
    assert n40 == 2 * n20          # точек на зуб одинаково
    assert n20 > 100


def test_gear_dimensions_match_standards():
    d = gear_dimensions(2.0, 20)
    assert d["d_pitch_mm"] == 40.0
    assert d["d_tip_mm"] == 44.0
    assert d["d_root_mm"] == 35.0
    assert abs(d["circular_pitch_mm"] - 2 * math.pi) < 1e-3   # значения округлены до 4 знаков
    assert abs(d["tooth_thickness_mm"] - math.pi) < 1e-3


def test_transmission_ratio_and_center():
    t = transmission_check(2.0, 20, 40)
    assert t["ratio_i"] == 2.0
    assert t["center_distance_mm"] == 60.0
    assert t["d1_mm"] == 40.0 and t["d2_mm"] == 80.0
    assert 1.2 <= t["contact_ratio"] <= 2.0        # торцевое перекрытие прямозубой
    assert t["permissible"]["contact_ratio_ok"] is True
    assert t["permissible"]["teeth_min_ok"] is True


def test_transmission_center_delta_reported():
    t = transmission_check(2.0, 20, 40, center_mm=61.0)
    assert t["center_delta_mm"] == 1.0


def test_gear_rejects_sub_cut_tooth_count():
    import pytest
    with pytest.raises(ValueError):
        involute_gear_points(2.0, 5)
