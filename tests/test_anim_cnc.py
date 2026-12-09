# -*- coding: utf-8 -*-
"""Офлайн-проверки анимации (матрицы) и G-кода (без COM)."""
import math

import pytest

from kompas_mcp.tools.anim_cnc import (
    contour_gcode,
    contour_length,
    offset_polygon,
    rotation_matrix,
)

SQ = [[0, 0], [100, 0], [100, 60], [0, 60]]


def test_contour_length_rectangle():
    assert contour_length(SQ) == 320.0
    assert contour_length([[0, 0], [3, 4]], closed=False) == 5.0


def test_offset_polygon_outward_and_inward_miter():
    out = offset_polygon(SQ, 3.0)
    assert [round(v, 6) for v in out[0]] == [-3.0, -3.0]
    assert [round(v, 6) for v in out[2]] == [103.0, 63.0]
    inside = offset_polygon(SQ, -3.0)
    assert [round(v, 6) for v in inside[0]] == [3.0, 3.0]


def test_offset_zero_returns_copy():
    assert offset_polygon(SQ, 0.0) == [[float(x), float(y)] for x, y in SQ]


def test_gcode_passes_and_length():
    text, summary = contour_gcode(SQ, depth_total=6.0, depth_step=2.0, feed=400.0)
    assert summary["passes"] == 3
    assert summary["total_cut_mm"] == 960.0
    assert summary["est_minutes"] == 2.4
    assert text.startswith("%")
    assert text.rstrip().endswith("%")
    assert "G21 G90" in text
    assert text.count("(pass ") == 3
    assert "M30" in text
    # коррекция на радиус не включается автоматически — об этом сказано в ответе
    assert "G41" in summary["radius_comp"]


def test_gcode_rejects_bad_input():
    with pytest.raises(ValueError):
        contour_gcode([[0, 0], [1, 1]], 5.0, 2.0)
    with pytest.raises(ValueError):
        contour_gcode(SQ, 0.0, 2.0)


def test_gcode_climb_reverses_direction():
    a, _ = contour_gcode(SQ, 2.0, 2.0, climb=True)
    b, _ = contour_gcode(SQ, 2.0, 2.0, climb=False)
    assert a != b


def test_rotation_matrix_spin_in_place_keeps_origin():
    m = rotation_matrix(90, "z", origin=(0, 30, 5))
    # последний столбец матрицы — перенос: деталь остаётся на месте
    assert m[3] == 0.0 and m[7] == 30.0 and m[11] == 5.0
    # поворот на 90°: cos=0, sin=1
    assert m[0] == 0.0 and m[1] == -1.0 and m[4] == 1.0


def test_rotation_matrix_axes():
    for ax in ("x", "y", "z"):
        m = rotation_matrix(0, ax)
        assert len(m) == 16
        assert m[15] == 1.0
    with pytest.raises(ValueError):
        rotation_matrix(10, "q")
