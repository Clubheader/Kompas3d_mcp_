# -*- coding: utf-8 -*-
"""Офлайн unit-тесты для оптимизаций v0.3 и новых инструментов КОМПАС-3D MCP:
- SQLite FTS5 кэш справки SDK (kompas_mcp.indexes.sdk_index);
- ленивый SQLite-индекс COM API (kompas_mcp.indexes.api_index);
- офлайн-база ГОСТ/ОСТ по машиностроению и автопрому (kompas_gost);
- каталог и стандартные изделия (kompas_library);
- ЕСКД-обозначения и таблицы (kompas_eskd_symbols);
- расширенные инженерные операции 3D/сборок (kompas_cad_extra).
"""
import json
import os
import zipfile

import pytest

import api_index
import sdk_index
import server
from kompas_mcp.tools import cad_extra, eskd_symbols, gost, library


def _html_page(title: str, body: str) -> str:
    return (
        f"<!DOCTYPE html><html><head><title>{title}</title></head>"
        f"<body><!--ZOOMRESTART-->{body}<div class='topicfooter'>footer</div></body></html>"
    )


def test_new_v03_tools_registered_and_batchable():
    for name in ("kompas_gost", "kompas_library", "kompas_eskd_symbols", "kompas_cad_extra"):
        assert name in server._REGISTERED_TOOLS
        assert hasattr(server, name)
        assert name in server.BATCHABLE
        assert callable(server._unwrapped(name))
    assert "kompas_gost" in server.mcp.instructions
    assert "kompas_library" in server.mcp.instructions
    assert "kompas_eskd_symbols" in server.mcp.instructions
    assert "kompas_cad_extra" in server.mcp.instructions


def test_sdk_index_fts5_roundtrip_and_invalidation(tmp_path):
    zp = tmp_path / "sdk.zip"
    db = tmp_path / "sdk_fts5.db"
    with zipfile.ZipFile(zp, "w") as z:
        z.writestr("iextrusion.html", _html_page("Интерфейс IExtrusion", "<p>Выдавливание эскиза Depth</p>"))
        z.writestr(
            "iassociationviewelements.html",
            _html_page("Интерфейс IAssociationViewElements", "<p>Проецирует размеры вида</p>"),
        )
        z.writestr("other.html", _html_page("Прочее", "<p>просто текст</p>"))

    out_db = sdk_index.open_or_build_fts(str(zp), str(db))
    assert os.path.isfile(out_db)

    # Точное имя интерфейса
    r1 = sdk_index.search_fts(out_db, "IExtrusion", limit=5)
    assert r1 and r1[0]["p"] == "iextrusion.html"

    # Поиск подстроки без префикса I- (fallback LIKE)
    r2 = sdk_index.search_fts(out_db, "associationviewelements", limit=5)
    assert r2 and r2[0]["p"] == "iassociationviewelements.html"

    # Кириллица без учёта регистра
    r3 = sdk_index.search_fts(out_db, "ПРОЕЦИРУЕТ размеры", limit=5)
    assert [x["p"] for x in r3] == ["iassociationviewelements.html"]

    # Инвалидация при изменении ZIP
    with zipfile.ZipFile(zp, "w") as z:
        z.writestr("iextrusion.html", _html_page("Интерфейс IExtrusion", "<p>Выдавливание</p>"))
        z.writestr("ilibrarymanager.html", _html_page("Интерфейс ILibraryManager", "<p>Менеджер библиотек</p>"))
    sdk_index.open_or_build_fts(str(zp), str(db))
    r4 = sdk_index.search_fts(str(db), "ILibraryManager", limit=5)
    assert r4 and r4[0]["p"] == "ilibrarymanager.html"


def test_api_index_sqlite_lazy_cache(tmp_path):
    db = str(tmp_path / "api_index.db")
    sample = {
        "key": [12345],
        "classes": {
            "IBase": {"api": "api7", "bases": [], "doc": "", "props": {"Name": {"type": "str", "rw": True}}, "methods": {}},
            "IChild": {"api": "api7", "bases": ["IBase"], "doc": "", "props": {}, "methods": {"Run": {"args": ["X"], "ret": ""}}},
        },
        "enums": {
            "ksObj3dTypeEnum": {"page": "", "values": {"o3d_face": [6, "API 7: IChild"]}},
        },
    }
    api_index._write_sqlite_cache(db, sample)
    lazy = api_index._open_sqlite_cache(db, [12345])
    assert lazy is not None
    assert len(lazy["classes"]) == 2
    assert "IChild" in lazy["classes"]
    assert api_index.member(lazy, "IChild", "Name")["owner"] == "IBase"
    assert api_index.member(lazy, "IChild", "Run")["args"] == ["X"]
    assert api_index.o3d_interfaces(lazy) == {6: "IChild"}
    # Неверный ключ должен отвергать устаревший кэш
    assert api_index._open_sqlite_cache(db, [99999]) is None


def test_kompas_gost_all_actions():
    fn = server._unwrapped("kompas_gost")

    # 1. Расчёт посадки H7/g6 и H7/p6 на Ø30
    f_clear = json.loads(fn("fit", '{"diameter": 30, "fit": "H7/g6"}'))
    assert f_clear["fit_type"] == "с зазором"
    assert f_clear["hole"]["ES_um"] == 21 and f_clear["shaft"]["es_um"] == -7
    assert f_clear["clearance_min_um"] == 7 and f_clear["clearance_max_um"] == 41

    f_press = json.loads(fn("fit", '{"diameter": 30, "fit": "H7/p6"}'))
    assert f_press["fit_type"] == "с натягом"
    assert f_press["interference_max_um"] == 35

    f_single = json.loads(fn("fit", '{"diameter": 30, "fit": "k6"}'))
    assert f_single["kind"] == "вал" and f_single["lower_um"] == 2 and f_single["upper_um"] == 15

    # 2. Общие допуски ГОСТ 30893.1
    gt = json.loads(fn("general_tol", '{"size": 100, "class": "m"}'))
    assert gt["deviation_mm"] == "±0.3"

    # 3. Резьба M12 (крупная и автомобильный мелкий шаг M12x1.25) + моменты затяжки
    t1 = json.loads(fn("thread", '{"size": "M12"}'))
    assert t1["tap_drill_mm"] == 10.2 and t1["recommended_torque_Nm"]["class_10.9"] == 125.0
    t2 = json.loads(fn("thread", '{"size": "M12x1.25"}'))
    assert t2["pitch_mm"] == 1.25 and t2["tap_drill_mm"] == 10.75

    # 4. Шпонка ГОСТ 23360 (вал Ø35 -> 10×8)
    kw = json.loads(fn("keyway", '{"shaft_d": 35}'))
    assert kw["key_b_x_h_mm"] == [10, 8] and kw["shaft_groove_t1_mm"] == 5.0

    # 5. Стопорное кольцо ГОСТ 13942 / 13943
    cr = json.loads(fn("circlip", '{"diameter": 30, "kind": "shaft"}'))
    assert cr["d2"] == 28.6 and cr["m"] == 1.6
    cr_b = json.loads(fn("circlip", '{"diameter": 52, "kind": "bore"}'))
    assert cr_b["D2"] == 55.0

    # 6. Подшипник и посадка
    bf = json.loads(fn("bearing_fit", '{"bearing": "6206", "load_type": "heavy"}'))
    assert bf["bearing"]["d"] == 30 and bf["bearing"]["D"] == 62
    assert bf["recommended_fits"]["shaft_field"] == "m6"

    # 7. Уплотнения (манжета ГОСТ 8752 + O-ring ГОСТ 9833)
    s1 = json.loads(fn("seal", '{"kind": "oil_seal"}'))
    assert "8752" in s1["standard"] and "45 HRC" in s1["shaft_hardness"]
    s2 = json.loads(fn("seal", '{"kind": "oring", "cross_section": 3.0}'))
    assert s2["h_static"] == 2.35 and s2["b_no_ring"] == 3.8

    # 8. Шероховатость, материалы и поиск по автопрому (ОСТ 37)
    rgh = json.loads(fn("roughness", '{"query": "манжет"}'))
    assert rgh["count"] >= 1
    mat = json.loads(fn("material", '{"query": "40Х"}'))
    assert "40х" in mat["materials"]
    srch = json.loads(fn("search", '{"query": "ОСТ 37", "domain": "Автомобилестроение"}'))
    assert srch["count"] >= 2

    # 9. Новые расчёты: зубчатая передача, шлицы, сварка, пружина, ЕСКД-условности
    gr = json.loads(fn("gear", '{"m": 2.5, "z1": 20, "z2": 44, "beta_deg": 15}'))
    assert gr["ratio_u"] == 2.2 and gr["center_distance_aw_mm"] > 80.0
    assert "1-й ряд" in gr["module_gost_9563"]

    sp_inv = json.loads(fn("splines", '{"kind": "involute", "d_nom": 40, "m": 2.0}'))
    assert "6033" in sp_inv["standard"] and sp_inv["z"] >= 16
    sp_str = json.loads(fn("splines", '{"kind": "straight", "d_nom": 32}'))
    assert "1139" in sp_str["standard"] and sp_str["z"] == 8

    wd = json.loads(fn("weld", '{"joint": "T3", "thickness": 6, "process": "mig"}'))
    assert wd["standard"] == "ГОСТ 14771-76" and "Т3" in wd["eskd_callout"]

    spr = json.loads(fn("spring", '{"d_wire": 3.0, "D_mean": 21.0, "n_active": 8}'))
    assert spr["index_c"] == 7.0 and spr["index_ok"] is True and spr["stiffness_N_per_mm"] > 5.0

    conv = json.loads(fn("eskd_conventions", '{"topic": "gasket"}'))
    assert conv["count"] >= 1 and "gasket_and_seal" in conv["items"]

    # Ошибки валидации
    with pytest.raises(ValueError):
        gost.validate_gost_args("unknown", "{}")


def test_library_eskd_and_cad_extra_validators():
    # library
    assert library.validate_library_args("list_libraries", "{}")[0] == "list_libraries"
    assert library.validate_library_args("create_standard_part", '{"kind":"bolt","size":"M10"}')[0] == "create_standard_part"
    with pytest.raises(ValueError):
        library.validate_library_args("create_standard_part", '{"kind":"rocket"}')
    with pytest.raises(ValueError):
        library.validate_library_args("nope", "{}")
    assert len(library._hex_points(16.0)) == 6
    # list_libraries работает офлайн без COM
    libs = json.loads(server._unwrapped("kompas_library")("list_libraries", "{}"))
    assert "bolt" in libs["standard_generator_kinds"]

    # eskd_symbols
    assert eskd_symbols.validate_eskd_symbol_args("roughness", '{"x":10,"y":20}')[0] == "roughness"
    assert eskd_symbols.validate_eskd_symbol_args("table", '{"rows":[["A","B"]]}')[0] == "table"
    with pytest.raises(ValueError):
        eskd_symbols.validate_eskd_symbol_args("table", '{"rows":[]}')
    with pytest.raises(ValueError):
        eskd_symbols.validate_eskd_symbol_args("bad_sym", "{}")

    # cad_extra
    assert cad_extra.validate_cad_extra_args("mass_inertia", "{}")[0] == "mass_inertia"
    assert cad_extra.validate_cad_extra_args("bolt_clearance", "{}")[0] == "bolt_clearance"
    assert cad_extra.validate_cad_extra_args("assembly_pattern", '{"mode":"circular","count":6}')[0] == "assembly_pattern"
    with pytest.raises(ValueError):
        cad_extra.validate_cad_extra_args("assembly_pattern", '{"mode":"circular","count":1}')
    with pytest.raises(ValueError):
        cad_extra.validate_cad_extra_args("bad_extra", "{}")


def test_crop_parser_and_bolt_clearance_logic():
    assert server._parse_crop_box("") is None
    assert server._parse_crop_box("[0.1, 0.2, 0.5, 0.8]") == (0.1, 0.2, 0.5, 0.8)
    with pytest.raises(ValueError):
        server._parse_crop_box("[0.6, 0.2, 0.4, 0.8]")
    with pytest.raises(ValueError):
        server._parse_crop_box("[0.1, 0.2, 1.5]")

    # Болт зажат с обеих сторон по Z (корпус сверху и лапа снизу) -> blocked
    bolts = [
        {"name": "Болт M8 (нижний)", "bbox": [0, 0, 0, 12, 12, 25], "axis": [0, 0, 1]},
        {"name": "Болт M8 (верхний)", "bbox": [100, 0, 0, 112, 12, 25], "axis": [0, 0, 1]},
    ]
    obstacles = [
        {"name": "Лапа корпуса", "bbox": [-10, -10, -25, 25, 25, -4]},
        {"name": "Стенка корпуса", "bbox": [-10, -10, 30, 25, 25, 60]},
    ]
    res = cad_extra.evaluate_bolt_clearance(bolts, obstacles)
    assert res["ok"] is False
    assert res["blocked_count"] == 1
    assert res["blocked"][0]["fastener"] == "Болт M8 (нижний)"
    assert res["fully_clear"] == 1


def test_audit_2d_detects_real_engineering_defects():
    from kompas_mcp.tools import audit_2d, draw2d

    assert "audit_2d" in draw2d.DRAWING_MANAGE_ACTIONS
    assert "audit_2d" in server.mcp.instructions
    assert "bolt_clearance" in server.mcp.instructions

    # Дефектный чертёж: 1 окружность с крестом, 1 без креста; разорванная стенка;
    # одинаковые штриховки; разрез А-А без CutLine; смещённые виды; наложенные тексты.
    bad_facts = {
        "document": "bad.cdw",
        "total_cut_lines": 0,
        "views": [
            {
                "number": 1, "name": "А-А", "x": 100.0, "y": 200.0, "scale": 1.0,
                "bbox_sheet": [50, 150, 150, 250],
                "circles": [
                    {"xc": 10, "yc": 10, "r": 7.0, "style": 1},  # есть 2 перпендикулярных осевых
                    {"xc": 40, "yc": 40, "r": 7.0, "style": 1},  # нет центровки!
                ],
                "axis_segs": [[0, 10, 20, 10], [10, 0, 10, 20]],
                "centre_markers": [],
                "main_segs": [
                    [0, 0, 50, 0], [50, 0, 50, 30], [50, 30, 0, 30], [0, 30, 0, 0],  # замкнутый контур
                    [70, 0, 90, 0],  # висящая линия (2 висящих конца)
                    [20, -10, 20, 40],  # пробивает прямоугольник сверху и снизу крест-накрест (2 коллизии!)
                ],
                "arcs": [],
                "hatches": [
                    {"angle": 45.0, "step": 2.5, "style": 0},
                    {"angle": 45.0, "step": 2.5, "style": 0},
                    {"angle": 45.0, "step": 2.5, "style": 0},
                ],
                "texts": [
                    {"x": 5, "y": 5, "text": "А-А"},
                    {"x": 6, "y": 6, "text": "Налезло"},
                ],
            },
            {
                "number": 2, "name": "Вид сверху", "x": 105.0, "y": 80.0, "scale": 1.0,
                "bbox_sheet": [55, 30, 155, 130],  # смещён по X на 5 мм!
                "circles": [{"xc": 0, "yc": 0, "r": 8.0, "style": 1}],
                "axis_segs": [],
                "centre_markers": [[0.0, 0.0]],  # отцентрован маркером
                "main_segs": [], "arcs": [], "hatches": [], "texts": [],
            },
        ],
    }
    rep = audit_2d.evaluate_2d_facts(bad_facts)
    assert rep["ok"] is False
    err_codes = {e["code"] for e in rep["errors"]}
    warn_codes = {w["code"] for w in rep["warnings"]}
    assert "A01_MISSING_CENTERS" in err_codes
    assert "A04_MISSING_CUT_LINES" in err_codes
    assert "A02_DANGLING_ENDPOINTS" in warn_codes
    assert "A03_UNIFORM_HATCH" in warn_codes
    assert "A05_PROJECTION_ALIGNMENT" in warn_codes
    assert "A06_TEXT_OVERLAPS" in warn_codes
    assert "A07_CONTOUR_CROSSINGS" in warn_codes
    assert rep["stats"]["missing_centers"] == 1
    assert rep["stats"]["contour_crossings"] == 2
    assert rep["stats"]["dangling_endpoints"] >= 2

    # Чистый чертёж должен вернуть ok=True, 0 errors, 0 warnings
    good_facts = {
        "document": "good.cdw",
        "total_cut_lines": 1,
        "views": [{
            "number": 1, "name": "А-А", "x": 100.0, "y": 200.0, "scale": 1.0,
            "bbox_sheet": [50, 150, 150, 250],
            "circles": [{"xc": 10, "yc": 10, "r": 7.0, "style": 1}],
            "axis_segs": [[0, 10, 20, 10], [10, 0, 10, 20]],
            "centre_markers": [],
            "main_segs": [[0, 0, 50, 0], [50, 0, 50, 30], [50, 30, 0, 30], [0, 30, 0, 0]],
            "arcs": [],
            "hatches": [{"angle": 45.0, "step": 2.5}, {"angle": 135.0, "step": 2.5}, {"angle": 45.0, "step": 4.0}],
            "texts": [{"x": 5, "y": 5, "text": "А-А"}, {"x": 80, "y": 80, "text": "OK"}],
        }],
    }
    rep_good = audit_2d.evaluate_2d_facts(good_facts)
    assert rep_good["ok"] is True and rep_good["errors_count"] == 0 and rep_good["warnings_count"] == 0


def test_audit_2d_a08_a09_a10_detectors():
    from kompas_mcp.tools import audit_2d

    facts = {
        "document": "gasket_and_shaft.cdw",
        "total_cut_lines": 1,
        "views": [{
            "number": 1, "name": "А-А", "x": 100.0, "y": 150.0, "scale": 1.0,
            "bbox_sheet": [0, 0, 200, 200],
            "circles": [],
            "axis_segs": [
                [0.0, 50.0, 120.0, 50.0],   # длинная горизонтальная ось вала
                [60.0, 0.0, 60.0, 140.0],   # длинная вертикальная ось симметрии люка
            ],
            "centre_markers": [],
            "main_segs": [
                # Тонкая сплошная прокладка толщиной 2 мм непрерывно перечёркивает ось люка x=60
                [20.0, 100.0, 100.0, 100.0],
                [20.0, 102.0, 100.0, 102.0],
            ],
            "arcs": [],
            "hatches": [
                # Штриховка по оси вала (y: 42..58, центр на y=50, длина 80 >> ширина 16) -> A08!
                {"angle": 45.0, "step": 2.5, "bbox": [10.0, 42.0, 90.0, 58.0]},
                # Перекрывающаяся вторая штриховка (частичный наезд > 6 мм²) -> A09!
                {"angle": 135.0, "step": 3.0, "bbox": [50.0, 45.0, 100.0, 75.0]},
            ],
            "texts": [],
        }],
    }
    rep = audit_2d.evaluate_2d_facts(facts)
    warn_codes = {w["code"] for w in rep["warnings"]}
    assert "A08_HATCH_ON_AXIS" in warn_codes
    assert "A09_HATCH_OVERLAPS" in warn_codes
    assert "A10_GASKET_CROSSES_OPENING" in warn_codes
    assert rep["stats"]["hatch_on_axis"] == 1
    assert rep["stats"]["hatch_overlaps"] == 1
    assert rep["stats"]["gasket_openings"] == 1


# ---------------------------------------------------------------------------
# 10. Улучшения v0.3.3: hatch с holes/rect, center_mark, пакетный eskd_symbols, kompas_batch
# ---------------------------------------------------------------------------

def test_draw2d_v033_hatch_holes_and_center_mark():
    """Проверяет валидацию hatch с rect/holes, circle с center и center_mark."""
    from kompas_mcp.tools.draw2d import validate_draw_2d_args

    # Валидный набор: hatch по rect + holes (rect + circle + points), circle с center, center_mark
    prims = [
        {
            "type": "hatch",
            "rect": [10, 20, 120, 50],
            "holes": [
                {"rect": [40, 20, 16, 50]},
                {"circle": [95, 45, 10]},
                {"points": [[20, 30], [30, 30], [25, 40]]},
            ],
            "angle": 45,
            "step": 2.5,
        },
        {"type": "circle", "xc": 95, "yc": 45, "r": 10, "center": True},
        {"type": "center_mark", "xc": 50, "yc": 45, "r": 8, "ext": 3.0},
    ]
    res = validate_draw_2d_args(json.dumps(prims))
    assert len(res) == 3

    # Ошибочные случаи
    with pytest.raises(ValueError):
        validate_draw_2d_args(json.dumps([{"type": "hatch", "rect": [0, 0, 0, 10]}]))
    with pytest.raises(ValueError):
        validate_draw_2d_args(json.dumps([{"type": "hatch", "rect": [0, 0, 50, 20], "holes": [{"circle": [10, 10, -2]}]}]))
    with pytest.raises(ValueError):
        validate_draw_2d_args(json.dumps([{"type": "hatch", "rect": [0, 0, 50, 20], "holes": "not-a-list"}]))
    with pytest.raises(ValueError):
        validate_draw_2d_args(json.dumps([{"type": "center_mark", "xc": 10, "yc": 20}]))  # нет r


def test_eskd_symbols_batch_validation():
    """Проверяет пакетную валидацию items в kompas_eskd_symbols (явный и плоский форматы)."""
    from kompas_mcp.tools.eskd_symbols import validate_eskd_batch_items

    batch = [
        {"action": "position_leader", "params": {"x0": 100, "y0": 120, "xt": 80, "yt": 100, "position": "1"}},
        {"action": "position_leader", "x0": 100, "y0": 135, "xt": 80, "yt": 110, "position": "2"},
        {"type": "base", "x": 50, "y": 50, "letter": "А"},
        {"action": "roughness", "x": 70, "y": 80, "text": "Ra 1,6"},
    ]
    parsed = validate_eskd_batch_items(json.dumps(batch))
    assert len(parsed) == 4
    assert parsed[0] == ("position_leader", {"x0": 100, "y0": 120, "xt": 80, "yt": 100, "position": "1"})
    assert parsed[1] == ("position_leader", {"x0": 100, "y0": 135, "xt": 80, "yt": 110, "position": "2"})
    assert parsed[2] == ("base", {"x": 50, "y": 50, "letter": "А"})

    # Ошибочные случаи
    with pytest.raises(ValueError):
        validate_eskd_batch_items("[]")
    with pytest.raises(ValueError):
        validate_eskd_batch_items(json.dumps([{"action": "unknown_sym"}]))
    with pytest.raises(ValueError):
        validate_eskd_batch_items(json.dumps([{"action": "table", "rows": []}]))


def test_batchable_includes_export_raster_and_raised_limit():
    """Проверяет, что kompas_export_raster разрешён в kompas_batch, а лимит >= 80."""
    import server
    assert "kompas_export_raster" in server.BATCHABLE
    assert "kompas_eskd_symbols" in server.BATCHABLE
    assert "kompas_draw_2d" in server.BATCHABLE
    assert server.MAX_BATCH_ACTIONS >= 80
