# -*- coding: utf-8 -*-
"""MCP-инструмент ``kompas_gost`` — офлайн-справочник и калькулятор ГОСТ/ОСТ.

Покрывает ЕСКД, общее машиностроение и автомобилестроение (ОСТ 37.001.*, ГОСТ 8752,
ГОСТ Р ИСО 898-1, ГОСТ 25346/25347, ГОСТ 23360, ГОСТ 13942/13943, ГОСТ 9833, ГОСТ 2789).
Работает без COM за < 1 мс и помогает ИИ выбирать инженерно верные параметры до построения
3D-модели или чертежа.
"""
import json

from kompas_mcp.gost_db import tables as T

GOST_ACTIONS = (
    "search", "fit", "general_tol", "thread", "keyway",
    "circlip", "bearing_fit", "seal", "roughness", "material",
    "gear", "splines", "weld", "spring", "eskd_conventions",
)


def validate_gost_args(action: str, params_json: str):
    """Проверяет допустимость действия и JSON-параметров инструмента ``kompas_gost``."""
    act = (action or "").strip().lower()
    if act not in GOST_ACTIONS:
        raise ValueError(f"action должен быть одним из: {', '.join(GOST_ACTIONS)}")
    prm = json.loads(params_json) if params_json else {}
    if not isinstance(prm, dict):
        raise ValueError("params должен быть JSON-объектом.")
    return act, prm


def register(mcp, srv):
    """Регистрирует офлайн-инструмент ``kompas_gost`` в MCP-сервере."""

    @mcp.tool()
    def kompas_gost(action: str, params: str = "{}") -> str:
        """Офлайн-база ГОСТ/ОСТ по ЕСКД, машиностроению и автомобилестроению (без COM, < 1 мс).

        Подсказывает, как правильно выбрать допуск, посадку, резьбу, шпонку, сальник, материал
        или оформить чертёж до выполнения операций в КОМПАС-3D:
        - search:      {"query": "сальник|сварка|ОСТ 37|зубчат|ЕСКД...", "domain"?: "ЕСКД"|"Машиностроение"|"Автомобилестроение"}
        - fit:         {"diameter": 30, "fit": "H7/g6" | "H7" | "k6"} — расчёт допусков/посадок ГОСТ 25346/25347 в мкм
        - general_tol: {"size": 120, "class"?: "f"|"m"|"c"|"v"} — общие допуски ГОСТ 30893.1
        - thread:      {"size": "M12" | "M12x1.25"} — шаг, сверло, сквозное отверстие, фаска, моменты затяжки 8.8/10.9/12.9
        - keyway:      {"shaft_d": 35} — призматическая шпонка и пазы ГОСТ 23360 с допусками
        - circlip:     {"diameter": 30, "kind"?: "shaft"|"bore"} — канавка под стопорное кольцо ГОСТ 13942/13943
        - bearing_fit: {"bearing"?: "6206"|"206", "load_type"?: "light"|"normal"|"heavy", "shaft_d"?: 30} — подшипники и посадки
        - seal:        {"kind"?: "oil_seal"|"oring", "cross_section"?: 3.0} — манжеты ГОСТ 8752 и канавки O-ring ГОСТ 9833
        - roughness:        {"query"?: "подшипник|сальник|резьба"} — выбор шероховатости ГОСТ 2789
        - material:         {"query"?: "40Х|ВЧ50|09Г2С|60С2А|БрАЖ9-4|Ц9.хр"} — стали/чугуны/алюминий/бронзы и покрытия ГОСТ 9.306
        - gear:             {"m": 2.5, "z1": 20, "z2": 45, "beta_deg"?: 0, "x1"?: 0, "x2"?: 0} — расчёт зубчатой передачи ГОСТ 9563/16532/1643
        - splines:          {"kind"?: "involute"|"straight", "d_nom": 36, "m"?: 2.0} — шлицы ГОСТ 6033 (автопром) и ГОСТ 1139
        - weld:             {"joint"?: "T1"|"T3"|"C2"|"C17"|"H1"|"U4", "thickness": 6, "process"?: "mig"|"mma"} — сварные швы ГОСТ 14771/5264/2.312
        - spring:           {"d_wire": 3.0, "D_mean": 22.0, "n_active": 8} — расчёт винтовой пружины сжатия ГОСТ 13765/2.401
        - eskd_conventions: {"topic"?: "thread|unhatched|gasket|bearing|gear|splines"} — точные атомарные условности ЕСКД
        """
        try:
            act, prm = validate_gost_args(action, params)
            if act == "search":
                hits = T.search_standards(str(prm.get("query", "")), str(prm.get("domain", "")))
                return json.dumps({"count": len(hits), "standards": hits}, ensure_ascii=False)

            if act == "fit":
                res = T.calc_fit(float(prm["diameter"]), str(prm["fit"]))
                return json.dumps(res, ensure_ascii=False)

            if act == "general_tol":
                res = T.calc_general_tol(float(prm["size"]), str(prm.get("class", "m")))
                return json.dumps(res, ensure_ascii=False)

            if act == "thread":
                res = T.lookup_thread(str(prm["size"]))
                return json.dumps(res, ensure_ascii=False)

            if act == "keyway":
                res = T.lookup_keyway(float(prm["shaft_d"]))
                return json.dumps(res, ensure_ascii=False)

            if act == "circlip":
                res = T.lookup_circlip(float(prm["diameter"]), str(prm.get("kind", "shaft")))
                return json.dumps(res, ensure_ascii=False)

            if act == "bearing_fit":
                res = T.lookup_bearing_fit(
                    bearing=str(prm.get("bearing", "")),
                    load_type=str(prm.get("load_type", "normal")),
                    shaft_d=float(prm.get("shaft_d", 0.0)),
                )
                return json.dumps(res, ensure_ascii=False)

            if act == "seal":
                res = T.lookup_seal(
                    kind=str(prm.get("kind", "oil_seal")),
                    cross_section=float(prm.get("cross_section", 0.0)),
                )
                return json.dumps(res, ensure_ascii=False)

            if act == "roughness":
                q = str(prm.get("query", "")).strip().lower()
                rows = [
                    r for r in T.ROUGHNESS_GOST_2789
                    if not q or q in f"{r['surface']} {r['process']} {r['gost']}".lower()
                ]
                return json.dumps({"standard": "ГОСТ 2789-73", "count": len(rows), "items": rows}, ensure_ascii=False)

            if act == "material":
                q = str(prm.get("query", "")).strip().lower()
                mats = {
                    k: v for k, v in T.MATERIALS_DB.items()
                    if not q or q in f"{k} {v['designation']} {v['heat']} {v['use']}".lower()
                }
                coats = {
                    k: v for k, v in T.COATINGS_9_306.items()
                    if not q or q in f"{k} {v}".lower()
                }
                return json.dumps({"materials": mats, "coatings_gost_9_306": coats}, ensure_ascii=False)

            if act == "gear":
                res = T.calc_gear(
                    m=float(prm["m"]),
                    z1=int(prm["z1"]),
                    z2=int(prm["z2"]),
                    beta_deg=float(prm.get("beta_deg", 0.0)),
                    x1=float(prm.get("x1", 0.0)),
                    x2=float(prm.get("x2", 0.0)),
                )
                return json.dumps(res, ensure_ascii=False)

            if act == "splines":
                res = T.lookup_splines(
                    kind=str(prm.get("kind", "involute")),
                    d_nom=float(prm.get("d_nom", 30.0)),
                    m=float(prm.get("m", 2.0)),
                )
                return json.dumps(res, ensure_ascii=False)

            if act == "weld":
                res = T.lookup_weld(
                    joint=str(prm.get("joint", "T3")),
                    thickness_mm=float(prm.get("thickness", 6.0)),
                    process=str(prm.get("process", "mig")),
                )
                return json.dumps(res, ensure_ascii=False)

            if act == "spring":
                res = T.calc_spring(
                    d_wire=float(prm["d_wire"]),
                    D_mean=float(prm["D_mean"]),
                    n_active=float(prm["n_active"]),
                    G_MPa=float(prm.get("G_MPa", 78500.0)),
                )
                return json.dumps(res, ensure_ascii=False)

            if act == "eskd_conventions":
                res = T.lookup_eskd_conventions(str(prm.get("topic", "")))
                return json.dumps(res, ensure_ascii=False)
        except Exception as e:
            return f"Failed: {e}"

    return ["kompas_gost"]
