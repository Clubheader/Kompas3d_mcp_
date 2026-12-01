# -*- coding: utf-8 -*-
"""ЕСКД-обозначения и таблицы на 2D-чертежах КОМПАС-3D (``kompas_eskd_symbols``).

Покрывает ключевые конструкторские обозначения, которых не хватало в базовом 2D-черчении:
- ``roughness``: знак шероховатости на поверхности (``IRough``) или неуказанная
  шероховатость в правом верхнем углу листа (``ISpecRough`` — ГОСТ 2.309);
- ``tolerance``: допуск формы и расположения с таблицей ячеек (``ITolerance`` — ГОСТ 2.308);
- ``base``: обозначение базы ``А``, ``Б``, ``В`` (``IBase``);
- ``position_leader``: обозначение позиции на сборочном чертеже (``IPositionLeader``);
- ``table``: создание и заполнение таблиц на чертеже (``IDrawingTable`` / ``ITable``);
- ``cut_line``: линия разреза/сечения ``А-А`` (``ICutLine``);
- ``remote_element``: обозначение выносного элемента ``Б`` (``IRemoteElement``).

Поддерживает как одиночный вызов ``(action, params)``, так и пакетный режим
``items`` / ``items_file`` (20–50 позиций, баз и шероховатостей за один COM-вызов).
"""
import json
import os
from win32com.client import CastTo

ESKD_SYMBOL_ACTIONS = (
    "roughness",
    "spec_roughness",
    "tolerance",
    "base",
    "position_leader",
    "table",
    "cut_line",
    "remote_element",
)

# Типы знака шероховатости (ksRoughSignEnum)
ROUGH_SIGNS = {
    "any": 0,             # без указания вида обработки
    "remove": 1,          # со снятием слоя материала (точение, фрезерование, шлифование)
    "no_remove": 2,       # без снятия слоя материала (литьё, прокат, штамповка)
}

# Номера спецзнаков допусков формы и расположения ГОСТ 2.308 (для IToleranceParam.Sign)
TOLERANCE_SIGNS = {
    "straightness": 24,      # прямолинейность
    "flatness": 25,          # плоскостность
    "roundness": 26,         # круглость
    "cylindricity": 27,      # цилиндричность
    "parallelism": 30,       # параллельность
    "perpendicularity": 31,  # перпендикулярность
    "angularity": 32,        # наклон
    "concentricity": 33,     # соосность
    "symmetry": 34,          # симметричность
    "position": 35,          # позиционный допуск
    "runout": 37,            # радиальное / торцевое биение
    "total_runout": 38,      # полное биение
}


def _validate_one_action_params(act_raw: str, prm: dict, ctx: str = ""):
    """Проверяет одно действие ЕСКД и словарь его параметров."""
    prefix = f"{ctx}: " if ctx else ""
    act = (act_raw or "").strip().lower()
    if act not in ESKD_SYMBOL_ACTIONS:
        raise ValueError(f"{prefix}action должен быть одним из: {', '.join(ESKD_SYMBOL_ACTIONS)}")
    if not isinstance(prm, dict):
        raise ValueError(f"{prefix}params должен быть JSON-объектом.")
    if act == "table":
        rows = prm.get("rows")
        if not isinstance(rows, list) or not rows:
            raise ValueError(f"{prefix}table требует непустой массив rows: [[col1, col2], ...].")
    return act, prm


def validate_eskd_symbol_args(action: str, params_json: str):
    """Проверяет допустимость действия и JSON-параметров одиночного вызова ``kompas_eskd_symbols``."""
    prm = json.loads(params_json) if params_json else {}
    return _validate_one_action_params(action, prm)


def validate_eskd_batch_items(items_json: str) -> list:
    """Проверяет JSON-список (или один объект) для пакетного вызова ``kompas_eskd_symbols(items=...)``.

    Допускает два удобных формата элемента:
    1. Явный: ``{"action": "position_leader", "params": {"x0": 120, "y0": 140, ...}}``
    2. Плоский: ``{"action": "position_leader", "x0": 120, "y0": 140, ...}``
       (ключ ``"type"`` также принимается как синоним ``"action"``).

    Возвращает нормализованный список кортежей ``[(act, prm), ...]``.
    """
    if not items_json or not items_json.strip():
        raise ValueError("items не может быть пустым.")
    raw = json.loads(items_json)
    if isinstance(raw, dict):
        raw = [raw]
    if not isinstance(raw, list) or not raw:
        raise ValueError("items должен быть непустым JSON-массивом объектов.")
    if len(raw) > 200:
        raise ValueError(f"Слишком много ЕСКД-обозначений за один вызов ({len(raw)} > 200).")

    out = []
    for idx, entry in enumerate(raw):
        if not isinstance(entry, dict):
            raise ValueError(f"items[{idx}] должен быть JSON-объектом.")
        act_raw = entry.get("action") or entry.get("type") or ""
        if "params" in entry and isinstance(entry["params"], dict):
            prm = dict(entry["params"])
            # Поля верхнего уровня (кроме action/type/params) аккуратно подмешиваем, если их нет в params
            for k, v in entry.items():
                if k not in ("action", "type", "params") and k not in prm:
                    prm[k] = v
        else:
            prm = {k: v for k, v in entry.items() if k not in ("action", "type")}
        act, prm = _validate_one_action_params(str(act_raw), prm, ctx=f"items[{idx}]")
        out.append((act, prm))
    return out


def _get_view_2d(kompas, app7, view_num: int):
    """Возвращает ``(doc7, d2, v, sym)`` для активного 2D-документа и выбранного вида."""
    doc7 = app7.ActiveDocument
    if doc7 is None or doc7.DocumentType not in (1, 2):
        raise RuntimeError("Активный документ не является 2D-чертежом (.cdw) или фрагментом (.frw).")
    d2 = CastTo(doc7, "IKompasDocument2D")
    views = d2.ViewsAndLayersManager.Views
    if view_num >= 0:
        v = views.ViewByNumber(int(view_num))
        if v is None:
            raise ValueError(f"Вид с номером {view_num} не найден.")
        v.Current = True
        v.Update()
        v = CastTo(v, "IView")
    else:
        v = CastTo(views.ActiveView or views.View(0), "IView")
    sym = CastTo(v, "ISymbols2DContainer")
    return doc7, d2, v, sym


def _apply_one_eskd_symbol(doc7, sym, act: str, prm: dict) -> dict:
    """Создаёт одно ЕСКД-обозначение в активном виде и возвращает словарь результата."""
    if act == "roughness":
        r = CastTo(sym.Roughs.Add(), "IRough")
        x, y = float(prm["x"]), float(prm["y"])
        r.BranchX0, r.BranchY0 = x, y
        r.ShelfX = float(prm.get("shelf_x", x + 12.0))
        r.ShelfY = float(prm.get("shelf_y", y + 12.0))
        rp = CastTo(r, "IRoughParams")
        sign_val = prm.get("sign", "remove")
        rp.SignType = ROUGH_SIGNS.get(str(sign_val).lower(), 1) if isinstance(sign_val, str) else int(sign_val)
        rp.RoughParamText.Str = str(prm.get("text", "Ra 1,6"))
        if prm.get("process"):
            rp.ProcessText.Str = str(prm["process"])
        if "angle" in prm:
            rp.LeaderAngle = float(prm["angle"])
        ok = bool(r.Update())
        return {
            "action": act,
            "ref": int(r.Reference),
            "text": str(prm.get("text", "Ra 1,6")),
            "ok": ok,
        }

    if act == "spec_roughness":
        if doc7.DocumentType != 1:
            raise RuntimeError("неуказанная шероховатость (spec_roughness) доступна только в чертеже (.cdw).")
        dd = CastTo(doc7, "IDrawingDocument")
        sr = CastTo(dd.SpecRough, "ISpecRough")
        sr.SignType = ROUGH_SIGNS.get(str(prm.get("sign", "remove")).lower(), 1)
        sr.AddSign = bool(prm.get("brackets", True))
        sr.Text = str(prm.get("text", "Ra 6,3"))
        ok = bool(sr.Update())
        return {
            "action": act,
            "text": sr.Text,
            "ok": ok,
        }

    if act == "base":
        b = CastTo(sym.Bases.Add(), "IBase")
        x, y = float(prm["x"]), float(prm["y"])
        b.BranchX, b.BranchY = x, y
        b.X0 = float(prm.get("x0", x))
        b.Y0 = float(prm.get("y0", y - 12.0))
        b.AutoSorted = False
        b.Text.Str = str(prm.get("letter", "А"))
        ok = bool(b.Update())
        return {
            "action": act,
            "ref": int(b.Reference),
            "letter": b.Text.Str,
            "ok": ok,
        }

    if act == "position_leader":
        ldr = sym.Leaders.Add(21)  # ksDrPosLeader = 21
        br = CastTo(ldr, "IBranchs")
        x0, y0 = float(prm["x0"]), float(prm["y0"])
        xt, yt = float(prm["xt"]), float(prm["yt"])
        br.X0, br.Y0 = x0, y0
        br.AddBranchByPoint(0, xt, yt)
        pl = CastTo(ldr, "IPositionLeader")
        pl.ShelfDirection = -1 if (x0 - xt) < -1e-9 else 1
        pl.Positions.Str = str(prm.get("position", "1"))
        if prm.get("under"):
            pl.UnderPositionText.Str = str(prm["under"])
        ok = bool(CastTo(ldr, "IDrawingObject").Update())
        return {
            "action": act,
            "ref": int(ldr.Reference),
            "position": str(prm.get("position", "1")),
            "ok": ok,
        }

    if act == "tolerance":
        tol = CastTo(sym.Tolerances.Add(), "ITolerance")
        br = CastTo(tol, "IBranchs")
        x, y = float(prm["x"]), float(prm["y"])
        xt = float(prm.get("xt", x - 20.0))
        yt = float(prm.get("yt", y - 15.0))
        br.X0, br.Y0 = x, y
        br.AddBranchByPoint(0, xt, yt)
        tp = CastTo(tol, "IToleranceParam")
        sign_raw = prm.get("sign", "runout")
        sign_code = (
            TOLERANCE_SIGNS.get(str(sign_raw).strip().lower(), 37)
            if isinstance(sign_raw, str) else int(sign_raw)
        )
        tp.Sign = sign_code
        tp.PrefixSign = 2 if prm.get("diameter") else 0  # ksTPSDiametr = 2
        tp.Value = str(prm.get("value", "0,05"))
        if prm.get("base1"):
            CastTo(tp.BaseValue1, "ITextLine").Str = str(prm["base1"])
        if prm.get("base2"):
            CastTo(tp.BaseValue2, "ITextLine").Str = str(prm["base2"])
        tol.FormatTolerance()
        ok = bool(tol.Update())
        return {
            "action": act,
            "ref": int(tol.Reference),
            "sign": sign_code,
            "value": tp.Value,
            "base1": prm.get("base1", ""),
            "base2": prm.get("base2", ""),
            "ok": ok,
        }

    if act == "table":
        rows = prm["rows"]
        n_rows = len(rows)
        n_cols = max(len(r) for r in rows)
        row_h = float(prm.get("row_height", 8.0))
        col_w = float(prm.get("col_width", 35.0))
        dt = CastTo(sym.DrawingTables.Add(n_rows, n_cols, row_h, col_w, 0), "IDrawingTable")
        dt.X = float(prm.get("x", 100.0))
        dt.Y = float(prm.get("y", 200.0))
        if "angle" in prm:
            dt.Angle = float(prm["angle"])
        tbl = CastTo(dt, "ITable")
        for ri, row in enumerate(rows):
            for ci, val in enumerate(row):
                cell = CastTo(tbl.Cell(ri, ci), "ITableCell")
                CastTo(cell.Text, "IText").Str = str(val)
        ok = bool(dt.Update())
        return {
            "action": act,
            "ref": int(dt.Reference),
            "rows": n_rows,
            "cols": n_cols,
            "ok": ok,
        }

    if act == "cut_line":
        cl = CastTo(sym.CutLines.Add(), "ICutLine")
        x1, y1 = float(prm["x1"]), float(prm["y1"])
        x2, y2 = float(prm["x2"]), float(prm["y2"])
        pts = prm.get("points")
        if pts and isinstance(pts, list) and len(pts) >= 2:
            flat = []
            for p in pts:
                flat.extend((float(p[0]), float(p[1])))
            cl.Points = flat
        else:
            cl.Points = [x1, y1, x2, y2]
        cl.X1, cl.Y1 = x1, y1
        cl.X2, cl.Y2 = x2, y2
        cl.ArrowPos = bool(prm.get("arrow_pos", True))
        if prm.get("label"):
            cl.AutoSorted = False
            cl.Text.Str = str(prm["label"])
        ok = bool(cl.Update())
        return {
            "action": act,
            "ref": int(cl.Reference),
            "label": cl.Text.Str if cl.Text else "",
            "ok": ok,
        }

    if act == "remote_element":
        re_obj = CastTo(sym.RemoteElements.Add(), "IRemoteElement")
        xc, yc = float(prm["xc"]), float(prm["yc"])
        re_obj.Xc, re_obj.Yc = xc, yc
        re_obj.Radius = float(prm.get("r", 12.0))
        re_obj.Form = int(prm.get("form", 0))  # 0 = окружность, 1 = прямоугольник
        re_obj.ShelfX = float(prm.get("shelf_x", xc + re_obj.Radius + 15.0))
        re_obj.ShelfY = float(prm.get("shelf_y", yc + re_obj.Radius + 10.0))
        if prm.get("label"):
            re_obj.AutoSorted = False
            re_obj.TextUp.Str = str(prm["label"])
        ok = bool(re_obj.Update())
        return {
            "action": act,
            "ref": int(re_obj.Reference),
            "label": str(prm.get("label", "")),
            "ok": ok,
        }

    raise ValueError(f"Неизвестное действие ЕСКД: {act}")


def register(mcp, srv):
    """Регистрирует инструмент ``kompas_eskd_symbols`` в MCP-сервере."""

    @mcp.tool()
    def kompas_eskd_symbols(
        action: str = "",
        params: str = "{}",
        view: int = -1,
        document: str = "",
        items: str = "",
        items_file: str = "",
        compact: bool = True,
    ) -> str:
        """Нанесение ЕСКД-обозначений и таблиц на 2D-чертёж (.cdw) или фрагмент (.frw).

        Поддерживает два режима:
        1) Одиночный: задать ``action`` и ``params``.
        2) Пакетный (рекомендуется для 5–50 позиций/баз/шероховатостей за 1 COM-вызов):
           передать JSON-массив ``items`` (или путь к JSON-файлу ``items_file``), где каждый элемент —
           ``{"action": "position_leader", "params": {...}}`` или плоский ``{"action": "position_leader", "x0": ..., ...}``.

        Доступные действия:
        - roughness:       {"x": 80, "y": 100, "shelf_x"?: 95, "shelf_y"?: 115, "text": "Ra 1,6",
                            "sign"?: "remove"|"no_remove"|"any", "process"?: ""} — шероховатость ГОСТ 2.309
        - spec_roughness:  {"text": "Ra 6,3", "sign"?: "remove"|"no_remove"|"any", "brackets"?: true}
                           — неуказанная шероховатость в правом верхнем углу чертежа (.cdw)
        - base:            {"x": 80, "y": 100, "x0"?: 80, "y0"?: 85, "letter": "А"} — обозначение базы
        - position_leader: {"x0": 120, "y0": 140, "xt": 100, "yt": 110, "position": "1", "under"?: ""}
                           — обозначение позиции сборочного чертежа
        - tolerance:       {"x": 110, "y": 130, "xt": 90, "yt": 110, "sign": "runout"|"concentricity"|...,
                            "value": "0,03", "base1"?: "А", "base2"?: "Б", "diameter"?: false} — допуск ГОСТ 2.308
        - table:           {"x": 250, "y": 280, "rows": [["Параметр","Значение"],["Модуль m","2,5"]],
                            "row_height"?: 8.0, "col_width"?: 35.0, "title"?: ""} — таблица на чертеже
        - cut_line:        {"x1": 60, "y1": 80, "x2": 60, "y2": 160, "label"?: "А", "arrow_pos"?: true}
                           — линия разреза/сечения А-А
        - remote_element:  {"xc": 100, "yc": 100, "r": 12, "shelf_x"?: 120, "shelf_y"?: 120,
                            "label"?: "Б", "form"?: 0} — выносной элемент
        """
        is_batch = bool((items and items.strip()) or (items_file and items_file.strip()))
        try:
            if is_batch:
                raw_items = items
                if items_file and items_file.strip():
                    fp = os.path.abspath(items_file.strip())
                    if not os.path.isfile(fp):
                        return f"Failed: файл items_file не найден: {fp}"
                    with open(fp, encoding="utf-8") as f:
                        raw_items = f.read()
                batch_list = validate_eskd_batch_items(raw_items)
            else:
                act, prm = validate_eskd_symbol_args(action, params)
        except Exception as e:
            return f"Failed: {e}"

        with srv.com_context():
            try:
                kompas, app7 = srv.get_typed_api()
                with srv._active_guard(app7):
                    err = srv._activate(app7, document)
                    if err:
                        return err
                    doc7, d2, v, sym = _get_view_2d(kompas, app7, view)
                    doc_name = doc7.PathName or doc7.Name

                    if not is_batch:
                        res = _apply_one_eskd_symbol(doc7, sym, act, prm)
                        res = {"document": doc_name, **res}
                        return json.dumps(res, ensure_ascii=False)

                    # Пакетное создание всех ЕСКД-обозначений за одну COM-сессию
                    created = []
                    errors = []
                    for idx, (b_act, b_prm) in enumerate(batch_list):
                        try:
                            rec = _apply_one_eskd_symbol(doc7, sym, b_act, b_prm)
                            rec["i"] = idx
                            created.append(rec)
                        except Exception as item_err:
                            err_rec = {"i": idx, "action": b_act, "ok": False, "error": srv.format_error(item_err)}
                            created.append(err_rec)
                            errors.append(err_rec)

                    ok_cnt = sum(1 for c in created if c.get("ok"))
                    out = {
                        "document": doc_name,
                        "view": int(v.Number),
                        "created_ok": ok_cnt,
                        "total": len(created),
                    }
                    if compact and len(created) > 20:
                        by_act = {}
                        for c in created:
                            by_act[c["action"]] = by_act.get(c["action"], 0) + 1
                        out["by_action"] = by_act
                        out["compact"] = True
                        if errors:
                            out["errors"] = errors[:10]
                    else:
                        out["items"] = created
                    return json.dumps(out, ensure_ascii=False)
            except Exception as e:
                return f"Failed: {srv.format_error(e)}"

    return ["kompas_eskd_symbols"]
