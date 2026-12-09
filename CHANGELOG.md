# Changelog

All notable changes are documented here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and the project uses
[Semantic Versioning](https://semver.org/).

## [0.4.2] - 2026-12-09

### Added
- `kompas_drawing_manage("view_bbox")` — габарит содержимого вида в координатах листа через документированный `IKompasDocument2D1.GetObjectsGabarit(Objects, X1, Y1, X2, Y2)`. Возвращает `x1,y1,x2,y2`, ширину/высоту, координаты якоря вида и `inside_frame` / `overshoot_mm` относительно рамки (по умолчанию 20…415 × 5…292 мм, переопределяется параметрами `frame_*`). Без `view` — суммарный габарит всех видов, кроме системного. Это та информации, которой не хватало при размещении: `IView.X/Y` — только точка привязки, а не реальные границы геометрии. Замер: вид 3 с якорем (130,150) имеет габарит y 256…354,7, выход за верхнюю рамку 62,7 мм — раньше этообнаруживалось только постфактум по пикселям.

## [0.4.1] - 2026-12-09

Новые действия в существующем инструменте `kompas_drawing_manage` (счётчик MCP-инструментов остаётся 56).

### Added
- `delete_view` — удаление вида через API7 `IView.Delete()` (`ViewsAndLayersManager.Views.ViewByNumber(n).Delete()`). Системный вид 0 отвергается; до/после перечисляются номера видов, удаление подтверждается перечитыванием. Замер на v23: вид 2 исчез за 0,06 с, `[0,1,2,3] → [0,1,3]`, диалога нет. Ранее считалось, что в API удаления вида нет — неверно.
- `set_view_angle` — поворот вида через `IView.Angle` + `Update()`, с чтением обратно. Для ассоциативного вида угол не сохраняется (в v23 ориентацию задаёт модель): инструмент возвращает `kept=false` и пояснение вместо тихого успеха.
- `unlink_view` — снятие связи вида с 3D-моделью документированным `ksDestroyObjects(view ref)`. Вид остаётся и становится произвольным; это НЕ удаление. Замер: 66 → 48 объектов.
- `create_section_view` — создание линии разреза (`ksCutLineParam` + массив точек) и ассоциативного вида разреза (`ksCreateSheetSectionView`, `ko_AssociationViewParam` = 122 в v23 против 121 в справке). Если вид получился пустым, возвращается `Failed` с числом объектов и подсказкой рисовать разрез через `kompas_draw_2d` — тихого «успеха» больше нет.

### Documentation
- Скилл `kompas-mcp-dev`: исправлена ложная запись «удалить вид из API нельзя», добавлены константы struct-параметров v23 и грабли проекционной связи.

## [0.4.0] - 2026-12-09

Форк-ветка: полный аудит всех инструментов на живом КОМПАС-3D v23 (56 инструментов,
каждый вызван и сверен с расчётом) + пять новых инструментов.

### Added
- `kompas_sketch` — правка существующего эскиза детали: `list`, `read`, `add` (примитивы как у `kompas_shape`), `clear`. Документированный путь `ksSketchDefinition.BeginEdit() → ksDocument2D → EndEdit()`; после правки модель перестраивается и сверяются масса и число граней. Проверено: блок 60×40×20 + окружность Ø10 в эскизе → 377,088 → 364,748 г, граней 6 → 7; `clear` → 0 г. (`clear` реализован как удаление эскиза и создание пустого на той же плоскости: API5 не даёт перечислить объекты эскиза, `ksDestroyObjects` разрушает только составные объекты, API7 `DestroyObjects`/`WriteToFragment` на эскизе не сохраняются — измерено.)
- `kompas_gear` — эвольвентное цилиндрическое колесо по ГОСТ 16532. В API КОМПАСа шестерён нет (поиск по справке SDK пуст), поэтому профиль строится в инструменте: `db=d·cosα`, `da=m(z+2)`, `df=m(z−2,5)`, половина угловой толщины `π/(2z)`, фланги — эвольвента; есть боковой зазор и центральное отверстие. Самопроверка: масса модели против расчётной (площадь профиля × ширина × плотность, допуск 2 %) и диаметр вершин (0,2 мм). Замер m=2 z=20 w=10: 520 точек, площадь 1237,1 мм², масса 97,1842 г против 97,18; с Ø10 — 91,01/91,01; габарит 44 = da.
- `kompas_transmission` — расчёт зубчатой передачи: передаточное отношение, делительные диаметры, межосевое расстояние, коэффициент торцевого перекрытия (норма ≥ 1,2), предупреждение о подрезании (z < 17), сверка с заданным межосевым; `build=True` строит оба колеса. Замер m=2, z=20/40: i=2, a=60 мм, ε=1,635.
- `kompas_animate` — анимация сборки. В API анимации нет (только флаг `ksRedrawAnimation`), поэтому кадры делаются покадрово: матрица поворота вокруг собственной оси компонента → перестроение → снимок окна → сборка GIF (Pillow). Замер: 8 кадров 420×342, GIF 216 КБ за 1,0 с, кадры различаются.
- `kompas_cnc_gcode` — 2.5D-контур → G-код: `G21/G90/G94/G17`, N проходов на глубину, `G0/G1`, `M8/M9`, `M30`; miter-смещение контура под радиус фрезы. CAM в API КОМПАСа нет (поиск «ЧПУ/toolpath» пуст; `IMate3DCamGear` — сопряжение кулачкового механизма). Замер: 100×60, периметр 320 мм, 3 прохода, 960 мм резания, ~2,4 мин при 400 мм/мин. Радиусная коррекция в G-код не включается — в ответе сказано использовать смещение или `G41/G42`.

### Fixed
- `kompas_status` / `_activate`: документы, которые ни разу не сохраняли (`Name=""`, `PathName=""`), больше не считаются «фантомами». Пользователь видел 13 открытых вкладок при ответе «0 документов»; теперь они перечисляются как `#N - (без имени) [не сохранён]`, а закрыть их можно `kompas_close_document(document="#N")`. Это же объясняло «странный» замер `top.Mass=868,679` — шлюз читал один из забытых несохранённых документов.
- `kompas_api`: `help`/`find` принимают только непустые строки; `{"help": true}` больше не падает внутри `.partition` (раньше — `AttributeError: 'bool' object has no attribute 'partition'`).
- `kompas_advanced_op("revolve_boss")`: при отсутствии осевой линии в эскизе инструмент отказывает заранее с подсказкой добавить `{"axis": [x1, y1, x2, y2]}` (раньше КОМПАС строил пустую операцию с сообщением «операция не построилась»). Проверено: с осью труба r5…r10 h20 = 4712 мм³ / 37,02 г.
- `kompas_pattern("circular")`: `full_circle=true` вместе с частичным `angle` давало битую геометрию при отчёте об успехе (4×90° с `full_circle`: −12,3 % объёма, ни одного полного цилиндра). Теперь при `full_circle` угол принудительно 360 (шаг 360/count).
- `kompas_assembly_ops("measure_gap")`: `Lmax`/`Gap` КОМПАС оставляет нулями, когда тела не касаются (замер: пластины через 30 мм → `Lmin=30`, `Lmax=0`, `Gap=0`), поэтому `gap_mm=0` читалось как «в контакте». Добавлена пометка брать зазор из `lmin_mm`.
- `kompas_open_document`: открытый документ теперь активируется (Open только добавляет его в коллекцию, и следующий инструмент правил чужой активный документ).
- `kompas_hole`: `ksEndFaceType` задаётся явно, а не полагается на значение по умолчанию КОМПАСа.
- `kompas_save_document`: документированная конвертация в STEP/IGES/STL/SAT/XT/VRML без диалогов.
- `kompas_export_raster`: 3D-документы экспортируются документированным `ksDocument3D.SaveAsToRasterFormat`; для несохранённого документа закрывается панель экспорта КОМПАС v23.

## [0.3.3] - 2026-12-01

### Added
- `kompas_draw_2d("hatch")`: added `rect` (`[x, y, w, h]`) contour shorthand and internal cutouts `holes` (`[{"rect": ...}, {"circle": ...}, {"points": ...}]`), verified live in KOMPAS-3D v23 for both interior and edge-touching bolt/hole/spring cutouts so section hatching cleanly avoids unhatched fasteners.
- `kompas_draw_2d`: added automatic GOST 2.303 style-3 crosshairs via `"center": true` (and optional `center_ext`) on `circle` plus standalone `center_mark` primitive.
- `kompas_eskd_symbols`: added batch `items` / `items_file` mode (supports both `{"action", "params"}` and flat dicts, `compact=True`) to place 20–50 position leaders, roughness marks, bases, tolerances, cut lines, and tables in a single COM call (~158 ms for 6 mixed symbols).
- `kompas_batch`: added `kompas_export_raster` to `BATCHABLE` and raised `MAX_BATCH_ACTIONS` from `30` to `80`.

## [0.3.2] - 2026-11-30

### Added
- `audit_2d` detectors `A08_HATCH_ON_AXIS` (prohibited hatching across shaft/bolt centerlines per GOST 2.305), `A09_HATCH_OVERLAPS` (2D hatch bounding-box overlaps via API5 `ksGetObjGabaritRect`), and `A10_GASKET_CROSSES_OPENING` (continuous thin gasket strip crossing an opening centerline); raised O(N) grid cap to 4,500 segments per view for complex multi-stage gearboxes.
- Expanded `kompas_gost` offline engineering database with 5 new calculators/references: `gear` (GOST 9563/16532/1643), `splines` (GOST 6033/1139), `weld` (GOST 14771/5264/2.312), `spring` (GOST 13765/2.401), `eskd_conventions` (atomic ESKD rules for threads, unhatched parts, gaskets/seals, bearings, gear mesh, keys), plus automotive steels/bronzes (`09Г2С`, `60С2А`, `51ХФА`, `БрОЦС5-5-5`, `БрАЖ9-4`) and 9 additional GOST/OST standards.

## [0.3.1] - 2026-11-28

### Added
- `audit_2d` action in `kompas_drawing_manage` (`kompas_mcp/tools/audit_2d.py`): automated geometric & ESKD check for missing hole centers (GOST 2.303), dangling contour endpoints, uniform hatches (GOST 2.306), missing `ICutLine` section lines (GOST 2.305), view projection alignment, and text overlaps.
- High-res zoom `crop` (`[x1, y1, x2, y2]`) and `quadrants=True` (overview + 4 overlapping zoomed quadrants) in `kompas_export_raster`.
- 3D DFM/DFA `bolt_clearance` action in `kompas_cad_extra` with world-space placement AABB transforms to catch fasteners blocked by housing walls/feet.
- `kompas-mechanical-design` skill covering parametric 2D Single-Source-of-Truth workflow, DFM/DFA collectability gates, full 7-category mechanical/automotive checklist, and mandatory `audit_2d` + zoomed crop verification.

## [0.3.0] - 2026-11-27

### Added
- **Modular package architecture (`kompas_mcp/`)** with zero-overhead backward-compatible root aliases:
  - `kompas_mcp/core/com.py`: re-entrant `batch_com_session()` pooling COM proxy & mutex across `kompas_batch` steps.
  - `kompas_mcp/indexes/`: SQLite FTS5 `sdk_index` and lazy SQLite+LRU `api_index`.
  - `kompas_mcp/gost_db/` & `kompas_gost`: offline GOST/OST engineering database & calculator (ESKD, general machinery, automotive — GOST 25346/25347 fits, ISO 898-1 tightening torques, GOST 23360 keyways, GOST 13942/13943 circlips, GOST 520/8338 bearings, GOST 8752 oil seals, GOST 9833 O-rings, GOST 2789 roughness, materials & GOST 9.306 coatings, OST 37.001.*).
  - `kompas_library`: installed KOMPAS libraries discovery, 3D/2D fragment insertion, and autonomous GOST standard part generator (bolt, nut, washer, bearing).
  - `kompas_eskd_symbols`: native API7 ESKD drawing symbols (`roughness`, `spec_roughness`, `tolerance`, `base`, `position_leader`, `table`, `cut_line`, `remote_element`).
  - `kompas_cad_extra`: full MChX (`IMassInertiaParam7` in mm/kg), `embodiments`, silent STEP/IGES/Parasolid/STL `import_cad`, and circular/linear `assembly_pattern`.
- Extended 2D drafting: `custom`/`frameless`/`layout_style` sheet formats, extended dimension options (`orientation`, `prefix`/`suffix`/tolerances/frame/brackets/shelf), GOST text symbol conversion (`@1~`/`@2~`), and silent `.pdf` export verification.

### Performance & Cleanup
- `kompas_sdk_search` cold/warm latency reduced from `5 917 ms / 166 ms` to `7.9 ms / 1.3 ms`; RAM dropped from `+19.2 MB` to `+0.08 MB`.
- `api_index.load()` latency reduced from `33.5 ms` to `1.85 ms`; RAM dropped from `+5.92 MB` to `+0.17 MB`.
- Cached COM collections inside `kompas_draw_2d` loop.
- Removed 12 dead/rudiment scripts, empty `temp/` directory, and project-specific vacuum hardcodes from `project_rules.json`.

## [0.2.0] - 2026-11-27

### Added
- 14 modular MCP tools (47 total), Windows registry auto-detection for `KOMPAS_BIN` / `KOMPAS_SDK_HELP_ZIP`, FastMCP `instructions`, fast 2D raster export (`SaveAsToRasterFormat`), fast API5 `line`/`circle`, fast `clear_view` (~17 ms), Greek font fallback, and `kompas-mcp-dev` skill.

## [0.1.0] - 2026-10-26

First public release (33 MCP tools, ESKD drawing pipeline, offline SDK search, COM API gateway).
