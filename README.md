# Kompas3d MCP

[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)

Локальный [MCP](https://modelcontextprotocol.io)-сервер для автоматизации **КОМПАС-3D v23** через COM API (API5 + API7). Подключается по `stdio` к любому совместимому MCP-клиенту (Antigravity, Cursor, Cline, Codex и др.).

> **56 MCP-инструментов**: управление документами, 3D-моделирование (дерево, топология, отверстия, оболочки, массивы, сложные операции, МЦХ, исполнения, импорт STEP/IGES/STL), сборки (вставка, перемещение, сопряжения, круговые/линейные массивы, пересечения, аудит крепежа), библиотеки и генератор стандартных изделий ГОСТ, быстрое 2D-черчение + символы ЕСКД и таблицы, листовой металл с развёрткой в DXF, спецификации, офлайн-база ГОСТ/ОСТ (машиностроение и автопром) и мгновенный поиск по справке SDK (SQLite FTS5).
>
> English version: [README.en.md](README.en.md)
>
> **Неофициальный проект.** КОМПАС-3D — продукт и товарный знак АСКОН. Репозиторий не связан с АСКОН и не содержит кода или файлов SDK АСКОН.

---

## Ключевые возможности и производительность

- **Офлайн-база ГОСТ/ОСТ (`kompas_gost`, `< 1 мс`, без COM):**
  - точный расчёт допусков и посадок **ГОСТ 25346 / 25347** (мкм, зазор/натяг, рекомендации) и общих допусков **ГОСТ 30893.1**;
  - метрические резьбы (крупный и мелкий шаг **ГОСТ 24705/8724**), свёрла, отверстия **ГОСТ 11284**, фаски/проточки **ГОСТ 10549** и **моменты затяжки 8.8 / 10.9 / 12.9 (ГОСТ Р ИСО 898-1)**;
  - шпонки **ГОСТ 23360**, канавки стопорных колец **ГОСТ 13942/13943**, подшипники и посадки **ГОСТ 520/8338**, шероховатость **ГОСТ 2789**;
  - **автомобилестроение:** манжеты валов **ГОСТ 8752**, кольца O-ring **ГОСТ 9833/18829**, стандарты **ОСТ 37.001.***, **ГОСТ Р 41.***, стали/чугуны/алюминий (**40Х, 18ХГТ, 20ХГНР, ВЧ50, АК7ч…**) и покрытия **ГОСТ 9.306**.
- **Библиотеки и стандартные изделия (`kompas_library`):** поиск установленных библиотек КОМПАС (`.l3d`, `.lfr`, `.kle`, `PolynomLib`), вставка 3D-моделей в сборку и 2D-фрагментов в чертёж, автономная параметрическая генерация стандартного крепежа и подшипников ГОСТ (`bolt`, `nut`, `washer`, `bearing`) с немедленной вставкой в сборку.
- **Быстрое 2D-черчение, ЕСКД-оформление и авто-аудит (`kompas_draw_2d`, `kompas_drawing_manage`, `kompas_eskd_symbols`):**
  - одновызовные API5-примитивы (~600 примитивов за ~450 мс), кэширование COM-коллекций, `clear_view` (~17 мс на 600+ объектов), автоцентровка окружностей (`"center": true` и `center_mark`), штриховка с внутренними вырезами `"holes"` под болты/отверстия/пружины;
  - форматы `A0`–`A5` и `custom`, `frameless` / выбор оформления `.lyt`, расширенные размеры (`orientation`, `prefix`/`suffix`/допуски/рамка/скобки/полка), греческие шрифты (`Times New Roman` автоматически);
  - нативные ЕСКД-символы API7 (одиночно и пакетно через `items`/`items_file`): шероховатость (`IRough` / `ISpecRough`), допуски формы (`ITolerance`), базы (`IBase`), позиции (`IPositionLeader`), таблицы (`IDrawingTable`), линии разреза (`ICutLine`) и выносные элементы (`IRemoteElement`);
  - автоматический аудит чертежа **`audit_2d`** (`A01`–`A10`: центровки отверстий, висящие концы стенок/расточек, однообразные штриховки ГОСТ 2.306, линии разрезов `ICutLine`, проекционная связь видов, наложения текста, X-пересечения контуров, штриховка по осям валов/болтов, перекрытие штриховок и сплошные прокладки через проёмы);
  - тихий экспорт в `.pdf`, `.dxf`, `.dwg`, `.png`, `.jpg` и быстрый 2D-растр (`kompas_export_raster`, ~60–200 мс, `page`, `max_px`, зум-кроп `crop` и авто-квадранты `quadrants=True`).
- **Полный 3D и сборки (`kompas_cad_extra` + `part_ext` + `assembly_ext`):** полные МЦХ (`IMassInertiaParam7` в мм и кг), исполнения (`IEmbodimentsManager`), тихий импорт `.step`/`.igs`/`.x_t`/`.stl`, круговые и линейные массивы компонентов в сборках, проверка доступа ключа и хода выкручивания болтов (**`bolt_clearance`**), нативные отверстия, оболочки, 3D-массивы, сопряжения, листовой металл и спецификации.
- **Эскизы, шестерни, анимация и ЧПУ (добавлено в форке):**
  - `kompas_sketch` — правка существующего эскиза детали: `list` / `read` / `add` примитивов / `clear` (документированный путь `ksSketchDefinition.BeginEdit → ksDocument2D → EndEdit`, проверка по массе и числу граней до/после);
  - `kompas_gear` — эвольвентное цилиндрическое колесо по ГОСТ 16532 (в API КОМПАСа шестерён нет, профиль считается по `db=d·cosα`, `da=m(z+2)`, `df=m(z−2,5)`); самопроверка: масса против площади профиля (2 %) и диаметр вершин (0,2 мм);
  - `kompas_transmission` — расчёт передачи: передаточное, делительные диаметры, межосевое расстояние, коэффициент торцевого перекрытия, предупреждение о подрезании (z<17), опционально построение обоих колёс;
  - `kompas_animate` — анимация сборки без API анимации: покадровый поворот компонента (`kompas_move` матрицей), снимок окна, сборка GIF (8 кадров ≈ 1 с);
  - `kompas_cnc_gcode` — 2.5D-контур → G-код (G21/G90/G17, проходы на глубину, M8/M9/M30) с miter-смещением под радиус фрезы; CAM в API КОМПАСа нет — траектория считается в инструменте.
- **Минимальное потребление памяти и быстрая работа:**
  - `kompas_sdk_search` переведён на **SQLite FTS5** (`5 917 мс → ~1–8 мс`, `19.2 МБ → 0.08 МБ` RAM);
  - `api_index` использует ленивый **SQLite-кэш** с LRU (`33.5 мс → 1.85 мс`, `5.9 МБ → 0.17 МБ` RAM);
  - `kompas_batch` переиспользует одну COM-сессию (`batch_com_session`) на всю цепочку команд;
  - `KOMPAS_BIN` и `KOMPAS_SDK_HELP_ZIP` определяются автоматически из реестра Windows.

---

## Требования и установка

- Windows 10/11, **КОМПАС-3D v23** (x64), Python 3.10+ (разработка на 3.12)

```powershell
git clone https://github.com/Egowkins/Kompas3d_mcp_.git
cd Kompas3d_mcp_
python -m venv .venv
.venv\Scripts\python -m pip install -r requirements.txt
```

Подключение к любому MCP-клиенту (укажите абсолютные пути к вашей папке):

```json
{
  "mcpServers": {
    "kompas3d": {
      "command": "C:\\tools\\Kompas3d_mcp_\\.venv\\Scripts\\python.exe",
      "args": ["C:\\tools\\Kompas3d_mcp_\\server.py"]
    }
  }
}
```

---

## Все инструменты (51)

- **Документы и визуализация (11):** `kompas_status`, `kompas_launch`, `kompas_create_document`, `kompas_open_document`, `kompas_save_document`, `kompas_close_document`, `kompas_backup`, `kompas_screenshot`, `kompas_view`, `kompas_export_raster`, `kompas_auto_dialogs`.
- **3D-детали (14):** `kompas_shape`, `kompas_feature`, `kompas_part_props`, `kompas_variables`, `kompas_measure`, `kompas_get_bbox`, `kompas_part_tree`, `kompas_topology`, `kompas_manage_feature`, `kompas_aux_geometry`, `kompas_hole`, `kompas_shell`, `kompas_pattern`, `kompas_advanced_op`.
- **Сборки, каталоги и инженерные расчёты (10):** `kompas_get_tree`, `kompas_insert`, `kompas_move`, `kompas_mate`, `kompas_assembly_ops`, `kompas_audit_fasteners`, `kompas_interference`, `kompas_bom`, `kompas_library`, `kompas_cad_extra`.
- **2D-черчение, ЕСКД и чертежи (8):** `kompas_draw_2d`, `kompas_drawing_manage`, `kompas_eskd_symbols`, `kompas_model_summary`, `kompas_snapshot`, `kompas_place_dimensions`, `kompas_check_drawing`, `kompas_build_drawing`.
- **Листовой металл и спецификации (2):** `kompas_sheet_metal`, `kompas_specification`.
- **Справочники, SDK и автоматизация (6):** `kompas_gost`, `kompas_sdk_search`, `kompas_api`, `kompas_batch`, `kompas_run_job`, `kompas_run_script`.

---

## Архитектура проекта

```text
├── server.py                        # Точка входа FastMCP (stdio), базовые инструменты и регистрация
├── kompas_mcp/
│   ├── core/
│   │   └── com.py                   # Межпроцессный мьютекс Windows и пулинг COM-сессий батча
│   ├── indexes/
│   │   ├── sdk_index.py             # Офлайн-поиск по справке SDK на SQLite FTS5
│   │   └── api_index.py             # Ленивый SQLite-индекс COM-типов API5/API7 (.tlb)
│   ├── gost_db/
│   │   └── tables.py                # База таблиц и расчётов ГОСТ/ОСТ (машиностроение + автопром)
│   └── tools/
│       ├── part_ext.py              # Расширения 3D-деталей (8 инструментов)
│       ├── assembly_ext.py          # Сопряжения и операции сборок (2 инструмента)
│       ├── draw2d.py                # Быстрое 2D-черчение и управление чертежами (2 инструмента)
│       ├── eskd_symbols.py          # ЕСКД-обозначения и таблицы на чертеже (kompas_eskd_symbols)
│       ├── sheet_spec.py            # Листовой металл и спецификации (2 инструмента)
│       ├── library.py               # Каталоги, фрагменты и генератор ГОСТ-крепежа (kompas_library)
│       ├── cad_extra.py             # МЦХ, исполнения, импорт STEP/IGES/STL, массивы сборок (kompas_cad_extra)
│       └── gost.py                  # Офлайн-инструмент kompas_gost
├── composer.py / layout.py / drawing_rules.py / model_summary.py  # Движок ассоциативных чертежей ЕСКД
├── project_rules.json / schemas/ / templates/ / jobs/             # Правила, схемы, шаблоны и сценарии
├── tests/                                                         # Офлайн unit-тесты (415+ проверок)
└── .agents/skills/                                                # Скиллы kompas-mcp-dev и kompas-mechanical-design (DFM/DFA + ЕСКД)
```

---

## Разработка и проверка

```powershell
.venv\Scripts\python -m pip install -r requirements-dev.txt
.venv\Scripts\python -m pytest -q
powershell -ExecutionPolicy Bypass -File .agents\skills\kompas-mcp-dev\scripts\restart_and_check.ps1
```

## Лицензия

[MIT](LICENSE) — основано на открытом [kompas3d-mcp](https://github.com/semyyon/kompas3d-mcp) (MIT) и существенно расширено. Построено на [Model Context Protocol](https://modelcontextprotocol.io) и [pywin32](https://github.com/mhammond/pywin32).
