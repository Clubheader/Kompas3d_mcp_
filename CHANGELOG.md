# Changelog

All notable changes are documented here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and the project uses
[Semantic Versioning](https://semver.org/).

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
