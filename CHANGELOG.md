# Changelog

All notable changes are documented here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and the project uses
[Semantic Versioning](https://semver.org/).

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
