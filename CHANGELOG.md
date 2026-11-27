# Changelog

All notable changes are documented here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and the project uses
[Semantic Versioning](https://semver.org/).

## [0.2.0] - 2026-11-27

### Added
- **14 new MCP tools** (47 tools total, all registered in `kompas_batch`):
  - `ext_part.py`: `kompas_part_tree`, `kompas_topology`, `kompas_manage_feature`, `kompas_aux_geometry`, `kompas_hole`, `kompas_shell`, `kompas_pattern`, `kompas_advanced_op`.
  - `ext_assembly.py`: `kompas_mate`, `kompas_assembly_ops`.
  - `ext_draw2d.py`: `kompas_draw_2d` (including `leader`, `hatch`, `spline`, `primitives_file`, `compact`, `zoom_all`, `font`/`italic`/`bold`, automatic Greek font fallback), `kompas_drawing_manage` (including `clear_view`, `get_sheet_format`, `set_sheet_format`, `zoom_all`, silent DXF/DWG/PDF/PNG/JPG export).
  - `ext_sheet_spec.py`: `kompas_sheet_metal`, `kompas_specification`.
- Windows registry auto-detection for `KOMPAS_BIN` and `KOMPAS_SDK_HELP_ZIP`.
- Built-in FastMCP `instructions` returned on `initialize`.
- Native 2D raster export in `kompas_export_raster` (`SaveAsToRasterFormat`, ~60–200 ms, dialog-free, `max_px` downscaling, multi-sheet `.cdw` support via `page`).
- `force=True` flag on `kompas_save_document` for saving freeform/schematic `.cdw` drawings without the full ESKD lint gate.
- `kompas-mcp-dev` workflow skill and `restart_and_check.ps1` stdio verification script.

### Changed & Fixed
- Switched `kompas_draw_2d` `line` and `circle` primitives to single-call API5 (`ksLineSeg` / `ksCircle`) — ~8× faster on large drawings (600 primitives in ~450 ms).
- Added fast-path `clear_view` (`ksSelectGroup` + `ksDeleteObj(0)`) clearing 600+ objects in ~17 ms while preserving multi-view/layer isolation and KOMPAS internal view objects.
- Fixed exponential Win32 `EnumChildWindows` recursion in `kompas_screenshot` (~180 s hang reduced to ~170 ms).
- Fixed `ISheetMetalBody` thickness/profile handling, `IShell.ThinType` inward/outward orientation, native coordinate axes (`o3d_axisOX/OY/OZ`), `IConicHoleParameters.ConicAngle`, `IModelObject.Name` rename, `IAngleDimensions.Add(10)`, and silent DXF export via `doc5.ksSaveToDXF`.
- Cached `get_typed_api()` generated COM module and added `set_stamp` readback verification.

## [0.1.0] - 2026-10-26

First public release.

### Added
- MCP server for KOMPAS-3D v23 over stdio with 33 tools: documents, tree and measurements,
  assembly insert/move, part properties, solid features, interference and BOM checks,
  `kompas_batch` for chains of calls, and a cross-process lock around COM.
- Drawing pipeline: `kompas_snapshot`, `kompas_place_dimensions`, `kompas_check_drawing`,
  `kompas_build_drawing` driven by a JSON spec with a schema and examples.
- Offline SDK help search and a COM API gateway with name validation.
- Test suite that runs without KOMPAS; GitHub Actions workflow on Windows.
