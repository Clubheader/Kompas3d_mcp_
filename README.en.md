# Kompas3d MCP

[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)

Local [MCP](https://modelcontextprotocol.io) server for automating **KOMPAS-3D v23** via its COM API (API5 + API7). Connects over `stdio` to any compatible MCP client (Antigravity, Cursor, Cline, Codex, etc.).

> **47 MCP tools**: document lifecycle, 3D part modeling (feature tree, topology, native holes, shells, 3D patterns, sweep/loft/rib/draft/helix/boolean), assemblies (batch insert, move, mates, gap & solid interference checks, fastener audit, BOM), high-speed 2D drafting & ESKD drawing management, sheet metal with silent DXF flat-pattern export, native specifications, and offline SDK help search.
>
> Русская версия (основная): [README.md](README.md)
>
> **Unofficial project.** KOMPAS-3D is a product and trademark of ASCON. This repository is not affiliated with or endorsed by ASCON and contains no ASCON code or SDK files.

---

## Highlights

- **Full 3D Part Modeling:** solid operations, feature tree & topology inspection (bodies, faces, edges with coordinates and normals), native API7 holes (simple, counterbore, countersink, counterdrill, conic), thin-walled shells, 3D patterns (linear, grid, circular, mirror), sweep/loft/rib/draft/helix/boolean ops, and model variables.
- **Assemblies:** verified batch insert & move, assembly mates (`kompas_mate`), component replace/fix/visibility/delete, 3D gap measurement (`IMeasurement3D`), real solid-body interference detection, fastener engagement audit, and BOM reading.
- **Fast 2D Drafting & Drawings:**
  - `kompas_draw_2d` creates lines and circles via single-call API5 (~600 primitives in ~450 ms) and supports arcs, rectangles, polylines, polygons, ellipses, splines (`IBezier`), leaders, hatches, dimensions, `primitives_file`, and compact summaries;
  - automatic font fallback to `Times New Roman` whenever Greek characters (`α`, `β`, `ω`, `Δ`, `Φ`, …) appear in text or leaders, plus explicit `font`, `italic`, `bold` options;
  - `kompas_drawing_manage`: views, associative standard views, layers, sheet format (`A0`–`A5`), title block (`get_stamp`/`set_stamp` with readback verification), technical demands, silent DXF/DWG/PDF/PNG/JPG export, and fast `clear_view` (~17 ms for 600+ objects).
- **Fast Visual Verification:** `kompas_export_raster` supports both 3D models and 2D drawings/fragments (native 2D raster in ~60–200 ms with zero dialogs, multi-sheet `.cdw` support via `page`, and optional `max_px` downscaling); `kompas_screenshot` captures the KOMPAS window in ~170 ms.
- **Sheet Metal & Specifications:** sheet metal bodies & edge bends, flat-pattern toggle, silent DXF flat-pattern export, and native specification editing + CSV/JSON BOM export.
- **Zero-Config Path Discovery:** `KOMPAS_BIN` and `KOMPAS_SDK_HELP_ZIP` are auto-detected from the Windows registry.
- **Built-in MCP Instructions:** the server exposes concise workflow instructions in `initialize.instructions`.

---

## Requirements

- Windows 10 / 11
- **KOMPAS-3D v23** (x64)
- Python 3.10+ (developed and tested on Python 3.12)
- Packages from [requirements.txt](requirements.txt): `mcp`, `pywin32`, `Pillow`, `numpy`, `jsonschema`

Because the server talks to KOMPAS-3D over COM, it must run on the same Windows host under the same user account as KOMPAS-3D.

---

## Installation

```powershell
git clone https://github.com/Egowkins/Kompas3d_mcp_.git
cd Kompas3d_mcp_
python -m venv .venv
.venv\Scripts\python -m pip install -r requirements.txt
```

Verify the server loads cleanly (it does not launch KOMPAS by itself):

```powershell
.venv\Scripts\python -c "import server; print(server.kompas_status())"
```

---

## Connect to an MCP Client

Register `server.py` as a stdio MCP server using absolute paths (adjust `C:\tools\Kompas3d_mcp_` to your checkout path):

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

### Optional Environment Variables

Usually unnecessary because paths are resolved from the Windows registry automatically:

| Variable | Purpose |
|---|---|
| `KOMPAS_BIN` | KOMPAS-3D `Bin` folder containing COM type libraries (`.tlb`) |
| `KOMPAS_SDK_HELP_ZIP` | Path to `KOMPAS_SDK_ru-RU.zip` for offline `kompas_sdk_search` |
| `KOMPAS_STUBS_DIR` | Optional SDK `.pyi` stubs folder for richer `kompas_api` hints |
| `KOMPAS_RULES_MD` | Optional Markdown checklist for visual drawing inspection |

---

## Tools (47)

### Documents, Window & Visual Inspection
- `kompas_status`, `kompas_launch`, `kompas_create_document`, `kompas_open_document`, `kompas_save_document` (supports `.step`/`.stl`/`.pdf`/`.dxf` and `force=True` for schematic `.cdw`), `kompas_close_document`, `kompas_backup`
- `kompas_screenshot`, `kompas_view`, `kompas_export_raster` (3D & 2D native raster with `resolution`, `max_px`, `page`), `kompas_auto_dialogs`

### 3D Parts (`.m3d`)
- `kompas_shape`, `kompas_feature`, `kompas_part_props`, `kompas_variables`, `kompas_measure`, `kompas_get_bbox`
- `kompas_part_tree`, `kompas_topology`, `kompas_manage_feature`, `kompas_aux_geometry`, `kompas_hole`, `kompas_shell`, `kompas_pattern`, `kompas_advanced_op`

### Assemblies (`.a3d`)
- `kompas_get_tree`, `kompas_insert`, `kompas_move`, `kompas_mate`, `kompas_assembly_ops`, `kompas_audit_fasteners`, `kompas_interference`, `kompas_bom`

### 2D Drafting & Drawings (`.cdw` / `.frw`)
- `kompas_draw_2d` (fast API5 `line`/`circle`, `arc`, `arc_3pt`, `rectangle`, `polyline`, `polygon`, `ellipse`, `spline`, `point`, `text` with `font`/`italic`/`bold` + Greek auto-fallback, `leader`, `hatch`, dimensions, `primitives_file`, `compact`, `zoom_all`)
- `kompas_drawing_manage` (`list_views`, `create_view`, `create_std_views`, `edit_view`, `set_active_view`, `rebuild_views`, `clear_view`, `list_layers`, `create_layer`, `set_active_layer`, `list_objects`, `delete_object`, `get_stamp`, `set_stamp`, `get_tech_demand`, `set_tech_demand`, `get_sheet_format`, `set_sheet_format`, `zoom_all`, `export`)
- `kompas_model_summary`, `kompas_snapshot`, `kompas_place_dimensions`, `kompas_check_drawing`, `kompas_build_drawing`

### Sheet Metal & Specifications
- `kompas_sheet_metal`, `kompas_specification`

### SDK, Batching & Escape Hatches
- `kompas_batch`, `kompas_sdk_search`, `kompas_api`, `kompas_run_job`, `kompas_run_script`

---

## Development & Testing

Run the offline test suite (no KOMPAS-3D instance required):

```powershell
.venv\Scripts\python -m pip install -r requirements-dev.txt
.venv\Scripts\python -m pytest -q
```

After modifying server code, stop stale `server.py` processes and verify the MCP stdio handshake:

```powershell
powershell -ExecutionPolicy Bypass -File .agents\skills\kompas-mcp-dev\scripts\restart_and_check.ps1
```

---

## Limitations

- Tested on Windows 10/11 and **KOMPAS-3D v23** only.
- ASCON SDK help archives and stub files are proprietary and not included.
- `kompas_run_script` executes arbitrary Python with your user privileges — connect only trusted MCP clients.

---

## License

[MIT](LICENSE) — based on open-source [kompas3d-mcp](https://github.com/semyyon/kompas3d-mcp) (MIT) and significantly extended. Built with [Model Context Protocol](https://modelcontextprotocol.io) and [pywin32](https://github.com/mhammond/pywin32).
