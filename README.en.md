# Kompas3d MCP

[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)

Local [MCP](https://modelcontextprotocol.io) server for automating **KOMPAS-3D v23** via its COM API (API5 + API7). Connects over `stdio` to any compatible MCP client (Antigravity, Cursor, Cline, Codex, etc.).

> **56 MCP tools**: documents, 3D parts (feature tree, topology, native holes, shells, 3D patterns, sweep/loft/rib/draft/helix/boolean, full mass/inertia MChX, embodiments, STEP/IGES/STL import), assemblies (insert, move, mates, circular/linear assembly patterns, solid interference, fastener audit, BOM), standard catalogs & GOST part generator, high-speed 2D drafting + ESKD symbols & tables, sheet metal with silent DXF flat-pattern export, specifications, offline GOST/OST engineering database (machinery + automotive), and SQLite FTS5 SDK search.
>
> Русская версия (основная): [README.md](README.md)
>
> **Unofficial project.** KOMPAS-3D is a product and trademark of ASCON. This repository is not affiliated with or endorsed by ASCON and contains no ASCON code or SDK files.

---

## Highlights & Performance

- **Offline GOST/OST Engineering Database (`kompas_gost`, `< 1 ms`, zero COM):** GOST 25346/25347 fits calculator, GOST 30893.1 general tolerances, metric threads + tap drills + tightening torques 8.8/10.9/12.9 (ISO 898-1), GOST 23360 keyways, GOST 13942/13943 circlips, GOST 520/8338 bearings, GOST 2789 roughness, automotive shaft oil seals (GOST 8752), O-rings (GOST 9833/18829), automotive steels/alloys/coatings (GOST 9.306), and OST 37.001.* / GOST R 41.* standards search.
- **Libraries & Standard Parts (`kompas_library`):** discovers installed KOMPAS libraries (`.l3d`, `.lfr`, `.kle`, `PolynomLib`), inserts 3D parts and 2D `.frw` fragments, and parametrically generates GOST bolts/nuts/washers/bearings directly into `.m3d` or the active assembly.
- **Fast 2D Drafting & ESKD Symbols (`kompas_draw_2d`, `kompas_drawing_manage`, `kompas_eskd_symbols`):** API5 single-call lines/circles (~600 primitives in ~450 ms), fast `clear_view` (~17 ms for 600+ objects), `custom`/`frameless` sheets, extended linear/diam/rad/angle dimensions, Greek auto-font, native ESKD symbols (`roughness`, `spec_roughness`, `tolerance`, `base`, `position_leader`, `table`, `cut_line`, `remote_element`), and silent PDF/DXF/DWG/PNG/JPG export.
- **3D Engineering Extras (`kompas_cad_extra`):** `mass_inertia` (`IMassInertiaParam7` in mm/kg), `embodiments` (`IEmbodimentsManager`), silent `import_cad` (STEP/IGES/Parasolid/STL), and `assembly_pattern` (circular/linear component arrays in `.a3d`).
- **Sketches, Gears, Animation & CNC (fork additions):**
  - `kompas_sketch` — edit an existing part sketch: `list` / `read` / `add` primitives / `clear` (documented `ksSketchDefinition.BeginEdit → ksDocument2D → EndEdit`, verified by mass and face count before/after);
  - `kompas_gear` — involute spur gear per GOST 16532 (KOMPAS exposes no gear API; the profile is computed here), self-checked against profile area (2 %) and tip diameter (0.2 mm);
  - `kompas_transmission` — gear pair calculation: ratio, pitch diameters, center distance, transverse contact ratio, undercut warning, optional build of both gears;
  - `kompas_animate` — assembly animation without any animation API: per-frame component rotation, window capture, GIF assembly;
  - `kompas_cnc_gcode` — 2.5D contour → G-code with depth passes and miter tool-radius offset (KOMPAS has no CAM API).
- **Low RAM & Fast Startup:** SQLite FTS5 `sdk_index` (`5.9 s → ~1–8 ms`, `19.2 MB → 0.08 MB` RAM), lazy SQLite `api_index` (`33.5 ms → 1.85 ms`, `5.9 MB → 0.17 MB` RAM), re-entrant COM session pooling in `kompas_batch`, and Windows registry auto-detection of `KOMPAS_BIN` / `KOMPAS_SDK_HELP_ZIP`.

---

## Installation & Client Config

```powershell
git clone https://github.com/Egowkins/Kompas3d_mcp_.git
cd Kompas3d_mcp_
python -m venv .venv
.venv\Scripts\python -m pip install -r requirements.txt
```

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

## Development & Testing

```powershell
.venv\Scripts\python -m pip install -r requirements-dev.txt
.venv\Scripts\python -m pytest -q
powershell -ExecutionPolicy Bypass -File .agents\skills\kompas-mcp-dev\scripts\restart_and_check.ps1
```

## License

[MIT](LICENSE) — based on open-source [kompas3d-mcp](https://github.com/semyyon/kompas3d-mcp) (MIT) and significantly extended. Built with [Model Context Protocol](https://modelcontextprotocol.io) and [pywin32](https://github.com/mhammond/pywin32).
