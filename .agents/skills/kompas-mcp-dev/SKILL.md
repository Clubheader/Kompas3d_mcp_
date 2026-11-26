---
name: kompas-mcp-dev
description: >-
  Mandatory workflow for working with KOMPAS-3D via MCP and for modifying,
  fixing, or extending the KOMPAS-3D MCP server (server.py, ext_*.py,
  api_index.py, drawing_rules.py, jobs/, etc.). Activate this skill: (1)
  whenever the user asks to work in KOMPAS-3D and the KOMPAS MCP server or
  KOMPAS-3D itself is not running or fails to respond (ensure the server and
  KOMPAS-3D are brought up first); and (2) after any edit to the KOMPAS MCP
  codebase to run offline unit tests, execute live KOMPAS-3D v23 verification
  for both newly added and fixed functionality, restart the running MCP server
  process, and verify the MCP stdio handshake.
---

# KOMPAS-3D MCP Runtime & Development Workflow

## 0. Working in KOMPAS-3D: Bring Up the Server if Down

Whenever the user asks to perform a task in KOMPAS-3D (2D drawings, 3D parts, assemblies, exports, measurements):

1. Check connectivity first by calling `kompas_status`.
2. **If the `kompas3d` MCP server is not running, fails to connect, or times out:**
   - Verify `%USERPROFILE%\.gemini\config\mcp_config.json` has the `kompas3d` server configured (pointing to `.venv/Scripts/python.exe` and `server.py`).
   - Run the recovery/restart check script to clear any stuck `server.py` process and confirm the MCP server starts and answers `initialize` + `tools/list` cleanly:
     ```powershell
     powershell -ExecutionPolicy Bypass -File .agents\skills\kompas-mcp-dev\scripts\restart_and_check.ps1
     ```
   - If the `kompas3d` MCP tools are still not mounted in the current session after confirming stdio works, tell the user to click **Refresh** in **Additional Options (...) -> MCP Servers** (or start a new chat) so the client reconnects to the freshly verified server.
3. **If the MCP server responds with `KOMPAS-3D is not running`:**
   - Automatically call `kompas_launch` to start KOMPAS-3D before proceeding with the user's CAD task.

---

## Modifying / Extending the KOMPAS-3D MCP Server

Whenever you add functionality, refactor, or fix a bug in the KOMPAS-3D MCP server, you **MUST** complete every step below before reporting the work as done. Never leave a stale `server.py` process running after code changes.

## 1. Offline Unit Tests (New + Existing)

1. Add or update unit tests in `tests/test_extensions.py` (or the relevant `tests/test_*.py` file) covering:
   - Every newly added tool, action, parameter, and validator.
   - A regression check for every fixed bug.
   - Registration in `_REGISTERED_TOOLS` and `BATCHABLE` (if batchable).
2. Run the full offline test suite:
   ```powershell
   .venv\Scripts\python.exe -m pytest -q
   ```
   All tests must pass with zero regressions.

## 2. Live Verification on KOMPAS-3D v23 (New + Fixed)

Run a targeted live verification script against the real KOMPAS-3D v23 COM API (serially — ensure no other chat/agent is mutating KOMPAS at the same time):

- Test **every newly added tool/action/branch** end-to-end.
- Test **every fixed bug** explicitly (reproducing the previously failing scenario and asserting the fixed behavior, e.g., timing, gabarit, mass/face delta, file creation, readback values, cleanup on failure).
- Trust measured model evidence (bounding box, face/body counts, mass, readback properties, exported file bytes) rather than bare boolean return codes.
- Close all temporary test documents without saving (`save=False`) and delete temporary files after the run.

## 3. Restart the MCP Server & Verify Stdio Handshake

Always restart the running KOMPAS MCP server after edits so MCP clients do not stay connected to stale in-memory Python code, then verify the JSON-RPC stdio handshake (`initialize`, `instructions`, `tools/list`):

```powershell
powershell -ExecutionPolicy Bypass -File .agents\skills\kompas-mcp-dev\scripts\restart_and_check.ps1
```

Or globally:
```powershell
powershell -ExecutionPolicy Bypass -File "$env:USERPROFILE\.gemini\config\skills\kompas-mcp-dev\scripts\restart_and_check.ps1" -ServerDir "<path-to-kompas-mcp-repo>"
```

Verify from the script output that:
- Stale `server.py` processes were stopped cleanly.
- `initialize` succeeded with non-empty `instructions`.
- `tools/list` returned the expected tool count with all newly added tools present and zero stray bytes on stdout.
- Remind the user to click **Refresh** in **Additional Options (...) -> MCP Servers** (or open a new chat) if tool schemas/names changed in the active client session.

## 4. Cleanliness Before Git Push

Before committing/pushing changes to git:
- Clear runtime logs in `logs/` (ignored by `.gitignore`, keep the repo clean).
- Confirm no temporary test drawings, personal paths, or secrets are staged (`git status --short`).
