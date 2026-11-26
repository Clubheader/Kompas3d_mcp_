---
name: kompas-mcp-dev
description: >-
  Mandatory post-change workflow whenever modifying, fixing, or extending the
  KOMPAS-3D MCP server (server.py, ext_*.py, api_index.py, drawing_rules.py,
  jobs/, etc.). Always activate this skill after editing the KOMPAS MCP
  codebase to run offline unit tests, execute live KOMPAS-3D v23 verification
  for both newly added and fixed functionality, restart the running MCP server
  process, and verify the MCP stdio handshake.
---

# KOMPAS-3D MCP Development & Release Workflow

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
