param(
    [string]$ServerDir = ""
)

$ErrorActionPreference = "Stop"

if (-not $ServerDir) {
    # Resolve repo root relative to .agents/skills/kompas-mcp-dev/scripts
    $candidate = (Resolve-Path (Join-Path $PSScriptRoot "..\..\..\..")).Path
    if (Test-Path (Join-Path $candidate "server.py")) {
        $ServerDir = $candidate
    } elseif (Test-Path (Join-Path (Get-Location).Path "server.py")) {
        $ServerDir = (Get-Location).Path
    } else {
        throw "Could not locate server.py. Pass -ServerDir <path>."
    }
}

$py = Join-Path $ServerDir ".venv\Scripts\python.exe"
$srv = Join-Path $ServerDir "server.py"
if (-not (Test-Path $py)) { throw "Python venv not found: $py" }
if (-not (Test-Path $srv)) { throw "server.py not found: $srv" }

Write-Output "=== 1. Stopping stale KOMPAS MCP server.py processes ==="
$procs = Get-CimInstance Win32_Process | Where-Object {
    $_.Name -match "^python" -and $_.CommandLine -match "server\.py" -and $_.CommandLine -match [regex]::Escape((Split-Path $ServerDir -Leaf))
}
if ($procs) {
    foreach ($p in $procs) {
        Write-Output "  Stopping PID $($p.ProcessId): $($p.CommandLine)"
        Stop-Process -Id $p.ProcessId -Force -ErrorAction SilentlyContinue
    }
    Start-Sleep -Milliseconds 500
} else {
    Write-Output "  No running server.py processes found."
}

Write-Output "=== 2. Verifying MCP stdio handshake (initialize + tools/list) ==="
$env:KOMPAS_SERVER_PY = $srv
$env:KOMPAS_VENV_PY = $py
@'
import json, os, subprocess, sys

py = os.environ["KOMPAS_VENV_PY"]
srv = os.environ["KOMPAS_SERVER_PY"]

p = subprocess.Popen(
    [py, srv],
    stdin=subprocess.PIPE,
    stdout=subprocess.PIPE,
    stderr=subprocess.PIPE,
    text=True,
    encoding="utf-8",
    bufsize=1,
)

def rpc(obj):
    p.stdin.write(json.dumps(obj) + "\n")
    p.stdin.flush()

try:
    rpc({
        "jsonrpc": "2.0", "id": 1, "method": "initialize",
        "params": {"protocolVersion": "2024-11-05", "capabilities": {}, "clientInfo": {"name": "skill-verify", "version": "1.0"}}
    })
    line1 = p.stdout.readline()
    if not line1:
        err = p.stderr.read()
        print("FAIL: empty initialize response. STDERR:", err)
        sys.exit(1)
    r1 = json.loads(line1)
    res1 = r1.get("result", {})
    instr = res1.get("instructions", "")
    print(f"  INIT OK: server={res1.get('serverInfo')} protocol={res1.get('protocolVersion')} instructions_len={len(instr)}")

    rpc({"jsonrpc": "2.0", "method": "notifications/initialized"})
    rpc({"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}})
    r2 = json.loads(p.stdout.readline())
    tools = r2.get("result", {}).get("tools", [])
    print(f"  TOOLS OK: {len(tools)} tools exposed via stdio")
finally:
    try:
        p.stdin.close()
    except Exception:
        pass
    p.terminate()
    try:
        p.wait(timeout=5)
    except Exception:
        p.kill()
'@ | & $py -

if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
Write-Output "=== 3. Done: MCP server restarted cleanly and stdio verified ==="
