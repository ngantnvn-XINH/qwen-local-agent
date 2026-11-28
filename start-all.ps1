$ErrorActionPreference = "SilentlyContinue"
$proj = Split-Path -Parent $MyInvocation.MyCommand.Path

# 1. Start llama-server if port 8080 is not healthy
$llamaOk = $false
try {
  $h = Invoke-RestMethod -Uri "http://127.0.0.1:8080/health" -TimeoutSec 2
  if ($h.status -eq "ok") { $llamaOk = $true }
} catch {}

if (-not $llamaOk) {
  $llamaScript = "C:\Users\Admin\.gemini\antigravity\scratch\llama-cpp\start-qwen36.ps1"
  if (Test-Path $llamaScript) {
    Write-Host "Starting llama-server (Qwen3.6 35B-A3B)..."
    Start-Process powershell -ArgumentList "-NoExit", "-ExecutionPolicy", "Bypass", "-File", $llamaScript
    Start-Sleep -Seconds 10
  } else {
    Write-Warning "llama-server launcher not found at $llamaScript. Make sure llama-server is running on port 8080."
  }
}

# 2. Start Qwen Local Agent Web UI on port 8090
Write-Host "Starting Qwen Local Agent Web UI at http://127.0.0.1:8090 ..."
Start-Process "http://127.0.0.1:8090"
& "$proj\.venv\Scripts\python.exe" -m uvicorn app:app --app-dir "$proj" --host 127.0.0.1 --port 8090
