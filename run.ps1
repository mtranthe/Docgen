# DocGen - Run server
# Use from a terminal where Python is available (e.g. "python" or "py" in PATH)

$root = $PSScriptRoot
Set-Location $root

# Prefer venv if present
if (Test-Path ".venv\Scripts\python.exe") {
    & ".venv\Scripts\python.exe" server.py
} elseif (Get-Command python -ErrorAction SilentlyContinue) {
    python server.py
} elseif (Get-Command py -ErrorAction SilentlyContinue) {
    py server.py
} else {
    Write-Host "Python not found. Install Python or add it to PATH, then run:" -ForegroundColor Yellow
    Write-Host "  cd DocGen" -ForegroundColor Cyan
    Write-Host "  pip install -r requirements.txt" -ForegroundColor Cyan
    Write-Host "  python server.py" -ForegroundColor Cyan
    exit 1
}
