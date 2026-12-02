# Store (or replace) the Claude API key for SlideFinder, reading it from the clipboard.
param([switch]$FromSetup)
$Root   = Join-Path $env:LOCALAPPDATA "SlideFinder"
$AppDir = Join-Path $Root "app"
$vpy    = Join-Path $Root "venv\Scripts\python.exe"
$Here   = Split-Path -Parent $MyInvocation.MyCommand.Path

if (-not $FromSetup) {
    Get-CimInstance Win32_Process -Filter "Name='pythonw.exe' OR Name='python.exe'" -ErrorAction SilentlyContinue |
        Where-Object { $_.ExecutablePath -like "$Root*" } |
        ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
    Start-Sleep -Seconds 2
}

Write-Host ""
Write-Host "Claude descriptions (optional, recommended):" -ForegroundColor Cyan
Write-Host "  With an Anthropic API key, Claude writes a short description of every slide, so you can"
Write-Host "  find picture-only slides by describing them. Slide images are sent to Anthropic for this."
Write-Host "  Typical one-time cost: about `$3 per 1,000 distinct slides; new slides later cost cents."
Write-Host "  Without a key, search still works on slide text, text inside pictures and image similarity."
Write-Host ""
Write-Host "  1. Open console.anthropic.com > API Keys, create a key and click its Copy button."
Write-Host "  2. Come back here and press Enter.   (Or type S and Enter to skip for now.)"
$code = 1
for ($try = 1; $try -le 3; $try++) {
    $ans = Read-Host "  Press Enter once the key is copied"
    if ($ans -match '^\s*[sS]') { $env:SLIDEFINDER_NEWKEY = "" } else { $env:SLIDEFINDER_NEWKEY = (Get-Clipboard -Raw) }
    Push-Location $AppDir
    & $vpy -m slidefinder.config --set-key
    $code = $LASTEXITCODE
    Pop-Location
    Remove-Item Env:\SLIDEFINDER_NEWKEY -ErrorAction SilentlyContinue
    if ($code -eq 0) { break }
    Write-Host "  Copy the key again and retry." -ForegroundColor Yellow
}
if ($ans -notmatch '^\s*[sS]') { Set-Clipboard -Value " " }
if ($code -ne 0) { Write-Host "  Key not saved; you can run 'SlideFinder - Set API key' from the Start menu later." -ForegroundColor Yellow }

if (-not $FromSetup) {
    Write-Host ""
    Write-Host "Restarting SlideFinder..." -ForegroundColor Green
    & (Join-Path $Here "restart.ps1")
}
