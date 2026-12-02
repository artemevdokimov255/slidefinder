# SlideFinder setup: run via setup.bat (no admin rights needed). Safe to re-run; keeps your index.
$ErrorActionPreference = "Stop"
$Src    = Split-Path -Parent $MyInvocation.MyCommand.Path
$Root   = Join-Path $env:LOCALAPPDATA "SlideFinder"
$AppDir = Join-Path $Root "app"
$Tools  = Join-Path $Root "tools"
$Venv   = Join-Path $Root "venv"

function Step($msg) { Write-Host ""; Write-Host "== $msg" -ForegroundColor Cyan }

function Find-Python {
    try {
        $p = & py -3.12 -c "import sys; print(sys.executable)" 2>$null
        if ($LASTEXITCODE -eq 0 -and $p) { return $p.Trim() }
    } catch {}
    $c = Join-Path $env:LOCALAPPDATA "Programs\Python\Python312\python.exe"
    if (Test-Path $c) { return $c }
    return $null
}

Write-Host "SlideFinder setup" -ForegroundColor Green
Write-Host "Finds slides in your PowerPoint files by description. Everything is stored on this PC."

Step "1/7  Python 3.12"
$py = Find-Python
if (-not $py) {
    Write-Host "Installing Python 3.12 for your user account (one time)..."
    winget install -e --id Python.Python.3.12 --scope user --silent --accept-package-agreements --accept-source-agreements
    $py = Find-Python
    if (-not $py) { throw "Python 3.12 could not be installed automatically. Install it from python.org, then run setup again." }
}
Write-Host "Using $py"

Step "2/7  Copying SlideFinder to $Root"
Get-CimInstance Win32_Process -Filter "Name='pythonw.exe' OR Name='python.exe'" -ErrorAction SilentlyContinue |
    Where-Object { $_.ExecutablePath -like "$Root*" } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
New-Item -ItemType Directory -Force -Path $AppDir, $Tools | Out-Null
if (Test-Path (Join-Path $AppDir "slidefinder")) { Remove-Item -Recurse -Force (Join-Path $AppDir "slidefinder") }
Copy-Item -Recurse -Force (Join-Path $Src "slidefinder") $AppDir
Copy-Item -Force (Join-Path $Src "requirements.txt") $AppDir
Get-ChildItem $Src -File | Where-Object { $_.Extension -in ".ps1", ".bat", ".md" -or $_.Name -eq "LICENSE" } |
    ForEach-Object { Copy-Item -Force $_.FullName $Tools }

Step "3/7  Installing components (a few minutes the first time)"
if (-not (Test-Path (Join-Path $Venv "Scripts\python.exe"))) { & $py -m venv $Venv }
$vpy  = Join-Path $Venv "Scripts\python.exe"
$vpyw = Join-Path $Venv "Scripts\pythonw.exe"
& $vpy -m pip install --upgrade pip --quiet --disable-pip-version-check
& $vpy -m pip install -r (Join-Path $AppDir "requirements.txt") --quiet --disable-pip-version-check
if ($LASTEXITCODE -ne 0) { throw "Installing Python packages failed (see messages above)." }

Step "4/7  Which folders should be searched?"
Push-Location $AppDir
$cfgExists = Test-Path (Join-Path $Root "config.json")
$current = @()
if ($cfgExists) { $current = @((& $vpy -c "from slidefinder import config; print('\n'.join(config.load()['folders']))") -split "`r?`n" | Where-Object { $_ }) }
if (-not $current) { $current = @((& $vpy -m slidefinder.config --default-folders) -split "`r?`n" | Where-Object { $_ }) }
Write-Host "SlideFinder will look for PowerPoint files (in all subfolders) here:"
$current | ForEach-Object { Write-Host "   $_" }
$ans = Read-Host "Press Enter to accept, or type C to choose folders yourself"
if ($ans -match '^\s*[cC]') {
    Add-Type -AssemblyName System.Windows.Forms
    $picked = @()
    while ($true) {
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = "Pick a folder to search (Cancel when you're done adding folders)"
        $dlg.ShowNewFolderButton = $false
        if ($dlg.ShowDialog() -ne "OK") { break }
        $picked += $dlg.SelectedPath
        Write-Host "   + $($dlg.SelectedPath)"
    }
    if ($picked.Count -gt 0) { $current = $picked }
}
& $vpy -m slidefinder.config --folders ($current -join ";")
Write-Host "(You can change folders any time under Settings in the app.)"

Write-Host ""
$ctx = Read-Host "Optional: in a few words, what are your slides mostly about? (e.g. 'drug discovery', 'marketing'; Enter to skip)"
if ($ctx) { & $vpy -m slidefinder.config --context "$ctx" }
Pop-Location

Step "5/7  Claude API key"
& (Join-Path $Tools "set-key.ps1") -FromSetup

Step "6/7  Shortcuts"
$ws = New-Object -ComObject WScript.Shell
$programs = [Environment]::GetFolderPath("Programs")
Remove-Item -Force -ErrorAction SilentlyContinue (Join-Path $programs "SlideFinder.lnk")   # older versions
$menu = Join-Path $programs "SlideFinder"
New-Item -ItemType Directory -Force -Path $menu | Out-Null
function New-Shortcut($path, $target, $arguments, $icon, $desc) {
    $l = $ws.CreateShortcut($path)
    $l.TargetPath = $target
    if ($arguments) { $l.Arguments = $arguments }
    $l.WorkingDirectory = $AppDir
    $l.IconLocation = $icon
    $l.Description = $desc
    $l.Save()
}
$searchIcon = "$env:SystemRoot\System32\shell32.dll,22"
New-Shortcut (Join-Path ([Environment]::GetFolderPath("Desktop")) "SlideFinder.lnk") $vpyw "-m slidefinder.launcher" $searchIcon "Search your PowerPoint slides by description"
New-Shortcut (Join-Path $menu "SlideFinder.lnk") $vpyw "-m slidefinder.launcher" $searchIcon "Search your PowerPoint slides by description"
New-Shortcut (Join-Path $menu "SlideFinder - Update.lnk") (Join-Path $Tools "update.bat") "" "$env:SystemRoot\System32\shell32.dll,238" "Install the newest version"
New-Shortcut (Join-Path $menu "SlideFinder - Set API key.lnk") (Join-Path $Tools "set-key.bat") "" "$env:SystemRoot\System32\shell32.dll,47" "Add or replace your Claude API key"
New-Shortcut (Join-Path $menu "SlideFinder - Restart.lnk") (Join-Path $Tools "restart.bat") "" "$env:SystemRoot\System32\shell32.dll,238" "Restart indexing and the app"
New-Shortcut (Join-Path $menu "SlideFinder - Uninstall.lnk") (Join-Path $Tools "uninstall.bat") "" "$env:SystemRoot\System32\shell32.dll,31" "Remove SlideFinder"

Step "7/7  Nightly update (2 AM, or at next log-on if the PC was off)"
$action   = New-ScheduledTaskAction -Execute $vpyw -Argument "-m slidefinder.indexer" -WorkingDirectory $AppDir
$trigger  = New-ScheduledTaskTrigger -Daily -At 2:00AM
$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
            -ExecutionTimeLimit (New-TimeSpan -Hours 12) -MultipleInstances IgnoreNew
Register-ScheduledTask -TaskName "SlideFinder nightly update" -Action $action -Trigger $trigger -Settings $settings `
    -Description "Indexes new and changed PowerPoint decks for SlideFinder" -Force | Out-Null

Write-Host ""
Write-Host "Starting the first index in the background and opening SlideFinder..." -ForegroundColor Green
Start-Process -FilePath $vpyw -ArgumentList "-m slidefinder.indexer" -WorkingDirectory $AppDir
Start-Sleep -Seconds 2
Start-Process -FilePath $vpyw -ArgumentList "-m slidefinder.launcher" -WorkingDirectory $AppDir
Write-Host ""
Write-Host "Done. The status line in SlideFinder shows progress; results appear as decks are processed." -ForegroundColor Green
Write-Host "Tip: avoid closing PowerPoint during the first index (it recovers if you do, but it's slower)."
