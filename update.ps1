# Downloads the newest SlideFinder release from GitHub and installs it. Your index, settings and key are kept.
$ErrorActionPreference = "Stop"
$Repo   = "__REPO__"
$Root   = Join-Path $env:LOCALAPPDATA "SlideFinder"
$AppDir = Join-Path $Root "app"
$Tools  = Join-Path $Root "tools"
$vpy    = Join-Path $Root "venv\Scripts\python.exe"
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

Write-Host "Checking for the latest SlideFinder release..."
$rel = Invoke-RestMethod "https://api.github.com/repos/$Repo/releases/latest" -Headers @{ "User-Agent" = "SlideFinder" }
$asset = $rel.assets | Where-Object { $_.name -like "*.zip" } | Select-Object -First 1
if (-not $asset) { throw "The latest release has no zip file." }
$cur = (& $vpy -c "import sys; sys.path.insert(0, r'$AppDir'); import slidefinder; print(slidefinder.__version__)").Trim()
Write-Host "Installed: $cur   Latest: $($rel.tag_name)"

$tmp = Join-Path $env:TEMP ("sf_update_" + [guid]::NewGuid())
New-Item -ItemType Directory -Path $tmp | Out-Null
$zip = Join-Path $tmp $asset.name
Invoke-WebRequest $asset.browser_download_url -OutFile $zip -UseBasicParsing
Expand-Archive $zip -DestinationPath $tmp
$src = (Get-ChildItem $tmp -Recurse -Filter "setup.ps1" | Select-Object -First 1).DirectoryName

Get-CimInstance Win32_Process -Filter "Name='pythonw.exe' OR Name='python.exe'" -ErrorAction SilentlyContinue |
    Where-Object { $_.ExecutablePath -like "$Root*" } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
Start-Sleep -Seconds 2

Remove-Item -Recurse -Force (Join-Path $AppDir "slidefinder") -ErrorAction SilentlyContinue
Copy-Item -Recurse -Force (Join-Path $src "slidefinder") $AppDir
Copy-Item -Force (Join-Path $src "requirements.txt") $AppDir
New-Item -ItemType Directory -Force -Path $Tools | Out-Null
Get-ChildItem $src -File | Where-Object { $_.Extension -in ".ps1", ".bat", ".md" -or $_.Name -eq "LICENSE" } |
    ForEach-Object { Copy-Item -Force $_.FullName $Tools }

Write-Host "Updating components..."
& $vpy -m pip install -r (Join-Path $AppDir "requirements.txt") --quiet --disable-pip-version-check
Remove-Item -Recurse -Force $tmp -ErrorAction SilentlyContinue

& (Join-Path $Tools "restart.ps1")
Write-Host "Updated to $($rel.tag_name)." -ForegroundColor Green
