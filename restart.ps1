# Stops SlideFinder's background processes, then restarts indexing and the app window.
$Root   = Join-Path $env:LOCALAPPDATA "SlideFinder"
$AppDir = Join-Path $Root "app"
$vpyw   = Join-Path $Root "venv\Scripts\pythonw.exe"
Get-CimInstance Win32_Process -Filter "Name='pythonw.exe' OR Name='python.exe'" -ErrorAction SilentlyContinue |
    Where-Object { $_.ExecutablePath -like "$Root*" } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
Start-Sleep -Seconds 2
Start-Process -FilePath $vpyw -ArgumentList "-m slidefinder.indexer" -WorkingDirectory $AppDir
Start-Sleep -Seconds 2
Start-Process -FilePath $vpyw -ArgumentList "-m slidefinder.launcher" -WorkingDirectory $AppDir
Write-Host "SlideFinder restarted; indexing continues in the background."
