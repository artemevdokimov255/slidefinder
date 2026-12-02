# Removes SlideFinder, its shortcuts, nightly task, stored API key and index. PowerPoint files are not touched.
$Root = Join-Path $env:LOCALAPPDATA "SlideFinder"
$me = $MyInvocation.MyCommand.Path
if ($me -like "$Root*") {
    # don't delete ourselves while running: continue from a temporary copy
    $copy = Join-Path $env:TEMP "slidefinder-uninstall.ps1"
    Copy-Item -Force $me $copy
    & powershell -NoProfile -ExecutionPolicy Bypass -File $copy
    exit
}
Write-Host "This removes SlideFinder, its shortcuts, its nightly task, its stored API key and its index."
Write-Host "Your PowerPoint files are not touched."
$ok = Read-Host "Type YES to continue"
if ($ok -ne "YES") { Write-Host "Cancelled."; exit }

$vpy = Join-Path $Root "venv\Scripts\python.exe"
Unregister-ScheduledTask -TaskName "SlideFinder nightly update" -Confirm:$false -ErrorAction SilentlyContinue
if (Test-Path $vpy) { & $vpy -c "import keyring; keyring.delete_password('SlideFinder','anthropic')" 2>$null }
Get-CimInstance Win32_Process -Filter "Name='pythonw.exe' OR Name='python.exe'" -ErrorAction SilentlyContinue |
    Where-Object { $_.ExecutablePath -like "$Root*" } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
Start-Sleep -Seconds 2
$programs = [Environment]::GetFolderPath("Programs")
Remove-Item -Force -ErrorAction SilentlyContinue (Join-Path ([Environment]::GetFolderPath("Desktop")) "SlideFinder.lnk"), (Join-Path $programs "SlideFinder.lnk")
Remove-Item -Recurse -Force -ErrorAction SilentlyContinue (Join-Path $programs "SlideFinder")
Remove-Item -Recurse -Force -ErrorAction SilentlyContinue $Root
Write-Host "SlideFinder removed."
