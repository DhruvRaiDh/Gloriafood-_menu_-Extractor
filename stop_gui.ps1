$ErrorActionPreference = "SilentlyContinue"
$pattern = "foodbooking_" + "gui.py"
$processes = Get-CimInstance Win32_Process | Where-Object {
    $_.Name -match '^python' -and $_.CommandLine -like "*$pattern*"
}
foreach ($process in $processes) {
    Stop-Process -Id $process.ProcessId -Force
}
if (Test-Path -LiteralPath ".\foodbooking_gui.pid") {
    Remove-Item -LiteralPath ".\foodbooking_gui.pid" -Force
}
Write-Host "Stopped FoodBooking GUI server processes:" $processes.Count
