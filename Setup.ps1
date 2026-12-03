# Rebuilds the Robot Report automation from scratch.
#
# Run this after a laptop reset / reimage / new machine, or any time the
# 7 AM refresh has stopped happening. Safe to run repeatedly - it just
# re-registers the scheduled task and re-checks dependencies.
#
# Right-click "Setup.bat" -> Run, or from PowerShell:  .\Setup.ps1

$ErrorActionPreference = "Stop"
$folder = Split-Path -Parent $MyInvocation.MyCommand.Path
$script = Join-Path $folder "update_robot_report.py"
$taskName = "Robot Report Update"

Write-Host "=== Robot Report setup ===" -ForegroundColor Cyan
Write-Host "Folder: $folder"

# --- 1. the script itself -------------------------------------------------
if (-not (Test-Path $script)) {
    Write-Host "MISSING: update_robot_report.py is not in this folder." -ForegroundColor Red
    Write-Host "Restore it from a backup before running setup."
    exit 1
}
$config = Join-Path $folder "config.json"
if (-not (Test-Path $config)) {
    $example = Join-Path $folder "config.example.json"
    if (Test-Path $example) {
        Copy-Item $example $config
        Write-Host "Created config.json from config.example.json." -ForegroundColor Yellow
        Write-Host "Edit config.json with your sender names and shared-drive path,"
        Write-Host "then run this setup again."
    } else {
        Write-Host "MISSING: config.json (and no config.example.json to start from)." -ForegroundColor Red
    }
    exit 1
}
Write-Host "[1/5] Script and config.json found." -ForegroundColor Green

# --- 2. Python ------------------------------------------------------------
$python = (Get-Command python -ErrorAction SilentlyContinue).Source
if (-not $python) {
    Write-Host "[2/5] Python NOT installed." -ForegroundColor Red
    Write-Host "      Install it from the Microsoft Store (search 'Python 3')"
    Write-Host "      or https://python.org, then run this setup again."
    exit 1
}
# resolve the real interpreter path - the WindowsApps alias does not work
# as a scheduled-task action
$python = & python -c "import sys; print(sys.executable)"
Write-Host "[2/5] Python: $python" -ForegroundColor Green

# --- 3. dependencies ------------------------------------------------------
$missing = @()
foreach ($mod in @("openpyxl", "win32com.client")) {
    & python -c "import $mod" 2>$null
    if ($LASTEXITCODE -ne 0) { $missing += $mod }
}
if ($missing.Count -gt 0) {
    Write-Host "[3/5] Installing missing packages..." -ForegroundColor Yellow
    $pkgs = $missing | ForEach-Object { if ($_ -eq "win32com.client") { "pywin32" } else { $_ } }
    & python -m pip install --user @pkgs
} else {
    Write-Host "[3/5] Dependencies present (openpyxl, pywin32)." -ForegroundColor Green
}

# --- 4. scheduled task ----------------------------------------------------
$action = New-ScheduledTaskAction -Execute $python `
    -Argument "`"$script`" --auto" -WorkingDirectory $folder

$daily = New-ScheduledTaskTrigger -Daily -At 7:00AM
# New-ScheduledTaskTrigger stamps the current UTC offset onto the start
# time, which pins the task to a fixed UTC instant - so after a daylight
# saving change it fires an hour early (7:00 AM EDT becomes 6:00 AM EST,
# ahead of the 6:01 AM C-shift email). Strip the offset so Task Scheduler
# treats it as floating local time and follows DST.
$daily.StartBoundary = (Get-Date -Hour 7 -Minute 0 -Second 0).ToString("yyyy-MM-ddTHH:mm:ss")

# fires ~2 min after the laptop is unlocked, so a night spent asleep
# through the 7 AM trigger still gets caught up
$class = Get-CimClass -ClassName MSFT_TaskSessionStateChangeTrigger `
    -Namespace Root/Microsoft/Windows/TaskScheduler
$unlock = New-CimInstance -CimClass $class -ClientOnly
$unlock.StateChange = 8          # session unlock
$unlock.UserId = "$env:USERDOMAIN\$env:USERNAME"
$unlock.Delay = "PT2M"
$unlock.Enabled = $true

$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -WakeToRun `
    -ExecutionTimeLimit (New-TimeSpan -Minutes 15)
$settings.DisallowStartIfOnBatteries = $false
$settings.StopIfGoingOnBatteries = $false

if (Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue) {
    Unregister-ScheduledTask -TaskName $taskName -Confirm:$false
}
Register-ScheduledTask -TaskName $taskName -Action $action `
    -Trigger @($daily, $unlock) -Settings $settings `
    -Description "Parses GB/ASRS robot emails from Outlook into Robot Data Collection.xlsx" | Out-Null
Write-Host "[4/5] Scheduled task registered (daily 7 AM + on unlock)." -ForegroundColor Green

# --- 5. first run ---------------------------------------------------------
Write-Host "[5/5] Running once now to rebuild the sheet from your inbox..." -ForegroundColor Yellow
Write-Host "      (Outlook must be signed in to the mailbox receiving the robot emails.)"
& python $script

Write-Host ""
Write-Host "Setup complete." -ForegroundColor Cyan
Write-Host "The sheet rebuilds from every robot email still in the Inbox,"
Write-Host "so anything missed while the machine was down is picked up."
