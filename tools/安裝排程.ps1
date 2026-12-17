# 在這台電腦建立「每 30 分鐘把 Excel 庫存送到禮品網站」的排程（只需要執行一次）
# 用法：在 PowerShell 執行  powershell -ExecutionPolicy Bypass -File .\安裝排程.ps1
# 解除：Unregister-ScheduledTask -TaskName 'FEMH-Gift-Stock-Sync' -Confirm:$false
$ErrorActionPreference = 'Stop'
$py = Join-Path (Split-Path (Get-Command python.exe -ErrorAction SilentlyContinue).Source -ErrorAction SilentlyContinue) 'pythonw.exe'
if (-not (Test-Path $py)) { $py = 'C:\Users\gooda\AppData\Local\Python\pythoncore-3.14-64\pythonw.exe' }
if (-not (Test-Path $py)) { throw "找不到 pythonw.exe：$py" }
$script = Join-Path $PSScriptRoot 'push_gifts.py'
$action = New-ScheduledTaskAction -Execute $py -Argument "`"$script`" stock" -WorkingDirectory $PSScriptRoot
$trigger = New-ScheduledTaskTrigger -Once -At (Get-Date).Date.AddHours(7) -RepetitionInterval (New-TimeSpan -Minutes 30) -RepetitionDuration (New-TimeSpan -Days 3650)
$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 5)
Register-ScheduledTask -TaskName 'FEMH-Gift-Stock-Sync' -Action $action -Trigger $trigger -Settings $settings -Description '每 30 分鐘把禮品清單 Excel 的剩餘數量送到禮品網站' -Force | Out-Null
Write-Output "已建立排程 FEMH-Gift-Stock-Sync（每 30 分鐘一次）。結果記錄在 $PSScriptRoot\sync.log"
