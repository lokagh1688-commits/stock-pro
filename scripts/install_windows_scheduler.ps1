<#
.SYNOPSIS
    註冊三組 Windows 內建工作排程器（Task Scheduler）背景任務：
      1. StockPro_1630_StrongSectors_CCL  (週一至週五 16:30)
      2. StockPro_1830_Warrants_Top10     (週一至週五 18:30)
      3. StockPro_Sat1000_TDCC_Whales     (每週六 10:00)
#>
$ErrorActionPreference = "Stop"

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$Runner    = Join-Path $ScriptDir "run_scheduled_job.ps1"
$RootDir   = Split-Path -Parent $ScriptDir

if (-not (Test-Path $Runner)) {
    throw "找不到執行腳本：$Runner"
}

$settings = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -StartWhenAvailable `
    -ExecutionTimeLimit (New-TimeSpan -Minutes 20) `
    -MultipleInstances IgnoreNew

$jobs = @(
    @{
        Name    = "StockPro_1630_StrongSectors_CCL"
        Desc    = "每週一至週五 16:30 自動更新台股強勢族群雷達與 CCL 四維選股儀表板"
        Trigger = New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At "16:30"
        JobType = "sectors"
    },
    @{
        Name    = "StockPro_1700_Foreign_Trust"
        Desc    = "每週一至週五 17:00 自動更新外資與投信當日買賣超及連三日連買／連賣前 10 名"
        Trigger = New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At "17:00"
        JobType = "institutional"
    },
    @{
        Name    = "StockPro_1830_Warrants_Top10"
        Desc    = "每週一至週五 18:30 自動更新台股權證買賣前 10 名、金額與券商分點"
        Trigger = New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At "18:30"
        JobType = "warrants"
    },
    @{
        Name    = "StockPro_Sat1000_TDCC_Whales"
        Desc    = "每週六 10:00 自動更新集保結算所（TDCC）千張與 400 張大戶增減前 10 名"
        Trigger = New-ScheduledTaskTrigger -Weekly -DaysOfWeek Saturday -At "10:00"
        JobType = "whales"
    }
)

foreach ($j in $jobs) {
    $args = "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$Runner`" -JobType $($j.JobType)"
    $action = New-ScheduledTaskAction -Execute "powershell.exe" -Argument $args -WorkingDirectory $RootDir
    Register-ScheduledTask -TaskName $j.Name -Action $action -Trigger $j.Trigger -Settings $settings -Description $j.Desc -Force | Out-Null
    Write-Host "[已註冊] $($j.Name) -> $($j.Desc)" -ForegroundColor Green
}

Write-Host ""
Write-Host "=== 目前 Windows 工作排程狀態 ===" -ForegroundColor Cyan
Get-ScheduledTask -TaskName "StockPro_*" | ForEach-Object {
    $info = Get-ScheduledTaskInfo -TaskName $_.TaskName
    [PSCustomObject]@{
        TaskName    = $_.TaskName
        State       = $_.State
        NextRunTime = $info.NextRunTime
        LastRunTime = $info.LastRunTime
        LastResult  = $info.LastTaskResult
    }
} | Format-Table -AutoSize
