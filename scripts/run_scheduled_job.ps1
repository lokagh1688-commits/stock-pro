<#
.SYNOPSIS
    Windows Task Scheduler 專用背景執行包裝腳本（附每日日誌與 30 天自動清理）
#>
param(
    [Parameter(Mandatory = $true)]
    [ValidateSet("sectors", "institutional", "warrants", "whales")]
    [string]$JobType
)

$ErrorActionPreference = "Continue"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$RootDir   = Split-Path -Parent $ScriptDir
$LogDir    = Join-Path $RootDir "logs"
if (-not (Test-Path $LogDir)) { New-Item -ItemType Directory -Path $LogDir -Force | Out-Null }

# Prune logs older than 30 days
Get-ChildItem $LogDir -Filter "*.log" -ErrorAction SilentlyContinue |
    Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-30) } |
    Remove-Item -Force -ErrorAction SilentlyContinue

$stamp   = (Get-Date).ToString("yyyy-MM-dd")
$logFile = Join-Path $LogDir "${JobType}_${stamp}.log"

$targetScript = switch ($JobType) {
    "sectors"       { Join-Path $ScriptDir "run_pipeline.ps1" }
    "institutional" { Join-Path $ScriptDir "update_institutional.ps1" }
    "warrants"      { Join-Path $ScriptDir "update_warrants.ps1" }
    "whales"        { Join-Path $ScriptDir "update_whales.ps1" }
}

$header = "=== [$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] Windows Task Scheduler Start: $JobType ==="
[System.IO.File]::AppendAllText($logFile, "$header`r`n", [System.Text.Encoding]::UTF8)

try {
    $output = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $targetScript 2>&1 | Out-String
    $exitCode = $LASTEXITCODE
    [System.IO.File]::AppendAllText($logFile, $output + "`r`n", [System.Text.Encoding]::UTF8)
    $footer = "=== [$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] Finished: $JobType (ExitCode=$exitCode) ==="
    [System.IO.File]::AppendAllText($logFile, "$footer`r`n`r`n", [System.Text.Encoding]::UTF8)
    exit $exitCode
} catch {
    $errMsg = "=== [$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] ERROR: $($_.Exception.Message) ==="
    [System.IO.File]::AppendAllText($logFile, "$errMsg`r`n`r`n", [System.Text.Encoding]::UTF8)
    exit 1
}
