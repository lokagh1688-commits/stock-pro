<#
.SYNOPSIS
    一鍵移除全部 StockPro Windows 工作排程任務
#>
$names = @(
    "StockPro_1630_StrongSectors_CCL",
    "StockPro_1700_Foreign_Trust",
    "StockPro_1830_Warrants_Top10",
    "StockPro_Sat1000_TDCC_Whales"
)
foreach ($n in $names) {
    $t = Get-ScheduledTask -TaskName $n -ErrorAction SilentlyContinue
    if ($t) {
        Unregister-ScheduledTask -TaskName $n -Confirm:$false
        Write-Host "[已移除] $n" -ForegroundColor Yellow
    } else {
        Write-Host "[不存在] $n" -ForegroundColor DarkGray
    }
}
