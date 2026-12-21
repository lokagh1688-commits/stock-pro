<#
.SYNOPSIS
    台股每週集保大戶（>1000張 / >400張）增減前 10 名自動化資料管線（每週六 10:00）
.DESCRIPTION
    1. 下載並歸檔集保結算所（TDCC）官方每週 OpenData（id=1-5）至 data/tdcc_history/tdcc_<YYYYMMDD>.csv
       （優先使用雲端友善的 openapi.tdcc.com.tw，失敗時自動降級至 smart.tdcc.com.tw）
    2. 計算全市場最新一週大戶持股週增減排行（千張大戶 >1000張 與 400張大戶）：
       - 優先嘗試 norway.twsthr.info（含官方分類）
       - 若雲端環境被 403 阻擋，自動改以「官方 TDCC 本週 vs 上週歷史 CSV 直接比對」＋ TWSE/TPEx 即時收盤價與市值計算（100% 官方原始數據）
    3. 同步解析 CCL 追蹤池（config/ccl_universe.json）12 檔個股最新官方集保大戶持股比率、總股東人數與千張人數
    4. 輸出 data/whales_data.json、data/whales_data.js（供儀表板載入）與 data/whales_top10_latest.csv
#>

$ErrorActionPreference = "Stop"
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$RootDir   = Split-Path -Parent $ScriptDir
$DataDir   = Join-Path $RootDir "data"
$HistDir   = Join-Path $DataDir "tdcc_history"
if (-not (Test-Path $DataDir)) { New-Item -ItemType Directory -Path $DataDir -Force | Out-Null }
if (-not (Test-Path $HistDir)) { New-Item -ItemType Directory -Path $HistDir -Force | Out-Null }

function Write-Utf8File([string]$path, [string]$content, [bool]$withBom = $false) {
    $enc = New-Object System.Text.UTF8Encoding($withBom)
    [System.IO.File]::WriteAllText($path, $content, $enc)
}

function Get-HttpText([string]$url, [int]$timeoutMs = 60000, [int]$maxRetries = 3) {
    for ($i = 1; $i -le $maxRetries; $i++) {
        try {
            $req = [System.Net.HttpWebRequest]::Create($url)
            $req.Timeout = $timeoutMs
            $req.ReadWriteTimeout = $timeoutMs
            $req.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
            $resp = $req.GetResponse()
            $sr = New-Object System.IO.StreamReader($resp.GetResponseStream(), [System.Text.Encoding]::UTF8)
            $txt = $sr.ReadToEnd()
            $sr.Close(); $resp.Close()
            return $txt
        } catch {
            if ($i -eq $maxRetries) { throw }
            Start-Sleep -Milliseconds (700 * $i)
        }
    }
}

function Parse-Double([string]$s) {
    if ([string]::IsNullOrWhiteSpace($s)) { return $null }
    $c = $s.Replace(",", "").Replace("&nbsp;", "").Replace("+", "").Trim()
    $out = 0.0
    if ([double]::TryParse($c, [ref]$out)) { return $out }
    return $null
}

function Parse-NorwayWhales([int]$showMode) {
    $url = "https://norway.twsthr.info/StockHoldersContinue.aspx?Show=$showMode&continue=1&weeks=1&growthrate=-101&beforeweek=0&price=5000&valuerank=1-3000&display=0"
    $html = Get-HttpText $url 20000 1

    $weekLabel = ""
    $weekDates = @()
    $hdrMatch = [regex]::Match($html, "<tr[^>]*>.*?編號.*?股票.*?</tr>", [System.Text.RegularExpressions.RegexOptions]::Singleline -bor [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
    if ($hdrMatch.Success) {
        $ht = ($hdrMatch.Value -replace "<[^>]+>", " " -replace "\s+", " ").Trim()
        $ms = [regex]::Matches($ht, "\b(0\d{3}|1[0-2]\d{2})\b")
        foreach ($m in $ms) { $weekDates += $m.Value }
    }
    if ($weekDates.Count -ge 2) {
        $weekLabel = "$($weekDates[0]) vs $($weekDates[1])"
    }

    $items = @()
    $trMatches = [regex]::Matches($html, "<tr[^>]*>(.*?)</tr>", [System.Text.RegularExpressions.RegexOptions]::Singleline -bor [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
    foreach ($tr in $trMatches) {
        $tds = [regex]::Matches($tr.Groups[1].Value, "<td[^>]*>(.*?)</td>", [System.Text.RegularExpressions.RegexOptions]::Singleline -bor [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        if ($tds.Count -lt 10) { continue }

        $rawRow = $tr.Groups[1].Value
        $sm = [regex]::Match($rawRow, "STOCK=(\d{4})['""][^>]*>([^<]+)<", [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        if (-not $sm.Success) { continue }
        $sid = $sm.Groups[1].Value
        $fullStockText = ($sm.Groups[2].Value -replace "&nbsp;", " ").Trim()
        $sname = ($fullStockText -replace "^\d{4}\s*", "").Trim()
        if ([string]::IsNullOrWhiteSpace($sname)) { continue }

        $cells = @()
        foreach ($td in $tds) {
            $v = ($td.Groups[1].Value -replace "<[^>]+>", " " -replace "&nbsp;", " " -replace "\s+", " ").Trim()
            $cells += $v
        }
        $anchor = -1
        for ($i = 0; $i -lt $cells.Count; $i++) {
            if ($cells[$i] -match "\b$sid\b") { $anchor = $i; break }
        }
        if ($anchor -lt 0 -or ($anchor + 5) -ge $cells.Count) { continue }

        $cat = $cells[$anchor + 1]
        $numTokens = @()
        for ($i = $anchor + 2; $i -lt $cells.Count; $i++) {
            foreach ($tok in ($cells[$i] -split "\s+")) {
                $d = Parse-Double $tok
                if ($d -ne $null) { $numTokens += $d }
            }
        }
        if ($numTokens.Count -lt 8) { continue }
        $diff1w   = [math]::Round($numTokens[1], 2)
        $curPct   = [math]::Round($numTokens[2], 2)
        $prevPct  = [math]::Round($numTokens[4], 2)
        $calcDiff = [math]::Round($curPct - $prevPct, 2)
        if ([math]::Abs($calcDiff - $diff1w) -gt 0.15) {
            $diff1w = $calcDiff
        }
        $mcapBn = [math]::Round($numTokens[$numTokens.Count - 2], 1)
        $closeP = [math]::Round($numTokens[$numTokens.Count - 1], 2)
        if ($prevPct -le 0 -or $curPct -le 0) { continue }

        $items += [ordered]@{
            id       = $sid
            name     = $sname
            category = $cat
            cur_pct  = $curPct
            prev_pct = $prevPct
            diff_pp  = $diff1w
            mcap_bn  = $mcapBn
            close    = $closeP
        }
    }

    $topInc = @($items | Where-Object { $_.diff_pp -gt 0 } | Sort-Object { $_.diff_pp } -Descending | Select-Object -First 10)
    $topDec = @($items | Where-Object { $_.diff_pp -lt 0 } | Sort-Object { $_.diff_pp } | Select-Object -First 10)
    for ($i = 0; $i -lt $topInc.Count; $i++) { $topInc[$i]["rank"] = $i + 1 }
    for ($i = 0; $i -lt $topDec.Count; $i++) { $topDec[$i]["rank"] = $i + 1 }

    return [ordered]@{
        week_label    = $weekLabel
        total_scanned = $items.Count
        top_increase  = $topInc
        top_decrease  = $topDec
    }
}

function Parse-TdccCsvToMap([string[]]$lines) {
    $map = @{}
    for ($i = 1; $i -lt $lines.Count; $i++) {
        $ln = $lines[$i]
        if ([string]::IsNullOrWhiteSpace($ln)) { continue }
        $p = $ln.Split(",")
        if ($p.Count -lt 6) { continue }
        $code = $p[1].Trim()
        # Standard 4-digit common stocks (exclude 00xx ETFs and warrants)
        if ($code -notmatch "^[1-9]\d{3}$") { continue }
        $lvl = 0
        if (-not [int]::TryParse($p[2].Trim(), [ref]$lvl)) { continue }
        $shares = 0L
        [long]::TryParse($p[4].Trim(), [ref]$shares) | Out-Null
        $pct = 0.0
        [double]::TryParse($p[5].Trim(), [ref]$pct) | Out-Null

        if (-not $map.ContainsKey($code)) {
            $map[$code] = @{ gt1000 = 0.0; gt400 = 0.0; total_shares = 0L }
        }
        if ($lvl -eq 17) {
            $map[$code].total_shares = $shares
        } elseif ($lvl -ge 12 -and $lvl -le 15) {
            $map[$code].gt400 += $pct
            if ($lvl -eq 15) {
                $map[$code].gt1000 += $pct
            }
        }
    }
    return $map
}

function Get-MarketQuoteMeta() {
    $meta = @{}
    # Load optional industry names from FinMind TaiwanStockInfo (free, cloud-friendly)
    $indMap = @{}
    try {
        $infoResp = (Get-HttpText "https://api.finmindtrade.com/api/v4/data?dataset=TaiwanStockInfo&start_date=2020-01-01" 25000 2) | ConvertFrom-Json
        foreach ($row in $infoResp.data) {
            if ($row.stock_id -match "^[1-9]\d{3}$" -and -not $indMap.ContainsKey($row.stock_id)) {
                $indMap[$row.stock_id] = [string]$row.industry_category
            }
        }
    } catch {
        Write-Warning "  無法取得 FinMind 產業別對照表，改以市場別標註：$($_.Exception.Message)"
    }

    # TWSE MI_INDEX
    try {
        $mi = (Get-HttpText "https://www.twse.com.tw/rwd/zh/afterTrading/MI_INDEX?response=json&type=ALLBUT0999" 25000 2) | ConvertFrom-Json
        if ($mi.tables) {
            $tbl = $mi.tables | Where-Object { $_.title -like "*每日收盤行情*" -and $_.data -and $_.data.Count -gt 500 } | Select-Object -First 1
            if ($tbl) {
                foreach ($row in $tbl.data) {
                    $sid = [string]$row[0]
                    if ($sid -notmatch "^[1-9]\d{3}$") { continue }
                    $sname = ([string]$row[1]).Trim()
                    $close = Parse-Double ([string]$row[8])
                    $cat = if ($indMap.ContainsKey($sid) -and $indMap[$sid]) { $indMap[$sid] } else { "上市" }
                    $meta[$sid] = @{ name = $sname; close = $(if ($close) { $close } else { 0.0 }); category = $cat }
                }
            }
        }
    } catch {
        Write-Warning "  TWSE MI_INDEX 查詢略過：$($_.Exception.Message)"
    }

    # TPEx OpenAPI quotes
    try {
        $tp = (Get-HttpText "https://www.tpex.org.tw/openapi/v1/tpex_mainboard_quotes" 25000 2) | ConvertFrom-Json
        foreach ($row in $tp) {
            $sid = [string]$row.SecuritiesCompanyCode
            if ($sid -notmatch "^[1-9]\d{3}$") { continue }
            $sname = ([string]$row.CompanyName).Trim()
            $close = Parse-Double ([string]$row.Close)
            $cat = if ($indMap.ContainsKey($sid) -and $indMap[$sid]) { $indMap[$sid] } else { "上櫃" }
            $meta[$sid] = @{ name = $sname; close = $(if ($close) { $close } else { 0.0 }); category = $cat }
        }
    } catch {
        Write-Warning "  TPEx quotes 查詢略過：$($_.Exception.Message)"
    }

    return $meta
}

function Build-OfficialTdccWhales([string]$curDate, [string[]]$curLines, [string]$histDir) {
    $histFiles = @(Get-ChildItem $histDir -Filter "tdcc_*.csv" -ErrorAction SilentlyContinue | Sort-Object Name -Descending)
    $prevFile = $histFiles | Where-Object { $_.BaseName -ne "tdcc_$curDate" } | Select-Object -First 1
    if (-not $prevFile) {
        throw "data/tdcc_history 中找不到上週 TDCC 歷史檔，無法進行週增減比對。"
    }
    $prevDate = if ($prevFile.BaseName -match "(\d{8})") { $Matches[1] } else { "PREV" }
    $prevLines = ([System.IO.File]::ReadAllText($prevFile.FullName, [System.Text.Encoding]::UTF8)) -split "`r?`n"

    Write-Host "  使用官方 TDCC 歷史比對：$curDate vs $prevDate..." -ForegroundColor Cyan
    $curMap  = Parse-TdccCsvToMap $curLines
    $prevMap = Parse-TdccCsvToMap $prevLines
    $mktMeta = Get-MarketQuoteMeta

    $weekLabel = "$($curDate.Substring(4,4)) vs $($prevDate.Substring(4,4))"
    $items1000 = @()
    $items400  = @()

    foreach ($sid in $curMap.Keys) {
        if (-not $prevMap.ContainsKey($sid)) { continue }
        # Only rank active listed/OTC stocks present in market quote table
        if ($mktMeta.Count -gt 0 -and -not $mktMeta.ContainsKey($sid)) { continue }

        $c = $curMap[$sid]
        $p = $prevMap[$sid]
        $info = if ($mktMeta.ContainsKey($sid)) { $mktMeta[$sid] } else { @{ name = $sid; close = 0.0; category = "台股" } }
        $closeP = [math]::Round([double]$info.close, 2)
        $mcapBn = if ($closeP -gt 0 -and $c.total_shares -gt 0) { [math]::Round(($c.total_shares * $closeP) / 1e8, 1) } else { 0.0 }

        # >1000 lots
        $cur1000  = [math]::Round([double]$c.gt1000, 2)
        $prev1000 = [math]::Round([double]$p.gt1000, 2)
        if ($cur1000 -gt 0 -and $prev1000 -gt 0) {
            $diff1000 = [math]::Round($cur1000 - $prev1000, 2)
            $items1000 += [ordered]@{
                id       = $sid
                name     = $info.name
                category = $info.category
                cur_pct  = $cur1000
                prev_pct = $prev1000
                diff_pp  = $diff1000
                mcap_bn  = $mcapBn
                close    = $closeP
            }
        }

        # >400 lots
        $cur400  = [math]::Round([double]$c.gt400, 2)
        $prev400 = [math]::Round([double]$p.gt400, 2)
        if ($cur400 -gt 0 -and $prev400 -gt 0) {
            $diff400 = [math]::Round($cur400 - $prev400, 2)
            $items400 += [ordered]@{
                id       = $sid
                name     = $info.name
                category = $info.category
                cur_pct  = $cur400
                prev_pct = $prev400
                diff_pp  = $diff400
                mcap_bn  = $mcapBn
                close    = $closeP
            }
        }
    }

    $topInc1000 = @($items1000 | Where-Object { $_.diff_pp -gt 0 } | Sort-Object { $_.diff_pp } -Descending | Select-Object -First 10)
    $topDec1000 = @($items1000 | Where-Object { $_.diff_pp -lt 0 } | Sort-Object { $_.diff_pp } | Select-Object -First 10)
    for ($i = 0; $i -lt $topInc1000.Count; $i++) { $topInc1000[$i]["rank"] = $i + 1 }
    for ($i = 0; $i -lt $topDec1000.Count; $i++) { $topDec1000[$i]["rank"] = $i + 1 }

    $topInc400 = @($items400 | Where-Object { $_.diff_pp -gt 0 } | Sort-Object { $_.diff_pp } -Descending | Select-Object -First 10)
    $topDec400 = @($items400 | Where-Object { $_.diff_pp -lt 0 } | Sort-Object { $_.diff_pp } | Select-Object -First 10)
    for ($i = 0; $i -lt $topInc400.Count; $i++) { $topInc400[$i]["rank"] = $i + 1 }
    for ($i = 0; $i -lt $topDec400.Count; $i++) { $topDec400[$i]["rank"] = $i + 1 }

    return @{
        whales_1000 = [ordered]@{
            week_label    = $weekLabel
            total_scanned = $items1000.Count
            top_increase  = $topInc1000
            top_decrease  = $topDec1000
        }
        whales_400 = [ordered]@{
            week_label    = $weekLabel
            total_scanned = $items400.Count
            top_increase  = $topInc400
            top_decrease  = $topDec400
        }
    }
}

$now = Get-Date
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host " 台股每週集保大戶增減前 10 名管線啟動 - $($now.ToString('yyyy-MM-dd HH:mm:ss'))" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan

# 1. Download & archive official TDCC OpenData (id=1-5)
Write-Host "[1/4] 下載集保結算所（TDCC）官方最新週股權分散表..." -ForegroundColor Yellow
$tdccRaw = $null
$tdccLines = @()
$tdccDate = $now.ToString("yyyyMMdd")
$tdccSource = "TDCC OpenData"

# Attempt A: TDCC OpenAPI JSON (cloud-friendly endpoint)
try {
    Write-Host "  嘗試 TDCC OpenAPI (openapi.tdcc.com.tw)..." -ForegroundColor Gray
    $jsonTxt = (Get-HttpText "https://openapi.tdcc.com.tw/v1/opendata/1-5" 45000 2).TrimStart([char]0xFEFF)
    $rows = $jsonTxt | ConvertFrom-Json
    if ($rows -and $rows.Count -gt 100) {
        $csvOut = New-Object System.Collections.Generic.List[string]
        $csvOut.Add("資料日期,證券代號,持股分級,人數,股數,占集保庫存數比例%")
        foreach ($r in $rows) {
            $d = $r.'資料日期'
            if (-not $d) {
                $firstProp = ($r.PSObject.Properties | Where-Object { $_.Name -like "*資料日期*" } | Select-Object -First 1)
                if ($firstProp) { $d = $firstProp.Value }
            }
            $code = [string]$r.'證券代號'
            $lvl  = [string]$r.'持股分級'
            $ppl  = [string]$r.'人數'
            $shr  = [string]$r.'股數'
            $pct  = [string]$r.'占集保庫存數比例%'
            if ($d -match "^\d{8}$") { $tdccDate = $d }
            $csvOut.Add("$d,$code,$lvl,$ppl,$shr,$pct")
        }
        $tdccLines = $csvOut.ToArray()
        $tdccRaw = $tdccLines -join "`r`n"
        $tdccSource = "TDCC OpenAPI"
    }
} catch {
    Write-Warning "  TDCC OpenAPI 無法連線：$($_.Exception.Message)"
}

# Attempt B: Legacy smart.tdcc.com.tw CSV
if (-not $tdccRaw) {
    try {
        Write-Host "  改嘗試 TDCC 傳統 OpenData (smart.tdcc.com.tw)..." -ForegroundColor Gray
        $tdccRaw = Get-HttpText "https://smart.tdcc.com.tw/opendata/getOD.ashx?id=1-5" 35000 2
        $tdccLines = $tdccRaw -split "`r?`n"
        if ($tdccLines.Count -gt 2) {
            $firstParts = $tdccLines[1].Split(",")
            if ($firstParts[0] -match "^\d{8}$") { $tdccDate = $firstParts[0] }
        }
        $tdccSource = "TDCC Legacy CSV"
    } catch {
        Write-Warning "  TDCC 傳統端點無法連線：$($_.Exception.Message)"
    }
}

if (-not $tdccRaw) {
    throw "無法從任何 TDCC 官方端點取得股權分散表。"
}

$tdccDateFmt = "$($tdccDate.Substring(0,4))-$($tdccDate.Substring(4,2))-$($tdccDate.Substring(6,2))"
$histFile = Join-Path $HistDir "tdcc_$tdccDate.csv"
Write-Utf8File $histFile $tdccRaw $true
Write-Host "  官方 TDCC 基準日: $tdccDateFmt（來源: $tdccSource，共 $($tdccLines.Count) 列），已歸檔至 $histFile" -ForegroundColor Green

# Parse CCL watchlist TDCC stats from official CSV
$cfgPath = Join-Path $RootDir "config\ccl_universe.json"
$watchIds = @()
$watchNameMap = @{}
if (Test-Path $cfgPath) {
    $cfg = ([System.IO.File]::ReadAllText($cfgPath, [System.Text.Encoding]::UTF8)) | ConvertFrom-Json
    foreach ($s in $cfg.stocks) {
        $watchIds += $s.id
        $watchNameMap[$s.id] = @{ name = $s.name; tier = $s.tier }
    }
}
$tdccWatch = @{}
foreach ($wid in $watchIds) {
    $tdccWatch[$wid] = @{ total_holders = 0; gt400_pct = 0.0; gt1000_pct = 0.0; gt1000_holders = 0; lt10_pct = 0.0 }
}
for ($i = 1; $i -lt $tdccLines.Count; $i++) {
    $ln = $tdccLines[$i]
    if ([string]::IsNullOrWhiteSpace($ln)) { continue }
    $p = $ln.Split(",")
    if ($p.Count -lt 6) { continue }
    $code = $p[1].Trim()
    if (-not $tdccWatch.ContainsKey($code)) { continue }
    $lvl = [int]$p[2]
    $holders = [int]$p[3]
    $pct = [double]$p[5]
    if ($lvl -eq 17) {
        $tdccWatch[$code].total_holders = $holders
    } elseif ($lvl -ge 1 -and $lvl -le 3) {
        $tdccWatch[$code].lt10_pct += $pct
    } elseif ($lvl -ge 12 -and $lvl -le 15) {
        $tdccWatch[$code].gt400_pct += $pct
        if ($lvl -eq 15) {
            $tdccWatch[$code].gt1000_pct += $pct
            $tdccWatch[$code].gt1000_holders += $holders
        }
    }
}
$watchlistWhales = @()
foreach ($wid in $watchIds) {
    $w = $tdccWatch[$wid]
    $watchlistWhales += [ordered]@{
        id              = $wid
        name            = $watchNameMap[$wid].name
        tier            = $watchNameMap[$wid].tier
        total_holders   = $w.total_holders
        gt400_pct       = [math]::Round($w.gt400_pct, 2)
        gt1000_pct      = [math]::Round($w.gt1000_pct, 2)
        gt1000_holders  = $w.gt1000_holders
        retail_lt10_pct = [math]::Round($w.lt10_pct, 2)
    }
}

# 2 & 3. Compute full-market >1000 lots & >400 lots weekly top 10 increase/decrease
$whales1000 = $null
$whales400  = $null
$rankSource = "norway.twsthr.info"

try {
    Write-Host "[2/4] 計算全市場『千張大戶 (>1000張)』單週增減前 10 名..." -ForegroundColor Yellow
    $whales1000 = Parse-NorwayWhales 2
    Write-Host "[3/4] 計算全市場『400張以上大戶』單週增減前 10 名..." -ForegroundColor Yellow
    $whales400 = Parse-NorwayWhales 1
    if ($whales1000.total_scanned -lt 50 -or $whales400.total_scanned -lt 50) {
        throw "norway.twsthr.info 回傳筆數不足，改用官方 TDCC 歷史檔比對。"
    }
} catch {
    Write-Warning "  norway.twsthr.info 無法使用（$($_.Exception.Message)），改以官方 TDCC 本週 vs 上週歷史檔直接計算！"
    $official = Build-OfficialTdccWhales $tdccDate $tdccLines $HistDir
    $whales1000 = $official.whales_1000
    $whales400  = $official.whales_400
    $rankSource = "TDCC 官方週歷史比對 ($tdccSource)"
}

Write-Host "  [千張大戶] 掃描 $($whales1000.total_scanned) 檔｜增持 #1: $($whales1000.top_increase[0].id) $($whales1000.top_increase[0].name) (+$($whales1000.top_increase[0].diff_pp)pp)｜減持 #1: $($whales1000.top_decrease[0].id) $($whales1000.top_decrease[0].name) ($($whales1000.top_decrease[0].diff_pp)pp)" -ForegroundColor Cyan
Write-Host "  [400張大戶] 掃描 $($whales400.total_scanned) 檔｜增持 #1: $($whales400.top_increase[0].id) $($whales400.top_increase[0].name) (+$($whales400.top_increase[0].diff_pp)pp)｜減持 #1: $($whales400.top_decrease[0].id) $($whales400.top_decrease[0].name) ($($whales400.top_decrease[0].diff_pp)pp)" -ForegroundColor Cyan

$payload = [ordered]@{
    meta = [ordered]@{
        generated_at = $now.ToString("yyyy-MM-dd HH:mm:ss")
        tdcc_date    = $tdccDateFmt
        week_compare = $whales1000.week_label
        source_note  = "集保結算所（TDCC）每週股權分散表官方資料（計算來源：$rankSource），統計全市場千張大戶（>1,000張）與 400 張以上大戶持股比率單週增減前 10 名"
    }
    whales_1000      = $whales1000
    whales_400       = $whales400
    watchlist_whales = $watchlistWhales
}

Write-Host "[4/4] 輸出 JSON / JS / CSV..." -ForegroundColor Yellow
$jsonStr = $payload | ConvertTo-Json -Depth 7
Write-Utf8File (Join-Path $DataDir "whales_data.json") $jsonStr $false
Write-Utf8File (Join-Path $DataDir "whales_data.js") ("window.WHALES_DATA = " + $jsonStr + ";`n") $false

$csvLines = @("級距,方向,排名,集保基準日,代號,名稱,產業,本週持股%,前週持股%,單週增減(pp),市值(億),收盤價")
foreach ($row in $whales1000.top_increase) {
    $csvLines += ('"千張大戶(>1000張)","大戶增加",{0},{1},{2},"{3}","{4}",{5},{6},{7},{8},{9}' -f $row.rank, $tdccDateFmt, $row.id, $row.name, $row.category, $row.cur_pct, $row.prev_pct, $row.diff_pp, $row.mcap_bn, $row.close)
}
foreach ($row in $whales1000.top_decrease) {
    $csvLines += ('"千張大戶(>1000張)","大戶減少",{0},{1},{2},"{3}","{4}",{5},{6},{7},{8},{9}' -f $row.rank, $tdccDateFmt, $row.id, $row.name, $row.category, $row.cur_pct, $row.prev_pct, $row.diff_pp, $row.mcap_bn, $row.close)
}
foreach ($row in $whales400.top_increase) {
    $csvLines += ('"400張大戶(>400張)","大戶增加",{0},{1},{2},"{3}","{4}",{5},{6},{7},{8},{9}' -f $row.rank, $tdccDateFmt, $row.id, $row.name, $row.category, $row.cur_pct, $row.prev_pct, $row.diff_pp, $row.mcap_bn, $row.close)
}
foreach ($row in $whales400.top_decrease) {
    $csvLines += ('"400張大戶(>400張)","大戶減少",{0},{1},{2},"{3}","{4}",{5},{6},{7},{8},{9}' -f $row.rank, $tdccDateFmt, $row.id, $row.name, $row.category, $row.cur_pct, $row.prev_pct, $row.diff_pp, $row.mcap_bn, $row.close)
}
Write-Utf8File (Join-Path $DataDir "whales_top10_latest.csv") ($csvLines -join "`r`n") $true

Write-Host "完成！" -ForegroundColor Green
