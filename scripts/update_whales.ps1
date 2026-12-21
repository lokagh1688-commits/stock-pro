<#
.SYNOPSIS
    台股每週集保大戶（>1000張 / >400張）增減前 10 名自動化資料管線（每週六 10:00）
.DESCRIPTION
    1. 下載並歸檔集保結算所（TDCC）官方每週 OpenData（id=1-5）至 data/tdcc_history/tdcc_<YYYYMMDD>.csv
    2. 抓取全市場最新一週大戶持股週增減資料（千張大戶 >1000張 與 400張大戶），計算單週增加前 10 名與減少前 10 名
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

function Get-HttpText([string]$url, [int]$timeoutMs = 60000) {
    for ($i = 1; $i -le 3; $i++) {
        try {
            $req = [System.Net.HttpWebRequest]::Create($url)
            $req.Timeout = $timeoutMs
            $req.ReadWriteTimeout = $timeoutMs
            $req.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"
            $resp = $req.GetResponse()
            $sr = New-Object System.IO.StreamReader($resp.GetResponseStream(), [System.Text.Encoding]::UTF8)
            $txt = $sr.ReadToEnd()
            $sr.Close(); $resp.Close()
            return $txt
        } catch {
            if ($i -eq 3) { throw }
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
    # showMode=2 (>1000張), showMode=1 (>400張); growthrate=-101 returns BOTH increases and decreases
    $url = "https://norway.twsthr.info/StockHoldersContinue.aspx?Show=$showMode&continue=1&weeks=1&growthrate=-101&beforeweek=0&price=5000&valuerank=1-3000&display=0"
    $html = Get-HttpText $url 60000

    $weekLabel = ""
    $dm = [regex]::Match($html, "202\d\s*</[^>]+>\s*(\d{4})\s+(\d{4})|差異.*?(\d{4})\s+(\d{4})")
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

        # Extract stock id & name from link or text
        $rawRow = $tr.Groups[1].Value
        $sm = [regex]::Match($rawRow, "STOCK=(\d{4})['""][^>]*>([^<]+)<", [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        if (-not $sm.Success) { continue }
        $sid = $sm.Groups[1].Value
        $fullStockText = ($sm.Groups[2].Value -replace "&nbsp;", " ").Trim()
        $sname = ($fullStockText -replace "^\d{4}\s*", "").Trim()
        if ([string]::IsNullOrWhiteSpace($sname)) { continue }

        # Parse cleaned cell tokens
        $cells = @()
        foreach ($td in $tds) {
            $v = ($td.Groups[1].Value -replace "<[^>]+>", " " -replace "&nbsp;", " " -replace "\s+", " ").Trim()
            $cells += $v
        }
        # Find the cell containing the stock ID to anchor column positions reliably
        $anchor = -1
        for ($i = 0; $i -lt $cells.Count; $i++) {
            if ($cells[$i] -match "\b$sid\b") { $anchor = $i; break }
        }
        if ($anchor -lt 0 -or ($anchor + 5) -ge $cells.Count) { continue }

        $cat = $cells[$anchor + 1]
        # Next cell is 差異 (latest diff or sum diff), followed by weekly cells like "0.34 64.84" or separate cells
        # Let's extract the numbers cleanly from cells[$anchor+2 .. end]
        $numTokens = @()
        for ($i = $anchor + 2; $i -lt $cells.Count; $i++) {
            foreach ($tok in ($cells[$i] -split "\s+")) {
                $d = Parse-Double $tok
                if ($d -ne $null) { $numTokens += $d }
            }
        }
        # Expected pattern in display=0:
        # [0]=差異(pp), [1]=最新週增減(pp), [2]=最新週持股%, [3]=前週增減(pp), [4]=前週持股%, ... , [-2]=市值(億), [-1]=收盤價
        if ($numTokens.Count -lt 8) { continue }
        $diff1w   = [math]::Round($numTokens[1], 2)
        $curPct   = [math]::Round($numTokens[2], 2)
        $prevPct  = [math]::Round($numTokens[4], 2)
        # Verify consistency (curPct - prevPct should closely match diff1w)
        $calcDiff = [math]::Round($curPct - $prevPct, 2)
        if ([math]::Abs($calcDiff - $diff1w) -gt 0.15) {
            $diff1w = $calcDiff
        }
        # Market cap & close are the last 2 numeric tokens (before optional blank change cell)
        $mcapBn = [math]::Round($numTokens[$numTokens.Count - 2], 1)
        $closeP = [math]::Round($numTokens[$numTokens.Count - 1], 2)

        # Filter obvious outliers (e.g. brand-new IPO with prevPct == 0)
        if ($prevPct -le 0 -or $curPct -le 0) { continue }

        $items += [ordered]@{
            id          = $sid
            name        = $sname
            category    = $cat
            cur_pct     = $curPct
            prev_pct    = $prevPct
            diff_pp     = $diff1w
            mcap_bn     = $mcapBn
            close       = $closeP
        }
    }

    $topInc = @($items | Where-Object { $_.diff_pp -gt 0 } | Sort-Object { $_.diff_pp } -Descending | Select-Object -First 10)
    $topDec = @($items | Where-Object { $_.diff_pp -lt 0 } | Sort-Object { $_.diff_pp } | Select-Object -First 10)
    for ($i = 0; $i -lt $topInc.Count; $i++) { $topInc[$i]["rank"] = $i + 1 }
    for ($i = 0; $i -lt $topDec.Count; $i++) { $topDec[$i]["rank"] = $i + 1 }

    return [ordered]@{
        week_label    = $weekLabel
        total_scanned = $items.Count
        all_items     = $items
        top_increase  = $topInc
        top_decrease  = $topDec
    }
}

$now = Get-Date
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host " 台股每週集保大戶增減前 10 名管線啟動 - $($now.ToString('yyyy-MM-dd HH:mm:ss'))" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan

# 1. Download & archive official TDCC OpenData (id=1-5) with cloud-friendly OpenAPI + graceful fallback
Write-Host "[1/4] 下載集保結算所（TDCC）官方最新週股權分散表..." -ForegroundColor Yellow
$tdccRaw = $null
$tdccLines = @()
$tdccDate = $now.ToString("yyyyMMdd")
$tdccSource = "TDCC OpenData"

# Prepare CCL watchlist map early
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

# Attempt A: TDCC OpenAPI JSON (cloud-friendly endpoint)
try {
    Write-Host "  嘗試 TDCC OpenAPI (openapi.tdcc.com.tw)..." -ForegroundColor Gray
    $jsonTxt = (Get-HttpText "https://openapi.tdcc.com.tw/v1/opendata/1-5" 45000).TrimStart([char]0xFEFF)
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
        $tdccRaw = Get-HttpText "https://smart.tdcc.com.tw/opendata/getOD.ashx?id=1-5" 35000
        $tdccLines = $tdccRaw -split "`r?`n"
        if ($tdccLines.Count -gt 2) {
            $firstParts = $tdccLines[1].Split(",")
            if ($firstParts[0] -match "^\d{8}$") { $tdccDate = $firstParts[0] }
        }
        $tdccSource = "TDCC Legacy CSV"
    } catch {
        Write-Warning "  TDCC 傳統端點無法連線（常見於海外雲端 IP）：$($_.Exception.Message)"
    }
}

# Attempt C: Fall back to latest archived tdcc_*.csv for base shareholder counts (will overlay fresh norway.twsthr.info % below)
if (-not $tdccRaw) {
    $latestLocal = Get-ChildItem $HistDir -Filter "tdcc_*.csv" -ErrorAction SilentlyContinue | Sort-Object Name -Descending | Select-Object -First 1
    if ($latestLocal) {
        Write-Warning "  改用最新已歸檔集保基準檔 ($($latestLocal.Name)) 搭配下方 norway.twsthr.info 即時最新週持股比率補齊！"
        $tdccRaw = [System.IO.File]::ReadAllText($latestLocal.FullName, [System.Text.Encoding]::UTF8)
        $tdccLines = $tdccRaw -split "`r?`n"
        if ($latestLocal.BaseName -match "(\d{8})") { $tdccDate = $Matches[1] }
        $tdccSource = "Archive + Norway Live"
    }
} else {
    $histFile = Join-Path $HistDir "tdcc_$tdccDate.csv"
    Write-Utf8File $histFile $tdccRaw $true
    Write-Host "  官方 TDCC 基準日: $tdccDate（來源: $tdccSource，共 $($tdccLines.Count) 列），已歸檔至 $histFile" -ForegroundColor Green
}
$tdccDateFmt = "$($tdccDate.Substring(0,4))-$($tdccDate.Substring(4,2))-$($tdccDate.Substring(6,2))"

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

# 2. Fetch full-market >1000 lots (千張大戶) & >400 lots weekly top 10 increase/decrease
Write-Host "[2/4] 計算全市場『千張大戶 (>1000張)』單週增減前 10 名..." -ForegroundColor Yellow
$whales1000 = Parse-NorwayWhales 2
Write-Host "  掃描 $($whales1000.total_scanned) 檔｜增持 #1: $($whales1000.top_increase[0].id) $($whales1000.top_increase[0].name) (+$($whales1000.top_increase[0].diff_pp)pp)｜減持 #1: $($whales1000.top_decrease[0].id) $($whales1000.top_decrease[0].name) ($($whales1000.top_decrease[0].diff_pp)pp)" -ForegroundColor Cyan

Write-Host "[3/4] 計算全市場『400張以上大戶』單週增減前 10 名..." -ForegroundColor Yellow
$whales400 = Parse-NorwayWhales 1
Write-Host "  掃描 $($whales400.total_scanned) 檔｜增持 #1: $($whales400.top_increase[0].id) $($whales400.top_increase[0].name) (+$($whales400.top_increase[0].diff_pp)pp)｜減持 #1: $($whales400.top_decrease[0].id) $($whales400.top_decrease[0].name) ($($whales400.top_decrease[0].diff_pp)pp)" -ForegroundColor Cyan

# If live TDCC was unreachable from cloud IP, overlay fresh >1000 & >400 % from Norway onto CCL watchlist
if ($tdccSource -eq "Archive + Norway Live") {
    $map1000 = @{}; foreach ($it in $whales1000.all_items) { $map1000[$it.id] = $it.cur_pct }
    $map400  = @{}; foreach ($it in $whales400.all_items)  { $map400[$it.id]  = $it.cur_pct }
    foreach ($wid in $watchIds) {
        if ($map1000.ContainsKey($wid)) { $tdccWatch[$wid].gt1000_pct = [double]$map1000[$wid] }
        if ($map400.ContainsKey($wid))  { $tdccWatch[$wid].gt400_pct  = [double]$map400[$wid] }
    }
    if ($whales1000.week_label -match "^(\d{2})(\d{2})\s+vs") {
        $tdccDateFmt = "$($now.Year)-$($Matches[1])-$($Matches[2])"
    }
}

# Remove all_items before serializing to keep JSON lean
$whales1000.Remove("all_items")
$whales400.Remove("all_items")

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

$payload = [ordered]@{
    meta = [ordered]@{
        generated_at = $now.ToString("yyyy-MM-dd HH:mm:ss")
        tdcc_date    = $tdccDateFmt
        week_compare = $whales1000.week_label
        source_note  = "集保結算所（TDCC）每週股權分散表官方資料，統計全市場千張大戶（>1,000張）與 400 張以上大戶持股比率單週增減前 10 名"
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
