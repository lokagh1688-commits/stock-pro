<#
.SYNOPSIS
    台股每日權證買賣前 10 名（含連三日／連五日買賣）與券商分點自動化資料管線（每日 18:30）
.DESCRIPTION
    1. 抓取證交所（TWSE MI_INDEX + T86）與櫃買中心（TPEx 收盤行情 + 三大法人）最近 7 個交易日全市場普通股之「自營商避險（權證造市避險）」資料
       （歷史交易日自動快取於 data/warrant_history/warrant_YYYYMMDD.json，避免重複抓取）
    2. 計算當日全市場權證避險淨買超／淨賣超金額與張數（取買超 Top 10 與賣超 Top 10），以及連續 3 日（以上）與連續 5 日（以上）權證避險買超／賣超 Top 10
    3. 針對當日買超／賣超前 10 名（共 20 檔焦點股）自動抓取當日券商分點進出明細（前 3 大買超分點與前 3 大賣超分點）
    4. 輸出 data/warrants_data.json、data/warrants_data.js（供儀表板載入）與 data/warrants_top10_latest.csv
#>

$ErrorActionPreference = "Stop"
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$RootDir   = Split-Path -Parent $ScriptDir
$DataDir   = Join-Path $RootDir "data"
$HistDir   = Join-Path $DataDir "warrant_history"
if (-not (Test-Path $DataDir)) { New-Item -ItemType Directory -Path $DataDir -Force | Out-Null }
if (-not (Test-Path $HistDir)) { New-Item -ItemType Directory -Path $HistDir -Force | Out-Null }

function Write-Utf8File([string]$path, [string]$content, [bool]$withBom = $false) {
    $enc = New-Object System.Text.UTF8Encoding($withBom)
    [System.IO.File]::WriteAllText($path, $content, $enc)
}

function Get-HttpText([string]$url, [string]$encName = "utf-8", [int]$timeoutMs = 10000) {
    for ($i = 1; $i -le 3; $i++) {
        try {
            $req = [System.Net.HttpWebRequest]::Create($url)
            $req.Timeout = $timeoutMs
            $req.ReadWriteTimeout = $timeoutMs
            $req.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"
            $resp = $req.GetResponse()
            $sr = New-Object System.IO.StreamReader($resp.GetResponseStream(), [System.Text.Encoding]::GetEncoding($encName))
            $txt = $sr.ReadToEnd()
            $sr.Close(); $resp.Close()
            return $txt
        } catch {
            if ($i -eq 3) { throw }
            Start-Sleep -Milliseconds (500 * $i)
        }
    }
}

function Parse-Num([string]$s) {
    if ([string]::IsNullOrWhiteSpace($s)) { return $null }
    $clean = $s.Replace(",", "").Replace("+", "").Trim()
    if ($clean -eq "--" -or $clean -eq "N/A" -or $clean -eq "---" -or $clean -eq "") { return $null }
    $out = 0.0
    if ([double]::TryParse($clean, [ref]$out)) { return $out }
    return $null
}

function Get-BrokerBranches([string]$stockId) {
    $buyList = @()
    $sellList = @()
    $branchDate = $null
    try {
        Start-Sleep -Milliseconds 180
        $html = Get-HttpText "https://fubon-ebrokerdj.fbs.com.tw/z/zc/zco/zco_$stockId.djhtm" "big5" 8000
        $dm = [regex]::Match($html, "(\d{4}/\d{2}/\d{2})")
        if ($dm.Success) { $branchDate = $dm.Groups[1].Value.Replace("/", "-") }

        $idx = $html.IndexOf("買超券商")
        if ($idx -ge 0) {
            $sub = $html.Substring($idx)
            $trMatches = [regex]::Matches($sub, "<TR[^>]*>(.*?)</TR>", [System.Text.RegularExpressions.RegexOptions]::Singleline -bor [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
            foreach ($tr in $trMatches) {
                $tds = [regex]::Matches($tr.Groups[1].Value, "<TD[^>]*>(.*?)</TD>", [System.Text.RegularExpressions.RegexOptions]::Singleline -bor [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
                if ($tds.Count -ge 10) {
                    $bName = ($tds[0].Groups[1].Value -replace "<[^>]+>", "").Trim()
                    $bNet  = Parse-Num (($tds[3].Groups[1].Value -replace "<[^>]+>", "").Trim())
                    $bPct  = ($tds[4].Groups[1].Value -replace "<[^>]+>", "").Trim()

                    $sName = ($tds[5].Groups[1].Value -replace "<[^>]+>", "").Trim()
                    $sNet  = Parse-Num (($tds[8].Groups[1].Value -replace "<[^>]+>", "").Trim())
                    $sPct  = ($tds[9].Groups[1].Value -replace "<[^>]+>", "").Trim()

                    if ($bName -and $bName -notmatch "買超券商|合計|平均" -and $bNet -ne $null -and $buyList.Count -lt 3) {
                        $buyList += [ordered]@{ broker = $bName; net_lots = [int]$bNet; pct = $bPct }
                    }
                    if ($sName -and $sName -notmatch "賣超券商|合計|平均" -and $sNet -ne $null -and $sellList.Count -lt 3) {
                        $sellList += [ordered]@{ broker = $sName; net_lots = [int](-1 * [math]::Abs($sNet)); pct = $sPct }
                    }
                    if ($buyList.Count -ge 3 -and $sellList.Count -ge 3) { break }
                }
            }
        }
    } catch {
        Write-Warning "  [分點抓取略過] ${stockId}: $($_.Exception.Message)"
    }
    return [ordered]@{
        date        = $branchDate
        top_buyers  = $buyList
        top_sellers = $sellList
    }
}

function Get-WarrantDayData([datetime]$dt, [bool]$forceRefresh = $false) {
    $ymd     = $dt.ToString("yyyyMMdd")
    $ymds    = $dt.ToString("yyyy/MM/dd")
    $ymdDash = $dt.ToString("yyyy-MM-dd")
    $cachePath = Join-Path $HistDir "warrant_$ymd.json"

    if (-not $forceRefresh -and (Test-Path $cachePath)) {
        $cached = ([System.IO.File]::ReadAllText($cachePath, [System.Text.Encoding]::UTF8)) | ConvertFrom-Json
        if ($cached -and $cached.rows -and $cached.rows.Count -gt 200) {
            return $cached
        }
    }

    Start-Sleep -Milliseconds 300
    $rows = @{}
    $twseValid = $false

    # 1. TWSE T86 (自營商避險)
    try {
        $t86 = (Get-HttpText "https://www.twse.com.tw/rwd/zh/fund/T86?response=json&date=$ymd&selectType=ALLBUT0999" "utf-8" 12000) | ConvertFrom-Json
        if ($t86.stat -eq "OK" -and $t86.data -and $t86.data.Count -gt 100) {
            $twseValid = $true
            foreach ($r in $t86.data) {
                $code = ([string]$r[0]).Trim()
                if ($code -notmatch '^[1-9]\d{3}$') { continue }
                $buySh  = Parse-Num ([string]$r[15])
                $sellSh = Parse-Num ([string]$r[16])
                $netSh  = Parse-Num ([string]$r[17])
                if ($null -eq $netSh -or $netSh -eq 0) { continue }
                if ($null -eq $buySh)  { $buySh  = 0.0 }
                if ($null -eq $sellSh) { $sellSh = 0.0 }
                $rows[$code] = [ordered]@{
                    id      = $code
                    name    = ([string]$r[1]).Trim()
                    market  = "TWSE"
                    buy_sh  = [double]$buySh
                    sell_sh = [double]$sellSh
                    net_sh  = [double]$netSh
                }
            }
        }
    } catch {
        Write-Warning "  [TWSE T86 $ymd]: $($_.Exception.Message)"
    }

    if (-not $twseValid -or $rows.Count -lt 100) { return $null }

    # 2. TPEx dailyTrade (自營商避險)
    try {
        Start-Sleep -Milliseconds 250
        $tp = (Get-HttpText "https://www.tpex.org.tw/www/zh-tw/insti/dailyTrade?type=Daily&sect=EW&date=$ymds&response=json" "utf-8" 12000) | ConvertFrom-Json
        if ($tp.tables -and $tp.tables.Count -gt 0 -and $tp.tables[0].data) {
            foreach ($r in $tp.tables[0].data) {
                $code = ([string]$r[0]).Trim()
                if ($code -notmatch '^[1-9]\d{3}$') { continue }
                # Columns [17]=避險買進, [18]=避險賣出, [19]=避險買賣超
                $buySh  = Parse-Num ([string]$r[17])
                $sellSh = Parse-Num ([string]$r[18])
                $netSh  = Parse-Num ([string]$r[19])
                if ($null -eq $netSh -or $netSh -eq 0) { continue }
                if ($null -eq $buySh)  { $buySh  = 0.0 }
                if ($null -eq $sellSh) { $sellSh = 0.0 }
                $rows[$code] = [ordered]@{
                    id      = $code
                    name    = ([string]$r[1]).Trim()
                    market  = "TPEx"
                    buy_sh  = [double]$buySh
                    sell_sh = [double]$sellSh
                    net_sh  = [double]$netSh
                }
            }
        }
    } catch {
        Write-Warning "  [TPEx $ymds]: $($_.Exception.Message)"
    }

    $dayObj = [ordered]@{
        date = $ymdDash
        ymd  = $ymd
        rows = @($rows.Values)
    }
    Write-Utf8File $cachePath ($dayObj | ConvertTo-Json -Depth 4 -Compress) $false
    return $dayObj
}

$now = Get-Date
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host " 台股每日權證買賣前 10 名（含連三／連五日）與券商分點管線啟動 - $($now.ToString('yyyy-MM-dd HH:mm:ss'))" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan

# 1. Fetch same-day TWSE & TPEx closing prices
$priceMap = @{}
$tradeDate = $now.ToString("yyyy-MM-dd")

Write-Host "[1/5] 抓取證交所與櫃買中心當日收盤價..." -ForegroundColor Yellow
$mi = (Get-HttpText "https://www.twse.com.tw/rwd/zh/afterTrading/MI_INDEX?response=json&type=ALLBUT0999" "utf-8" 12000) | ConvertFrom-Json
if ($mi.stat -eq "OK") {
    if ($mi.date -and $mi.date.Length -eq 8) {
        $tradeDate = "$($mi.date.Substring(0,4))-$($mi.date.Substring(4,2))-$($mi.date.Substring(6,2))"
    }
    $tQuote = $mi.tables | Where-Object { $_.title -match "每日收盤行情" } | Select-Object -First 1
    if ($tQuote -and $tQuote.data) {
        foreach ($row in $tQuote.data) {
            $code = ([string]$row[0]).Trim()
            if ($code -notmatch '^[1-9]\d{3}$') { continue }
            $cl = Parse-Num ([string]$row[8])
            $diff = Parse-Num ([string]$row[10])
            $signStr = [string]$row[9]
            if ($null -eq $cl -or $cl -le 0) { continue }
            $sDiff = 0.0
            if ($diff -ne $null) {
                if ($signStr -match "-") { $sDiff = -1.0 * $diff }
                elseif ($signStr -match "\+") { $sDiff = $diff }
            }
            $prev = $cl - $sDiff
            $pct = if ($prev -gt 0) { [math]::Round(($sDiff / $prev) * 100.0, 2) } else { 0.0 }
            $priceMap[$code] = @{ name = ([string]$row[1]).Trim(); market = "TWSE"; close = $cl; chg_pct = $pct }
        }
    }
}

$tpQuotes = (Get-HttpText "https://www.tpex.org.tw/openapi/v1/tpex_mainboard_quotes" "utf-8" 12000) | ConvertFrom-Json
foreach ($row in $tpQuotes) {
    $code = ([string]$row.SecuritiesCompanyCode).Trim()
    if ($code -notmatch '^[1-9]\d{3}$') { continue }
    $cl = Parse-Num ([string]$row.Close)
    $chg = Parse-Num ([string]$row.Change)
    if ($null -eq $cl -or $cl -le 0) { continue }
    if ($null -eq $chg) { $chg = 0.0 }
    $prev = $cl - $chg
    $pct = if ($prev -gt 0) { [math]::Round(($chg / $prev) * 100.0, 2) } else { 0.0 }
    $priceMap[$code] = @{ name = ([string]$row.CompanyName).Trim(); market = "TPEx"; close = $cl; chg_pct = $pct }
}

# 2. Collect latest 7 trading days of warrant hedging flows (TWSE + TPEx, cached)
Write-Host "[2/5] 蒐集最近 7 個交易日上市櫃權證避險買賣超（歷史日自動快取）..." -ForegroundColor Yellow
$days = @()
$tradeDt = [datetime]::ParseExact($tradeDate, "yyyy-MM-dd", $null)
$cursor = $tradeDt
$checked = 0
while ($days.Count -lt 7 -and $checked -lt 21) {
    $checked++
    if ($cursor.DayOfWeek -ne [DayOfWeek]::Saturday -and $cursor.DayOfWeek -ne [DayOfWeek]::Sunday) {
        $isLatest = ($cursor.Date -eq $tradeDt.Date)
        $dObj = Get-WarrantDayData $cursor $isLatest
        if ($dObj) {
            $days += $dObj
            Write-Host "  已取得交易日 $($dObj.date)（權證避險異動 $($dObj.rows.Count) 檔）" -ForegroundColor Green
        }
    }
    $cursor = $cursor.AddDays(-1)
}

if ($days.Count -lt 1) {
    throw "無法取得最新交易日之權證避險資料。"
}

# Clean up old cache files beyond 15 days
Get-ChildItem $HistDir -Filter "warrant_*.json" -ErrorAction SilentlyContinue |
    Sort-Object Name -Descending | Select-Object -Skip 15 |
    Remove-Item -Force -ErrorAction SilentlyContinue

$tradeDate = $days[0].date

# 3. Build daily matrix & compute streaks (3-day & 5-day)
Write-Host "[3/5] 計算當日買賣超與連三日／連五日權證避險買賣排行..." -ForegroundColor Yellow
$dayMaps = @()
for ($i = 0; $i -lt $days.Count; $i++) {
    $m = @{}
    foreach ($r in $days[$i].rows) { $m[$r.id] = $r }
    $dayMaps += $m
}

$warrantRows = @()
$streakRecords = @()

foreach ($r0 in $days[0].rows) {
    $code = $r0.id
    if (-not $priceMap.ContainsKey($code)) { continue }
    $p = $priceMap[$code]
    $cl = [double]$p.close
    $buySh  = [double]$r0.buy_sh
    $sellSh = [double]$r0.sell_sh
    $netSh  = [double]$r0.net_sh
    if ($netSh -eq 0) { continue }

    # Build time-series arrays [D0, D-1, ..., D-(k-1)]
    $netShArr   = @()
    $netLotsArr = @()
    for ($i = 0; $i -lt $days.Count; $i++) {
        if ($dayMaps[$i].ContainsKey($code)) {
            $sh = [double]$dayMaps[$i][$code].net_sh
            $netShArr   += $sh
            $netLotsArr += [math]::Round($sh / 1000.0, 1)
        } else {
            $netShArr   += 0.0
            $netLotsArr += 0.0
        }
    }

    # Consecutive streak (positive = buy streak, negative = sell streak)
    $streak = 0
    if ($netShArr[0] -gt 0) {
        for ($i = 0; $i -lt $netShArr.Count; $i++) { if ($netShArr[$i] -gt 0) { $streak++ } else { break } }
    } elseif ($netShArr[0] -lt 0) {
        for ($i = 0; $i -lt $netShArr.Count; $i++) { if ($netShArr[$i] -lt 0) { $streak-- } else { break } }
    }

    $netAmtWan  = [math]::Round(($netSh * $cl) / 10000.0, 1)
    $buyAmtWan  = [math]::Round(($buySh * $cl) / 10000.0, 1)
    $sellAmtWan = [math]::Round(($sellSh * $cl) / 10000.0, 1)
    $netAmtYi   = [math]::Round($netAmtWan / 10000.0, 3)

    $warrantRows += [ordered]@{
        id           = $code
        name         = $p.name
        market       = $r0.market
        close        = $cl
        chg_pct      = $p.chg_pct
        buy_lots     = [math]::Round($buySh / 1000.0, 1)
        sell_lots    = [math]::Round($sellSh / 1000.0, 1)
        net_lots     = [math]::Round($netSh / 1000.0, 1)
        buy_amt_wan  = $buyAmtWan
        sell_amt_wan = $sellAmtWan
        net_amt_wan  = $netAmtWan
        net_amt_yi   = $netAmtYi
        streak       = $streak
    }

    # 3-day & 5-day cumulative stats
    $sum3Lots = 0.0; $sum3Wan = 0.0; $sum3Yi = 0.0; $detail3 = @()
    if ($days.Count -ge 3) {
        $sum3Sh   = $netShArr[0] + $netShArr[1] + $netShArr[2]
        $sum3Lots = [math]::Round($sum3Sh / 1000.0, 1)
        $sum3Wan  = [math]::Round(($sum3Sh * $cl) / 10000.0, 1)
        $sum3Yi   = [math]::Round($sum3Wan / 10000.0, 3)
        $detail3  = @($netLotsArr[2], $netLotsArr[1], $netLotsArr[0])
    }

    $sum5Lots = 0.0; $sum5Wan = 0.0; $sum5Yi = 0.0; $detail5 = @()
    if ($days.Count -ge 5) {
        $sum5Sh   = $netShArr[0] + $netShArr[1] + $netShArr[2] + $netShArr[3] + $netShArr[4]
        $sum5Lots = [math]::Round($sum5Sh / 1000.0, 1)
        $sum5Wan  = [math]::Round(($sum5Sh * $cl) / 10000.0, 1)
        $sum5Yi   = [math]::Round($sum5Wan / 10000.0, 3)
        $detail5  = @($netLotsArr[4], $netLotsArr[3], $netLotsArr[2], $netLotsArr[1], $netLotsArr[0])
    }

    if ([math]::Abs($streak) -ge 3) {
        $streakRecords += [PSCustomObject]@{
            id         = $code
            name       = $p.name
            market     = $r0.market
            close      = $cl
            chg_pct    = $p.chg_pct
            streak     = $streak
            today_lots = [math]::Round($netSh / 1000.0, 1)
            today_wan  = $netAmtWan
            today_yi   = $netAmtYi
            sum3d_lots = $sum3Lots
            sum3d_wan  = $sum3Wan
            sum3d_yi   = $sum3Yi
            detail_3d  = $detail3
            sum5d_lots = $sum5Lots
            sum5d_wan  = $sum5Wan
            sum5d_yi   = $sum5Yi
            detail_5d  = $detail5
        }
    }
}

function Format-StreakTop10($list) {
    $out = @()
    $rk = 0
    foreach ($x in $list) {
        $rk++
        $out += [ordered]@{
            rank       = $rk
            id         = $x.id
            name       = $x.name
            market     = $x.market
            close      = $x.close
            chg_pct    = $x.chg_pct
            streak     = $x.streak
            today_lots = $x.today_lots
            today_wan  = $x.today_wan
            today_yi   = $x.today_yi
            sum3d_lots = $x.sum3d_lots
            sum3d_wan  = $x.sum3d_wan
            sum3d_yi   = $x.sum3d_yi
            detail_3d  = @($x.detail_3d)
            sum5d_lots = $x.sum5d_lots
            sum5d_wan  = $x.sum5d_wan
            sum5d_yi   = $x.sum5d_yi
            detail_5d  = @($x.detail_5d)
        }
    }
    return $out
}

$s3BuyAll  = @($streakRecords | Where-Object { $_.streak -ge 3 })
$s3SellAll = @($streakRecords | Where-Object { $_.streak -le -3 })
$s5BuyAll  = @($streakRecords | Where-Object { $_.streak -ge 5 })
$s5SellAll = @($streakRecords | Where-Object { $_.streak -le -5 })

$streak3Buy  = @(Format-StreakTop10 (@($s3BuyAll  | Sort-Object sum3d_wan -Descending | Select-Object -First 10)))
$streak3Sell = @(Format-StreakTop10 (@($s3SellAll | Sort-Object sum3d_wan             | Select-Object -First 10)))
$streak5Buy  = @(Format-StreakTop10 (@($s5BuyAll  | Sort-Object sum5d_wan -Descending | Select-Object -First 10)))
$streak5Sell = @(Format-StreakTop10 (@($s5SellAll | Sort-Object sum5d_wan             | Select-Object -First 10)))

$topBuy  = @($warrantRows | Where-Object { $_.net_amt_wan -gt 0 } | Sort-Object { $_.net_amt_wan } -Descending | Select-Object -First 10)
$topSell = @($warrantRows | Where-Object { $_.net_amt_wan -lt 0 } | Sort-Object { $_.net_amt_wan } | Select-Object -First 10)

Write-Host "[4/5] 抓取買超前 10 名與賣超前 10 名之券商分點進出明細（共 $($topBuy.Count + $topSell.Count) 檔）..." -ForegroundColor Yellow
$rIdx = 0
foreach ($item in $topBuy) {
    $rIdx++
    $item["rank"] = $rIdx
    $item["side"] = "買超"
    Write-Host "  [買超 #$rIdx] $($item.id) $($item.name) (+$($item.net_amt_yi)億) -> 抓分點..." -ForegroundColor Red
    $item["brokers"] = Get-BrokerBranches $item.id
}
$rIdx = 0
foreach ($item in $topSell) {
    $rIdx++
    $item["rank"] = $rIdx
    $item["side"] = "賣超"
    Write-Host "  [賣超 #$rIdx] $($item.id) $($item.name) ($($item.net_amt_yi)億) -> 抓分點..." -ForegroundColor Green
    $item["brokers"] = Get-BrokerBranches $item.id
}

# Total market summary
$totBuyYi  = [math]::Round((($warrantRows | Where-Object { $_.net_amt_wan -gt 0 } | ForEach-Object { $_.net_amt_wan } | Measure-Object -Sum).Sum) / 10000.0, 2)
$totSellYi = [math]::Round((($warrantRows | Where-Object { $_.net_amt_wan -lt 0 } | ForEach-Object { $_.net_amt_wan } | Measure-Object -Sum).Sum) / 10000.0, 2)
$netMktYi  = [math]::Round($totBuyYi + $totSellYi, 2)

$dates3d = if ($days.Count -ge 3) { @($days[2].date, $days[1].date, $days[0].date) } else { @() }
$dates5d = if ($days.Count -ge 5) { @($days[4].date, $days[3].date, $days[2].date, $days[1].date, $days[0].date) } else { @() }

$payload = [ordered]@{
    meta = [ordered]@{
        generated_at       = $now.ToString("yyyy-MM-dd HH:mm:ss")
        trade_date         = $tradeDate
        dates_3d           = $dates3d
        dates_5d           = $dates5d
        max_streak_days    = $days.Count
        source_note        = "證交所 T86 與櫃買中心三大法人『自營商避險（權證造市避險）』× 當日收盤價估算淨買賣超金額，搭配連三日／連五日統計與當日主力券商分點進出"
        total_scanned      = $warrantRows.Count
        market_buy_yi      = $totBuyYi
        market_sell_yi     = $totSellYi
        market_net_yi      = $netMktYi
        streak3_buy_count  = $s3BuyAll.Count
        streak3_sell_count = $s3SellAll.Count
        streak5_buy_count  = $s5BuyAll.Count
        streak5_sell_count = $s5SellAll.Count
    }
    top_buy      = @($topBuy)
    top_sell     = @($topSell)
    streak3_buy  = @($streak3Buy)
    streak3_sell = @($streak3Sell)
    streak5_buy  = @($streak5Buy)
    streak5_sell = @($streak5Sell)
}

Write-Host "[5/5] 輸出 JSON / JS / CSV..." -ForegroundColor Yellow
$jsonStr = $payload | ConvertTo-Json -Depth 7
Write-Utf8File (Join-Path $DataDir "warrants_data.json") $jsonStr $false
Write-Utf8File (Join-Path $DataDir "warrants_data.js") ("window.WARRANTS_DATA = " + $jsonStr + ";`n") $false

$csvLines = @("方向,排名,交易日,代號,名稱,市場,收盤價,漲跌%,權證避險淨額(萬元),權證避險淨額(億元),淨買賣張數,前3大買超券商分點,前3大賣超券商分點")
foreach ($row in ($topBuy + $topSell)) {
    $bTxt = ($row.brokers.top_buyers | ForEach-Object { "$($_.broker)(+$($_.net_lots)張/$($_.pct))" }) -join " | "
    $sTxt = ($row.brokers.top_sellers | ForEach-Object { "$($_.broker)($($_.net_lots)張/$($_.pct))" }) -join " | "
    $csvLines += ('"{0}",{1},{2},{3},"{4}",{5},{6},{7},{8},{9},{10},"{11}","{12}"' -f `
        $row.side, $row.rank, $tradeDate, $row.id, $row.name, $row.market, $row.close, $row.chg_pct, `
        $row.net_amt_wan, $row.net_amt_yi, $row.net_lots, $bTxt, $sTxt)
}
Write-Utf8File (Join-Path $DataDir "warrants_top10_latest.csv") ($csvLines -join "`r`n") $true

Write-Host "完成！全市場權證避險淨買超: +$totBuyYi 億 / 淨賣超: $totSellYi 億 (合計 $netMktYi 億)" -ForegroundColor Cyan
Write-Host "連續買賣統計：連三買 $($s3BuyAll.Count) 檔 / 連三賣 $($s3SellAll.Count) 檔 ｜ 連五買 $($s5BuyAll.Count) 檔 / 連五賣 $($s5SellAll.Count) 檔" -ForegroundColor Cyan
