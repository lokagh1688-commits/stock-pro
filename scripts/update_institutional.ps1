<#
.SYNOPSIS
    台股每日 17:00 外資與投信當日買賣超 ＋ 連三日連買／連賣前 10 名自動化資料管線
.DESCRIPTION
    1. 自動向證交所（TWSE T86）與櫃買中心（TPEx 三大法人）蒐集最近 5 個實際交易日之全市場普通股外資／投信買賣超
       （歷史交易日自動快取於 data/inst_history/inst_YYYYMMDD.json，避免重複抓取）
    2. 搭配當日收盤價與漲跌幅，計算每檔個股估算買賣超金額（億元）
    3. 產出 8 大排行＋土洋共識精選：
       - 當日外資買超／賣超前 10 名
       - 當日投信買超／賣超前 10 名
       - 外資連三日（以上）買超／賣超前 10 名（附逐日張數與 3 日累計金額）
       - 投信連三日（以上）買超／賣超前 10 名（附逐日張數與 3 日累計金額）
       - 外資＋投信同步連三日買超交集股
    4. 輸出 data/institutional_data.json、data/institutional_data.js（供儀表板載入）與 data/institutional_top10_latest.csv
#>

$ErrorActionPreference = "Stop"
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$RootDir   = Split-Path -Parent $ScriptDir
$DataDir   = Join-Path $RootDir "data"
$HistDir   = Join-Path $DataDir "inst_history"
if (-not (Test-Path $DataDir)) { New-Item -ItemType Directory -Path $DataDir -Force | Out-Null }
if (-not (Test-Path $HistDir)) { New-Item -ItemType Directory -Path $HistDir -Force | Out-Null }

function Write-Utf8File([string]$path, [string]$content, [bool]$withBom = $false) {
    $enc = New-Object System.Text.UTF8Encoding($withBom)
    [System.IO.File]::WriteAllText($path, $content, $enc)
}

function Get-HttpText([string]$url, [int]$timeoutMs = 12000) {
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
            Start-Sleep -Milliseconds (500 * $i)
        }
    }
}

function Parse-Num([string]$s) {
    if ([string]::IsNullOrWhiteSpace($s)) { return 0.0 }
    $clean = $s.Replace(",", "").Replace("+", "").Trim()
    if ($clean -eq "--" -or $clean -eq "N/A" -or $clean -eq "---" -or $clean -eq "") { return 0.0 }
    $out = 0.0
    if ([double]::TryParse($clean, [ref]$out)) { return $out }
    return 0.0
}

function Get-InstDayData([datetime]$dt, [bool]$forceRefresh = $false) {
    $ymd  = $dt.ToString("yyyyMMdd")
    $ymds = $dt.ToString("yyyy/MM/dd")
    $ymdDash = $dt.ToString("yyyy-MM-dd")
    $cachePath = Join-Path $HistDir "inst_$ymd.json"

    if (-not $forceRefresh -and (Test-Path $cachePath)) {
        $cached = ([System.IO.File]::ReadAllText($cachePath, [System.Text.Encoding]::UTF8)) | ConvertFrom-Json
        if ($cached -and $cached.rows -and $cached.rows.Count -gt 500) {
            return $cached
        }
    }

    Start-Sleep -Milliseconds 300
    $rows = @{}

    # 1. TWSE T86
    try {
        $t86Raw = Get-HttpText "https://www.twse.com.tw/rwd/zh/fund/T86?response=json&date=$ymd&selectType=ALLBUT0999" 12000
        $t86 = $t86Raw | ConvertFrom-Json
        if ($t86.stat -eq "OK" -and $t86.data -and $t86.data.Count -gt 100) {
            foreach ($r in $t86.data) {
                $code = ([string]$r[0]).Trim()
                if ($code -notmatch '^[1-9]\d{3}$') { continue }
                # Foreign = col[4] (外陸資買賣超) + col[7] (外資自營商買賣超); Trust = col[10] (投信買賣超)
                $fNet = [math]::Round((Parse-Num ([string]$r[4]) + Parse-Num ([string]$r[7])) / 1000.0, 1)
                $tNet = [math]::Round((Parse-Num ([string]$r[10])) / 1000.0, 1)
                $rows[$code] = [ordered]@{
                    id      = $code
                    name    = ([string]$r[1]).Trim()
                    market  = "TWSE"
                    foreign = $fNet
                    trust   = $tNet
                }
            }
        }
    } catch {
        Write-Warning "  [TWSE T86 $ymd]: $($_.Exception.Message)"
    }

    if ($rows.Count -lt 200) { return $null } # Not a trading day or data not ready yet

    # 2. TPEx dailyTrade
    try {
        Start-Sleep -Milliseconds 250
        $tpRaw = Get-HttpText "https://www.tpex.org.tw/www/zh-tw/insti/dailyTrade?type=Daily&sect=EW&date=$ymds&response=json" 12000
        $tp = $tpRaw | ConvertFrom-Json
        if ($tp.tables -and $tp.tables.Count -gt 0 -and $tp.tables[0].data) {
            foreach ($r in $tp.tables[0].data) {
                $code = ([string]$r[0]).Trim()
                if ($code -notmatch '^[1-9]\d{3}$') { continue }
                # col[10]=外資合計買賣超, col[13]=投信買賣超
                $fNet = [math]::Round((Parse-Num ([string]$r[10])) / 1000.0, 1)
                $tNet = [math]::Round((Parse-Num ([string]$r[13])) / 1000.0, 1)
                $rows[$code] = [ordered]@{
                    id      = $code
                    name    = ([string]$r[1]).Trim()
                    market  = "TPEx"
                    foreign = $fNet
                    trust   = $tNet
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
Write-Host " 台股每日 17:00 外資／投信買賣與連三日排行管線 - $($now.ToString('yyyy-MM-dd HH:mm:ss'))" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan

# 1. Collect latest 5 trading days (most recent first: days[0] = latest, days[1] = D-1, ...)
Write-Host "[1/4] 蒐集最近 5 個交易日上市櫃外資與投信買賣超..." -ForegroundColor Yellow
$days = @()
$cursor = $now
$checked = 0
while ($days.Count -lt 5 -and $checked -lt 16) {
    $checked++
    if ($cursor.DayOfWeek -ne [DayOfWeek]::Saturday -and $cursor.DayOfWeek -ne [DayOfWeek]::Sunday) {
        $isToday = ($cursor.Date -eq $now.Date)
        $dObj = Get-InstDayData $cursor $isToday
        if ($dObj) {
            $days += $dObj
            Write-Host "  已取得交易日 $($dObj.date)（共 $($dObj.rows.Count) 檔）" -ForegroundColor Green
        }
    }
    $cursor = $cursor.AddDays(-1)
}

if ($days.Count -lt 3) {
    throw "取得的交易日不足 3 天（目前僅 $($days.Count) 天），無法計算連三日排行。"
}

# Clean up old cache files beyond 15 days
Get-ChildItem $HistDir -Filter "inst_*.json" -ErrorAction SilentlyContinue |
    Sort-Object Name -Descending | Select-Object -Skip 15 |
    Remove-Item -Force -ErrorAction SilentlyContinue

$latestDate = $days[0].date
$dateList   = @($days | ForEach-Object { $_.date })

# 2. Fetch latest closing prices (TWSE MI_INDEX + TPEx quotes)
Write-Host "[2/4] 抓取最新收盤價以計算買賣超估算金額..." -ForegroundColor Yellow
$priceMap = @{}
try {
    $mi = (Get-HttpText "https://www.twse.com.tw/rwd/zh/afterTrading/MI_INDEX?response=json&type=ALLBUT0999" 12000) | ConvertFrom-Json
    if ($mi.stat -eq "OK") {
        $tQuote = $mi.tables | Where-Object { $_.title -match "每日收盤行情" } | Select-Object -First 1
        if ($tQuote -and $tQuote.data) {
            foreach ($row in $tQuote.data) {
                $code = ([string]$row[0]).Trim()
                if ($code -notmatch '^[1-9]\d{3}$') { continue }
                $cl = Parse-Num ([string]$row[8])
                if ($cl -le 0) { continue }
                $diff = Parse-Num ([string]$row[10])
                $signStr = [string]$row[9]
                $sDiff = if ($signStr -match "-") { -1.0 * $diff } elseif ($signStr -match "\+") { $diff } else { 0.0 }
                $prev = $cl - $sDiff
                $pct = if ($prev -gt 0) { [math]::Round(($sDiff / $prev) * 100.0, 2) } else { 0.0 }
                $priceMap[$code] = @{ close = $cl; chg_pct = $pct }
            }
        }
    }
} catch { Write-Warning "  [TWSE價格略過]: $($_.Exception.Message)" }

try {
    $tpQuotes = (Get-HttpText "https://www.tpex.org.tw/openapi/v1/tpex_mainboard_quotes" 12000) | ConvertFrom-Json
    foreach ($row in $tpQuotes) {
        $code = ([string]$row.SecuritiesCompanyCode).Trim()
        if ($code -notmatch '^[1-9]\d{3}$') { continue }
        $cl = Parse-Num ([string]$row.Close)
        if ($cl -le 0) { continue }
        $chg = Parse-Num ([string]$row.Change)
        $prev = $cl - $chg
        $pct = if ($prev -gt 0) { [math]::Round(($chg / $prev) * 100.0, 2) } else { 0.0 }
        $priceMap[$code] = @{ close = $cl; chg_pct = $pct }
    }
} catch { Write-Warning "  [TPEx價格略過]: $($_.Exception.Message)" }

# 3. Build per-stock time-series matrix across the 5 trading days
Write-Host "[3/4] 計算當日買賣超 Top 10 與連三日連買／連賣 Top 10..." -ForegroundColor Yellow
$dayMaps = @()
for ($i = 0; $i -lt $days.Count; $i++) {
    $m = @{}
    foreach ($r in $days[$i].rows) { $m[$r.id] = $r }
    $dayMaps += $m
}

$allIds = @($dayMaps[0].Keys)
$records = @()
$mktForeignBuyYi = 0.0; $mktForeignSellYi = 0.0
$mktTrustBuyYi   = 0.0; $mktTrustSellYi   = 0.0

foreach ($sid in $allIds) {
    $r0 = $dayMaps[0][$sid]
    $pInfo = if ($priceMap.ContainsKey($sid)) { $priceMap[$sid] } else { @{ close = 0.0; chg_pct = 0.0 } }
    $cl = [double]$pInfo.close
    $chgPct = [double]$pInfo.chg_pct

    # Arrays of daily lots [D0, D-1, D-2, D-3, D-4]
    $fArr = @()
    $tArr = @()
    for ($i = 0; $i -lt $days.Count; $i++) {
        if ($dayMaps[$i].ContainsKey($sid)) {
            $fArr += [double]$dayMaps[$i][$sid].foreign
            $tArr += [double]$dayMaps[$i][$sid].trust
        } else {
            $fArr += 0.0
            $tArr += 0.0
        }
    }

    # Consecutive streak calculation (positive = buy streak, negative = sell streak)
    $fStreak = 0
    if ($fArr[0] -gt 0) {
        for ($i = 0; $i -lt $fArr.Count; $i++) { if ($fArr[$i] -gt 0) { $fStreak++ } else { break } }
    } elseif ($fArr[0] -lt 0) {
        for ($i = 0; $i -lt $fArr.Count; $i++) { if ($fArr[$i] -lt 0) { $fStreak-- } else { break } }
    }

    $tStreak = 0
    if ($tArr[0] -gt 0) {
        for ($i = 0; $i -lt $tArr.Count; $i++) { if ($tArr[$i] -gt 0) { $tStreak++ } else { break } }
    } elseif ($tArr[0] -lt 0) {
        for ($i = 0; $i -lt $tArr.Count; $i++) { if ($tArr[$i] -lt 0) { $tStreak-- } else { break } }
    }

    $fTodayYi = if ($cl -gt 0) { [math]::Round(($fArr[0] * 1000.0 * $cl) / 1e8, 2) } else { 0.0 }
    $tTodayYi = if ($cl -gt 0) { [math]::Round(($tArr[0] * 1000.0 * $cl) / 1e8, 2) } else { 0.0 }

    if ($fTodayYi -gt 0) { $mktForeignBuyYi += $fTodayYi } elseif ($fTodayYi -lt 0) { $mktForeignSellYi += $fTodayYi }
    if ($tTodayYi -gt 0) { $mktTrustBuyYi += $tTodayYi }   elseif ($tTodayYi -lt 0) { $mktTrustSellYi += $tTodayYi }

    $f3Lots = [math]::Round($fArr[0] + $fArr[1] + $fArr[2], 1)
    $t3Lots = [math]::Round($tArr[0] + $tArr[1] + $tArr[2], 1)
    $f3Yi   = if ($cl -gt 0) { [math]::Round(($f3Lots * 1000.0 * $cl) / 1e8, 2) } else { 0.0 }
    $t3Yi   = if ($cl -gt 0) { [math]::Round(($t3Lots * 1000.0 * $cl) / 1e8, 2) } else { 0.0 }

    $records += [PSCustomObject]@{
        id           = $sid
        name         = $r0.name
        market       = $r0.market
        close        = $cl
        chg_pct      = $chgPct
        f_today_lots = [math]::Round($fArr[0], 0)
        f_today_yi   = $fTodayYi
        f_streak     = $fStreak
        f_3d_lots    = [math]::Round($f3Lots, 0)
        f_3d_yi      = $f3Yi
        f_3d_detail  = @([math]::Round($fArr[2],0), [math]::Round($fArr[1],0), [math]::Round($fArr[0],0))
        t_today_lots = [math]::Round($tArr[0], 0)
        t_today_yi   = $tTodayYi
        t_streak     = $tStreak
        t_3d_lots    = [math]::Round($t3Lots, 0)
        t_3d_yi      = $t3Yi
        t_3d_detail  = @([math]::Round($tArr[2],0), [math]::Round($tArr[1],0), [math]::Round($tArr[0],0))
    }
}

function Format-Top10($list, [string]$who, [bool]$isStreak) {
    $out = @()
    $rk = 0
    foreach ($x in $list) {
        $rk++
        if ($who -eq "foreign") {
            $out += [ordered]@{
                rank       = $rk
                id         = $x.id
                name       = $x.name
                market     = $x.market
                close      = $x.close
                chg_pct    = $x.chg_pct
                today_lots = $x.f_today_lots
                today_yi   = $x.f_today_yi
                streak     = $x.f_streak
                sum3d_lots = $x.f_3d_lots
                sum3d_yi   = $x.f_3d_yi
                detail_3d  = $x.f_3d_detail
                other_lots = $x.t_today_lots
            }
        } else {
            $out += [ordered]@{
                rank       = $rk
                id         = $x.id
                name       = $x.name
                market     = $x.market
                close      = $x.close
                chg_pct    = $x.chg_pct
                today_lots = $x.t_today_lots
                today_yi   = $x.t_today_yi
                streak     = $x.t_streak
                sum3d_lots = $x.t_3d_lots
                sum3d_yi   = $x.t_3d_yi
                detail_3d  = $x.t_3d_detail
                other_lots = $x.f_today_lots
            }
        }
    }
    return $out
}

# Rank by estimated amount (億元) to highlight real institutional capital conviction
$fTodayBuy  = Format-Top10 (@($records | Where-Object { $_.f_today_lots -gt 0 } | Sort-Object f_today_yi -Descending | Select-Object -First 10)) "foreign" $false
$fTodaySell = Format-Top10 (@($records | Where-Object { $_.f_today_lots -lt 0 } | Sort-Object f_today_yi | Select-Object -First 10)) "foreign" $false
$tTodayBuy  = Format-Top10 (@($records | Where-Object { $_.t_today_lots -gt 0 } | Sort-Object t_today_yi -Descending | Select-Object -First 10)) "trust" $false
$tTodaySell = Format-Top10 (@($records | Where-Object { $_.t_today_lots -lt 0 } | Sort-Object t_today_yi | Select-Object -First 10)) "trust" $false

$fStreakBuy  = Format-Top10 (@($records | Where-Object { $_.f_streak -ge 3 }  | Sort-Object f_3d_yi -Descending | Select-Object -First 10)) "foreign" $true
$fStreakSell = Format-Top10 (@($records | Where-Object { $_.f_streak -le -3 } | Sort-Object f_3d_yi | Select-Object -First 10)) "foreign" $true
$tStreakBuy  = Format-Top10 (@($records | Where-Object { $_.t_streak -ge 3 }  | Sort-Object t_3d_yi -Descending | Select-Object -First 10)) "trust" $true
$tStreakSell = Format-Top10 (@($records | Where-Object { $_.t_streak -le -3 } | Sort-Object t_3d_yi | Select-Object -First 10)) "trust" $true

# Bonus: Both Foreign & Trust bought for 3+ consecutive days
$bothStreakBuyRaw = @($records | Where-Object { $_.f_streak -ge 3 -and $_.t_streak -ge 3 } | Sort-Object { $_.f_3d_yi + $_.t_3d_yi } -Descending | Select-Object -First 10)
$bothStreakBuy = @()
$rk = 0
foreach ($x in $bothStreakBuyRaw) {
    $rk++
    $bothStreakBuy += [ordered]@{
        rank       = $rk
        id         = $x.id
        name       = $x.name
        market     = $x.market
        close      = $x.close
        chg_pct    = $x.chg_pct
        f_streak   = $x.f_streak
        f_3d_lots  = $x.f_3d_lots
        f_3d_yi    = $x.f_3d_yi
        t_streak   = $x.t_streak
        t_3d_lots  = $x.t_3d_lots
        t_3d_yi    = $x.t_3d_yi
        comb_3d_yi = [math]::Round($x.f_3d_yi + $x.t_3d_yi, 2)
    }
}

$payload = [ordered]@{
    meta = [ordered]@{
        generated_at      = $now.ToString("yyyy-MM-dd HH:mm:ss")
        trade_date        = $latestDate
        dates_3d          = @($days[2].date, $days[1].date, $days[0].date)
        dates_scanned     = $dateList
        total_stocks      = $records.Count
        foreign_net_yi    = [math]::Round($mktForeignBuyYi + $mktForeignSellYi, 2)
        trust_net_yi      = [math]::Round($mktTrustBuyYi + $mktTrustSellYi, 2)
        source_note       = "證交所 T86 與櫃買中心三大法人官方逐日資料，依估算金額（億元）排序；連三日條件為近 3 個交易日連續買超或連續賣超"
    }
    foreign_today_buy   = $fTodayBuy
    foreign_today_sell  = $fTodaySell
    trust_today_buy     = $tTodayBuy
    trust_today_sell    = $tTodaySell
    foreign_streak3_buy  = $fStreakBuy
    foreign_streak3_sell = $fStreakSell
    trust_streak3_buy    = $tStreakBuy
    trust_streak3_sell   = $tStreakSell
    both_streak3_buy     = $bothStreakBuy
}

Write-Host "[4/4] 輸出 JSON / JS / CSV..." -ForegroundColor Yellow
$jsonStr = $payload | ConvertTo-Json -Depth 7
Write-Utf8File (Join-Path $DataDir "institutional_data.json") $jsonStr $false
Write-Utf8File (Join-Path $DataDir "institutional_data.js") ("window.INSTITUTIONAL_DATA = " + $jsonStr + ";`n") $false

$csvLines = @("榜單分類,排名,交易日,代號,名稱,市場,收盤價,漲跌%,當日買賣超(張),當日金額(億),連買賣天數,近3日累計(張),近3日金額(億),近3日逐日張數(舊->新)")
$buckets = @(
    @{ Label="當日外資買超Top10"; List=$fTodayBuy },
    @{ Label="當日外資賣超Top10"; List=$fTodaySell },
    @{ Label="當日投信買超Top10"; List=$tTodayBuy },
    @{ Label="當日投信賣超Top10"; List=$tTodaySell },
    @{ Label="外資連三日買超Top10"; List=$fStreakBuy },
    @{ Label="外資連三日賣超Top10"; List=$fStreakSell },
    @{ Label="投信連三日買超Top10"; List=$tStreakBuy },
    @{ Label="投信連三日賣超Top10"; List=$tStreakSell }
)
foreach ($b in $buckets) {
    foreach ($x in $b.List) {
        $det = ($x.detail_3d -join " / ")
        $csvLines += ('"{0}",{1},{2},{3},"{4}",{5},{6},{7},{8},{9},{10},{11},{12},"{13}"' -f `
            $b.Label, $x.rank, $latestDate, $x.id, $x.name, $x.market, $x.close, $x.chg_pct, `
            $x.today_lots, $x.today_yi, $x.streak, $x.sum3d_lots, $x.sum3d_yi, $det)
    }
}
Write-Utf8File (Join-Path $DataDir "institutional_top10_latest.csv") ($csvLines -join "`r`n") $true

Write-Host ""
Write-Host "=== 執行摘要 ($latestDate) ===" -ForegroundColor Cyan
Write-Host "  全市場普通股估算淨額｜外資: $($payload.meta.foreign_net_yi) 億 ｜ 投信: $($payload.meta.trust_net_yi) 億"
if ($fTodayBuy.Count -gt 0)  { Write-Host "  當日外資買超 #1: $($fTodayBuy[0].id) $($fTodayBuy[0].name) (+$($fTodayBuy[0].today_yi)億 / $($fTodayBuy[0].today_lots)張)" }
if ($tTodayBuy.Count -gt 0)  { Write-Host "  當日投信買超 #1: $($tTodayBuy[0].id) $($tTodayBuy[0].name) (+$($tTodayBuy[0].today_yi)億 / $($tTodayBuy[0].today_lots)張)" }
if ($fStreakBuy.Count -gt 0) { Write-Host "  外資連三買   #1: $($fStreakBuy[0].id) $($fStreakBuy[0].name) (連$($fStreakBuy[0].streak)日 / 3日+$($fStreakBuy[0].sum3d_yi)億)" }
if ($tStreakBuy.Count -gt 0) { Write-Host "  投信連三買   #1: $($tStreakBuy[0].id) $($tStreakBuy[0].name) (連$($tStreakBuy[0].streak)日 / 3日+$($tStreakBuy[0].sum3d_yi)億)" }
Write-Host "  土洋同步連三買交集股數: $($bothStreakBuy.Count) 檔"
Write-Host "完成！" -ForegroundColor Green
