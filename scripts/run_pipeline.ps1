<#
.SYNOPSIS
    台股 CCL 全供應鏈自動化資料管線 (ETL + 四維評分 + 儀表板資料輸出)
.DESCRIPTION
    免安裝任何第三方套件（純 Windows PowerShell 5.1），自動抓取：
      1. 台灣加權指數 (TAIEX) 歷史走勢（供 RS 相對強弱基準）
      2. 個股近 10 個月日K價量 (TaiwanStockPrice) -> 計算均線、乖離率、RS、回撤
      3. 三大法人每日買賣超 (TaiwanStockInstitutionalInvestorsBuySell) -> 計算 1D/5D/20D 法人籌碼
      4. 融資融券餘額 (TaiwanStockMarginPurchaseShortSale) -> 計算融資清洗與使用率
      5. 歷史月營收 (TaiwanStockMonthRevenue) -> 計算 MoM、YoY、累計 YoY、創 12 月新高判定
      6. 每日估值 (TaiwanStockPER) -> 計算 P/E、P/B、殖利率與近 1 年估值分位數
      7. 季財報損益表 (TaiwanStockFinancialStatements) -> 計算毛利率、營益率、淨利率、EPS、三率三升
    輸出：
      - data/ccl_dashboard_data.json (標準結構化 JSON)
      - data/ccl_dashboard_data.js   (供本地 file:// 儀表板直接載入)
      - data/ccl_screener_latest.csv (Excel 相容 UTF-8 BOM 評分總表)
#>

param(
    [string]$ConfigPath = "",
    [string]$FinMindToken = $env:FINMIND_TOKEN
)

$ErrorActionPreference = "Stop"
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$RootDir   = Split-Path -Parent $ScriptDir
if ([string]::IsNullOrWhiteSpace($ConfigPath)) {
    $ConfigPath = Join-Path $RootDir "config\ccl_universe.json"
}
$DataDir = Join-Path $RootDir "data"
if (-not (Test-Path $DataDir)) { New-Item -ItemType Directory -Path $DataDir -Force | Out-Null }

# Read UTF-8 JSON helper
function Read-Utf8Json([string]$path) {
    $text = [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8)
    return ($text | ConvertFrom-Json)
}

function Write-Utf8File([string]$path, [string]$content, [bool]$withBom = $false) {
    $enc = New-Object System.Text.UTF8Encoding($withBom)
    [System.IO.File]::WriteAllText($path, $content, $enc)
}

function Get-FinMindData([string]$dataset, [string]$dataId, [string]$startDate, [int]$throttleMs = 200) {
    $url = "https://api.finmindtrade.com/api/v4/data?dataset=$dataset&data_id=$dataId&start_date=$startDate"
    if (-not [string]::IsNullOrWhiteSpace($FinMindToken)) {
        $url += "&token=$FinMindToken"
    }
    $maxRetry = 3
    for ($i = 1; $i -le $maxRetry; $i++) {
        try {
            Start-Sleep -Milliseconds $throttleMs
            $wc = New-Object System.Net.WebClient
            $wc.Encoding = [System.Text.Encoding]::UTF8
            $wc.Headers.Add("User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64)")
            $raw = $wc.DownloadString($url)
            $json = $raw | ConvertFrom-Json
            if ($json.status -eq 200) {
                return @($json.data)
            }
            Write-Warning "  [API狀態異常] $dataset ($dataId): status=$($json.status) msg=$($json.msg)"
            return @()
        } catch {
            if ($i -eq $maxRetry) {
                Write-Warning "  [抓取失敗] $dataset ($dataId): $($_.Exception.Message)"
                return @()
            }
            Start-Sleep -Milliseconds (700 * $i)
        }
    }
    return @()
}

function Calc-MA([double[]]$arr, [int]$n) {
    if ($null -eq $arr -or $arr.Count -lt $n -or $n -le 0) { return $null }
    $sum = 0.0
    $start = $arr.Count - $n
    for ($i = $start; $i -lt $arr.Count; $i++) { $sum += $arr[$i] }
    return [math]::Round($sum / $n, 2)
}

function Safe-Round($val, [int]$digits = 2) {
    if ($null -eq $val) { return $null }
    try { return [math]::Round([double]$val, $digits) } catch { return $null }
}

function Clamp([double]$v, [double]$lo, [double]$hi) {
    if ($v -lt $lo) { return $lo }
    if ($v -gt $hi) { return $hi }
    return $v
}

$config = Read-Utf8Json $ConfigPath
$now = Get-Date
$priceStart  = $now.AddDays(-1 * [int]$config.lookback_days).ToString("yyyy-MM-dd")
$instStart   = $now.AddDays(-50).ToString("yyyy-MM-dd")
$marginStart = $now.AddDays(-35).ToString("yyyy-MM-dd")
$perStart    = $now.AddDays(-370).ToString("yyyy-MM-dd")
$revStart    = $now.AddMonths(-26).ToString("yyyy-MM-01")
$finStart    = $now.AddMonths(-20).ToString("yyyy-MM-01")
$throttle    = [int]$config.throttle_ms

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host " 台股 CCL 供應鏈自動化資料管線啟動 - $($now.ToString('yyyy-MM-dd HH:mm:ss'))" -ForegroundColor Cyan
Write-Host " 追蹤標的數: $($config.stocks.Count) 檔" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan

# 1. Fetch TAIEX benchmark
Write-Host "[0/$($config.stocks.Count)] 抓取大盤基準 TAIEX..." -ForegroundColor Yellow
$taiexRows = Get-FinMindData "TaiwanStockPrice" "TAIEX" $priceStart $throttle
$taiexRows = @($taiexRows | Sort-Object date)
$taiexLatest = if ($taiexRows.Count -gt 0) { $taiexRows[-1] } else { $null }
$taiexRet5D = $null
$taiexRet20D = $null
if ($taiexRows.Count -ge 6) {
    $p0 = [double]$taiexRows[-6].close
    $p1 = [double]$taiexRows[-1].close
    if ($p0 -gt 0) { $taiexRet5D = [math]::Round((($p1 - $p0) / $p0) * 100.0, 2) }
}
if ($taiexRows.Count -ge 21) {
    $p0 = [double]$taiexRows[-21].close
    $p1 = [double]$taiexRows[-1].close
    if ($p0 -gt 0) { $taiexRet20D = [math]::Round((($p1 - $p0) / $p0) * 100.0, 2) }
}

$taiexHistory = @()
$taiexStartIdx = [math]::Max(0, $taiexRows.Count - 60)
for ($i = $taiexStartIdx; $i -lt $taiexRows.Count; $i++) {
    $r = $taiexRows[$i]
    $taiexHistory += [ordered]@{
        date  = $r.date
        close = [double]$r.close
        money_bn = [math]::Round([double]$r.Trading_money / 1e8, 2)
    }
}

$taiexSummary = [ordered]@{
    date          = if ($taiexLatest) { $taiexLatest.date } else { $now.ToString("yyyy-MM-dd") }
    close         = if ($taiexLatest) { [double]$taiexLatest.close } else { $null }
    spread        = if ($taiexLatest) { [double]$taiexLatest.spread } else { $null }
    change_pct    = if ($taiexLatest -and ([double]$taiexLatest.close - [double]$taiexLatest.spread) -gt 0) {
                        [math]::Round(([double]$taiexLatest.spread / ([double]$taiexLatest.close - [double]$taiexLatest.spread)) * 100.0, 2)
                    } else { $null }
    turnover_bn   = if ($taiexLatest) { [math]::Round([double]$taiexLatest.Trading_money / 1e8, 1) } else { $null }
    ret_5d_pct    = $taiexRet5D
    ret_20d_pct   = $taiexRet20D
    history_60d   = $taiexHistory
}

# 2. Fetch Full-Market Daily Quotes (TWSE MI_INDEX + TPEx + Industry Mapping) for Strong Sectors Radar
Write-Host "[0.5/$($config.stocks.Count)] 掃描全市場上市櫃行情與當日強勢族群..." -ForegroundColor Yellow

function Parse-Num([string]$s) {
    if ([string]::IsNullOrWhiteSpace($s)) { return $null }
    $clean = $s.Replace(",", "").Replace("+", "").Trim()
    if ($clean -eq "--" -or $clean -eq "N/A" -or $clean -eq "---" -or $clean -eq "") { return $null }
    $out = 0.0
    if ([double]::TryParse($clean, [ref]$out)) { return $out }
    return $null
}

$strongSectors = $null
try {
    $wcMkt = New-Object System.Net.WebClient
    $wcMkt.Encoding = [System.Text.Encoding]::UTF8
    $wcMkt.Headers.Add("User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64)")

    # Industry map from FinMind TaiwanStockInfo
    $infoRows = Get-FinMindData "TaiwanStockInfo" "" "2020-01-01" 100
    $indMap = @{}
    foreach ($ir in $infoRows) {
        if ($ir.stock_id -and $ir.industry_category) {
            $indMap[$ir.stock_id] = $ir.industry_category
        }
    }

    $allQuotes = @{}
    $marketDate = $taiexSummary.date

    # TWSE same-day MI_INDEX (ALLBUT0999)
    try {
        $miRaw = $wcMkt.DownloadString("https://www.twse.com.tw/rwd/zh/afterTrading/MI_INDEX?response=json&type=ALLBUT0999")
        $mi = $miRaw | ConvertFrom-Json
        if ($mi.stat -eq "OK") {
            if ($mi.date -and $mi.date.Length -eq 8) {
                $marketDate = "$($mi.date.Substring(0,4))-$($mi.date.Substring(4,2))-$($mi.date.Substring(6,2))"
            }
            $tQuote = $mi.tables | Where-Object { $_.title -match "每日收盤行情" } | Select-Object -First 1
            if ($tQuote -and $tQuote.data) {
                foreach ($row in $tQuote.data) {
                    $code = [string]$row[0]
                    if ($code -notmatch '^[1-9]\d{3}$') { continue } # Common stocks only
                    $cl = Parse-Num ([string]$row[8])
                    $diff = Parse-Num ([string]$row[10])
                    $valNtd = Parse-Num ([string]$row[4])
                    if ($null -eq $cl -or $cl -le 0) { continue }
                    $signStr = [string]$row[9]
                    $signedDiff = 0.0
                    if ($diff -ne $null) {
                        if ($signStr -match "-") { $signedDiff = -1.0 * $diff }
                        elseif ($signStr -match "\+") { $signedDiff = $diff }
                        else { $signedDiff = 0.0 }
                    }
                    $prev = $cl - $signedDiff
                    $pct = if ($prev -gt 0) { [math]::Round(($signedDiff / $prev) * 100.0, 2) } else { 0.0 }
                    $allQuotes[$code] = [ordered]@{
                        id       = $code
                        name     = ([string]$row[1]).Trim()
                        market   = "TWSE"
                        industry = if ($indMap.ContainsKey($code)) { $indMap[$code] } else { "其他" }
                        close    = $cl
                        chg_pct  = $pct
                        val_bn   = if ($valNtd) { [math]::Round($valNtd / 1e8, 2) } else { 0.0 }
                    }
                }
            }
        }
    } catch {
        Write-Warning "  [TWSE MI_INDEX 抓取失敗]: $($_.Exception.Message)"
    }

    # TPEx same-day mainboard quotes
    try {
        $tpRaw = $wcMkt.DownloadString("https://www.tpex.org.tw/openapi/v1/tpex_mainboard_quotes")
        $tpRows = $tpRaw | ConvertFrom-Json
        foreach ($row in $tpRows) {
            $code = [string]$row.SecuritiesCompanyCode
            if ($code -notmatch '^[1-9]\d{3}$') { continue }
            $cl = Parse-Num ([string]$row.Close)
            $chg = Parse-Num ([string]$row.Change)
            $valNtd = Parse-Num ([string]$row.TransactionAmount)
            if ($null -eq $cl -or $cl -le 0) { continue }
            if ($null -eq $chg) { $chg = 0.0 }
            $prev = $cl - $chg
            $pct = if ($prev -gt 0) { [math]::Round(($chg / $prev) * 100.0, 2) } else { 0.0 }
            $allQuotes[$code] = [ordered]@{
                id       = $code
                name     = ([string]$row.CompanyName).Trim()
                market   = "TPEx"
                industry = if ($indMap.ContainsKey($code)) { $indMap[$code] } else { "其他" }
                close    = $cl
                chg_pct  = $pct
                val_bn   = if ($valNtd) { [math]::Round($valNtd / 1e8, 2) } else { 0.0 }
            }
        }
    } catch {
        Write-Warning "  [TPEx 行情抓取失敗]: $($_.Exception.Message)"
    }

    $qList = @($allQuotes.Values)
    $upCnt = @($qList | Where-Object { $_.chg_pct -gt 0 }).Count
    $dnCnt = @($qList | Where-Object { $_.chg_pct -lt 0 }).Count
    $flCnt = @($qList | Where-Object { $_.chg_pct -eq 0 }).Count
    $luCnt = @($qList | Where-Object { $_.chg_pct -ge 9.5 }).Count
    $ldCnt = @($qList | Where-Object { $_.chg_pct -le -9.5 }).Count

    # A. Curated Hot Themes Ranking
    $themesPath = Join-Path $RootDir "config\sector_themes.json"
    $themeRanking = @()
    if (Test-Path $themesPath) {
        $themeCfg = Read-Utf8Json $themesPath
        foreach ($th in $themeCfg.themes) {
            $members = @()
            foreach ($sid in $th.stocks) {
                if ($allQuotes.ContainsKey($sid)) { $members += $allQuotes[$sid] }
            }
            if ($members.Count -eq 0) { continue }
            $avgPct = [math]::Round(($members | ForEach-Object { $_.chg_pct } | Measure-Object -Average).Average, 2)
            $totVal = [math]::Round(($members | ForEach-Object { $_.val_bn } | Measure-Object -Sum).Sum, 1)
            $adv    = @($members | Where-Object { $_.chg_pct -gt 0 }).Count
            $limUp  = @($members | Where-Object { $_.chg_pct -ge 9.5 }).Count
            $advPct = [math]::Round(($adv / $members.Count) * 100.0, 0)
            $leaders = @($members | Sort-Object { $_.chg_pct } -Descending | Select-Object -First 3 | ForEach-Object {
                [ordered]@{ id = $_.id; name = $_.name; close = $_.close; chg_pct = $_.chg_pct; val_bn = $_.val_bn }
            })
            $themeRanking += [ordered]@{
                name        = $th.name
                count       = $members.Count
                avg_chg_pct = $avgPct
                advancers   = $adv
                adv_ratio   = $advPct
                limit_up    = $limUp
                turnover_bn = $totVal
                leaders     = $leaders
            }
        }
        $themeRanking = @($themeRanking | Sort-Object { $_.avg_chg_pct } -Descending)
    }

    # B. Official Industry Ranking (TWSE + TPEx combined, >= 5 stocks)
    $indGroups = @{}
    foreach ($q in $qList) {
        $ind = $q.industry
        if ([string]::IsNullOrWhiteSpace($ind) -or $ind -eq "ETF" -or $ind -eq "大盤" -or $ind -eq "其他" -or $ind -eq "存託憑證") { continue }
        if (-not $indGroups.ContainsKey($ind)) { $indGroups[$ind] = New-Object System.Collections.ArrayList }
        $null = $indGroups[$ind].Add($q)
    }
    $indRankingAll = @()
    foreach ($k in $indGroups.Keys) {
        $arr = @($indGroups[$k])
        if ($arr.Count -lt 5) { continue }
        $avgPct = [math]::Round(($arr | ForEach-Object { $_.chg_pct } | Measure-Object -Average).Average, 2)
        $totVal = [math]::Round(($arr | ForEach-Object { $_.val_bn } | Measure-Object -Sum).Sum, 1)
        $adv    = @($arr | Where-Object { $_.chg_pct -gt 0 }).Count
        $limUp  = @($arr | Where-Object { $_.chg_pct -ge 9.5 }).Count
        $leaders = @($arr | Sort-Object { $_.chg_pct } -Descending | Select-Object -First 3 | ForEach-Object {
            [ordered]@{ id = $_.id; name = $_.name; close = $_.close; chg_pct = $_.chg_pct; val_bn = $_.val_bn }
        })
        $indRankingAll += [ordered]@{
            industry    = $k
            count       = $arr.Count
            avg_chg_pct = $avgPct
            advancers   = $adv
            adv_ratio   = [math]::Round(($adv / $arr.Count) * 100.0, 0)
            limit_up    = $limUp
            turnover_bn = $totVal
            leaders     = $leaders
        }
    }
    $topIndustries    = @($indRankingAll | Sort-Object { $_.avg_chg_pct } -Descending | Select-Object -First 12)
    $bottomIndustries = @($indRankingAll | Sort-Object { $_.avg_chg_pct } | Select-Object -First 5)

    # C. Full-market High-Turnover Surging Leaders (turnover >= 5億, chg >= 3%)
    $topMovers = @($qList | Where-Object { $_.val_bn -ge 5.0 -and $_.chg_pct -ge 3.0 } | Sort-Object { $_.chg_pct } -Descending | Select-Object -First 15)

    $strongSectors = [ordered]@{
        date          = $marketDate
        total_stocks  = $qList.Count
        breadth       = [ordered]@{
            up = $upCnt; down = $dnCnt; flat = $flCnt; limit_up = $luCnt; limit_down = $ldCnt
        }
        themes        = $themeRanking
        top_industries = $topIndustries
        bottom_industries = $bottomIndustries
        top_movers    = $topMovers
    }

    # Export strong_sectors_latest.csv
    $secCsv = @("類型,族群名稱,家數,平均漲跌%,上漲家數,上漲比%,漲停家數,總成交額(億),領漲代表股")
    foreach ($th in $themeRanking) {
        $ldr = ($th.leaders | ForEach-Object { "$($_.id)$($_.name)($($_.chg_pct)%)" }) -join " / "
        $secCsv += ('"題材族群","{0}",{1},{2},{3},{4},{5},{6},"{7}"' -f $th.name, $th.count, $th.avg_chg_pct, $th.advancers, $th.adv_ratio, $th.limit_up, $th.turnover_bn, $ldr)
    }
    foreach ($ind in $topIndustries) {
        $ldr = ($ind.leaders | ForEach-Object { "$($_.id)$($_.name)($($_.chg_pct)%)" }) -join " / "
        $secCsv += ('"官方產業","{0}",{1},{2},{3},{4},{5},{6},"{7}"' -f $ind.industry, $ind.count, $ind.avg_chg_pct, $ind.advancers, $ind.adv_ratio, $ind.limit_up, $ind.turnover_bn, $ldr)
    }
    Write-Utf8File (Join-Path $DataDir "strong_sectors_latest.csv") ($secCsv -join "`r`n") $true
    Write-Host "  全市場掃描完成：$($qList.Count) 檔 (漲:$upCnt / 跌:$dnCnt / 漲停:$luCnt)，強勢題材 Top1: $($themeRanking[0].name) ($($themeRanking[0].avg_chg_pct)%)" -ForegroundColor Cyan
} catch {
    Write-Warning "  [強勢族群模組警告]: $($_.Exception.Message)"
}

# 3. Process each stock in watchlist
$stockResults = @()
$idx = 0
foreach ($st in $config.stocks) {
    $idx++
    $sid = $st.id
    Write-Host "[$idx/$($config.stocks.Count)] 處理 $sid $($st.name) ($($st.tier))..." -ForegroundColor Green

    $prices = @(Get-FinMindData "TaiwanStockPrice" $sid $priceStart $throttle | Sort-Object date)
    $insts  = @(Get-FinMindData "TaiwanStockInstitutionalInvestorsBuySell" $sid $instStart $throttle)
    $margins = @(Get-FinMindData "TaiwanStockMarginPurchaseShortSale" $sid $marginStart $throttle | Sort-Object date)
    $revs   = @(Get-FinMindData "TaiwanStockMonthRevenue" $sid $revStart $throttle | Sort-Object revenue_year, revenue_month)
    $pers   = @(Get-FinMindData "TaiwanStockPER" $sid $perStart $throttle | Sort-Object date)
    $fins   = @(Get-FinMindData "TaiwanStockFinancialStatements" $sid $finStart $throttle)

    # --- A. Price & Technicals ---
    $closes = @()
    foreach ($p in $prices) { $closes += [double]$p.close }
    $lastP = if ($prices.Count -gt 0) { $prices[-1] } else { $null }
    $close = if ($lastP) { [double]$lastP.close } else { $null }
    $spread = if ($lastP) { [double]$lastP.spread } else { 0.0 }
    $prevClose = if ($close -ne $null) { $close - $spread } else { $null }
    $chgPct = if ($prevClose -and $prevClose -gt 0) { [math]::Round(($spread / $prevClose) * 100.0, 2) } else { 0.0 }
    $volLots = if ($lastP) { [math]::Round([double]$lastP.Trading_Volume / 1000.0, 0) } else { 0 }
    $valBn   = if ($lastP) { [math]::Round([double]$lastP.Trading_money / 1e8, 2) } else { 0.0 }

    $ma5   = Calc-MA $closes 5
    $ma20  = Calc-MA $closes 20
    $ma60  = Calc-MA $closes 60
    $ma120 = Calc-MA $closes 120
    $bias20 = if ($close -and $ma20 -and $ma20 -gt 0) { [math]::Round((($close - $ma20) / $ma20) * 100.0, 2) } else { $null }
    $bias60 = if ($close -and $ma60 -and $ma60 -gt 0) { [math]::Round((($close - $ma60) / $ma60) * 100.0, 2) } else { $null }

    $ret5D = $null; $ret20D = $null; $ret60D = $null; $high60 = $null; $dd60 = $null
    if ($closes.Count -ge 6  -and $closes[-6]  -gt 0) { $ret5D  = [math]::Round((($close - $closes[-6])  / $closes[-6])  * 100.0, 2) }
    if ($closes.Count -ge 21 -and $closes[-21] -gt 0) { $ret20D = [math]::Round((($close - $closes[-21]) / $closes[-21]) * 100.0, 2) }
    if ($closes.Count -ge 61 -and $closes[-61] -gt 0) { $ret60D = [math]::Round((($close - $closes[-61]) / $closes[-61]) * 100.0, 2) }

    $slice60Start = [math]::Max(0, $prices.Count - 60)
    $maxH = 0.0
    for ($i = $slice60Start; $i -lt $prices.Count; $i++) {
        $hVal = [double]$prices[$i].max
        if ($hVal -gt $maxH) { $maxH = $hVal }
    }
    if ($maxH -gt 0 -and $close) {
        $high60 = [math]::Round($maxH, 2)
        $dd60 = [math]::Round((($close - $maxH) / $maxH) * 100.0, 2)
    }

    $rs20D = if ($ret20D -ne $null -and $taiexRet20D -ne $null) { [math]::Round($ret20D - $taiexRet20D, 2) } else { $null }

    $priceHistory = @()
    $pHistStart = [math]::Max(0, $prices.Count - 60)
    for ($i = $pHistStart; $i -lt $prices.Count; $i++) {
        $r = $prices[$i]
        $subCloses = $closes[0..$i]
        $priceHistory += [ordered]@{
            date   = $r.date
            open   = [double]$r.open
            high   = [double]$r.max
            low    = [double]$r.min
            close  = [double]$r.close
            vol    = [math]::Round([double]$r.Trading_Volume / 1000.0, 0)
            ma20   = Calc-MA $subCloses 20
            ma60   = Calc-MA $subCloses 60
        }
    }

    # --- B. Institutional Flows (1D, 5D, 20D in lots / 張) ---
    $instByDate = @{}
    foreach ($row in $insts) {
        $dt = $row.date
        if (-not $instByDate.ContainsKey($dt)) {
            $instByDate[$dt] = @{ foreign = 0.0; trust = 0.0; dealer = 0.0 }
        }
        $net = ([double]$row.buy - [double]$row.sell) / 1000.0
        switch ($row.name) {
            "Foreign_Investor"    { $instByDate[$dt].foreign += $net }
            "Foreign_Dealer_Self" { $instByDate[$dt].foreign += $net }
            "Investment_Trust"    { $instByDate[$dt].trust   += $net }
            "Dealer_self"         { $instByDate[$dt].dealer  += $net }
            "Dealer_Hedging"      { $instByDate[$dt].dealer  += $net }
        }
    }
    $instDates = @($instByDate.Keys | Sort-Object)
    $f1 = 0.0; $t1 = 0.0; $d1 = 0.0
    $f5 = 0.0; $t5 = 0.0; $d5 = 0.0
    $f20 = 0.0; $t20 = 0.0; $d20 = 0.0
    $instHistory = @()
    if ($instDates.Count -gt 0) {
        $lastDt = $instDates[-1]
        $f1 = [math]::Round($instByDate[$lastDt].foreign, 0)
        $t1 = [math]::Round($instByDate[$lastDt].trust, 0)
        $d1 = [math]::Round($instByDate[$lastDt].dealer, 0)

        $s5 = [math]::Max(0, $instDates.Count - 5)
        for ($i = $s5; $i -lt $instDates.Count; $i++) {
            $dt = $instDates[$i]
            $f5 += $instByDate[$dt].foreign
            $t5 += $instByDate[$dt].trust
            $d5 += $instByDate[$dt].dealer
        }
        $s20 = [math]::Max(0, $instDates.Count - 20)
        for ($i = $s20; $i -lt $instDates.Count; $i++) {
            $dt = $instDates[$i]
            $f20 += $instByDate[$dt].foreign
            $t20 += $instByDate[$dt].trust
            $d20 += $instByDate[$dt].dealer
            $instHistory += [ordered]@{
                date    = $dt
                foreign = [math]::Round($instByDate[$dt].foreign, 0)
                trust   = [math]::Round($instByDate[$dt].trust, 0)
                dealer  = [math]::Round($instByDate[$dt].dealer, 0)
                total   = [math]::Round($instByDate[$dt].foreign + $instByDate[$dt].trust + $instByDate[$dt].dealer, 0)
            }
        }
    }
    $f5 = [math]::Round($f5, 0); $t5 = [math]::Round($t5, 0); $d5 = [math]::Round($d5, 0)
    $f20 = [math]::Round($f20, 0); $t20 = [math]::Round($t20, 0); $d20 = [math]::Round($d20, 0)
    $tot1 = $f1 + $t1 + $d1
    $tot5 = $f5 + $t5 + $d5
    $tot20 = $f20 + $t20 + $d20

    # --- C. Margin & Short Sale ---
    $marginDate = $null; $marginBal = $null; $marginChg1D = $null; $marginChg5D = $null; $marginUsage = $null; $shortBal = $null; $shortRatio = $null
    if ($margins.Count -gt 0) {
        $mLast = $margins[-1]
        $marginDate = $mLast.date
        $marginBal  = [int]$mLast.MarginPurchaseTodayBalance
        $marginChg1D = [int]$mLast.MarginPurchaseTodayBalance - [int]$mLast.MarginPurchaseYesterdayBalance
        $shortBal   = [int]$mLast.ShortSaleTodayBalance
        $mLimit     = [double]$mLast.MarginPurchaseLimit
        if ($mLimit -gt 0) { $marginUsage = [math]::Round(($marginBal / $mLimit) * 100.0, 2) }
        if ($marginBal -gt 0) { $shortRatio = [math]::Round(($shortBal / $marginBal) * 100.0, 2) }
        if ($margins.Count -ge 6) {
            $marginChg5D = $marginBal - [int]$margins[-6].MarginPurchaseTodayBalance
        }
    }

    # --- D. Monthly Revenue (YoY, MoM, YTD YoY, 12M High) ---
    $revMap = @{}
    foreach ($rv in $revs) {
        $ym = "{0:D4}-{1:D2}" -f [int]$rv.revenue_year, [int]$rv.revenue_month
        $revMap[$ym] = [double]$rv.revenue
    }
    $revKeys = @($revMap.Keys | Sort-Object)
    $latestYm = $null; $latestRevBn = $null; $revMoM = $null; $revYoY = $null; $ytdRevBn = $null; $ytdYoY = $null; $isRev12MHigh = $false
    $revHistory = @()

    if ($revKeys.Count -gt 0) {
        $latestYm = $revKeys[-1]
        $parts = $latestYm.Split("-")
        $ly = [int]$parts[0]; $lm = [int]$parts[1]
        $curRev = $revMap[$latestYm]
        $latestRevBn = [math]::Round($curRev / 1e8, 2)

        # Previous month
        $prevDateObj = (Get-Date -Year $ly -Month $lm -Day 1).AddMonths(-1)
        $prevYm = $prevDateObj.ToString("yyyy-MM")
        if ($revMap.ContainsKey($prevYm) -and $revMap[$prevYm] -gt 0) {
            $revMoM = [math]::Round((($curRev - $revMap[$prevYm]) / $revMap[$prevYm]) * 100.0, 2)
        }
        # YoY month
        $yoyYm = "{0:D4}-{1:D2}" -f ($ly - 1), $lm
        if ($revMap.ContainsKey($yoyYm) -and $revMap[$yoyYm] -gt 0) {
            $revYoY = [math]::Round((($curRev - $revMap[$yoyYm]) / $revMap[$yoyYm]) * 100.0, 2)
        }
        # YTD YoY
        $ytdCur = 0.0; $ytdPrev = 0.0; $ytdComplete = $true
        for ($m = 1; $m -le $lm; $m++) {
            $kCur  = "{0:D4}-{1:D2}" -f $ly, $m
            $kPrev = "{0:D4}-{1:D2}" -f ($ly - 1), $m
            if ($revMap.ContainsKey($kCur))  { $ytdCur  += $revMap[$kCur] }  else { $ytdComplete = $false }
            if ($revMap.ContainsKey($kPrev)) { $ytdPrev += $revMap[$kPrev] } else { $ytdComplete = $false }
        }
        $ytdRevBn = [math]::Round($ytdCur / 1e8, 2)
        if ($ytdComplete -and $ytdPrev -gt 0) {
            $ytdYoY = [math]::Round((($ytdCur - $ytdPrev) / $ytdPrev) * 100.0, 2)
        }

        # 12M history + 12M high check
        $rStart = [math]::Max(0, $revKeys.Count - 12)
        $max12 = 0.0
        for ($i = $rStart; $i -lt $revKeys.Count; $i++) {
            $k = $revKeys[$i]
            $v = $revMap[$k]
            if ($v -gt $max12) { $max12 = $v }
            $kp = $k.Split("-")
            $kyoy = "{0:D4}-{1:D2}" -f ([int]$kp[0] - 1), [int]$kp[1]
            $yoyVal = if ($revMap.ContainsKey($kyoy) -and $revMap[$kyoy] -gt 0) {
                [math]::Round((($v - $revMap[$kyoy]) / $revMap[$kyoy]) * 100.0, 2)
            } else { $null }
            $revHistory += [ordered]@{
                ym     = $k
                rev_bn = [math]::Round($v / 1e8, 2)
                yoy    = $yoyVal
            }
        }
        if ($curRev -ge $max12 -and $max12 -gt 0) { $isRev12MHigh = $true }
    }

    # --- E. Valuation (PER, PBR, Yield, 1Y PE Percentile) ---
    $per = $null; $pbr = $null; $divYield = $null; $peMin1Y = $null; $peMax1Y = $null; $pePct1Y = $null
    if ($pers.Count -gt 0) {
        $lastPer = $pers[-1]
        $per = if ([double]$lastPer.PER -gt 0) { [math]::Round([double]$lastPer.PER, 2) } else { $null }
        $pbr = if ([double]$lastPer.PBR -gt 0) { [math]::Round([double]$lastPer.PBR, 2) } else { $null }
        $divYield = [math]::Round([double]$lastPer.dividend_yield, 2)

        $validPes = @()
        foreach ($pr in $pers) {
            $pv = [double]$pr.PER
            if ($pv -gt 0 -and $pv -lt 250) { $validPes += $pv }
        }
        if ($validPes.Count -ge 20 -and $per -ne $null) {
            $sortedPes = @($validPes | Sort-Object)
            $peMin1Y = [math]::Round($sortedPes[0], 2)
            $peMax1Y = [math]::Round($sortedPes[-1], 2)
            $below = @($sortedPes | Where-Object { $_ -le $per }).Count
            $pePct1Y = [math]::Round(($below / $sortedPes.Count) * 100.0, 1)
        }
    }

    # --- F. Quarterly Financial Statements (三率 + EPS + 三率三升) ---
    $qMap = @{}
    foreach ($f in $fins) {
        $qd = $f.date
        if (-not $qMap.ContainsKey($qd)) { $qMap[$qd] = @{} }
        $qMap[$qd][$f.type] = [double]$f.value
    }
    $qDates = @($qMap.Keys | Sort-Object)
    $qHistory = @()
    foreach ($qd in $qDates) {
        $m = $qMap[$qd]
        $qRev = if ($m.ContainsKey("Revenue")) { $m["Revenue"] } else { $null }
        $qGp  = if ($m.ContainsKey("GrossProfit")) { $m["GrossProfit"] } else { $null }
        $qOp  = if ($m.ContainsKey("OperatingIncome")) { $m["OperatingIncome"] } else { $null }
        $qNi  = if ($m.ContainsKey("IncomeAfterTaxes")) { $m["IncomeAfterTaxes"] } else { $null }
        $qEps = if ($m.ContainsKey("EPS")) { $m["EPS"] } else { $null }
        if ($qRev -and $qRev -gt 0) {
            $gm = if ($qGp -ne $null) { [math]::Round(($qGp / $qRev) * 100.0, 2) } else { $null }
            $om = if ($qOp -ne $null) { [math]::Round(($qOp / $qRev) * 100.0, 2) } else { $null }
            $nm = if ($qNi -ne $null) { [math]::Round(($qNi / $qRev) * 100.0, 2) } else { $null }
            $qYear = $qd.Substring(0,4)
            $qMon  = [int]$qd.Substring(5,2)
            $qLabel = switch ($qMon) { 3 { "${qYear}Q1" } 6 { "${qYear}Q2" } 9 { "${qYear}Q3" } 12 { "${qYear}Q4" } default { $qd } }
            $qHistory += [ordered]@{
                date    = $qd
                quarter = $qLabel
                rev_bn  = [math]::Round($qRev / 1e8, 2)
                gm      = $gm
                om      = $om
                nm      = $nm
                eps     = Safe-Round $qEps 2
            }
        }
    }

    $latestQ = if ($qHistory.Count -gt 0) { $qHistory[-1] } else { $null }
    $prevQ   = if ($qHistory.Count -ge 2) { $qHistory[-2] } else { $null }
    $tripleUp = $false
    $gmQoQ = $null
    if ($latestQ -and $prevQ -and $latestQ.gm -ne $null -and $prevQ.gm -ne $null) {
        $gmQoQ = [math]::Round($latestQ.gm - $prevQ.gm, 2)
        if ($latestQ.gm -gt $prevQ.gm -and $latestQ.om -gt $prevQ.om -and $latestQ.nm -gt $prevQ.nm) {
            $tripleUp = $true
        }
    }
    # YTD EPS for latest year
    $ytdEps = $null
    $annualizedPE = $null
    if ($latestQ) {
        $curYr = $latestQ.date.Substring(0,4)
        $yrQs = @($qHistory | Where-Object { $_.date.StartsWith($curYr) -and $_.eps -ne $null })
        if ($yrQs.Count -gt 0) {
            $sumEps = 0.0
            foreach ($yq in $yrQs) { $sumEps += [double]$yq.eps }
            $ytdEps = [math]::Round($sumEps, 2)
        }
        # Run-rate Annualized P/E based on latest quarter x 4 (useful for hyper-growth CCL inflection!)
        if ($latestQ.eps -and [double]$latestQ.eps -gt 0 -and $close) {
            $annualizedPE = [math]::Round($close / ([double]$latestQ.eps * 4.0), 1)
        }
    }

    # --- G. Four-Factor Quantitative Scoring (Total 100) ---
    # 1. Fundamental Score (35)
    $sFund = 0.0
    if ($revYoY -ne $null) { $sFund += Clamp (($revYoY + 10.0) / 110.0 * 12.0) 0 12 }
    if ($revMoM -ne $null) { $sFund += Clamp (($revMoM + 5.0) / 15.0 * 5.0) 0 5 }
    if ($ytdYoY -ne $null) { $sFund += Clamp (($ytdYoY + 10.0) / 100.0 * 5.0) 0 5 }
    if ($latestQ -and $latestQ.gm -ne $null) { $sFund += Clamp (($latestQ.gm - 10.0) / 30.0 * 8.0) 0 8 }
    if ($tripleUp) { $sFund += 5.0 }
    elseif ($gmQoQ -ne $null -and $gmQoQ -gt 0) { $sFund += 2.5 }
    $sFund = [math]::Round((Clamp $sFund 0 35), 1)

    # 2. Valuation Score (20)
    $sVal = 8.0
    if ($annualizedPE -ne $null -and $annualizedPE -gt 0) {
        # Lower run-rate PE gets higher score (12x -> 12pts, 30x -> 6pts, 50x+ -> 2pts)
        $sVal = Clamp (16.0 - ($annualizedPE * 0.30)) 2 12
    } elseif ($per -ne $null -and $per -gt 0) {
        $sVal = Clamp (14.0 - ($per * 0.20)) 2 10
    }
    if ($pePct1Y -ne $null) {
        # Lower 1Y PE percentile = better margin of safety (0% -> 8pts, 100% -> 0pts)
        $sVal += Clamp ((100.0 - $pePct1Y) / 100.0 * 8.0) 0 8
    } else {
        $sVal += 4.0
    }
    $sVal = [math]::Round((Clamp $sVal 0 20), 1)

    # 3. Chips / Institutional Score (25)
    $sChip = 10.0
    if ($t5 -gt 0)   { $sChip += 4.5 } elseif ($t5 -lt 0) { $sChip -= 2.5 }
    if ($t20 -gt 0)  { $sChip += 3.0 } elseif ($t20 -lt 0) { $sChip -= 1.5 }
    if ($f5 -gt 0)   { $sChip += 3.5 } elseif ($f5 -lt 0) { $sChip -= 2.0 }
    if ($tot1 -gt 0) { $sChip += 2.0 }
    if ($marginChg5D -ne $null) {
        if ($marginChg5D -lt 0) { $sChip += 2.0 } # Margin cleansing
        elseif ($marginChg5D -gt 1500) { $sChip -= 2.0 }
    }
    $sChip = [math]::Round((Clamp $sChip 0 25), 1)

    # 4. Technical & Momentum Score (20)
    $sTech = 4.0
    if ($close -and $ma20 -and $close -ge $ma20)   { $sTech += 4.0 }
    if ($close -and $ma60 -and $close -ge $ma60)   { $sTech += 4.0 }
    if ($close -and $ma120 -and $close -ge $ma120) { $sTech += 2.0 }
    if ($rs20D -ne $null) {
        $sTech += Clamp (($rs20D + 15.0) / 30.0 * 6.0) 0 6
    }
    # Slight penalty for extreme overextension (>25% above MA60)
    if ($bias60 -ne $null -and $bias60 -gt 30) { $sTech -= 2.0 }
    $sTech = [math]::Round((Clamp $sTech 0 20), 1)

    $totalScore = [math]::Round($sFund + $sVal + $sChip + $sTech, 1)

    # Rating grade
    $grade = if ($totalScore -ge 78) { "A+ 強力關注" }
             elseif ($totalScore -ge 68) { "A 優質首選" }
             elseif ($totalScore -ge 58) { "B+ 逢回觀察" }
             elseif ($totalScore -ge 48) { "B 中性整理" }
             else { "C 弱勢觀望" }

    # Signal Tags
    $tags = @()
    if ($isRev12MHigh)                        { $tags += "營收創12月新高" }
    if ($revYoY -ne $null -and $revYoY -ge 80){ $tags += "營收YoY爆發" }
    if ($tripleUp)                            { $tags += "三率三升" }
    if ($latestQ -and $latestQ.gm -ge 34)     { $tags += "高毛利(>34%)" }
    if ($t5 -gt 0 -and $f5 -gt 0)             { $tags += "外資投信同買" }
    elseif ($t5 -gt 0)                        { $tags += "投信近5日承接" }
    elseif ($f5 -gt 0)                        { $tags += "外資近5日買超" }
    if ($marginChg5D -ne $null -and $marginChg5D -lt 0) { $tags += "融資減肥清洗" }
    if ($rs20D -ne $null -and $rs20D -gt 3)   { $tags += "強於大盤(RS+)" }
    if ($dd60 -ne $null -and $dd60 -le -15)   { $tags += "波段回檔>15%" }
    if ($annualizedPE -ne $null -and $annualizedPE -le 20) { $tags += "年化PE<20x" }

    $stockResults += [ordered]@{
        id           = $sid
        name         = $st.name
        market       = $st.market
        tier         = $st.tier
        role         = $st.role
        key_drivers  = $st.key_drivers
        trade_date   = if ($lastP) { $lastP.date } else { $null }
        price        = [ordered]@{
            close      = $close
            spread     = $spread
            change_pct = $chgPct
            vol_lots   = $volLots
            val_bn     = $valBn
            ma5        = $ma5
            ma20       = $ma20
            ma60       = $ma60
            ma120      = $ma120
            bias20_pct = $bias20
            bias60_pct = $bias60
            ret_5d     = $ret5D
            ret_20d    = $ret20D
            ret_60d    = $ret60D
            rs_20d     = $rs20D
            high_60d   = $high60
            dd_60d_pct = $dd60
            history_60d = $priceHistory
        }
        revenue      = [ordered]@{
            latest_ym    = $latestYm
            latest_bn    = $latestRevBn
            mom_pct      = $revMoM
            yoy_pct      = $revYoY
            ytd_bn       = $ytdRevBn
            ytd_yoy_pct  = $ytdYoY
            is_12m_high  = $isRev12MHigh
            history_12m  = $revHistory
        }
        financials   = [ordered]@{
            latest_quarter = if ($latestQ) { $latestQ.quarter } else { $null }
            gm_pct         = if ($latestQ) { $latestQ.gm } else { $null }
            gm_qoq_pp      = $gmQoQ
            om_pct         = if ($latestQ) { $latestQ.om } else { $null }
            nm_pct         = if ($latestQ) { $latestQ.nm } else { $null }
            q_eps          = if ($latestQ) { $latestQ.eps } else { $null }
            ytd_eps        = $ytdEps
            triple_up      = $tripleUp
            history_q      = @($qHistory | Select-Object -Last 6)
        }
        valuation    = [ordered]@{
            per            = $per
            annualized_pe  = $annualizedPE
            pbr            = $pbr
            div_yield_pct  = $divYield
            pe_min_1y      = $peMin1Y
            pe_max_1y      = $peMax1Y
            pe_pct_1y      = $pePct1Y
        }
        chips        = [ordered]@{
            latest_date   = if ($instDates.Count -gt 0) { $instDates[-1] } else { $null }
            foreign_1d    = $f1
            trust_1d      = $t1
            dealer_1d     = $d1
            total_1d      = $tot1
            foreign_5d    = $f5
            trust_5d      = $t5
            dealer_5d     = $d5
            total_5d      = $tot5
            foreign_20d   = $f20
            trust_20d     = $t20
            dealer_20d    = $d20
            total_20d     = $tot20
            margin_date   = $marginDate
            margin_bal    = $marginBal
            margin_chg_1d = $marginChg1D
            margin_chg_5d = $marginChg5D
            margin_usage  = $marginUsage
            short_bal     = $shortBal
            short_ratio   = $shortRatio
            history_20d   = $instHistory
        }
        scores       = [ordered]@{
            total       = $totalScore
            fundamental = $sFund
            valuation   = $sVal
            chips       = $sChip
            technical   = $sTech
            grade       = $grade
        }
        tags         = $tags
    }
}

# Sort by total score descending and assign rank
$sortedStocks = @($stockResults | Sort-Object { $_.scores.total } -Descending)
for ($i = 0; $i -lt $sortedStocks.Count; $i++) {
    $sortedStocks[$i]["rank"] = $i + 1
}

# Tier summaries
$tiers = @("CCL核心", "上游材料", "下游AIPCB")
$tierSummary = @()
foreach ($tr in $tiers) {
    $sub = @($sortedStocks | Where-Object { $_.tier -eq $tr })
    if ($sub.Count -gt 0) {
        $avgScore = [math]::Round(($sub | ForEach-Object { $_.scores.total } | Measure-Object -Average).Average, 1)
        $avgYoY   = [math]::Round((($sub | Where-Object { $_.revenue.yoy_pct -ne $null } | ForEach-Object { $_.revenue.yoy_pct } | Measure-Object -Average).Average), 1)
        $avgGm    = [math]::Round((($sub | Where-Object { $_.financials.gm_pct -ne $null } | ForEach-Object { $_.financials.gm_pct } | Measure-Object -Average).Average), 1)
        $avgChg   = [math]::Round(($sub | ForEach-Object { $_.price.change_pct } | Measure-Object -Average).Average, 2)
        $tierSummary += [ordered]@{
            tier      = $tr
            count     = $sub.Count
            avg_score = $avgScore
            avg_yoy   = $avgYoY
            avg_gm    = $avgGm
            avg_chg   = $avgChg
            leader    = "$($sub[0].id) $($sub[0].name)"
        }
    }
}

$payload = [ordered]@{
    meta = [ordered]@{
        project_name  = $config.project_name
        generated_at  = $now.ToString("yyyy-MM-dd HH:mm:ss")
        data_date     = $taiexSummary.date
        stock_count   = $sortedStocks.Count
        scoring_model = [ordered]@{
            fundamental_max = 35
            valuation_max   = 20
            chips_max       = 25
            technical_max   = 20
        }
    }
    benchmark      = $taiexSummary
    strong_sectors = $strongSectors
    tier_summary   = $tierSummary
    stocks         = $sortedStocks
}

# Write JSON & JS
$jsonStr = $payload | ConvertTo-Json -Depth 8
$jsonOut = Join-Path $DataDir "ccl_dashboard_data.json"
$jsOut   = Join-Path $DataDir "ccl_dashboard_data.js"
Write-Utf8File $jsonOut $jsonStr $false
Write-Utf8File $jsOut ("window.CCL_DASHBOARD_DATA = " + $jsonStr + ";`n") $false

# Write Excel-friendly CSV (UTF-8 BOM)
$csvLines = @("排名,代號,名稱,層級,交易日,收盤價,漲跌幅%,月營收月份,月營收(億),月增MoM%,年增YoY%,最新季,毛利率%,營益率%,單季EPS,累計EPS,三率三升,TTM_PE,年化PE,PE一年分位%,外資5日(張),投信5日(張),三大法人5日(張),融資5日增減(張),20日RS%,60日回檔%,基本面(35),估值(20),籌碼(25),技術(20),總分(100),評等,關鍵訊號")
foreach ($s in $sortedStocks) {
    $tagText = ($s.tags -join " | ")
    $csvLines += ('{0},{1},"{2}","{3}",{4},{5},{6},{7},{8},{9},{10},{11},{12},{13},{14},{15},{16},{17},{18},{19},{20},{21},{22},{23},{24},{25},{26},{27},{28},{29},{30},"{31}","{32}"' -f `
        $s.rank, $s.id, $s.name, $s.tier, $s.trade_date, $s.price.close, $s.price.change_pct, `
        $s.revenue.latest_ym, $s.revenue.latest_bn, $s.revenue.mom_pct, $s.revenue.yoy_pct, `
        $s.financials.latest_quarter, $s.financials.gm_pct, $s.financials.om_pct, $s.financials.q_eps, $s.financials.ytd_eps, $s.financials.triple_up, `
        $s.valuation.per, $s.valuation.annualized_pe, $s.valuation.pe_pct_1y, `
        $s.chips.foreign_5d, $s.chips.trust_5d, $s.chips.total_5d, $s.chips.margin_chg_5d, `
        $s.price.rs_20d, $s.price.dd_60d_pct, `
        $s.scores.fundamental, $s.scores.valuation, $s.scores.chips, $s.scores.technical, $s.scores.total, $s.scores.grade, $tagText)
}
$csvOut = Join-Path $DataDir "ccl_screener_latest.csv"
Write-Utf8File $csvOut ($csvLines -join "`r`n") $true

Write-Host ""
Write-Host "=== 篩選排行結果 (Top 12) ===" -ForegroundColor Cyan
$sortedStocks | ForEach-Object {
    $line = ("#{0,-2} {1} {2,-6} [{3,-6}] 收盤:{4,7} ({5,6}%) | 營收YoY:{6,6}% | 毛利:{7,5}% | 年化PE:{8,5} | 法人5D:{9,7} | 總分:{10,5} ({11})" -f `
        $_.rank, $_.id, $_.name, $_.tier, $_.price.close, $_.price.change_pct, $_.revenue.yoy_pct, $_.financials.gm_pct, $_.valuation.annualized_pe, $_.chips.total_5d, $_.scores.total, $_.scores.grade)
    Write-Host $line
}
Write-Host ""
Write-Host "已輸出:" -ForegroundColor Green
Write-Host "  JSON: $jsonOut"
Write-Host "  JS:   $jsOut"
Write-Host "  CSV:  $csvOut"
