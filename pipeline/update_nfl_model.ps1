<#
.SYNOPSIS
    Automated Weekly NFL Prediction Model Pipeline (Zero-Dependency Windows PowerShell)
.DESCRIPTION
    1. Fetches fresh nflverse games.csv, starting-QB adjustments (qb_adjust.csv), and weekly team EPA stats
       (stats_team_week_YYYY.csv; historical seasons cached locally after first download)
    2. Optionally fetches live consensus US sportsbook odds from The Odds API (-FetchOdds)
    3. Computes point-in-time iterative power ratings (HFA, K, Carryover, SOS, Week-1 market pull)
       PLUS opponent-adjusted Pass EPA/play & Total EPA/play efficiency adjustments (from research/cand_results.csv)
    4. Exports data/dashboard_data.json, data/dashboard_data.js, data/predictions_current_week.csv,
       data/power_ratings.csv, and a timestamped weekly snapshot in data/snapshots/
.EXAMPLE
    .\pipeline\update_nfl_model.ps1
    .\pipeline\update_nfl_model.ps1 -FetchOdds
#>
[CmdletBinding()]
param(
    [switch]$FetchOdds,
    [double]$HFA = 1.5,
    [double]$ShrinkK = 12.0,
    [double]$Carryover = 0.60,
    [int]$SOS = 1,
    [double]$PreseasonPull = 0.75,
    [double]$MarginSD = 10.0,
    [double]$EpaShrinkK = 6.0,
    [double]$EpaCarry = 0.50,
    [double]$CoefPassEpa = 7.85,
    [double]$CoefTotalEpa = 12.49,
    [int]$FirstSeason = 2016,
    [string]$ProjectRoot = ""
)

$ErrorActionPreference = "Stop"
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not $ProjectRoot) { $ProjectRoot = Split-Path -Parent $PSScriptRoot }
$DataDir      = Join-Path $ProjectRoot "data"
$SnapDir      = Join-Path $DataDir "snapshots"
$CacheDir     = Join-Path $DataDir "cache"
$WorkbookPath = Join-Path $ProjectRoot "NFL Model - Rebuild v2 (model vs odds).xlsx"
$LocalCfgPath = Join-Path $PSScriptRoot "config.local.json"
New-Item -ItemType Directory -Force -Path $DataDir, $SnapDir, $CacheDir | Out-Null

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "  NFL Prediction Model - Enhanced Weekly Pipeline (EPA + QB)" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "Project root: $ProjectRoot"

$TeamAlias = @{ "STL"="LA"; "LAR"="LA"; "SD"="LAC"; "OAK"="LV"; "LAS"="LV"; "HST"="HOU"; "AZ"="ARI" }
$FullNameToAbbr = @{
    "Arizona Cardinals"="ARI"; "Atlanta Falcons"="ATL"; "Baltimore Ravens"="BAL"; "Buffalo Bills"="BUF"
    "Carolina Panthers"="CAR"; "Chicago Bears"="CHI"; "Cincinnati Bengals"="CIN"; "Cleveland Browns"="CLE"
    "Dallas Cowboys"="DAL"; "Denver Broncos"="DEN"; "Detroit Lions"="DET"; "Green Bay Packers"="GB"
    "Houston Texans"="HOU"; "Indianapolis Colts"="IND"; "Jacksonville Jaguars"="JAX"; "Kansas City Chiefs"="KC"
    "Los Angeles Rams"="LA"; "Los Angeles Chargers"="LAC"; "Las Vegas Raiders"="LV"; "Miami Dolphins"="MIA"
    "Minnesota Vikings"="MIN"; "New England Patriots"="NE"; "New Orleans Saints"="NO"; "New York Giants"="NYG"
    "New York Jets"="NYJ"; "Philadelphia Eagles"="PHI"; "Pittsburgh Steelers"="PIT"; "Seattle Seahawks"="SEA"
    "San Francisco 49ers"="SF"; "Tampa Bay Buccaneers"="TB"; "Tennessee Titans"="TEN"; "Washington Commanders"="WAS"
}

function Norm-Team([string]$t) {
    if (-not $t) { return $null }
    $tr = $t.Trim()
    if ($FullNameToAbbr.ContainsKey($tr)) { return $FullNameToAbbr[$tr] }
    $u = $tr.ToUpper()
    if ($TeamAlias.ContainsKey($u)) { return $TeamAlias[$u] }
    return $u
}

function Parse-Num($v) {
    if ($null -eq $v) { return $null }
    $s = "$v".Trim()
    if ($s -eq "" -or $s -eq "NA" -or $s -eq "NaN") { return $null }
    $out = 0.0
    if ([double]::TryParse($s, [Globalization.NumberStyles]::Any, [Globalization.CultureInfo]::InvariantCulture, [ref]$out)) { return $out }
    return $null
}

function Parse-NumOrZero($v) {
    $n = Parse-Num $v
    if ($null -eq $n) { return 0.0 }
    return [double]$n
}

function Norm-Cdf([double]$z) {
    $t = 1.0 / (1.0 + 0.2316419 * [Math]::Abs($z))
    $d = 0.3989423 * [Math]::Exp(-$z * $z / 2.0)
    $p = $d * $t * (0.3193815 + $t * (-0.3565638 + $t * (1.781478 + $t * (-1.821256 + $t * 1.330274))))
    if ($z -gt 0) { return 1.0 - $p } else { return $p }
}

function Implied-Prob($ml) {
    if ($null -eq $ml) { return $null }
    $m = [double]$ml
    if ($m -lt 0) { return -$m / (-$m + 100.0) } else { return 100.0 / ($m + 100.0) }
}

# --- 1. Fetch nflverse games.csv & qb_adjust.csv ---
$GamesUrl   = "https://raw.githubusercontent.com/nflverse/nfldata/master/data/games.csv"
$QbUrl      = "https://raw.githubusercontent.com/moistmail/nfl-dashboard/main/qb_adjust.csv"
$GamesCache = Join-Path $CacheDir "games.csv"
$QbCache    = Join-Path $CacheDir "qb_adjust.csv"

Write-Host "`n[1/5] Downloading latest nflverse games.csv & qb_adjust.csv..." -ForegroundColor Yellow
try {
    Invoke-WebRequest -Uri $GamesUrl -OutFile $GamesCache -UseBasicParsing -TimeoutSec 30
    Write-Host "  Downloaded games.csv ($([Math]::Round((Get-Item $GamesCache).Length / 1KB, 1)) KB)" -ForegroundColor Green
} catch {
    if (Test-Path $GamesCache) { Write-Warning "Using cached games.csv ($($_.Exception.Message))." }
    else { throw $_ }
}
try {
    Invoke-WebRequest -Uri $QbUrl -OutFile $QbCache -UseBasicParsing -TimeoutSec 20
    Write-Host "  Downloaded qb_adjust.csv ($([Math]::Round((Get-Item $QbCache).Length / 1KB, 1)) KB)" -ForegroundColor Green
} catch {
    Write-Warning "Could not refresh qb_adjust.csv ($($_.Exception.Message))."
}

$rawGames = Import-Csv $GamesCache
$qbMap = @{}
if (Test-Path $QbCache) {
    foreach ($r in (Import-Csv $QbCache)) {
        if ($r.game_id) {
            $qbMap[$r.game_id] = [ordered]@{
                s  = Parse-NumOrZero $r.adj_spread
                t  = Parse-NumOrZero $r.adj_total
                hq = $r.home_qb
                aq = $r.away_qb
                hd = Parse-NumOrZero $r.home_delta
                ad = Parse-NumOrZero $r.away_delta
            }
        }
    }
    Write-Host "  Loaded $($qbMap.Count) QB starter adjustments"
}

$completedSeasons = $rawGames | Where-Object { $_.home_score -ne "" } | ForEach-Object { [int]$_.season }
$currentSeason = ($completedSeasons | Measure-Object -Maximum).Maximum
$todayStr = (Get-Date).ToString("yyyy-MM-dd")
if ($rawGames | Where-Object { [int]$_.season -eq ($currentSeason + 1) -and $_.gameday -le $todayStr }) { $currentSeason++ }
Write-Host "  Active NFL season: $currentSeason (loading $($FirstSeason - 1)..$currentSeason)"

$games = New-Object System.Collections.Generic.List[object]
foreach ($r in $rawGames) {
    $yr = [int]$r.season
    if ($yr -lt ($FirstSeason - 1) -or $yr -gt $currentSeason) { continue }
    $homeTm = Norm-Team $r.home_team
    $awayTm = Norm-Team $r.away_team
    $games.Add([ordered]@{
        id     = $r.game_id
        season = $yr
        week   = [int]$r.week
        type   = $r.game_type
        day    = $r.gameday
        time   = $r.gametime
        away   = $awayTm
        home   = $homeTm
        as     = Parse-Num $r.away_score
        hs     = Parse-Num $r.home_score
        loc    = $r.location
        sl     = Parse-Num $r.spread_line
        tl     = Parse-Num $r.total_line
        aml    = Parse-Num $r.away_moneyline
        hml    = Parse-Num $r.home_moneyline
        roof   = $r.roof
        temp   = Parse-Num $r.temp
        wind   = Parse-Num $r.wind
        live_hwp = $null
        odds_source = $(if ((Parse-Num $r.spread_line) -ne $null) { "nflverse" } else { "none" })
        epa_s  = 0.0
        epa_t  = 0.0
    })
}

# --- 2. Download & Compute Point-in-Time Opponent-Adjusted Team EPA (Pass EPA + Total EPA) ---
Write-Host "`n[2/5] Fetching nflverse weekly team EPA stats & computing point-in-time efficiency..." -ForegroundColor Yellow
$epaBySeason = @{}
$epaLoadedYears = 0
for ($yr = ($FirstSeason - 1); $yr -le $currentSeason; $yr++) {
    $f = Join-Path $CacheDir "stats_team_week_$yr.csv"
    $u = "https://github.com/nflverse/nflverse-data/releases/download/stats_team/stats_team_week_$yr.csv"
    $needFetch = ($yr -eq $currentSeason) -or (-not (Test-Path $f))
    if ($needFetch) {
        try {
            Invoke-WebRequest -Uri $u -OutFile $f -UseBasicParsing -TimeoutSec 25
        } catch {
            if (-not (Test-Path $f)) { Write-Warning "  Skipping EPA for $yr ($($_.Exception.Message))"; continue }
        }
    }
    if (Test-Path $f) {
        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($r in (Import-Csv $f)) {
            if ($r.season_type -ne "REG") { continue }
            $tm = Norm-Team $r.team
            $op = Norm-Team $r.opponent_team
            $pPlays = (Parse-NumOrZero $r.attempts) + (Parse-NumOrZero $r.sacks_suffered)
            $rPlays = Parse-NumOrZero $r.carries
            $totPlays = $pPlays + $rPlays
            if ($totPlays -le 0) { continue }
            $pEpa = Parse-NumOrZero $r.passing_epa
            $rEpa = Parse-NumOrZero $r.rushing_epa
            $pepp = if ($pPlays -gt 0) { $pEpa / $pPlays } else { 0.0 }
            $epp  = ($pEpa + $rEpa) / $totPlays
            $rows.Add([PSCustomObject]@{
                wk = [int]$r.week; tm = $tm; op = $op; pepp = $pepp; epp = $epp
            })
        }
        $epaBySeason[$yr] = $rows
        $epaLoadedYears++
    }
}
Write-Host "  Loaded weekly EPA stats for $epaLoadedYears seasons (historical seasons cached in data/cache/)" -ForegroundColor Green

# Compute prior-season league-centered team means
$epaPrior = @{}
$epaLg = @{}
foreach ($yr in ($epaBySeason.Keys | Sort-Object)) {
    $rows = $epaBySeason[$yr]
    if (-not $rows -or $rows.Count -eq 0) { continue }
    $lgEpp  = (($rows | ForEach-Object { $_.epp }) | Measure-Object -Average).Average
    $lgPepp = (($rows | ForEach-Object { $_.pepp }) | Measure-Object -Average).Average
    $epaLg[$yr] = @{ epp=$lgEpp; pepp=$lgPepp }
    $oMap = @{}; $dMap = @{}
    foreach ($g in ($rows | Group-Object tm)) {
        $oMap[$g.Name] = @{
            epp  = ((($g.Group | ForEach-Object { $_.epp }) | Measure-Object -Average).Average - $lgEpp)
            pepp = ((($g.Group | ForEach-Object { $_.pepp }) | Measure-Object -Average).Average - $lgPepp)
        }
    }
    foreach ($g in ($rows | Group-Object op)) {
        $dMap[$g.Name] = @{
            epp  = ((($g.Group | ForEach-Object { $_.epp }) | Measure-Object -Average).Average - $lgEpp)
            pepp = ((($g.Group | ForEach-Object { $_.pepp }) | Measure-Object -Average).Average - $lgPepp)
        }
    }
    $epaPrior[$yr] = @{ o=$oMap; d=$dMap }
}

# Build point-in-time opponent-adjusted EPA for every (season, week, team) and attach epa_s / epa_t to every game
$latestTeamEpa = @{}
$pitEpaCache = @{}
$gamesBySeason = $games | Group-Object { $_.season }
foreach ($sg in $gamesBySeason) {
    $yr = [int]$sg.Name
    if ($yr -lt $FirstSeason) { continue }
    $curEpaRows = if ($epaBySeason.ContainsKey($yr)) { $epaBySeason[$yr] } else { @() }
    $prevPrior  = if ($epaPrior.ContainsKey($yr - 1)) { $epaPrior[$yr - 1] } else { @{ o=@{}; d=@{} } }
    $prevLg     = if ($epaLg.ContainsKey($yr - 1)) { $epaLg[$yr - 1] } else { @{ epp=0.0; pepp=0.0 } }
    $yrTeams    = @($sg.Group | ForEach-Object { $_.home; $_.away } | Sort-Object -Unique)
    $yrWeeks    = @($sg.Group | ForEach-Object { $_.week } | Sort-Object -Unique)

    foreach ($wk in ($yrWeeks + 99)) {
        $past = @($curEpaRows | Where-Object { $_.wk -lt $wk })
        $baseEpp  = if ($past.Count -gt 0) { (($past | ForEach-Object { $_.epp }) | Measure-Object -Average).Average } else { $prevLg.epp }
        $basePepp = if ($past.Count -gt 0) { (($past | ForEach-Object { $_.pepp }) | Measure-Object -Average).Average } else { $prevLg.pepp }

        $oRaw = @{}; $dRaw = @{}; $opps = @{}
        foreach ($tm in $yrTeams) {
            $oRows = @($past | Where-Object { $_.tm -eq $tm })
            $dRows = @($past | Where-Object { $_.op -eq $tm })
            $nO = $oRows.Count; $nD = $dRows.Count
            $oSumE = 0.0; $oSumP = 0.0; $oppList = New-Object System.Collections.Generic.List[string]
            foreach ($r in $oRows) { $oSumE += ($r.epp - $baseEpp); $oSumP += ($r.pepp - $basePepp); $oppList.Add($r.op) }
            $dSumE = 0.0; $dSumP = 0.0
            foreach ($r in $dRows) { $dSumE += ($r.epp - $baseEpp); $dSumP += ($r.pepp - $basePepp) }
            $poE = if ($prevPrior.o.ContainsKey($tm)) { $prevPrior.o[$tm].epp } else { 0.0 }
            $poP = if ($prevPrior.o.ContainsKey($tm)) { $prevPrior.o[$tm].pepp } else { 0.0 }
            $pdE = if ($prevPrior.d.ContainsKey($tm)) { $prevPrior.d[$tm].epp } else { 0.0 }
            $pdP = if ($prevPrior.d.ContainsKey($tm)) { $prevPrior.d[$tm].pepp } else { 0.0 }
            $oRaw[$tm] = @{ epp=($oSumE + $EpaShrinkK * $EpaCarry * $poE)/($nO + $EpaShrinkK); pepp=($oSumP + $EpaShrinkK * $EpaCarry * $poP)/($nO + $EpaShrinkK) }
            $dRaw[$tm] = @{ epp=($dSumE + $EpaShrinkK * $EpaCarry * $pdE)/($nD + $EpaShrinkK); pepp=($dSumP + $EpaShrinkK * $EpaCarry * $pdP)/($nD + $EpaShrinkK) }
            $opps[$tm] = $oppList
        }

        # 1-pass opponent adjustment (matches research/cands.py)
        $adj = @{}
        foreach ($tm in $yrTeams) {
            $ol = $opps[$tm]
            $oppD = 0.0; $oppO = 0.0; $oppDP = 0.0
            if ($ol.Count -gt 0) {
                foreach ($op in $ol) {
                    if ($dRaw.ContainsKey($op)) { $oppD += $dRaw[$op].epp; $oppDP += $dRaw[$op].pepp }
                    if ($oRaw.ContainsKey($op)) { $oppO += $oRaw[$op].epp }
                }
                $oppD /= $ol.Count; $oppO /= $ol.Count; $oppDP /= $ol.Count
            }
            $oAdj  = $oRaw[$tm].epp - $oppD
            $dAdj  = $dRaw[$tm].epp - $oppO
            $oPAdj = $oRaw[$tm].pepp - $oppDP
            $adj[$tm] = [ordered]@{
                o_adj  = [Math]::Round($oAdj, 4)
                d_adj  = [Math]::Round($dAdj, 4)
                o_padj = [Math]::Round($oPAdj, 4)
                net    = [Math]::Round($oAdj - $dAdj, 4)
            }
        }
        if ($wk -eq 99) {
            if ($yr -eq $currentSeason) { $latestTeamEpa = $adj }
        } else {
            $pitEpaCache["$yr|$wk"] = $adj
        }
    }

    # Attach point-in-time EPA adjustments to every game in this season
    foreach ($g in $sg.Group) {
        $key = "$($g.season)|$($g.week)"
        if ($pitEpaCache.ContainsKey($key)) {
            $st = $pitEpaCache[$key]
            if ($st.ContainsKey($g.home) -and $st.ContainsKey($g.away)) {
                $hE = $st[$g.home]; $aE = $st[$g.away]
                $passDiff = ($hE.o_padj - $aE.d_adj) - ($aE.o_padj - $hE.d_adj)
                $epaTot   = $hE.o_adj + $aE.o_adj + $hE.d_adj + $aE.d_adj
                $g.epa_s  = [Math]::Round($CoefPassEpa * $passDiff, 3)
                $g.epa_t  = [Math]::Round($CoefTotalEpa * $epaTot, 3)
            }
        }
    }
}
Write-Host "  Computed point-in-time opponent-adjusted Pass EPA & Total EPA across all loaded seasons" -ForegroundColor Green

# --- 3. Optional Live Odds from The Odds API ---
$oddsMeta = [ordered]@{ fetched = $false; retrieved_at = $null; credits_remaining = $null; matched = 0 }
if ($FetchOdds) {
    Write-Host "`n[3/5] Fetching live consensus odds from The Odds API..." -ForegroundColor Yellow
    $apiKey = $env:ODDS_API_KEY
    if (-not $apiKey -and (Test-Path $LocalCfgPath)) {
        try { $apiKey = (Get-Content $LocalCfgPath -Raw | ConvertFrom-Json).odds_api_key } catch {}
    }
    if (-not $apiKey -and (Test-Path $WorkbookPath)) {
        try {
            $wbZip = [IO.Compression.ZipFile]::OpenRead($WorkbookPath)
            $ssE = $wbZip.GetEntry("xl/sharedStrings.xml")
            $sr = New-Object IO.StreamReader($ssE.Open()); [xml]$ssX = $sr.ReadToEnd(); $sr.Close()
            $ssArr = @($ssX.sst.si | ForEach-Object { $_.InnerText })
            $shE = $wbZip.GetEntry("xl/worksheets/sheet2.xml")
            $sr2 = New-Object IO.StreamReader($shE.Open()); [xml]$shX = $sr2.ReadToEnd(); $sr2.Close()
            $c36 = $shX.worksheet.sheetData.row | Where-Object { $_.r -eq "36" } | ForEach-Object { $_.c } | Where-Object { $_.r -eq "C36" }
            if ($c36 -and $c36.t -eq "s") { $apiKey = $ssArr[[int]$c36.v] }
            $wbZip.Dispose()
        } catch {}
    }
    if ($apiKey) {
        try {
            $uri = "https://api.the-odds-api.com/v4/sports/americanfootball_nfl/odds/?apiKey=$apiKey&regions=us&markets=h2h,spreads,totals&oddsFormat=american"
            $resp = Invoke-WebRequest -Uri $uri -UseBasicParsing -TimeoutSec 25
            $oddsData = $resp.Content | ConvertFrom-Json
            $rem = $resp.Headers["x-requests-remaining"]
            $oddsMeta.fetched = $true
            $oddsMeta.retrieved_at = (Get-Date).ToString("yyyy-MM-dd HH:mm")
            $oddsMeta.credits_remaining = if ($rem) { [int]$rem } else { $null }
            $curSeasonGames = $games | Where-Object { $_.season -eq $currentSeason }
            $matchedCount = 0
            foreach ($og in $oddsData) {
                $ha = Norm-Team $og.home_team; $aa = Norm-Team $og.away_team
                $koDate = ([datetime]$og.commence_time).ToLocalTime().Date
                $match = $curSeasonGames | Where-Object {
                    $gd = [datetime]$_.day
                    [Math]::Abs(($gd - $koDate).Days) -le 1 -and (($_.home -eq $ha -and $_.away -eq $aa) -or ($_.home -eq $aa -and $_.away -eq $ha))
                } | Select-Object -First 1
                if (-not $match) { continue }
                $flipped = ($match.home -eq $aa)
                $spreads = @(); $totals = @(); $hprobs = @()
                foreach ($bk in $og.bookmakers) {
                    $spMkt = $bk.markets | Where-Object { $_.key -eq "spreads" } | Select-Object -First 1
                    if ($spMkt) {
                        $ho = $spMkt.outcomes | Where-Object { $_.name -eq $og.home_team } | Select-Object -First 1
                        if ($ho -and $null -ne $ho.point) {
                            $mgn = -[double]$ho.point; if ($flipped) { $mgn = -$mgn }; $spreads += $mgn
                        }
                    }
                    $totMkt = $bk.markets | Where-Object { $_.key -eq "totals" } | Select-Object -First 1
                    if ($totMkt) {
                        $ov = $totMkt.outcomes | Where-Object { $_.name -eq "Over" } | Select-Object -First 1
                        if ($ov -and $null -ne $ov.point) { $totals += [double]$ov.point }
                    }
                    $h2h = $bk.markets | Where-Object { $_.key -eq "h2h" } | Select-Object -First 1
                    if ($h2h) {
                        $hm = $h2h.outcomes | Where-Object { $_.name -eq $og.home_team } | Select-Object -First 1
                        $am = $h2h.outcomes | Where-Object { $_.name -eq $og.away_team } | Select-Object -First 1
                        if ($hm -and $am) {
                            $ph = Implied-Prob $hm.price; $pa = Implied-Prob $am.price
                            $hp = $ph / ($ph + $pa); if ($flipped) { $hp = 1.0 - $hp }; $hprobs += $hp
                        }
                    }
                }
                if ($spreads.Count -gt 0 -and $null -eq $match.hs) { $match.sl = [Math]::Round(($spreads | Measure-Object -Average).Average, 2) }
                if ($totals.Count -gt 0 -and $null -eq $match.hs)  { $match.tl = [Math]::Round(($totals | Measure-Object -Average).Average, 2) }
                if ($hprobs.Count -gt 0 -and $null -eq $match.hs)  { $match.live_hwp = [Math]::Round(($hprobs | Measure-Object -Average).Average, 4) }
                if ($null -eq $match.hs) { $match.odds_source = "The Odds API ($($og.bookmakers.Count) books)" }
                $matchedCount++
            }
            $oddsMeta.matched = $matchedCount
            Write-Host "  Matched live odds for $matchedCount games (credits remaining: $($oddsMeta.credits_remaining))" -ForegroundColor Green
        } catch {
            Write-Warning "The Odds API failed: $($_.Exception.Message). Using nflverse lines."
        }
    } else { Write-Warning "No Odds API key found. Using nflverse lines." }
} else {
    Write-Host "`n[3/5] Skipping live Odds API pull (pass -FetchOdds to pull live US consensus; 3 credits)." -ForegroundColor DarkGray
}

# --- 4. Run Iterative Power Rating Engine & Export Current Week CSVs ---
Write-Host "`n[4/5] Running power rating engine (HFA=$HFA, K=$ShrinkK, Carry=$($Carryover*100)%, Pull=$PreseasonPull) + EPA + QB..." -ForegroundColor Yellow

function Invoke-Rate($gameList, [string[]]$teams, [double[]]$mP, [double[]]$mO, [double[]]$mD, [double]$lgDefault) {
    $n = $teams.Count
    $idx = @{}; for ($i = 0; $i -lt $n; $i++) { $idx[$teams[$i]] = $i }
    $done = @($gameList | Where-Object { $null -ne $_.hs -and $null -ne $_.as })
    $lg = if ($done.Count -gt 0) {
        $sumPts = 0.0; foreach ($x in $done) { $sumPts += ($x.hs + $x.as) }; $sumPts / (2.0 * $done.Count)
    } else { $lgDefault }

    $GP = New-Object double[] $n; $AdjMgn = New-Object double[] $n
    $PF = New-Object double[] $n; $PA = New-Object double[] $n
    $W  = New-Object int[] $n; $L = New-Object int[] $n; $T = New-Object int[] $n
    $opp = New-Object object[] $n
    for ($i = 0; $i -lt $n; $i++) { $opp[$i] = New-Object System.Collections.Generic.List[int] }

    foreach ($x in $done) {
        if (-not $idx.ContainsKey($x.home) -or -not $idx.ContainsKey($x.away)) { continue }
        $hi = $idx[$x.home]; $ai = $idx[$x.away]
        $m = $x.hs - $x.as; $hf = if ($x.loc -eq "Home") { 1.0 } else { 0.0 }
        $GP[$hi]++; $GP[$ai]++
        $AdjMgn[$hi] += ($m - $HFA * $hf); $AdjMgn[$ai] += (-$m + $HFA * $hf)
        $PF[$hi] += ($x.hs - $lg); $PA[$hi] += ($x.as - $lg)
        $PF[$ai] += ($x.as - $lg); $PA[$ai] += ($x.hs - $lg)
        $opp[$hi].Add($ai); $opp[$ai].Add($hi)
        if ($m -gt 0) { $W[$hi]++; $L[$ai]++ } elseif ($m -lt 0) { $W[$ai]++; $L[$hi]++ } else { $T[$hi]++; $T[$ai]++ }
    }

    $R = [double[]]$mP.Clone(); $O = [double[]]$mO.Clone(); $D = [double[]]$mD.Clone()
    for ($it = 0; $it -lt 25; $it++) {
        $R2 = New-Object double[] $n; $O2 = New-Object double[] $n; $D2 = New-Object double[] $n
        for ($i = 0; $i -lt $n; $i++) {
            $den = $GP[$i] + $ShrinkK
            if ($den -eq 0) { continue }
            $sr = 0.0; $sd = 0.0; $so = 0.0
            foreach ($j in $opp[$i]) { $sr += $R[$j]; $sd += $D[$j]; $so += $O[$j] }
            $R2[$i] = ($AdjMgn[$i] + $SOS * $sr + $ShrinkK * $mP[$i]) / $den
            $O2[$i] = ($PF[$i] - $SOS * $sd + $ShrinkK * $mO[$i]) / $den
            $D2[$i] = ($PA[$i] - $SOS * $so + $ShrinkK * $mD[$i]) / $den
        }
        $R = $R2; $O = $O2; $D = $D2
    }
    return [ordered]@{ R=$R; O=$O; D=$D; lg=$lg; GP=$GP; W=$W; L=$L; T=$T; idx=$idx }
}

$curGames  = @($games | Where-Object { $_.season -eq $currentSeason })
$prevGames = @($games | Where-Object { $_.season -eq ($currentSeason - 1) })
$teams = @($curGames | ForEach-Object { $_.home; $_.away } | Sort-Object -Unique)
$zero = New-Object double[] $teams.Count
$prior = Invoke-Rate $prevGames $teams $zero $zero $zero 22.0
$mP = [double[]]($prior.R | ForEach-Object { $Carryover * $_ })
$mO = [double[]]($prior.O | ForEach-Object { $Carryover * $_ })
$mD = [double[]]($prior.D | ForEach-Object { $Carryover * $_ })

if ($PreseasonPull -gt 0) {
    $ix0 = @{}; for ($i=0; $i -lt $teams.Count; $i++) { $ix0[$teams[$i]] = $i }
    $w1 = ($curGames | ForEach-Object { $_.week } | Measure-Object -Minimum).Minimum
    foreach ($x in ($curGames | Where-Object { $_.week -eq $w1 -and $null -ne $_.sl })) {
        $hi = $ix0[$x.home]; $ai = $ix0[$x.away]
        $hf = if ($x.loc -eq "Home") { 1.0 } else { 0.0 }
        $e = ($x.sl - $HFA * $hf) - ($mP[$hi] - $mP[$ai])
        $mP[$hi] += $PreseasonPull * $e / 2.0; $mP[$ai] -= $PreseasonPull * $e / 2.0
        if ($null -ne $x.tl) {
            $f = $x.tl - (2.0 * $prior.lg + $mO[$hi] + $mO[$ai] + $mD[$hi] + $mD[$ai])
            $mO[$hi] += $PreseasonPull * $f / 4.0; $mO[$ai] += $PreseasonPull * $f / 4.0
            $mD[$hi] += $PreseasonPull * $f / 4.0; $mD[$ai] += $PreseasonPull * $f / 4.0
        }
    }
}

$openWeeks = @($curGames | Where-Object { $null -eq $_.hs } | ForEach-Object { $_.week })
$allWeeks  = @($curGames | ForEach-Object { $_.week } | Sort-Object -Unique)
$nextWeek  = if ($openWeeks.Count -gt 0) { ($openWeeks | Measure-Object -Minimum).Minimum } else { $allWeeks[-1] }
$nextRtg   = Invoke-Rate @($curGames | Where-Object { $_.week -lt $nextWeek }) $teams $mP $mO $mD $prior.lg
$latestRtg = Invoke-Rate $curGames $teams $mP $mO $mD $prior.lg

$ratingsRows = for ($i = 0; $i -lt $teams.Count; $i++) {
    $tm = $teams[$i]
    $te = if ($latestTeamEpa.ContainsKey($tm)) { $latestTeamEpa[$tm] } else { @{ o_padj=0; net=0; o_adj=0; d_adj=0 } }
    [PSCustomObject]@{
        Team    = $tm; W = $latestRtg.W[$i]; L = $latestRtg.L[$i]; T = $latestRtg.T[$i]; GP = [int]$latestRtg.GP[$i]
        Power   = [Math]::Round($latestRtg.R[$i], 2)
        Off     = [Math]::Round($latestRtg.O[$i], 2)
        Def     = [Math]::Round($latestRtg.D[$i], 2)
        PassEPA = [Math]::Round($te.o_padj, 3)
        NetEPA  = [Math]::Round($te.net, 3)
    }
}
$ratingsRows = $ratingsRows | Sort-Object -Property Power -Descending
$rank = 1
$ratingsRows | ForEach-Object { $_ | Add-Member -NotePropertyName Rank -NotePropertyValue ($rank++) -PassThru } |
    Select-Object Rank, Team, W, L, T, GP, Power, Off, Def, PassEPA, NetEPA |
    Export-Csv -Path (Join-Path $DataDir "power_ratings.csv") -NoTypeInformation

$weekGames = @($curGames | Where-Object { $_.week -eq $nextWeek })
$predRows = foreach ($x in $weekGames) {
    $hi = $nextRtg.idx[$x.home]; $ai = $nextRtg.idx[$x.away]
    $hf = if ($x.loc -eq "Home") { 1.0 } else { 0.0 }
    $baseM = $nextRtg.R[$hi] - $nextRtg.R[$ai] + $HFA * $hf
    $baseT = 2.0 * $nextRtg.lg + $nextRtg.O[$hi] + $nextRtg.O[$ai] + $nextRtg.D[$hi] + $nextRtg.D[$ai]
    $qa = if ($qbMap.ContainsKey($x.id)) { $qbMap[$x.id] } else { $null }
    $qbS = if ($qa) { $qa.s } else { 0.0 }; $qbT = if ($qa) { $qa.t } else { 0.0 }
    $mm = $baseM + $qbS + $x.epa_s
    $mt = $baseT + $qbT + $x.epa_t
    $pm = Norm-Cdf ($mm / $MarginSD)
    $sideGap = if ($null -ne $x.sl) { [Math]::Round($mm - $x.sl, 2) } else { $null }
    $totGap  = if ($null -ne $x.tl) { [Math]::Round($mt - $x.tl, 2) } else { $null }
    [PSCustomObject]@{
        GameID       = $x.id; Week = $x.week; Date = $x.day; TimeET = $x.time
        Away         = $x.away; Home = $x.home; Location = $x.loc
        ModelHomeMgn = [Math]::Round($mm, 2); MarketHomeMgn = $x.sl; SpreadGap = $sideGap
        ModelTotal   = [Math]::Round($mt, 2); MarketTotal = $x.tl; TotalGap = $totGap
        ModelHomeWin = [Math]::Round($pm * 100, 1)
        EpaAdjSpread = [Math]::Round($x.epa_s, 2); EpaAdjTotal = [Math]::Round($x.epa_t, 2)
        QBAdjSpread  = [Math]::Round($qbS, 2); QBAdjTotal = [Math]::Round($qbT, 2)
        Flag3Pt      = if (($null -ne $sideGap -and [Math]::Abs($sideGap) -ge 3) -or ($null -ne $totGap -and [Math]::Abs($totGap) -ge 3)) { "YES" } else { "" }
        OddsSource   = $x.odds_source; AwayScore = $x.as; HomeScore = $x.hs
    }
}
$predRows | Export-Csv -Path (Join-Path $DataDir "predictions_current_week.csv") -NoTypeInformation
Write-Host "  Exported Week $nextWeek enhanced predictions ($($predRows.Count) games) & power ratings" -ForegroundColor Green

# --- 5. Export Dashboard JSON/JS & Weekly Snapshot ---
Write-Host "`n[5/5] Writing data/dashboard_data.json, dashboard_data.js & weekly snapshot..." -ForegroundColor Yellow

$payload = [ordered]@{
    generated_at = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss")
    updated      = (Get-Date).ToString("MMM d, h:mm tt")
    season       = $currentSeason
    first_season = $FirstSeason
    next_week    = $nextWeek
    defaults     = [ordered]@{
        hfa=$HFA; k=$ShrinkK; carry=[int]($Carryover*100); sos=$SOS; pull=[int]($PreseasonPull*100)
        epa=1; wsp=10; wtot=0; wwin=0; sd=$MarginSD
    }
    odds_meta    = $oddsMeta
    qb           = $qbMap
    team_epa     = $latestTeamEpa
    games        = $games
}

$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$jsonPath = Join-Path $DataDir "dashboard_data.json"
$jsonText = $payload | ConvertTo-Json -Depth 6 -Compress
[IO.File]::WriteAllText($jsonPath, $jsonText, $utf8NoBom)

$jsPath = Join-Path $DataDir "dashboard_data.js"
[IO.File]::WriteAllText($jsPath, "window.__NFL_DATA__ = " + $jsonText + ";", $utf8NoBom)

$snapFile = Join-Path $SnapDir ("week_{0}_{1}.json" -f $nextWeek, (Get-Date).ToString("yyyyMMdd_HHmm"))
$snapPayload = [ordered]@{ timestamp=(Get-Date).ToString("yyyy-MM-ddTHH:mm:ss"); season=$currentSeason; week=$nextWeek; odds_meta=$oddsMeta; predictions=$predRows }
[IO.File]::WriteAllText($snapFile, ($snapPayload | ConvertTo-Json -Depth 5), $utf8NoBom)

Write-Host "  Wrote $jsonPath ($([Math]::Round((Get-Item $jsonPath).Length / 1KB, 1)) KB)" -ForegroundColor Green
Write-Host "  Saved snapshot: $snapFile" -ForegroundColor Green

Write-Host "`n================ WEEK $nextWeek ENHANCED BRIEFING ($currentSeason) ================" -ForegroundColor Cyan
$predRows | Select-Object Date, Away, Home, ModelHomeMgn, MarketHomeMgn, SpreadGap, EpaAdjSpread, QBAdjSpread, ModelTotal, MarketTotal, Flag3Pt | Format-Table -AutoSize
Write-Host "Done! Open nfl-prediction-model.html to view the updated model hub." -ForegroundColor Green
