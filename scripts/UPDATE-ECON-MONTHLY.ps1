# UPDATE-ECON-MONTHLY.ps1
# The slower indicators: Michigan sentiment, Dallas Fed Texas manufacturing, retail sales,
# US housing starts and permits, permits for Texas and four metros, rental vacancy for four metros,
# the ERCOT hub average, and the hand-entered readings in manual-readings.csv.
# Writes monthly.js for dashboard.html and adds dated rows to econ-readings.csv.
# Plan and sources: workspace/desktop/scratches/processes/ECON-DASHBOARD.md
# The .xlsx files are read directly as zipped XML, so Excel is not needed for them.
# Excel is needed only for the older .xls files (Dallas Fed, Census permits). Free sources only.

param(
  [string]$Out = "$env:ECON_OUT"
)

[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
Add-Type -AssemblyName System.IO.Compression.FileSystem
$now = Get-Date
$cache = Join-Path $Out "cache"
if (-not (Test-Path $cache)) { New-Item -ItemType Directory -Force $cache | Out-Null }

$readings = New-Object System.Collections.Generic.List[object]
$status = New-Object System.Collections.Generic.List[object]
$series = New-Object System.Collections.Generic.List[object]
$MONTHS = @("January","February","March","April","May","June","July","August","September","October","November","December")

function Add-Reading($date, $indicator, $value, $source) {
  $readings.Add([pscustomobject]@{ ObservationDate = $date; Indicator = $indicator; Value = $value; Source = $source; CapturedOn = $now.ToString("yyyy-MM-dd HH:mm") })
}
function Add-Status($name, $ok, $note, $stale = $false) { $status.Add([ordered]@{ name = $name; ok = $ok; note = $note; stale = $stale }) }
function Get-Web($u) {
  $c = (Invoke-WebRequest -UseBasicParsing $u -TimeoutSec 60).Content
  # Some servers label a CSV as a download, and PowerShell then hands back bytes instead of text.
  if ($c -is [byte[]]) { $c = [Text.Encoding]::UTF8.GetString($c) }
  return $c
}
function Get-File($u, $path) { Invoke-WebRequest -UseBasicParsing $u -OutFile $path -TimeoutSec 120 }
function Add-Series($id, $label, $points, $kind, $unit, $source, $note) {
  $series.Add([ordered]@{ id = $id; label = $label; kind = $kind; unit = $unit; source = $source; note = $note; points = [object[]]@($points) })
  $withVal = @($points | Where-Object { $null -ne $_.v })
  foreach ($p in ($withVal | Select-Object -Last 2)) { Add-Reading $p.d $label $p.v $source }
}
function Num($t) {
  $x = ($t -replace '[,\s\(\)a-zA-Z]', '')
  if ($x -match '^-?\d+(\.\d+)?$') { return [double]$x } else { return $null }
}

# The last saved monthly.js, so a source that does not answer today keeps its last data.
$prev = $null
$prevPath = Join-Path $Out "monthly.js"
if (Test-Path $prevPath) { try { $prev = ((Get-Content $prevPath -Raw) -replace '^window\.MONTHLY = ', '' -replace ';\s*$', '') | ConvertFrom-Json } catch { $prev = $null } }
function Prev-Has($id) {
  if (-not ($script:prev -and $script:prev.series)) { return $null }
  $o = @($script:prev.series | Where-Object { $_.id -eq $id }) | Select-Object -First 1
  if ($o -and @($o.points | Where-Object { $null -ne $_.v }).Count -gt 0) { return $o } else { return $null }
}
function Keep-Prev($id, $name, $why) {
  $old = Prev-Has $id
  if ($old) { $script:series.Add($old); Add-Status $name $true ("Did not answer, so this shows the last saved data. " + $why) $true } else { Add-Status $name $false $why }
}

# A file that has not changed since the last good read is not read again. The page keeps the saved series.
$hashPath = Join-Path $cache "hashes.json"
$hashes = @{}
if (Test-Path $hashPath) { try { (Get-Content $hashPath -Raw | ConvertFrom-Json).PSObject.Properties | ForEach-Object { $hashes[$_.Name] = $_.Value } } catch { $hashes = @{} } }
$newHashes = @{}
function Is-Same($key, $file) {
  $h = (Get-FileHash $file -Algorithm SHA256).Hash
  $script:newHashes[$key] = $h
  return ($script:hashes.ContainsKey($key) -and $script:hashes[$key] -eq $h)
}
function Mark-Done($key) { if ($script:newHashes.ContainsKey($key)) { $script:hashes[$key] = $script:newHashes[$key] } }
function Reuse-Prev($ids, $name) {
  $found = @(); foreach ($id in $ids) { $o = Prev-Has $id; if ($o) { $found += $o } }
  if ($found.Count -ne @($ids).Count) { return $false }
  foreach ($o in $found) { $script:series.Add($o) }
  Add-Status $name $true "Unchanged since the last read"
  return $true
}

# ---------- Read an .xlsx without Excel ----------
function Col-Number($letters) { $n = 0; foreach ($ch in $letters.ToCharArray()) { $n = $n * 26 + ([int][char]$ch - 64) }; return $n }
function Read-Xlsx($path, $sheetName) {
  $zip = [IO.Compression.ZipFile]::OpenRead($path)
  try {
    $rd = {
      param($name)
      $e = $zip.GetEntry($name); if (-not $e) { return $null }
      $sr = New-Object IO.StreamReader($e.Open()); try { return $sr.ReadToEnd() } finally { $sr.Close() }
    }
    $wb = [xml](& $rd 'xl/workbook.xml'); $rels = [xml](& $rd 'xl/_rels/workbook.xml.rels')
    $rnsUri = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $sheet = $null
    foreach ($s in $wb.GetElementsByTagName('sheet')) {
      if ($s.GetAttribute('name') -eq $sheetName) { $sheet = $s }
      elseif ($sheetName -eq "FIRST" -and -not $sheet) { $sheet = $s }
    }
    if (-not $sheet) { throw "Sheet '$sheetName' not found" }
    $rid = $sheet.GetAttribute('id', $rnsUri)
    $target = $null; foreach ($r in $rels.DocumentElement.ChildNodes) { if ($r.Id -eq $rid) { $target = $r.Target } }
    $p2 = if ($target.StartsWith('/')) { $target.TrimStart('/') } else { 'xl/' + $target }
    $ss = New-Object System.Collections.Generic.List[string]
    $sx = & $rd 'xl/sharedStrings.xml'
    if ($sx) { foreach ($si in ([xml]$sx).DocumentElement.ChildNodes) { $ss.Add($si.InnerText) } }
    $sheetXml = [xml](& $rd $p2)
    $rows = @{}
    foreach ($row in $sheetXml.GetElementsByTagName('row')) {
      $cells = @{}
      foreach ($c in $row.ChildNodes) {
        if ($c.LocalName -ne 'c') { continue }
        $col = Col-Number ($c.GetAttribute('r') -replace '\d', ''); $t = $c.GetAttribute('t'); $v = $null
        foreach ($ch in $c.ChildNodes) { if ($ch.LocalName -eq 'v') { $v = $ch.InnerText } elseif ($ch.LocalName -eq 'is') { $v = $ch.InnerText } }
        if ($null -eq $v) { continue }
        if ($t -eq 's') { $v = $ss[[int]$v] }
        $cells[$col] = $v
      }
      $rows[[int]$row.GetAttribute('r')] = $cells
    }
    return $rows
  } finally { $zip.Dispose() }
}
function Cell($rows, $r, $c) { if ($rows.ContainsKey($r) -and $rows[$r].ContainsKey($c)) { return [string]$rows[$r][$c] } else { return "" } }

# ---------- Excel, only for the older .xls files ----------
$xl = $null
function Get-Excel { if ($null -eq $script:xl) { $script:xl = New-Object -ComObject Excel.Application; $script:xl.Visible = $false; $script:xl.DisplayAlerts = $false }; return $script:xl }
function Open-Wb($path) {
  for ($try = 1; $try -le 4; $try++) {
    try { return (Get-Excel).Workbooks.Open($path, 0, $true) } catch { if ($try -eq 4) { throw }; Start-Sleep -Seconds 3 }
  }
}

# ---------- Michigan consumer sentiment ----------
try {
  $rows = @((Get-Web "https://www.sca.isr.umich.edu/files/tbmics.csv") | ConvertFrom-Csv)
  $pts = @($rows | ForEach-Object { [ordered]@{ d = ("{0}-{1:00}" -f $_.YYYY, ($MONTHS.IndexOf($_.Month) + 1)); v = (Num $_.ICS_ALL) } } | Sort-Object { $_.d } | Select-Object -Last 72)
  Add-Series "michigan" "Michigan Consumer Sentiment (index)" $pts "change" "index" "University of Michigan Surveys of Consumers" ""
  Add-Status "Michigan sentiment" $true "sca.isr.umich.edu"
} catch { Keep-Prev "michigan" "Michigan sentiment" $_.Exception.Message }

# ---------- Dallas Fed Texas Manufacturing Outlook Survey (.xls, needs Excel) ----------
try {
  $f = Join-Path $cache "tmos_sa.xls"; Get-File "https://www.dallasfed.org/~/media/Documents/research/surveys/tmos/documents/index_sa.xls" $f
  if ((Is-Same "tmos" $f) -and (Reuse-Prev @("tmos") "Dallas Fed Texas manufacturing")) { throw "UNCHANGED" }
  $wb = Open-Wb $f; $ws = $wb.Worksheets.Item(1); $n = $ws.UsedRange.Rows.Count
  $pts = New-Object System.Collections.Generic.List[object]
  for ($r = $n - 71; $r -le $n; $r++) {
    $dt = [datetime]::ParseExact("1-" + $ws.Cells($r, 1).Text, "d-MMM-yy", [Globalization.CultureInfo]::InvariantCulture)
    $pts.Add([ordered]@{ d = $dt.ToString("yyyy-MM"); v = (Num $ws.Cells($r, 2).Text) })
  }
  $wb.Close($false)
  Add-Series "tmos" "Dallas Fed Texas manufacturing: production index (seasonally adjusted)" $pts.ToArray() "level" "index" "Federal Reserve Bank of Dallas" "Above zero means production is growing"
  Mark-Done "tmos"
  Add-Status "Dallas Fed Texas manufacturing" $true "dallasfed.org"
} catch { if ($_.Exception.Message -ne "UNCHANGED") { Keep-Prev "tmos" "Dallas Fed Texas manufacturing" $_.Exception.Message } }

# ---------- Retail sales, seasonally adjusted, millions of dollars ----------
try {
  $f = Join-Path $cache "retail.xlsx"; Get-File "https://www.census.gov/retail/mrts/www/mrtssales92-present.xlsx" $f
  # The Census time-series file lags the release by days, so also read the advance release page (same morning, 7:30 Central).
  $advD = $null; $advV = $null
  try {
    $pg = (Invoke-WebRequest -UseBasicParsing "https://www.census.gov/retail/sales.html" -Headers @{ 'User-Agent' = 'Mozilla/5.0' } -TimeoutSec 60).Content
    $pg = [regex]::Replace($pg, '(?s)<script.*?</script>|<style.*?</style>', ' '); $pg = [regex]::Replace($pg, '<[^>]+>', ' '); $pg = [regex]::Replace($pg, '\s+', ' ')
    if ($pg -match 'sales for October|sales for (January|February|March|April|May|June|July|August|September|November|December) (\d{4}), adjusted for seasonal variation[^$]{0,120}were \$([\d.,]+) billion') {
      if ($pg -match 'retail and food services sales for (\w+) (\d{4}), adjusted for seasonal variation[^$]{0,120}were \$([\d.,]+) billion') {
        $advM = [datetime]::ParseExact($Matches[1], "MMMM", [Globalization.CultureInfo]::InvariantCulture).Month
        $advD = ("{0}-{1:00}" -f $Matches[2], $advM); $advV = [math]::Round([double]($Matches[3] -replace ',', '') * 1000)
      }
    }
  } catch {}
  $advHave = $true
  if ($advD) { $mj = [IO.File]::ReadAllText((Join-Path $Out "monthly.js")); $advHave = $mj.Contains('"d":"' + $advD + '","v":' + $advV + '}') }
  if ($advHave -and (Is-Same "retail" $f) -and (Reuse-Prev @("retail") "Retail sales")) { throw "UNCHANGED" }
  $pts = New-Object System.Collections.Generic.List[object]
  foreach ($yr in 2020, 2021, 2022, 2023, 2024, 2025, 2026) {
    $rows = Read-Xlsx $f "$yr"
    $adj = 0; foreach ($r in ($rows.Keys | Sort-Object)) { if ((Cell $rows $r 2) -match '^ADJUSTED') { $adj = $r; break } }
    if ($adj -eq 0) { continue }
    $tr = 0; for ($r = $adj + 1; $r -le $adj + 4; $r++) { if ((Cell $rows $r 2) -match '^Retail and food services sales, total') { $tr = $r; break } }
    if ($tr -eq 0) { continue }
    for ($c = 3; $c -le 14; $c++) {
      $h = Cell $rows 5 $c
      if ($h -match '^([A-Za-z]{3})\.? (\d{4})') {
        $m = [datetime]::ParseExact($Matches[1], "MMM", [Globalization.CultureInfo]::InvariantCulture).Month
        $v = Num (Cell $rows $tr $c)
        if ($null -ne $v) { $pts.Add([ordered]@{ d = ("{0}-{1:00}" -f $Matches[2], $m); v = $v }) }
      }
    }
  }
  if ($advD) { $have = $false; foreach ($p in $pts) { if ($p.d -eq $advD) { $have = $true; $p.v = $advV } }; if (-not $have -and $advD -gt $pts[$pts.Count - 1].d) { $pts.Add([ordered]@{ d = $advD; v = $advV }) } }
  if ($pts.Count -lt 12) { throw "Retail sales: only $($pts.Count) months found" }
  Add-Series "retail" "Retail and food services sales, seasonally adjusted (millions of dollars)" $pts.ToArray() "change" "millions of dollars" "U.S. Census Bureau Monthly Retail Trade" ""
  Mark-Done "retail"
  Add-Status "Retail sales" $true "census.gov"
} catch { if ($_.Exception.Message -ne "UNCHANGED") { Keep-Prev "retail" "Retail sales" $_.Exception.Message } }

# ---------- US housing starts and permits (seasonally adjusted annual rate, thousands) ----------
try {
  $f = Join-Path $cache "nrc.xlsx"; Get-File "https://www.census.gov/construction/nrc/xls/newresconst.xlsx" $f
  # The Census Excel file lags the release by about a week (20 Oct release, file 27 Oct), so also read the release page itself.
  $nrcAdv = @{}
  try {
    $pg = (Invoke-WebRequest -UseBasicParsing "https://www.census.gov/construction/nrc/current/index.html" -Headers @{ 'User-Agent' = 'Mozilla/5.0' } -TimeoutSec 60).Content
    $pg = [regex]::Replace($pg, '<[^>]+>', ' '); $pg = [regex]::Replace($pg, '\s+', ' ')
    $ry = if ($pg -match 'RELEASE: \w+, (\w+) \d+, (\d{4})') { [int]$Matches[2] } else { (Get-Date).Year }
    $rm = if ($pg -match 'RELEASE: \w+, (\w+) \d+, \d{4}') { [datetime]::ParseExact($Matches[1], "MMMM", [Globalization.CultureInfo]::InvariantCulture).Month } else { (Get-Date).Month }
    foreach ($pair in @(@("usstarts", 'Housing Starts Privately-owned housing starts in (\w+) were at a seasonally adjusted annual rate of ([\d,]+)'), @("uspermits", 'authorized by building permits in (\w+) were at a seasonally adjusted annual rate of ([\d,]+)'))) {
      if ($pg -match $pair[1]) {
        $am = [datetime]::ParseExact($Matches[1], "MMMM", [Globalization.CultureInfo]::InvariantCulture).Month
        $ay = if ($am -gt $rm) { $ry - 1 } else { $ry }
        $nrcAdv[$pair[0]] = @(("{0}-{1:00}" -f $ay, $am), ([double]($Matches[2] -replace ',', '') / 1000))
      }
    }
  } catch {}
  $nrcHave = $true
  if ($nrcAdv.Count) { $mj = [IO.File]::ReadAllText((Join-Path $Out "monthly.js")); foreach ($k in $nrcAdv.Keys) { if (-not $mj.Contains('"d":"' + $nrcAdv[$k][0] + '","v":' + $nrcAdv[$k][1] + '}')) { $nrcHave = $false } } }
  if ($nrcHave -and (Is-Same "nrc" $f) -and (Reuse-Prev @("usstarts", "uspermits") "US housing starts and permits")) { throw "UNCHANGED" }
  foreach ($def in @(@("Table 3 - Starts", "usstarts", "US housing starts (thousands of units, annual rate)"), @("Table 1 - Permits", "uspermits", "US building permits (thousands of units, annual rate)"))) {
    $rows = Read-Xlsx $f $def[0]; $yr = 0; $pts = New-Object System.Collections.Generic.List[object]
    foreach ($r in ($rows.Keys | Sort-Object)) {
      if ($r -lt 8) { continue }
      $a = (Cell $rows $r 1).Trim()
      if ($a -match '^(\d{4})$') { $yr = [int]$Matches[1]; continue }
      if ($a -match '^([A-Za-z]+)' -and $MONTHS -contains $Matches[1] -and $yr -gt 0) {
        $m = $MONTHS.IndexOf($Matches[1]) + 1; $v = Num (Cell $rows $r 2)
        $dkey = ("{0}-{1:00}" -f $yr, $m)
        # the table repeats the same months in a second, non-seasonally-adjusted block; keep the first (seasonally adjusted) one only
        if ($null -ne $v -and -not (@($pts | Where-Object { $_.d -eq $dkey }).Count)) { $pts.Add([ordered]@{ d = $dkey; v = $v }) }
      }
    }
    if ($nrcAdv.ContainsKey($def[1])) { $ad = $nrcAdv[$def[1]]; $hv = $false; foreach ($p in $pts) { if ($p.d -eq $ad[0]) { $hv = $true; $p.v = $ad[1] } }; if (-not $hv -and $ad[0] -gt $pts[$pts.Count - 1].d) { $pts.Add([ordered]@{ d = $ad[0]; v = $ad[1] }) } }
    if ($pts.Count -lt 12) { throw "$($def[1]): only $($pts.Count) months found" }
    Add-Series $def[1] $def[2] ($pts.ToArray() | Select-Object -Last 72) "change" "thousand units" "U.S. Census Bureau New Residential Construction" ""
  }
  Mark-Done "nrc"
  Add-Status "US housing starts and permits" $true "census.gov newresconst.xlsx"
} catch { if ($_.Exception.Message -ne "UNCHANGED") { Keep-Prev "usstarts" "US housing starts" $_.Exception.Message; Keep-Prev "uspermits" "US building permits" $_.Exception.Message } }

# ---------- Permits: Texas and four metros, unadjusted monthly units (.xls, needs Excel for new months only) ----------
$permitCache = Join-Path $cache "permits.json"
$pc = @{}
if (Test-Path $permitCache) { try { (Get-Content $permitCache -Raw | ConvertFrom-Json).PSObject.Properties | ForEach-Object { $pc[$_.Name] = $_.Value } } catch { $pc = @{} } }
$metros = [ordered]@{ "19100" = "dfw"; "26420" = "hou"; "12420" = "aus"; "41700" = "sat" }
try {
  for ($i = 0; $i -lt 26; $i++) {
    $ym = $now.AddMonths(-$i).ToString("yyyyMM")
    if ($pc.ContainsKey($ym)) { continue }
    try {
      $fc = Join-Path $cache "cbsamonthly_$ym.xls"; $fs = Join-Path $cache "statemonthly_$ym.xls"
      Get-File "https://www.census.gov/construction/bps/xls/cbsamonthly_$ym.xls" $fc
      Get-File "https://www.census.gov/construction/bps/xls/statemonthly_$ym.xls" $fs
    } catch { continue }
    $rec = @{}
    $wb = Open-Wb $fc; $ws = $wb.Worksheets.Item(1); $n = $ws.UsedRange.Rows.Count
    for ($r = 9; $r -le $n; $r++) { $code = ($ws.Cells($r, 2).Text).Trim(); if ($metros.Contains($code)) { $rec[$metros[$code]] = Num $ws.Cells($r, 5).Text } }
    $wb.Close($false)
    $wb = Open-Wb $fs; $ws = $wb.Worksheets.Item(1); $n = $ws.UsedRange.Rows.Count
    for ($r = 9; $r -le $n; $r++) { if (($ws.Cells($r, 1).Text).Trim() -eq "Texas") { $rec["tx"] = Num $ws.Cells($r, 2).Text; break } }
    $wb.Close($false)
    if ($rec.Count -gt 0) { $pc[$ym] = $rec }
    Remove-Item $fc, $fs -ErrorAction SilentlyContinue
  }
  ($pc | ConvertTo-Json -Depth 4) | Set-Content $permitCache -Encoding UTF8
  $names = [ordered]@{ tx = "Texas"; dfw = "Dallas-Fort Worth"; hou = "Houston"; aus = "Austin"; sat = "San Antonio" }
  $yms = @($pc.Keys | Sort-Object)
  foreach ($k in $names.Keys) {
    $pts = @($yms | ForEach-Object { $rec = $pc[$_]; $v = $null; if ($rec -is [hashtable]) { $v = $rec[$k] } else { $v = $rec.$k }; [ordered]@{ d = ("{0}-{1}" -f $_.Substring(0, 4), $_.Substring(4, 2)); v = $v } })
    Add-Series ("permits_" + $k) ("Building permits: " + $names[$k] + " (new housing units, not seasonally adjusted)") $pts "level" "units" "U.S. Census Bureau Building Permits Survey" ""
  }
  Add-Status "Building permits for Texas and four cities" $true "census.gov"
} catch {
  foreach ($k in "tx", "dfw", "hou", "aus", "sat") { Keep-Prev ("permits_" + $k) ("Permits " + $k) $_.Exception.Message }
}

# ---------- Rental vacancy, four metros, quarterly ----------
$vacancy = @()
try {
  $want = [ordered]@{ "Austin-Round Rock" = "Austin"; "Dallas-" = "Dallas-Fort Worth"; "Houston" = "Houston"; "San Antonio" = "San Antonio" }
  $store = @{}; foreach ($v in $want.Values) { $store[$v] = New-Object System.Collections.Generic.List[object] }
  $same = @{}
  $files = @()
  foreach ($def in @(@("tab4b_msa_15_25_rvr", 2025), @("tab4_msa_26_rvr", 2026))) {
    $f = Join-Path $cache ($def[0] + ".xlsx"); Get-File ("https://www.census.gov/housing/hvs/data/rates/" + $def[0] + ".xlsx") $f
    $same[$def[1]] = Is-Same ("vac" + $def[1]) $f; $files += , @($f, $def[1])
  }
  if ($same[2025] -and $same[2026] -and $prev -and $prev.vacancy) { throw "UNCHANGED" }
  foreach ($fd in $files) {
    $rows = Read-Xlsx $fd[0] "FIRST"; $seen = @{}
    foreach ($r in ($rows.Keys | Sort-Object)) {
      if ($r -lt 9 -or $r -gt 120) { continue }
      $name = (Cell $rows $r 2) -replace '\.{3,}.*$', ''
      foreach ($k in $want.Keys) {
        if ($name.StartsWith($k) -and -not $seen.ContainsKey($k)) {
          $seen[$k] = $true
          for ($q = 0; $q -lt 4; $q++) {
            $v = Num (Cell $rows $r (3 + 2 * $q)); $m = Num (Cell $rows $r (4 + 2 * $q))
            if ($null -ne $v) { $store[$want[$k]].Add([ordered]@{ q = ("{0} Q{1}" -f $fd[1], ($q + 1)); vacancy = $v; moe = $m }) }
          }
        }
      }
    }
  }
  $vacancy = @($store.Keys | ForEach-Object { [ordered]@{ city = $_; quarters = [object[]]$store[$_].ToArray() } })
  if (@($vacancy | Where-Object { $_.quarters.Count -gt 0 }).Count -lt 4) { throw "Rental vacancy: a city was not found in the Census table" }
  foreach ($c in $vacancy) { $lq = $c.quarters[$c.quarters.Count - 1]; Add-Reading $lq.q ("Rental vacancy rate: " + $c.city) $lq.vacancy "U.S. Census Bureau Housing Vacancy Survey" }
  Mark-Done "vac2025"; Mark-Done "vac2026"
  Add-Status "Rental vacancy, four cities" $true "census.gov"
} catch {
  if ($_.Exception.Message -eq "UNCHANGED") { $vacancy = $prev.vacancy; Add-Status "Rental vacancy, four cities" $true "Unchanged since the last read" }
  elseif ($prev -and $prev.vacancy) { $vacancy = $prev.vacancy; Add-Status "Rental vacancy, four cities" $true ("Did not answer, so this shows the last saved data. " + $_.Exception.Message) $true }
  else { Add-Status "Rental vacancy, four cities" $false $_.Exception.Message }
}

# ---------- ERCOT hub average, current operating day ----------
$ercot = $null
try {
  $html = Get-Web "https://www.ercot.com/content/cdr/html/real_time_spp.html"
  $upd = [regex]::Match($html, 'Last Updated:?\s*([A-Za-z]{3} \d{1,2}, \d{4} \d{2}:\d{2})').Groups[1].Value
  $today = [regex]::Match($html, '<div id="today">(.*?)</table>', 'Singleline').Groups[1].Value
  $vals = New-Object System.Collections.Generic.List[double]; $north = $null; $last = $null; $lastTime = ""; $day = ""
  foreach ($tr in [regex]::Matches($today, '<tr>(.*?)</tr>', 'Singleline')) {
    $tds = @([regex]::Matches($tr.Groups[1].Value, '<td[^>]*>(.*?)</td>', 'Singleline') | ForEach-Object { $_.Groups[1].Value.Trim() })
    if ($tds.Count -ge 5) {
      $v = Num $tds[4]
      if ($null -ne $v) { $vals.Add($v); $last = $v; $lastTime = $tds[1]; $day = $tds[0]; $north = Num $tds[5] }
    }
  }
  if ($vals.Count -eq 0) { throw "No HB_HUBAVG rows found on the ERCOT page" }
  $dayIso = [datetime]::ParseExact($day, "MM/dd/yyyy", $null).ToString("yyyy-MM-dd")
  $ercot = [ordered]@{ day = $dayIso; latest = $last; latestInterval = $lastTime; average = [math]::Round(($vals | Measure-Object -Average).Average, 2); intervals = $vals.Count; north = $north; high = ($vals | Measure-Object -Maximum).Maximum; low = ($vals | Measure-Object -Minimum).Minimum; spark = [object[]]@($vals); updated = $upd }
  Add-Reading ($dayIso + " " + $lastTime) "ERCOT hub average price, latest 15-minute interval (dollars per MWh)" $last "ERCOT real-time settlement point prices"
  Add-Status "ERCOT hub average" $true "ercot.com"
} catch { if ($prev -and $prev.ercot) { $ercot = $prev.ercot; Add-Status "ERCOT hub average" $true ("Did not answer, so this shows the last saved data. " + $_.Exception.Message) $true } else { Add-Status "ERCOT hub average" $false $_.Exception.Message } }

# Close the hidden Excel this script started, and let go of it, so no Excel process is left running.
if ($null -ne $xl) {
  try { foreach ($w in @($xl.Workbooks)) { try { $w.Close($false) } catch {} } } catch {}
  $wb = $null; $ws = $null; $w = $null
  try { $xl.Quit() } catch {}
  try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) } catch {}
  $xl = $null
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

# ---------- Hand-entered readings (read in Chrome, each with its source) ----------
$manual = @()
$mp = Join-Path $Out "manual-readings.csv"
if (Test-Path $mp) {
  try {
    $mrows = @(Import-Csv $mp)
    # Keep one dated record: every number in manual-readings.csv is also added to econ-readings.csv.
    # Rig counts are left out, because the owner chose to show them on the page without keeping a history.
    foreach ($mr in $mrows) {
      if ($mr.Indicator -notlike "Baker Hughes*" -and $mr.Value -ne "") { Add-Reading $mr.ObservationDate $mr.Indicator $mr.Value $mr.Source }
    }
    $manual = @($mrows | Group-Object Indicator | ForEach-Object {
      $g = $_.Group | Sort-Object ObservationDate
      [ordered]@{ indicator = $_.Name; unit = $g[0].Unit; group = $g[0].Group; source = $g[-1].Source; sourceUrl = $g[-1].SourceUrl; readOn = $g[-1].ReadOn; note = $g[-1].Note
        points = [object[]]@($g | ForEach-Object { [ordered]@{ d = $_.ObservationDate; v = (Num $_.Value); n = $_.Note } }) }
    })
    Add-Status "Weekly and monthly readings from the source sites" $true ("manual-readings.csv, " + $mrows.Count + " rows")
  } catch { Add-Status "Weekly and monthly readings from the source sites" $false $_.Exception.Message }
}

# ---------- Write the readings file and monthly.js ----------
($hashes | ConvertTo-Json) | Set-Content $hashPath -Encoding UTF8
$csv = Join-Path $Out "econ-readings.csv"
$have = @{}
if (Test-Path $csv) { Import-Csv $csv | ForEach-Object { $have[($_.ObservationDate + "|" + $_.Indicator)] = $true } }
$new = @($readings | Where-Object { -not $have.ContainsKey($_.ObservationDate + "|" + $_.Indicator) })
if ($new.Count -gt 0) { $new | Export-Csv -Path $csv -NoTypeInformation -Append -Encoding UTF8 }

$data = New-Object System.Collections.Specialized.OrderedDictionary
$data.Add("generated", $now.ToString("yyyy-MM-dd HH:mm"))
$data.Add("series", [object[]]$series.ToArray())
$data.Add("vacancy", [object[]]@($vacancy))
$data.Add("ercot", $ercot)
$data.Add("manual", [object[]]@($manual))
$data.Add("status", [object[]]$status.ToArray())
Set-Content -Path (Join-Path $Out "monthly.js") -Value ("window.MONTHLY = " + ($data | ConvertTo-Json -Depth 9 -Compress) + ";") -Encoding UTF8

"Done. Series: $($series.Count). Vacancy cities: $(@($vacancy).Count). ERCOT: $(if ($ercot) { 'yes' } else { 'no' }). Manual groups: $(@($manual).Count). New reading rows: $($new.Count). Sources failed: $(@($status | Where-Object { -not $_.ok }).Count)."
$status | Where-Object { -not $_.ok -or $_.stale } | ForEach-Object { "NOTE: " + $_.name + " :: ok=" + $_.ok + " stale=" + $_.stale + " :: " + $_.note }
