# UPDATE-ECON-HAR.ps1
# Houston Association of Realtors monthly housing update, filled in by script (no tokens, no asking; the owner, 14 Nov 2026).
# Source: https://www.har.com/content/department/mls (HAR's own release, which names the month, e.g. "October 2026 Housing Market Update").
# Adds the new month's rows to manual-readings.csv, copying the newest existing row of each indicator as the template. Writes nothing when the month is already there
# or the page could not be read.

$Out = "$env:ECON_OUT"
$csv = Join-Path $Out "manual-readings.csv"
$log = Join-Path $Out "update-log.txt"
function Log($t) { Add-Content -Path $log -Value ("{0}  HAR: {1}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $t) }
$months = @{ January = 1; February = 2; March = 3; April = 4; May = 5; June = 6; July = 7; August = 8; September = 9; October = 10; November = 11; December = 12 }
function Num($s) { [double](($s -replace ',', '')) }
try {
  $html = (Invoke-WebRequest -UseBasicParsing 'https://www.har.com/content/department/mls' -Headers @{ 'User-Agent' = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120 Safari/537.36' } -TimeoutSec 60).Content
  $t = [regex]::Replace($html, '(?s)<script.*?</script>|<style.*?</style>', ' '); $t = [regex]::Replace($t, '<[^>]+>', ' '); $t = $t -replace '&nbsp;', ' ' -replace '&amp;', '&' -replace '&[lr]squo;', "'"; $t = [regex]::Replace($t, '\s+', ' ')
  $m = [regex]::Match($t, "(January|February|March|April|May|June|July|August|September|October|November|December) (\d{4}) Housing Market Update")
  if (-not $m.Success) { throw "The HAR month heading was not found" }
  $date = '{0}-{1:00}' -f [int]$m.Groups[2].Value, $months[$m.Groups[1].Value]
  $mon = $m.Groups[1].Value
  $v = [ordered]@{}
  $x = [regex]::Match($t, 'In ' + $mon + ', ([\d,]+) single-family homes sold'); if ($x.Success) { $v['Houston homes sold, single-family'] = Num $x.Groups[1].Value }
  $x = [regex]::Match($t, 'The median price [^$]{0,60}\$([\d,]+)'); if ($x.Success) { $v['Houston median price, single-family'] = Num $x.Groups[1].Value }
  $x = [regex]::Match($t, 'spent an average of (\d+) days on the market'); if ($x.Success) { $v['Houston days on market, single-family'] = Num $x.Groups[1].Value }
  $x = [regex]::Match($t, 'The market had a ([\d.]+)-month supply'); if ($x.Success) { $v['Houston months of inventory, single-family'] = Num $x.Groups[1].Value }
  $x = [regex]::Match($t, 'with ([\d,]+) single-family homes for sale'); if ($x.Success) { $v['Houston active listings, single-family'] = Num $x.Groups[1].Value }
  $x = [regex]::Match($t, 'Townhome and condominium sales [^.]{0,20}[\d.]+% year over year to ([\d,]+) sales'); if ($x.Success) { $v['Houston homes sold, townhome and condo'] = Num $x.Groups[1].Value }
  $x = [regex]::Match($t, 'townhomes and condominiums[^$]{0,200}?median price (?:declined|increased|rose|fell|was down|was up)[^$]{0,20}\$([\d,]+)'); if (-not $x.Success) { $x = [regex]::Match($t, 'Townhome/Condominium Update.{0,400}?median price [^$]{0,40}\$([\d,]+)') }; if ($x.Success) { $v['Houston median price, townhome and condo'] = Num $x.Groups[1].Value }
  $x = [regex]::Match($t, 'Townhome/Condominium Update.{0,700}?to ([\d.]+) months'); if ($x.Success) { $v['Houston months of inventory, townhome and condo'] = Num $x.Groups[1].Value }
  # the five single-family numbers must all be found, or nothing is written
  if (-not ($v.Contains('Houston homes sold, single-family') -and $v.Contains('Houston median price, single-family') -and $v.Contains('Houston days on market, single-family') -and $v.Contains('Houston months of inventory, single-family') -and $v.Contains('Houston active listings, single-family'))) { throw "Not all single-family figures were found for $date" }
  $rows = [System.Collections.Generic.List[object]]::new(); foreach ($r in @(Import-Csv $csv)) { $rows.Add($r) }
  $today = (Get-Date).ToString('yyyy-MM-dd'); $added = 0
  foreach ($k in $v.Keys) {
    if ($rows | Where-Object { $_.ObservationDate -eq $date -and $_.Indicator -eq $k }) { continue }
    $tpl = $rows | Where-Object { $_.Indicator -eq $k } | Sort-Object ObservationDate | Select-Object -Last 1; if (-not $tpl) { continue }
    $n = $tpl.PsObject.Copy(); $n.ObservationDate = $date; $n.Value = [string]$v[$k]; $n.ReadOn = $today
    $n.Note = if ($k -like '*townhome*') { $tpl.Note } else { "Read from the HAR release of the $mon $($m.Groups[2].Value) Housing Market Update" }
    $rows.Add($n); $added++
  }
  if ($added -gt 0) { $rows | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8; Log "added $added rows for $date" }
  # the Houston tiles on the page (houston-housing.js) read their own file; add the month there too (year-ago numbers are the ones HAR prints in the same release)
  $hj = Join-Path $Out "houston-housing.js"; $hAdded = 0
  $a = [regex]::Match($t, 'median single-family home price (declined|eased|fell|dropped|decreased|increased|rose|climbed) ([\d.]+)% to \$([\d,]+)'); $b = [regex]::Match($t, 'Active single-family listings (increased|decreased) ([\d.]+)% to ([\d,]+)'); $c = [regex]::Match($t, 'supply of single-family homes (?:increased|decreased|was|remained)[^.]{0,30}?from ([\d.]+) months to ([\d.]+) months'); $e = [regex]::Match($t, 'Single-family home sales (declined|fell|decreased|increased|rose) ([\d.]+)%'); $f = [regex]::Match($t, 'In ' + $mon + ', ([\d,]+) single-family homes sold')
  $g = [regex]::Match($t, 'Townhome and condominium sales (declined|fell|decreased|increased|rose) ([\d.]+)% year over year to ([\d,]+) sales'); $k = [regex]::Match($t, 'Townhome/Condominium Update.{0,600}?median price (declined|fell|eased|decreased|increased|rose) ([\d.]+)% to \$([\d,]+)'); $l = [regex]::Match($t, 'Active listings (climbed|rose|increased|fell|declined|dropped) ([\d.]+)% to ([\d,]+) properties'); $q = [regex]::Match($t, 'Townhome/Condominium Update.{0,700}?Supply [a-z]+ from ([\d.]+) months to ([\d.]+) months')
  if ((Test-Path $hj) -and $a.Success -and $b.Success -and $c.Success -and $e.Success -and $f.Success -and $g.Success -and $l.Success -and $q.Success) {
    $hx = [IO.File]::ReadAllText($hj)
    if (-not $hx.Contains('d: "' + $date + '"')) {
      $sg = { param($w, $x) if ($w -match 'below|declined|decreased|fell|dropped|beased') { -[double]$x } else { [double]$x } }
      $cm = if ($k.Success) { (Num $k.Groups[3].Value) } else { $null }
      $cmy = if ($k.Success) { & $sg $k.Groups[1].Value $k.Groups[2].Value } else { 0 }
      $line = '  {{ d: "{0}", median: {1}, medianYoy: {2}, listings: {3}, listingsYoy: {4}, inventory: {5}, inventoryYago: {6}, sales: {7}, salesYoy: {8}, condo: {{ median: {9}, medianYoy: {10}, listings: {11}, listingsYoy: {12}, inventory: {13}, inventoryYago: {14}, sales: {15}, salesYoy: {16} }} }}' -f $date, (Num $a.Groups[3].Value), (& $sg $a.Groups[1].Value $a.Groups[2].Value), (Num $b.Groups[3].Value), (& $sg $b.Groups[1].Value $b.Groups[2].Value), $c.Groups[2].Value, $c.Groups[1].Value, (Num $f.Groups[1].Value), (& $sg $e.Groups[1].Value $e.Groups[2].Value), $cm, $cmy, (Num $l.Groups[3].Value), (& $sg $l.Groups[1].Value $l.Groups[2].Value), $q.Groups[2].Value, $q.Groups[1].Value, (Num $g.Groups[3].Value), (& $sg $g.Groups[1].Value $g.Groups[2].Value)
      $i = $hx.LastIndexOf('] };'); if ($i -gt 0) { $hx = $hx.Substring(0, $i).TrimEnd() + ",`r`n" + $line + "`r`n" + $hx.Substring($i); [IO.File]::WriteAllText($hj, $hx, (New-Object Text.UTF8Encoding($false))); $hAdded = 1; Log "added $date to houston-housing.js" }
    }
  }
  "UPDATE-ECON-HAR.ps1: Done. $date, $added rows added, houston-housing.js months added: $hAdded."
} catch { Log ("FAILED: " + $_.Exception.Message); "UPDATE-ECON-HAR.ps1: FAILED: " + $_.Exception.Message }

