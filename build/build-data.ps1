param(
  [Parameter(Mandatory)] [string]$CsvDir,    # תיקייה עם ה-CSV של הטאבים (פלט של xlsx2csv.ps1) + tabs.txt
  [string]$MetaJson,                        # מקור מועדף: תשובת Airtable (list_records_for_table) שמורה כקובץ JSON
  [string]$MetaCsv,                         # חלופה: דוח Meta ברמת מודעה מ-Ads Manager
  [string]$From = '2026-06-01',              # תחילת הניתוח
  [string]$Template = (Join-Path $PSScriptRoot 'dashboard.template.html'),
  [string]$Out = (Join-Path (Split-Path $PSScriptRoot) 'dashboard.html')
)
# בונה את קובץ הדאשבורד מתוך הנתונים. לא כותב לשום גיליון. טלפונים ומיילים מוחלפים במפתח מוצפן חד כיווני.
$ErrorActionPreference = 'Stop'
$fromDate = [datetime]::ParseExact($From, 'yyyy-MM-dd', $null)
$attribFrom = $fromDate.AddDays(-90)   # הרשמות מ-90 יום לפני תחילת הניתוח, לצורך שיוך Last Touch
$warnings = New-Object System.Collections.Generic.List[string]

# ---------- טעינת טאבים לפי שם ----------
$tabs = @{}
foreach ($l in [IO.File]::ReadAllLines((Join-Path $CsvDir 'tabs.txt'), [Text.Encoding]::UTF8)) {
  $p = $l -split "`t"; if ($p.Count -eq 2) { $tabs[$p[1].Trim()] = Join-Path $CsvDir ($p[0] + '.csv') }
}
function TabFile([string]$name, [switch]$Prefix) {
  $k = if ($Prefix) { $tabs.Keys | Where-Object { $_.StartsWith($name) } | Select-Object -First 1 } else { $tabs.Keys | Where-Object { $_ -eq $name } | Select-Object -First 1 }
  if (-not $k) { throw "הטאב '$name' לא נמצא. ייתכן ששמו שונה בגיליון." }
  $tabs[$k]
}
function LoadCsv([string]$file) {
  $lines = [IO.File]::ReadAllLines($file, [Text.Encoding]::UTF8)
  if ($lines.Count -lt 2) { return @() }
  $hdr = ($lines[0] | ConvertFrom-Csv -Header (1..400 | ForEach-Object { "c$_" })).PSObject.Properties | Where-Object { $_.Value -ne $null } | ForEach-Object { $_.Value }
  $seen = @{}; $names = foreach ($h in $hdr) { $n = if ([string]::IsNullOrWhiteSpace($h)) { '_' } else { $h.Trim() }; if ($seen[$n]) { $seen[$n]++; "$n`_$($seen[$n])" } else { $seen[$n] = 1; $n } }
  $lines[1..($lines.Count - 1)] | ConvertFrom-Csv -Header $names
}

# ---------- נרמול ----------
function ToDate($v) {
  if ([string]::IsNullOrWhiteSpace($v)) { return $null }
  $v = "$v".Trim()
  if ($v -match '^\d{4,5}(\.\d+)?$') { return [DateTime]::FromOADate([double]$v) }
  if ($v -match '^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})(?:[ T]+(\d{1,2}):(\d{2}))?') {
    $a = [int]$matches[1]; $b = [int]$matches[2]; $y = [int]$matches[3]; if ($y -lt 100) { $y += 2000 }
    $hh = if ($matches[4]) { [int]$matches[4] } else { 0 }; $mm = if ($matches[5]) { [int]$matches[5] } else { 0 }
    if ($v -match '[AP]M') { $t = $a; $a = $b; $b = $t; if ($v -match 'PM' -and $hh -lt 12) { $hh += 12 } }  # פורמט אמריקאי ישן
    try { return New-Object DateTime($y, $b, $a, $hh, $mm, 0) } catch { return $null }
  }
  return $null
}
$sha = [Security.Cryptography.SHA256]::Create()
function Hash([string]$s) { if (-not $s) { return '' }; (-join ($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes('slavso|' + $s)) | Select-Object -First 6 | ForEach-Object { $_.ToString('x2') })) }
function PhoneKey($v) {
  if ([string]::IsNullOrWhiteSpace($v)) { return '' }
  $v = "$v".Trim()
  if ($v -match '^[\d.]+E\+?\d+$') { $v = ([decimal][double]::Parse($v, [Globalization.CultureInfo]::InvariantCulture)).ToString('0') }
  $d = $v -replace '\D', '' -replace '^972', '' -replace '^0+', ''
  if ($d.Length -lt 8 -or $d -match '^5?0{6,}$') { return '' }
  Hash ('p' + $d)
}
function MailKey($v) { $m = "$v".Trim().ToLower(); if ($m -notmatch '^[^@\s]+@[^@\s]+\.[a-z]{2,}$') { return '' }; Hash ('m' + $m) }
function IsTest($r, [string[]]$fields) { foreach ($f in $fields) { $x = "$($r.$f)"; if ($x -match 'טסט|test|yameliautomation') { return $true } }; $false }
function Num($v) { $x = "$v" -replace '[^\d.\-]', ''; if ($x -eq '' -or $x -eq '-' -or $x -eq '.') { 0 } else { [double]$x } }
function Iso($d) { $d.ToString('yyyy-MM-ddTHH:mm') }
function Called($v) { "$v".Trim() -match '^1(\.0)?$' }

# ---------- נרשמים לוובינר ----------
# עמודת התאריך: "תאריך הוספה", ואם שמה שונה (בדצמבר 2026 היא נקראה "FF") העמודה הראשונה שיש בה תאריכים
$regRows = @(LoadCsv (TabFile 'נרשמים'))
$regDateKey = 'תאריך הוספה'
if (-not ($regRows.Count -and $regRows[0].PSObject.Properties.Name -contains $regDateKey)) {
  $sample = @($regRows | Select-Object -Last 50)
  $regDateKey = $regRows[0].PSObject.Properties.Name | Where-Object { $k = $_; $v = @($sample | Where-Object { $_.$k }); $v.Count -and -not @($v | Where-Object { -not (ToDate $_.$k) }).Count } | Select-Object -First 1
  if (-not $regDateKey) { $warnings.Add('בטאב נרשמים לא נמצאה עמודת תאריך, ולכן לא נקראו הרשמות לוובינר. כדאי לבדוק את כותרות הטאב.') }
}
$regs = foreach ($r in $(if ($regDateKey) { $regRows } else { @() })) {
  $d = ToDate $r.$regDateKey; if (-not $d -or $d -lt $attribFrom) { continue }
  if (IsTest $r 'שם פרטי', 'מייל', 'utm_source') { continue }
  [ordered]@{ d = Iso $d; kp = PhoneKey $r.'טלפון'; km = MailKey $r.'מייל'
    s = "$($r.utm_source)".Trim(); c = "$($r.utm_content)".Trim(); t = "$($r.utm_term)".Trim(); a = "$($r.utm_ad)".Trim() }
}

# ---------- משתתפי וובינר ----------
function Attendees($tab) {
  foreach ($r in (LoadCsv (TabFile $tab))) {
    $d = ToDate $r.'תאריך'; if (-not $d -or $d -lt $fromDate) { continue }
    [ordered]@{ d = Iso $d; kp = PhoneKey $r.'טלפון'; km = MailKey $r.'מייל'; call = [bool](Called $r.'שיחה') }
  }
}
$deep = @(Attendees 'הגיע 35')
$partial = @(Attendees 'הגיע פחות מ 35')

# ---------- לידים אורגניים ושיתופי פעולה ----------
$partnerRx = 'HTZONE|הייטקזון|היי טק זון|BUYME|ביימי|באיימי|בסלון|תוכנית עמית|תכנית עמית'
function PartnerName([string]$s) {
  if ($s -match 'HTZONE|הייטקזון|היי טק זון') { 'HTZONE' } elseif ($s -match 'BUYME|ביימי|באיימי') { 'BUYME' }
  elseif ($s -match 'בסלון') { 'בסלון' } elseif ($s -match 'תוכנית עמית|תכנית עמית') { 'תוכנית עמית' } else { '' }
}
$organic = foreach ($r in (LoadCsv (TabFile 'מסר 1'))) {
  $d = ToDate $r.'תאריך הוספה'; if (-not $d -or $d -lt $fromDate) { continue }
  if (IsTest $r 'שם מלא', 'מייל') { continue }
  $blob = "$($r.'מקור הגעה') $($r.'סטטוס') $($r.'Form Name') $($r.utm_source) $($r.utm_campaign)"
  $ch = if ($blob -match $partnerRx) { 'partner' } elseif ($blob -match 'gclid|gad_source|google') { 'google' } else { 'organic' }
  [ordered]@{ d = Iso $d; kp = PhoneKey $r.'טלפון'; km = MailKey $r.'מייל'; ch = $ch; p = (PartnerName $blob)
    src = "$($r.'מקור הגעה')".Trim(); call = [bool](Called $r.'שיחה') }
}

# ---------- רכישות ----------
$purch = foreach ($r in (LoadCsv (TabFile 'רכשו'))) {
  $d = ToDate $r.'תאריך'; if (-not $d -or $d -lt $fromDate) { continue }
  $amount = Num $r.'סכום'; if ($amount -le 0) { continue }
  [ordered]@{ d = Iso $d; kp = PhoneKey $r.'טלפון'; km = MailKey $r.'מייל'
    src = "$($r.'מקור הליד')".Trim(); s = "$($r.utm_source)".Trim(); c = "$($r.utm_content)".Trim(); t = "$($r.utm_term)".Trim()
    prod = "$($r.'מוצר שנרכש')".Trim(); amt = $amount; kit = Num $r.'עלות משלוח + ערכת חומרים'; pay = "$($r.'סליקה אוטומטית?')".Trim() }
}

# ---------- ספר הוצאות חודשי (טאב דוח חודשי) ----------
$monthNames = @{ 'ינואר' = 1; 'פברואר' = 2; 'מרץ' = 3; 'אפריל' = 4; 'מאי' = 5; 'יוני' = 6; 'יולי' = 7; 'אוגוסט' = 8; 'ספט' = 9; 'ספטמבר' = 9; 'אוק' = 10; 'אוקטובר' = 10; 'נוב' = 11; 'נובמבר' = 11; 'דצמ' = 12; 'דצמבר' = 12 }
$ledgerLines = [IO.File]::ReadAllLines((TabFile 'דוח חודשי' -Prefix), [Text.Encoding]::UTF8) | ForEach-Object { , @($_ | ConvertFrom-Csv -Header (1..60 | ForEach-Object { "c$_" }) | ForEach-Object { $o = $_; 1..60 | ForEach-Object { "$($o."c$_")".Trim() } }) }
$hdrRow = $ledgerLines | Where-Object { $_[0] -eq 'חודשי' } | Select-Object -First 1
$monthCols = @{}
for ($i = 1; $i -lt $hdrRow.Count; $i++) {
  if ($hdrRow[$i] -match '^(\S+)\s+(\d{2,4})$' -and $monthNames.ContainsKey($matches[1])) {
    $y = [int]$matches[2]; if ($y -lt 100) { $y += 2000 }
    $key = '{0:0000}-{1:00}' -f $y, $monthNames[$matches[1]]
    if ($key -ge $fromDate.ToString('yyyy-MM') -and $key -le (Get-Date).ToString('yyyy-MM')) { $monthCols[$key] = $i }
  }
}
$ledger = [ordered]@{}; $inCosts = $false
foreach ($row in $ledgerLines) {
  $label = $row[0]
  if ($label -eq 'עלות ליד') { $inCosts = $true; continue }
  # סוף שורות ההוצאה: השורה הראשונה שהיא מדד ולא הוצאה. כמה סמנים, כי שמות השורות בגיליון משתנים
  if ($inCosts -and $label -match '^(יחס הכנסות|ROAS|רווח|עלות לקוח|מרווח|לידים|שיחות|משתתפי)') { break }
  if ($label -in 'מכירות', 'עלות קמפיין פייסבוק', 'עלות קמפיין גוגל', 'סהכ עלויות' -or ($inCosts -and $label)) {
    $vals = [ordered]@{}; foreach ($m in ($monthCols.Keys | Sort-Object)) { $vals[$m] = [math]::Round((Num $row[$monthCols[$m]]), 2) }
    $ledger[$label] = $vals
  }
}

# בדיקת מבנה ספר ההוצאות: סכום השורות שנאספו מול שורת "סהכ עלויות" בגיליון (שכוללת גם את "עלות ליד")
$costLabels = @($ledger.Keys | Where-Object { $_ -notin 'מכירות', 'סהכ עלויות' })
$ledgerOk = $true
foreach ($m in ($monthCols.Keys | Sort-Object)) {
  $sum = ($costLabels | ForEach-Object { $ledger[$_][$m] } | Measure-Object -Sum).Sum
  $sheet = if ($ledger['סהכ עלויות']) { $ledger['סהכ עלויות'][$m] } else { 0 }
  if ($sheet -gt 0 -and [math]::Abs($sum - $sheet) -gt [math]::Max(100, $sheet * 0.05)) {
    $ledgerOk = $false
    $warnings.Add("מבנה הטאב דוח חודשי השתנה: בחודש $m סכום שורות ההוצאה ($([math]::Round($sum))) לא תואם לשורה סהכ עלויות ($([math]::Round($sheet))). ההוצאות והרווח לא יוצגו עד לבדיקה.")
    break
  }
}
if (-not $ledgerOk) { foreach ($k in $costLabels) { $ledger.Remove($k) } }
# אירועים משמעותיים: השורות שמעל שורת החודשים (למשל "חגים ואירועים", "אירועי שיווק"), טקסט לפי חודש
$events = [ordered]@{}
foreach ($row in $ledgerLines) {
  if ($row[0] -eq 'חודשי') { break }
  if (-not $row[0]) { continue }
  $vals = [ordered]@{}; foreach ($m in ($monthCols.Keys | Sort-Object)) { $v = ("$($row[$monthCols[$m]])" -replace '\s+', ' ').Trim(); if ($v) { $vals[$m] = $v } }
  if ($vals.Count) { $events[$row[0]] = $vals }
}
# ---------- דוח Meta: מ-Airtable (מועדף) או מ-CSV ----------
$dayCol = $null
if ($MetaJson) {
  $F = @{ name = 'fldqkmfH5IXnmSt1f'; start = 'fldvEwY7D786KSdBT'; end = 'fldS9TU7efsKYZJOf'; adset = 'fldPjTosVS4WLOkwL'; status = 'fldQs84D9gXDgedRr'
    results = 'fldv11SdVV2Qlydxj'; spend = 'fld9mr7c1VPDO0MWJ'; impr = 'fldFcKQsbVZ4105NQ'; reach = 'fldLOLeaeUZIbHhJf'; freq = 'fldU6c1L4eJl16ZOK'
    cpm = 'fldulJ0QrHVkPlNLW'; ctr = 'fldGJoSTlBXKSCGHD'; clicks = 'fldnmBDVmVWOK1GQH'; quality = 'fldJukf5W88R43iy8' }
  $payload = [IO.File]::ReadAllText($MetaJson, [Text.Encoding]::UTF8) | ConvertFrom-Json
  function Cell($c, $k) { $v = $c.($F[$k]); if ($v -eq $null) { '' } elseif ($v.PSObject.Properties['name']) { "$($v.name)" } else { "$v" } }
  $rows = foreach ($r in $payload.records) {
    $c = $r.cellValuesByFieldId; if (-not $c) { $c = $r.fields }
    $o = [ordered]@{ name = ((Cell $c 'name') -replace '[\u200e\u200f]', '').Trim(); adset = ((Cell $c 'adset') -replace '[\u200e\u200f]', '').Trim()
      start = (Cell $c 'start'); end = (Cell $c 'end'); day = ''; delivery = (Cell $c 'status')
      spend = Num (Cell $c 'spend'); results = Num (Cell $c 'results'); impr = Num (Cell $c 'impr'); reach = Num (Cell $c 'reach')
      clicks = Num (Cell $c 'clicks'); ctr = (Num (Cell $c 'ctr')) * 100; cpm = Num (Cell $c 'cpm'); freq = Num (Cell $c 'freq')
      quality = $(if (Cell $c 'quality') { Cell $c 'quality' } else { '-' }); engage = '-'; conv = '-' }
    if ($o.name -and $o.start -and $o.end) { $o.start = $o.start.Substring(0, 10); $o.end = $o.end.Substring(0, 10); $o }
  }
  if (-not $rows) { throw 'בטבלת Airtable לא נמצאו שורות עם שם מודעה ותאריכי דוח.' }
  if (@($rows | Where-Object { $_.start -ne $_.end }).Count -eq 0) { $dayCol = 'day'; foreach ($o in $rows) { $o.day = $o.start }; $ads = $rows }
  else {
    # הטבלה יכולה להכיל כמה דוחות מצטברים. לוקחים את האחרון (סוף מאוחר, ואז התחלה מוקדמת), שורה אחת לכל מודעה.
    $latestEnd = ($rows | ForEach-Object { $_.end } | Sort-Object | Select-Object -Last 1)
    $atEnd = @($rows | Where-Object { $_.end -eq $latestEnd }); $earliest = ($atEnd | ForEach-Object { $_.start } | Sort-Object | Select-Object -First 1)
    $seenAds = @{}; $ads = foreach ($o in $atEnd) { if ($o.start -eq $earliest -and -not $seenAds[$o.name]) { $seenAds[$o.name] = 1; $o } }
  }
  $metaStart = ($ads | ForEach-Object { $_.start } | Sort-Object | Select-Object -First 1); $metaEnd = ($ads | ForEach-Object { $_.end } | Sort-Object | Select-Object -Last 1)
  $metaFile = 'Airtable'; $metaSource = 'airtable'
} elseif ($MetaCsv) {
  $metaLines = [IO.File]::ReadAllLines($MetaCsv, [Text.Encoding]::UTF8)
  $mh = ($metaLines[0] | ConvertFrom-Csv -Header (1..200 | ForEach-Object { "c$_" })).PSObject.Properties | Where-Object { $_.Value -ne $null } | ForEach-Object { $_.Value }
  $seen = @{}; $mnames = foreach ($h in $mh) { if ($seen[$h]) { $seen[$h]++; "$h`_$($seen[$h])" } else { $seen[$h] = 1; $h } }
  $metaRows = $metaLines[1..($metaLines.Count - 1)] | Where-Object { $_.Trim() } | ConvertFrom-Csv -Header $mnames
  $dayCol = @('Day', 'Date') | Where-Object { $mnames -contains $_ } | Select-Object -First 1
  $ads = foreach ($r in $metaRows) {
    [ordered]@{ name = ("$($r.'Ad name')" -replace '[\u200e\u200f]', '').Trim(); adset = ("$($r.'Ad set name')" -replace '[\u200e\u200f]', '').Trim()
      day = if ($dayCol) { "$($r.$dayCol)" } else { '' }; delivery = "$($r.'Ad delivery')"
      spend = Num $r.'Amount spent (USD)'; results = Num $r.Results; impr = Num $r.Impressions; reach = Num $r.Reach
      clicks = Num $r.'Clicks (all)'; ctr = Num $r.'CTR (all)'; cpm = Num $r.'CPM (cost per 1,000 impressions) (USD)'; freq = Num $r.Frequency
      quality = "$($r.'Quality ranking')"; engage = "$($r.'Engagement rate ranking')"; conv = "$($r.'Conversion rate ranking')" }
  }
  $metaStart = ($metaRows | Select-Object -First 1).'Reporting starts'; $metaEnd = ($metaRows | Select-Object -First 1).'Reporting ends'
  $metaFile = (Split-Path $MetaCsv -Leaf); $metaSource = 'csv'
} else { throw 'חסר מקור לנתוני מטא: יש להעביר -MetaJson (תשובת Airtable) או -MetaCsv.' }

# ---------- בדיקות שפיות ----------
$lastPurchase = ($purch | ForEach-Object { $_.d } | Sort-Object | Select-Object -Last 1)
if ($lastPurchase -and ([datetime]$metaEnd - [datetime]$lastPurchase.Substring(0, 10)).TotalDays -gt 30) { $warnings.Add("הרכישה האחרונה בטאב רכשו היא מ-$($lastPurchase.Substring(0,10)), יותר מ-30 יום לפני סוף דוח Meta. ייתכן שהנתונים חתוכים.") }
$regsInRange = @($regs | Where-Object { $_.d -ge $metaStart -and $_.d.Substring(0, 10) -le $metaEnd -and ($_.s -match 'facebook|^fb$|^ig$|instagram') }).Count
$metaResults = ($ads | ForEach-Object { $_.results } | Measure-Object -Sum).Sum
if ($metaResults -gt 0 -and ($regsInRange * 2 -lt $metaResults -or $metaResults * 2 -lt $regsInRange)) { $warnings.Add("פער חריג: $regsInRange הרשמות ממטא בגיליון מול $metaResults תוצאות בדוח Meta.") }
if (-not $monthCols.Count) { $warnings.Add('לא נמצאו עמודות חודשים בטאב דוח חודשי. ההוצאות לא יוצגו.') }
$noKey = @($purch | Where-Object { -not $_.kp -and -not $_.km }).Count
if ($noKey) { $warnings.Add("$noKey רכישות בלי טלפון או מייל תקינים. הן ישויכו לפי שדות הרכישה בלבד.") }

$data = [ordered]@{
  generated = (Get-Date).ToString('yyyy-MM-ddTHH:mm'); from = $From
  meta = [ordered]@{ start = $metaStart; end = $metaEnd; file = $metaFile; source = $metaSource; byDay = [bool]$dayCol; ads = @($ads) }
  regs = @($regs); deep = $deep; partial = $partial; organic = @($organic); purchases = @($purch)
  ledger = $ledger; events = $events; warnings = @($warnings)
}
$json = $data | ConvertTo-Json -Depth 6 -Compress
$json = $json -replace '</', '<\/'
$html = [IO.File]::ReadAllText($Template, [Text.Encoding]::UTF8).Replace('/*__DATA__*/null', $json)
[IO.File]::WriteAllText($Out, $html, (New-Object Text.UTF8Encoding($false)))
"OK: regs=$(@($regs).Count) deep=$($deep.Count) partial=$($partial.Count) organic=$(@($organic).Count) purchases=$(@($purch).Count) ads=$(@($ads).Count) months=$($monthCols.Count)"
$warnings | ForEach-Object { "WARN: $_" }
