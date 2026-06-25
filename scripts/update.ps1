# update.ps1 - Generates wage-dashboard/data/maikin.js
# Requires: ImportExcel module

$dataDir  = "$PSScriptRoot\..\data"
$csvDir   = "$dataDir\csv"
$xlsxDir  = "$dataDir\xlsx"
$outFile  = "$dataDir\maikin.js"

function Get-IndustryKey($raw) {
    $s = "$raw" -replace '\s+', ''
    if ($s -match '調.*産.*業.*計')           { return '調査産業計' }
    if ($s -match '製造業')                   { return '製造業' }
    if ($s -match '建設業')                   { return '建設業' }
    if ($s -match '電気.*ガス|ガス.*電気')    { return '電気・ガス等' }
    if ($s -match '情報通信')                 { return '情報通信業' }
    if ($s -match '運輸.*郵便|郵便.*運輸')    { return '運輸業・郵便業' }
    if ($s -match '卸売.*小売|小売.*卸売')    { return '卸売業・小売業' }
    if ($s -match '金融.*保険|保険.*金融')    { return '金融業・保険業' }
    if ($s -match '不動産')                   { return '不動産業等' }
    if ($s -match '学術.*研究|研究.*学術')    { return '学術研究等' }
    if ($s -match '宿泊.*飲食|飲食.*宿泊')    { return '宿泊・飲食業' }
    if ($s -match '生活.*娯楽|娯楽.*生活')    { return '生活・娯楽業' }
    if ($s -match '教育.*学習|学習.*教育')    { return '教育・学習支援' }
    if ($s -match '医療.*福祉|福祉.*医療')    { return '医療・福祉' }
    if ($s -match '複合')                     { return '複合サービス' }
    if ($s -match 'その他.*サービス|サービス.*その他') { return 'その他サービス' }
    return $null
}

function Parse-Num($s) {
    $t = "$s".Trim() -replace '^[rR]', '' -replace ',', ''
    if ($t -eq '' -or $t -eq '-' -or $t -eq '－' -or $t -eq '…' -or $t -eq '－') { return 'null' }
    if ($t -match '^-?[\d.]+$') { return $t }
    return 'null'
}

# Detect: P3 or P4 has industry names (0-based idx 2 or 3)
function Get-ExcelNameIdx($rows) {
    $testRows = $rows | Where-Object { "$($_.P3)".Trim() -ne "" } | Select-Object -First 8
    $cnt = ($testRows | Where-Object { (Get-IndustryKey "$($_.P3)") -ne $null } | Measure-Object).Count
    if ($cnt -gt 0) { return 2 }
    return 3
}

function Parse-Excel-Wages($xlPath) {
    $result = [ordered]@{}
    $rows = Import-Excel -Path $xlPath -WorksheetName "第１表" -NoHeader
    $nameIdx = Get-ExcelNameIdx $rows  # 0-based: 2=new(P3=name), 3=old(P4=name)
    $n = $nameIdx + 1                  # 1-based P column number for name
    $seenTotal = $false
    foreach ($row in $rows) {
        $name = "$($row.("P$n"))".Trim()
        if (-not $name) { continue }
        $key = Get-IndustryKey $name
        if ($key -eq '調査産業計') {
            if ($seenTotal) { break }
            $seenTotal = $true
        }
        if (-not $key) { continue }
        $result[$key] = [ordered]@{
            total     = Parse-Num $row.("P$($n+1)")
            regular   = Parse-Num $row.("P$($n+2)")
            scheduled = Parse-Num $row.("P$($n+3)")
            overtime  = Parse-Num $row.("P$($n+4)")
            special   = Parse-Num $row.("P$($n+5)")
            male      = Parse-Num $row.("P$($n+6)")
            female    = Parse-Num $row.("P$($n+9)")
        }
    }
    return $result
}

function Parse-Excel-Hours($xlPath) {
    $result = [ordered]@{}
    $rows = Import-Excel -Path $xlPath -WorksheetName "第２表" -NoHeader
    $nameIdx = Get-ExcelNameIdx $rows  # 0-based: 2=new(P3=name), 3=old(P4=name)
    $n = $nameIdx + 1                  # 1-based P column number for name
    $seenTotal = $false
    foreach ($row in $rows) {
        $name = "$($row.("P$n"))".Trim()
        if (-not $name) { continue }
        $key = Get-IndustryKey $name
        if ($key -eq '調査産業計') {
            if ($seenTotal) { break }
            $seenTotal = $true
        }
        if (-not $key) { continue }
        $result[$key] = [ordered]@{
            days        = Parse-Num $row.("P$($n+1)")
            total       = Parse-Num $row.("P$($n+2)")
            scheduled   = Parse-Num $row.("P$($n+3)")
            overtime    = Parse-Num $row.("P$($n+4)")
            daysMale    = Parse-Num $row.("P$($n+5)")
            totalMale   = Parse-Num $row.("P$($n+6)")
            otMale      = Parse-Num $row.("P$($n+8)")
            daysFemale  = Parse-Num $row.("P$($n+9)")
            totalFemale = Parse-Num $row.("P$($n+10)")
            otFemale    = Parse-Num $row.("P$($n+12)")
        }
    }
    return $result
}

function Parse-CSV-Wages($csvPath) {
    $result = [ordered]@{}
    $rows = Import-Csv -Path $csvPath -Encoding Default
    $seenTotal = $false
    foreach ($row in $rows) {
        $name = "$($row.'産業')".Trim()
        if (-not $name) { continue }
        $key = Get-IndustryKey $name
        if ($key -eq '調査産業計') {
            if ($seenTotal) { break }
            $seenTotal = $true
        }
        if (-not $key) { continue }
        $result[$key] = [ordered]@{
            total     = Parse-Num $row.'現金給与総額/計（円）'
            regular   = Parse-Num $row.'き ま っ て支給する給与/計（円）'
            scheduled = Parse-Num $row.'所定内給与/計（円）'
            overtime  = Parse-Num $row.'超過労働給与/計（円）'
            special   = Parse-Num $row.'特別に支払われた給与/計（円）'
            male      = Parse-Num $row.'現金給与総額/男（円）'
            female    = Parse-Num $row.'現金給与総額/女（円）'
        }
    }
    return $result
}

function Parse-CSV-Hours($csvPath) {
    $result = [ordered]@{}
    $rows = Import-Csv -Path $csvPath -Encoding Default
    $seenTotal = $false
    foreach ($row in $rows) {
        $name = "$($row.'産業')".Trim()
        if (-not $name) { continue }
        $key = Get-IndustryKey $name
        if ($key -eq '調査産業計') {
            if ($seenTotal) { break }
            $seenTotal = $true
        }
        if (-not $key) { continue }
        $result[$key] = [ordered]@{
            days        = Parse-Num $row.'出勤日数/計（日）'
            total       = Parse-Num $row.'総実労働時間/計（時間）'
            scheduled   = Parse-Num $row.'所定内労働時間/計（時間）'
            overtime    = Parse-Num $row.'所定外労働時間/計（時間）'
            daysMale    = Parse-Num $row.'出勤日数/男（日）'
            totalMale   = Parse-Num $row.'総実労働時間/男（時間）'
            otMale      = Parse-Num $row.'所定外労働時間/男（時間）'
            daysFemale  = Parse-Num $row.'出勤日数/女（日）'
            totalFemale = Parse-Num $row.'総実労働時間/女（時間）'
            otFemale    = Parse-Num $row.'所定外労働時間/女（時間）'
        }
    }
    return $result
}

# ---- Collect all months ----
$allMonths = @{}

# XLSX (2022/01 - 2024/03)
Get-ChildItem -Path $xlsxDir -Filter "mik*.xlsx" | Sort-Object Name | ForEach-Object {
    if ($_.Name -match 'mik(\d{6})\.xlsx') {
        $ym = $Matches[1]
        Write-Host "XLSX $ym" -NoNewline
        $w = Parse-Excel-Wages $_.FullName
        $h = Parse-Excel-Hours $_.FullName
        Write-Host "  wages=$($w.Count) hours=$($h.Count)"
        $allMonths[$ym] = @{ wages=$w; hours=$h }
    }
}

# CSV (2024/04+): pair dai1 and dai2 by yyyymm
$d1 = @{}; $d2 = @{}
Get-ChildItem -Path $csvDir -Filter "*.csv" | ForEach-Object {
    if ($_.Name -match 'dai1[^_]*_(\d{6})\.csv') { $d1[$Matches[1]] = $_.FullName }
    if ($_.Name -match 'dai2[^_]*_(\d{6})\.csv') { $d2[$Matches[1]] = $_.FullName }
}
foreach ($ym in ($d1.Keys | Sort-Object)) {
    if (-not $d2.ContainsKey($ym)) { continue }
    Write-Host "CSV  $ym" -NoNewline
    $w = Parse-CSV-Wages  $d1[$ym]
    $h = Parse-CSV-Hours  $d2[$ym]
    Write-Host "  wages=$($w.Count) hours=$($h.Count)"
    $allMonths[$ym] = @{ wages=$w; hours=$h }
}

$sortedMonths = [string[]]($allMonths.Keys | Sort-Object)
$latest = $sortedMonths[-1]
$generated = (Get-Date).ToString('yyyy-MM-dd')
$industries = @(
    '調査産業計','製造業','建設業','電気・ガス等','情報通信業',
    '運輸業・郵便業','卸売業・小売業','金融業・保険業','不動産業等',
    '学術研究等','宿泊・飲食業','生活・娯楽業','教育・学習支援',
    '医療・福祉','複合サービス','その他サービス'
)

$sb = [System.Text.StringBuilder]::new()
[void]$sb.AppendLine("// Auto-generated by update.ps1")
[void]$sb.AppendLine("window.MAIKIN_DATA = {")
[void]$sb.AppendLine("  meta: {")
[void]$sb.AppendLine("    generated: `"$generated`",")
[void]$sb.AppendLine("    source: `"https://toukei.pref.gunma.jp/maikin/`",")
[void]$sb.AppendLine("    latest: `"$latest`"")
[void]$sb.AppendLine("  },")
$monthsJson  = '"' + ($sortedMonths -join '","') + '"'
$industJson  = '"' + ($industries -join '","') + '"'
[void]$sb.AppendLine("  months: [$monthsJson],")
[void]$sb.AppendLine("  industries: [$industJson],")

$sections = @('wages','hours')
for ($si = 0; $si -lt $sections.Count; $si++) {
    $section = $sections[$si]
    $sComma  = if ($si -lt $sections.Count - 1) { ',' } else { '' }
    [void]$sb.AppendLine("  ${section}: {")
    $mLast = $sortedMonths[-1]
    foreach ($ym in $sortedMonths) {
        $mc = if ($ym -ne $mLast) { ',' } else { '' }
        [void]$sb.AppendLine("    `"$ym`": {")
        $iLast = $industries[-1]
        foreach ($ind in $industries) {
            $ic = if ($ind -ne $iLast) { ',' } else { '' }
            $entry = $allMonths[$ym][$section][$ind]
            if ($entry) {
                if ($section -eq 'wages') {
                    [void]$sb.AppendLine("      `"$ind`": {total:$($entry.total),regular:$($entry.regular),scheduled:$($entry.scheduled),overtime:$($entry.overtime),special:$($entry.special),male:$($entry.male),female:$($entry.female)}$ic")
                } else {
                    [void]$sb.AppendLine("      `"$ind`": {days:$($entry.days),total:$($entry.total),scheduled:$($entry.scheduled),overtime:$($entry.overtime),daysMale:$($entry.daysMale),totalMale:$($entry.totalMale),otMale:$($entry.otMale),daysFemale:$($entry.daysFemale),totalFemale:$($entry.totalFemale),otFemale:$($entry.otFemale)}$ic")
                }
            } else {
                [void]$sb.AppendLine("      `"$ind`": {}$ic")
            }
        }
        [void]$sb.AppendLine("    }$mc")
    }
    [void]$sb.AppendLine("  }$sComma")
}
[void]$sb.AppendLine("};")
$js = $sb.ToString()

$path = $outFile
$utf8bom = New-Object System.Text.UTF8Encoding $true
[System.IO.File]::WriteAllText($path, $sb.ToString(), $utf8bom)
Write-Host "`nGenerated: $outFile ($($sortedMonths.Count) months, latest=$latest)"