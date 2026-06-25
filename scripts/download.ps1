# download.ps1 - 群馬県毎月勤労統計調査 CSVダウンロード
# 出典: https://toukei.pref.gunma.jp/maikin/

$baseUrl  = "https://toukei.pref.gunma.jp/maikin"
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$outDir    = Join-Path $scriptDir "..\data\csv"

if (-not (Test-Path $outDir)) {
    New-Item -ItemType Directory -Force -Path $outDir | Out-Null
}

# CSVが提供されている月リストを動的生成 (令和6年4月〜当月)
# 訂正版 (teisei) が出ている月のみ例外指定
$teiseiMonths = @("202406")

$schedule = @()
$cur = [datetime]"2024-04-01"
$end = (Get-Date).Date.AddDays(1 - (Get-Date).Day)  # 当月1日
while ($cur -le $end) {
    $ym   = $cur.ToString("yyyyMM")
    $suf  = if ($teiseiMonths -contains $ym) { "teisei_" } else { "_" }
    $year = $cur.ToString("yyyy")
    $schedule += @{ ym=$ym; year=$year; suf=$suf }
    $cur = $cur.AddMonths(1)
}

$ok = 0; $skip = 0; $fail = 0

foreach ($item in $schedule) {
    foreach ($tbl in @("dai1", "dai2")) {
        $fname   = "${tbl}$($item.suf)$($item.ym).csv"
        $url     = "$baseUrl/$($item.year)/$fname"
        $outFile = Join-Path $outDir $fname

        if (Test-Path $outFile) {
            Write-Host "SKIP $fname" -ForegroundColor DarkGray
            $skip++
        } else {
            try {
                Invoke-WebRequest -Uri $url -OutFile $outFile -UseBasicParsing -ErrorAction Stop
                Write-Host "OK   $fname" -ForegroundColor Green
                $ok++
            } catch {
                Write-Warning "FAIL $url"
                $fail++
            }
        }
    }
}

Write-Host ""
Write-Host "CSV完了: OK=$ok  SKIP=$skip  FAIL=$fail"

# ---- XLSXダウンロード (2022/01〜2024/03) ----
$xlsxDir = Join-Path $scriptDir "..\data\xlsx"
if (-not (Test-Path $xlsxDir)) { New-Item -ItemType Directory -Force -Path $xlsxDir | Out-Null }

$xlsxMonths = @()
foreach ($y in @("2022","2023")) {
    for ($m = 1; $m -le 12; $m++) { $xlsxMonths += @{ ym=("{0}{1:D2}" -f $y,$m); year=$y } }
}
for ($m = 1; $m -le 3; $m++) { $xlsxMonths += @{ ym=("2024{0:D2}" -f $m); year="2024" } }

$ok2=0; $skip2=0; $fail2=0
foreach ($item in $xlsxMonths) {
    $fname   = "mik$($item.ym).xlsx"
    $url     = "$baseUrl/$($item.year)/$fname"
    $outFile = Join-Path $xlsxDir $fname
    if (Test-Path $outFile) {
        Write-Host "SKIP $fname" -ForegroundColor DarkGray; $skip2++
    } else {
        try {
            Invoke-WebRequest -Uri $url -OutFile $outFile -UseBasicParsing -ErrorAction Stop
            Write-Host "OK   $fname" -ForegroundColor Green; $ok2++
        } catch {
            Write-Warning "FAIL $url"; $fail2++
        }
    }
}
Write-Host ""
Write-Host "XLSX完了: OK=$ok2  SKIP=$skip2  FAIL=$fail2"
