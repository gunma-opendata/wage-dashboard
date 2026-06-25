# download.ps1 - 群馬県毎月勤労統計調査 CSVダウンロード
# 出典: https://toukei.pref.gunma.jp/maikin/

$baseUrl  = "https://toukei.pref.gunma.jp/maikin"
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$outDir    = Join-Path $scriptDir "..\data\csv"

if (-not (Test-Path $outDir)) {
    New-Item -ItemType Directory -Force -Path $outDir | Out-Null
}

# CSVが提供されている月リスト (令和6年4月〜令和8年3月)
$schedule = @(
    # 2024 (令和6年) 4月〜12月  ※通常=suf"_"、訂正版=suf"teisei_"
    @{ ym="202404"; year="2024"; suf="_" },
    @{ ym="202405"; year="2024"; suf="_" },
    @{ ym="202406"; year="2024"; suf="teisei_" },  # 訂正版
    @{ ym="202407"; year="2024"; suf="_" },
    @{ ym="202408"; year="2024"; suf="_" },
    @{ ym="202409"; year="2024"; suf="_" },
    @{ ym="202410"; year="2024"; suf="_" },
    @{ ym="202411"; year="2024"; suf="_" },
    @{ ym="202412"; year="2024"; suf="_" },
    # 2025 (令和7年) 1月〜12月
    @{ ym="202501"; year="2025"; suf="_" },
    @{ ym="202502"; year="2025"; suf="_" },
    @{ ym="202503"; year="2025"; suf="_" },
    @{ ym="202504"; year="2025"; suf="_" },
    @{ ym="202505"; year="2025"; suf="_" },
    @{ ym="202506"; year="2025"; suf="_" },
    @{ ym="202507"; year="2025"; suf="_" },
    @{ ym="202508"; year="2025"; suf="_" },
    @{ ym="202509"; year="2025"; suf="_" },
    @{ ym="202510"; year="2025"; suf="_" },
    @{ ym="202511"; year="2025"; suf="_" },
    @{ ym="202512"; year="2025"; suf="_" },
    # 2026 (令和8年) 1月〜3月
    @{ ym="202601"; year="2026"; suf="_" },
    @{ ym="202602"; year="2026"; suf="_" },
    @{ ym="202603"; year="2026"; suf="_" }
)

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
