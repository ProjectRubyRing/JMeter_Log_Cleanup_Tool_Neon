#Requires -Version 5.1
# Convert-CleanupReportToExcel.ps1 の読み取りと Excel 書式を検証する。
$ErrorActionPreference = 'Stop'

$script:PassCount = 0
$script:FailCount = 0

function Write-Pass {
    param([string]$Message)
    $script:PassCount++
    Write-Host "[PASS] $Message"
}

function Write-Fail {
    param([string]$Message)
    $script:FailCount++
    Write-Host "[FAIL] $Message"
}

function Assert-Equal {
    param($Actual, $Expected, [string]$Message)
    if ($Actual -eq $Expected) {
        Write-Pass $Message
    }
    else {
        Write-Fail "$Message (actual=[$Actual], expected=[$Expected])"
    }
}

function Assert-True {
    param([bool]$Condition, [string]$Message)
    if ($Condition) {
        Write-Pass $Message
    }
    else {
        Write-Fail $Message
    }
}

$converter = Join-Path (Split-Path -Parent $PSScriptRoot) 'Convert-CleanupReportToExcel.ps1'
if (-not (Test-Path -LiteralPath $converter)) {
    $converter = Join-Path (Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)) 'Convert-CleanupReportToExcel.ps1'
}
. $converter

Assert-Equal (ConvertFrom-TsvEscaped 'a\tb\\c\n') ("a" + "`t" + "b\c" + "`n") 'TSVアンエスケープ'
Assert-Equal (Format-ByteSize 0) '0 B' '0 バイト'
Assert-Equal (Format-ByteSize 1023) '1023 B' '1023 バイト'
Assert-Equal (Format-ByteSize 1024) '1.0 KB' '1024 バイト'
Assert-Equal (Format-ByteSize 1536) '1.5 KB' '1536 バイト'
Assert-Equal (Format-ByteSize 1048524) '1023.9 KB' '繰り上げ直前'
Assert-Equal (Format-ByteSize 1048525) '1.0 MB' '1024.0 KB ちょうどは 1.0 MB へ繰り上げ'
Assert-Equal (Format-ByteSizeJa 6) '6 バイト' 'バイト表記'
Assert-Equal (Get-ReclaimPercentText -ReclaimBytes 6 -TotalBytes 30 -MissingCount 0) '20.0%' '見込の割合'
Assert-Equal (Get-ReclaimPercentText -ReclaimBytes 6 -TotalBytes 30 -MissingCount 2) '一部不明' 'サイズ不明のときは割合を出さない'
Assert-Equal (Get-ReclaimPercentText -ReclaimBytes 0 -TotalBytes 0 -MissingCount 0) '' '分母 0 は空'

$fixture = @'
================================================================================
ログ削除対象一覧・ディスク容量レポート
================================================================================
実行日時                : 2026-11-28 10:00:00 JST
対象ベースディレクトリ  : /mnt/logs
削除基準                : 2026-11-28 00:00:00 より前に更新されたファイル
除外ルール              : current シンボリックリンク自体は削除対象外
                          current シンボリックリンクの指すディレクトリおよびその配下すべてを削除対象外
削除対象ファイル総数    : 1 件
削除対象ディレクトリ総数: 1 件
スキャン警告件数        : 2

[スキャン警告詳細]
  循環シンボリックリンクを検出しました (削除対象から除外します): /mnt/logs/front/logs/sf-api/mid/current
  ログ検索中にエラーが発生しました (exit=1): /mnt/logs/front/logs/intra-api

[検出された current シンボリックリンク (除外対象)]
  /mnt/logs/front/logs/intra-web/mid/current -> /mnt/logs/front/logs/intra-web/mid/active
  /mnt/logs/front/logs/sf-api/mid/current -> (循環シンボリックリンク: リンク自体を除外)

[サービス別 削除対象件数]
対象ディレクトリ  ファイル合計      (mid以外)      (mid配下) 空ディレクトリ
--------------------------------
/mnt/logs/front/logs/intra-web  1 件  0 件  1 件  1 件
/mnt/logs/front/logs/intra-api  0 件  0 件  0 件  0 件 [ディレクトリなし]
合計  1 件  0 件  1 件  1 件

[削除前のディスク容量]
--- ファイルシステム容量 (df -hP) ---
Filesystem      Size  Used Avail Use% Mounted on
/dev/sda1        50G   20G   28G  42% /mnt/logs
--- 対象ディレクトリ使用量 (du -sh) ---
12K	/mnt/logs
(注意: 一部ディレクトリの参照権限不足等により概算値の可能性があります)

[削除対象ファイル一覧 (フルパス) : 1 件]
/mnt/logs/front/logs/intra-web/mid/old.log

[削除対象ディレクトリ一覧 (フルパス) : 1 件]
/mnt/logs/front/logs/intra-web/mid/empty

================================================================================
[ディレクトリ構造・ファイルサイズ・ディレクトリサイズ]
================================================================================
取得時点            : 削除実行前
INVENTORY_TSV_BEGIN
H	version	1
H	base_dir	/mnt/logs
S	front	intra-web	/mnt/logs/front/logs/intra-web	1	30	2	2	1	0
S	front	intra-api	/mnt/logs/front/logs/intra-api	0	0	0	0	0	0
E	-	-	D	/mnt/logs		10	30	2026-11-28 09:00:00	0
E	front	intra-web	D	/mnt/logs/front/logs/intra-web		10	20	2026-11-28 09:00:00	3
E	front	intra-web	F	/mnt/logs/front/logs/intra-web/mid/old.log		6	6	2026-11-27 01:00:00	5
E	front	intra-web	F	/mnt/logs/front/logs/intra-web/a\tb.log		4	4	2026-11-28 09:00:00	4
E	front	intra-web	L	/mnt/logs/front/logs/intra-web/mid/current	active	6	6	2026-11-28 09:00:00	5
INVENTORY_TSV_END

================================================================================
[削除実行結果]
削除完了日時            : 2026-11-28 10:05:00 JST
削除済みファイル数      : 0 件 (スキップ: 1 件, 失敗: 1 件)
削除済みディレクトリ数  : 1 件 (スキップ: 0 件, 失敗: 0 件)

[削除失敗・スキップ詳細]
F	失敗	/mnt/logs/front/logs/intra-web/mid/old.log
F	スキップ	/mnt/logs/front/logs/intra-web/mid/missing.log

[削除後のディスク容量]
--- 対象ディレクトリ使用量 (du -sh) ---
(取得失敗)
'@

$report = ConvertFrom-CleanupReportText -Text $fixture
$limitedFixture = $fixture.Replace("H`tversion`t1", "H`tversion`t1`nH`tmax_depth`t3")
$limitedReport = ConvertFrom-CleanupReportText -Text $limitedFixture
Assert-True (($limitedReport.Warnings -join "`n") -match '深さ 3 までです。ディレクトリサイズは配下のファイルとシンボリックリンクの見かけサイズの合計') '深さ制限を警告に表示'
Assert-True (($limitedReport.Analytics.Findings -join "`n") -match '深さ 3 まで') '深さ制限を所見に表示'
Assert-True ($null -ne $report.Analytics.Retention) '深さ無制限では保持の内訳を出す'
Assert-True ($null -eq $limitedReport.Analytics.Retention) '深さ制限では保持の内訳を出さない'
Assert-True (($limitedReport.Analytics.Findings -join "`n") -notmatch '削除対象のファイルとシンボリックリンクは') '深さ制限では保持の内訳の所見を出さない'
Assert-True (@($report.Analytics.TierRows | Where-Object { -not $_.ReclaimKnown }).Count -eq 0) '深さ無制限では層ごとの削除見込を出す'
Assert-True (@($limitedReport.Analytics.TierRows | Where-Object { $_.ReclaimKnown }).Count -eq 0) '深さ制限では層ごとの削除見込を出さない'
Assert-True ($null -eq $limitedReport.Analytics.TopReclaim) '深さ制限では削除見込の最大サービスを出さない'

$deepRemoved = @(($fixture -split "`r?`n") | Where-Object { -not ($_.StartsWith("E`t") -and [int]$_.Split("`t")[-1] -gt 1) }) -join "`n"
$missingReport = ConvertFrom-CleanupReportText -Text $deepRemoved
Assert-True (($missingReport.Analytics.QualityNotes -join "`n") -match 'パスが構造一覧にありません') '深さ無制限では構造に無いサービスを指摘'
$shallowReport = ConvertFrom-CleanupReportText -Text $deepRemoved.Replace("H`tversion`t1", "H`tversion`t1`nH`tmax_depth`t1")
Assert-True (($shallowReport.Analytics.QualityNotes -join "`n") -notmatch 'パスが構造一覧にありません') '深さ 3 未満ではサービスが構造に無くても指摘しない'
Assert-Equal $report.Headers['実行日時'] '2026-11-28 10:00:00 JST' '実行日時'
Assert-True ($report.Headers['除外ルール'] -match '配下すべてを削除対象外') '除外ルールの継続行'
Assert-Equal (Get-HeaderInt $report.Headers 'スキャン警告件数') 2 'スキャン警告件数'
Assert-Equal $report.CurrentLinks.Count 2 'currentリンク件数'
Assert-True (-not $report.CurrentLinks[0].Warning) '正常なcurrentリンクは警告ではない'
Assert-True ([bool]$report.CurrentLinks[1].Warning) '循環リンクは警告'

$namedCycle = @'
実行日時                : 2026-11-28 10:00:00 JST
対象ベースディレクトリ  : /logs
削除基準                : 2026-11-28 00:00:00 より前に更新されたファイル
削除対象ファイル総数    : 0 件
削除対象ディレクトリ総数: 0 件

[検出された current シンボリックリンク (除外対象)]
  /logs/front/logs/intra-web/mid/current -> /logs/front/logs/intra-web/mid/循環
  /logs/front/logs/sf-api/mid/current -> (循環シンボリックリンク: リンク自体を除外)
  /logs/front/logs/intra-api/mid/current -> /logs/missing (リンク先が存在しません: リンク自体を除外)

[削除対象ファイル一覧 (フルパス) : 0 件]
(なし)

[削除対象ディレクトリ一覧 (フルパス) : 0 件]
(なし)

INVENTORY_TSV_BEGIN
S	front	intra-web	/logs/front/logs/intra-web	1	40	1	1	1	0
E	front	intra-web	D	/logs/front/logs/intra-web/mid/循環		10	40	2026-11-20 00:00:00	5
E	front	intra-web	F	/logs/front/logs/intra-web/mid/循環/old.log		8	8	2026-11-20 00:00:00	6
INVENTORY_TSV_END
'@
$namedCycleReport = ConvertFrom-CleanupReportText -Text $namedCycle
Assert-True (-not [bool]$namedCycleReport.CurrentLinks[0].Warning) 'パスに循環という文字があっても警告ではない'
Assert-True ([bool]$namedCycleReport.CurrentLinks[1].Warning) '括弧付きの循環記録は警告'
Assert-True ([bool]$namedCycleReport.CurrentLinks[2].Warning) '存在しないリンク先は警告'
Assert-Equal (Get-CurrentTargetPath $namedCycleReport.CurrentLinks[2]) '/logs/missing' '存在しないリンク先からパスだけ取る'
Assert-Equal ([int64]$namedCycleReport.Analytics.ProtectedBytes) ([int64]40) '循環というディレクトリ名の保護先を数える'
Assert-Equal (@($report.ServiceSummaries | Where-Object { -not $_.IsTotal }).Count) 2 'サービス集計行'
Assert-True (@($report.ServiceSummaries | Where-Object { $_.Note -match 'ディレクトリなし' }).Count -eq 1) 'ディレクトリなし注記'
Assert-Equal $report.DeleteFiles.Count 1 '削除対象ファイル'
Assert-Equal $report.DeleteDirs.Count 1 '削除対象ディレクトリ'
Assert-Equal $report.InventoryServices.Count 2 'インベントリのサービス行'
Assert-Equal $report.InventoryEntries.Count 5 'インベントリの構造行'
$tabEntry = @($report.InventoryEntries | Where-Object { $_.Path -eq ("/mnt/logs/front/logs/intra-web/a" + "`t" + "b.log") })
Assert-Equal $tabEntry.Count 1 'タブを含むパスを復元'
Assert-Equal $tabEntry[0].OwnBytes 4 'タブを含むファイルのサイズ'
Assert-Equal $report.Deletion.FilesFailed 1 '削除失敗件数'
Assert-Equal $report.Deletion.FilesSkipped 1 '削除スキップ件数'
Assert-True (@($report.DiskAfter) -contains '(取得失敗)') '削除後ディスクの失敗行'
Assert-True (@($report.Warnings).Count -ge 4) '警告一覧に注意が集まる'
Assert-Equal $report.ScanWarningDetails.Count 2 'スキャン警告詳細'
Assert-Equal $report.DeleteIssues.Count 2 '削除失敗・スキップ詳細'
Assert-Equal $report.DeleteIssues[0].Status '失敗' '失敗の状態'
Assert-Equal $report.DeleteIssues[0].Path '/mnt/logs/front/logs/intra-web/mid/old.log' '失敗パス'
Assert-Equal ([int64]$report.Analytics.ReclaimFileBytes) ([int64]6) '削除見込バイト'
Assert-Equal ([int]$report.Analytics.ReclaimFileMissing) 0 '見込のサイズ不明件数'
Assert-Equal ([int]$report.Analytics.DfUsePercent) 42 'df 使用率'
Assert-Equal $report.Analytics.DuBefore '12K（/mnt/logs）' '削除前 du'
Assert-True ([bool]$report.Analytics.DuAfterFailed) '削除後 du は取得失敗'
Assert-Equal $report.Analytics.HeaviestAge.Name '1〜7日前' '削除見込が最も多い経過'
$findingText = [string]($report.Analytics.Findings -join "`n")
Assert-True ($findingText.Contains('6 バイト')) '所見に削除見込'
Assert-True ($findingText.Contains('20.0%')) '所見に割合'
Assert-True ($findingText.Contains('1〜7日前')) '所見に経過'
Assert-True ($findingText.Contains('成功してサイズも分かる対象は 0 バイトです。サイズ不明の成功分があるため、空いた合計は確定できません。')) '実回収は未確定'
Assert-Equal ([int]$report.Analytics.Retention.CandidateCount) 1 '保持内訳の削除対象件数'
Assert-Equal ([int64]$report.Analytics.Retention.CandidateBytes) ([int64]6) '保持内訳の削除対象サイズ'
Assert-Equal ([int]$report.Analytics.Retention.FreshCount) 2 '基準日以降は2件'
Assert-Equal ([int64]$report.Analytics.Retention.FreshBytes) ([int64]10) '基準日以降は10バイト'
Assert-Equal ([int]$report.Analytics.Retention.ProtectedOldCount) 0 '保護で残る古いファイルは0'
Assert-Equal ([int]$report.Analytics.ProtectedNestedSkipped) 0 '入れ子の保護先は無い'
Assert-True ($findingText.Contains('サービス行と構造行の不一致')) '手製フィクスチャの不整合を所見に書く'
Assert-True ($findingText.Contains('件数の不一致はありません。')) '件数の一致は別の所見として残す'
$frontTier = @($report.Analytics.TierRows | Where-Object { $_.Tier -eq 'front' })[0]
$backTier = @($report.Analytics.TierRows | Where-Object { $_.Tier -eq 'back' })[0]
Assert-Equal ([int]$frontTier.Present) 1 'front の存在するサービス'
Assert-Equal ([int64]$frontTier.Reclaim) ([int64]6) 'front の削除見込'
Assert-True (-not [bool]$backTier.HasRow) 'back のサービス行は無い'
$qualityText = [string]($report.Analytics.QualityNotes -join "`n")
Assert-True ($qualityText.Contains('30') -and $qualityText.Contains('20')) 'サービスサイズと構造行の差を検出'

$overlap = @'
実行日時                : 2026-11-28 10:00:00 JST
対象ベースディレクトリ  : /logs
削除基準                : 2026-11-28 00:00:00 より前に更新されたファイル
削除対象ファイル総数    : 0 件
削除対象ディレクトリ総数: 0 件

[検出された current シンボリックリンク (除外対象)]
  /logs/front/logs/intra-web/mid/current -> /logs/parent
  /logs/front/logs/intra-web/mid/task/current -> /logs/parent/child

[保護範囲の注意]
  current のリンク先が mid の外です。リンク先とその配下は削除しません: /logs/front/logs/intra-web/mid/current -> /logs/parent

[削除対象ファイル一覧 (フルパス) : 0 件]
(なし)

[削除対象ディレクトリ一覧 (フルパス) : 0 件]
(なし)

INVENTORY_TSV_BEGIN
S	front	intra-web	/logs/front/logs/intra-web	1	9	1	1	0	0
E	front	intra-web	D	/logs/front/logs/intra-web		0	9	2026-11-28 00:00:00	3
E	front	intra-web	D	/logs/parent		10	80	2026-11-20 00:00:00	1
E	front	intra-web	D	/logs/parent/child		10	40	2026-11-20 00:00:00	2
E	front	intra-web	F	/logs/parent/old.log		15	15	2026-11-20 00:00:00	2
E	front	intra-web	F	/logs/parent/child/old.log		7	7	2026-11-20 00:00:00	3
E	front	intra-web	F	/logs/front/logs/intra-web/stale.log		9	9	2026-11-01 00:00:00	4
INVENTORY_TSV_END
'@
$overlapReport = ConvertFrom-CleanupReportText -Text $overlap
Assert-Equal ([int64]$overlapReport.Analytics.ProtectedBytes) ([int64]80) '入れ子の保護は外側だけ'
Assert-Equal ([int]$overlapReport.Analytics.ProtectedNestedSkipped) 1 '内側のリンク先は足さない'
Assert-Equal ([int]$overlapReport.Analytics.Retention.ProtectedOldCount) 2 '保護された古いファイルは2件'
Assert-Equal ([int64]$overlapReport.Analytics.Retention.ProtectedOldBytes) ([int64]22) '保護された古いファイルは22バイト'
Assert-Equal ([int]$overlapReport.Analytics.Retention.UnexplainedCount) 1 '保護先に無い古いファイル'
Assert-Equal $overlapReport.ProtectionNotes.Count 1 '保護範囲の注意を読む'
Assert-True (@($overlapReport.Warnings | Where-Object { $_ -match '保護範囲' }).Count -eq 1) '保護範囲は注意に入る'
$overlapFindings = [string]($overlapReport.Analytics.Findings -join "`n")
Assert-True ($overlapFindings.Contains('残している世代が想定どおりか確認してください。')) '保護の方が大きいときは確認を促す'

$old = @'
実行日時                : 2026-11-28 11:00:00 JST
対象ベースディレクトリ  : /mnt/logs
削除対象ファイル総数    : 1 件
削除対象ディレクトリ総数: 0 件

[削除対象ファイル一覧 (フルパス) : 1 件]
/mnt/logs/front/logs/intra-web/old.log

[削除対象ディレクトリ一覧 (フルパス) : 0 件]
(なし)

================================================================================
[削除実行結果]
ステータス: ユーザー確認によりキャンセル (削除未実行)
'@
$oldReport = ConvertFrom-CleanupReportText -Text $old
Assert-Equal $oldReport.DeleteFiles.Count 1 '旧形式でもファイル一覧を読める'
Assert-Equal $oldReport.DeleteDirs.Count 0 '(なし) は空一覧'
Assert-Equal $oldReport.InventoryEntries.Count 0 'サイズ節が無いレポート'
Assert-True ($oldReport.Deletion.Status -match 'キャンセル') 'キャンセルステータス'
Assert-True (@($oldReport.Warnings | Where-Object { $_ -match 'キャンセル' }).Count -eq 1) 'キャンセルは警告'

function ConvertTo-WslPath {
    param([string]$Path)
    $full = [System.IO.Path]::GetFullPath($Path)
    $drive = $full.Substring(0, 1).ToLower()
    $rest = $full.Substring(2) -replace '\\', '/'
    return "/mnt/$drive$rest"
}

$wsl = Get-Command wsl.exe -ErrorAction SilentlyContinue
if ($null -ne $wsl) {
    $tempRoot = Join-Path $env:TEMP ('cleanup-contract-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tempRoot | Out-Null
    try {
        $wslRoot = ConvertTo-WslPath $tempRoot
        $wslScript = ConvertTo-WslPath $converter.Replace('Convert-CleanupReportToExcel.ps1', 'cleanup_logs.sh')
        $bash = @"
set -eu
mkdir -p '$wslRoot/logs/front/logs/intra-web/mid'
printf 'hello\n' > '$wslRoot/logs/front/logs/intra-web/hello.log'
printf 'n\n' | bash '$wslScript' -d '$wslRoot/logs' -o '$wslRoot/out' >/dev/null
"@
        $bash = $bash -replace "`r`n", "`n"
        & wsl.exe -e bash -lc $bash
        if ($LASTEXITCODE -ne 0) {
            Write-Fail "実レポート生成の終了コードが $LASTEXITCODE"
        }
        else {
            $realReport = Join-Path $tempRoot 'out\delete_target_list.txt'
            $parsedReal = ConvertFrom-CleanupReportText -Text (Read-Utf8TextFile -Path $realReport)
            $hello = @($parsedReal.InventoryEntries | Where-Object { $_.Path -like '*/hello.log' })
            Assert-Equal $hello.Count 1 '実レポートの hello.log'
            if ($hello.Count -eq 1) {
                Assert-Equal $hello[0].OwnBytes 6 '実レポートの hello.log は 6 バイト'
                Assert-Equal $hello[0].Kind 'F' '実レポートの種別'
            }
            Assert-Equal $parsedReal.InventoryServices.Count 8 '実レポートは8サービス'
            Assert-True ($parsedReal.Headers['対象ベースディレクトリ'] -like '*/logs') '実レポートのベースディレクトリ'
            Assert-Equal @($parsedReal.Analytics.QualityNotes).Count 0 '実レポートのサービス行と構造行は一致する'
            Assert-Equal ([int]$parsedReal.Analytics.Retention.CandidateCount) 0 '実レポートの当日ファイルは削除対象外'
            Assert-True ([int]$parsedReal.Analytics.Retention.FreshCount -ge 1) '実レポートに基準日以降のファイルがある'
        }
    }
    finally {
        Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
}
else {
    Write-Fail 'wsl.exe が無いため実レポート契約を検証できない'
}

function Get-SpawnedExcelIds {
    param($Before)
    Start-Sleep -Milliseconds 200
    $ids = @()
    foreach ($process in @(Get-Process -Name excel -ErrorAction SilentlyContinue)) {
        if ($Before -notcontains $process.Id) {
            $ids += [int]$process.Id
        }
    }
    return $ids
}

$beforeExcel = @(Get-Process -Name excel -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$xlsx = Join-Path $env:TEMP ('cleanup-report-' + [guid]::NewGuid().ToString('N') + '.xlsx')
$fixturePath = Join-Path $env:TEMP ('cleanup-report-' + [guid]::NewGuid().ToString('N') + '.txt')
$utf8 = New-Object System.Text.UTF8Encoding $false
[System.IO.File]::WriteAllText($fixturePath, $fixture, $utf8)

$excel = $null
$workbook = $null
$spawnedIds = @()
try {
    $written = Export-CleanupReportToExcel -InputFile $fixturePath -OutputFile $xlsx
    Assert-True (Test-Path -LiteralPath $written) 'xlsx を出力した'
    $spawnedIds = @(Get-SpawnedExcelIds -Before $beforeExcel)

    $openBefore = @(Get-Process -Name excel -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    $excel = New-Object -ComObject Excel.Application
    Start-Sleep -Milliseconds 400
    $openAfter = @(Get-Process -Name excel -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    foreach ($id in $openAfter) {
        if ($openBefore -notcontains $id) {
            $spawnedIds += [int]$id
        }
    }
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $workbook = $excel.Workbooks.Open($written)

    $accent = 0x1A + (0x2B * 256) + (0x4C * 65536)
    $textColor = 0x33 + (0x33 * 256) + (0x33 * 65536)
    $warnColor = 0x80 + (0x20 * 65536)
    $white = 16777215

    $overview = $workbook.Worksheets.Item('概要')
    Assert-Equal $overview.Range('A1').Value2 'ログクリーンアップ レポート' '概要タイトル'
    Assert-Equal $overview.Range('A1').Font.Name 'Meiryo UI' 'タイトルフォント'
    Assert-Equal ([int]$overview.Range('A1').Font.Size) 18 'タイトルサイズ'
    Assert-Equal ([int]$overview.Range('A1').Font.Color) $white 'タイトル文字色'
    Assert-Equal ([int]$overview.Range('A1').Interior.Color) $accent 'タイトルアクセント'
    Assert-Equal $overview.Range('B5').Font.Name 'Meiryo UI' '本文フォント'
    Assert-Equal ([int]$overview.Range('B5').Font.Color) $textColor '本文文字色'
    Assert-Equal ([int]$overview.Range('B11').Font.Color) $warnColor 'スキャン警告の文字色'
    Assert-Equal ([int]$overview.Range('D15').Font.Color) $warnColor '注意件数の文字色'
    Assert-True ([int]$overview.Range('D15').Value2 -gt 0) '注意件数は1以上'
    Assert-Equal $overview.Range('A12').Value2 '実行モード' '実行モードのラベル'
    Assert-Equal $overview.Range('B12').Value2 '（記載なし）' '実行モードが無いとき'
    Assert-Equal $overview.Range('C14').Value2 'ベース全体のサイズ(バイト)' 'ベースサイズの見出し'
    Assert-Equal ([double]$overview.Range('C15').Value2) 30 'ベースサイズ'
    Assert-Equal $overview.Range('E14').Value2 '削除見込サイズ(バイト)' '見込の見出し'
    Assert-Equal ([double]$overview.Range('E15').Value2) 6 '見込バイト'
    Assert-Equal $overview.Range('F15').Value2 '20.0%' '見込の割合'
    $foundFinding = $false
    $overviewText = ''
    for ($row = 1; $row -le 80; $row++) {
        $cell = [string]$overview.Cells.Item($row, 1).Value2
        if ($cell -eq '所見') { $foundFinding = $true }
        $overviewText += $cell
    }
    Assert-True $foundFinding '所見の見出し'
    Assert-True ($overviewText.Contains('6 バイト')) '概要の所見に見込サイズ'
    Assert-True ($overviewText.Contains('20.0%')) '概要の所見に割合'

    $services = $workbook.Worksheets.Item('ECSサービス')
    Assert-Equal $services.Cells.Item(1, 1).Font.Name 'Meiryo UI' 'サービス見出しフォント'
    Assert-Equal ([int]$services.Cells.Item(1, 1).Font.Color) $white 'サービス見出し文字色'
    Assert-Equal ([int]$services.Cells.Item(1, 1).Interior.Color) $accent 'サービス見出し地色'
    Assert-Equal $services.Cells.Item(1, 1).Value2 'Tier' 'サービス見出し'
    $foundMissing = $false
    for ($row = 2; $row -le 20; $row++) {
        $status = [string]$services.Cells.Item($row, 4).Value2
        if ($status -eq 'ディレクトリなし') {
            $foundMissing = $true
            Assert-Equal $services.Cells.Item($row, 4).Font.Name 'Meiryo UI' '警告セルのフォント'
            Assert-Equal ([int]$services.Cells.Item($row, 4).Font.Color) $warnColor 'ディレクトリなしの文字色'
            Assert-Equal ([int]$services.Cells.Item($row, 2).Font.Color) $textColor 'サービス名は本文色'
            break
        }
    }
    Assert-True $foundMissing 'ディレクトリなし行がある'
    $services.Activate() | Out-Null
    Assert-True ([bool]$excel.ActiveWindow.FreezePanes) '見出し行を固定'
    Assert-True ([bool]$services.AutoFilterMode) 'オートフィルタ'
    Assert-True (-not [bool]$excel.ActiveWindow.DisplayGridlines) '枠線を消す'
    Assert-Equal $services.Cells.Item(2, 5).NumberFormat '#,##0' 'サイズの数値書式'
    Assert-Equal $services.Cells.Item(1, 15).Value2 '削除見込サイズ(バイト)' '見込列'
    $foundReclaim = $false
    for ($row = 2; $row -le 12; $row++) {
        if ([string]$services.Cells.Item($row, 2).Value2 -eq 'intra-web') {
            $foundReclaim = $true
            Assert-Equal ([double]$services.Cells.Item($row, 15).Value2) 6 'intra-web の削除見込'
            break
        }
    }
    Assert-True $foundReclaim 'intra-web の見込行'

    $tree = $workbook.Worksheets.Item('ディレクトリ構造')
    Assert-Equal $tree.Cells.Item(1, 2).Value2 '種別' '構造シートの見出し'
    $foundTab = $false
    for ($row = 2; $row -le 30; $row++) {
        $path = [string]$tree.Cells.Item($row, 6).Value2
        if ($path -eq ("/mnt/logs/front/logs/intra-web/a" + "`t" + "b.log")) {
            $foundTab = $true
            Assert-Equal ([double]$tree.Cells.Item($row, 7).Value2) 4 '構造シートのファイルサイズ'
            break
        }
    }
    Assert-True $foundTab '構造シートにタブ入りパスがある'

    $names = @()
    foreach ($sheet in $workbook.Worksheets) {
        $names += $sheet.Name
    }
    Assert-Equal ($names -join ',') '概要,分析,ECSサービス,ディレクトリ構造,ディスク容量,削除対象ファイル,削除対象ディレクトリ,currentリンク,削除結果' 'シート構成'
    $analysis = $workbook.Worksheets.Item('分析')
    $foundAge = $false
    for ($row = 1; $row -le 40; $row++) {
        if ([string]$analysis.Cells.Item($row, 1).Value2 -eq '1〜7日前') {
            $foundAge = $true
            break
        }
    }
    Assert-True $foundAge '分析シートに経過日数'
    $analysisText = ''
    for ($row = 1; $row -le 80; $row++) {
        $analysisText += [string]$analysis.Cells.Item($row, 1).Value2
    }
    Assert-True ($analysisText.Contains('データ品質')) '分析シートにデータ品質'
    Assert-True ($analysisText.Contains('保持と削除の内訳')) '分析シートに保持と削除の内訳'
    Assert-True ($analysisText.Contains('front と back の比較')) '分析シートに層の比較'
    Assert-True ($analysisText.Contains('分析の限界')) '分析シートに分析の限界'

    $resultSheet = $workbook.Worksheets.Item('削除結果')
    $foundFailure = $false
    for ($row = 2; $row -le 15; $row++) {
        $label = [string]$resultSheet.Cells.Item($row, 1).Value2
        if ($label -eq 'ファイル 失敗') {
            $foundFailure = $true
            Assert-Equal ([int]$resultSheet.Cells.Item($row, 2).Font.Color) $warnColor '削除失敗の文字色'
            break
        }
    }
    Assert-True $foundFailure '削除失敗の行がある'
    Assert-Equal ([int]$resultSheet.Tab.Color) $warnColor '警告があるときの削除結果タブ'
}
catch {
    Write-Fail ("Excel検証で例外: " + $_.Exception.Message)
}
finally {
    if ($null -ne $workbook) {
        try { $workbook.Close($false) } catch {}
    }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) } catch {}
    }
    Remove-Item -LiteralPath $fixturePath -Force -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $xlsx -Force -ErrorAction SilentlyContinue
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    Start-Sleep -Milliseconds 500
    foreach ($id in $spawnedIds) {
        $process = Get-Process -Id $id -ErrorAction SilentlyContinue
        if ($null -ne $process -and -not $process.HasExited) {
            Stop-Process -Id $id -Force -ErrorAction SilentlyContinue
        }
    }
}

Write-Host ''
Write-Host ("テスト結果サマリ: PASS={0}, FAIL={1}" -f $script:PassCount, $script:FailCount)
if ($script:FailCount -gt 0) {
    exit 1
}
exit 0
