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

# Linux / macOS の pwsh では TEMP が無い。読み取りの検証だけでも動くよう補う
if ([string]::IsNullOrEmpty($env:TEMP)) {
    $env:TEMP = [System.IO.Path]::GetTempPath()
}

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
Assert-True (@($oldReport.Warnings | Where-Object { $_ -match '構造一覧 \(INVENTORY_TSV\) がありません' }).Count -eq 1) '構造一覧の無いレポートはその旨を警告'

# --- 解析の修正の回帰テスト ---
Assert-Equal (Get-HeaderInt $report.Headers '削除対象ディレクトリ総数') 1 'コロンの前に空白が無い見出し (削除対象ディレクトリ総数) も読む'
Assert-True (@($report.Analytics.Consistency | Where-Object { $_.Name -eq '削除対象ディレクトリ' }).Count -eq 1) 'ディレクトリ総数と一覧の件数も照合する'
Assert-Equal (Format-ByteSize 1520436) '1.5 MB' '表示サイズは単位ごとに切り捨てず 1 回で丸める (1.45000076 MB)'
Assert-Equal (Format-ByteSize 1073741823) '1.0 GB' '1023.99 MB は 1.0 GB に繰り上げる'
Assert-True $script:ReportFastCompiled '高速処理 (C#) を使える'
foreach ($n in @(0, 1, 1023, 1024, 1536, 1048524, 1048525, 1520436, 1572863, 1073741823, 1099511627775, 1125899906842623)) {
    $expectedText = Format-ByteSize $n
    Assert-Equal ([CleanupReportFastPs]::FormatByteSize([long]$n)) $expectedText "PowerShell 版の表示サイズが一致 ($n)"
    Assert-Equal ($script:ReportFast::FormatByteSize([long]$n)) $expectedText "C# 版の表示サイズが一致 ($n)"
}
Assert-Equal (ConvertTo-ExcelText "'quoted") "''quoted" '先頭の引用符は Excel に消されないよう二重にする'

$caseFixture = @'
実行日時                : 2026-11-28 10:00:00 JST
対象ベースディレクトリ  : /logs
削除基準                : 2026-11-28 00:00:00 より前に更新されたファイル
削除対象ファイル総数    : 2 件
削除対象ディレクトリ総数: 0 件

[削除対象ファイル一覧 (フルパス) : 2 件]
/logs/front/logs/intra-web/Error.log
/logs/front/logs/intra-web/error.log

[削除対象ディレクトリ一覧 (フルパス) : 0 件]
(なし)

INVENTORY_TSV_BEGIN
H	base_dir	/logs
H	entry_count	4
S	front	intra-web	/logs/front/logs/intra-web	1	6	2	1	0	0
E	-	-	D	/logs		10	6	2026-11-20 00:00:00	0
E	front	intra-web	D	/logs/front/logs/intra-web		10	6	2026-11-20 00:00:00	3
E	front	intra-web	F	/logs/front/logs/intra-web/Error.log		4	4	2026-11-20 00:00:00	4
E	front	intra-web	F	/logs/front/logs/intra-web/error.log		2	2	2026-11-20 00:00:00	4
INVENTORY_TSV_END
'@
$caseReport = ConvertFrom-CleanupReportText -Text $caseFixture
Assert-Equal ([int64]$caseReport.Analytics.ReclaimFileBytes) ([int64]6) '大文字小文字だけが違うパスを別のファイルとして数える'
Assert-Equal @($caseReport.Analytics.QualityNotes).Count 0 '大文字小文字だけが違うパスを重複と誤認しない'
Assert-Equal @($caseReport.ParseNotes).Count 0 '件数の記載と一致する構造一覧には注意を出さない'

$truncatedText = $caseFixture.Substring(0, $caseFixture.IndexOf('INVENTORY_TSV_END'))
$truncReport = ConvertFrom-CleanupReportText -Text $truncatedText -SkipAnalytics
Assert-True ((@($truncReport.Warnings) -join "`n") -match '途中で切れている') 'INVENTORY_TSV_END が無いレポートは途中で切れている可能性を警告'
$mismatchReport = ConvertFrom-CleanupReportText -Text ($caseFixture.Replace("H`tentry_count`t4", "H`tentry_count`t9")) -SkipAnalytics
Assert-True ((@($mismatchReport.Warnings) -join "`n") -match '構造行の件数がレポートの記載') '構造行の件数が記載と違えば警告'

$symFixture = @'
実行日時                : 2026-11-28 10:00:00 JST
対象ベースディレクトリ  : /link
ベースの実パス          : /real
削除基準                : 2026-11-28 00:00:00 より前に更新されたファイル
削除対象ファイル総数    : 0 件
削除対象ディレクトリ総数: 0 件

[検出された current シンボリックリンク (除外対象)]
  /link/front/logs/intra-web/mid/current -> /real/front/logs/intra-web/mid/active

[削除対象ファイル一覧 (フルパス) : 0 件]
(なし)

[削除対象ディレクトリ一覧 (フルパス) : 0 件]
(なし)

INVENTORY_TSV_BEGIN
H	base_dir	/link
H	base_dir_real	/real
S	front	intra-web	/link/front/logs/intra-web	1	14	1	3	1	0
E	-	-	D	/link		10	14	2026-11-20 00:00:00	0
E	front	intra-web	D	/link/front/logs/intra-web		10	14	2026-11-20 00:00:00	3
E	front	intra-web	D	/link/front/logs/intra-web/mid		10	14	2026-11-20 00:00:00	4
E	front	intra-web	D	/link/front/logs/intra-web/mid/active		10	8	2026-11-20 00:00:00	5
E	front	intra-web	F	/link/front/logs/intra-web/mid/active/old.log		8	8	2026-11-20 00:00:00	6
E	front	intra-web	L	/link/front/logs/intra-web/mid/current	active	6	6	2026-11-20 00:00:00	5
INVENTORY_TSV_END
'@
$symReport = ConvertFrom-CleanupReportText -Text $symFixture
Assert-Equal $symReport.Headers['ベースの実パス'] '/real' 'ベースの実パスを読む'
Assert-Equal ([int64]$symReport.Analytics.ProtectedBytes) ([int64]8) 'ベースがシンボリックリンクでも current のリンク先 (実パス) を構造一覧と照合する'
Assert-Equal ([int]$symReport.Analytics.Retention.ProtectedOldCount) 2 'リンク先の古いファイルと current 自身を保護として数える'
Assert-Equal ([int]$symReport.Analytics.Retention.UnexplainedCount) 0 '保護された古いファイルを理由不明にしない'

$interruptedFixture = @'
実行日時                : 2026-11-28 10:00:00 JST
実行モード              : 確認後に削除
対象ベースディレクトリ  : /logs
削除基準                : 2026-11-28 00:00:00 より前に更新されたファイル
削除対象ファイル総数    : 2 件
削除対象ディレクトリ総数: 0 件

[削除対象ファイル一覧 (フルパス) : 2 件]
/logs/front/logs/intra-web/a.log
/logs/front/logs/intra-web/b.log

[削除対象ディレクトリ一覧 (フルパス) : 0 件]
(なし)

================================================================================
[削除実行結果]
ステータス: 中断 (削除の途中でシグナル SIGINT を受信しました。一部のファイルまたはディレクトリは削除済みです)
中断日時                : 2026-11-28 10:03:00 JST
削除済みファイル数      : 1 件 (スキップ: 1 件, 失敗: 0 件)
削除済みディレクトリ数  : 0 件 (スキップ: 0 件, 失敗: 0 件)

[削除失敗・スキップ詳細]
F	スキップ	/logs/front/logs/intra-web/b.log	スキャン後に更新されたため削除しませんでした (本日更新)
'@
$intReport = ConvertFrom-CleanupReportText -Text $interruptedFixture
Assert-Equal $intReport.Deletion.InterruptedAt '2026-11-28 10:03:00 JST' '中断日時を読む'
Assert-True (@($intReport.Warnings | Where-Object { $_ -match '削除ステータス: 中断' }).Count -eq 1) '中断は注意・警告に出す'
Assert-True (($intReport.Analytics.Findings -join "`n") -match '削除の途中で中断') '中断を所見に書く'
Assert-Equal $intReport.DeleteIssues[0].Reason 'スキャン後に更新されたため削除しませんでした (本日更新)' 'スキップの理由 (4 列目) を読む'
Assert-True (Test-CautionText '中断') '中断は注意の文言として扱う'
$doneReport = ConvertFrom-CleanupReportText -Text ($interruptedFixture.Replace('ステータス: 中断 (削除の途中でシグナル SIGINT を受信しました。一部のファイルまたはディレクトリは削除済みです)', 'ステータス: 削除を実行しました (一部は未削除: 失敗 0 件, スキップ 1 件。詳細は [削除失敗・スキップ詳細])'))
Assert-True (@($doneReport.Warnings | Where-Object { $_ -match '削除ステータス' }).Count -eq 0) '失敗・スキップの件数は別に出すため、実行済みのステータスは重ねて警告しない'
Assert-True (@($doneReport.Warnings | Where-Object { $_ -match 'ファイル削除のスキップ: 1 件' }).Count -eq 1) 'スキップの件数は警告に出す'

# --- Add-Type が使えない環境向けの PowerShell 版と、C# 版の結果が一致すること ---
$compiledReport = ConvertFrom-CleanupReportText -Text $fixture
Initialize-ReportFast -ForcePowerShell
try {
    $psReport = ConvertFrom-CleanupReportText -Text $fixture
    Assert-Equal $script:ReportFast.Name 'CleanupReportFastPs' 'PowerShell 版へ切り替えられる'
}
finally {
    Initialize-ReportFast
}
Assert-Equal $script:ReportFast.Name 'CleanupReportFastV1' 'C# 版へ戻せる'
Assert-Equal $psReport.InventoryEntries.Count $compiledReport.InventoryEntries.Count 'PowerShell 版でも同じ件数の構造行を読む'
$sameEntries = $true
for ($i = 0; $i -lt $compiledReport.InventoryEntries.Count; $i++) {
    foreach ($p in @('Tier', 'Service', 'Kind', 'Path', 'LinkTarget', 'OwnBytes', 'AggBytes', 'Mtime', 'Depth')) {
        if ([string]$compiledReport.InventoryEntries[$i].$p -cne [string]$psReport.InventoryEntries[$i].$p) { $sameEntries = $false }
    }
}
Assert-True $sameEntries 'PowerShell 版と C# 版の構造行が一致'
$treeLabels = [string[]]@('ディレクトリ', 'ファイル', 'シンボリックリンク', 'その他', '対象外')
$chunkA = New-Object 'object[,]' 10, 10
$chunkB = New-Object 'object[,]' 10, 10
$nextA = 0
$nextB = 0
$rowsA = [int]$script:ReportFast::FillTreeChunk($compiledReport.InventoryEntries, 0, -1, $false, $chunkA, $treeLabels, [ref]$nextA)
$rowsB = [int][CleanupReportFastPs]::FillTreeChunk($psReport.InventoryEntries, 0, -1, $false, $chunkB, $treeLabels, [ref]$nextB)
$sameTree = ($rowsA -eq $rowsB -and $nextA -eq $nextB)
for ($r = 0; $r -lt $rowsA; $r++) { for ($c = 0; $c -lt 10; $c++) { if ([string]$chunkA[$r, $c] -cne [string]$chunkB[$r, $c]) { $sameTree = $false } } }
Assert-True $sameTree 'ディレクトリ構造の行の作成結果が PowerShell 版と C# 版で一致'
Assert-Equal $rowsA 5 'ディレクトリ構造の行を全件作る'
Assert-True ($chunkA[2, 8] -is [double]) '更新日時は Excel の日時 (数値) にする'
$targetLabels = [string[]]@('対象外', 'サイズ情報なし')
$tA = New-Object 'long[]' 3
$tB = New-Object 'long[]' 3
$mA = New-Object 'System.Collections.Generic.List[int]'
$mB = New-Object 'System.Collections.Generic.List[int]'
$cA = New-Object 'object[,]' 4, 7
$cB = New-Object 'object[,]' 4, 7
$nA = 0
$nB = 0
$fileTargets = New-Object 'System.Collections.Generic.List[string]'
foreach ($p in @('/mnt/logs/front/logs/intra-web/mid/old.log', '/mnt/logs/front/logs/sf-api/missing.log')) { $fileTargets.Add($p) }
$trA = [int]$script:ReportFast::FillTargetChunk($fileTargets, 0, (Get-InventoryIndex $compiledReport), $false, $true, $cA, $targetLabels, $tA, $mA, [ref]$nA)
$trB = [int][CleanupReportFastPs]::FillTargetChunk($fileTargets, 0, (Get-InventoryIndex $psReport), $false, $true, $cB, $targetLabels, $tB, $mB, [ref]$nB)
$sameTarget = ($trA -eq $trB -and $nA -eq $nB -and ($tA -join ',') -eq ($tB -join ',') -and ($mA -join ',') -eq ($mB -join ','))
for ($r = 0; $r -lt $trA; $r++) { for ($c = 0; $c -lt 7; $c++) { if ([string]$cA[$r, $c] -cne [string]$cB[$r, $c]) { $sameTarget = $false } } }
Assert-True $sameTarget '削除対象の行の作成結果が PowerShell 版と C# 版で一致'
Assert-Equal ($tA -join ',') '6,1,1' '削除対象の合計 (サイズ、分かる件数、不明件数)'
Assert-Equal ($mA -join ',') '1' 'サイズ不明の行を記録'
Assert-Equal ([string]$cA[1, 2]) 'sf-api' '構造一覧に無いパスもサービス名をパスから求める'

function ConvertTo-WslPath {
    param([string]$Path)
    $full = [System.IO.Path]::GetFullPath($Path)
    $drive = $full.Substring(0, 1).ToLower()
    $rest = $full.Substring(2) -replace '\\', '/'
    return "/mnt/$drive$rest"
}

# 実レポート契約: cleanup_logs.sh が書いたレポートを、この変換スクリプトの読み取りで検証する。
# Windows では WSL の bash、Linux / macOS の pwsh ではその場の bash で生成する。
$wsl = Get-Command wsl.exe -ErrorAction SilentlyContinue
$nativeBash = $null
if ($null -eq $wsl -and ($IsLinux -or $IsMacOS)) {
    $nativeBash = Get-Command bash -ErrorAction SilentlyContinue
}
if ($null -ne $wsl -or $null -ne $nativeBash) {
    $tempRoot = Join-Path $env:TEMP ('cleanup-contract-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tempRoot | Out-Null
    try {
        $shScript = $converter.Replace('Convert-CleanupReportToExcel.ps1', 'cleanup_logs.sh')
        if ($null -ne $wsl) {
            $shRoot = ConvertTo-WslPath $tempRoot
            $shScript = ConvertTo-WslPath $shScript
        }
        else {
            $shRoot = $tempRoot
        }
        # 当日のファイル (残す) と、2 日前の mid 配下のファイル (削除対象) を置く
        $bash = @"
set -eu
mkdir -p '$shRoot/logs/front/logs/intra-web/mid/old'
printf 'hello\n' > '$shRoot/logs/front/logs/intra-web/hello.log'
printf 'old\n' > '$shRoot/logs/front/logs/intra-web/mid/old/old.log'
touch -d '2 days ago' '$shRoot/logs/front/logs/intra-web/mid/old/old.log' '$shRoot/logs/front/logs/intra-web/mid/old'
printf 'n\n' | bash '$shScript' -d '$shRoot/logs' -o '$shRoot/out' >/dev/null
"@
        $bash = $bash -replace "`r`n", "`n"
        if ($null -ne $wsl) {
            & wsl.exe -e bash -lc $bash
        }
        else {
            & $nativeBash.Source -c $bash
        }
        if ($LASTEXITCODE -ne 0) {
            Write-Fail "実レポート生成の終了コードが $LASTEXITCODE"
        }
        else {
            $realReport = Join-Path (Join-Path $tempRoot 'out') 'delete_target_list.txt'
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
            Assert-Equal ([int]$parsedReal.Analytics.Retention.CandidateCount) 1 '実レポートの削除対象は 2 日前の 1 件だけ (当日ファイルは対象外)'
            Assert-True ([int]$parsedReal.Analytics.Retention.FreshCount -ge 1) '実レポートに基準日以降のファイルがある'
            # サービス別件数表は 8 サービス + 合計。補足の注記行 (※) を行として読まない
            Assert-Equal $parsedReal.ServiceSummaries.Count 9 '実レポートのサービス別件数は 8 サービスと合計の 9 行'
            $summaryTotal = @($parsedReal.ServiceSummaries | Where-Object { $_.IsTotal })
            Assert-Equal $summaryTotal.Count 1 '実レポートのサービス別件数に合計行が 1 行'
            if ($summaryTotal.Count -eq 1) {
                Assert-Equal $summaryTotal[0].TotalFiles 1 '実レポートの合計ファイル件数'
                Assert-Equal $summaryTotal[0].EmptyDirs 1 '実レポートの合計空ディレクトリ件数'
            }
            Assert-Equal (Get-HeaderInt $parsedReal.Headers '削除対象ファイル総数') 1 '実レポートの削除対象ファイル総数'
            Assert-Equal $parsedReal.DeleteFiles.Count 1 '実レポートの削除対象ファイル一覧'
            Assert-Equal $parsedReal.DeleteDirs.Count 1 '実レポートの削除対象ディレクトリ一覧'
            Assert-Equal $parsedReal.ParseNotes.Count 0 '実レポートの読み取りで注意が出ない'
        }
    }
    finally {
        Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
}
else {
    Write-Fail 'wsl.exe も bash も無いため実レポート契約を検証できない'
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
    Assert-Equal $resultSheet.Cells.Item(1, 3).Value2 '理由・補足' '削除結果に理由の列がある'

    # --- 表示の修正の回帰テスト ---
    Assert-Equal $overview.Range('A10').Value2 '削除対象ディレクトリ総数' '概要の 10 行目は削除対象ディレクトリ総数'
    Assert-Equal $overview.Range('B10').Value2 '1 件' '概要に削除対象ディレクトリ総数を表示する (以前は（なし）だった)'
    Assert-Equal $overview.Range('B11').Text '2' 'スキャン警告件数を文字列としてそろえて表示'
    $foundDate = $false
    for ($row = 2; $row -le 30; $row++) {
        if ([string]$tree.Cells.Item($row, 6).Value2 -eq '/mnt/logs/front/logs/intra-web/mid/old.log') {
            $dateCell = $tree.Cells.Item($row, 9)
            Assert-True ($dateCell.Value2 -is [double]) '構造シートの更新日時は Excel の日時'
            Assert-Equal $dateCell.Text '2026-11-27 01:00:00' '更新日時を秒まで表示する'
            $foundDate = $true
            break
        }
    }
    Assert-True $foundDate '構造シートに更新日時の行がある'
    $foundPct = $false
    for ($row = 2; $row -le 12; $row++) {
        if ([string]$services.Cells.Item($row, 2).Value2 -eq 'intra-web') {
            Assert-Equal $services.Cells.Item($row, 17).Value2 '20.0%' '割合は文字列のまま (Excel が 0.2 に変えない)'
            $foundPct = $true
            break
        }
    }
    Assert-True $foundPct 'ECSサービスに割合の行がある'
    $linkSheet = $workbook.Worksheets.Item('currentリンク')
    Assert-Equal $linkSheet.Cells.Item(3, 3).Value2 '循環シンボリックリンク (リンク自体だけを保護)' '循環リンクの判定を言葉で示す'
    Assert-Equal ([string]$linkSheet.Cells.Item(3, 2).Value2) '' '循環リンクのリンク先は空欄'
    $dirSheet = $workbook.Worksheets.Item('削除対象ディレクトリ')
    Assert-Equal $dirSheet.Cells.Item(3, 1).Value2 '合計' '削除対象ディレクトリの合計行'
    Assert-Equal ([string]$dirSheet.Cells.Item(3, 4).Value2) '' 'ディレクトリの集計サイズは入れ子で重なるため合計しない'
    Assert-True ([string]$dirSheet.Cells.Item(3, 7).Value2 -match '合計していません') '合計しない理由を書く'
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

# --- オプション・プレビュー・処理時間予定・スキップ出力・ダイアログ機能の検証 ---
$defaultOpts = New-ExportOptions
Assert-Equal ([int]$defaultOpts.TreeMaxDepth) -1 '既定の TreeMaxDepth は -1 (無制限)'
Assert-True (-not [bool]$defaultOpts.TreeDirsOnly) '既定はファイルも含める'
Assert-True (-not (Test-HasCustomExportOptions -Options $defaultOpts)) '既定オプションはカスタム扱いしない'

$customOpts = New-ExportOptions -TreeMaxDepth 4 -TreeDirsOnly $true -SkipTreeSheet $false -SkipDeleteTargetSheets $true -SkipAnalytics $true -SkipPageSetup $true -SkipConditionalFormatting $true -SkipSheets @('ディスク容量', 'CurrentLinks')
Assert-True (Test-HasCustomExportOptions -Options $customOpts) 'カスタムオプションを検出'
Assert-True (-not [bool]$customOpts.IncludeSheets['Analysis']) 'SkipAnalytics で分析シートも無効化'
Assert-True (-not [bool]$customOpts.IncludeSheets['DeleteFiles']) 'SkipDeleteTargetSheets で削除対象ファイルを無効化'
Assert-True (-not [bool]$customOpts.IncludeSheets['DeleteDirs']) 'SkipDeleteTargetSheets で削除対象ディレクトリを無効化'
Assert-True (-not [bool]$customOpts.IncludeSheets['Disk']) 'SkipSheets の日本語シート名を解釈'
Assert-True (-not [bool]$customOpts.IncludeSheets['CurrentLinks']) 'SkipSheets のキー名を解釈'
$summaryLines = @(Get-ExportOptionsSummaryLines -Options $customOpts)
$summaryJoined = $summaryLines -join "`n"
Assert-True ($summaryJoined.Contains('最大深さ 4 まで')) '出力条件サマリに最大深さが入る'
Assert-True ($summaryJoined.Contains('ディレクトリのみ')) '出力条件サマリにディレクトリのみが入る'
Assert-True ($summaryJoined.Contains('印刷設定')) '出力条件サマリに印刷設定スキップが入る'

$badDepthThrew = $false
try { [void](New-ExportOptions -TreeMaxDepth -2) } catch { $badDepthThrew = $true }
Assert-True $badDepthThrew '不正な最大深さ (-2) はエラー'

$badSheetThrew = $false
try { [void](New-ExportOptions -SkipSheets @('存在しないシート')) } catch { $badSheetThrew = $true }
Assert-True $badSheetThrew '不明なシート名指定はエラー'

Assert-Equal (Format-DurationJa -Seconds 0.4 -AllowSubSecond) '1 秒未満' '1秒未満の表記'
Assert-Equal (Format-DurationJa -Seconds 15) '約 15 秒' '秒表記'
Assert-Equal (Format-DurationJa -Seconds 125) '約 2 分 5 秒' '分秒表記'
Assert-Equal (Format-DurationJa -Seconds 3720) '約 1 時間 2 分' '時間分表記'

$previewFile = Join-Path $env:TEMP ('cleanup-preview-' + [guid]::NewGuid().ToString('N') + '.txt')
$previewLimitedFile = Join-Path $env:TEMP ('cleanup-preview-lim-' + [guid]::NewGuid().ToString('N') + '.txt')
try {
    [System.IO.File]::WriteAllText($previewFile, $fixture, $utf8)
    [System.IO.File]::WriteAllText($previewLimitedFile, $limitedFixture, $utf8)
    $prev = Get-CleanupReportPreview -Path $previewFile
    Assert-Equal ([int]$prev.InventoryEntryCount) 5 'プレビューの構造行数'
    Assert-Equal ([int]$prev.InventoryDirCount) 2 'プレビューのディレクトリ行数'
    Assert-Equal ([int]$prev.MaxObservedDepth) 5 'プレビューの最大深さ'
    Assert-Equal ([int]$prev.DeleteFileCount) 1 'プレビューの削除対象ファイル数'
    Assert-Equal ([int]$prev.DeleteDirCount) 1 'プレビューの削除対象ディレクトリ数'
    Assert-Equal ([int]$prev.CurrentLinkCount) 2 'プレビューの current リンク数'
    Assert-Equal ([int]$prev.ServiceCount) 2 'プレビューのサービス数'
    Assert-Equal (Get-FilteredTreeRowCount -Preview $prev -TreeMaxDepth -1 -TreeDirsOnly $false) 5 '無制限のツリー行数'
    Assert-Equal (Get-FilteredTreeRowCount -Preview $prev -TreeMaxDepth 4 -TreeDirsOnly $false) 3 '深さ4までのツリー行数'
    Assert-Equal (Get-FilteredTreeRowCount -Preview $prev -TreeMaxDepth 3 -TreeDirsOnly $false) 2 '深さ3までのツリー行数'
    Assert-Equal (Get-FilteredTreeRowCount -Preview $prev -TreeMaxDepth -1 -TreeDirsOnly $true) 2 'ディレクトリのみのツリー行数'
    Assert-Equal (Get-FilteredTreeRowCount -Preview $prev -TreeMaxDepth 0 -TreeDirsOnly $true) 1 '深さ0かつディレクトリのみは1行'

    $emptyTreeEntries = Get-FilteredTreeEntries -Entries (New-Object System.Collections.Generic.List[object]) -TreeMaxDepth -1 -TreeDirsOnly $false
    Assert-Equal $emptyTreeEntries.Count 0 '空リストの Get-FilteredTreeEntries も Count=0 のリストを返す'
    $singleTreeEntries = Get-FilteredTreeEntries -Entries $report.InventoryEntries -TreeMaxDepth 0 -TreeDirsOnly $true
    Assert-Equal $singleTreeEntries.Count 1 '1件の Get-FilteredTreeEntries も Count=1 のリストを返す'

    $prevLim = Get-CleanupReportPreview -Path $previewLimitedFile
    Assert-Equal $prevLim.ReportMaxDepth '3' '元レポートの max_depth ヘッダを検出'

    # 大規模レポート想定での処理時間予定・警告・上限ブロックの検証
    $hugePreview = [pscustomobject]@{
        Path                = 'synthetic.txt'
        FileSizeBytes       = [int64](40 * 1024 * 1024)
        TotalLines          = 180000
        ExecutedAt          = '2026-12-01 00:00:00 JST'
        BaseDir             = '/mnt/logs'
        ExecutionMode       = 'レポート出力のみ'
        ReportMaxDepth      = $null
        ServiceCount        = 8
        DeleteFileCount     = 25000
        DeleteDirCount      = 400
        CurrentLinkCount    = 8
        DiskLineCount       = 10
        InventoryEntryCount = 150000
        InventoryDirCount   = 2000
        MaxObservedDepth    = 9
        DepthCountsAll      = @{ 0 = 1; 1 = 2; 2 = 2; 3 = 8; 4 = 80; 5 = 1900; 6 = 48000; 7 = 100007 }
        DepthCountsDirs     = @{ 0 = 1; 1 = 2; 2 = 2; 3 = 8; 4 = 40; 5 = 400; 6 = 800; 7 = 747 }
    }
    $estFull = Get-EstimatedExportDuration -Preview $hugePreview -Options (New-ExportOptions)
    $estDepth4 = Get-EstimatedExportDuration -Preview $hugePreview -Options (New-ExportOptions -TreeMaxDepth 4 -SkipPageSetup $true)
    $estSkipTree = Get-EstimatedExportDuration -Preview $hugePreview -Options (New-ExportOptions -SkipTreeSheet $true -SkipAnalytics $true -SkipPageSetup $true)
    # 15 万行の構造は数十秒で出力できるが、できたブックは重い。Warning として案内する
    Assert-Equal $estFull.Severity 'Warning' '15 万行の構造を含む全出力は Warning 判定'
    Assert-True ($estFull.Recommendation -match 'ディレクトリ構造') '構造の行が多いときはディレクトリ構造のスキップや制限を案内'
    Assert-True ($estFull.Recommendation -match 'Excel で開くときも重く') '構造の行が多いときはブックが重くなることも案内'
    Assert-True ($estFull.TotalSeconds -lt 120) '15 万行でも予定時間は 2 分未満 (一括書き込み・印刷設定の一括反映)'
    Assert-True ($estDepth4.TotalSeconds -lt $estFull.TotalSeconds) '最大深さ制限＋印刷設定スキップで予定時間が短縮'
    Assert-True ($estSkipTree.TotalSeconds -lt $estDepth4.TotalSeconds) 'ディレクトリ構造＋分析スキップでさらに短縮'
    $giantPreview = $hugePreview.PSObject.Copy()
    $giantPreview.InventoryEntryCount = 600000
    $giantPreview.TotalLines = 650000
    $giantPreview.DepthCountsAll = @{ 0 = 1; 3 = 8; 7 = 599991 }
    $estGiant = Get-EstimatedExportDuration -Preview $giantPreview -Options (New-ExportOptions)
    Assert-Equal $estGiant.Severity 'Heavy' '60 万行の構造は Heavy 判定'
    Assert-True ($estGiant.Recommendation -match 'ディレクトリ構造') 'Heavy でもディレクトリ構造のスキップや制限を案内'

    $estZeroSheets = Get-EstimatedExportDuration -Preview $hugePreview -Options (New-ExportOptions -IncludeSheets @{
            Overview = $false; Analysis = $false; Services = $false; Tree = $false; Disk = $false; DeleteFiles = $false; DeleteDirs = $false; CurrentLinks = $false; Result = $false
        })
    Assert-Equal $estZeroSheets.Severity 'Blocked' 'シート0件は Blocked'

    $overLimitPreview = [pscustomobject]@{
        Path = 'over.txt'; FileSizeBytes = [int64]1; TotalLines = 1100000; ExecutedAt = ''; BaseDir = '/mnt/logs'; ExecutionMode = ''
        ReportMaxDepth = $null; ServiceCount = 8; DeleteFileCount = 10; DeleteDirCount = 0; CurrentLinkCount = 0; DiskLineCount = 4
        InventoryEntryCount = 1100000; InventoryDirCount = 100; MaxObservedDepth = 6
        DepthCountsAll = @{ 0 = 1; 3 = 8; 6 = 1099991 }; DepthCountsDirs = @{ 0 = 1; 3 = 8; 6 = 91 }
    }
    $estOver = Get-EstimatedExportDuration -Preview $overLimitPreview -Options (New-ExportOptions)
    $estOverResolved = Get-EstimatedExportDuration -Preview $overLimitPreview -Options (New-ExportOptions -TreeMaxDepth 3)
    $estOverSkipped = Get-EstimatedExportDuration -Preview $overLimitPreview -Options (New-ExportOptions -SkipTreeSheet $true)
    Assert-Equal $estOver.Severity 'Blocked' 'Excel行数上限超過は Blocked'
    Assert-True ($estOverResolved.Severity -ne 'Blocked') '最大深さ制限で上限超過を解消できる'
    Assert-True ($estOverSkipped.Severity -ne 'Blocked') 'ディレクトリ構造スキップで上限超過を解消できる'

    # キャンセル要求の検証
    $cancelOut = Join-Path $env:TEMP ('cleanup-cancel-' + [guid]::NewGuid().ToString('N') + '.xlsx')
    $cancelSync = [hashtable]::Synchronized(@{
            Percent = 0; Status = ''; CancelRequested = $true
            Logs = [System.Collections.Queue]::Synchronized((New-Object System.Collections.Queue))
        })
    $cancelledCaught = $false
    try {
        [void](Export-CleanupReportToExcel -InputFile $previewFile -OutputFile $cancelOut -Options (New-ExportOptions -SkipPageSetup $true) -ProgressState $cancelSync)
    }
    catch [System.OperationCanceledException] {
        $cancelledCaught = $true
    }
    finally {
        Remove-Item -LiteralPath $cancelOut -Force -ErrorAction SilentlyContinue
    }
    Assert-True $cancelledCaught 'CancelRequested=true で OperationCanceledException を送出'
    Assert-True (-not (Test-Path -LiteralPath $cancelOut)) 'キャンセル時は xlsx を作成しない'

    # カスタムオプション (階層制限 + ディレクトリのみ + 印刷設定・書式スキップ) の Excel 出力検証
    $filteredXlsx = Join-Path $env:TEMP ('cleanup-filtered-' + [guid]::NewGuid().ToString('N') + '.xlsx')
    $skippedXlsx = Join-Path $env:TEMP ('cleanup-skipped-' + [guid]::NewGuid().ToString('N') + '.xlsx')
    $dialogXlsx = Join-Path $env:TEMP ('cleanup-dialog-' + [guid]::NewGuid().ToString('N') + '.xlsx')
    $beforeCustomExcel = @(Get-Process -Name excel -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    $customExcel = $null
    $wb1 = $null
    $wb2 = $null
    $wb3 = $null
    $customSpawned = @()
    try {
        $progressTrack = [hashtable]::Synchronized(@{
                Percent = 0; Status = ''; CancelRequested = $false
                Logs = [System.Collections.Queue]::Synchronized((New-Object System.Collections.Queue))
            })
        $optsFiltered = New-ExportOptions -TreeMaxDepth 3 -TreeDirsOnly $true -SkipPageSetup $true -SkipConditionalFormatting $true
        $writtenFiltered = Export-CleanupReportToExcel -InputFile $previewFile -OutputFile $filteredXlsx -Options $optsFiltered -ProgressState $progressTrack
        Assert-True (Test-Path -LiteralPath $writtenFiltered) '階層制限オプション付きで xlsx を出力した'
        Assert-Equal ([int]$progressTrack['Percent']) 100 '完了時に進捗率が 100% になる'
        Assert-True ($progressTrack['Logs'].Count -ge 5) '進捗ログが記録されている'

        $optsSkipped = New-ExportOptions -SkipTreeSheet $true -SkipAnalytics $true -SkipDeleteTargetSheets $true -SkipPageSetup $true
        $writtenSkipped = Export-CleanupReportToExcel -InputFile $previewFile -OutputFile $skippedXlsx -Options $optsSkipped
        Assert-True (Test-Path -LiteralPath $writtenSkipped) '工程スキップオプション付きで xlsx を出力した'

        # 概要シートを除外して単一シートのみ出力する境界ケース (Activate フォールバック検証)
        $singleSheetXlsx = Join-Path $env:TEMP ('cleanup-single-' + [guid]::NewGuid().ToString('N') + '.xlsx')
        try {
            $optsSingle = New-ExportOptions -SkipAnalytics $true -SkipPageSetup $true -IncludeSheets @{
                Overview = $false; Analysis = $false; Services = $true; Tree = $false; Disk = $false; DeleteFiles = $false; DeleteDirs = $false; CurrentLinks = $false; Result = $false
            }
            $writtenSingle = Export-CleanupReportToExcel -InputFile $previewFile -OutputFile $singleSheetXlsx -Options $optsSingle
            Assert-True (Test-Path -LiteralPath $writtenSingle) '概要なし単一シートのみでも xlsx を出力できる'
        }
        finally {
            Remove-Item -LiteralPath $singleSheetXlsx -Force -ErrorAction SilentlyContinue
        }

        # Windows Forms ダイアログ本体 (New-CleanupReportDialog) の UI 連動・プリセット・実行・進捗表示を実検証
        if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -eq [System.Threading.ApartmentState]::STA) {
            $ctx = New-CleanupReportDialog -InitialInputFile $previewFile -InitialOutputFile $dialogXlsx -SuppressMessageBoxes $true
            try {
                Assert-True $ctx.Controls.StartButton.Enabled 'ファイル読み込み後は作成開始ボタンが有効'
                Assert-True ($ctx.Controls.EstDurationLabel.Text -ne '-') 'ダイアログに処理時間予定が表示される'
                Assert-Equal $ctx.Controls.PercentLabel.Text '0%' '初期進捗表示は 0%'

                $ctx.Controls.SkipTreeCheckBox.Checked = $true
                Assert-True (-not $ctx.Controls.SheetCheckBoxes['Tree'].Checked) 'ディレクトリ構造スキップがシート選択と連動する'
                Assert-True ($ctx.Controls.DepthPreviewLabel.Text -match 'スキップ') 'スキップ時は深さプレビューにスキップと表示'

                $ctx.Controls.SheetCheckBoxes['Tree'].Checked = $true
                Assert-True (-not $ctx.Controls.SkipTreeCheckBox.Checked) 'シート選択のONがスキップ解除へ逆連動する'

                $ctx.Controls.SkipAnalyticsCheckBox.Checked = $true
                Assert-True (-not $ctx.Controls.SheetCheckBoxes['Analysis'].Checked) '詳細分析スキップで分析シートがOFFになる'
                Assert-True (-not $ctx.Controls.SheetCheckBoxes['Analysis'].Enabled) '詳細分析スキップ中は分析シートが無効化される'

                $ctx.Controls.DepthLimitRadio.Checked = $true
                $ctx.Controls.MaxDepthNumeric.Value = 3
                $ctx.Controls.TreeDirsOnlyCheckBox.Checked = $true
                $dlgOpts1 = & $ctx.GetOptions
                Assert-Equal ([int]$dlgOpts1.TreeMaxDepth) 3 'ダイアログの最大深さ設定を取得できる'
                Assert-True ([bool]$dlgOpts1.TreeDirsOnly) 'ダイアログのディレクトリのみ設定を取得できる'

                $ctx.Form.WindowState = [System.Windows.Forms.FormWindowState]::Minimized
                $ctx.Form.Show()
                [System.Windows.Forms.Application]::DoEvents()

                $ctx.Controls.PresetLightButton.PerformClick()
                [System.Windows.Forms.Application]::DoEvents()
                $dlgLight = & $ctx.GetOptions
                Assert-Equal ([int]$dlgLight.TreeMaxDepth) 4 '軽量プリセットは最大深さ 4'
                Assert-True ([bool]$dlgLight.SkipPageSetup) '軽量プリセットは印刷設定スキップ'

                $ctx.Controls.ClearAllButton.PerformClick()
                [System.Windows.Forms.Application]::DoEvents()
                Assert-True (-not $ctx.Controls.StartButton.Enabled) '全シート解除時は作成開始ボタンが無効'

                $ctx.Controls.PresetFastButton.PerformClick()
                [System.Windows.Forms.Application]::DoEvents()
                $dlgFast = & $ctx.GetOptions
                Assert-True (-not [bool]$dlgFast.IncludeSheets['Tree']) '最速プリセットはディレクトリ構造をスキップ'
                Assert-True ([bool]$dlgFast.SkipAnalytics) '最速プリセットは詳細分析をスキップ'
                Assert-True $ctx.Controls.StartButton.Enabled '最速プリセット適用後は作成開始ボタンが有効'

                # ダイアログ経由で実際にバックグラウンド STA 実行し、100% 完了まで確認
                & $ctx.StartExport
                $waitSw = [System.Diagnostics.Stopwatch]::StartNew()
                while ($ctx.State.IsRunning -and $waitSw.ElapsedMilliseconds -lt 60000) {
                    [System.Windows.Forms.Application]::DoEvents()
                    Start-Sleep -Milliseconds 50
                }
                [System.Windows.Forms.Application]::DoEvents()
                Assert-True (-not $ctx.State.IsRunning) 'ダイアログの変換処理が制限時間内に完了した'
                Assert-True ([bool]$ctx.State.AnySucceeded) 'ダイアログの変換が成功した'
                Assert-Equal ([int]$ctx.Controls.ProgressBar.Value) 100 'ダイアログのプログレスバーが 100 になった'
                Assert-Equal $ctx.Controls.PercentLabel.Text '100%' 'ダイアログのパーセンテージ表示が 100% になった'
                Assert-True $ctx.Controls.OpenExcelButton.Enabled '完了後に Excelを開くボタンが有効化される'
                Assert-True ($ctx.Controls.LogTextBox.Text -match '100%') 'ダイアログの実行ログにパーセンテージが出力される'
                Assert-True (Test-Path -LiteralPath $dialogXlsx) 'ダイアログから xlsx ファイルが生成された'
            }
            finally {
                & $ctx.Dispose
            }
        }
        else {
            Write-Fail 'テストが STA で実行されていないためダイアログ検証を実行できませんでした'
        }

        $openBefore2 = @(Get-Process -Name excel -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
        $customExcel = New-Object -ComObject Excel.Application
        Start-Sleep -Milliseconds 300
        $openAfter2 = @(Get-Process -Name excel -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
        foreach ($id in $openAfter2) {
            if ($openBefore2 -notcontains $id) { $customSpawned += [int]$id }
        }
        $customExcel.Visible = $false
        $customExcel.DisplayAlerts = $false

        $wb1 = $customExcel.Workbooks.Open($writtenFiltered)
        $tree1 = $wb1.Worksheets.Item('ディレクトリ構造')
        Assert-Equal ([string]$tree1.Cells.Item(2, 6).Value2) '/mnt/logs' '深さ3・ディレクトリのみの1行目はベース'
        Assert-Equal ([string]$tree1.Cells.Item(3, 6).Value2) '/mnt/logs/front/logs/intra-web' '深さ3・ディレクトリのみの2行目はサービスディレクトリ'
        Assert-Equal ([string]$tree1.Cells.Item(4, 6).Value2) '' '深さ3・ディレクトリのみは3行目以降なし'
        Assert-True (-not [bool]$tree1.AutoFilterMode) '条件付き書式・オートフィルタスキップ時はオートフィルタ無し'
        $ov1 = $wb1.Worksheets.Item('概要')
        Assert-Equal ([double]$ov1.Range('E15').Value2) 6 'ツリー深さ制限でも概要の削除見込は全件から正確に算出'
        $ov1Text = ''
        for ($r = 1; $r -le 90; $r++) { $ov1Text += [string]$ov1.Cells.Item($r, 1).Value2 }
        Assert-True ($ov1Text.Contains('Excel出力条件')) 'カスタム出力時は概要に Excel出力条件 を記録'
        $wb1.Close($false)
        $wb1 = $null

        $wb2 = $customExcel.Workbooks.Open($writtenSkipped)
        $names2 = @()
        foreach ($sh in $wb2.Worksheets) { $names2 += $sh.Name }
        Assert-Equal ($names2 -join ',') '概要,ECSサービス,ディスク容量,currentリンク,削除結果' 'スキップ指定したシートが除外されている'
        $ov2 = $wb2.Worksheets.Item('概要')
        Assert-Equal ([string]$ov2.Range('E15').Value2) '（分析スキップ）' '詳細分析スキップ時の概要見込表示'
        $svc2 = $wb2.Worksheets.Item('ECSサービス')
        Assert-Equal ([string]$svc2.Cells.Item(2, 15).Value2) '' '詳細分析スキップ時はサービス削除見込を空欄にする'
        $wb2.Close($false)
        $wb2 = $null

        $wb3 = $customExcel.Workbooks.Open($dialogXlsx)
        $names3 = @()
        foreach ($sh in $wb3.Worksheets) { $names3 += $sh.Name }
        Assert-Equal ($names3 -join ',') '概要,ECSサービス,ディスク容量,削除対象ファイル,削除対象ディレクトリ,currentリンク,削除結果' 'ダイアログ最速プリセットのシート構成'
        $wb3.Close($false)
        $wb3 = $null
    }
    catch {
        Write-Fail ('新機能Excel/ダイアログ検証で例外: ' + $_.Exception.Message)
    }
    finally {
        foreach ($wbObj in @($wb1, $wb2, $wb3)) {
            if ($null -ne $wbObj) { try { $wbObj.Close($false) } catch {} }
        }
        if ($null -ne $customExcel) {
            try { $customExcel.Quit() } catch {}
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($customExcel) } catch {}
        }
        Remove-Item -LiteralPath $filteredXlsx -Force -ErrorAction SilentlyContinue
        Remove-Item -LiteralPath $skippedXlsx -Force -ErrorAction SilentlyContinue
        Remove-Item -LiteralPath $dialogXlsx -Force -ErrorAction SilentlyContinue
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        Start-Sleep -Milliseconds 400
        foreach ($id in $customSpawned) {
            $proc = Get-Process -Id $id -ErrorAction SilentlyContinue
            if ($null -ne $proc -and -not $proc.HasExited) {
                Stop-Process -Id $id -Force -ErrorAction SilentlyContinue
            }
        }
        foreach ($proc in @(Get-Process -Name excel -ErrorAction SilentlyContinue)) {
            if ($beforeCustomExcel -notcontains $proc.Id) {
                Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
            }
        }
    }
}
finally {
    Remove-Item -LiteralPath $previewFile -Force -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $previewLimitedFile -Force -ErrorAction SilentlyContinue
}

Write-Host ''
Write-Host ("テスト結果サマリ: PASS={0}, FAIL={1}" -f $script:PassCount, $script:FailCount)
if ($script:FailCount -gt 0) {
    exit 1
}
exit 0
