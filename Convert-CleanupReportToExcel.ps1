#Requires -Version 5.1
<#
.SYNOPSIS
  cleanup_logs.sh のテキストレポートを Excel ブックに変換します。

.DESCRIPTION
  Tera Term の SSH SCP などで Windows へコピーしたテキストを読み、
  ディレクトリ構造、ファイルサイズ、ディレクトリサイズ、ECSサービス別情報、
  削除対象、削除見込、経過日数、ディスク容量を Excel に出力します。

  本文フォントは Meiryo UI、文字色は #333333、見出しのアクセントは #1A2B4C、
  警告・注意は #800020 です。配色は白とグレーのモノトーンを基調にします。
  Windows PowerShell 5.1 と、インストール済みの Microsoft Excel が必要です。

.PARAMETER InputFile
  cleanup_logs.sh が出力したテキストファイル。

.PARAMETER OutputFile
  出力する xlsx。省略時は入力と同じ場所・同じ名前の .xlsx です。

.PARAMETER ParseOnly
  Excel を起動せず、読み取り結果の件数だけを表示します。

.PARAMETER PickFile
  互換オプション。設定・進捗ダイアログを開きます。

.PARAMETER ShowDialog
  設定・進捗ダイアログを開きます。Convert-CleanupReportToExcel.bat の起動で使います。

.PARAMETER TreeMaxDepth
  ディレクトリ構造シートに出力する最大深さ (0 以上の整数)。-1 または省略時は無制限です。

.PARAMETER TreeDirsOnly
  ディレクトリ構造シートにディレクトリのみを出力します（ファイル・リンク行を除外）。

.PARAMETER SkipTreeSheet
  ディレクトリ構造シートの出力をスキップします。

.PARAMETER SkipDeleteTargetSheets
  削除対象ファイル・削除対象ディレクトリシートの出力をスキップします。

.PARAMETER SkipAnalytics
  詳細分析の集計をスキップします（分析シートも除外されます）。

.PARAMETER SkipPageSetup
  Excel の印刷設定（ページ設定）をスキップして処理を高速化します。

.PARAMETER SkipConditionalFormatting
  データテーブルの条件付き書式とオートフィルタをスキップして処理を高速化します。

.PARAMETER SkipSheets
  出力をスキップするシート名またはキーの配列（例: 'ディレクトリ構造', '分析'）。

.EXAMPLE
  .\Convert-CleanupReportToExcel.bat

.EXAMPLE
  powershell.exe -NoProfile -Sta -ExecutionPolicy Bypass -File .\Convert-CleanupReportToExcel.ps1 -ShowDialog

.EXAMPLE
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Convert-CleanupReportToExcel.ps1 -InputFile .\delete_target_list.txt -TreeMaxDepth 4 -SkipPageSetup
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $false, Position = 0)]
    [string]$InputFile,

    [Parameter(Mandatory = $false)]
    [string]$OutputFile,

    [Parameter(Mandatory = $false)]
    [switch]$ParseOnly,

    [Parameter(Mandatory = $false)]
    [switch]$PickFile,

    [Parameter(Mandatory = $false)]
    [switch]$ShowDialog,

    [Parameter(Mandatory = $false)]
    [int]$TreeMaxDepth = -1,

    [Parameter(Mandatory = $false)]
    [switch]$TreeDirsOnly,

    [Parameter(Mandatory = $false)]
    [switch]$SkipTreeSheet,

    [Parameter(Mandatory = $false)]
    [switch]$SkipDeleteTargetSheets,

    [Parameter(Mandatory = $false)]
    [switch]$SkipAnalytics,

    [Parameter(Mandatory = $false)]
    [switch]$SkipPageSetup,

    [Parameter(Mandatory = $false)]
    [switch]$SkipConditionalFormatting,

    [Parameter(Mandatory = $false)]
    [string[]]$SkipSheets = @()
)

$script:ConverterRoot = $PSScriptRoot
$script:ConverterScriptPath = $PSCommandPath

function Get-OleColor {
    param(
        [int]$Red,
        [int]$Green,
        [int]$Blue
    )
    return ($Red + ($Green * 256) + ($Blue * 65536))
}

function Initialize-ReportPalette {
    $script:FontName = 'Meiryo UI'
    $script:ColorText = Get-OleColor 0x33 0x33 0x33
    $script:ColorAccent = Get-OleColor 0x1A 0x2B 0x4C
    $script:ColorWarn = Get-OleColor 0x80 0x00 0x20
    $script:ColorWhite = Get-OleColor 0xFF 0xFF 0xFF
    $script:ColorAlt = Get-OleColor 0xF7 0xF8 0xFA
    $script:ColorBand = Get-OleColor 0xE6 0xE8 0xEC
    $script:ColorLabel = Get-OleColor 0xF0 0xF1 0xF4
    $script:ColorLine = Get-OleColor 0xD5 0xD7 0xDC
    $script:ColorDir = Get-OleColor 0xEE 0xF0 0xF4
    $script:ColorTabMuted = Get-OleColor 0x5C 0x65 0x70
}

Initialize-ReportPalette

function ConvertFrom-TsvEscaped {
    param([string]$Value)
    if ([string]::IsNullOrEmpty($Value)) {
        return ''
    }
    $sb = New-Object System.Text.StringBuilder
    for ($i = 0; $i -lt $Value.Length; $i++) {
        $ch = $Value[$i]
        if ($ch -eq '\' -and ($i + 1) -lt $Value.Length) {
            $next = $Value[$i + 1]
            switch ($next) {
                '\' { [void]$sb.Append('\') }
                't' { [void]$sb.Append("`t") }
                'n' { [void]$sb.Append("`n") }
                'r' { [void]$sb.Append("`r") }
                default {
                    [void]$sb.Append('\')
                    [void]$sb.Append($next)
                }
            }
            $i++
        }
        else {
            [void]$sb.Append($ch)
        }
    }
    return $sb.ToString()
}

function Read-Utf8TextFile {
    param([string]$Path)
    $bytes = [System.IO.File]::ReadAllBytes($Path)
    $offset = 0
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
        $offset = 3
    }
    $utf8 = New-Object System.Text.UTF8Encoding $false
    return $utf8.GetString($bytes, $offset, $bytes.Length - $offset)
}

function Format-ByteSize {
    param($Bytes)
    if ($null -eq $Bytes -or "$Bytes" -eq '') {
        return ''
    }
    $n = [int64]0
    try {
        $n = [int64]$Bytes
    }
    catch {
        return ''
    }
    if ($n -lt 0) {
        return ''
    }
    $units = @('B', 'KB', 'MB', 'GB', 'TB', 'PB')
    if ($n -lt 1024) {
        return ([string]$n + ' B')
    }
    # cleanup_logs.sh の human_bytes と同じ。小数1桁で 1024.0 になったら次の単位へ繰り上げる。
    # 1024 の倍数は double でも正確なので、割る前に余りを引く。
    $whole = [int64]$n
    $i = 0
    while ($i -lt 5) {
        $rem = [int64]($whole % 1024)
        # double の / を int64 へキャストすると 0.5 が偶数丸めになる。整数除算と同じく 0 方向へ切り捨てる。
        $whole = [int64][math]::Floor(($whole - $rem) / 1024.0)
        $i++
        $frac = [int64][math]::Floor(($rem * 10 + 512) / 1024.0)
        if ($frac -ge 10) {
            $whole = $whole + [int64]1
            $frac = [int64]0
        }
        if ($whole -ge 1024 -and $i -lt 5) {
            continue
        }
        $culture = [System.Globalization.CultureInfo]::InvariantCulture
        return [string]::Format($culture, '{0}.{1} {2}', $whole, $frac, $units[$i])
    }
    return ''
}

function ConvertTo-ExcelText {
    param($Value)
    if ($null -eq $Value) {
        return ''
    }
    $text = [string]$Value
    if ($text.Length -gt 0) {
        $lead = $text[0]
        if ($lead -eq '=' -or $lead -eq '+' -or $lead -eq '-' -or $lead -eq '@') {
            return "'" + $text
        }
    }
    return $text
}

function Get-UnixLeaf {
    param([string]$Path)
    if ([string]::IsNullOrEmpty($Path)) {
        return ''
    }
    $trim = $Path.TrimEnd('/')
    $index = $trim.LastIndexOf('/')
    if ($index -lt 0) {
        return $trim
    }
    return $trim.Substring($index + 1)
}

function Get-TierServiceFromPath {
    param([string]$Path)
    $result = @{ Tier = '-'; Service = '-' }
    if ($Path -match '/(front|back)/logs/([^/]+)(/|$)') {
        $result.Tier = $Matches[1]
        $result.Service = $Matches[2]
    }
    return $result
}

function Get-KindLabel {
    param([string]$Kind)
    switch ($Kind) {
        'D' { return 'ディレクトリ' }
        'F' { return 'ファイル' }
        'L' { return 'シンボリックリンク' }
        default { return 'その他' }
    }
}

function Test-CautionText {
    param([string]$Text)
    if ([string]::IsNullOrEmpty($Text)) {
        return $false
    }
    return [bool]($Text -match '注意|警告|失敗|スキップ|キャンセル|ディレクトリなし|循環|存在しません|解決不可|取得失敗|サイズ情報なし')
}

function ConvertTo-Int64OrNull {
    param($Text)
    $number = [int64]0
    if ([int64]::TryParse([string]$Text, [ref]$number)) {
        return $number
    }
    return $null
}

function Get-HeaderInt {
    param(
        $Headers,
        [string]$Key
    )
    if (-not $Headers.Contains($Key)) {
        return $null
    }
    $text = [string]$Headers[$Key]
    $matched = [regex]::Match($text, '(\d+)')
    if (-not $matched.Success) {
        return $null
    }
    return [int64]$matched.Groups[1].Value
}

function Get-ReportSectionName {
    param([string]$Title)
    if ($Title -like '検出された current*') { return 'current' }
    if ($Title -like 'サービス別*') { return 'services' }
    if ($Title -eq '削除前のディスク容量') { return 'diskbefore' }
    if ($Title -eq '削除後のディスク容量') { return 'diskafter' }
    if ($Title -like '削除対象ファイル一覧*') { return 'files' }
    if ($Title -like '削除対象ディレクトリ一覧*') { return 'dirs' }
    if ($Title -eq '削除実行結果') { return 'result' }
    if ($Title -eq 'スキャン警告詳細') { return 'scandetails' }
    if ($Title -eq '削除失敗・スキップ詳細') { return 'deleteissues' }
    if ($Title -eq '保護範囲の注意') { return 'protection' }
    return 'ignore'
}

function Split-TsvFields {
    param([string]$Line)
    $parts = $Line.Split([char]9)
    $fields = New-Object System.Collections.Generic.List[string]
    foreach ($part in $parts) {
        [void]$fields.Add((ConvertFrom-TsvEscaped ([string]$part)))
    }
    return $fields
}

function Get-InventoryDepthLimit {
    param($Report)
    if ($Report.InventoryHeaders.ContainsKey('max_depth')) {
        $value = [string]$Report.InventoryHeaders['max_depth']
        if (-not [string]::IsNullOrEmpty($value) -and $value -ne 'unlimited') {
            return $value
        }
    }
    return $null
}

function Add-InventoryRecord {
    param(
        $Report,
        [string]$Line
    )
    $fields = Split-TsvFields $Line
    if ($fields.Count -eq 0) {
        return
    }
    switch ($fields[0]) {
        'H' {
            if ($fields.Count -ge 3) {
                $Report.InventoryHeaders[$fields[1]] = $fields[2]
            }
        }
        'S' {
            if ($fields.Count -lt 10) {
                [void]$Report.ParseNotes.Add('サービス行の列数が不足しているため読み飛ばしました。')
                return
            }
            $bytes = ConvertTo-Int64OrNull $fields[5]
            if ($null -eq $bytes) {
                [void]$Report.ParseNotes.Add("サービス行のサイズを読めませんでした: $($fields[3])")
                return
            }
            [void]$Report.InventoryServices.Add([pscustomobject]@{
                    Tier    = $fields[1]
                    Service = $fields[2]
                    Path    = $fields[3]
                    Exists  = ($fields[4] -eq '1')
                    Bytes   = $bytes
                    Files   = [int](Get-HeaderInt @{ v = $fields[6] } 'v')
                    Dirs    = [int](Get-HeaderInt @{ v = $fields[7] } 'v')
                    Links   = [int](Get-HeaderInt @{ v = $fields[8] } 'v')
                    Others  = [int](Get-HeaderInt @{ v = $fields[9] } 'v')
                })
        }
        'E' {
            if ($fields.Count -lt 10) {
                [void]$Report.ParseNotes.Add('構造行の列数が不足しているため読み飛ばしました。')
                return
            }
            $own = ConvertTo-Int64OrNull $fields[6]
            $agg = ConvertTo-Int64OrNull $fields[7]
            $depth = ConvertTo-Int64OrNull $fields[9]
            if ($null -eq $own -or $null -eq $agg -or $null -eq $depth) {
                [void]$Report.ParseNotes.Add("構造行の数値を読めませんでした: $($fields[4])")
                return
            }
            [void]$Report.InventoryEntries.Add([pscustomobject]@{
                    Tier       = $fields[1]
                    Service    = $fields[2]
                    Kind       = $fields[3]
                    Path       = $fields[4]
                    LinkTarget = $fields[5]
                    OwnBytes   = $own
                    AggBytes   = $agg
                    Mtime      = $fields[8]
                    Depth      = [int]$depth
                })
        }
    }
}

function New-CleanupReport {
    $deletion = [pscustomobject]@{
        Present      = $false
        FinishedAt   = ''
        Status       = ''
        FilesDeleted = $null
        FilesSkipped = $null
        FilesFailed  = $null
        DirsDeleted  = $null
        DirsSkipped  = $null
        DirsFailed   = $null
    }
    return [pscustomobject]@{
        Title              = ''
        Headers            = [ordered]@{}
        CurrentLinks       = New-Object System.Collections.Generic.List[object]
        ServiceSummaries   = New-Object System.Collections.Generic.List[object]
        DiskBefore         = New-Object System.Collections.Generic.List[string]
        DiskAfter          = New-Object System.Collections.Generic.List[string]
        DeleteFiles        = New-Object System.Collections.Generic.List[string]
        DeleteDirs         = New-Object System.Collections.Generic.List[string]
        InventoryHeaders   = @{}
        InventoryServices  = New-Object System.Collections.Generic.List[object]
        InventoryEntries   = New-Object System.Collections.Generic.List[object]
        ScanWarningDetails = New-Object System.Collections.Generic.List[string]
        ProtectionNotes    = New-Object System.Collections.Generic.List[string]
        DeleteIssues       = New-Object System.Collections.Generic.List[object]
        Deletion           = $deletion
        ParseNotes         = New-Object System.Collections.Generic.List[string]
        Warnings           = @()
        Analytics          = $null
    }
}

function Add-PreambleLine {
    param(
        $Report,
        [string]$Line,
        [ref]$LastLabel
    )
    if ([string]::IsNullOrWhiteSpace($Line)) {
        return
    }
    if ($Line -match '^=+$') {
        return
    }
    if ($Line -match '^(.+?)\s{2,}:\s*(.*)$') {
        $label = $Matches[1].Trim()
        $value = $Matches[2]
        if ($Report.Headers.Contains($label)) {
            $Report.Headers[$label] = [string]$Report.Headers[$label] + "`n" + $value
        }
        else {
            $Report.Headers[$label] = $value
        }
        $LastLabel.Value = $label
        return
    }
    if ($Line -match '^\s+\S' -and -not [string]::IsNullOrEmpty([string]$LastLabel.Value)) {
        $label = [string]$LastLabel.Value
        $Report.Headers[$label] = [string]$Report.Headers[$label] + "`n" + $Line.Trim()
        return
    }
    if ($Line -match 'レポート') {
        $Report.Title = $Line.Trim()
    }
}

function Add-CurrentLinkLine {
    param($Report, [string]$Line)
    if ([string]::IsNullOrWhiteSpace($Line)) {
        return
    }
    if ($Line -match '検出されませんでした') {
        return
    }
    if ($Line -notmatch '^\s*(.+?)\s+->\s+(.+)$') {
        return
    }
    $link = $Matches[1].Trim()
    $target = $Matches[2].Trim()
    # パス中の「循環」だけでは警告にしない。シェルが付ける括弧書きだけを警告にする。
    $warning = [bool]($target -match '(?:^|\s)\((循環シンボリックリンク|リンク先が存在しません|解決不可)')
    [void]$Report.CurrentLinks.Add([pscustomobject]@{
            Link    = $link
            Target  = $target
            Warning = $warning
            Raw     = $Line.Trim()
        })
}

function Add-ServiceSummaryLine {
    param($Report, [string]$Line)
    if ([string]::IsNullOrWhiteSpace($Line)) {
        return
    }
    if ($Line -match '^[\s\-]+$') {
        return
    }
    if ($Line -match '対象ディレクトリ|ファイル合計|空ディレクトリ') {
        return
    }
    if ($Line -notmatch '^(?<path>.*)\s{2,}(?<total>\d+)\s+件\s+(?<nonmid>\d+)\s+件\s+(?<mid>\d+)\s+件\s+(?<dirs>\d+)\s+件(?<note>.*)$') {
        return
    }
    $path = $Matches['path'].TrimEnd()
    [void]$Report.ServiceSummaries.Add([pscustomobject]@{
            Path        = $path
            TotalFiles  = [int]$Matches['total']
            NonMidFiles = [int]$Matches['nonmid']
            MidFiles    = [int]$Matches['mid']
            EmptyDirs   = [int]$Matches['dirs']
            Note        = ([string]$Matches['note']).Trim()
            IsTotal     = ($path.Trim() -eq '合計')
        })
}

function Add-PathListLine {
    param($List, [string]$Line)
    if ($null -eq $Line) {
        return
    }
    # パス末尾の空白はファイル名の一部になり得る。CR だけ外す。
    $trim = $Line.TrimEnd([char]13)
    if ($trim.Length -eq 0 -or $trim -eq '(なし)' -or $trim -match '^=+$') {
        return
    }
    [void]$List.Add($trim)
}

function Add-ScanDetailLine {
    param($Report, [string]$Line)
    if ([string]::IsNullOrWhiteSpace($Line)) {
        return
    }
    $trim = $Line.Trim()
    if ($trim -eq '(なし)') {
        return
    }
    [void]$Report.ScanWarningDetails.Add($trim)
}

function Add-ProtectionNoteLine {
    param($Report, [string]$Line)
    if ([string]::IsNullOrWhiteSpace($Line)) {
        return
    }
    $trim = $Line.Trim()
    if ($trim -eq '(なし)') {
        return
    }
    [void]$Report.ProtectionNotes.Add($trim)
}

function Add-DeleteIssueLine {
    param($Report, [string]$Line)
    if ([string]::IsNullOrWhiteSpace($Line)) {
        return
    }
    # パス末尾の空白は名前の一部になり得る。CR だけ外す。
    $trim = $Line.TrimEnd([char]13)
    if ([string]::IsNullOrWhiteSpace($trim)) {
        return
    }
    $fields = Split-TsvFields $trim
    if ($fields.Count -lt 3) {
        [void]$Report.ParseNotes.Add('削除失敗・スキップ詳細の列数が不足しているため読み飛ばしました。')
        return
    }
    [void]$Report.DeleteIssues.Add([pscustomobject]@{
            Kind   = [string]$fields[0]
            Status = [string]$fields[1]
            Path   = [string]$fields[2]
        })
}

function Add-DeletionResultLine {
    param($Report, [string]$Line)
    if ([string]::IsNullOrWhiteSpace($Line)) {
        return
    }
    if ($Line -match '^=+$') {
        return
    }
    $Report.Deletion.Present = $true
    if ($Line -match '^削除完了日時\s*:\s*(.*)$') {
        $Report.Deletion.FinishedAt = $Matches[1].Trim()
        return
    }
    if ($Line -match '^ステータス:\s*(.*)$') {
        $Report.Deletion.Status = $Matches[1].Trim()
        return
    }
    if ($Line -match '^削除済みファイル数\s*:\s*(\d+)\s*件\s*\(スキップ:\s*(\d+)\s*件,\s*失敗:\s*(\d+)\s*件\)') {
        $Report.Deletion.FilesDeleted = [int]$Matches[1]
        $Report.Deletion.FilesSkipped = [int]$Matches[2]
        $Report.Deletion.FilesFailed = [int]$Matches[3]
        return
    }
    if ($Line -match '^削除済みディレクトリ数\s*:\s*(\d+)\s*件\s*\(スキップ:\s*(\d+)\s*件,\s*失敗:\s*(\d+)\s*件\)') {
        $Report.Deletion.DirsDeleted = [int]$Matches[1]
        $Report.Deletion.DirsSkipped = [int]$Matches[2]
        $Report.Deletion.DirsFailed = [int]$Matches[3]
    }
}

function Add-CleanupWarnings {
    param($Report)
    $list = New-Object System.Collections.Generic.List[string]
    if ($Report.ScanWarningDetails.Count -gt 0) {
        foreach ($detail in $Report.ScanWarningDetails) {
            [void]$list.Add("スキャン警告: $detail")
        }
    }
    else {
        $scan = Get-HeaderInt $Report.Headers 'スキャン警告件数'
        if ($null -ne $scan -and $scan -gt 0) {
            [void]$list.Add("スキャン警告が $scan 件あります。詳細はレポートに残っていません。")
        }
    }
    foreach ($link in $Report.CurrentLinks) {
        if ($link.Warning) {
            [void]$list.Add("currentリンクの注意: $($link.Raw)")
        }
    }
    foreach ($note in $Report.ProtectionNotes) {
        [void]$list.Add("保護範囲: $note")
    }
    $seenMissing = @{}
    foreach ($svc in $Report.ServiceSummaries) {
        if ($svc.IsTotal) {
            continue
        }
        if ($svc.Note -match 'ディレクトリなし') {
            $seenMissing[$svc.Path] = $true
            [void]$list.Add("ディレクトリなし: $($svc.Path)")
        }
    }
    foreach ($inv in $Report.InventoryServices) {
        if ((-not $inv.Exists) -and (-not $seenMissing.ContainsKey($inv.Path))) {
            $seenMissing[$inv.Path] = $true
            [void]$list.Add("ディレクトリなし: $($inv.Path)")
        }
    }
    foreach ($line in @($Report.DiskBefore + $Report.DiskAfter)) {
        if ($line -match '注意|取得失敗') {
            [void]$list.Add("ディスク容量: $($line.Trim())")
        }
    }
    $deletion = $Report.Deletion
    if ($deletion.Present) {
        if ($null -ne $deletion.FilesFailed -and $deletion.FilesFailed -gt 0) {
            [void]$list.Add("ファイル削除の失敗: $($deletion.FilesFailed) 件")
        }
        if ($null -ne $deletion.DirsFailed -and $deletion.DirsFailed -gt 0) {
            [void]$list.Add("ディレクトリ削除の失敗: $($deletion.DirsFailed) 件")
        }
        if ($null -ne $deletion.FilesSkipped -and $deletion.FilesSkipped -gt 0) {
            [void]$list.Add("ファイル削除のスキップ: $($deletion.FilesSkipped) 件")
        }
        if ($null -ne $deletion.DirsSkipped -and $deletion.DirsSkipped -gt 0) {
            [void]$list.Add("ディレクトリ削除のスキップ: $($deletion.DirsSkipped) 件")
        }
        if ($deletion.Status -match 'キャンセル|失敗') {
            [void]$list.Add("削除ステータス: $($deletion.Status)")
        }
    }
    foreach ($note in $Report.ParseNotes) {
        [void]$list.Add($note)
    }
    $Report.Warnings = @($list)
}

function Get-ExportSheetCatalog {
    return @(
        [pscustomobject]@{ Key = 'Overview'; Name = '概要'; Description = '実行情報・集計・注意・所見' }
        [pscustomobject]@{ Key = 'Analysis'; Name = '分析'; Description = '整合・品質・保持内訳・経過日数・上位20件' }
        [pscustomobject]@{ Key = 'Services'; Name = 'ECSサービス'; Description = 'サービス別サイズ・件数・削除見込' }
        [pscustomobject]@{ Key = 'Tree'; Name = 'ディレクトリ構造'; Description = '全ファイル・ディレクトリの階層一覧' }
        [pscustomobject]@{ Key = 'Disk'; Name = 'ディスク容量'; Description = '削除前後の df / du 出力' }
        [pscustomobject]@{ Key = 'DeleteFiles'; Name = '削除対象ファイル'; Description = '削除対象ファイルの一覧とサイズ' }
        [pscustomobject]@{ Key = 'DeleteDirs'; Name = '削除対象ディレクトリ'; Description = '削除対象ディレクトリの一覧とサイズ' }
        [pscustomobject]@{ Key = 'CurrentLinks'; Name = 'currentリンク'; Description = '検出された current シンボリックリンク' }
        [pscustomobject]@{ Key = 'Result'; Name = '削除結果'; Description = '削除結果および失敗・スキップ詳細' }
    )
}

function New-ExportOptions {
    param(
        [int]$TreeMaxDepth = -1,
        [bool]$TreeDirsOnly = $false,
        [bool]$SkipTreeSheet = $false,
        [bool]$SkipDeleteTargetSheets = $false,
        [bool]$SkipAnalytics = $false,
        [bool]$SkipPageSetup = $false,
        [bool]$SkipConditionalFormatting = $false,
        [string[]]$SkipSheets = @(),
        [hashtable]$IncludeSheets = $null
    )
    if ($TreeMaxDepth -lt -1) {
        throw "最大深さは 0 以上の整数（または無制限の -1）を指定してください: $TreeMaxDepth"
    }
    $catalog = Get-ExportSheetCatalog
    $map = [ordered]@{}
    $nameToKey = @{}
    foreach ($item in $catalog) {
        $map[$item.Key] = $true
        $nameToKey[$item.Key.ToLowerInvariant()] = $item.Key
        $nameToKey[$item.Name] = $item.Key
    }
    if ($null -ne $IncludeSheets) {
        foreach ($key in @($IncludeSheets.Keys)) {
            $lookup = [string]$key
            if ($map.Contains($lookup)) {
                $map[$lookup] = [bool]$IncludeSheets[$key]
            }
            elseif ($nameToKey.ContainsKey($lookup)) {
                $map[$nameToKey[$lookup]] = [bool]$IncludeSheets[$key]
            }
            elseif ($nameToKey.ContainsKey($lookup.ToLowerInvariant())) {
                $map[$nameToKey[$lookup.ToLowerInvariant()]] = [bool]$IncludeSheets[$key]
            }
        }
    }
    if ($SkipTreeSheet) {
        $map['Tree'] = $false
    }
    if ($SkipDeleteTargetSheets) {
        $map['DeleteFiles'] = $false
        $map['DeleteDirs'] = $false
    }
    foreach ($skipItem in @($SkipSheets)) {
        if ([string]::IsNullOrWhiteSpace([string]$skipItem)) {
            continue
        }
        $trimmed = ([string]$skipItem).Trim()
        if ($nameToKey.ContainsKey($trimmed)) {
            $map[$nameToKey[$trimmed]] = $false
        }
        elseif ($nameToKey.ContainsKey($trimmed.ToLowerInvariant())) {
            $map[$nameToKey[$trimmed.ToLowerInvariant()]] = $false
        }
        else {
            throw "不明なシート指定です: $trimmed"
        }
    }
    if ($SkipAnalytics) {
        $map['Analysis'] = $false
    }
    return [pscustomobject]@{
        TreeMaxDepth              = $TreeMaxDepth
        TreeDirsOnly              = $TreeDirsOnly
        IncludeSheets             = $map
        SkipAnalytics             = $SkipAnalytics
        SkipPageSetup             = $SkipPageSetup
        SkipConditionalFormatting = $SkipConditionalFormatting
    }
}

function Test-HasCustomExportOptions {
    param($Options)
    if ($null -eq $Options) {
        return $false
    }
    if ([int]$Options.TreeMaxDepth -ge 0) { return $true }
    if ([bool]$Options.TreeDirsOnly) { return $true }
    if ([bool]$Options.SkipAnalytics) { return $true }
    if ([bool]$Options.SkipPageSetup) { return $true }
    if ([bool]$Options.SkipConditionalFormatting) { return $true }
    foreach ($item in (Get-ExportSheetCatalog)) {
        if (-not [bool]$Options.IncludeSheets[$item.Key]) {
            return $true
        }
    }
    return $false
}

function Get-ExportOptionsSummaryLines {
    param($Options)
    $lines = New-Object System.Collections.Generic.List[string]
    if ($null -eq $Options) {
        return @()
    }
    $skippedSheets = New-Object System.Collections.Generic.List[string]
    foreach ($item in (Get-ExportSheetCatalog)) {
        if (-not [bool]$Options.IncludeSheets[$item.Key]) {
            [void]$skippedSheets.Add($item.Name)
        }
    }
    if ([bool]$Options.IncludeSheets['Tree']) {
        $treeNotes = New-Object System.Collections.Generic.List[string]
        if ([int]$Options.TreeMaxDepth -ge 0) {
            [void]$treeNotes.Add("最大深さ $([int]$Options.TreeMaxDepth) まで")
        }
        if ([bool]$Options.TreeDirsOnly) {
            [void]$treeNotes.Add('ディレクトリのみ（ファイル行を除外）')
        }
        if ($treeNotes.Count -gt 0) {
            [void]$lines.Add('ディレクトリ構造シートの抽出条件: ' + ($treeNotes -join ' / ') + '（分析・集計の数値は元レポート全体から計算しています）。')
        }
    }
    if ($skippedSheets.Count -gt 0) {
        [void]$lines.Add('出力をスキップしたシート: ' + ($skippedSheets -join '、'))
    }
    $skippedSteps = New-Object System.Collections.Generic.List[string]
    if ([bool]$Options.SkipAnalytics) {
        [void]$skippedSteps.Add('詳細分析の集計')
    }
    if ([bool]$Options.SkipPageSetup) {
        [void]$skippedSteps.Add('印刷設定（ページ設定）')
    }
    if ([bool]$Options.SkipConditionalFormatting) {
        [void]$skippedSteps.Add('条件付き書式・オートフィルタ')
    }
    if ($skippedSteps.Count -gt 0) {
        [void]$lines.Add('スキップした工程: ' + ($skippedSteps -join '、'))
    }
    return @($lines)
}

function Test-CancelRequested {
    param($ProgressState)
    if ($null -eq $ProgressState) {
        return $false
    }
    if ($ProgressState -is [hashtable] -and $ProgressState.ContainsKey('CancelRequested')) {
        return [bool]$ProgressState['CancelRequested']
    }
    return $false
}

function Assert-NotCancelled {
    param($ProgressState)
    if (Test-CancelRequested -ProgressState $ProgressState) {
        throw (New-Object System.OperationCanceledException 'ユーザーにより処理が中止されました。')
    }
}

function Write-ConvertProgress {
    param(
        [string]$Message,
        [int]$Percent = -1,
        $ProgressState = $null
    )
    $stamp = Get-Date -Format 'HH:mm:ss'
    $formatted = ''
    if ($Percent -ge 0) {
        $clamped = [Math]::Min(100, [Math]::Max(0, $Percent))
        $formatted = '[{0}] [{1,3}%] {2}' -f $stamp, $clamped, $Message
    }
    else {
        $formatted = '[{0}] {1}' -f $stamp, $Message
    }
    if ($null -ne $ProgressState -and $ProgressState -is [hashtable]) {
        $ProgressState['Status'] = $Message
        if ($Percent -ge 0) {
            $ProgressState['Percent'] = [Math]::Min(100, [Math]::Max(0, $Percent))
        }
        if ($ProgressState.ContainsKey('Logs') -and $null -ne $ProgressState['Logs']) {
            $ProgressState['Logs'].Enqueue($formatted)
        }
    }
    else {
        Write-Host $formatted
    }
}

function Format-DurationJa {
    param(
        [double]$Seconds,
        [switch]$AllowSubSecond
    )
    if ($Seconds -lt 0) {
        $Seconds = 0
    }
    if ($AllowSubSecond -and $Seconds -lt 1.0) {
        return '1 秒未満'
    }
    $rounded = [int][Math]::Max(1, [Math]::Round($Seconds))
    if ($rounded -lt 60) {
        return ('約 {0} 秒' -f $rounded)
    }
    $hours = [int][Math]::Floor($rounded / 3600)
    $minutes = [int][Math]::Floor(($rounded % 3600) / 60)
    $secs = [int]($rounded % 60)
    if ($hours -gt 0) {
        if ($minutes -gt 0) {
            return ('約 {0} 時間 {1} 分' -f $hours, $minutes)
        }
        return ('約 {0} 時間' -f $hours)
    }
    if ($secs -gt 0) {
        return ('約 {0} 分 {1} 秒' -f $minutes, $secs)
    }
    return ('約 {0} 分' -f $minutes)
}

function Get-CleanupReportPreview {
    param(
        [string]$Path,
        $ProgressState = $null
    )
    Set-StrictMode -Version 2.0
    if ([string]::IsNullOrWhiteSpace($Path)) {
        throw '入力ファイルを指定してください。'
    }
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        throw "入力ファイルが見つかりません: $Path"
    }
    $fullPath = [System.IO.Path]::GetFullPath($Path)
    $fileInfo = New-Object System.IO.FileInfo $fullPath
    $depthAll = @{}
    $depthDirs = @{}
    $totalLines = 0
    $inventoryEntryCount = 0
    $inventoryDirCount = 0
    $serviceCount = 0
    $summaryServiceCount = 0
    $deleteFileCount = 0
    $deleteDirCount = 0
    $currentLinkCount = 0
    $diskLineCount = 0
    $maxObservedDepth = -1
    $reportMaxDepth = $null
    $executedAt = ''
    $baseDir = ''
    $executionMode = ''
    $section = 'preamble'
    $inInventory = $false

    $utf8 = New-Object System.Text.UTF8Encoding $false
    $reader = New-Object System.IO.StreamReader ($fullPath, $utf8, $true)
    try {
        while ($null -ne ($line = $reader.ReadLine())) {
            $totalLines++
            if (($totalLines % 5000) -eq 0) {
                Assert-NotCancelled -ProgressState $ProgressState
            }
            if ($line -eq 'INVENTORY_TSV_BEGIN') {
                $inInventory = $true
                continue
            }
            if ($line -eq 'INVENTORY_TSV_END') {
                $inInventory = $false
                continue
            }
            if ($inInventory) {
                if ($line.Length -lt 2 -or $line[0] -eq '#') {
                    continue
                }
                if ($line.StartsWith("E`t")) {
                    $parts = $line.Split([char]9)
                    if ($parts.Length -ge 10) {
                        $depthVal = 0
                        if ([int]::TryParse($parts[9], [ref]$depthVal)) {
                            $inventoryEntryCount++
                            if ($depthVal -gt $maxObservedDepth) {
                                $maxObservedDepth = $depthVal
                            }
                            if ($depthAll.ContainsKey($depthVal)) {
                                $depthAll[$depthVal] = [int]$depthAll[$depthVal] + 1
                            }
                            else {
                                $depthAll[$depthVal] = 1
                            }
                            if ($parts[3] -eq 'D') {
                                $inventoryDirCount++
                                if ($depthDirs.ContainsKey($depthVal)) {
                                    $depthDirs[$depthVal] = [int]$depthDirs[$depthVal] + 1
                                }
                                else {
                                    $depthDirs[$depthVal] = 1
                                }
                            }
                        }
                    }
                }
                elseif ($line.StartsWith("S`t")) {
                    $serviceCount++
                }
                elseif ($line.StartsWith("H`tmax_depth`t")) {
                    $parts = $line.Split([char]9)
                    if ($parts.Length -ge 3 -and -not [string]::IsNullOrWhiteSpace($parts[2]) -and $parts[2] -ne 'unlimited') {
                        $reportMaxDepth = $parts[2].Trim()
                    }
                }
                continue
            }
            if ($line.Length -gt 2 -and $line[0] -eq '[' -and $line.TrimEnd().EndsWith(']')) {
                $title = $line.Trim()
                $title = $title.Substring(1, $title.Length - 2)
                $section = Get-ReportSectionName $title
                continue
            }
            switch ($section) {
                'preamble' {
                    if ($line -match '^実行日時\s{2,}:\s*(.*)$') { $executedAt = $Matches[1].Trim() }
                    elseif ($line -match '^対象ベースディレクトリ\s{2,}:\s*(.*)$') { $baseDir = $Matches[1].Trim() }
                    elseif ($line -match '^実行モード\s{2,}:\s*(.*)$') { $executionMode = $Matches[1].Trim() }
                }
                'current' {
                    if ($line -match '->') { $currentLinkCount++ }
                }
                'services' {
                    if ($line -match '\s{2,}\d+\s+件\s+\d+\s+件' -and $line -notmatch '^\s*合計\s{2,}') {
                        $summaryServiceCount++
                    }
                }
                'diskbefore' {
                    if (-not [string]::IsNullOrWhiteSpace($line)) { $diskLineCount++ }
                }
                'diskafter' {
                    if (-not [string]::IsNullOrWhiteSpace($line)) { $diskLineCount++ }
                }
                'files' {
                    $trim = $line.TrimEnd([char]13)
                    if ($trim.Length -gt 0 -and $trim -ne '(なし)' -and $trim -notmatch '^=+$') {
                        $deleteFileCount++
                    }
                }
                'dirs' {
                    $trim = $line.TrimEnd([char]13)
                    if ($trim.Length -gt 0 -and $trim -ne '(なし)' -and $trim -notmatch '^=+$') {
                        $deleteDirCount++
                    }
                }
                default { }
            }
        }
    }
    finally {
        $reader.Dispose()
    }
    if ($serviceCount -eq 0 -and $summaryServiceCount -gt 0) {
        $serviceCount = $summaryServiceCount
    }
    return [pscustomobject]@{
        Path                = $fullPath
        FileSizeBytes       = [int64]$fileInfo.Length
        TotalLines          = $totalLines
        ExecutedAt          = $executedAt
        BaseDir             = $baseDir
        ExecutionMode       = $executionMode
        ReportMaxDepth      = $reportMaxDepth
        ServiceCount        = $serviceCount
        DeleteFileCount     = $deleteFileCount
        DeleteDirCount      = $deleteDirCount
        CurrentLinkCount    = $currentLinkCount
        DiskLineCount       = $diskLineCount
        InventoryEntryCount = $inventoryEntryCount
        InventoryDirCount   = $inventoryDirCount
        MaxObservedDepth    = $maxObservedDepth
        DepthCountsAll      = $depthAll
        DepthCountsDirs     = $depthDirs
    }
}

function Get-FilteredTreeRowCount {
    param(
        $Preview,
        [int]$TreeMaxDepth = -1,
        [bool]$TreeDirsOnly = $false
    )
    if ($null -eq $Preview) {
        return 0
    }
    $source = $Preview.DepthCountsAll
    if ($TreeDirsOnly) {
        $source = $Preview.DepthCountsDirs
    }
    if ($null -eq $source -or $source.Count -eq 0) {
        return 0
    }
    $sum = 0
    foreach ($depth in @($source.Keys)) {
        if ($TreeMaxDepth -lt 0 -or [int]$depth -le $TreeMaxDepth) {
            $sum += [int]$source[$depth]
        }
    }
    return $sum
}

function Get-EstimatedExportDuration {
    param(
        $Preview,
        $Options
    )
    if ($null -eq $Options) {
        $Options = New-ExportOptions
    }
    $excelMaxRows = 1048000
    $totalLines = 0
    $invCount = 0
    $deleteFileCount = 0
    $deleteDirCount = 0
    $serviceCount = 0
    $diskLineCount = 0
    $linkCount = 0
    if ($null -ne $Preview) {
        $totalLines = [int]$Preview.TotalLines
        $invCount = [int]$Preview.InventoryEntryCount
        $deleteFileCount = [int]$Preview.DeleteFileCount
        $deleteDirCount = [int]$Preview.DeleteDirCount
        $serviceCount = [int]$Preview.ServiceCount
        $diskLineCount = [int]$Preview.DiskLineCount
        $linkCount = [int]$Preview.CurrentLinkCount
    }

    $skipInventory = [bool](
        $Options.SkipAnalytics -and
        (-not [bool]$Options.IncludeSheets['Tree']) -and
        (-not [bool]$Options.IncludeSheets['DeleteFiles']) -and
        (-not [bool]$Options.IncludeSheets['DeleteDirs'])
    )

    $parseSec = 0.2 + ($totalLines * $(if ($skipInventory) { 0.000004 } else { 0.000028 }))
    $analyticsSec = 0.0
    if (-not [bool]$Options.SkipAnalytics) {
        $analyticsSec = 0.15 + ($invCount * 0.000065) + (($deleteFileCount + $deleteDirCount) * 0.000035)
    }
    $startupSec = 2.4
    $pageSetupPerSheet = $(if ([bool]$Options.SkipPageSetup) { 0.0 } else { 1.7 })
    $treeRowFactor = $(if ([bool]$Options.SkipConditionalFormatting) { 0.00065 } else { 0.00095 })
    $targetRowFactor = $(if ([bool]$Options.SkipConditionalFormatting) { 0.00055 } else { 0.00075 })

    $treeRowCount = Get-FilteredTreeRowCount -Preview $Preview -TreeMaxDepth ([int]$Options.TreeMaxDepth) -TreeDirsOnly ([bool]$Options.TreeDirsOnly)
    $sheetEstimates = [ordered]@{}
    $enabledSheetCount = 0
    $totalWrittenRows = 0
    $sheetsTotalSec = 0.0
    $blockedReasons = New-Object System.Collections.Generic.List[string]

    foreach ($def in (Get-ExportSheetCatalog)) {
        $enabled = [bool]$Options.IncludeSheets[$def.Key]
        $rows = 0
        $baseSec = 0.35
        $rowSec = 0.0
        switch ($def.Key) {
            'Overview' { $rows = 45; $baseSec = 0.55 }
            'Analysis' { $rows = 70; $baseSec = 0.90 }
            'Services' { $rows = [Math]::Max(1, $serviceCount + 1); $baseSec = 0.45 }
            'Tree' { $rows = $treeRowCount; $baseSec = 0.35; $rowSec = $rows * $treeRowFactor }
            'Disk' { $rows = [Math]::Max(1, $diskLineCount); $baseSec = 0.30; $rowSec = $rows * 0.0004 }
            'DeleteFiles' { $rows = $deleteFileCount; $baseSec = 0.35; $rowSec = $rows * $targetRowFactor }
            'DeleteDirs' { $rows = $deleteDirCount; $baseSec = 0.35; $rowSec = $rows * $targetRowFactor }
            'CurrentLinks' { $rows = $linkCount; $baseSec = 0.30; $rowSec = $rows * 0.0005 }
            'Result' { $rows = 12; $baseSec = 0.30 }
        }
        $exceeds = $false
        $sec = 0.0
        if ($enabled) {
            $enabledSheetCount++
            $totalWrittenRows += $rows
            $sec = $baseSec + $pageSetupPerSheet + $rowSec
            $sheetsTotalSec += $sec
            if ($rows -gt $excelMaxRows) {
                $exceeds = $true
                [void]$blockedReasons.Add("$($def.Name) ($($rows.ToString('#,##0')) 行) が Excel の上限 ($($excelMaxRows.ToString('#,##0')) 行) を超えています。")
            }
        }
        $sheetEstimates[$def.Key] = [pscustomobject]@{
            Key               = $def.Key
            Name              = $def.Name
            Enabled           = $enabled
            RowCount          = $rows
            Seconds           = $sec
            FormattedSeconds  = $(if ($enabled) { Format-DurationJa -Seconds $sec -AllowSubSecond } else { 'スキップ' })
            ExceedsExcelLimit = $exceeds
        }
    }

    if ($enabledSheetCount -eq 0) {
        [void]$blockedReasons.Add('出力するシートを1つ以上選択してください。')
    }

    $saveSec = 0.6 + ($totalWrittenRows * 0.00014)
    $totalSec = $parseSec + $analyticsSec + $startupSec + $sheetsTotalSec + $saveSec
    if ($enabledSheetCount -eq 0) {
        $totalSec = 0.0
    }

    $severity = 'Normal'
    $recommendation = '通常の処理時間です。このまま「Excel作成開始」を実行できます。'
    if ($blockedReasons.Count -gt 0) {
        $severity = 'Blocked'
        $recommendation = ($blockedReasons -join ' ')
    }
    elseif ($totalSec -ge 120.0 -or ($sheetEstimates['Tree'].Enabled -and $treeRowCount -ge 30000)) {
        $severity = 'Heavy'
        $tips = New-Object System.Collections.Generic.List[string]
        if ($sheetEstimates['Tree'].Enabled -and $treeRowCount -ge 5000) {
            [void]$tips.Add('「ディレクトリ構造の出力をスキップ」または最大深さの制限')
        }
        if ($sheetEstimates['DeleteFiles'].Enabled -and $deleteFileCount -ge 20000) {
            [void]$tips.Add('「削除対象一覧の出力をスキップ」')
        }
        if (-not [bool]$Options.SkipAnalytics -and $invCount -ge 30000) {
            [void]$tips.Add('「詳細分析の集計をスキップ」')
        }
        if (-not [bool]$Options.SkipPageSetup) {
            [void]$tips.Add('「印刷設定をスキップ」')
        }
        if ($tips.Count -eq 0) {
            [void]$tips.Add('軽量または最速プリセットの利用')
        }
        $recommendation = '処理が非常に長くなる見込みです。' + ($tips -join '、') + 'を推奨します。'
    }
    elseif ($totalSec -ge 30.0 -or ($sheetEstimates['Tree'].Enabled -and $treeRowCount -ge 10000)) {
        $severity = 'Warning'
        $tips = New-Object System.Collections.Generic.List[string]
        if ($sheetEstimates['Tree'].Enabled -and $treeRowCount -ge 5000) {
            [void]$tips.Add('最大深さの制限やディレクトリ構造のスキップ')
        }
        if (-not [bool]$Options.SkipPageSetup) {
            [void]$tips.Add('印刷設定のスキップ')
        }
        if ($tips.Count -eq 0) {
            [void]$tips.Add('不要シートの除外')
        }
        $recommendation = 'やや時間がかかる見込みです。短縮したい場合は ' + ($tips -join '・') + 'をご検討ください。'
    }

    return [pscustomobject]@{
        TotalSeconds      = $totalSec
        FormattedDuration = $(if ($enabledSheetCount -eq 0) { '-' } else { Format-DurationJa -Seconds $totalSec })
        ParseSeconds      = $parseSec
        AnalyticsSeconds  = $analyticsSec
        StartupSeconds    = $startupSec
        SaveSeconds       = $saveSec
        SheetEstimates    = $sheetEstimates
        EnabledSheetCount = $enabledSheetCount
        TotalWrittenRows  = $totalWrittenRows
        TreeRowCount      = $treeRowCount
        SkipInventory     = $skipInventory
        Severity          = $severity
        Recommendation    = $recommendation
    }
}

function ConvertFrom-CleanupReportText {
    param(
        [string]$Text,
        [switch]$ShowProgress,
        [switch]$SkipAnalytics,
        [switch]$SkipInventoryEntries,
        $ProgressState = $null,
        [int]$ProgressStartPercent = 0,
        [int]$ProgressEndPercent = 15
    )
    Set-StrictMode -Version 2.0
    $normalized = $Text -replace "`r`n", "`n" -replace "`r", "`n"
    $lines = $normalized -split "`n", -1
    $report = New-CleanupReport
    $section = 'preamble'
    $inInventory = $false
    $lastLabel = ''
    $lineTotal = $lines.Count
    $lineNo = 0
    $nextReport = 5000
    $parseEnd = $ProgressEndPercent
    if (-not $SkipAnalytics -and $ProgressEndPercent -gt ($ProgressStartPercent + 2)) {
        $parseEnd = $ProgressStartPercent + [int][Math]::Floor(($ProgressEndPercent - $ProgressStartPercent) * 0.65)
    }
    if ($ShowProgress -or $null -ne $ProgressState) {
        Write-ConvertProgress -Message ('レポートを解析しています... (全 {0} 行)' -f $lineTotal) -Percent $ProgressStartPercent -ProgressState $ProgressState
    }
    foreach ($line in $lines) {
        $lineNo++
        if (($lineNo % 2000) -eq 0) {
            Assert-NotCancelled -ProgressState $ProgressState
        }
        if (($ShowProgress -or $null -ne $ProgressState) -and $lineNo -ge $nextReport) {
            $ratio = [double]$lineNo / [double][Math]::Max(1, $lineTotal)
            $pct = $ProgressStartPercent + [int][Math]::Floor(($parseEnd - $ProgressStartPercent) * $ratio)
            Write-ConvertProgress -Message ('レポート解析中: {0} / {1} 行 ({2}%)' -f $lineNo.ToString('#,##0'), $lineTotal.ToString('#,##0'), [int](100 * $ratio)) -Percent $pct -ProgressState $ProgressState
            $nextReport += 5000
        }
        if ($line -eq 'INVENTORY_TSV_BEGIN') {
            $inInventory = $true
            continue
        }
        if ($line -eq 'INVENTORY_TSV_END') {
            $inInventory = $false
            continue
        }
        if ($inInventory) {
            if (-not [string]::IsNullOrWhiteSpace($line) -and -not $line.StartsWith('#')) {
                if ($SkipInventoryEntries -and $line.StartsWith("E`t")) {
                    $lastTab = $line.LastIndexOf([char]9)
                    if ($lastTab -lt 0 -or $line.Substring($lastTab + 1) -ne '0') {
                        continue
                    }
                }
                Add-InventoryRecord -Report $report -Line $line
            }
            continue
        }
        if ($line -match '^\[(.+)\]\s*$') {
            $section = Get-ReportSectionName $Matches[1]
            continue
        }
        switch ($section) {
            'preamble' { Add-PreambleLine -Report $report -Line $line -LastLabel ([ref]$lastLabel) }
            'current' { Add-CurrentLinkLine -Report $report -Line $line }
            'services' { Add-ServiceSummaryLine -Report $report -Line $line }
            'diskbefore' { if (-not [string]::IsNullOrWhiteSpace($line)) { [void]$report.DiskBefore.Add($line) } }
            'diskafter' { if (-not [string]::IsNullOrWhiteSpace($line)) { [void]$report.DiskAfter.Add($line) } }
            'files' { Add-PathListLine -List $report.DeleteFiles -Line $line }
            'dirs' { Add-PathListLine -List $report.DeleteDirs -Line $line }
            'result' { Add-DeletionResultLine -Report $report -Line $line }
            'scandetails' { Add-ScanDetailLine -Report $report -Line $line }
            'protection' { Add-ProtectionNoteLine -Report $report -Line $line }
            'deleteissues' { Add-DeleteIssueLine -Report $report -Line $line }
            default { }
        }
    }
    Assert-NotCancelled -ProgressState $ProgressState
    $depthLimit = Get-InventoryDepthLimit $report
    if ($null -ne $depthLimit) {
        [void]$report.ParseNotes.Add("構造一覧の行は深さ $depthLimit までです。ディレクトリサイズは配下のファイルとシンボリックリンクの見かけサイズの合計ですが、構造に基づく件数、削除見込のサイズ、保持の内訳、ファイルの上位・年齢の分析は、深さ $depthLimit までの行だけが対象です。削除対象一覧は深さ制限されていません。")
    }
    Add-CleanupWarnings -Report $report
    if ($SkipAnalytics) {
        if ($ShowProgress -or $null -ne $ProgressState) {
            Write-ConvertProgress -Message '解析完了（詳細分析はスキップ設定のため省略しました）。' -Percent $ProgressEndPercent -ProgressState $ProgressState
        }
        return $report
    }
    if ($ShowProgress -or $null -ne $ProgressState) {
        Write-ConvertProgress -Message '解析完了。集計・分析を行っています...' -Percent $parseEnd -ProgressState $ProgressState
    }
    $report.Analytics = Get-CleanupAnalytics -Report $report
    Assert-NotCancelled -ProgressState $ProgressState
    $warningList = New-Object System.Collections.Generic.List[string]
    foreach ($warning in @($report.Warnings)) {
        [void]$warningList.Add([string]$warning)
    }
    foreach ($row in $report.Analytics.Consistency) {
        if (-not $row.Ok) {
            $reportedText = '記載なし'
            if ($null -ne $row.Reported) {
                $reportedText = [string]$row.Reported
            }
            [void]$warningList.Add("件数の不一致: $($row.Name) はレポートが $reportedText 、一覧が $($row.Actual) です。")
        }
    }
    foreach ($note in $report.Analytics.QualityNotes) {
        [void]$warningList.Add("データ品質: $note")
    }
    $report.Warnings = @($warningList)
    $report.Analytics.Findings = @(New-CleanupFindings -Report $report -Analytics $report.Analytics)
    if ($ShowProgress -or $null -ne $ProgressState) {
        Write-ConvertProgress -Message '集計・分析が完了しました。' -Percent $ProgressEndPercent -ProgressState $ProgressState
    }
    return $report
}

function Get-InventoryIndex {
    param($Report)
    $index = @{}
    foreach ($entry in $Report.InventoryEntries) {
        $index[$entry.Path] = $entry
    }
    return $index
}

function Get-SnapshotBytes {
    param($Report)
    $total = $null
    foreach ($entry in $Report.InventoryEntries) {
        if ($entry.Depth -eq 0) {
            if ($null -eq $total) {
                $total = [int64]0
            }
            $total += [int64]$entry.AggBytes
        }
    }
    if ($null -eq $total) {
        foreach ($svc in $Report.InventoryServices) {
            if ($svc.Exists) {
                if ($null -eq $total) {
                    $total = [int64]0
                }
                $total += [int64]$svc.Bytes
            }
        }
    }
    return $total
}

function Get-MergedServiceRows {
    param($Report)
    $summaryByPath = @{}
    $orderedSummary = New-Object System.Collections.Generic.List[object]
    foreach ($summary in $Report.ServiceSummaries) {
        if ($summary.IsTotal) {
            continue
        }
        $summaryByPath[$summary.Path] = $summary
        [void]$orderedSummary.Add($summary)
    }
    $rows = New-Object System.Collections.Generic.List[object]
    if ($Report.InventoryServices.Count -gt 0) {
        foreach ($inv in $Report.InventoryServices) {
            $summary = $null
            if ($summaryByPath.ContainsKey($inv.Path)) {
                $summary = $summaryByPath[$inv.Path]
            }
            [void]$rows.Add([pscustomobject]@{ Inventory = $inv; Summary = $summary })
        }
        return $rows
    }
    foreach ($summary in $orderedSummary) {
        [void]$rows.Add([pscustomobject]@{ Inventory = $null; Summary = $summary })
    }
    return $rows
}

function Get-ColumnLetter {
    param([int]$Index)
    $number = $Index
    $name = ''
    while ($number -gt 0) {
        $remainder = ($number - 1) % 26
        $name = [char](65 + $remainder) + $name
        $number = [int](($number - 1) / 26)
    }
    return $name
}

function Set-RangeFont {
    param(
        $Range,
        [int]$Size,
        [int]$Color,
        [bool]$Bold,
        [bool]$Italic = $false
    )
    $Range.Font.Name = $script:FontName
    $Range.Font.Size = $Size
    $Range.Font.Color = $Color
    $Range.Font.Bold = $Bold
    $Range.Font.Italic = $Italic
}

function Set-ThinBorder {
    param($Range, [int]$Color)
    $Range.Borders.LineStyle = 1
    $Range.Borders.Weight = 2
    $Range.Borders.Color = $Color
}

function Write-CellMatrixCellByCell {
    param(
        $Sheet,
        [int]$StartRow,
        [int]$StartColumn,
        $Matrix,
        [int]$RowOffset,
        [int]$RowLength,
        [int]$ColumnCount
    )
    for ($r = 0; $r -lt $RowLength; $r++) {
        $srcRow = $RowOffset + $r
        for ($column = 0; $column -lt $ColumnCount; $column++) {
            $value = $Matrix[$srcRow, $column]
            $cell = $Sheet.Cells.Item(($StartRow + $srcRow), ($StartColumn + $column))
            if ($null -eq $value -or ($value -is [string] -and [string]$value -eq '')) {
                $cell.Value2 = ''
            }
            elseif ($value -is [string]) {
                $cell.Value2 = [string]$value
            }
            else {
                $number = [double]$value
                $rounded = [math]::Round($number)
                if ([math]::Abs($number - $rounded) -lt 0.000001) {
                    $literal = ([int64]$rounded).ToString([System.Globalization.CultureInfo]::InvariantCulture)
                }
                else {
                    $literal = $number.ToString('G15', [System.Globalization.CultureInfo]::InvariantCulture)
                }
                $cell.Formula = $literal
            }
        }
    }
}

function Write-CellMatrix {
    param(
        $Sheet,
        [int]$StartRow,
        [int]$StartColumn,
        $Matrix,
        $ProgressState = $null,
        [scriptblock]$ProgressCallback = $null
    )
    $rowCount = $Matrix.GetLength(0)
    $columnCount = $Matrix.GetLength(1)
    if ($rowCount -le 0 -or $columnCount -le 0) {
        return
    }
    $chunkSize = 500
    for ($offset = 0; $offset -lt $rowCount; $offset += $chunkSize) {
        Assert-NotCancelled -ProgressState $ProgressState
        $len = [Math]::Min($chunkSize, $rowCount - $offset)
        $chunk = New-Object 'object[,]' $len, $columnCount
        for ($r = 0; $r -lt $len; $r++) {
            $srcRow = $offset + $r
            for ($column = 0; $column -lt $columnCount; $column++) {
                $value = $Matrix[$srcRow, $column]
                if ($null -eq $value -or ($value -is [string] -and [string]$value -eq '')) {
                    $chunk[$r, $column] = ''
                }
                elseif ($value -is [string]) {
                    $chunk[$r, $column] = [string]$value
                }
                else {
                    $chunk[$r, $column] = [double]$value
                }
            }
        }
        $firstRow = $StartRow + $offset
        $lastRow = $firstRow + $len - 1
        try {
            $targetRange = $Sheet.Range($Sheet.Cells.Item($firstRow, $StartColumn), $Sheet.Cells.Item($lastRow, $StartColumn + $columnCount - 1))
            $targetRange.Value2 = $chunk
        }
        catch {
            # COM 配列代入が失敗する環境・長大文字列ではセル単位のフォールバックへ切り替える
            Write-CellMatrixCellByCell -Sheet $Sheet -StartRow $StartRow -StartColumn $StartColumn `
                -Matrix $Matrix -RowOffset $offset -RowLength $len -ColumnCount $columnCount
        }
        if ($null -ne $ProgressCallback) {
            & $ProgressCallback ($offset + $len) $rowCount
        }
    }
}

function New-CellMatrix {
    param(
        [System.Collections.Generic.List[object]]$Rows,
        [int]$Columns
    )
    $matrix = New-Object 'object[,]' $Rows.Count, $Columns
    for ($row = 0; $row -lt $Rows.Count; $row++) {
        $source = @($Rows[$row])
        for ($column = 0; $column -lt $Columns; $column++) {
            $value = ''
            if ($column -lt $source.Count -and $null -ne $source[$column]) {
                $value = $source[$column]
            }
            $matrix[$row, $column] = $value
        }
    }
    # 2次元配列をパイプラインで展開しない
    return ,$matrix
}

function Set-SheetChrome {
    param(
        $Excel,
        $Sheet,
        [string]$HeaderTitle,
        [int]$HeaderRows,
        [int]$TabColor,
        [bool]$SkipPageSetup = $false
    )
    $Sheet.Tab.Color = $TabColor
    $Sheet.Activate() | Out-Null
    $window = $Excel.ActiveWindow
    $window.FreezePanes = $false
    if ($HeaderRows -gt 0) {
        $window.SplitColumn = 0
        $window.SplitRow = $HeaderRows
        $window.FreezePanes = $true
    }
    $window.DisplayGridlines = $false
    $window.Zoom = 100

    if ($SkipPageSetup) {
        return
    }

    $page = $Sheet.PageSetup
    $page.Orientation = 2
    $page.PaperSize = 9
    $page.Zoom = $false
    $page.FitToPagesWide = 1
    try {
        $page.FitToPagesTall = $false
    }
    catch {
        $page.FitToPagesTall = 0
    }
    $page.CenterHorizontally = $true
    $page.PrintGridlines = $false
    $page.PrintHeadings = $false
    $page.LeftMargin = $Excel.CentimetersToPoints(1.2)
    $page.RightMargin = $Excel.CentimetersToPoints(1.2)
    $page.TopMargin = $Excel.CentimetersToPoints(1.5)
    $page.BottomMargin = $Excel.CentimetersToPoints(1.4)
    $page.HeaderMargin = $Excel.CentimetersToPoints(0.6)
    $page.FooterMargin = $Excel.CentimetersToPoints(0.6)
    if ($HeaderRows -gt 0) {
        $page.PrintTitleRows = '$1:$' + $HeaderRows
    }
    $page.LeftHeader = '&"' + $script:FontName + '"&8' + $HeaderTitle
    $page.RightHeader = '&"' + $script:FontName + '"&8&D'
    $page.LeftFooter = '&"' + $script:FontName + '"&8ログクリーンアップ レポート'
    $page.RightFooter = '&"' + $script:FontName + '"&8&P / &N'
    $page.CenterFooter = ''
}

function Set-PreferredWidths {
    param(
        $Sheet,
        [int]$ColumnCount,
        [hashtable]$Preferred
    )
    for ($column = 1; $column -le $ColumnCount; $column++) {
        $item = $Sheet.Columns.Item($column)
        if ($Preferred.ContainsKey($column)) {
            $item.ColumnWidth = $Preferred[$column]
        }
        else {
            $item.AutoFit() | Out-Null
            if ($item.ColumnWidth -lt 12) {
                $item.ColumnWidth = 12
            }
            if ($item.ColumnWidth -gt 70) {
                $item.ColumnWidth = 70
            }
        }
    }
}

function Add-MonotoneFormats {
    param(
        $Excel,
        $Range,
        [int]$KindColumn,
        [int]$FirstDataRow
    )
    if ($null -eq $Range -or $KindColumn -le 0) {
        return
    }
    $letter = Get-ColumnLetter $KindColumn
    $separator = ','
    try {
        $separator = [string]$Excel.International(5)
    }
    catch {
        $separator = ','
    }
    if ([string]::IsNullOrEmpty($separator)) {
        $separator = ','
    }
    $missing = [System.Reflection.Missing]::Value
    try {
        $directoryRule = $Range.FormatConditions.Add(2, $missing, ('=${0}{1}="ディレクトリ"' -f $letter, $FirstDataRow))
        $directoryRule.Interior.Pattern = 1
        $directoryRule.Interior.Color = $script:ColorDir
        $directoryRule.Font.Name = $script:FontName
        $directoryRule.Font.Color = $script:ColorText
        $directoryRule.Font.Bold = $true
        $directoryRule.StopIfTrue = $true
    }
    catch {
        return
    }
    try {
        $altFormula = '=AND(${0}{1}<>"ディレクトリ"{2}MOD(ROW(){2}2)=0)' -f $letter, $FirstDataRow, $separator
        $altRule = $Range.FormatConditions.Add(2, $missing, $altFormula)
        $altRule.Interior.Pattern = 1
        $altRule.Interior.Color = $script:ColorAlt
        $altRule.Font.Name = $script:FontName
        $altRule.Font.Color = $script:ColorText
    }
    catch {
        # ロケールで関数名を解釈できない場合でも、直接指定した文字色と警告色は残す。
    }
    try {
        $linkRule = $Range.FormatConditions.Add(2, $missing, ('=${0}{1}="シンボリックリンク"' -f $letter, $FirstDataRow))
        $linkRule.Font.Name = $script:FontName
        $linkRule.Font.Color = $script:ColorText
        $linkRule.Font.Italic = $true
    }
    catch {
    }
}

function Write-DataTable {
    param(
        $Excel,
        $Sheet,
        [string[]]$Headers,
        [System.Collections.Generic.List[object]]$Rows,
        [int[]]$NumericColumns,
        [int]$CautionColumn,
        [bool[]]$CautionFlags,
        [int]$KindColumn,
        [string]$EmptyText,
        [hashtable]$Widths,
        [int]$TabColor,
        [string]$PrintTitle,
        [bool]$SkipPageSetup = $false,
        [bool]$SkipConditionalFormatting = $false,
        $ProgressState = $null,
        [scriptblock]$ProgressCallback = $null
    )
    $columnCount = $Headers.Count
    $Sheet.Cells.Font.Name = $script:FontName
    $Sheet.Cells.Font.Size = 10
    $Sheet.Cells.Font.Color = $script:ColorText

    $headerMatrix = New-Object 'object[,]' 1, $columnCount
    for ($column = 0; $column -lt $columnCount; $column++) {
        $headerMatrix[0, $column] = $Headers[$column]
    }
    Write-CellMatrix -Sheet $Sheet -StartRow 1 -StartColumn 1 -Matrix $headerMatrix -ProgressState $ProgressState
    $headerRange = $Sheet.Range($Sheet.Cells.Item(1, 1), $Sheet.Cells.Item(1, $columnCount))
    $headerRange.Interior.Color = $script:ColorAccent
    Set-RangeFont -Range $headerRange -Size 10 -Color $script:ColorWhite -Bold $true
    $headerRange.HorizontalAlignment = -4108
    $headerRange.VerticalAlignment = -4108
    $headerRange.WrapText = $true
    Set-ThinBorder -Range $headerRange -Color $script:ColorAccent
    $Sheet.Rows.Item(1).RowHeight = 24

    $lastDataRow = 1
    if ($Rows.Count -eq 0) {
        $Sheet.Cells.Item(2, 1).Value2 = ConvertTo-ExcelText $EmptyText
        $emptyRange = $Sheet.Range($Sheet.Cells.Item(2, 1), $Sheet.Cells.Item(2, $columnCount))
        $emptyRange.Merge() | Out-Null
        Set-RangeFont -Range $emptyRange -Size 10 -Color $script:ColorText -Bold $false -Italic $true
        $emptyRange.Interior.Color = $script:ColorAlt
        $emptyRange.VerticalAlignment = -4108
        Set-ThinBorder -Range $emptyRange -Color $script:ColorLine
        $Sheet.Rows.Item(2).RowHeight = 20
        $lastDataRow = 2
    }
    else {
        $matrix = New-CellMatrix -Rows $Rows -Columns $columnCount
        Write-CellMatrix -Sheet $Sheet -StartRow 2 -StartColumn 1 -Matrix $matrix -ProgressState $ProgressState -ProgressCallback $ProgressCallback
        Assert-NotCancelled -ProgressState $ProgressState
        $lastDataRow = 1 + $Rows.Count
        $dataRange = $Sheet.Range($Sheet.Cells.Item(2, 1), $Sheet.Cells.Item($lastDataRow, $columnCount))
        Set-RangeFont -Range $dataRange -Size 10 -Color $script:ColorText -Bold $false
        $dataRange.VerticalAlignment = -4108
        $dataRange.HorizontalAlignment = -4131
        Set-ThinBorder -Range $dataRange -Color $script:ColorLine
        $Sheet.Rows.Item('2:' + $lastDataRow).RowHeight = 18

        foreach ($numericColumn in $NumericColumns) {
            $numberRange = $Sheet.Range($Sheet.Cells.Item(2, $numericColumn), $Sheet.Cells.Item($lastDataRow, $numericColumn))
            $numberRange.NumberFormat = '#,##0'
            $numberRange.HorizontalAlignment = -4152
        }
        if ($CautionColumn -gt 0 -and $null -ne $CautionFlags) {
            for ($row = 0; $row -lt $CautionFlags.Length; $row++) {
                if ($CautionFlags[$row]) {
                    $cell = $Sheet.Cells.Item(2 + $row, $CautionColumn)
                    $cell.Font.Name = $script:FontName
                    $cell.Font.Color = $script:ColorWarn
                    $cell.Font.Bold = $true
                }
            }
        }
        if (-not $SkipConditionalFormatting) {
            Add-MonotoneFormats -Excel $Excel -Range $dataRange -KindColumn $KindColumn -FirstDataRow 2
            $filterRange = $Sheet.Range($Sheet.Cells.Item(1, 1), $Sheet.Cells.Item($lastDataRow, $columnCount))
            $filterRange.AutoFilter() | Out-Null
        }
    }

    Assert-NotCancelled -ProgressState $ProgressState
    Set-PreferredWidths -Sheet $Sheet -ColumnCount $columnCount -Preferred $Widths
    Set-SheetChrome -Excel $Excel -Sheet $Sheet -HeaderTitle $PrintTitle -HeaderRows 1 -TabColor $TabColor -SkipPageSetup $SkipPageSetup
    return $lastDataRow
}

function Format-ByteSizeJa {
    param($Bytes)
    if ($null -eq $Bytes -or "$Bytes" -eq '') {
        return ''
    }
    $text = Format-ByteSize $Bytes
    if ($text -match '^(\d+) B$') {
        return ($Matches[1] + ' バイト')
    }
    return $text
}

function Format-PercentText {
    param($Numerator, $Denominator)
    if ($null -eq $Numerator -or $null -eq $Denominator) {
        return ''
    }
    $den = [decimal]$Denominator
    if ($den -eq 0) {
        return ''
    }
    $pct = ([decimal]$Numerator) * 100 / $den
    $culture = [System.Globalization.CultureInfo]::InvariantCulture
    return [string]::Format($culture, '{0:0.0}%', $pct)
}

function Get-ReclaimPercentText {
    param(
        $ReclaimBytes,
        $TotalBytes,
        $MissingCount
    )
    if ($null -eq $TotalBytes -or "$TotalBytes" -eq '') {
        return ''
    }
    $total = [int64]$TotalBytes
    if ($total -le 0) {
        return ''
    }
    $missing = 0
    if ($null -ne $MissingCount -and "$MissingCount" -ne '') {
        $missing = [int]$MissingCount
    }
    # 構造に無い削除対象があると、分子だけが小さくなり割合が過少になる。
    if ($missing -gt 0) {
        return '一部不明'
    }
    return (Format-PercentText $ReclaimBytes $total)
}

function Add-Int64 {
    param([int64]$Left, [int64]$Right)
    return [int64]([decimal]$Left + [decimal]$Right)
}

function Get-AnalyticsServiceKey {
    param(
        $Tier,
        $Service,
        [string]$Path
    )
    $tierText = [string]$Tier
    $serviceText = [string]$Service
    if (-not [string]::IsNullOrEmpty($tierText) -and -not [string]::IsNullOrEmpty($serviceText) -and $tierText -ne '-' -and $serviceText -ne '-') {
        return ($tierText + '/' + $serviceText)
    }
    if ($Path -match '/(front|back)/logs/([^/]+)') {
        return ($Matches[1] + '/' + $Matches[2])
    }
    return '-'
}

function ConvertTo-DateOrNull {
    param([string]$Text)
    if ([string]::IsNullOrEmpty($Text)) {
        return $null
    }
    $matched = [regex]::Match($Text, '(\d{4})-(\d{2})-(\d{2})')
    if (-not $matched.Success) {
        return $null
    }
    try {
        return New-Object datetime ([int]$matched.Groups[1].Value), ([int]$matched.Groups[2].Value), ([int]$matched.Groups[3].Value)
    }
    catch {
        return $null
    }
}

function Get-AgeBucketName {
    param($Days)
    if ($null -eq $Days) {
        return '更新日時不明'
    }
    $n = [int]$Days
    if ($n -le 0) { return '基準日以降' }
    if ($n -le 7) { return '1〜7日前' }
    if ($n -le 30) { return '8〜30日前' }
    if ($n -le 90) { return '31〜90日前' }
    return '91日以上前'
}

function Test-MountCoversPath {
    param([string]$Mount, [string]$Path)
    $mount = [string]$Mount
    $path = [string]$Path
    if ([string]::IsNullOrEmpty($mount)) {
        return $false
    }
    $mount = $mount.TrimEnd('/')
    $path = $path.TrimEnd('/')
    if ([string]::IsNullOrEmpty($mount)) { $mount = '/' }
    if ([string]::IsNullOrEmpty($path)) { $path = '/' }
    if ($mount -eq '/') { return $true }
    if ($path -eq $mount) { return $true }
    return $path.StartsWith($mount + '/')
}

function ConvertTo-DfRow {
    param([string]$Text)
    if ($Text -match '^(Filesystem|ファイルシステム)\b') {
        return $null
    }
    $parts = [regex]::Split($Text.Trim(), '\s+')
    if ($parts.Count -lt 6) {
        return $null
    }
    if ($parts[4] -notmatch '^(\d+)%$') {
        return $null
    }
    $percent = [int]$Matches[1]
    $mount = [string]($parts[5..($parts.Count - 1)] -join ' ')
    return [pscustomobject]@{
        UsePercent = $percent
        Avail      = [string]$parts[3]
        Mount      = $mount.Trim()
        Size       = [string]$parts[1]
        Used       = [string]$parts[2]
        Filesystem = [string]$parts[0]
    }
}

function Select-CoveringItem {
    param(
        $Rows,
        [string]$BasePath,
        [string]$Property
    )
    if ($null -eq $Rows -or $Rows.Count -eq 0) {
        return $null
    }
    $best = $null
    $bestLen = -1
    foreach ($row in $Rows) {
        if ($null -eq $row) { continue }
        $mount = [string]$row.$Property
        if (Test-MountCoversPath -Mount $mount -Path $BasePath) {
            $len = $mount.TrimEnd('/').Length
            if ([string]::IsNullOrEmpty($mount.TrimEnd('/'))) { $len = 1 }
            if ($null -eq $best -or $len -gt $bestLen) {
                $best = $row
                $bestLen = $len
            }
        }
    }
    if ($null -ne $best) { return $best }
    return $Rows[$Rows.Count - 1]
}

function Get-DiskSnapshot {
    param($Lines, [string]$BasePath)
    $dfRows = New-Object System.Collections.Generic.List[object]
    $duRows = New-Object System.Collections.Generic.List[object]
    $failed = $false
    foreach ($line in $Lines) {
        $text = [string]$line
        if ([string]::IsNullOrWhiteSpace($text)) { continue }
        if ($text -match '取得失敗') { $failed = $true }
        $trim = $text.Trim()
        if ($trim.StartsWith('---')) { continue }
        if ($trim -match '^(\d+(?:\.\d+)?)([KMGTP])?[ \t]+(\S.*)$') {
            $sizeText = [string]$Matches[1]
            if (-not [string]::IsNullOrEmpty([string]$Matches[2])) {
                $sizeText += [string]$Matches[2]
            }
            $duPath = [string]$Matches[3]
            [void]$duRows.Add([pscustomobject]@{
                    SizeText = $sizeText
                    Path     = $duPath.Trim()
                })
            continue
        }
        $df = ConvertTo-DfRow $trim
        if ($null -ne $df) {
            [void]$dfRows.Add($df)
        }
    }
    $duText = ''
    $chosenDu = Select-CoveringItem -Rows $duRows -BasePath $BasePath -Property 'Path'
    if ($null -ne $chosenDu) {
        $duText = ('{0}（{1}）' -f $chosenDu.SizeText, $chosenDu.Path)
        $failed = $false
    }
    $chosenDf = Select-CoveringItem -Rows $dfRows -BasePath $BasePath -Property 'Mount'
    return [pscustomobject]@{
        Df     = $chosenDf
        DuText = $duText
        Failed = $failed
    }
}

function New-ServiceStat {
    return [pscustomobject]@{
        FileBytes   = [int64]0
        FileCount   = 0
        FileMissing = 0
        DirBytes    = [int64]0
        DirCount    = 0
        DirMissing  = 0
    }
}

function Test-UnixPathWithin {
    param([string]$Child, [string]$Parent)
    if ([string]::IsNullOrEmpty($Parent) -or [string]::IsNullOrEmpty($Child)) {
        return $false
    }
    $parent = $Parent.TrimEnd('/')
    if ($parent.Length -eq 0) {
        $parent = '/'
    }
    $child = $Child.TrimEnd('/')
    if ($child.Length -eq 0) {
        $child = '/'
    }
    if ($parent -eq '/') {
        return $true
    }
    if ($child -eq $parent) {
        return $true
    }
    return $Child.StartsWith($parent + '/')
}

function Get-CurrentTargetPath {
    param($Link)
    $target = [string]$Link.Target
    if ($target -match '^(.*)\s+\((循環シンボリックリンク|リンク先が存在しません|解決不可)') {
        $target = $Matches[1].Trim()
    }
    return $target.Trim()
}

function Get-OuterProtectedTargets {
    param($Report, $Index)
    $raw = New-Object System.Collections.Generic.List[string]
    foreach ($link in $Report.CurrentLinks) {
        if ($link.Warning) {
            continue
        }
        $target = Get-CurrentTargetPath $link
        if ([string]::IsNullOrEmpty($target)) {
            continue
        }
        if (-not $Index.ContainsKey($target)) {
            continue
        }
        $seen = $false
        foreach ($existing in $raw) {
            if ($existing -eq $target) {
                $seen = $true
                break
            }
        }
        if (-not $seen) {
            [void]$raw.Add($target)
        }
    }
    $sorted = @($raw | Sort-Object { $_.Length }, { $_ })
    $outer = New-Object System.Collections.Generic.List[string]
    $skipped = 0
    foreach ($target in $sorted) {
        if ([string]::IsNullOrEmpty([string]$target)) {
            continue
        }
        $covered = $false
        foreach ($parent in $outer) {
            if (Test-UnixPathWithin -Child $target -Parent $parent) {
                $covered = $true
                break
            }
        }
        if ($covered) {
            $skipped++
        }
        else {
            [void]$outer.Add([string]$target)
        }
    }
    return [pscustomobject]@{
        Targets = $outer
        Skipped = $skipped
    }
}

function Get-RetentionBreakdown {
    param($Report, $Cutoff, $DeleteFileSet, $OuterTargets)
    $result = [pscustomobject]@{
        CandidateCount    = 0
        CandidateBytes    = [int64]0
        FreshCount        = 0
        FreshBytes        = [int64]0
        ProtectedOldCount = 0
        ProtectedOldBytes = [int64]0
        OutsideCount      = 0
        OutsideBytes      = [int64]0
        UnexplainedCount  = 0
        UnexplainedBytes  = [int64]0
        UnknownCount      = 0
        UnknownBytes      = [int64]0
    }
    $serviceRoots = New-Object System.Collections.Generic.List[string]
    foreach ($svc in $Report.InventoryServices) {
        if ($svc.Exists -and -not [string]::IsNullOrEmpty([string]$svc.Path)) {
            [void]$serviceRoots.Add([string]$svc.Path)
        }
    }
    if ($serviceRoots.Count -eq 0) {
        foreach ($summary in $Report.ServiceSummaries) {
            if ($summary.IsTotal) {
                continue
            }
            if ($summary.Note -match 'ディレクトリなし') {
                continue
            }
            if (-not [string]::IsNullOrEmpty([string]$summary.Path)) {
                [void]$serviceRoots.Add([string]$summary.Path)
            }
        }
    }
    $linkPaths = @{}
    foreach ($link in $Report.CurrentLinks) {
        $linkPaths[[string]$link.Link] = $true
    }
    foreach ($entry in $Report.InventoryEntries) {
        if ($entry.Kind -ne 'F' -and $entry.Kind -ne 'L') {
            continue
        }
        $path = [string]$entry.Path
        $bytes = [int64]$entry.OwnBytes
        $inDelete = $DeleteFileSet.ContainsKey($path)
        $underService = $false
        foreach ($root in $serviceRoots) {
            if (Test-UnixPathWithin -Child $path -Parent $root) {
                $underService = $true
                break
            }
        }
        $underProtected = $false
        foreach ($target in $OuterTargets) {
            if (Test-UnixPathWithin -Child $path -Parent $target) {
                $underProtected = $true
                break
            }
        }
        if ($linkPaths.ContainsKey($path)) {
            $underProtected = $true
        }
        if ($inDelete) {
            $result.CandidateCount = [int]$result.CandidateCount + 1
            $result.CandidateBytes = Add-Int64 ([int64]$result.CandidateBytes) $bytes
            continue
        }
        $mtime = $null
        if ($null -ne $Cutoff) {
            $mtime = ConvertTo-DateOrNull ([string]$entry.Mtime)
        }
        $days = $null
        if ($null -ne $Cutoff -and $null -ne $mtime) {
            $days = $Cutoff.Date.Subtract($mtime.Date).Days
        }
        if ($underProtected) {
            if ($null -eq $days) {
                $result.UnknownCount = [int]$result.UnknownCount + 1
                $result.UnknownBytes = Add-Int64 ([int64]$result.UnknownBytes) $bytes
            }
            elseif ([int]$days -le 0) {
                $result.FreshCount = [int]$result.FreshCount + 1
                $result.FreshBytes = Add-Int64 ([int64]$result.FreshBytes) $bytes
            }
            else {
                $result.ProtectedOldCount = [int]$result.ProtectedOldCount + 1
                $result.ProtectedOldBytes = Add-Int64 ([int64]$result.ProtectedOldBytes) $bytes
            }
            continue
        }
        if (-not $underService) {
            $result.OutsideCount = [int]$result.OutsideCount + 1
            $result.OutsideBytes = Add-Int64 ([int64]$result.OutsideBytes) $bytes
            continue
        }
        if ($null -eq $days) {
            $result.UnknownCount = [int]$result.UnknownCount + 1
            $result.UnknownBytes = Add-Int64 ([int64]$result.UnknownBytes) $bytes
        }
        elseif ([int]$days -le 0) {
            $result.FreshCount = [int]$result.FreshCount + 1
            $result.FreshBytes = Add-Int64 ([int64]$result.FreshBytes) $bytes
        }
        else {
            $result.UnexplainedCount = [int]$result.UnexplainedCount + 1
            $result.UnexplainedBytes = Add-Int64 ([int64]$result.UnexplainedBytes) $bytes
        }
    }
    return $result
}

function Get-TierRollup {
    param($Report, $ByService, [bool]$DepthLimited = $false)
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($tier in @('front', 'back')) {
        $services = 0
        $present = 0
        $bytes = [int64]0
        $reclaim = [int64]0
        $hasRow = $false
        foreach ($svc in $Report.InventoryServices) {
            if ([string]$svc.Tier -ne $tier) {
                continue
            }
            $hasRow = $true
            $services++
            if ($svc.Exists) {
                $present++
                $bytes = Add-Int64 $bytes ([int64]$svc.Bytes)
            }
        }
        foreach ($key in @($ByService.Keys)) {
            if ([string]$key -like ($tier + '/*')) {
                $stat = $ByService[$key]
                $reclaim = Add-Int64 $reclaim ([int64]$stat.FileBytes)
            }
        }
        [void]$rows.Add([pscustomobject]@{
                Tier         = $tier
                HasRow       = $hasRow
                Services     = $services
                Present      = $present
                Bytes        = $bytes
                Reclaim      = $reclaim
                ReclaimKnown = -not $DepthLimited
            })
    }
    return $rows
}

function Get-QualityNotes {
    param($Report, $Index, $OuterTargets)
    $notes = New-Object System.Collections.Generic.List[string]
    foreach ($pair in @(
            @{ Name = '削除対象ファイル'; Items = $Report.DeleteFiles },
            @{ Name = '削除対象ディレクトリ'; Items = $Report.DeleteDirs }
        )) {
        $seen = @{}
        $dups = 0
        foreach ($path in $pair.Items) {
            $text = [string]$path
            if ($seen.ContainsKey($text)) {
                $dups++
            }
            else {
                $seen[$text] = $true
            }
        }
        if ($dups -gt 0) {
            [void]$notes.Add("$($pair.Name)のパスが $dups 件重複しています。総数は重複を含んだ値です。")
        }
    }
    $depthLimit = Get-InventoryDepthLimit $Report
    $serviceBelowLimit = $false
    if ($null -ne $depthLimit -and $depthLimit -match '^\d+$' -and [int64]$depthLimit -lt 3) {
        $serviceBelowLimit = $true
    }
    foreach ($svc in $Report.InventoryServices) {
        if (-not $svc.Exists) {
            continue
        }
        $path = [string]$svc.Path
        $label = "$($svc.Tier)/$($svc.Service)"
        if (-not $Index.ContainsKey($path)) {
            if (-not $serviceBelowLimit) {
                [void]$notes.Add("サービス $label のパスが構造一覧にありません。")
            }
            continue
        }
        $entry = $Index[$path]
        if ([int64]$entry.AggBytes -ne [int64]$svc.Bytes) {
            [void]$notes.Add("サービス $label のサイズは $($svc.Bytes) バイトですが、同じパスの構造行は $($entry.AggBytes) バイトです。")
        }
        $files = 0
        $dirs = 0
        $links = 0
        $others = 0
        foreach ($item in $Report.InventoryEntries) {
            if (-not (Test-UnixPathWithin -Child ([string]$item.Path) -Parent $path)) {
                continue
            }
            switch ([string]$item.Kind) {
                'F' { $files++ }
                'D' { $dirs++ }
                'L' { $links++ }
                default { $others++ }
            }
        }
        if ($files -ne [int]$svc.Files -or $dirs -ne [int]$svc.Dirs -or $links -ne [int]$svc.Links -or $others -ne [int]$svc.Others) {
            [void]$notes.Add("サービス $label の件数（ファイル $($svc.Files)、ディレクトリ $($svc.Dirs)、リンク $($svc.Links)、その他 $($svc.Others)）と、構造行（ファイル $files、ディレクトリ $dirs、リンク $links、その他 $others）が一致しません。")
        }
    }
    foreach ($summary in $Report.ServiceSummaries) {
        if ($summary.IsTotal) {
            continue
        }
        $count = 0
        foreach ($path in $Report.DeleteFiles) {
            if (Test-UnixPathWithin -Child ([string]$path) -Parent ([string]$summary.Path)) {
                $count++
            }
        }
        if ($count -ne [int]$summary.TotalFiles) {
            [void]$notes.Add("サービス $([string]$summary.Path) の削除対象ファイルは集計が $($summary.TotalFiles) 件、一覧が $count 件です。")
        }
    }
    foreach ($list in @($Report.DeleteFiles, $Report.DeleteDirs)) {
        foreach ($path in $list) {
            foreach ($target in $OuterTargets) {
                if (Test-UnixPathWithin -Child ([string]$path) -Parent ([string]$target)) {
                    [void]$notes.Add("削除対象 $path は、current の保護先 $target の配下です。削除条件と矛盾します。")
                    break
                }
            }
        }
    }
    return $notes
}

function Get-CleanupAnalytics {
    param($Report)
    $index = Get-InventoryIndex $Report
    $byService = @{}
    $deleteFileSet = @{}
    foreach ($path in $Report.DeleteFiles) {
        $deleteFileSet[[string]$path] = $true
    }
    $deleteDirSet = @{}
    foreach ($path in $Report.DeleteDirs) {
        $deleteDirSet[[string]$path] = $true
    }

    $reclaimFileBytes = [int64]0
    $reclaimFileKnown = 0
    $reclaimFileMissing = 0
    foreach ($path in $Report.DeleteFiles) {
        $pathText = [string]$path
        $entry = $null
        if ($index.ContainsKey($pathText)) { $entry = $index[$pathText] }
        $tier = '-'
        $service = '-'
        if ($null -ne $entry) {
            $tier = [string]$entry.Tier
            $service = [string]$entry.Service
        }
        $key = Get-AnalyticsServiceKey -Tier $tier -Service $service -Path $pathText
        if (-not $byService.ContainsKey($key)) {
            $byService[$key] = New-ServiceStat
        }
        $stat = $byService[$key]
        $stat.FileCount = [int]$stat.FileCount + 1
        if ($null -ne $entry) {
            $own = [int64]$entry.OwnBytes
            $reclaimFileBytes = Add-Int64 $reclaimFileBytes $own
            $reclaimFileKnown++
            $stat.FileBytes = Add-Int64 ([int64]$stat.FileBytes) $own
        }
        else {
            $reclaimFileMissing++
            $stat.FileMissing = [int]$stat.FileMissing + 1
        }
    }

    $reclaimDirBytes = [int64]0
    $reclaimDirMissing = 0
    foreach ($path in $Report.DeleteDirs) {
        $pathText = [string]$path
        $entry = $null
        if ($index.ContainsKey($pathText)) { $entry = $index[$pathText] }
        $tier = '-'
        $service = '-'
        if ($null -ne $entry) {
            $tier = [string]$entry.Tier
            $service = [string]$entry.Service
        }
        $key = Get-AnalyticsServiceKey -Tier $tier -Service $service -Path $pathText
        if (-not $byService.ContainsKey($key)) {
            $byService[$key] = New-ServiceStat
        }
        $stat = $byService[$key]
        $stat.DirCount = [int]$stat.DirCount + 1
        if ($null -ne $entry) {
            # 配下の集計サイズはファイルと二重になる。ディレクトリ自身だけを足す。
            $own = [int64]$entry.OwnBytes
            $reclaimDirBytes = Add-Int64 $reclaimDirBytes $own
            $stat.DirBytes = Add-Int64 ([int64]$stat.DirBytes) $own
        }
        else {
            $reclaimDirMissing++
            $stat.DirMissing = [int]$stat.DirMissing + 1
        }
    }

    $snapshot = Get-SnapshotBytes $Report
    $serviceSum = $null
    $largestService = $null
    $runningSum = [int64]0
    $anyService = $false
    foreach ($svc in $Report.InventoryServices) {
        if (-not $svc.Exists) { continue }
        $anyService = $true
        $runningSum = Add-Int64 $runningSum ([int64]$svc.Bytes)
        $replace = $false
        if ($null -eq $largestService) {
            $replace = $true
        }
        elseif ([int64]$svc.Bytes -gt [int64]$largestService.Bytes) {
            $replace = $true
        }
        elseif ([int64]$svc.Bytes -eq [int64]$largestService.Bytes -and [string]$svc.Path -lt [string]$largestService.Path) {
            $replace = $true
        }
        if ($replace) { $largestService = $svc }
    }
    if ($anyService) { $serviceSum = $runningSum }
    $serviceDiffer = $false
    if ($null -ne $snapshot -and $null -ne $serviceSum -and [int64]$serviceSum -ne [int64]$snapshot) {
        $serviceDiffer = $true
    }
    $largestServiceOut = $null
    if ($null -ne $largestService) {
        $largestServiceOut = [pscustomobject]@{
            Key   = (Get-AnalyticsServiceKey -Tier $largestService.Tier -Service $largestService.Service -Path $largestService.Path)
            Bytes = [int64]$largestService.Bytes
            Path  = [string]$largestService.Path
        }
    }

    $fileItems = New-Object System.Collections.Generic.List[object]
    $dirItems = New-Object System.Collections.Generic.List[object]
    foreach ($entry in $Report.InventoryEntries) {
        if ($entry.Kind -eq 'F') { [void]$fileItems.Add($entry) }
        elseif ($entry.Kind -eq 'D' -and [int]$entry.Depth -gt 0) { [void]$dirItems.Add($entry) }
    }
    $sortedFiles = @($fileItems | Sort-Object -Property @{ Expression = { [int64]$_.OwnBytes }; Descending = $true }, @{ Expression = { [string]$_.Path }; Descending = $false })
    $sortedDirs = @($dirItems | Sort-Object -Property @{ Expression = { [int64]$_.AggBytes }; Descending = $true }, @{ Expression = { [string]$_.Path }; Descending = $false })
    $topFiles = New-Object System.Collections.Generic.List[object]
    $takenFiles = 0
    foreach ($entry in $sortedFiles) {
        if ($null -eq $entry) { continue }
        if ($takenFiles -ge 20) { break }
        [void]$topFiles.Add([pscustomobject]@{
                Path     = [string]$entry.Path
                Bytes    = [int64]$entry.OwnBytes
                Mtime    = [string]$entry.Mtime
                IsDelete = [bool]$deleteFileSet.ContainsKey([string]$entry.Path)
            })
        $takenFiles++
    }
    $topDirs = New-Object System.Collections.Generic.List[object]
    $takenDirs = 0
    foreach ($entry in $sortedDirs) {
        if ($null -eq $entry) { continue }
        if ($takenDirs -ge 20) { break }
        [void]$topDirs.Add([pscustomobject]@{
                Path     = [string]$entry.Path
                Bytes    = [int64]$entry.AggBytes
                Depth    = [int]$entry.Depth
                IsDelete = [bool]$deleteDirSet.ContainsKey([string]$entry.Path)
            })
        $takenDirs++
    }
    $largestFile = $null
    if ($topFiles.Count -gt 0) { $largestFile = $topFiles[0] }
    $oldestFile = $null
    foreach ($entry in $Report.InventoryEntries) {
        if ($entry.Kind -ne 'F') { continue }
        $when = ConvertTo-DateOrNull ([string]$entry.Mtime)
        if ($null -eq $when) { continue }
        $candidate = [pscustomobject]@{
            Path  = [string]$entry.Path
            Mtime = [string]$entry.Mtime
            When  = $when
            Bytes = [int64]$entry.OwnBytes
        }
        if ($null -eq $oldestFile -or $candidate.When -lt $oldestFile.When -or ($candidate.When -eq $oldestFile.When -and $candidate.Path -lt $oldestFile.Path)) {
            $oldestFile = $candidate
        }
    }

    $cutoff = $null
    if ($Report.Headers.Contains('削除基準')) {
        $cutoff = ConvertTo-DateOrNull ([string]$Report.Headers['削除基準'])
    }
    $ageOrder = @('基準日以降', '1〜7日前', '8〜30日前', '31〜90日前', '91日以上前', '更新日時不明')
    $ageMap = @{}
    $ageRows = New-Object System.Collections.Generic.List[object]
    foreach ($name in $ageOrder) {
        $row = [pscustomobject]@{
            Name        = $name
            FileCount   = 0
            Bytes       = [int64]0
            DeleteCount = 0
            DeleteBytes = [int64]0
        }
        $ageMap[$name] = $row
        [void]$ageRows.Add($row)
    }
    foreach ($entry in $Report.InventoryEntries) {
        if ($entry.Kind -ne 'F' -and $entry.Kind -ne 'L') { continue }
        $bucket = '更新日時不明'
        if ($null -ne $cutoff) {
            $mtime = ConvertTo-DateOrNull ([string]$entry.Mtime)
            if ($null -ne $mtime) {
                $days = $cutoff.Date.Subtract($mtime.Date).Days
                $bucket = Get-AgeBucketName -Days $days
            }
        }
        $row = $ageMap[$bucket]
        $row.FileCount = [int]$row.FileCount + 1
        $row.Bytes = Add-Int64 ([int64]$row.Bytes) ([int64]$entry.OwnBytes)
        if ($deleteFileSet.ContainsKey([string]$entry.Path)) {
            $row.DeleteCount = [int]$row.DeleteCount + 1
            $row.DeleteBytes = Add-Int64 ([int64]$row.DeleteBytes) ([int64]$entry.OwnBytes)
        }
    }
    $heaviest = $null
    foreach ($row in $ageRows) {
        if ([int64]$row.DeleteBytes -gt 0 -and ($null -eq $heaviest -or [int64]$row.DeleteBytes -gt [int64]$heaviest.DeleteBytes)) {
            $heaviest = $row
        }
    }

    $blocked = @{}
    $failedFileBytes = [int64]0
    $failedFileKnown = 0
    $failedFileMissing = 0
    foreach ($issue in $Report.DeleteIssues) {
        $issuePath = [string]$issue.Path
        if ([string]$issue.Status -eq '失敗' -or [string]$issue.Status -eq 'スキップ') {
            $blocked[$issuePath] = $true
        }
        if ([string]$issue.Kind -eq 'F' -and [string]$issue.Status -eq '失敗') {
            if ($index.ContainsKey($issuePath)) {
                $failedFileBytes = Add-Int64 $failedFileBytes ([int64]$index[$issuePath].OwnBytes)
                $failedFileKnown++
            }
            else {
                $failedFileMissing++
            }
        }
    }

    $deletionExecuted = [bool]($Report.Deletion.Present -and $null -ne $Report.Deletion.FilesDeleted)
    $failOrSkip = 0
    foreach ($number in @($Report.Deletion.FilesFailed, $Report.Deletion.FilesSkipped, $Report.Deletion.DirsFailed, $Report.Deletion.DirsSkipped)) {
        if ($null -ne $number) { $failOrSkip += [int]$number }
    }
    $canAttribute = [bool]($deletionExecuted -and ($failOrSkip -eq 0 -or $Report.DeleteIssues.Count -gt 0))
    $freedBytes = [int64]0
    $freedComplete = $false
    if ($canAttribute) {
        $freedComplete = $true
        foreach ($path in $Report.DeleteFiles) {
            $pathText = [string]$path
            if ($blocked.ContainsKey($pathText)) { continue }
            if ($index.ContainsKey($pathText)) {
                $freedBytes = Add-Int64 $freedBytes ([int64]$index[$pathText].OwnBytes)
            }
            else {
                $freedComplete = $false
            }
        }
        foreach ($path in $Report.DeleteDirs) {
            $pathText = [string]$path
            if ($blocked.ContainsKey($pathText)) { continue }
            if ($index.ContainsKey($pathText)) {
                $freedBytes = Add-Int64 $freedBytes ([int64]$index[$pathText].OwnBytes)
            }
            else {
                $freedComplete = $false
            }
        }
    }

    $outerProtected = Get-OuterProtectedTargets -Report $Report -Index $index
    $protectedBytes = $null
    $protectedSum = [int64]0
    foreach ($target in $outerProtected.Targets) {
        if ($index.ContainsKey([string]$target)) {
            $protectedSum = Add-Int64 $protectedSum ([int64]$index[[string]$target].AggBytes)
        }
    }
    if ($outerProtected.Targets.Count -gt 0) {
        $protectedBytes = $protectedSum
    }
    $depthLimit = Get-InventoryDepthLimit $Report
    $retention = $null
    if ($null -eq $depthLimit) {
        $retention = Get-RetentionBreakdown -Report $Report -Cutoff $cutoff -DeleteFileSet $deleteFileSet -OuterTargets $outerProtected.Targets
    }
    $tierRows = Get-TierRollup -Report $Report -ByService $byService -DepthLimited ($null -ne $depthLimit)
    $qualityNotes = @(Get-QualityNotes -Report $Report -Index $index -OuterTargets $outerProtected.Targets)
    $topReclaim = $null
    foreach ($key in @($byService.Keys)) {
        $stat = $byService[$key]
        $reclaimBytes = [int64]$stat.FileBytes
        $replaceTop = $false
        if ($null -eq $topReclaim) {
            $replaceTop = $true
        }
        elseif ($reclaimBytes -gt [int64]$topReclaim.Bytes) {
            $replaceTop = $true
        }
        elseif ($reclaimBytes -eq [int64]$topReclaim.Bytes -and [string]$key -lt [string]$topReclaim.Key) {
            $replaceTop = $true
        }
        if ($replaceTop) {
            $topReclaim = [pscustomobject]@{
                Key   = [string]$key
                Bytes = $reclaimBytes
                Count = [int]$stat.FileCount
            }
        }
    }
    if ($null -ne $topReclaim -and ([int64]$topReclaim.Bytes -le 0 -or $null -ne $depthLimit)) {
        $topReclaim = $null
    }

    $basePath = ''
    if ($Report.Headers.Contains('対象ベースディレクトリ')) {
        $basePath = ([string]$Report.Headers['対象ベースディレクトリ']).Trim()
    }
    $diskBefore = Get-DiskSnapshot -Lines $Report.DiskBefore -BasePath $basePath
    $diskAfter = Get-DiskSnapshot -Lines $Report.DiskAfter -BasePath $basePath
    $dfPercent = $null
    $dfAvail = ''
    $dfMount = ''
    if ($null -ne $diskBefore.Df) {
        $dfPercent = [int]$diskBefore.Df.UsePercent
        $dfAvail = [string]$diskBefore.Df.Avail
        $dfMount = [string]$diskBefore.Df.Mount
    }

    $consistency = New-Object System.Collections.Generic.List[object]
    $reportedFiles = Get-HeaderInt $Report.Headers '削除対象ファイル総数'
    if ($null -ne $reportedFiles) {
        $fileOk = ([int64]$reportedFiles -eq [int64]$Report.DeleteFiles.Count)
        [void]$consistency.Add([pscustomobject]@{ Name = '削除対象ファイル'; Reported = $reportedFiles; Actual = [int]$Report.DeleteFiles.Count; Ok = $fileOk })
    }
    $reportedDirs = Get-HeaderInt $Report.Headers '削除対象ディレクトリ総数'
    if ($null -ne $reportedDirs) {
        $dirOk = ([int64]$reportedDirs -eq [int64]$Report.DeleteDirs.Count)
        [void]$consistency.Add([pscustomobject]@{ Name = '削除対象ディレクトリ'; Reported = $reportedDirs; Actual = [int]$Report.DeleteDirs.Count; Ok = $dirOk })
    }
    $summaryFiles = 0
    $summaryDirs = 0
    $sawSummary = $false
    foreach ($summary in $Report.ServiceSummaries) {
        if ($summary.IsTotal) { continue }
        $sawSummary = $true
        $summaryFiles += [int]$summary.TotalFiles
        $summaryDirs += [int]$summary.EmptyDirs
    }
    if ($sawSummary -and $null -ne $reportedFiles) {
        $sumOk = ([int64]$reportedFiles -eq [int64]$summaryFiles)
        [void]$consistency.Add([pscustomobject]@{ Name = 'サービス別のファイル合計'; Reported = $reportedFiles; Actual = $summaryFiles; Ok = $sumOk })
    }
    if ($sawSummary -and $null -ne $reportedDirs) {
        $sumDirOk = ([int64]$reportedDirs -eq [int64]$summaryDirs)
        [void]$consistency.Add([pscustomobject]@{ Name = 'サービス別の空ディレクトリ合計'; Reported = $reportedDirs; Actual = $summaryDirs; Ok = $sumDirOk })
    }
    if ($Report.ScanWarningDetails.Count -gt 0) {
        $reportedScan = Get-HeaderInt $Report.Headers 'スキャン警告件数'
        if ($null -ne $reportedScan) {
            $scanOk = ([int64]$reportedScan -eq [int64]$Report.ScanWarningDetails.Count)
            [void]$consistency.Add([pscustomobject]@{ Name = 'スキャン警告詳細'; Reported = $reportedScan; Actual = $Report.ScanWarningDetails.Count; Ok = $scanOk })
        }
    }
    if ($Report.DeleteIssues.Count -gt 0 -and $deletionExecuted) {
        $issueOk = ([int64]$failOrSkip -eq [int64]$Report.DeleteIssues.Count)
        [void]$consistency.Add([pscustomobject]@{ Name = '削除失敗・スキップ'; Reported = $failOrSkip; Actual = $Report.DeleteIssues.Count; Ok = $issueOk })
    }

    return [pscustomobject]@{
        ByService           = $byService
        ReclaimFileBytes    = $reclaimFileBytes
        ReclaimFileKnown    = $reclaimFileKnown
        ReclaimFileMissing  = $reclaimFileMissing
        ReclaimDirBytes     = $reclaimDirBytes
        ReclaimDirCount     = [int]$Report.DeleteDirs.Count
        ReclaimDirMissing   = $reclaimDirMissing
        SnapshotBytes       = $snapshot
        DeletionExecuted    = $deletionExecuted
        CanAttributeFreed   = $canAttribute
        FreedBytes          = $freedBytes
        FreedComplete       = $freedComplete
        FailedFileBytes     = $failedFileBytes
        FailedFileKnown     = $failedFileKnown
        FailedFileMissing   = $failedFileMissing
        LargestService      = $largestServiceOut
        ServiceSumBytes     = $serviceSum
        ServiceBytesDiffer  = $serviceDiffer
        LargestFile         = $largestFile
        OldestFile          = $oldestFile
        HeaviestAge         = $heaviest
        AgeRows             = $ageRows
        TopFiles            = $topFiles
        TopDirs             = $topDirs
        DfUsePercent        = $dfPercent
        DfAvail             = $dfAvail
        DfMount             = $dfMount
        DuBefore            = [string]$diskBefore.DuText
        DuAfter             = [string]$diskAfter.DuText
        DuAfterFailed       = [bool]$diskAfter.Failed
        ProtectedBytes         = $protectedBytes
        ProtectedNestedSkipped = [int]$outerProtected.Skipped
        Retention              = $retention
        TierRows               = $tierRows
        QualityNotes           = $qualityNotes
        TopReclaim             = $topReclaim
        Consistency            = $consistency
        Findings               = @()
    }
}

function New-CleanupFindings {
    param($Report, $Analytics)
    $lines = New-Object System.Collections.Generic.List[string]
    $depthLimit = Get-InventoryDepthLimit $Report
    if ($null -ne $depthLimit) {
        [void]$lines.Add("注意: 構造一覧は深さ $depthLimit までです。ディレクトリサイズは配下のファイルとシンボリックリンクの見かけサイズの合計ですが、件数、削除見込のサイズ、ファイルの上位と経過日数は、深さ $depthLimit までの行だけが対象です。保持と削除の内訳は出していません。")
    }
    $mode = ''
    if ($Report.Headers.Contains('実行モード')) {
        $mode = [string]$Report.Headers['実行モード']
    }
    $status = ''
    if ($Report.Deletion.Present) {
        $status = [string]$Report.Deletion.Status
    }
    if ($status -match 'キャンセル') {
        [void]$lines.Add('削除はキャンセルされ、ファイルは消していません。')
    }
    elseif ($mode -match 'レポート出力のみ' -or $status -match 'レポート出力のみ') {
        [void]$lines.Add('このレポートは一覧の出力だけです。削除は実行していません。')
    }
    elseif ($status -match '削除対象なし') {
        [void]$lines.Add('削除対象はなく、削除は実行していません。')
    }
    elseif ($Analytics.DeletionExecuted) {
        [void]$lines.Add('削除は実行されています。')
    }
    elseif ($mode -match '確認後に削除') {
        [void]$lines.Add('確認のあと削除するモードです。この一覧は削除前のものです。')
    }
    elseif ($Report.DeleteFiles.Count -eq 0 -and $Report.DeleteDirs.Count -eq 0) {
        [void]$lines.Add('削除対象はありません。')
    }
    else {
        [void]$lines.Add('実行モードの記載がありません。')
    }

    if ($null -eq $Analytics.SnapshotBytes) {
        [void]$lines.Add('ベース全体のサイズは記録されていません。')
    }
    else {
        [void]$lines.Add("ベース全体のサイズは $(Format-ByteSizeJa $Analytics.SnapshotBytes)です。")
    }

    if ($Report.DeleteFiles.Count -eq 0 -and [int]$Analytics.ReclaimFileMissing -eq 0) {
        [void]$lines.Add('削除見込のファイルはありません。')
    }
    elseif ([int]$Analytics.ReclaimFileMissing -gt 0) {
        [void]$lines.Add("削除見込のファイルは $($Report.DeleteFiles.Count) 件です。サイズが分かるものは $(Format-ByteSizeJa $Analytics.ReclaimFileBytes)、サイズが不明なものは $($Analytics.ReclaimFileMissing) 件です。割合は出していません。")
    }
    else {
        $sentence = "削除見込のファイルは $($Report.DeleteFiles.Count) 件、$(Format-ByteSizeJa $Analytics.ReclaimFileBytes)です。"
        if ($null -ne $Analytics.SnapshotBytes -and [int64]$Analytics.SnapshotBytes -gt 0) {
            $sentence += "ベース全体の $(Format-PercentText $Analytics.ReclaimFileBytes $Analytics.SnapshotBytes) です。"
        }
        [void]$lines.Add($sentence)
    }

    if ([int]$Analytics.ReclaimDirCount -eq 0) {
        [void]$lines.Add('削除対象のディレクトリはありません。')
    }
    else {
        $knownDirs = [int]$Analytics.ReclaimDirCount - [int]$Analytics.ReclaimDirMissing
        [void]$lines.Add("削除対象のディレクトリは $($Analytics.ReclaimDirCount) 件です。見込にはディレクトリ自身のサイズだけを使い、配下の集計サイズは足しません。サイズが分かるものは $knownDirs 件、サイズが不明なものは $($Analytics.ReclaimDirMissing) 件です。")
    }

    if ($null -ne $Report.Deletion.FilesDeleted) {
        $skipped = 0
        $failed = 0
        if ($null -ne $Report.Deletion.FilesSkipped) { $skipped = [int]$Report.Deletion.FilesSkipped }
        if ($null -ne $Report.Deletion.FilesFailed) { $failed = [int]$Report.Deletion.FilesFailed }
        [void]$lines.Add("ファイルの結果は、削除 $([int]$Report.Deletion.FilesDeleted) 件、スキップ $skipped 件、失敗 $failed 件です。")
    }
    if ($null -ne $Report.Deletion.DirsDeleted) {
        $skippedDirs = 0
        $failedDirs = 0
        if ($null -ne $Report.Deletion.DirsSkipped) { $skippedDirs = [int]$Report.Deletion.DirsSkipped }
        if ($null -ne $Report.Deletion.DirsFailed) { $failedDirs = [int]$Report.Deletion.DirsFailed }
        [void]$lines.Add("ディレクトリの結果は、削除 $([int]$Report.Deletion.DirsDeleted) 件、スキップ $skippedDirs 件、失敗 $failedDirs 件です。")
    }
    if ([int]$Analytics.FailedFileKnown -gt 0) {
        [void]$lines.Add("失敗したファイルのうち、サイズが分かるものは $(Format-ByteSizeJa $Analytics.FailedFileBytes)です。")
    }
    if ($Analytics.CanAttributeFreed) {
        $knownText = Format-ByteSizeJa $Analytics.FreedBytes
        if ($Analytics.FreedComplete) {
            [void]$lines.Add("削除に成功し、サイズも分かる対象は ${knownText}です。")
        }
        else {
            [void]$lines.Add("成功してサイズも分かる対象は ${knownText}です。サイズ不明の成功分があるため、空いた合計は確定できません。")
        }
    }
    elseif ($Analytics.DeletionExecuted) {
        [void]$lines.Add('失敗またはスキップのパス一覧が無いため、実際に空いた容量は切り分けできません。')
    }

    if ($null -ne $Analytics.LargestService) {
        [void]$lines.Add("一番大きいサービスは $($Analytics.LargestService.Key) で、$(Format-ByteSizeJa $Analytics.LargestService.Bytes)です。")
    }
    if ($null -ne $Analytics.SnapshotBytes -and $null -ne $Analytics.ServiceSumBytes) {
        if ($Analytics.ServiceBytesDiffer) {
            [void]$lines.Add("サービス別の合計は $(Format-ByteSizeJa $Analytics.ServiceSumBytes)で、ベース全体は $(Format-ByteSizeJa $Analytics.SnapshotBytes)です。サービス以外のパスがベースに含まれていると、この差が出ます。")
        }
        else {
            [void]$lines.Add("サービス別の合計は $(Format-ByteSizeJa $Analytics.ServiceSumBytes)で、ベース全体と同じです。")
        }
    }
    if ($null -ne $Analytics.LargestFile) {
        $leaf = Get-UnixLeaf ([string]$Analytics.LargestFile.Path)
        $fileSentence = "一番大きいファイルは $leaf で、$(Format-ByteSizeJa $Analytics.LargestFile.Bytes)です。"
        if ($null -ne $Analytics.SnapshotBytes -and [int64]$Analytics.SnapshotBytes -gt 0) {
            $fileSentence += "ベース全体の $(Format-PercentText $Analytics.LargestFile.Bytes $Analytics.SnapshotBytes) です。"
        }
        [void]$lines.Add($fileSentence)
    }
    if ($null -ne $Analytics.OldestFile) {
        $leaf = Get-UnixLeaf ([string]$Analytics.OldestFile.Path)
        [void]$lines.Add("更新日時が一番古いファイルは $leaf で、$($Analytics.OldestFile.Mtime) です。")
    }
    if ($null -ne $Analytics.HeaviestAge) {
        [void]$lines.Add("削除見込が最も多い経過は $($Analytics.HeaviestAge.Name) で、$(Format-ByteSizeJa $Analytics.HeaviestAge.DeleteBytes)です。")
    }
    if ($Report.CurrentLinks.Count -gt 0) {
        $warnLinks = 0
        foreach ($link in $Report.CurrentLinks) {
            if ($link.Warning) { $warnLinks++ }
        }
        [void]$lines.Add("current リンクは $($Report.CurrentLinks.Count) 件です。そのうち注意が必要なものは $warnLinks 件です。")
    }
    if ($null -ne $Analytics.ProtectedBytes) {
        $protectedSentence = "警告のない current リンク先で、サイズが分かるものは $(Format-ByteSizeJa $Analytics.ProtectedBytes)です。入れ子のリンク先は、外側のディレクトリサイズだけを足しています。"
        if ([int]$Analytics.ProtectedNestedSkipped -gt 0) {
            $protectedSentence += "内側として除外したリンク先は $($Analytics.ProtectedNestedSkipped) 件です。"
        }
        [void]$lines.Add($protectedSentence)
    }
    if ($null -ne $Analytics.DfUsePercent) {
        $diskSentence = "削除前の使用率は $($Analytics.DfUsePercent)% で、空きは $($Analytics.DfAvail) です。"
        if (-not [string]::IsNullOrEmpty([string]$Analytics.DfMount)) {
            $diskSentence += "マウントは $($Analytics.DfMount) です。"
        }
        $diskSentence += "この使用率はログディレクトリ単体ではなく、このマウントのファイルシステム全体の値です。"
        [void]$lines.Add($diskSentence)
    }
    if (-not [string]::IsNullOrEmpty([string]$Analytics.DuBefore)) {
        [void]$lines.Add("削除前の使用量は $($Analytics.DuBefore)です。")
    }
    if ($Analytics.DuAfterFailed) {
        [void]$lines.Add('削除後の使用量は取得できていません。')
    }
    elseif (-not [string]::IsNullOrEmpty([string]$Analytics.DuAfter)) {
        [void]$lines.Add("削除後の使用量は $($Analytics.DuAfter)です。")
    }
    elseif ($Analytics.DeletionExecuted) {
        [void]$lines.Add('削除後の使用量は記録されていません。')
    }

    $retention = $Analytics.Retention
    if ($null -ne $retention) {
        [void]$lines.Add("削除対象のファイルとシンボリックリンクは $($retention.CandidateCount) 件、$(Format-ByteSizeJa $retention.CandidateBytes)です。基準日以降のため残すものは $($retention.FreshCount) 件、$(Format-ByteSizeJa $retention.FreshBytes)です。")
        if ([int]$retention.ProtectedOldCount -gt 0) {
            $keep = "current の保護で残る、基準日より前のファイルとリンクは $($retention.ProtectedOldCount) 件、$(Format-ByteSizeJa $retention.ProtectedOldBytes)です。削除見込には含まれません。"
            if ([int64]$retention.ProtectedOldBytes -gt [int64]$Analytics.ReclaimFileBytes) {
                $keep += "保護で残る古いデータの方が削除見込より大きいので、残している世代が想定どおりか確認してください。"
            }
            [void]$lines.Add($keep)
        }
        else {
            [void]$lines.Add('current の保護で残っている、基準日より前のファイルとリンクは 0 件です。')
        }
        if ([int]$retention.UnexplainedCount -gt 0) {
            [void]$lines.Add("サービス配下で、基準日より前なのに削除対象でも current の保護先でもないものが $($retention.UnexplainedCount) 件、$(Format-ByteSizeJa $retention.UnexplainedBytes)です。スクリプト本体、出力ファイル、多段リンクの途中は、理由がこの一覧に出ないまま残ります。それ以外があればスキャン結果を確認してください。")
        }
        if ([int]$retention.OutsideCount -gt 0) {
            [void]$lines.Add("8つの ECS サービスの外にあるファイルとリンクは $($retention.OutsideCount) 件、$(Format-ByteSizeJa $retention.OutsideBytes)です。削除対象にはなりません。")
        }
    }
    if ($null -ne $Analytics.TierRows) {
        foreach ($tierRow in $Analytics.TierRows) {
            if (-not $tierRow.HasRow) {
                [void]$lines.Add("$($tierRow.Tier) のサービス行はありません。比較できるのは、行がある側だけです。")
                continue
            }
            if (-not $tierRow.ReclaimKnown) {
                [void]$lines.Add("$($tierRow.Tier) はサービス $($tierRow.Services) 件のうち $($tierRow.Present) 件が存在し、ディレクトリサイズの合計は $(Format-ByteSizeJa $tierRow.Bytes)です。構造一覧が深さ制限されているため、削除見込との割合は出していません。")
                continue
            }
            $tierSentence = "$($tierRow.Tier) はサービス $($tierRow.Services) 件のうち $($tierRow.Present) 件が存在し、ディレクトリサイズの合計は $(Format-ByteSizeJa $tierRow.Bytes)、削除見込は $(Format-ByteSizeJa $tierRow.Reclaim)です。"
            if ([int64]$tierRow.Bytes -gt 0) {
                $tierSentence += "削除見込は、その合計の $(Format-PercentText $tierRow.Reclaim $tierRow.Bytes) です。"
            }
            [void]$lines.Add($tierSentence)
        }
    }
    if ($null -ne $Analytics.TopReclaim -and [int64]$Analytics.ReclaimFileBytes -gt 0) {
        $share = Format-PercentText $Analytics.TopReclaim.Bytes $Analytics.ReclaimFileBytes
        [void]$lines.Add("削除見込のうち最も大きいサービスは $($Analytics.TopReclaim.Key) で、$(Format-ByteSizeJa $Analytics.TopReclaim.Bytes)、見込全体の $share です。")
    }
    if ($Report.ProtectionNotes.Count -gt 0) {
        [void]$lines.Add("current が mid の外を守っている記録が $($Report.ProtectionNotes.Count) 件あります。そのリンク先の古いファイルは削除対象に入りません。スキャンエラーではありません。")
    }
    $qualityCount = 0
    if ($null -ne $Analytics.QualityNotes) {
        $qualityCount = [int]$Analytics.QualityNotes.Count
    }
    if ($qualityCount -gt 0) {
        [void]$lines.Add("サービス行と構造行の不一致、または削除一覧の矛盾が $qualityCount 件あります。分析シートの「データ品質」に差分を書いてあります。")
    }
    else {
        [void]$lines.Add('サービス行と構造行の件数およびサイズに不一致はありません。')
    }
    [void]$lines.Add('サイズはファイルとシンボリックリンクの見かけバイト数です。リンク先は辿っていません。ディレクトリ自身のメタデータサイズはディレクトリサイズの合計に含めていません。削除見込には、削除対象のファイルとリンク自身のサイズだけを入れ、ディレクトリ配下の集計は入れていません。')
    [void]$lines.Add('これは抽出した標本ではなく、レポートに含まれる範囲の全件です。信頼区間は付けていません。')
    [void]$lines.Add('df の使用率と du の使用量は、集計の単位が違うため同じ量としては比較できません。')

    $mismatch = 0
    foreach ($row in $Analytics.Consistency) {
        if (-not $row.Ok) { $mismatch++ }
    }
    if ($mismatch -gt 0) {
        [void]$lines.Add("件数の不一致が $mismatch 件あります。概要の注意に内容を書いてあります。")
    }
    else {
        [void]$lines.Add('件数の不一致はありません。')
    }
    [void]$lines.Add("注意・警告は $(@($Report.Warnings).Count) 件です。")
    foreach ($line in $lines) {
        Write-Output $line
    }
}

function Write-OverviewSheet {
    param(
        $Excel,
        $Sheet,
        $Report,
        $Options = $null
    )
    $skipAnalytics = ($null -ne $Options -and [bool]$Options.SkipAnalytics)
    $skipPageSetup = ($null -ne $Options -and [bool]$Options.SkipPageSetup)
    $Sheet.Cells.Font.Name = $script:FontName
    $Sheet.Cells.Font.Size = 10
    $Sheet.Cells.Font.Color = $script:ColorText

    $title = $Sheet.Range('A1:H1')
    $title.Merge() | Out-Null
    $title.Value2 = 'ログクリーンアップ レポート'
    $title.Interior.Color = $script:ColorAccent
    Set-RangeFont -Range $title -Size 18 -Color $script:ColorWhite -Bold $true
    $title.VerticalAlignment = -4108
    $title.HorizontalAlignment = -4131
    $title.IndentLevel = 1
    $Sheet.Rows.Item(1).RowHeight = 36

    $subtitle = $Sheet.Range('A2:H2')
    $subtitle.Merge() | Out-Null
    $subtitle.Value2 = '削除前のスナップショットです。件数の整合、データ品質、保持と削除の内訳、front と back の比較、経過日数、削除見込を含みます。'
    $subtitle.Interior.Color = $script:ColorBand
    Set-RangeFont -Range $subtitle -Size 10 -Color $script:ColorText -Bold $false
    $subtitle.VerticalAlignment = -4108
    $subtitle.IndentLevel = 1
    $Sheet.Rows.Item(2).RowHeight = 22

    $section = $Sheet.Range('A4:H4')
    $section.Merge() | Out-Null
    $section.Value2 = '実行情報'
    Set-RangeFont -Range $section -Size 12 -Color $script:ColorAccent -Bold $true
    $section.Borders.Item(9).Color = $script:ColorAccent
    $section.Borders.Item(9).Weight = 3

    $labels = @(
        '実行日時',
        '対象ベースディレクトリ',
        '削除基準',
        '除外ルール',
        '削除対象ファイル総数',
        '削除対象ディレクトリ総数',
        'スキャン警告件数'
    )
    for ($index = 0; $index -lt $labels.Count; $index++) {
        $row = 5 + $index
        $labelCell = $Sheet.Cells.Item($row, 1)
        $labelCell.Value2 = $labels[$index]
        $labelCell.Interior.Color = $script:ColorLabel
        Set-RangeFont -Range $labelCell -Size 10 -Color $script:ColorText -Bold $true
        $valueRange = $Sheet.Range($Sheet.Cells.Item($row, 2), $Sheet.Cells.Item($row, 5))
        $valueRange.Merge() | Out-Null
        $raw = ''
        if ($Report.Headers.Contains($labels[$index])) {
            $raw = [string]$Report.Headers[$labels[$index]]
        }
        if ([string]::IsNullOrWhiteSpace($raw)) {
            $raw = '（なし）'
        }
        $valueRange.Value2 = ConvertTo-ExcelText $raw
        Set-RangeFont -Range $valueRange -Size 10 -Color $script:ColorText -Bold $false
        $valueRange.WrapText = $true
        $valueRange.VerticalAlignment = -4108
        $block = $Sheet.Range($Sheet.Cells.Item($row, 1), $Sheet.Cells.Item($row, 5))
        Set-ThinBorder -Range $block -Color $script:ColorLine
        if ($labels[$index] -eq '除外ルール') {
            $Sheet.Rows.Item($row).RowHeight = 36
        }
        else {
            $Sheet.Rows.Item($row).RowHeight = 20
        }
        if ($labels[$index] -eq 'スキャン警告件数') {
            $count = Get-HeaderInt $Report.Headers 'スキャン警告件数'
            if ($null -ne $count -and $count -gt 0) {
                Set-RangeFont -Range $valueRange -Size 10 -Color $script:ColorWarn -Bold $true
            }
        }
    }

    $modeLabel = $Sheet.Cells.Item(12, 1)
    $modeLabel.Value2 = '実行モード'
    $modeLabel.Interior.Color = $script:ColorLabel
    Set-RangeFont -Range $modeLabel -Size 10 -Color $script:ColorText -Bold $true
    $modeRange = $Sheet.Range('B12:E12')
    $modeRange.Merge() | Out-Null
    $modeText = '（記載なし）'
    if ($Report.Headers.Contains('実行モード')) {
        $rawMode = [string]$Report.Headers['実行モード']
        if (-not [string]::IsNullOrWhiteSpace($rawMode)) {
            $modeText = $rawMode
        }
    }
    $modeRange.Value2 = ConvertTo-ExcelText $modeText
    Set-RangeFont -Range $modeRange -Size 10 -Color $script:ColorText -Bold $false
    $modeRange.VerticalAlignment = -4108
    Set-ThinBorder -Range $Sheet.Range('A12:E12') -Color $script:ColorLine
    $Sheet.Rows.Item(12).RowHeight = 20

    $kpiTitle = $Sheet.Range('A13:F13')
    $kpiTitle.Merge() | Out-Null
    $kpiTitle.Value2 = '集計'
    Set-RangeFont -Range $kpiTitle -Size 12 -Color $script:ColorAccent -Bold $true
    $kpiTitle.Borders.Item(9).Color = $script:ColorAccent
    $kpiTitle.Borders.Item(9).Weight = 3

    $kpiHeaders = @('削除対象ファイル', '削除対象ディレクトリ', 'ベース全体のサイズ(バイト)', '注意・警告', '削除見込サイズ(バイト)', '削除見込の割合')
    for ($column = 0; $column -lt $kpiHeaders.Count; $column++) {
        $cell = $Sheet.Cells.Item(14, 1 + $column)
        $cell.Value2 = $kpiHeaders[$column]
        $cell.Interior.Color = $script:ColorAccent
        Set-RangeFont -Range $cell -Size 10 -Color $script:ColorWhite -Bold $true
        $cell.HorizontalAlignment = -4108
        $cell.VerticalAlignment = -4108
        $cell.WrapText = $true
    }
    $Sheet.Rows.Item(14).RowHeight = 36

    $fileCount = Get-HeaderInt $Report.Headers '削除対象ファイル総数'
    if ($null -eq $fileCount) {
        $fileCount = $Report.DeleteFiles.Count
    }
    $dirCount = Get-HeaderInt $Report.Headers '削除対象ディレクトリ総数'
    if ($null -eq $dirCount) {
        $dirCount = $Report.DeleteDirs.Count
    }
    $snapshotBytes = Get-SnapshotBytes $Report
    $warningCount = @($Report.Warnings).Count

    $Sheet.Cells.Item(15, 1).Value2 = [double]$fileCount
    $Sheet.Cells.Item(15, 2).Value2 = [double]$dirCount
    if ($null -eq $snapshotBytes) {
        $Sheet.Cells.Item(15, 3).Value2 = '（サイズ情報なし）'
        Set-RangeFont -Range $Sheet.Cells.Item(15, 3) -Size 14 -Color $script:ColorWarn -Bold $true
    }
    else {
        $Sheet.Cells.Item(15, 3).Value2 = [double]$snapshotBytes
        $Sheet.Cells.Item(15, 3).NumberFormat = '#,##0'
        Set-RangeFont -Range $Sheet.Cells.Item(15, 3) -Size 16 -Color $script:ColorText -Bold $true
    }
    $Sheet.Cells.Item(15, 4).Value2 = [double]$warningCount
    Set-RangeFont -Range $Sheet.Cells.Item(15, 1) -Size 16 -Color $script:ColorText -Bold $true
    Set-RangeFont -Range $Sheet.Cells.Item(15, 2) -Size 16 -Color $script:ColorText -Bold $true
    if ($warningCount -gt 0) {
        Set-RangeFont -Range $Sheet.Cells.Item(15, 4) -Size 16 -Color $script:ColorWarn -Bold $true
    }
    else {
        Set-RangeFont -Range $Sheet.Cells.Item(15, 4) -Size 16 -Color $script:ColorText -Bold $true
    }
    $reclaimBytes = $null
    $reclaimMissing = 0
    $reclaimPercent = ''
    if ($null -ne $Report.Analytics) {
        $reclaimBytes = [int64]$Report.Analytics.ReclaimFileBytes
        $reclaimMissing = [int]$Report.Analytics.ReclaimFileMissing
        if ($reclaimMissing -eq 0 -and $null -ne $snapshotBytes -and [int64]$snapshotBytes -gt 0) {
            $reclaimPercent = Format-PercentText $reclaimBytes $snapshotBytes
        }
    }
    if ($null -eq $reclaimBytes) {
        if ($skipAnalytics) {
            $Sheet.Cells.Item(15, 5).Value2 = '（分析スキップ）'
            Set-RangeFont -Range $Sheet.Cells.Item(15, 5) -Size 12 -Color $script:ColorText -Bold $false
        }
        else {
            $Sheet.Cells.Item(15, 5).Value2 = '（サイズ情報なし）'
            Set-RangeFont -Range $Sheet.Cells.Item(15, 5) -Size 14 -Color $script:ColorWarn -Bold $true
        }
    }
    else {
        $Sheet.Cells.Item(15, 5).Value2 = [double]$reclaimBytes
        $Sheet.Cells.Item(15, 5).NumberFormat = '#,##0'
        Set-RangeFont -Range $Sheet.Cells.Item(15, 5) -Size 16 -Color $script:ColorText -Bold $true
    }
    $Sheet.Cells.Item(15, 6).NumberFormat = '@'
    if ($reclaimMissing -gt 0) {
        $Sheet.Cells.Item(15, 6).Value2 = 'サイズ不明あり'
        Set-RangeFont -Range $Sheet.Cells.Item(15, 6) -Size 12 -Color $script:ColorWarn -Bold $true
    }
    else {
        $Sheet.Cells.Item(15, 6).Value2 = $reclaimPercent
        Set-RangeFont -Range $Sheet.Cells.Item(15, 6) -Size 16 -Color $script:ColorText -Bold $true
    }
    foreach ($column in 1, 2, 4) {
        $Sheet.Cells.Item(15, $column).NumberFormat = '#,##0'
    }
    $kpiValues = $Sheet.Range('A15:F15')
    $kpiValues.HorizontalAlignment = -4108
    $kpiValues.VerticalAlignment = -4108
    $kpiValues.Interior.Color = $script:ColorAlt
    Set-ThinBorder -Range $Sheet.Range('A14:F15') -Color $script:ColorLine
    $Sheet.Rows.Item(15).RowHeight = 28

    $percentCaption = ''
    if ($reclaimMissing -gt 0) {
        $percentCaption = 'サイズ不明'
    }
    elseif (-not [string]::IsNullOrEmpty($reclaimPercent)) {
        $percentCaption = 'ベース全体との比'
    }
    $units = @('件', '件', (Format-ByteSize $snapshotBytes), '件', (Format-ByteSize $reclaimBytes), $percentCaption)
    for ($column = 0; $column -lt $units.Count; $column++) {
        $unitCell = $Sheet.Cells.Item(16, 1 + $column)
        $unitCell.Value2 = $units[$column]
        Set-RangeFont -Range $unitCell -Size 9 -Color $script:ColorText -Bold $false
        $unitCell.HorizontalAlignment = -4108
    }

    $warnTitle = $Sheet.Range('A18:H18')
    $warnTitle.Merge() | Out-Null
    $warnTitle.Value2 = '注意・警告'
    Set-RangeFont -Range $warnTitle -Size 12 -Color $script:ColorAccent -Bold $true
    $warnTitle.Borders.Item(9).Color = $script:ColorAccent
    $warnTitle.Borders.Item(9).Weight = 3

    $warningItems = @($Report.Warnings)
    if ($warningItems.Count -eq 0) {
        $none = $Sheet.Range('A19:H19')
        $none.Merge() | Out-Null
        $none.Value2 = '（なし）'
        Set-RangeFont -Range $none -Size 10 -Color $script:ColorText -Bold $false
        $legendRow = 21
    }
    else {
        for ($index = 0; $index -lt $warningItems.Count; $index++) {
            $row = 19 + $index
            $range = $Sheet.Range($Sheet.Cells.Item($row, 1), $Sheet.Cells.Item($row, 8))
            $range.Merge() | Out-Null
            $range.Value2 = ConvertTo-ExcelText $warningItems[$index]
            Set-RangeFont -Range $range -Size 10 -Color $script:ColorWarn -Bold $true
            $range.WrapText = $true
            $range.VerticalAlignment = -4108
            $Sheet.Rows.Item($row).RowHeight = 20
        }
        $legendRow = 20 + $warningItems.Count
    }

    $legend = $Sheet.Range($Sheet.Cells.Item($legendRow, 1), $Sheet.Cells.Item($legendRow, 8))
    $legend.Merge() | Out-Null
    $legend.Value2 = '書式: 本文は Meiryo UI / #333333。見出しはミッドナイトネイビー #1A2B4C。警告・注意はバーガンディ #800020。地色は白とグレーのモノトーンです。'
    Set-RangeFont -Range $legend -Size 9 -Color $script:ColorText -Bold $false
    $legend.WrapText = $true
    $Sheet.Rows.Item($legendRow).RowHeight = 32

    $findingStart = $legendRow + 2
    $findingTitle = $Sheet.Range($Sheet.Cells.Item($findingStart, 1), $Sheet.Cells.Item($findingStart, 8))
    $findingTitle.Merge() | Out-Null
    $findingTitle.Value2 = '所見'
    Set-RangeFont -Range $findingTitle -Size 12 -Color $script:ColorAccent -Bold $true
    $findingTitle.Borders.Item(9).Color = $script:ColorAccent
    $findingTitle.Borders.Item(9).Weight = 3
    $Sheet.Rows.Item($findingStart).RowHeight = 22
    $findings = $null
    if ($null -ne $Report.Analytics) {
        $findings = $Report.Analytics.Findings
    }
    $lastFindingRow = $findingStart + 1
    if ($null -eq $findings -or $findings.Count -eq 0) {
        $noneFinding = $Sheet.Range($Sheet.Cells.Item($findingStart + 1, 1), $Sheet.Cells.Item($findingStart + 1, 8))
        $noneFinding.Merge() | Out-Null
        if ($skipAnalytics) {
            $noneFinding.Value2 = '詳細分析の集計をスキップしたため、所見は出力していません。'
        }
        else {
            $noneFinding.Value2 = '（なし）'
        }
        Set-RangeFont -Range $noneFinding -Size 10 -Color $script:ColorText -Bold $false -Italic $true
    }
    else {
        for ($index = 0; $index -lt $findings.Count; $index++) {
            $row = $findingStart + 1 + $index
            $range = $Sheet.Range($Sheet.Cells.Item($row, 1), $Sheet.Cells.Item($row, 8))
            $range.Merge() | Out-Null
            $range.Value2 = ConvertTo-ExcelText $findings[$index]
            Set-RangeFont -Range $range -Size 10 -Color $script:ColorText -Bold $false
            $range.WrapText = $true
            $range.VerticalAlignment = -4108
            $Sheet.Rows.Item($row).RowHeight = 36
            $lastFindingRow = $row
        }
    }

    if (Test-HasCustomExportOptions -Options $Options) {
        $optionLines = @(Get-ExportOptionsSummaryLines -Options $Options)
        if ($optionLines.Count -gt 0) {
            $optStart = $lastFindingRow + 2
            $optTitle = $Sheet.Range($Sheet.Cells.Item($optStart, 1), $Sheet.Cells.Item($optStart, 8))
            $optTitle.Merge() | Out-Null
            $optTitle.Value2 = 'Excel出力条件'
            Set-RangeFont -Range $optTitle -Size 12 -Color $script:ColorAccent -Bold $true
            $optTitle.Borders.Item(9).Color = $script:ColorAccent
            $optTitle.Borders.Item(9).Weight = 3
            $Sheet.Rows.Item($optStart).RowHeight = 22
            for ($index = 0; $index -lt $optionLines.Count; $index++) {
                $row = $optStart + 1 + $index
                $range = $Sheet.Range($Sheet.Cells.Item($row, 1), $Sheet.Cells.Item($row, 8))
                $range.Merge() | Out-Null
                $range.Value2 = ConvertTo-ExcelText $optionLines[$index]
                Set-RangeFont -Range $range -Size 10 -Color $script:ColorText -Bold $false
                $range.WrapText = $true
                $range.VerticalAlignment = -4108
                $Sheet.Rows.Item($row).RowHeight = 24
            }
        }
    }

    Set-PreferredWidths -Sheet $Sheet -ColumnCount 8 -Preferred @{
        1 = 28; 2 = 24; 3 = 28; 4 = 18; 5 = 24; 6 = 18; 7 = 14; 8 = 18
    }
    Set-SheetChrome -Excel $Excel -Sheet $Sheet -HeaderTitle '概要' -HeaderRows 2 -TabColor $script:ColorAccent -SkipPageSetup $skipPageSetup
}

function Write-ServiceSheet {
    param(
        $Excel,
        $Sheet,
        $Report,
        $Options = $null,
        $ProgressState = $null,
        [scriptblock]$ProgressCallback = $null
    )
    $skipAnalytics = ($null -ne $Options -and [bool]$Options.SkipAnalytics)
    $skipPageSetup = ($null -ne $Options -and [bool]$Options.SkipPageSetup)
    $skipCondFmt = ($null -ne $Options -and [bool]$Options.SkipConditionalFormatting)
    $headers = @(
        'Tier', 'ECSサービス', '対象パス', '状態',
        '削除前ディレクトリサイズ(バイト)', '表示サイズ',
        'ファイル数', 'ディレクトリ数', 'シンボリックリンク数', 'その他',
        '削除対象ファイル合計', 'mid以外', 'mid配下', '空ディレクトリ',
        '削除見込サイズ(バイト)', '表示', '割合'
    )
    $rows = New-Object System.Collections.Generic.List[object]
    $flags = New-Object System.Collections.Generic.List[bool]
    $merged = Get-MergedServiceRows $Report
    # 0=バイト, 1..8=ファイル数から空ディレクトリまで, 9=削除見込ファイル
    $totals = @(0L, 0L, 0L, 0L, 0L, 0L, 0L, 0L, 0L, 0L)
    $hasSize = $false
    $hasSummary = $false
    foreach ($item in $merged) {
        $tier = '-'
        $service = '-'
        $path = ''
        $status = '存在'
        $bytes = $null
        $files = $null
        $dirs = $null
        $links = $null
        $others = $null
        if ($null -ne $item.Inventory) {
            $tier = [string]$item.Inventory.Tier
            $service = [string]$item.Inventory.Service
            $path = [string]$item.Inventory.Path
            $bytes = [int64]$item.Inventory.Bytes
            $files = [int]$item.Inventory.Files
            $dirs = [int]$item.Inventory.Dirs
            $links = [int]$item.Inventory.Links
            $others = [int]$item.Inventory.Others
            if (-not $item.Inventory.Exists) {
                $status = 'ディレクトリなし'
            }
            $hasSize = $true
        }
        elseif ($null -ne $item.Summary) {
            $path = [string]$item.Summary.Path
            $parsed = Get-TierServiceFromPath $path
            $tier = $parsed.Tier
            $service = $parsed.Service
            if ($item.Summary.Note -match 'ディレクトリなし') {
                $status = 'ディレクトリなし'
            }
        }
        $deleteTotal = $null
        $nonMid = $null
        $mid = $null
        $emptyDirs = $null
        if ($null -ne $item.Summary) {
            $hasSummary = $true
            $deleteTotal = [int]$item.Summary.TotalFiles
            $nonMid = [int]$item.Summary.NonMidFiles
            $mid = [int]$item.Summary.MidFiles
            $emptyDirs = [int]$item.Summary.EmptyDirs
        }
        $displayService = $service
        if ($displayService -eq '-') {
            $displayService = '対象外'
        }
        $sizeText = ''
        $sizeCell = ''
        if ($null -ne $bytes) {
            $sizeCell = [double]$bytes
            $sizeText = Format-ByteSize $bytes
            $totals[0] += [int64]$bytes
        }
        $countValues = @($files, $dirs, $links, $others, $deleteTotal, $nonMid, $mid, $emptyDirs)
        $cells = @(
            (ConvertTo-ExcelText $tier),
            (ConvertTo-ExcelText $displayService),
            (ConvertTo-ExcelText $path),
            (ConvertTo-ExcelText $status),
            $sizeCell,
            (ConvertTo-ExcelText $sizeText)
        )
        for ($index = 0; $index -lt $countValues.Count; $index++) {
            if ($null -eq $countValues[$index]) {
                $cells += ''
            }
            else {
                $cells += [double]$countValues[$index]
                $totals[$index + 1] = Add-Int64 ([int64]$totals[$index + 1]) ([int64]$countValues[$index])
            }
        }
        if ($skipAnalytics) {
            $cells += ''
            $cells += ''
            $cells += ''
        }
        else {
            $reclaim = [int64]0
            $fileMissing = 0
            $serviceKey = Get-AnalyticsServiceKey -Tier $tier -Service $service -Path $path
            if ($null -ne $Report.Analytics -and $Report.Analytics.ByService.ContainsKey($serviceKey)) {
                $stat = $Report.Analytics.ByService[$serviceKey]
                $reclaim = [int64]$stat.FileBytes
                $fileMissing = [int]$stat.FileMissing
            }
            $totals[9] = Add-Int64 ([int64]$totals[9]) $reclaim
            $cells += [double]$reclaim
            $cells += (ConvertTo-ExcelText (Format-ByteSize $reclaim))
            $pctText = ''
            if ($null -ne $bytes) {
                $pctText = Get-ReclaimPercentText -ReclaimBytes $reclaim -TotalBytes $bytes -MissingCount $fileMissing
            }
            $cells += (ConvertTo-ExcelText $pctText)
        }
        [void]$rows.Add($cells)
        [void]$flags.Add((Test-CautionText $status))
    }
    $last = Write-DataTable -Excel $Excel -Sheet $Sheet -Headers $headers -Rows $rows `
        -NumericColumns @(5, 7, 8, 9, 10, 11, 12, 13, 14, 15) -CautionColumn 4 -CautionFlags $flags.ToArray() `
        -KindColumn 0 -EmptyText 'ECSサービスの情報はありません。' `
        -Widths @{ 1 = 12; 2 = 16; 3 = 72; 4 = 18; 5 = 24; 6 = 16; 7 = 12; 8 = 16; 9 = 20; 10 = 12; 11 = 20; 12 = 12; 13 = 12; 14 = 16; 15 = 22; 16 = 14; 17 = 16 } `
        -TabColor $script:ColorAccent -PrintTitle 'ECSサービス' `
        -SkipPageSetup $skipPageSetup -SkipConditionalFormatting $skipCondFmt `
        -ProgressState $ProgressState -ProgressCallback $ProgressCallback
    if ($rows.Count -gt 0) {
        $totalRow = $last + 1
        $Sheet.Cells.Item($totalRow, 1).Value2 = '合計'
        if ($hasSize) {
            $Sheet.Cells.Item($totalRow, 5).Value2 = [double]$totals[0]
            $Sheet.Cells.Item($totalRow, 6).Value2 = Format-ByteSize $totals[0]
        }
        if ($hasSummary -or $hasSize) {
            $maxTotalIndex = $(if ($skipAnalytics) { $totals.Count - 1 } else { $totals.Count })
            for ($index = 1; $index -lt $maxTotalIndex; $index++) {
                $Sheet.Cells.Item($totalRow, (6 + $index)).Value2 = [double]$totals[$index]
            }
        }
        if (-not $skipAnalytics) {
            $Sheet.Cells.Item($totalRow, 16).Value2 = Format-ByteSize $totals[9]
            if ($hasSize) {
                $totalMissing = 0
                if ($null -ne $Report.Analytics) {
                    $totalMissing = [int]$Report.Analytics.ReclaimFileMissing
                }
                $Sheet.Cells.Item($totalRow, 17).Value2 = Get-ReclaimPercentText -ReclaimBytes $totals[9] -TotalBytes $totals[0] -MissingCount $totalMissing
            }
        }
        $totalRange = $Sheet.Range($Sheet.Cells.Item($totalRow, 1), $Sheet.Cells.Item($totalRow, $headers.Count))
        $totalRange.Interior.Color = $script:ColorBand
        Set-RangeFont -Range $totalRange -Size 10 -Color $script:ColorText -Bold $true
        $totalRange.Borders.Item(8).Color = $script:ColorAccent
        $totalRange.Borders.Item(8).Weight = 3
        Set-ThinBorder -Range $totalRange -Color $script:ColorLine
        foreach ($column in 5, 7, 8, 9, 10, 11, 12, 13, 14, 15) {
            $Sheet.Cells.Item($totalRow, $column).NumberFormat = '#,##0'
            $Sheet.Cells.Item($totalRow, $column).HorizontalAlignment = -4152
        }
        $Sheet.Rows.Item($totalRow).RowHeight = 20
    }
}

function Get-FilteredTreeEntries {
    param(
        $Entries,
        [int]$TreeMaxDepth = -1,
        [bool]$TreeDirsOnly = $false
    )
    $filtered = New-Object System.Collections.Generic.List[object]
    if ($null -eq $Entries) {
        return ,$filtered
    }
    foreach ($entry in $Entries) {
        if ($TreeMaxDepth -ge 0 -and [int]$entry.Depth -gt $TreeMaxDepth) {
            continue
        }
        if ($TreeDirsOnly -and [string]$entry.Kind -ne 'D') {
            continue
        }
        [void]$filtered.Add($entry)
    }
    return ,$filtered
}

function Write-TreeSheet {
    param(
        $Excel,
        $Sheet,
        $Report,
        $Options = $null,
        $ProgressState = $null,
        [scriptblock]$ProgressCallback = $null
    )
    $treeMaxDepth = -1
    $treeDirsOnly = $false
    $skipPageSetup = $false
    $skipCondFmt = $false
    if ($null -ne $Options) {
        $treeMaxDepth = [int]$Options.TreeMaxDepth
        $treeDirsOnly = [bool]$Options.TreeDirsOnly
        $skipPageSetup = [bool]$Options.SkipPageSetup
        $skipCondFmt = [bool]$Options.SkipConditionalFormatting
    }
    $headers = @('深さ', '種別', 'Tier', 'ECSサービス', 'ツリー', 'パス', '削除前サイズ(バイト)', '表示サイズ', '更新日時', 'リンク先')
    $rows = New-Object System.Collections.Generic.List[object]
    $entries = Get-FilteredTreeEntries -Entries $Report.InventoryEntries -TreeMaxDepth $treeMaxDepth -TreeDirsOnly $treeDirsOnly
    $processed = 0
    foreach ($entry in $entries) {
        $processed++
        if (($processed % 2000) -eq 0) {
            Assert-NotCancelled -ProgressState $ProgressState
        }
        $service = [string]$entry.Service
        if ($service -eq '-') {
            $service = '対象外'
        }
        $size = [int64]$entry.OwnBytes
        if ($entry.Kind -eq 'D') {
            $size = [int64]$entry.AggBytes
        }
        $indent = ''
        if ($entry.Depth -gt 0) {
            $indent = ' ' * ($entry.Depth * 2)
        }
        $tree = $indent + (Get-UnixLeaf $entry.Path)
        [void]$rows.Add(@(
                [double]$entry.Depth,
                (ConvertTo-ExcelText (Get-KindLabel $entry.Kind)),
                (ConvertTo-ExcelText $entry.Tier),
                (ConvertTo-ExcelText $service),
                (ConvertTo-ExcelText $tree),
                (ConvertTo-ExcelText $entry.Path),
                [double]$size,
                (ConvertTo-ExcelText (Format-ByteSize $size)),
                (ConvertTo-ExcelText $entry.Mtime),
                (ConvertTo-ExcelText $entry.LinkTarget)
            ))
    }
    $emptyText = 'ディレクトリ構造はレポートに含まれていません。'
    if ($Report.InventoryEntries.Count -gt 0 -and $rows.Count -eq 0) {
        $emptyText = '指定された抽出条件（最大深さ / ディレクトリのみ）に一致する項目はありません。'
    }
    $printTitle = 'ディレクトリ構造'
    $titleNotes = New-Object System.Collections.Generic.List[string]
    if ($treeMaxDepth -ge 0) {
        [void]$titleNotes.Add("深さ $treeMaxDepth まで")
    }
    if ($treeDirsOnly) {
        [void]$titleNotes.Add('ディレクトリのみ')
    }
    if ($titleNotes.Count -gt 0) {
        $printTitle = 'ディレクトリ構造 (' + ($titleNotes -join '・') + ')'
    }
    [void](Write-DataTable -Excel $Excel -Sheet $Sheet -Headers $headers -Rows $rows `
            -NumericColumns @(1, 7) -CautionColumn 0 -CautionFlags $null `
            -KindColumn 2 -EmptyText $emptyText `
            -Widths @{ 1 = 10; 2 = 20; 3 = 12; 4 = 16; 5 = 36; 6 = 72; 7 = 22; 8 = 16; 9 = 20; 10 = 48 } `
            -TabColor $script:ColorTabMuted -PrintTitle $printTitle `
            -SkipPageSetup $skipPageSetup -SkipConditionalFormatting $skipCondFmt `
            -ProgressState $ProgressState -ProgressCallback $ProgressCallback)
}

function Write-DiskSheet {
    param(
        $Excel,
        $Sheet,
        $Report,
        $Options = $null,
        $ProgressState = $null,
        [scriptblock]$ProgressCallback = $null
    )
    $skipPageSetup = ($null -ne $Options -and [bool]$Options.SkipPageSetup)
    $skipCondFmt = ($null -ne $Options -and [bool]$Options.SkipConditionalFormatting)
    $headers = @('区分', '内容')
    $rows = New-Object System.Collections.Generic.List[object]
    $flags = New-Object System.Collections.Generic.List[bool]
    foreach ($line in $Report.DiskBefore) {
        [void]$rows.Add(@('削除前', (ConvertTo-ExcelText $line)))
        [void]$flags.Add((Test-CautionText $line))
    }
    if ($Report.DiskAfter.Count -eq 0) {
        [void]$rows.Add(@('削除後', '削除後のディスク容量は記録されていません。'))
        [void]$flags.Add($false)
    }
    else {
        foreach ($line in $Report.DiskAfter) {
            [void]$rows.Add(@('削除後', (ConvertTo-ExcelText $line)))
            [void]$flags.Add((Test-CautionText $line))
        }
    }
    [void](Write-DataTable -Excel $Excel -Sheet $Sheet -Headers $headers -Rows $rows `
            -NumericColumns @() -CautionColumn 2 -CautionFlags $flags.ToArray() `
            -KindColumn 0 -EmptyText 'ディスク容量は記録されていません。' `
            -Widths @{ 1 = 14; 2 = 100 } `
            -TabColor $script:ColorTabMuted -PrintTitle 'ディスク容量' `
            -SkipPageSetup $skipPageSetup -SkipConditionalFormatting $skipCondFmt `
            -ProgressState $ProgressState -ProgressCallback $ProgressCallback)
}

function Write-TargetSheet {
    param(
        $Excel,
        $Sheet,
        $Report,
        [System.Collections.Generic.List[string]]$Paths,
        [bool]$DirectorySize,
        [string]$EmptyText,
        [int]$TabColor,
        [string]$PrintTitle,
        $Options = $null,
        $ProgressState = $null,
        [scriptblock]$ProgressCallback = $null
    )
    $skipPageSetup = ($null -ne $Options -and [bool]$Options.SkipPageSetup)
    $skipCondFmt = ($null -ne $Options -and [bool]$Options.SkipConditionalFormatting)
    $sizeHeader = '削除前サイズ(バイト)'
    if ($DirectorySize) {
        $sizeHeader = '配下を含む集計サイズ(バイト)'
    }
    $headers = @('パス', 'Tier', 'ECSサービス', $sizeHeader, '表示サイズ', '更新日時', '備考')
    $index = Get-InventoryIndex $Report
    $rows = New-Object System.Collections.Generic.List[object]
    $flags = New-Object System.Collections.Generic.List[bool]
    $ownSum = [int64]0
    $knownCount = 0
    $missingCount = 0
    $processed = 0
    foreach ($path in $Paths) {
        $processed++
        if (($processed % 2000) -eq 0) {
            Assert-NotCancelled -ProgressState $ProgressState
        }
        $tier = '-'
        $service = '対象外'
        $bytes = $null
        $ownBytes = $null
        $mtime = ''
        $note = ''
        if ($index.ContainsKey($path)) {
            $entry = $index[$path]
            $tier = [string]$entry.Tier
            $service = [string]$entry.Service
            if ($service -eq '-') {
                $service = '対象外'
            }
            $mtime = [string]$entry.Mtime
            $ownBytes = [int64]$entry.OwnBytes
            if ($DirectorySize -or $entry.Kind -eq 'D') {
                $bytes = [int64]$entry.AggBytes
            }
            else {
                $bytes = $ownBytes
            }
        }
        else {
            $parsed = Get-TierServiceFromPath $path
            $tier = $parsed.Tier
            if ($parsed.Service -ne '-') {
                $service = $parsed.Service
            }
            if ($Report.InventoryEntries.Count -gt 0) {
                $note = 'サイズ情報なし'
            }
        }
        if ($null -ne $ownBytes) {
            $ownSum = Add-Int64 $ownSum $ownBytes
            $knownCount++
        }
        else {
            $missingCount++
        }
        $sizeCell = ''
        $sizeText = ''
        if ($null -ne $bytes) {
            $sizeCell = [double]$bytes
            $sizeText = Format-ByteSize $bytes
        }
        [void]$rows.Add(@(
                (ConvertTo-ExcelText $path),
                (ConvertTo-ExcelText $tier),
                (ConvertTo-ExcelText $service),
                $sizeCell,
                (ConvertTo-ExcelText $sizeText),
                (ConvertTo-ExcelText $mtime),
                (ConvertTo-ExcelText $note)
            ))
        [void]$flags.Add((Test-CautionText $note))
    }
    $last = Write-DataTable -Excel $Excel -Sheet $Sheet -Headers $headers -Rows $rows `
            -NumericColumns @(4) -CautionColumn 7 -CautionFlags $flags.ToArray() `
            -KindColumn 0 -EmptyText $EmptyText `
            -Widths @{ 1 = 72; 2 = 12; 3 = 16; 4 = 24; 5 = 16; 6 = 20; 7 = 36 } `
            -TabColor $TabColor -PrintTitle $PrintTitle `
            -SkipPageSetup $skipPageSetup -SkipConditionalFormatting $skipCondFmt `
            -ProgressState $ProgressState -ProgressCallback $ProgressCallback
    if ($Paths.Count -gt 0) {
        $totalRow = $last + 1
        $Sheet.Cells.Item($totalRow, 1).Value2 = '合計'
        if ($knownCount -gt 0) {
            $Sheet.Cells.Item($totalRow, 4).Value2 = [double]$ownSum
            $Sheet.Cells.Item($totalRow, 4).NumberFormat = '#,##0'
            $Sheet.Cells.Item($totalRow, 4).HorizontalAlignment = -4152
            $Sheet.Cells.Item($totalRow, 5).Value2 = Format-ByteSize $ownSum
        }
        $totalNote = "自身のサイズが分かるもの $knownCount 件"
        if ($missingCount -gt 0) {
            $totalNote += " / サイズ不明 $missingCount 件"
        }
        if ($DirectorySize) {
            $totalNote += '。合計はディレクトリ自身のサイズです。各行は配下を含む集計です。'
        }
        $Sheet.Cells.Item($totalRow, 7).Value2 = $totalNote
        $totalRange = $Sheet.Range($Sheet.Cells.Item($totalRow, 1), $Sheet.Cells.Item($totalRow, 7))
        $totalRange.Interior.Color = $script:ColorBand
        Set-RangeFont -Range $totalRange -Size 10 -Color $script:ColorText -Bold $true
        $totalRange.Borders.Item(8).Color = $script:ColorAccent
        $totalRange.Borders.Item(8).Weight = 3
        Set-ThinBorder -Range $totalRange -Color $script:ColorLine
        $Sheet.Rows.Item($totalRow).RowHeight = 32
    }
}

function Write-LinkSheet {
    param(
        $Excel,
        $Sheet,
        $Report,
        $Options = $null,
        $ProgressState = $null,
        [scriptblock]$ProgressCallback = $null
    )
    $skipPageSetup = ($null -ne $Options -and [bool]$Options.SkipPageSetup)
    $skipCondFmt = ($null -ne $Options -and [bool]$Options.SkipConditionalFormatting)
    $headers = @('リンクパス', 'リンク先', '判定')
    $rows = New-Object System.Collections.Generic.List[object]
    $flags = New-Object System.Collections.Generic.List[bool]
    foreach ($link in $Report.CurrentLinks) {
        $judgement = '保護'
        if ($link.Warning) {
            $judgement = [string]$link.Target
        }
        $target = Get-CurrentTargetPath $link
        [void]$rows.Add(@(
                (ConvertTo-ExcelText $link.Link),
                (ConvertTo-ExcelText $target),
                (ConvertTo-ExcelText $judgement)
            ))
        [void]$flags.Add([bool]$link.Warning)
    }
    [void](Write-DataTable -Excel $Excel -Sheet $Sheet -Headers $headers -Rows $rows `
            -NumericColumns @() -CautionColumn 3 -CautionFlags $flags.ToArray() `
            -KindColumn 0 -EmptyText 'current シンボリックリンクは検出されませんでした。' `
            -Widths @{ 1 = 72; 2 = 72; 3 = 42 } `
            -TabColor $script:ColorTabMuted -PrintTitle 'currentリンク' `
            -SkipPageSetup $skipPageSetup -SkipConditionalFormatting $skipCondFmt `
            -ProgressState $ProgressState -ProgressCallback $ProgressCallback)
}

function Write-ResultSheet {
    param(
        $Excel,
        $Sheet,
        $Report,
        $Options = $null,
        $ProgressState = $null,
        [scriptblock]$ProgressCallback = $null
    )
    $skipPageSetup = ($null -ne $Options -and [bool]$Options.SkipPageSetup)
    $skipCondFmt = ($null -ne $Options -and [bool]$Options.SkipConditionalFormatting)
    $headers = @('項目', '値')
    $rows = New-Object System.Collections.Generic.List[object]
    $flags = New-Object System.Collections.Generic.List[bool]
    $deletion = $Report.Deletion
    if (-not $deletion.Present) {
        [void]$rows.Add(@('ステータス', '削除結果はまだ記録されていません。'))
        [void]$flags.Add($false)
    }
    else {
        $pairs = @(
            @('削除完了日時', $deletion.FinishedAt),
            @('ステータス', $deletion.Status),
            @('削除済みファイル数', $deletion.FilesDeleted),
            @('ファイル スキップ', $deletion.FilesSkipped),
            @('ファイル 失敗', $deletion.FilesFailed),
            @('削除済みディレクトリ数', $deletion.DirsDeleted),
            @('ディレクトリ スキップ', $deletion.DirsSkipped),
            @('ディレクトリ 失敗', $deletion.DirsFailed)
        )
        foreach ($pair in $pairs) {
            if ($null -eq $pair[1] -or [string]$pair[1] -eq '') {
                continue
            }
            $valueText = [string]$pair[1]
            [void]$rows.Add(@((ConvertTo-ExcelText $pair[0]), (ConvertTo-ExcelText $valueText)))
            $caution = $false
            if ($pair[0] -match '失敗|スキップ') {
                $number = ConvertTo-Int64OrNull $valueText
                if ($null -ne $number -and $number -gt 0) {
                    $caution = $true
                }
            }
            if ($pair[0] -eq 'ステータス' -and (Test-CautionText $valueText)) {
                $caution = $true
            }
            [void]$flags.Add($caution)
        }
        foreach ($issue in $Report.DeleteIssues) {
            $label = [string]$issue.Status + [string]$issue.Kind
            if ([string]$issue.Kind -eq 'F' -and [string]$issue.Status -eq '失敗') { $label = '失敗ファイル' }
            elseif ([string]$issue.Kind -eq 'F' -and [string]$issue.Status -eq 'スキップ') { $label = 'スキップファイル' }
            elseif ([string]$issue.Kind -eq 'D' -and [string]$issue.Status -eq '失敗') { $label = '失敗ディレクトリ' }
            elseif ([string]$issue.Kind -eq 'D' -and [string]$issue.Status -eq 'スキップ') { $label = 'スキップディレクトリ' }
            [void]$rows.Add(@((ConvertTo-ExcelText $label), (ConvertTo-ExcelText $issue.Path)))
            [void]$flags.Add($true)
        }
    }
    $tab = $script:ColorTabMuted
    if (@($Report.Warnings).Count -gt 0) {
        $tab = $script:ColorWarn
    }
    [void](Write-DataTable -Excel $Excel -Sheet $Sheet -Headers $headers -Rows $rows `
            -NumericColumns @() -CautionColumn 2 -CautionFlags $flags.ToArray() `
            -KindColumn 0 -EmptyText '削除結果はありません。' `
            -Widths @{ 1 = 28; 2 = 72 } `
            -TabColor $tab -PrintTitle '削除結果' `
            -SkipPageSetup $skipPageSetup -SkipConditionalFormatting $skipCondFmt `
            -ProgressState $ProgressState -ProgressCallback $ProgressCallback)
}

function Write-AnalysisHeading {
    param($Sheet, [int]$Row, [string]$Text, [int]$Columns)
    $range = $Sheet.Range($Sheet.Cells.Item($Row, 1), $Sheet.Cells.Item($Row, $Columns))
    $range.Merge() | Out-Null
    $range.Value2 = $Text
    Set-RangeFont -Range $range -Size 12 -Color $script:ColorAccent -Bold $true
    $range.Borders.Item(9).Color = $script:ColorAccent
    $range.Borders.Item(9).Weight = 3
    $Sheet.Rows.Item($Row).RowHeight = 22
    return ($Row + 1)
}

function Write-InlineTable {
    param(
        $Sheet,
        [int]$StartRow,
        [string[]]$Headers,
        [System.Collections.Generic.List[object]]$Rows,
        [int[]]$NumericColumns,
        [int]$CautionColumn
    )
    $columnCount = $Headers.Count
    $headerMatrix = New-Object 'object[,]' 1, $columnCount
    for ($column = 0; $column -lt $columnCount; $column++) {
        $headerMatrix[0, $column] = $Headers[$column]
    }
    Write-CellMatrix -Sheet $Sheet -StartRow $StartRow -StartColumn 1 -Matrix $headerMatrix
    $headerRange = $Sheet.Range($Sheet.Cells.Item($StartRow, 1), $Sheet.Cells.Item($StartRow, $columnCount))
    $headerRange.Interior.Color = $script:ColorAccent
    Set-RangeFont -Range $headerRange -Size 10 -Color $script:ColorWhite -Bold $true
    $headerRange.HorizontalAlignment = -4108
    $headerRange.VerticalAlignment = -4108
    $headerRange.WrapText = $true
    Set-ThinBorder -Range $headerRange -Color $script:ColorAccent
    $Sheet.Rows.Item($StartRow).RowHeight = 22

    $last = $StartRow
    if ($Rows.Count -eq 0) {
        $last = $StartRow + 1
        $empty = $Sheet.Range($Sheet.Cells.Item($last, 1), $Sheet.Cells.Item($last, $columnCount))
        $empty.Merge() | Out-Null
        $empty.Value2 = '（なし）'
        Set-RangeFont -Range $empty -Size 10 -Color $script:ColorText -Bold $false -Italic $true
        $empty.Interior.Color = $script:ColorAlt
        Set-ThinBorder -Range $empty -Color $script:ColorLine
        $Sheet.Rows.Item($last).RowHeight = 18
    }
    else {
        $matrix = New-CellMatrix -Rows $Rows -Columns $columnCount
        Write-CellMatrix -Sheet $Sheet -StartRow ($StartRow + 1) -StartColumn 1 -Matrix $matrix
        $last = $StartRow + $Rows.Count
        $dataRange = $Sheet.Range($Sheet.Cells.Item($StartRow + 1, 1), $Sheet.Cells.Item($last, $columnCount))
        Set-RangeFont -Range $dataRange -Size 10 -Color $script:ColorText -Bold $false
        $dataRange.VerticalAlignment = -4108
        Set-ThinBorder -Range $dataRange -Color $script:ColorLine
        $Sheet.Rows.Item((($StartRow + 1).ToString() + ':' + $last)).RowHeight = 18
        foreach ($numericColumn in $NumericColumns) {
            $numberRange = $Sheet.Range($Sheet.Cells.Item($StartRow + 1, $numericColumn), $Sheet.Cells.Item($last, $numericColumn))
            $numberRange.NumberFormat = '#,##0'
            $numberRange.HorizontalAlignment = -4152
        }
        if ($CautionColumn -gt 0) {
            for ($offset = 0; $offset -lt $Rows.Count; $offset++) {
                $source = @($Rows[$offset])
                $flag = $false
                if ($CautionColumn -le $source.Count -and [string]$source[$CautionColumn - 1] -eq '不一致') {
                    $flag = $true
                }
                if ($flag) {
                    $cell = $Sheet.Cells.Item($StartRow + 1 + $offset, $CautionColumn)
                    $cell.Font.Name = $script:FontName
                    $cell.Font.Color = $script:ColorWarn
                    $cell.Font.Bold = $true
                }
            }
        }
    }
    return ($last + 2)
}

function Write-AnalysisSheet {
    param(
        $Excel,
        $Sheet,
        $Report,
        $Options = $null,
        $ProgressState = $null
    )
    $skipPageSetup = ($null -ne $Options -and [bool]$Options.SkipPageSetup)
    $Sheet.Cells.Font.Name = $script:FontName
    $Sheet.Cells.Font.Size = 10
    $Sheet.Cells.Font.Color = $script:ColorText
    $width = 7
    $title = $Sheet.Range($Sheet.Cells.Item(1, 1), $Sheet.Cells.Item(1, $width))
    $title.Merge() | Out-Null
    $title.Value2 = '分析'
    $title.Interior.Color = $script:ColorAccent
    Set-RangeFont -Range $title -Size 16 -Color $script:ColorWhite -Bold $true
    $title.VerticalAlignment = -4108
    $title.IndentLevel = 1
    $Sheet.Rows.Item(1).RowHeight = 30

    $note = $Sheet.Range($Sheet.Cells.Item(2, 1), $Sheet.Cells.Item(2, $width))
    $note.Merge() | Out-Null
    $note.Value2 = '削除見込は、削除対象のファイルとシンボリックリンクの見かけサイズです。ディレクトリの配下を含む集計サイズは足していません。経過日数は、削除基準日の日付と更新日の日付の差です。'
    Set-RangeFont -Range $note -Size 10 -Color $script:ColorText -Bold $false
    $note.WrapText = $true
    $note.VerticalAlignment = -4108
    $Sheet.Rows.Item(2).RowHeight = 32

    $analytics = $Report.Analytics
    $row = 4
    if ($null -eq $analytics) {
        $Sheet.Cells.Item($row, 1).Value2 = '分析データはありません。'
        Set-SheetChrome -Excel $Excel -Sheet $Sheet -HeaderTitle '分析' -HeaderRows 1 -TabColor $script:ColorAccent -SkipPageSetup $skipPageSetup
        return
    }

    $row = Write-AnalysisHeading -Sheet $Sheet -Row $row -Text '件数の整合' -Columns $width
    $consistencyRows = New-Object System.Collections.Generic.List[object]
    foreach ($item in $analytics.Consistency) {
        if ($null -eq $item) { continue }
        $reported = '記載なし'
        if ($null -ne $item.Reported) { $reported = [string]$item.Reported }
        $judge = '一致'
        if (-not $item.Ok) { $judge = '不一致' }
        [void]$consistencyRows.Add(@($item.Name, $reported, [double]$item.Actual, $judge))
    }
    $row = Write-InlineTable -Sheet $Sheet -StartRow $row -Headers @('項目', 'レポートの件数', '一覧の件数', '判定') `
        -Rows $consistencyRows -NumericColumns @(3) -CautionColumn 4

    $row = Write-AnalysisHeading -Sheet $Sheet -Row $row -Text 'データ品質' -Columns $width
    $qualityRows = New-Object System.Collections.Generic.List[object]
    foreach ($qualityNote in @($analytics.QualityNotes)) {
        if ([string]::IsNullOrWhiteSpace([string]$qualityNote)) { continue }
        [void]$qualityRows.Add(@([string]$qualityNote))
    }
    $row = Write-InlineTable -Sheet $Sheet -StartRow $row -Headers @('内容') -Rows $qualityRows -NumericColumns @() -CautionColumn 0

    $row = Write-AnalysisHeading -Sheet $Sheet -Row $row -Text '保持と削除の内訳' -Columns $width
    $retentionRows = New-Object System.Collections.Generic.List[object]
    $retention = $analytics.Retention
    if ($null -eq $retention -and $null -ne (Get-InventoryDepthLimit $Report)) {
        [void]$retentionRows.Add(@('深さ制限のため集計なし', "構造一覧が深さ $(Get-InventoryDepthLimit $Report) までのため、保持と削除の内訳は出していません。", '', '', ''))
    }
    if ($null -ne $retention) {
        [void]$retentionRows.Add(@('削除対象', '削除一覧にあるファイルとシンボリックリンクです。', [double]$retention.CandidateCount, [double]$retention.CandidateBytes, (Format-ByteSize $retention.CandidateBytes)))
        [void]$retentionRows.Add(@('基準日以降のため残す', '更新日が削除基準日以降です。current の有無にかかわらず残します。', [double]$retention.FreshCount, [double]$retention.FreshBytes, (Format-ByteSize $retention.FreshBytes)))
        [void]$retentionRows.Add(@('current の保護で残す古いもの', '基準日より前で、警告のない current のリンク先か current 自身です。', [double]$retention.ProtectedOldCount, [double]$retention.ProtectedOldBytes, (Format-ByteSize $retention.ProtectedOldBytes)))
        [void]$retentionRows.Add(@('スキャン対象外', '8つの ECS サービスの外です。削除対象にはなりません。', [double]$retention.OutsideCount, [double]$retention.OutsideBytes, (Format-ByteSize $retention.OutsideBytes)))
        [void]$retentionRows.Add(@('理由がレポートに無い古いもの', 'サービス配下で古いのに、削除一覧にも保護先にもありません。', [double]$retention.UnexplainedCount, [double]$retention.UnexplainedBytes, (Format-ByteSize $retention.UnexplainedBytes)))
        [void]$retentionRows.Add(@('更新日時不明', '削除基準日または更新日を日付として読めません。', [double]$retention.UnknownCount, [double]$retention.UnknownBytes, (Format-ByteSize $retention.UnknownBytes)))
    }
    $row = Write-InlineTable -Sheet $Sheet -StartRow $row `
        -Headers @('区分', '意味', '件数', 'サイズ(バイト)', '表示') `
        -Rows $retentionRows -NumericColumns @(3, 4) -CautionColumn 0

    $row = Write-AnalysisHeading -Sheet $Sheet -Row $row -Text 'front と back の比較' -Columns $width
    $tierRows = New-Object System.Collections.Generic.List[object]
    foreach ($tierRow in @($analytics.TierRows)) {
        if ($null -eq $tierRow) { continue }
        if (-not $tierRow.HasRow) {
            [void]$tierRows.Add(@([string]$tierRow.Tier, 'サービス行なし', '', '', '', '', ''))
            continue
        }
        $tierPercent = ''
        $tierReclaim = ''
        if ($tierRow.ReclaimKnown) {
            $tierReclaim = [double]$tierRow.Reclaim
            if ([int64]$tierRow.Bytes -gt 0) {
                $tierPercent = Format-PercentText $tierRow.Reclaim $tierRow.Bytes
            }
        }
        [void]$tierRows.Add(@(
                [string]$tierRow.Tier,
                '行あり',
                [double]$tierRow.Services,
                [double]$tierRow.Present,
                [double]$tierRow.Bytes,
                $tierReclaim,
                $tierPercent
            ))
    }
    $row = Write-InlineTable -Sheet $Sheet -StartRow $row `
        -Headers @('層', '状態', 'サービス行', '存在するサービス', 'サイズ(バイト)', '削除見込(バイト)', '見込の割合') `
        -Rows $tierRows -NumericColumns @(3, 4, 5, 6) -CautionColumn 0

    $row = Write-AnalysisHeading -Sheet $Sheet -Row $row -Text '経過日数（ファイルとシンボリックリンク）' -Columns $width
    $ageRows = New-Object System.Collections.Generic.List[object]
    foreach ($item in $analytics.AgeRows) {
        if ($null -eq $item) { continue }
        [void]$ageRows.Add(@(
                [string]$item.Name,
                [double]$item.FileCount,
                [double]$item.Bytes,
                (Format-ByteSize $item.Bytes),
                [double]$item.DeleteCount,
                [double]$item.DeleteBytes,
                (Format-ByteSize $item.DeleteBytes)
            ))
    }
    $row = Write-InlineTable -Sheet $Sheet -StartRow $row `
        -Headers @('区分', '件数', 'サイズ(バイト)', '表示', '削除対象数', '削除見込(バイト)', '表示') `
        -Rows $ageRows -NumericColumns @(2, 3, 5, 6) -CautionColumn 0

    $row = Write-AnalysisHeading -Sheet $Sheet -Row $row -Text 'サイズの大きいファイル（上位20件）' -Columns $width
    $fileRows = New-Object System.Collections.Generic.List[object]
    $rank = 1
    foreach ($item in $analytics.TopFiles) {
        if ($null -eq $item) { continue }
        $mark = '対象外'
        if ($item.IsDelete) { $mark = '削除対象' }
        [void]$fileRows.Add(@(
                [double]$rank,
                (ConvertTo-ExcelText $item.Path),
                [double]$item.Bytes,
                (Format-ByteSize $item.Bytes),
                (ConvertTo-ExcelText $item.Mtime),
                $mark
            ))
        $rank++
    }
    $row = Write-InlineTable -Sheet $Sheet -StartRow $row `
        -Headers @('順位', 'パス', 'サイズ(バイト)', '表示', '更新日時', '削除対象') `
        -Rows $fileRows -NumericColumns @(1, 3) -CautionColumn 0

    $row = Write-AnalysisHeading -Sheet $Sheet -Row $row -Text 'サイズの大きいディレクトリ（上位20件、配下を含む集計）' -Columns $width
    $dirRows = New-Object System.Collections.Generic.List[object]
    $rank = 1
    foreach ($item in $analytics.TopDirs) {
        if ($null -eq $item) { continue }
        $mark = '対象外'
        if ($item.IsDelete) { $mark = '削除対象' }
        [void]$dirRows.Add(@(
                [double]$rank,
                (ConvertTo-ExcelText $item.Path),
                [double]$item.Bytes,
                (Format-ByteSize $item.Bytes),
                [double]$item.Depth,
                $mark
            ))
        $rank++
    }
    $row = Write-InlineTable -Sheet $Sheet -StartRow $row `
        -Headers @('順位', 'パス', '集計サイズ(バイト)', '表示', '深さ', '削除対象') `
        -Rows $dirRows -NumericColumns @(1, 3, 5) -CautionColumn 0

    $row = Write-AnalysisHeading -Sheet $Sheet -Row $row -Text 'ディスク' -Columns $width
    $diskRows = New-Object System.Collections.Generic.List[object]
    if ($null -ne $analytics.DfUsePercent) {
        [void]$diskRows.Add(@('削除前の使用率', ([string]$analytics.DfUsePercent + '%')))
        [void]$diskRows.Add(@('削除前の空き', [string]$analytics.DfAvail))
        [void]$diskRows.Add(@('マウント', [string]$analytics.DfMount))
    }
    if (-not [string]::IsNullOrEmpty([string]$analytics.DuBefore)) {
        [void]$diskRows.Add(@('削除前の du', [string]$analytics.DuBefore))
    }
    if ($analytics.DuAfterFailed) {
        [void]$diskRows.Add(@('削除後の du', '取得失敗'))
    }
    elseif (-not [string]::IsNullOrEmpty([string]$analytics.DuAfter)) {
        [void]$diskRows.Add(@('削除後の du', [string]$analytics.DuAfter))
    }
    $row = Write-InlineTable -Sheet $Sheet -StartRow $row -Headers @('項目', '値') -Rows $diskRows -NumericColumns @() -CautionColumn 0

    $row = Write-AnalysisHeading -Sheet $Sheet -Row $row -Text '分析の限界' -Columns $width
    $limitRows = New-Object System.Collections.Generic.List[object]
    $limitDepth = Get-InventoryDepthLimit $Report
    if ($null -ne $limitDepth) {
        [void]$limitRows.Add(@('深さ制限', "構造一覧は深さ $limitDepth までです。ディレクトリサイズは配下のファイルとシンボリックリンクの見かけサイズの合計です。件数、削除見込のサイズ、ファイルの上位・経過日数は深さ $limitDepth までの行が対象で、保持と削除の内訳、削除見込の割合は出していません。削除対象一覧は全深度です。"))
    }
    if (Test-HasCustomExportOptions -Options $Options) {
        $optLines = @(Get-ExportOptionsSummaryLines -Options $Options)
        if ($optLines.Count -gt 0) {
            [void]$limitRows.Add(@('Excel出力設定', ($optLines -join ' ')))
        }
    }
    [void]$limitRows.Add(@('サイズ', 'ファイルとシンボリックリンクの見かけバイト数です。リンク先は辿りません。ディレクトリ自身のメタデータサイズは合計に含めません。ハードリンクが複数あると、同じ実体を二重に数えることがあります。'))
    [void]$limitRows.Add(@('削除見込', '削除対象のファイルとリンク自身のサイズだけです。ディレクトリは配下の集計を足しません。削除後に空くブロック数とは一致しないことがあります。'))
    [void]$limitRows.Add(@('対象範囲', 'レポートに含まれる全件です。標本ではないため、信頼区間は付けていません。df はファイルシステム全体、du はディレクトリ使用量で、単位の出どころが違います。'))
    [void]$limitRows.Add(@('保護', '多段リンクの途中は、current 自身と最終リンク先だけでは理由を特定できないことがあります。'))
    [void](Write-InlineTable -Sheet $Sheet -StartRow $row -Headers @('項目', '内容') -Rows $limitRows -NumericColumns @() -CautionColumn 0)

    Set-PreferredWidths -Sheet $Sheet -ColumnCount $width -Preferred @{
        1 = 28; 2 = 56; 3 = 20; 4 = 16; 5 = 22; 6 = 20; 7 = 16
    }
    Set-SheetChrome -Excel $Excel -Sheet $Sheet -HeaderTitle '分析' -HeaderRows 1 -TabColor $script:ColorAccent -SkipPageSetup $skipPageSetup
}

function New-ReportWorkbook {
    param($Excel, [string[]]$Names)
    $workbook = $Excel.Workbooks.Add()
    while ($workbook.Worksheets.Count -lt $Names.Count) {
        [void]$workbook.Worksheets.Add([System.Reflection.Missing]::Value, $workbook.Worksheets.Item($workbook.Worksheets.Count))
    }
    while ($workbook.Worksheets.Count -gt $Names.Count) {
        $workbook.Worksheets.Item($workbook.Worksheets.Count).Delete()
    }
    for ($index = 0; $index -lt $Names.Count; $index++) {
        $workbook.Worksheets.Item($index + 1).Name = $Names[$index]
    }
    try {
        $normal = $workbook.Styles.Item('Normal')
        $normal.Font.Name = $script:FontName
        $normal.Font.Size = 10
        $normal.Font.Color = $script:ColorText
    }
    catch {
    }
    return $workbook
}

function Get-ExcelProcessIds {
    $ids = @{}
    foreach ($process in @(Get-Process -Name excel -ErrorAction SilentlyContinue)) {
        $ids[[int]$process.Id] = $true
    }
    return $ids
}

function Close-ExcelInstance {
    param(
        $Excel,
        $Workbook,
        [bool]$Spawned,
        [int[]]$SpawnedIds,
        $PreviousAlerts,
        $PreviousScreenUpdating
    )
    if ($null -ne $Workbook) {
        try { $Workbook.Close($false) } catch {}
    }
    if ($null -ne $Excel) {
        if ($Spawned) {
            try { $Excel.Quit() } catch {}
        }
        else {
            try { $Excel.DisplayAlerts = $PreviousAlerts } catch {}
            try { $Excel.ScreenUpdating = $PreviousScreenUpdating } catch {}
        }
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Excel) } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    if ($Spawned) {
        Start-Sleep -Milliseconds 400
        foreach ($id in $SpawnedIds) {
            $process = Get-Process -Id $id -ErrorAction SilentlyContinue
            if ($null -ne $process -and -not $process.HasExited) {
                Stop-Process -Id $id -Force -ErrorAction SilentlyContinue
            }
        }
    }
}

function Export-CleanupReportToExcel {
    param(
        [string]$InputFile,
        [string]$OutputFile,
        $Options = $null,
        $ProgressState = $null
    )
    Set-StrictMode -Version 2.0
    $ErrorActionPreference = 'Stop'
    if ($null -eq $Options) {
        $Options = New-ExportOptions
    }
    if ([string]::IsNullOrWhiteSpace($InputFile)) {
        throw '入力ファイルを指定してください。'
    }
    if (-not (Test-Path -LiteralPath $InputFile -PathType Leaf)) {
        throw "入力ファイルが見つかりません: $InputFile"
    }
    $selectedDefs = New-Object System.Collections.Generic.List[object]
    foreach ($def in (Get-ExportSheetCatalog)) {
        if ([bool]$Options.IncludeSheets[$def.Key]) {
            [void]$selectedDefs.Add($def)
        }
    }
    if ($selectedDefs.Count -eq 0) {
        throw '出力するシートを1つ以上選択してください。'
    }
    $inputFull = [System.IO.Path]::GetFullPath($InputFile)
    if ([string]::IsNullOrWhiteSpace($OutputFile)) {
        $directory = [System.IO.Path]::GetDirectoryName($inputFull)
        $baseName = [System.IO.Path]::GetFileNameWithoutExtension($inputFull)
        $OutputFile = Join-Path $directory ($baseName + '.xlsx')
    }
    $outputFull = [System.IO.Path]::GetFullPath($OutputFile)
    if ($outputFull -eq $inputFull) {
        throw '出力ファイルが入力ファイルと同じです。別のパスを指定してください。'
    }
    $outputDirectory = [System.IO.Path]::GetDirectoryName($outputFull)
    if (-not (Test-Path -LiteralPath $outputDirectory)) {
        New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null
    }

    Assert-NotCancelled -ProgressState $ProgressState
    Write-ConvertProgress -Message "入力ファイルを読み込んでいます: $inputFull" -Percent 1 -ProgressState $ProgressState
    $text = Read-Utf8TextFile -Path $inputFull
    Assert-NotCancelled -ProgressState $ProgressState

    $skipInventory = [bool](
        $Options.SkipAnalytics -and
        (-not [bool]$Options.IncludeSheets['Tree']) -and
        (-not [bool]$Options.IncludeSheets['DeleteFiles']) -and
        (-not [bool]$Options.IncludeSheets['DeleteDirs'])
    )
    $parseEndPercent = 18
    $report = ConvertFrom-CleanupReportText -Text $text -ShowProgress `
        -SkipAnalytics:([bool]$Options.SkipAnalytics) `
        -SkipInventoryEntries:$skipInventory `
        -ProgressState $ProgressState -ProgressStartPercent 2 -ProgressEndPercent $parseEndPercent

    $treeCountForSheet = 0
    if ([bool]$Options.IncludeSheets['Tree']) {
        $treeFiltered = Get-FilteredTreeEntries -Entries $report.InventoryEntries -TreeMaxDepth ([int]$Options.TreeMaxDepth) -TreeDirsOnly ([bool]$Options.TreeDirsOnly)
        $treeCountForSheet = $treeFiltered.Count
    }
    Write-ConvertProgress -Message ('レポート解析が完了しました。(構造 {0} 行 / 削除ファイル {1} 件 / 削除ディレクトリ {2} 件)' -f $report.InventoryEntries.Count, $report.DeleteFiles.Count, $report.DeleteDirs.Count) -Percent $parseEndPercent -ProgressState $ProgressState

    $excelMaxRows = 1048000
    if ([bool]$Options.IncludeSheets['Tree'] -and $treeCountForSheet -gt $excelMaxRows) {
        throw "ディレクトリ構造シートの行数が Excel の上限を超えています ($treeCountForSheet 行)。最大深さを制限するか、ディレクトリ構造シートをスキップしてください。"
    }
    if ([bool]$Options.IncludeSheets['DeleteFiles'] -and $report.DeleteFiles.Count -gt $excelMaxRows) {
        throw "削除対象ファイルシートの行数が Excel の上限を超えています ($($report.DeleteFiles.Count) 行)。該当シートをスキップしてください。"
    }
    if ([bool]$Options.IncludeSheets['DeleteDirs'] -and $report.DeleteDirs.Count -gt $excelMaxRows) {
        throw "削除対象ディレクトリシートの行数が Excel の上限を超えています ($($report.DeleteDirs.Count) 行)。該当シートをスキップしてください。"
    }

    # 各シートの処理量に応じて進捗配分を算出 (22%〜95% を各シートに割り当て)
    $pageWeight = $(if ([bool]$Options.SkipPageSetup) { 0.4 } else { 2.0 })
    $sheetWeights = New-Object System.Collections.Generic.List[double]
    $weightTotal = 0.0
    foreach ($def in $selectedDefs) {
        $w = $pageWeight + 0.5
        switch ($def.Key) {
            'Overview' { $w += 0.6 }
            'Analysis' { $w += 1.0 }
            'Services' { $w += 0.5 }
            'Tree' { $w += ($treeCountForSheet * 0.0012) }
            'Disk' { $w += ($report.DiskBefore.Count + $report.DiskAfter.Count) * 0.0005 }
            'DeleteFiles' { $w += ($report.DeleteFiles.Count * 0.0009) }
            'DeleteDirs' { $w += ($report.DeleteDirs.Count * 0.0009) }
            'CurrentLinks' { $w += ($report.CurrentLinks.Count * 0.0005) }
            'Result' { $w += 0.3 }
        }
        [void]$sheetWeights.Add($w)
        $weightTotal += $w
    }
    if ($weightTotal -le 0.0) { $weightTotal = 1.0 }

    $before = Get-ExcelProcessIds
    $excel = $null
    $workbook = $null
    $spawned = $false
    $spawnedIds = @()
    $previousAlerts = $true
    $previousScreen = $true
    try {
        Assert-NotCancelled -ProgressState $ProgressState
        Write-ConvertProgress -Message 'Excel を起動しています...' -Percent 20 -ProgressState $ProgressState
        $excel = New-Object -ComObject Excel.Application
        Start-Sleep -Milliseconds 300
        $after = Get-ExcelProcessIds
        foreach ($id in @($after.Keys)) {
            if (-not $before.ContainsKey($id)) {
                $spawnedIds += [int]$id
            }
        }
        $spawned = ($spawnedIds.Count -gt 0)
        $previousAlerts = $excel.DisplayAlerts
        $previousScreen = $excel.ScreenUpdating
        $excel.DisplayAlerts = $false
        $excel.ScreenUpdating = $false
        if ($spawned) {
            $excel.Visible = $false
            try { $excel.AskToUpdateLinks = $false } catch {}
            try { $excel.EnableEvents = $false } catch {}
        }

        Assert-NotCancelled -ProgressState $ProgressState
        $names = @($selectedDefs | ForEach-Object { $_.Name })
        Write-ConvertProgress -Message ('ブックを作成しています... (出力シート: {0} 件)' -f $names.Count) -Percent 22 -ProgressState $ProgressState
        $workbook = New-ReportWorkbook -Excel $excel -Names $names

        $sheetRangeStart = 23.0
        $sheetRangeSpan = 72.0
        $cumWeight = 0.0
        $sheetIndex = 0
        $sheetTotal = $selectedDefs.Count
        foreach ($def in $selectedDefs) {
            Assert-NotCancelled -ProgressState $ProgressState
            $w = $sheetWeights[$sheetIndex]
            $startPct = [int][Math]::Round($sheetRangeStart + ($sheetRangeSpan * ($cumWeight / $weightTotal)))
            $endPct = [int][Math]::Round($sheetRangeStart + ($sheetRangeSpan * (($cumWeight + $w) / $weightTotal)))
            $sheetIndex++
            $sheetLabel = 'シート作成 ({0}/{1}): {2}' -f $sheetIndex, $sheetTotal, $def.Name
            Write-ConvertProgress -Message $sheetLabel -Percent $startPct -ProgressState $ProgressState

            $capturedStart = $startPct
            $capturedSpan = [Math]::Max(0, $endPct - $startPct)
            $capturedLabel = $sheetLabel
            $capturedState = $ProgressState
            $rowProgressCb = {
                param($DoneRows, $TotalRows)
                if ($TotalRows -gt 0 -and $null -ne $capturedState) {
                    $ratio = [double]$DoneRows / [double]$TotalRows
                    $pct = $capturedStart + [int][Math]::Floor($capturedSpan * $ratio * 0.85)
                    $capturedState['Percent'] = [Math]::Min(99, [Math]::Max($capturedStart, $pct))
                    if ($TotalRows -gt 500) {
                        $capturedState['Status'] = ('{0} ({1} / {2} 行)' -f $capturedLabel, $DoneRows.ToString('#,##0'), $TotalRows.ToString('#,##0'))
                    }
                }
            }.GetNewClosure()

            $sheetObj = $workbook.Worksheets.Item($def.Name)
            switch ($def.Key) {
                'Overview' {
                    Write-OverviewSheet -Excel $excel -Sheet $sheetObj -Report $report -Options $Options
                }
                'Analysis' {
                    Write-AnalysisSheet -Excel $excel -Sheet $sheetObj -Report $report -Options $Options -ProgressState $ProgressState
                }
                'Services' {
                    Write-ServiceSheet -Excel $excel -Sheet $sheetObj -Report $report -Options $Options -ProgressState $ProgressState -ProgressCallback $rowProgressCb
                }
                'Tree' {
                    Write-TreeSheet -Excel $excel -Sheet $sheetObj -Report $report -Options $Options -ProgressState $ProgressState -ProgressCallback $rowProgressCb
                }
                'Disk' {
                    Write-DiskSheet -Excel $excel -Sheet $sheetObj -Report $report -Options $Options -ProgressState $ProgressState -ProgressCallback $rowProgressCb
                }
                'DeleteFiles' {
                    Write-TargetSheet -Excel $excel -Sheet $sheetObj -Report $report `
                        -Paths $report.DeleteFiles -DirectorySize $false -EmptyText '削除対象ファイルはありません。' `
                        -TabColor $script:ColorAccent -PrintTitle '削除対象ファイル' `
                        -Options $Options -ProgressState $ProgressState -ProgressCallback $rowProgressCb
                }
                'DeleteDirs' {
                    Write-TargetSheet -Excel $excel -Sheet $sheetObj -Report $report `
                        -Paths $report.DeleteDirs -DirectorySize $true -EmptyText '削除対象ディレクトリはありません。' `
                        -TabColor $script:ColorTabMuted -PrintTitle '削除対象ディレクトリ' `
                        -Options $Options -ProgressState $ProgressState -ProgressCallback $rowProgressCb
                }
                'CurrentLinks' {
                    Write-LinkSheet -Excel $excel -Sheet $sheetObj -Report $report -Options $Options -ProgressState $ProgressState -ProgressCallback $rowProgressCb
                }
                'Result' {
                    Write-ResultSheet -Excel $excel -Sheet $sheetObj -Report $report -Options $Options -ProgressState $ProgressState -ProgressCallback $rowProgressCb
                }
            }
            $cumWeight += $w
        }

        Assert-NotCancelled -ProgressState $ProgressState
        try {
            $workbook.BuiltinDocumentProperties.Item('Title').Value = 'ログクリーンアップ レポート'
            $workbook.BuiltinDocumentProperties.Item('Subject').Value = 'ディレクトリ構造・サイズ・ECSサービス'
        }
        catch {
        }
        if ([bool]$Options.IncludeSheets['Overview']) {
            $workbook.Worksheets.Item('概要').Activate() | Out-Null
        }
        else {
            $workbook.Worksheets.Item(1).Activate() | Out-Null
        }
        Write-ConvertProgress -Message "ファイルを保存しています: $outputFull" -Percent 96 -ProgressState $ProgressState
        if (Test-Path -LiteralPath $outputFull) {
            Remove-Item -LiteralPath $outputFull -Force
        }
        $workbook.SaveAs($outputFull, 51)
        $workbook.Close($true)
        $workbook = $null
        Write-ConvertProgress -Message "Excelブックの出力が完了しました: $outputFull" -Percent 100 -ProgressState $ProgressState
    }
    catch [System.OperationCanceledException] {
        throw
    }
    catch {
        throw "Excelファイルの作成に失敗しました: $($_.Exception.Message)"
    }
    finally {
        Close-ExcelInstance -Excel $excel -Workbook $workbook -Spawned $spawned -SpawnedIds $spawnedIds `
            -PreviousAlerts $previousAlerts -PreviousScreenUpdating $previousScreen
    }
    return $outputFull
}

function Read-CleanupReportInputFile {
    Add-Type -AssemblyName System.Windows.Forms
    $apartment = [System.Threading.Thread]::CurrentThread.GetApartmentState()
    if ($apartment -ne [System.Threading.ApartmentState]::STA) {
        throw 'ファイル選択ダイアログを開けません。Convert-CleanupReportToExcel.bat をダブルクリックして起動してください。'
    }
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Title = 'ログクリーンアップのレポートを選択'
    $dialog.Filter = 'テキスト (*.txt)|*.txt|すべてのファイル (*.*)|*.*'
    $dialog.FilterIndex = 1
    $dialog.CheckFileExists = $true
    $dialog.Multiselect = $false
    if (-not [string]::IsNullOrWhiteSpace($script:ConverterRoot) -and (Test-Path -LiteralPath $script:ConverterRoot)) {
        $dialog.InitialDirectory = $script:ConverterRoot
    }
    $owner = New-Object System.Windows.Forms.Form
    $owner.TopMost = $true
    $owner.ShowInTaskbar = $false
    try {
        $status = $dialog.ShowDialog($owner)
        if ($status -ne [System.Windows.Forms.DialogResult]::OK) {
            return $null
        }
        return [string]$dialog.FileName
    }
    finally {
        $owner.Dispose()
        $dialog.Dispose()
    }
}

function Format-ElapsedClock {
    param([TimeSpan]$Elapsed)
    if ($Elapsed.TotalHours -ge 1) {
        return ('{0:00}:{1:00}:{2:00}' -f [int][Math]::Floor($Elapsed.TotalHours), $Elapsed.Minutes, $Elapsed.Seconds)
    }
    return ('{0:00}:{1:00}' -f [int][Math]::Floor($Elapsed.TotalMinutes), $Elapsed.Seconds)
}

function New-CleanupReportDialog {
    param(
        [string]$InitialInputFile = '',
        [string]$InitialOutputFile = '',
        $InitialOptions = $null,
        [bool]$SuppressMessageBoxes = $false
    )
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    try {
        [System.Windows.Forms.Application]::EnableVisualStyles()
    }
    catch {
    }
    if ($null -eq $InitialOptions) {
        $InitialOptions = New-ExportOptions
    }

    # すべてのコントロール・状態・ヘルパーを単一の共有ハッシュテーブル $d に格納し、
    # GetNewClosure() による PowerShell 5.1 イベントハンドラのスコープ分離を安全に保つ。
    $d = @{
        ConverterRoot        = $script:ConverterRoot
        ConverterScriptPath  = $script:ConverterScriptPath
        Navy                 = [System.Drawing.Color]::FromArgb(0x1A, 0x2B, 0x4C)
        TextColor            = [System.Drawing.Color]::FromArgb(0x33, 0x33, 0x33)
        MutedText            = [System.Drawing.Color]::FromArgb(0x5C, 0x65, 0x70)
        WarnColor            = [System.Drawing.Color]::FromArgb(0x80, 0x00, 0x20)
        AmberColor           = [System.Drawing.Color]::FromArgb(0x8A, 0x4B, 0x08)
        BgColor              = [System.Drawing.Color]::FromArgb(0xF7, 0xF8, 0xFA)
        CardBg               = [System.Drawing.Color]::White
        NormalBannerBg       = [System.Drawing.Color]::FromArgb(0xEE, 0xF2, 0xF7)
        WarnBannerBg         = [System.Drawing.Color]::FromArgb(0xFD, 0xF6, 0xE7)
        HeavyBannerBg        = [System.Drawing.Color]::FromArgb(0xFD, 0xF2, 0xF4)
        BaseFont             = New-Object System.Drawing.Font ('Meiryo UI', 9.0, [System.Drawing.FontStyle]::Regular)
        BoldFont             = New-Object System.Drawing.Font ('Meiryo UI', 9.0, [System.Drawing.FontStyle]::Bold)
        SmallFont            = New-Object System.Drawing.Font ('Meiryo UI', 8.2, [System.Drawing.FontStyle]::Regular)
        TitleFont            = New-Object System.Drawing.Font ('Meiryo UI', 12.5, [System.Drawing.FontStyle]::Bold)
        BigEstFont           = New-Object System.Drawing.Font ('Meiryo UI', 12.0, [System.Drawing.FontStyle]::Bold)
        PctFont              = New-Object System.Drawing.Font ('Meiryo UI', 10.5, [System.Drawing.FontStyle]::Bold)
        State                = @{
            SuppressEvents       = $false
            SuppressMessageBoxes = $SuppressMessageBoxes
            Preview              = $null
            LastEstimate         = $null
            IsRunning            = $false
            IsScanning           = $false
            ScanSeq              = 0
            OutputEditedManually = (-not [string]::IsNullOrWhiteSpace($InitialOutputFile))
            LastWrittenFile      = ''
            AnySucceeded         = $false
            ExportSyncState      = $null
            ExportPowerShell     = $null
            ExportRunspace       = $null
            ExportAsync          = $null
            ExportStopwatch      = $null
            ExportEstSeconds     = 0.0
            ScanPowerShell       = $null
            ScanRunspace         = $null
            ScanAsync            = $null
            ScanActiveSeq        = 0
            ScanTargetPath       = ''
        }
    }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'ログクリーンアップ レポート Excel変換'
    $form.Font = $d.BaseFont
    $form.ForeColor = $d.TextColor
    $form.BackColor = $d.BgColor
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::Sizable
    $form.MaximizeBox = $true
    $form.MinimizeBox = $true
    $form.AllowDrop = $true
    $workArea = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $initWidth = [Math]::Min(880, [Math]::Max(760, $workArea.Width - 40))
    $initHeight = [Math]::Min(755, [Math]::Max(560, $workArea.Height - 40))
    $form.ClientSize = New-Object System.Drawing.Size ($initWidth, $initHeight)
    $form.MinimumSize = New-Object System.Drawing.Size (780, [Math]::Min(580, $workArea.Height - 20))
    $d.Form = $form

    # --- ヘッダーバー ---
    $headerPanel = New-Object System.Windows.Forms.Panel
    $headerPanel.Dock = [System.Windows.Forms.DockStyle]::Top
    $headerPanel.Height = 54
    $headerPanel.BackColor = $d.Navy
    $form.Controls.Add($headerPanel)

    $lblHeaderTitle = New-Object System.Windows.Forms.Label
    $lblHeaderTitle.Text = 'ログクリーンアップ レポート Excel変換'
    $lblHeaderTitle.Font = $d.TitleFont
    $lblHeaderTitle.ForeColor = [System.Drawing.Color]::White
    $lblHeaderTitle.AutoSize = $true
    $lblHeaderTitle.Location = New-Object System.Drawing.Point (14, 7)
    $headerPanel.Controls.Add($lblHeaderTitle)

    $lblHeaderSub = New-Object System.Windows.Forms.Label
    $lblHeaderSub.Text = '対象ファイル・階層深さ・出力シート・スキップ工程を設定し、処理時間予定を確認してから Excel を作成します。'
    $lblHeaderSub.Font = $d.SmallFont
    $lblHeaderSub.ForeColor = [System.Drawing.Color]::FromArgb(0xD8, 0xE0, 0xEC)
    $lblHeaderSub.AutoSize = $true
    $lblHeaderSub.Location = New-Object System.Drawing.Point (15, 32)
    $headerPanel.Controls.Add($lblHeaderSub)

    # --- 下部ボタンバー ---
    $bottomPanel = New-Object System.Windows.Forms.Panel
    $bottomPanel.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $bottomPanel.Height = 48
    $bottomPanel.BackColor = [System.Drawing.Color]::FromArgb(0xEE, 0xF0, 0xF4)
    $form.Controls.Add($bottomPanel)

    $btnOpenExcel = New-Object System.Windows.Forms.Button
    $btnOpenExcel.Text = 'Excelを開く'
    $btnOpenExcel.Size = New-Object System.Drawing.Size (104, 30)
    $btnOpenExcel.Location = New-Object System.Drawing.Point (14, 9)
    $btnOpenExcel.Enabled = $false
    $btnOpenExcel.BackColor = $d.CardBg
    $bottomPanel.Controls.Add($btnOpenExcel)
    $d.BtnOpenExcel = $btnOpenExcel

    $btnOpenFolder = New-Object System.Windows.Forms.Button
    $btnOpenFolder.Text = 'フォルダを開く'
    $btnOpenFolder.Size = New-Object System.Drawing.Size (114, 30)
    $btnOpenFolder.Location = New-Object System.Drawing.Point (126, 9)
    $btnOpenFolder.Enabled = $false
    $btnOpenFolder.BackColor = $d.CardBg
    $bottomPanel.Controls.Add($btnOpenFolder)
    $d.BtnOpenFolder = $btnOpenFolder

    $btnClose = New-Object System.Windows.Forms.Button
    $btnClose.Text = '閉じる'
    $btnClose.Size = New-Object System.Drawing.Size (88, 30)
    $btnClose.Location = New-Object System.Drawing.Point (($initWidth - 102), 9)
    $btnClose.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $btnClose.BackColor = $d.CardBg
    $bottomPanel.Controls.Add($btnClose)
    $d.BtnClose = $btnClose

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = '中止'
    $btnCancel.Size = New-Object System.Drawing.Size (88, 30)
    $btnCancel.Location = New-Object System.Drawing.Point (($initWidth - 198), 9)
    $btnCancel.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $btnCancel.Enabled = $false
    $btnCancel.BackColor = $d.CardBg
    $bottomPanel.Controls.Add($btnCancel)
    $d.BtnCancel = $btnCancel

    $btnStart = New-Object System.Windows.Forms.Button
    $btnStart.Text = 'Excel作成開始'
    $btnStart.Font = $d.BoldFont
    $btnStart.Size = New-Object System.Drawing.Size (136, 30)
    $btnStart.Location = New-Object System.Drawing.Point (($initWidth - 342), 9)
    $btnStart.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $btnStart.BackColor = $d.Navy
    $btnStart.ForeColor = [System.Drawing.Color]::White
    $btnStart.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnStart.FlatAppearance.BorderSize = 0
    $btnStart.Enabled = $false
    $bottomPanel.Controls.Add($btnStart)
    $d.BtnStart = $btnStart

    # --- スクロール可能な中央コンテンツパネル ---
    $bodyPanel = New-Object System.Windows.Forms.Panel
    $bodyPanel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $bodyPanel.AutoScroll = $true
    $bodyPanel.BackColor = $d.BgColor
    $form.Controls.Add($bodyPanel)
    $bodyPanel.BringToFront()

    $contentW = 836

    # --- 1. ファイル設定 ---
    $grpFiles = New-Object System.Windows.Forms.GroupBox
    $grpFiles.Text = '1. レポートファイル・出力先'
    $grpFiles.Font = $d.BoldFont
    $grpFiles.Location = New-Object System.Drawing.Point (12, 8)
    $grpFiles.Size = New-Object System.Drawing.Size ($contentW, 108)
    $grpFiles.BackColor = $d.CardBg
    $bodyPanel.Controls.Add($grpFiles)
    $d.GrpFiles = $grpFiles

    $lblInput = New-Object System.Windows.Forms.Label
    $lblInput.Text = '入力レポート (.txt):'
    $lblInput.Font = $d.BaseFont
    $lblInput.Location = New-Object System.Drawing.Point (12, 24)
    $lblInput.Size = New-Object System.Drawing.Size (126, 20)
    $grpFiles.Controls.Add($lblInput)

    $txtInput = New-Object System.Windows.Forms.TextBox
    $txtInput.Font = $d.BaseFont
    $txtInput.Location = New-Object System.Drawing.Point (142, 21)
    $txtInput.Size = New-Object System.Drawing.Size (522, 23)
    $grpFiles.Controls.Add($txtInput)
    $d.TxtInput = $txtInput

    $btnBrowseInput = New-Object System.Windows.Forms.Button
    $btnBrowseInput.Text = '参照...'
    $btnBrowseInput.Font = $d.BaseFont
    $btnBrowseInput.Location = New-Object System.Drawing.Point (672, 20)
    $btnBrowseInput.Size = New-Object System.Drawing.Size (74, 25)
    $grpFiles.Controls.Add($btnBrowseInput)

    $btnReload = New-Object System.Windows.Forms.Button
    $btnReload.Text = '再読込'
    $btnReload.Font = $d.BaseFont
    $btnReload.Location = New-Object System.Drawing.Point (752, 20)
    $btnReload.Size = New-Object System.Drawing.Size (72, 25)
    $grpFiles.Controls.Add($btnReload)

    $lblOutput = New-Object System.Windows.Forms.Label
    $lblOutput.Text = '出力先 (.xlsx):'
    $lblOutput.Font = $d.BaseFont
    $lblOutput.Location = New-Object System.Drawing.Point (12, 54)
    $lblOutput.Size = New-Object System.Drawing.Size (126, 20)
    $grpFiles.Controls.Add($lblOutput)

    $txtOutput = New-Object System.Windows.Forms.TextBox
    $txtOutput.Font = $d.BaseFont
    $txtOutput.Location = New-Object System.Drawing.Point (142, 51)
    $txtOutput.Size = New-Object System.Drawing.Size (522, 23)
    $grpFiles.Controls.Add($txtOutput)
    $d.TxtOutput = $txtOutput

    $btnBrowseOutput = New-Object System.Windows.Forms.Button
    $btnBrowseOutput.Text = '参照...'
    $btnBrowseOutput.Font = $d.BaseFont
    $btnBrowseOutput.Location = New-Object System.Drawing.Point (672, 50)
    $btnBrowseOutput.Size = New-Object System.Drawing.Size (74, 25)
    $grpFiles.Controls.Add($btnBrowseOutput)

    $lblFileSummary = New-Object System.Windows.Forms.Label
    $lblFileSummary.Text = 'レポート (.txt) を「参照...」で選択するか、この画面へドラッグ＆ドロップしてください。'
    $lblFileSummary.Font = $d.SmallFont
    $lblFileSummary.ForeColor = $d.MutedText
    $lblFileSummary.Location = New-Object System.Drawing.Point (14, 80)
    $lblFileSummary.Size = New-Object System.Drawing.Size (810, 22)
    $grpFiles.Controls.Add($lblFileSummary)
    $d.LblFileSummary = $lblFileSummary

    # --- 2A. 出力するシートの選択 (左カラム) ---
    $grpSheets = New-Object System.Windows.Forms.GroupBox
    $grpSheets.Text = '2. 出力する内容（シート選択）'
    $grpSheets.Font = $d.BoldFont
    $grpSheets.Location = New-Object System.Drawing.Point (12, 122)
    $grpSheets.Size = New-Object System.Drawing.Size (408, 290)
    $grpSheets.BackColor = $d.CardBg
    $bodyPanel.Controls.Add($grpSheets)
    $d.GrpSheets = $grpSheets

    $btnSelectAllSheets = New-Object System.Windows.Forms.Button
    $btnSelectAllSheets.Text = 'すべて選択'
    $btnSelectAllSheets.Font = $d.SmallFont
    $btnSelectAllSheets.Location = New-Object System.Drawing.Point (12, 22)
    $btnSelectAllSheets.Size = New-Object System.Drawing.Size (84, 24)
    $grpSheets.Controls.Add($btnSelectAllSheets)

    $btnSelectMinimalSheets = New-Object System.Windows.Forms.Button
    $btnSelectMinimalSheets.Text = '最小構成'
    $btnSelectMinimalSheets.Font = $d.SmallFont
    $btnSelectMinimalSheets.Location = New-Object System.Drawing.Point (102, 22)
    $btnSelectMinimalSheets.Size = New-Object System.Drawing.Size (82, 24)
    $grpSheets.Controls.Add($btnSelectMinimalSheets)

    $btnClearAllSheets = New-Object System.Windows.Forms.Button
    $btnClearAllSheets.Text = 'すべて解除'
    $btnClearAllSheets.Font = $d.SmallFont
    $btnClearAllSheets.Location = New-Object System.Drawing.Point (190, 22)
    $btnClearAllSheets.Size = New-Object System.Drawing.Size (84, 24)
    $grpSheets.Controls.Add($btnClearAllSheets)

    $sheetCheckBoxes = [ordered]@{}
    $sheetY = 53
    foreach ($def in (Get-ExportSheetCatalog)) {
        $chk = New-Object System.Windows.Forms.CheckBox
        $chk.Text = $def.Name
        $chk.Font = $d.BaseFont
        $chk.Checked = [bool]$InitialOptions.IncludeSheets[$def.Key]
        $chk.Location = New-Object System.Drawing.Point (14, $sheetY)
        $chk.Size = New-Object System.Drawing.Size (384, 22)
        $chk.Tag = $def.Key
        $grpSheets.Controls.Add($chk)
        $sheetCheckBoxes[$def.Key] = $chk
        $sheetY += 25
    }
    $d.SheetCheckBoxes = $sheetCheckBoxes

    # --- 2B. ディレクトリ構造の階層設定 (右上カラム) ---
    $grpDepth = New-Object System.Windows.Forms.GroupBox
    $grpDepth.Text = '3. 階層の深さ設定（ディレクトリ構造シート）'
    $grpDepth.Font = $d.BoldFont
    $grpDepth.Location = New-Object System.Drawing.Point (428, 122)
    $grpDepth.Size = New-Object System.Drawing.Size (420, 122)
    $grpDepth.BackColor = $d.CardBg
    $bodyPanel.Controls.Add($grpDepth)
    $d.GrpDepth = $grpDepth

    $rbDepthUnlimited = New-Object System.Windows.Forms.RadioButton
    $rbDepthUnlimited.Text = '無制限（全階層）'
    $rbDepthUnlimited.Font = $d.BaseFont
    $rbDepthUnlimited.Location = New-Object System.Drawing.Point (14, 22)
    $rbDepthUnlimited.Size = New-Object System.Drawing.Size (142, 22)
    $rbDepthUnlimited.Checked = ([int]$InitialOptions.TreeMaxDepth -lt 0)
    $grpDepth.Controls.Add($rbDepthUnlimited)
    $d.RbDepthUnlimited = $rbDepthUnlimited

    $rbDepthLimit = New-Object System.Windows.Forms.RadioButton
    $rbDepthLimit.Text = '最大深さを制限:'
    $rbDepthLimit.Font = $d.BaseFont
    $rbDepthLimit.Location = New-Object System.Drawing.Point (162, 22)
    $rbDepthLimit.Size = New-Object System.Drawing.Size (126, 22)
    $rbDepthLimit.Checked = ([int]$InitialOptions.TreeMaxDepth -ge 0)
    $grpDepth.Controls.Add($rbDepthLimit)
    $d.RbDepthLimit = $rbDepthLimit

    $numMaxDepth = New-Object System.Windows.Forms.NumericUpDown
    $numMaxDepth.Font = $d.BaseFont
    $numMaxDepth.Minimum = 0
    $numMaxDepth.Maximum = 99
    $numMaxDepth.Value = $(if ([int]$InitialOptions.TreeMaxDepth -ge 0) { [int]$InitialOptions.TreeMaxDepth } else { 4 })
    $numMaxDepth.Enabled = $rbDepthLimit.Checked
    $numMaxDepth.Location = New-Object System.Drawing.Point (292, 21)
    $numMaxDepth.Size = New-Object System.Drawing.Size (62, 23)
    $grpDepth.Controls.Add($numMaxDepth)
    $d.NumMaxDepth = $numMaxDepth

    $lblDepthUnit = New-Object System.Windows.Forms.Label
    $lblDepthUnit.Text = '階層'
    $lblDepthUnit.Font = $d.BaseFont
    $lblDepthUnit.Location = New-Object System.Drawing.Point (358, 24)
    $lblDepthUnit.Size = New-Object System.Drawing.Size (44, 20)
    $grpDepth.Controls.Add($lblDepthUnit)

    $lblDepthHelp = New-Object System.Windows.Forms.Label
    $lblDepthHelp.Text = '目安: 0=ベース / 3=ECSサービス / 4=サービス直下（分析数値は全件から集計）'
    $lblDepthHelp.Font = $d.SmallFont
    $lblDepthHelp.ForeColor = $d.MutedText
    $lblDepthHelp.Location = New-Object System.Drawing.Point (14, 48)
    $lblDepthHelp.Size = New-Object System.Drawing.Size (398, 18)
    $grpDepth.Controls.Add($lblDepthHelp)

    $chkTreeDirsOnly = New-Object System.Windows.Forms.CheckBox
    $chkTreeDirsOnly.Text = 'ディレクトリのみ出力（ファイル行を除外して軽量化）'
    $chkTreeDirsOnly.Font = $d.BaseFont
    $chkTreeDirsOnly.Checked = [bool]$InitialOptions.TreeDirsOnly
    $chkTreeDirsOnly.Location = New-Object System.Drawing.Point (14, 70)
    $chkTreeDirsOnly.Size = New-Object System.Drawing.Size (396, 22)
    $grpDepth.Controls.Add($chkTreeDirsOnly)
    $d.ChkTreeDirsOnly = $chkTreeDirsOnly

    $lblDepthPreview = New-Object System.Windows.Forms.Label
    $lblDepthPreview.Text = 'ディレクトリ構造 出力対象: -'
    $lblDepthPreview.Font = $d.BoldFont
    $lblDepthPreview.ForeColor = $d.Navy
    $lblDepthPreview.Location = New-Object System.Drawing.Point (14, 96)
    $lblDepthPreview.Size = New-Object System.Drawing.Size (396, 20)
    $grpDepth.Controls.Add($lblDepthPreview)
    $d.LblDepthPreview = $lblDepthPreview

    # --- 2C. 特定工程のスキップ・高速化 (右下カラム) ---
    $grpSkip = New-Object System.Windows.Forms.GroupBox
    $grpSkip.Text = '4. 特定工程のスキップ・高速化'
    $grpSkip.Font = $d.BoldFont
    $grpSkip.Location = New-Object System.Drawing.Point (428, 250)
    $grpSkip.Size = New-Object System.Drawing.Size (420, 162)
    $grpSkip.BackColor = $d.CardBg
    $bodyPanel.Controls.Add($grpSkip)
    $d.GrpSkip = $grpSkip

    $chkSkipTree = New-Object System.Windows.Forms.CheckBox
    $chkSkipTree.Text = 'ディレクトリ構造の出力をスキップ'
    $chkSkipTree.Font = $d.BaseFont
    $chkSkipTree.Checked = (-not [bool]$InitialOptions.IncludeSheets['Tree'])
    $chkSkipTree.Location = New-Object System.Drawing.Point (14, 21)
    $chkSkipTree.Size = New-Object System.Drawing.Size (396, 21)
    $grpSkip.Controls.Add($chkSkipTree)
    $d.ChkSkipTree = $chkSkipTree

    $chkSkipDeleteTargets = New-Object System.Windows.Forms.CheckBox
    $chkSkipDeleteTargets.Text = '削除対象一覧の出力をスキップ（ファイル・ディレクトリ）'
    $chkSkipDeleteTargets.Font = $d.BaseFont
    $chkSkipDeleteTargets.Checked = ((-not [bool]$InitialOptions.IncludeSheets['DeleteFiles']) -and (-not [bool]$InitialOptions.IncludeSheets['DeleteDirs']))
    $chkSkipDeleteTargets.Location = New-Object System.Drawing.Point (14, 43)
    $chkSkipDeleteTargets.Size = New-Object System.Drawing.Size (396, 21)
    $grpSkip.Controls.Add($chkSkipDeleteTargets)
    $d.ChkSkipDeleteTargets = $chkSkipDeleteTargets

    $chkSkipAnalytics = New-Object System.Windows.Forms.CheckBox
    $chkSkipAnalytics.Text = '詳細分析の集計をスキップ（分析シートを除外）'
    $chkSkipAnalytics.Font = $d.BaseFont
    $chkSkipAnalytics.Checked = [bool]$InitialOptions.SkipAnalytics
    $chkSkipAnalytics.Location = New-Object System.Drawing.Point (14, 65)
    $chkSkipAnalytics.Size = New-Object System.Drawing.Size (396, 21)
    $grpSkip.Controls.Add($chkSkipAnalytics)
    $d.ChkSkipAnalytics = $chkSkipAnalytics

    $chkSkipPageSetup = New-Object System.Windows.Forms.CheckBox
    $chkSkipPageSetup.Text = '印刷設定（ページ設定）をスキップ（大幅高速化）'
    $chkSkipPageSetup.Font = $d.BaseFont
    $chkSkipPageSetup.Checked = [bool]$InitialOptions.SkipPageSetup
    $chkSkipPageSetup.Location = New-Object System.Drawing.Point (14, 87)
    $chkSkipPageSetup.Size = New-Object System.Drawing.Size (396, 21)
    $grpSkip.Controls.Add($chkSkipPageSetup)
    $d.ChkSkipPageSetup = $chkSkipPageSetup

    $chkSkipCondFmt = New-Object System.Windows.Forms.CheckBox
    $chkSkipCondFmt.Text = '条件付き書式・オートフィルタをスキップ（大量行向け）'
    $chkSkipCondFmt.Font = $d.BaseFont
    $chkSkipCondFmt.Checked = [bool]$InitialOptions.SkipConditionalFormatting
    $chkSkipCondFmt.Location = New-Object System.Drawing.Point (14, 109)
    $chkSkipCondFmt.Size = New-Object System.Drawing.Size (396, 21)
    $grpSkip.Controls.Add($chkSkipCondFmt)
    $d.ChkSkipCondFmt = $chkSkipCondFmt

    $lblPreset = New-Object System.Windows.Forms.Label
    $lblPreset.Text = 'プリセット:'
    $lblPreset.Font = $d.SmallFont
    $lblPreset.ForeColor = $d.MutedText
    $lblPreset.Location = New-Object System.Drawing.Point (14, 136)
    $lblPreset.Size = New-Object System.Drawing.Size (62, 18)
    $grpSkip.Controls.Add($lblPreset)

    $btnPresetStandard = New-Object System.Windows.Forms.Button
    $btnPresetStandard.Text = '標準 (全出力)'
    $btnPresetStandard.Font = $d.SmallFont
    $btnPresetStandard.Location = New-Object System.Drawing.Point (78, 132)
    $btnPresetStandard.Size = New-Object System.Drawing.Size (96, 24)
    $grpSkip.Controls.Add($btnPresetStandard)

    $btnPresetLight = New-Object System.Windows.Forms.Button
    $btnPresetLight.Text = '軽量 (深さ4)'
    $btnPresetLight.Font = $d.SmallFont
    $btnPresetLight.Location = New-Object System.Drawing.Point (180, 132)
    $btnPresetLight.Size = New-Object System.Drawing.Size (98, 24)
    $grpSkip.Controls.Add($btnPresetLight)

    $btnPresetFast = New-Object System.Windows.Forms.Button
    $btnPresetFast.Text = '最速 (構造スキップ)'
    $btnPresetFast.Font = $d.SmallFont
    $btnPresetFast.Location = New-Object System.Drawing.Point (284, 132)
    $btnPresetFast.Size = New-Object System.Drawing.Size (126, 24)
    $grpSkip.Controls.Add($btnPresetFast)

    # --- 5. 処理時間予定パネル ---
    $pnlEstimate = New-Object System.Windows.Forms.Panel
    $pnlEstimate.Location = New-Object System.Drawing.Point (12, 420)
    $pnlEstimate.Size = New-Object System.Drawing.Size ($contentW, 68)
    $pnlEstimate.BackColor = $d.NormalBannerBg
    $pnlEstimate.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $bodyPanel.Controls.Add($pnlEstimate)
    $d.PnlEstimate = $pnlEstimate

    $lblEstCaption = New-Object System.Windows.Forms.Label
    $lblEstCaption.Text = '処理時間予定:'
    $lblEstCaption.Font = $d.BoldFont
    $lblEstCaption.ForeColor = $d.Navy
    $lblEstCaption.Location = New-Object System.Drawing.Point (12, 10)
    $lblEstCaption.Size = New-Object System.Drawing.Size (96, 20)
    $pnlEstimate.Controls.Add($lblEstCaption)

    $lblEstDuration = New-Object System.Windows.Forms.Label
    $lblEstDuration.Text = '-'
    $lblEstDuration.Font = $d.BigEstFont
    $lblEstDuration.ForeColor = $d.Navy
    $lblEstDuration.Location = New-Object System.Drawing.Point (110, 6)
    $lblEstDuration.Size = New-Object System.Drawing.Size (180, 26)
    $pnlEstimate.Controls.Add($lblEstDuration)
    $d.LblEstDuration = $lblEstDuration

    $lblEstCounts = New-Object System.Windows.Forms.Label
    $lblEstCounts.Text = '出力シート: - / 対象行: -'
    $lblEstCounts.Font = $d.BaseFont
    $lblEstCounts.ForeColor = $d.TextColor
    $lblEstCounts.Location = New-Object System.Drawing.Point (296, 10)
    $lblEstCounts.Size = New-Object System.Drawing.Size (526, 20)
    $pnlEstimate.Controls.Add($lblEstCounts)
    $d.LblEstCounts = $lblEstCounts

    $lblEstAdvice = New-Object System.Windows.Forms.Label
    $lblEstAdvice.Text = 'レポートファイルを選択すると、階層数・行数と処理時間の目安を表示します。'
    $lblEstAdvice.Font = $d.SmallFont
    $lblEstAdvice.ForeColor = $d.TextColor
    $lblEstAdvice.Location = New-Object System.Drawing.Point (12, 36)
    $lblEstAdvice.Size = New-Object System.Drawing.Size (810, 28)
    $pnlEstimate.Controls.Add($lblEstAdvice)
    $d.LblEstAdvice = $lblEstAdvice

    # --- 6. 進捗・実行ログ ---
    $grpProgress = New-Object System.Windows.Forms.GroupBox
    $grpProgress.Text = '5. 進捗状況・実行ログ'
    $grpProgress.Font = $d.BoldFont
    $grpProgress.Location = New-Object System.Drawing.Point (12, 494)
    $grpProgress.Size = New-Object System.Drawing.Size ($contentW, 148)
    $grpProgress.BackColor = $d.CardBg
    $bodyPanel.Controls.Add($grpProgress)

    $progressBar = New-Object System.Windows.Forms.ProgressBar
    $progressBar.Minimum = 0
    $progressBar.Maximum = 100
    $progressBar.Value = 0
    $progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
    $progressBar.Location = New-Object System.Drawing.Point (12, 22)
    $progressBar.Size = New-Object System.Drawing.Size (748, 22)
    $grpProgress.Controls.Add($progressBar)
    $d.ProgressBar = $progressBar

    $lblPercent = New-Object System.Windows.Forms.Label
    $lblPercent.Text = '0%'
    $lblPercent.Font = $d.PctFont
    $lblPercent.ForeColor = $d.Navy
    $lblPercent.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
    $lblPercent.Location = New-Object System.Drawing.Point (764, 21)
    $lblPercent.Size = New-Object System.Drawing.Size (58, 24)
    $grpProgress.Controls.Add($lblPercent)
    $d.LblPercent = $lblPercent

    $lblStatus = New-Object System.Windows.Forms.Label
    $lblStatus.Text = '待機中'
    $lblStatus.Font = $d.BaseFont
    $lblStatus.ForeColor = $d.TextColor
    $lblStatus.Location = New-Object System.Drawing.Point (12, 48)
    $lblStatus.Size = New-Object System.Drawing.Size (810, 20)
    $grpProgress.Controls.Add($lblStatus)
    $d.LblStatus = $lblStatus

    $txtLog = New-Object System.Windows.Forms.TextBox
    $txtLog.Font = $d.SmallFont
    $txtLog.Multiline = $true
    $txtLog.ReadOnly = $true
    $txtLog.ScrollBars = [System.Windows.Forms.ScrollBars]::Vertical
    $txtLog.BackColor = [System.Drawing.Color]::FromArgb(0xFB, 0xFC, 0xFD)
    $txtLog.Location = New-Object System.Drawing.Point (12, 70)
    $txtLog.Size = New-Object System.Drawing.Size (812, 68)
    $grpProgress.Controls.Add($txtLog)
    $d.TxtLog = $txtLog

    $exportTimer = New-Object System.Windows.Forms.Timer
    $exportTimer.Interval = 100
    $d.ExportTimer = $exportTimer

    $scanTimer = New-Object System.Windows.Forms.Timer
    $scanTimer.Interval = 80
    $d.ScanTimer = $scanTimer

    # --- ヘルパー (すべて $d のみを参照し GetNewClosure() で束縛) ---
    $d.AppendLog = {
        param([string]$Line)
        if ([string]::IsNullOrEmpty($Line)) { return }
        if ($d.TxtLog.TextLength -gt 0) {
            $d.TxtLog.AppendText("`r`n" + $Line)
        }
        else {
            $d.TxtLog.AppendText($Line)
        }
        $d.TxtLog.SelectionStart = $d.TxtLog.TextLength
        $d.TxtLog.ScrollToCaret()
    }.GetNewClosure()

    $d.GetCurrentOptions = {
        $inc = @{}
        foreach ($key in @($d.SheetCheckBoxes.Keys)) {
            $inc[$key] = [bool]$d.SheetCheckBoxes[$key].Checked
        }
        $maxDepth = -1
        if ($d.RbDepthLimit.Checked) {
            $maxDepth = [int]$d.NumMaxDepth.Value
        }
        return (New-ExportOptions `
                -TreeMaxDepth $maxDepth `
                -TreeDirsOnly ([bool]$d.ChkTreeDirsOnly.Checked) `
                -SkipAnalytics ([bool]$d.ChkSkipAnalytics.Checked) `
                -SkipPageSetup ([bool]$d.ChkSkipPageSetup.Checked) `
                -SkipConditionalFormatting ([bool]$d.ChkSkipCondFmt.Checked) `
                -IncludeSheets $inc)
    }.GetNewClosure()

    $d.SetEditingEnabled = {
        param([bool]$Enabled)
        $d.GrpFiles.Enabled = $Enabled
        $d.GrpSheets.Enabled = $Enabled
        $d.GrpSkip.Enabled = $Enabled
        $d.GrpDepth.Enabled = ($Enabled -and $d.SheetCheckBoxes['Tree'].Checked)
        $d.BtnCancel.Enabled = (-not $Enabled)
    }.GetNewClosure()

    $d.SyncControlsFromState = {
        $treeEnabled = [bool]$d.SheetCheckBoxes['Tree'].Checked
        $d.ChkSkipTree.Checked = (-not $treeEnabled)
        $d.GrpDepth.Enabled = ((-not $d.State.IsRunning) -and $treeEnabled)
        $d.NumMaxDepth.Enabled = $d.RbDepthLimit.Checked

        $d.ChkSkipDeleteTargets.Checked = ((-not [bool]$d.SheetCheckBoxes['DeleteFiles'].Checked) -and (-not [bool]$d.SheetCheckBoxes['DeleteDirs'].Checked))

        if ($d.ChkSkipAnalytics.Checked) {
            $d.SheetCheckBoxes['Analysis'].Checked = $false
            $d.SheetCheckBoxes['Analysis'].Enabled = $false
        }
        else {
            $d.SheetCheckBoxes['Analysis'].Enabled = $true
        }
    }.GetNewClosure()

    $d.UpdateEstimateDisplay = {
        $options = & $d.GetCurrentOptions
        $preview = $d.State.Preview
        if ($null -eq $preview) {
            foreach ($def in (Get-ExportSheetCatalog)) {
                $d.SheetCheckBoxes[$def.Key].Text = $def.Name
            }
            $d.LblDepthPreview.Text = 'ディレクトリ構造 出力対象: -'
            $d.LblEstDuration.Text = '-'
            $d.LblEstDuration.ForeColor = $d.Navy
            $d.LblEstCounts.Text = '出力シート: - / 対象行: -'
            $d.PnlEstimate.BackColor = $d.NormalBannerBg
            if ($d.State.IsScanning) {
                $d.LblEstAdvice.Text = 'レポートファイルをスキャンして行数・階層数と予定時間を計算しています...'
                $d.LblEstAdvice.ForeColor = $d.Navy
            }
            else {
                $d.LblEstAdvice.Text = 'レポートファイルを選択すると、階層数・行数と処理時間の目安を表示します。'
                $d.LblEstAdvice.ForeColor = $d.TextColor
            }
            $d.BtnStart.Enabled = $false
            $d.State.LastEstimate = $null
            return
        }

        $est = Get-EstimatedExportDuration -Preview $preview -Options $options
        $d.State.LastEstimate = $est

        foreach ($def in (Get-ExportSheetCatalog)) {
            $se = $est.SheetEstimates[$def.Key]
            $labelText = $def.Name
            switch ($def.Key) {
                'Tree' {
                    $labelText = ('{0} ({1} 行 / {2})' -f $def.Name, $se.RowCount.ToString('#,##0'), $se.FormattedSeconds)
                }
                'DeleteFiles' {
                    $labelText = ('{0} ({1} 件 / {2})' -f $def.Name, $se.RowCount.ToString('#,##0'), $se.FormattedSeconds)
                }
                'DeleteDirs' {
                    $labelText = ('{0} ({1} 件 / {2})' -f $def.Name, $se.RowCount.ToString('#,##0'), $se.FormattedSeconds)
                }
                default {
                    $labelText = ('{0} ({1})' -f $def.Name, $se.FormattedSeconds)
                }
            }
            $d.SheetCheckBoxes[$def.Key].Text = $labelText
        }

        if (-not [bool]$options.IncludeSheets['Tree']) {
            $d.LblDepthPreview.Text = 'ディレクトリ構造 出力対象: スキップ設定（出力しません）'
            $d.LblDepthPreview.ForeColor = $d.MutedText
        }
        elseif ($preview.InventoryEntryCount -eq 0) {
            $d.LblDepthPreview.Text = 'ディレクトリ構造 出力対象: 0 行（元レポートに構造データなし）'
            $d.LblDepthPreview.ForeColor = $d.MutedText
        }
        else {
            $pctTree = Format-PercentText $est.TreeRowCount $preview.InventoryEntryCount
            $depthNote = ''
            if ($null -ne $preview.ReportMaxDepth) {
                $depthNote = " / 元レポート上限: 深さ $($preview.ReportMaxDepth)"
            }
            elseif ($preview.MaxObservedDepth -ge 0) {
                $depthNote = " / 最大深さ: $($preview.MaxObservedDepth)"
            }
            $d.LblDepthPreview.Text = ('出力対象: {0} / {1} 行 ({2}){3}' -f $est.TreeRowCount.ToString('#,##0'), $preview.InventoryEntryCount.ToString('#,##0'), $pctTree, $depthNote)
            $d.LblDepthPreview.ForeColor = $(if ($est.TreeRowCount -ge 30000) { $d.WarnColor } else { $d.Navy })
        }

        $d.LblEstDuration.Text = $est.FormattedDuration
        $d.LblEstCounts.Text = ('出力シート: {0} / 9 件  |  出力予定行数: 約 {1} 行' -f $est.EnabledSheetCount, $est.TotalWrittenRows.ToString('#,##0'))
        $d.LblEstAdvice.Text = $est.Recommendation
        switch ($est.Severity) {
            'Blocked' {
                $d.PnlEstimate.BackColor = $d.HeavyBannerBg
                $d.LblEstDuration.ForeColor = $d.WarnColor
                $d.LblEstAdvice.ForeColor = $d.WarnColor
            }
            'Heavy' {
                $d.PnlEstimate.BackColor = $d.HeavyBannerBg
                $d.LblEstDuration.ForeColor = $d.WarnColor
                $d.LblEstAdvice.ForeColor = $d.WarnColor
            }
            'Warning' {
                $d.PnlEstimate.BackColor = $d.WarnBannerBg
                $d.LblEstDuration.ForeColor = $d.AmberColor
                $d.LblEstAdvice.ForeColor = $d.AmberColor
            }
            default {
                $d.PnlEstimate.BackColor = $d.NormalBannerBg
                $d.LblEstDuration.ForeColor = $d.Navy
                $d.LblEstAdvice.ForeColor = $d.TextColor
            }
        }
        $d.BtnStart.Enabled = ((-not $d.State.IsRunning) -and (-not $d.State.IsScanning) -and ($est.Severity -ne 'Blocked') -and (-not [string]::IsNullOrWhiteSpace($d.TxtInput.Text)))
    }.GetNewClosure()

    $d.ApplyLoadedPreview = {
        param($PreviewObj)
        $d.State.Preview = $PreviewObj
        $d.State.IsScanning = $false
        $sizeText = Format-ByteSize $PreviewObj.FileSizeBytes
        $depthText = $(if ($PreviewObj.MaxObservedDepth -ge 0) { [string]$PreviewObj.MaxObservedDepth } else { '-' })
        $reportLimitText = $(if ($null -ne $PreviewObj.ReportMaxDepth) { " (元制限: $($PreviewObj.ReportMaxDepth))" } else { '' })
        $d.LblFileSummary.Text = ('サイズ: {0} / 総行数: {1} 行 / 構造行: {2} 行 (最大深さ: {3}{4}) / 削除ファイル: {5} 件 / 削除ディレクトリ: {6} 件' -f `
                $sizeText, `
                $PreviewObj.TotalLines.ToString('#,##0'), `
                $PreviewObj.InventoryEntryCount.ToString('#,##0'), `
                $depthText, `
                $reportLimitText, `
                $PreviewObj.DeleteFileCount.ToString('#,##0'), `
                $PreviewObj.DeleteDirCount.ToString('#,##0'))
        $d.LblFileSummary.ForeColor = $d.TextColor

        $d.State.SuppressEvents = $true
        try {
            if ($PreviewObj.MaxObservedDepth -ge 0) {
                $d.NumMaxDepth.Maximum = [Math]::Max(99, [int]$PreviewObj.MaxObservedDepth)
            }
            & $d.SyncControlsFromState
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
        if (-not $d.State.IsRunning) {
            $d.LblStatus.Text = '設定を確認して「Excel作成開始」を押してください。'
        }
    }.GetNewClosure()

    $d.DisposeScanWorker = {
        $d.ScanTimer.Stop()
        if ($null -ne $d.State.ScanPowerShell) {
            try { $d.State.ScanPowerShell.Dispose() } catch {}
            $d.State.ScanPowerShell = $null
        }
        if ($null -ne $d.State.ScanRunspace) {
            try { $d.State.ScanRunspace.Close() } catch {}
            try { $d.State.ScanRunspace.Dispose() } catch {}
            $d.State.ScanRunspace = $null
        }
        $d.State.ScanAsync = $null
    }.GetNewClosure()

    $d.LoadInputFile = {
        param(
            [string]$Path,
            [bool]$ForceSync = $false
        )
        & $d.DisposeScanWorker
        $d.State.ScanSeq++
        $seq = $d.State.ScanSeq
        $d.State.Preview = $null

        if ([string]::IsNullOrWhiteSpace($Path)) {
            $d.State.IsScanning = $false
            $d.LblFileSummary.Text = 'レポート (.txt) を「参照...」で選択するか、この画面へドラッグ＆ドロップしてください。'
            $d.LblFileSummary.ForeColor = $d.MutedText
            & $d.UpdateEstimateDisplay
            return
        }
        if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
            $d.State.IsScanning = $false
            $d.LblFileSummary.Text = "ファイルが見つかりません: $Path"
            $d.LblFileSummary.ForeColor = $d.WarnColor
            & $d.UpdateEstimateDisplay
            return
        }
        $fullPath = [System.IO.Path]::GetFullPath($Path)
        $d.State.SuppressEvents = $true
        try {
            $d.TxtInput.Text = $fullPath
            if (-not $d.State.OutputEditedManually -or [string]::IsNullOrWhiteSpace($d.TxtOutput.Text)) {
                $dir = [System.IO.Path]::GetDirectoryName($fullPath)
                $base = [System.IO.Path]::GetFileNameWithoutExtension($fullPath)
                $d.TxtOutput.Text = Join-Path $dir ($base + '.xlsx')
                $d.State.OutputEditedManually = $false
            }
        }
        finally {
            $d.State.SuppressEvents = $false
        }

        $fileInfo = New-Object System.IO.FileInfo $fullPath
        if ($ForceSync -or $fileInfo.Length -lt 2097152) {
            try {
                $preview = Get-CleanupReportPreview -Path $fullPath
                & $d.ApplyLoadedPreview $preview
            }
            catch {
                $d.State.IsScanning = $false
                $d.LblFileSummary.Text = 'ファイル読み込みエラー: ' + $_.Exception.Message
                $d.LblFileSummary.ForeColor = $d.WarnColor
                & $d.UpdateEstimateDisplay
            }
            return
        }

        # 大容量ファイルはバックグラウンド Runspace でスキャンし、UI を固めない
        $d.State.IsScanning = $true
        $d.State.ScanActiveSeq = $seq
        $d.State.ScanTargetPath = $fullPath
        $d.LblFileSummary.Text = ('大容量レポート ({0}) をスキャンしています...' -f (Format-ByteSize $fileInfo.Length))
        $d.LblFileSummary.ForeColor = $d.Navy
        & $d.UpdateEstimateDisplay

        $rs = [runspacefactory]::CreateRunspace()
        $rs.ApartmentState = [System.Threading.ApartmentState]::STA
        $rs.ThreadOptions = [System.Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
        $rs.Open()
        $ps = [powershell]::Create()
        $ps.Runspace = $rs
        [void]$ps.AddScript({
            param($ScriptPath, $TargetPath)
            Set-StrictMode -Version 2.0
            $ErrorActionPreference = 'Stop'
            . $ScriptPath
            return (Get-CleanupReportPreview -Path $TargetPath)
        }).AddArgument($d.ConverterScriptPath).AddArgument($fullPath)
        $d.State.ScanRunspace = $rs
        $d.State.ScanPowerShell = $ps
        $d.State.ScanAsync = $ps.BeginInvoke()
        $d.ScanTimer.Start()
    }.GetNewClosure()

    $scanTimer.Add_Tick({
        if ($null -eq $d.State.ScanAsync -or (-not $d.State.ScanAsync.IsCompleted)) {
            return
        }
        $seq = $d.State.ScanActiveSeq
        $ps = $d.State.ScanPowerShell
        $async = $d.State.ScanAsync
        $previewObj = $null
        $scanError = ''
        try {
            $res = $ps.EndInvoke($async)
            if ($null -ne $res -and $res.Count -gt 0) {
                $previewObj = $res[$res.Count - 1]
            }
            if ($ps.HadErrors -and $ps.Streams.Error.Count -gt 0) {
                $scanError = [string]$ps.Streams.Error[0].Exception.Message
            }
        }
        catch {
            $scanError = [string]$_.Exception.Message
        }
        finally {
            & $d.DisposeScanWorker
        }
        if ($seq -ne $d.State.ScanSeq) {
            return
        }
        if (-not [string]::IsNullOrEmpty($scanError) -or $null -eq $previewObj) {
            $d.State.IsScanning = $false
            $d.LblFileSummary.Text = 'スキャン失敗: ' + $(if ($scanError) { $scanError } else { 'レポートを読み取れませんでした。' })
            $d.LblFileSummary.ForeColor = $d.WarnColor
            & $d.UpdateEstimateDisplay
            return
        }
        & $d.ApplyLoadedPreview $previewObj
    }.GetNewClosure())

    $d.DisposeExportWorker = {
        $d.ExportTimer.Stop()
        if ($null -ne $d.State.ExportPowerShell) {
            try {
                if ($null -ne $d.State.ExportAsync -and $d.State.ExportAsync.IsCompleted) {
                    [void]$d.State.ExportPowerShell.EndInvoke($d.State.ExportAsync)
                }
            }
            catch {}
            try { $d.State.ExportPowerShell.Dispose() } catch {}
            $d.State.ExportPowerShell = $null
        }
        if ($null -ne $d.State.ExportRunspace) {
            try { $d.State.ExportRunspace.Close() } catch {}
            try { $d.State.ExportRunspace.Dispose() } catch {}
            $d.State.ExportRunspace = $null
        }
        $d.State.ExportAsync = $null
    }.GetNewClosure()

    $d.StartExport = {
        if ($d.State.IsRunning -or $d.State.IsScanning) {
            return
        }
        $inputPath = $d.TxtInput.Text.Trim()
        $outputPath = $d.TxtOutput.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($inputPath) -or -not (Test-Path -LiteralPath $inputPath -PathType Leaf)) {
            if (-not $d.State.SuppressMessageBoxes) {
                [System.Windows.Forms.MessageBox]::Show($d.Form, '有効な入力レポートファイル (.txt) を指定してください。', '入力エラー', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
            }
            return
        }
        if ([string]::IsNullOrWhiteSpace($outputPath)) {
            $dir = [System.IO.Path]::GetDirectoryName([System.IO.Path]::GetFullPath($inputPath))
            $base = [System.IO.Path]::GetFileNameWithoutExtension($inputPath)
            $outputPath = Join-Path $dir ($base + '.xlsx')
            $d.TxtOutput.Text = $outputPath
        }
        $options = & $d.GetCurrentOptions
        if ($null -ne $d.State.LastEstimate -and $d.State.LastEstimate.Severity -eq 'Blocked') {
            if (-not $d.State.SuppressMessageBoxes) {
                [System.Windows.Forms.MessageBox]::Show($d.Form, $d.State.LastEstimate.Recommendation, '出力設定の確認', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
            }
            return
        }

        $d.State.IsRunning = $true
        $d.BtnStart.Enabled = $false
        $d.BtnOpenExcel.Enabled = $false
        $d.BtnOpenFolder.Enabled = $false
        & $d.SetEditingEnabled $false
        $d.ProgressBar.Value = 0
        $d.LblPercent.Text = '0%'
        $d.LblStatus.ForeColor = $d.Navy
        $d.LblStatus.Text = '処理を開始しています...'
        $d.TxtLog.Clear()
        & $d.AppendLog ('[{0}] Excel変換を開始します。予定時間: {1}' -f (Get-Date -Format 'HH:mm:ss'), $(if ($null -ne $d.State.LastEstimate) { $d.State.LastEstimate.FormattedDuration } else { '-' }))

        $syncState = [hashtable]::Synchronized(@{
                Percent         = 0
                Status          = '処理を開始しています...'
                CancelRequested = $false
                Completed       = $false
                Cancelled       = $false
                Succeeded       = $false
                OutputFile      = ''
                ErrorMessage    = ''
                Logs            = [System.Collections.Queue]::Synchronized((New-Object System.Collections.Queue))
            })
        $d.State.ExportSyncState = $syncState
        $d.State.ExportEstSeconds = $(if ($null -ne $d.State.LastEstimate) { [double]$d.State.LastEstimate.TotalSeconds } else { 15.0 })
        $d.State.ExportStopwatch = [System.Diagnostics.Stopwatch]::StartNew()

        $rs = [runspacefactory]::CreateRunspace()
        $rs.ApartmentState = [System.Threading.ApartmentState]::STA
        $rs.ThreadOptions = [System.Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
        $rs.Open()
        $ps = [powershell]::Create()
        $ps.Runspace = $rs
        [void]$ps.AddScript({
            param($ScriptPath, $InFile, $OutFile, $ExportOpts, $Sync)
            Set-StrictMode -Version 2.0
            $ErrorActionPreference = 'Stop'
            try {
                . $ScriptPath
                $written = Export-CleanupReportToExcel -InputFile $InFile -OutputFile $OutFile -Options $ExportOpts -ProgressState $Sync
                $Sync['OutputFile'] = [string]$written
                $Sync['Percent'] = 100
                $Sync['Succeeded'] = $true
            }
            catch [System.OperationCanceledException] {
                $Sync['Cancelled'] = $true
                $Sync['Status'] = '処理を中止しました。'
                $Sync['Logs'].Enqueue(('[{0}] ユーザーにより処理が中止されました。' -f (Get-Date -Format 'HH:mm:ss')))
            }
            catch {
                $Sync['ErrorMessage'] = [string]$_.Exception.Message
                $Sync['Status'] = 'エラーが発生しました。'
                $Sync['Logs'].Enqueue(('[{0}] [ERROR] {1}' -f (Get-Date -Format 'HH:mm:ss'), $_.Exception.Message))
            }
            finally {
                $Sync['Completed'] = $true
            }
        }).AddArgument($d.ConverterScriptPath).AddArgument($inputPath).AddArgument($outputPath).AddArgument($options).AddArgument($syncState)

        $d.State.ExportRunspace = $rs
        $d.State.ExportPowerShell = $ps
        $d.State.ExportAsync = $ps.BeginInvoke()
        $d.ExportTimer.Start()
    }.GetNewClosure()

    $exportTimer.Add_Tick({
        $sync = $d.State.ExportSyncState
        if ($null -eq $sync) { return }
        $logs = $sync['Logs']
        while ($logs.Count -gt 0) {
            try {
                $line = [string]$logs.Dequeue()
                & $d.AppendLog $line
            }
            catch {
                break
            }
        }
        $pct = [Math]::Min(100, [Math]::Max(0, [int]$sync['Percent']))
        $d.ProgressBar.Value = $pct
        $d.LblPercent.Text = ('{0}%' -f $pct)

        $elapsed = $d.State.ExportStopwatch.Elapsed
        $elapsedText = Format-ElapsedClock -Elapsed $elapsed
        if (-not [bool]$sync['Completed']) {
            $etaText = ''
            if ($pct -ge 5 -and $pct -lt 100 -and $elapsed.TotalSeconds -ge 1.0) {
                $rateRem = ($elapsed.TotalSeconds * (100 - $pct)) / [double]$pct
                $estRem = [Math]::Max(0.0, $d.State.ExportEstSeconds - $elapsed.TotalSeconds)
                $weight = [Math]::Min(1.0, [double]$pct / 40.0)
                $blended = ($rateRem * $weight) + ($estRem * (1.0 - $weight))
                $etaText = ' / 残り目安 ' + (Format-DurationJa -Seconds $blended)
            }
            $d.LblStatus.Text = ('{0}  （経過 {1}{2}）' -f [string]$sync['Status'], $elapsedText, $etaText)
            return
        }

        $d.State.ExportStopwatch.Stop()
        & $d.DisposeExportWorker
        $d.State.IsRunning = $false
        & $d.SetEditingEnabled $true

        if ([bool]$sync['Succeeded']) {
            $d.ProgressBar.Value = 100
            $d.LblPercent.Text = '100%'
            $d.State.LastWrittenFile = [string]$sync['OutputFile']
            $d.State.AnySucceeded = $true
            $d.LblStatus.ForeColor = $d.Navy
            $d.LblStatus.Text = ('完了しました（所要 {0}）: {1}' -f $elapsedText, $d.State.LastWrittenFile)
            $d.BtnOpenExcel.Enabled = (Test-Path -LiteralPath $d.State.LastWrittenFile -PathType Leaf)
            $d.BtnOpenFolder.Enabled = $d.BtnOpenExcel.Enabled
        }
        elseif ([bool]$sync['Cancelled']) {
            $d.LblStatus.ForeColor = $d.AmberColor
            $d.LblStatus.Text = ('処理を中止しました（経過 {0}）。設定を変更して再実行できます。' -f $elapsedText)
        }
        else {
            $errMsg = [string]$sync['ErrorMessage']
            $d.LblStatus.ForeColor = $d.WarnColor
            $d.LblStatus.Text = 'エラー: ' + $errMsg
            if (-not $d.State.SuppressMessageBoxes) {
                [System.Windows.Forms.MessageBox]::Show($d.Form, $errMsg, '変換エラー', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
            }
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    # --- イベントハンドラ ---
    $btnBrowseInput.Add_Click({
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Title = 'ログクリーンアップのレポートを選択'
        $dlg.Filter = 'テキスト (*.txt)|*.txt|すべてのファイル (*.*)|*.*'
        $dlg.CheckFileExists = $true
        $dlg.Multiselect = $false
        if (-not [string]::IsNullOrWhiteSpace($d.TxtInput.Text)) {
            $existingDir = [System.IO.Path]::GetDirectoryName($d.TxtInput.Text)
            if (-not [string]::IsNullOrWhiteSpace($existingDir) -and (Test-Path -LiteralPath $existingDir)) {
                $dlg.InitialDirectory = $existingDir
            }
        }
        elseif (-not [string]::IsNullOrWhiteSpace($d.ConverterRoot) -and (Test-Path -LiteralPath $d.ConverterRoot)) {
            $dlg.InitialDirectory = $d.ConverterRoot
        }
        try {
            if ($dlg.ShowDialog($d.Form) -eq [System.Windows.Forms.DialogResult]::OK) {
                $d.State.OutputEditedManually = $false
                & $d.LoadInputFile $dlg.FileName $false
            }
        }
        finally {
            $dlg.Dispose()
        }
    }.GetNewClosure())

    $btnReload.Add_Click({
        if (-not [string]::IsNullOrWhiteSpace($d.TxtInput.Text)) {
            & $d.LoadInputFile $d.TxtInput.Text.Trim() $false
        }
    }.GetNewClosure())

    $btnBrowseOutput.Add_Click({
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        $dlg.Title = 'Excel ファイルの保存先を指定'
        $dlg.Filter = 'Excel ブック (*.xlsx)|*.xlsx'
        $dlg.DefaultExt = 'xlsx'
        $dlg.OverwritePrompt = $true
        if (-not [string]::IsNullOrWhiteSpace($d.TxtOutput.Text)) {
            $outDir = [System.IO.Path]::GetDirectoryName($d.TxtOutput.Text)
            if (-not [string]::IsNullOrWhiteSpace($outDir) -and (Test-Path -LiteralPath $outDir)) {
                $dlg.InitialDirectory = $outDir
            }
            $dlg.FileName = [System.IO.Path]::GetFileName($d.TxtOutput.Text)
        }
        try {
            if ($dlg.ShowDialog($d.Form) -eq [System.Windows.Forms.DialogResult]::OK) {
                $d.State.SuppressEvents = $true
                try {
                    $d.TxtOutput.Text = $dlg.FileName
                    $d.State.OutputEditedManually = $true
                }
                finally {
                    $d.State.SuppressEvents = $false
                }
            }
        }
        finally {
            $dlg.Dispose()
        }
    }.GetNewClosure())

    $txtOutput.Add_TextChanged({
        if ($d.State.SuppressEvents) { return }
        $d.State.OutputEditedManually = $true
    }.GetNewClosure())

    $form.Add_DragEnter({
        param($sender, $e)
        if (-not $d.State.IsRunning -and $e.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) {
            $e.Effect = [System.Windows.Forms.DragDropEffects]::Copy
        }
        else {
            $e.Effect = [System.Windows.Forms.DragDropEffects]::None
        }
    }.GetNewClosure())

    $form.Add_DragDrop({
        param($sender, $e)
        if ($d.State.IsRunning) { return }
        $files = $e.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop)
        if ($null -ne $files -and $files.Length -gt 0) {
            $d.State.OutputEditedManually = $false
            & $d.LoadInputFile ([string]$files[0]) $false
        }
    }.GetNewClosure())

    foreach ($key in @($sheetCheckBoxes.Keys)) {
        $sheetCheckBoxes[$key].Add_CheckedChanged({
            if ($d.State.SuppressEvents) { return }
            $d.State.SuppressEvents = $true
            try {
                & $d.SyncControlsFromState
            }
            finally {
                $d.State.SuppressEvents = $false
            }
            & $d.UpdateEstimateDisplay
        }.GetNewClosure())
    }

    $btnSelectAllSheets.Add_Click({
        $d.State.SuppressEvents = $true
        try {
            $d.ChkSkipAnalytics.Checked = $false
            foreach ($key in @($d.SheetCheckBoxes.Keys)) {
                $d.SheetCheckBoxes[$key].Checked = $true
            }
            & $d.SyncControlsFromState
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $btnSelectMinimalSheets.Add_Click({
        $d.State.SuppressEvents = $true
        try {
            foreach ($key in @($d.SheetCheckBoxes.Keys)) {
                $d.SheetCheckBoxes[$key].Checked = ($key -eq 'Overview' -or $key -eq 'Services' -or $key -eq 'Disk' -or $key -eq 'Result')
            }
            & $d.SyncControlsFromState
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $btnClearAllSheets.Add_Click({
        $d.State.SuppressEvents = $true
        try {
            foreach ($key in @($d.SheetCheckBoxes.Keys)) {
                $d.SheetCheckBoxes[$key].Checked = $false
            }
            & $d.SyncControlsFromState
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $rbDepthUnlimited.Add_CheckedChanged({
        if ($d.State.SuppressEvents) { return }
        $d.State.SuppressEvents = $true
        try {
            $d.NumMaxDepth.Enabled = $d.RbDepthLimit.Checked
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $rbDepthLimit.Add_CheckedChanged({
        if ($d.State.SuppressEvents) { return }
        $d.State.SuppressEvents = $true
        try {
            $d.NumMaxDepth.Enabled = $d.RbDepthLimit.Checked
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $numMaxDepth.Add_ValueChanged({
        if ($d.State.SuppressEvents) { return }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $chkTreeDirsOnly.Add_CheckedChanged({
        if ($d.State.SuppressEvents) { return }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $chkSkipTree.Add_CheckedChanged({
        if ($d.State.SuppressEvents) { return }
        $d.State.SuppressEvents = $true
        try {
            $d.SheetCheckBoxes['Tree'].Checked = (-not $d.ChkSkipTree.Checked)
            & $d.SyncControlsFromState
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $chkSkipDeleteTargets.Add_CheckedChanged({
        if ($d.State.SuppressEvents) { return }
        $d.State.SuppressEvents = $true
        try {
            $includeTargets = (-not $d.ChkSkipDeleteTargets.Checked)
            $d.SheetCheckBoxes['DeleteFiles'].Checked = $includeTargets
            $d.SheetCheckBoxes['DeleteDirs'].Checked = $includeTargets
            & $d.SyncControlsFromState
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $chkSkipAnalytics.Add_CheckedChanged({
        if ($d.State.SuppressEvents) { return }
        $d.State.SuppressEvents = $true
        try {
            if (-not $d.ChkSkipAnalytics.Checked) {
                $d.SheetCheckBoxes['Analysis'].Enabled = $true
                $d.SheetCheckBoxes['Analysis'].Checked = $true
            }
            & $d.SyncControlsFromState
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $chkSkipPageSetup.Add_CheckedChanged({
        if ($d.State.SuppressEvents) { return }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $chkSkipCondFmt.Add_CheckedChanged({
        if ($d.State.SuppressEvents) { return }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $btnPresetStandard.Add_Click({
        $d.State.SuppressEvents = $true
        try {
            foreach ($key in @($d.SheetCheckBoxes.Keys)) {
                $d.SheetCheckBoxes[$key].Checked = $true
            }
            $d.RbDepthUnlimited.Checked = $true
            $d.ChkTreeDirsOnly.Checked = $false
            $d.ChkSkipAnalytics.Checked = $false
            $d.ChkSkipPageSetup.Checked = $false
            $d.ChkSkipCondFmt.Checked = $false
            & $d.SyncControlsFromState
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $btnPresetLight.Add_Click({
        $d.State.SuppressEvents = $true
        try {
            foreach ($key in @($d.SheetCheckBoxes.Keys)) {
                $d.SheetCheckBoxes[$key].Checked = $true
            }
            $d.RbDepthLimit.Checked = $true
            $d.NumMaxDepth.Value = [Math]::Min([int]$d.NumMaxDepth.Maximum, 4)
            $d.ChkTreeDirsOnly.Checked = $false
            $d.ChkSkipAnalytics.Checked = $false
            $d.ChkSkipPageSetup.Checked = $true
            $d.ChkSkipCondFmt.Checked = $false
            & $d.SyncControlsFromState
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $btnPresetFast.Add_Click({
        $d.State.SuppressEvents = $true
        try {
            foreach ($key in @($d.SheetCheckBoxes.Keys)) {
                $d.SheetCheckBoxes[$key].Checked = ($key -ne 'Tree' -and $key -ne 'Analysis')
            }
            $d.ChkSkipAnalytics.Checked = $true
            $d.ChkSkipPageSetup.Checked = $true
            $d.ChkSkipCondFmt.Checked = $true
            & $d.SyncControlsFromState
        }
        finally {
            $d.State.SuppressEvents = $false
        }
        & $d.UpdateEstimateDisplay
    }.GetNewClosure())

    $btnStart.Add_Click({
        & $d.StartExport
    }.GetNewClosure())

    $btnCancel.Add_Click({
        if ($d.State.IsRunning -and $null -ne $d.State.ExportSyncState) {
            $d.State.ExportSyncState['CancelRequested'] = $true
            $d.BtnCancel.Enabled = $false
            $d.LblStatus.ForeColor = $d.AmberColor
            $d.LblStatus.Text = '中止を要求しています... (Excel を安全に終了中)'
            & $d.AppendLog ('[{0}] 中止要求を受け付けました。安全に終了しています...' -f (Get-Date -Format 'HH:mm:ss'))
        }
    }.GetNewClosure())

    $btnOpenExcel.Add_Click({
        if (-not [string]::IsNullOrWhiteSpace($d.State.LastWrittenFile) -and (Test-Path -LiteralPath $d.State.LastWrittenFile -PathType Leaf)) {
            try {
                Start-Process -FilePath $d.State.LastWrittenFile
            }
            catch {
                if (-not $d.State.SuppressMessageBoxes) {
                    [System.Windows.Forms.MessageBox]::Show($d.Form, ('ファイルを開けませんでした: ' + $_.Exception.Message), 'エラー', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
                }
            }
        }
    }.GetNewClosure())

    $btnOpenFolder.Add_Click({
        if (-not [string]::IsNullOrWhiteSpace($d.State.LastWrittenFile) -and (Test-Path -LiteralPath $d.State.LastWrittenFile -PathType Leaf)) {
            try {
                Start-Process -FilePath 'explorer.exe' -ArgumentList ('/select,"{0}"' -f $d.State.LastWrittenFile)
            }
            catch {
            }
        }
    }.GetNewClosure())

    $btnClose.Add_Click({
        $d.Form.Close()
    }.GetNewClosure())

    $form.Add_FormClosing({
        param($sender, $e)
        if ($d.State.IsRunning -and $null -ne $d.State.ExportSyncState) {
            if (-not $d.State.SuppressMessageBoxes) {
                $ans = [System.Windows.Forms.MessageBox]::Show(
                    $d.Form,
                    '現在 Excel ファイルを作成中です。処理を中止して閉じますか？',
                    '確認',
                    [System.Windows.Forms.MessageBoxButtons]::YesNo,
                    [System.Windows.Forms.MessageBoxIcon]::Question
                )
                if ($ans -ne [System.Windows.Forms.DialogResult]::Yes) {
                    $e.Cancel = $true
                    return
                }
            }
            $d.State.ExportSyncState['CancelRequested'] = $true
            $waitSw = [System.Diagnostics.Stopwatch]::StartNew()
            while (-not [bool]$d.State.ExportSyncState['Completed'] -and $waitSw.ElapsedMilliseconds -lt 10000) {
                [System.Windows.Forms.Application]::DoEvents()
                Start-Sleep -Milliseconds 50
            }
            & $d.DisposeExportWorker
            $d.State.IsRunning = $false
        }
        & $d.DisposeScanWorker
    }.GetNewClosure())

    # --- 初期値の反映 ---
    $d.State.SuppressEvents = $true
    try {
        if (-not [string]::IsNullOrWhiteSpace($InitialOutputFile)) {
            $d.TxtOutput.Text = $InitialOutputFile
        }
        & $d.SyncControlsFromState
    }
    finally {
        $d.State.SuppressEvents = $false
    }
    if (-not [string]::IsNullOrWhiteSpace($InitialInputFile)) {
        & $d.LoadInputFile $InitialInputFile $true
    }
    else {
        & $d.UpdateEstimateDisplay
    }

    $disposeAll = {
        & $d.DisposeExportWorker
        & $d.DisposeScanWorker
        $d.ExportTimer.Dispose()
        $d.ScanTimer.Dispose()
        $d.Form.Dispose()
        $d.BaseFont.Dispose()
        $d.BoldFont.Dispose()
        $d.SmallFont.Dispose()
        $d.TitleFont.Dispose()
        $d.BigEstFont.Dispose()
        $d.PctFont.Dispose()
    }.GetNewClosure()

    return [pscustomobject]@{
        Form        = $form
        State       = $d.State
        Controls    = [pscustomobject]@{
            InputBox              = $txtInput
            OutputBox             = $txtOutput
            FileSummaryLabel      = $lblFileSummary
            SheetCheckBoxes       = $sheetCheckBoxes
            DepthUnlimitedRadio   = $rbDepthUnlimited
            DepthLimitRadio       = $rbDepthLimit
            MaxDepthNumeric       = $numMaxDepth
            TreeDirsOnlyCheckBox  = $chkTreeDirsOnly
            DepthPreviewLabel     = $lblDepthPreview
            SkipTreeCheckBox      = $chkSkipTree
            SkipDeleteTargetsBox  = $chkSkipDeleteTargets
            SkipAnalyticsCheckBox = $chkSkipAnalytics
            SkipPageSetupCheckBox = $chkSkipPageSetup
            SkipCondFmtCheckBox   = $chkSkipCondFmt
            PresetStandardButton  = $btnPresetStandard
            PresetLightButton     = $btnPresetLight
            PresetFastButton      = $btnPresetFast
            SelectAllButton       = $btnSelectAllSheets
            SelectMinimalButton   = $btnSelectMinimalSheets
            ClearAllButton        = $btnClearAllSheets
            EstDurationLabel      = $lblEstDuration
            EstCountsLabel        = $lblEstCounts
            EstAdviceLabel        = $lblEstAdvice
            ProgressBar           = $progressBar
            PercentLabel          = $lblPercent
            StatusLabel           = $lblStatus
            LogTextBox            = $txtLog
            StartButton           = $btnStart
            CancelButton          = $btnCancel
            OpenExcelButton       = $btnOpenExcel
            OpenFolderButton      = $btnOpenFolder
            CloseButton           = $btnClose
        }
        GetOptions  = $d.GetCurrentOptions
        LoadFile    = $d.LoadInputFile
        StartExport = $d.StartExport
        Dispose     = $disposeAll
    }
}

function Show-CleanupReportDialog {
    param(
        [string]$InitialInputFile = '',
        [string]$InitialOutputFile = '',
        $InitialOptions = $null
    )
    Add-Type -AssemblyName System.Windows.Forms
    $apartment = [System.Threading.Thread]::CurrentThread.GetApartmentState()
    if ($apartment -ne [System.Threading.ApartmentState]::STA) {
        throw '設定ダイアログを開けません。PowerShell を -Sta 付きで起動するか、Convert-CleanupReportToExcel.bat を使用してください。'
    }
    $ctx = New-CleanupReportDialog -InitialInputFile $InitialInputFile -InitialOutputFile $InitialOutputFile -InitialOptions $InitialOptions
    try {
        [void]$ctx.Form.ShowDialog()
        return [pscustomobject]@{
            Succeeded  = [bool]$ctx.State.AnySucceeded
            OutputFile = [string]$ctx.State.LastWrittenFile
        }
    }
    finally {
        & $ctx.Dispose
    }
}

function Show-CleanupExcelUsage {
    Write-Host @'
使用方法:
  Convert-CleanupReportToExcel.bat
  Convert-CleanupReportToExcel.bat <レポート.txt>
  Convert-CleanupReportToExcel.bat -NoDialog <レポート.txt>
  powershell.exe -NoProfile -Sta -ExecutionPolicy Bypass -File .\Convert-CleanupReportToExcel.ps1 -ShowDialog [-InputFile <レポート.txt>]
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Convert-CleanupReportToExcel.ps1 -InputFile <レポート.txt> [-OutputFile <出力.xlsx>] [-TreeMaxDepth <N>] [-TreeDirsOnly] [-SkipTreeSheet] [-SkipDeleteTargetSheets] [-SkipAnalytics] [-SkipPageSetup] [-SkipConditionalFormatting] [-SkipSheets <シート名,...>]

bat をダブルクリック（またはテキストファイルを bat にドロップ）すると設定・進捗ダイアログが開き、
階層の深さ、処理時間予定、出力シート、スキップ工程を設定してから Excel ブックを作成できます。
ダイアログを使わずバッチ変換する場合は -NoDialog（または NO_DIALOG=1）を指定してください。
Tera Term からの受信は、同じフォルダの Fetch-CleanupReport.ttl を使います。
'@
}

if ($MyInvocation.InvocationName -ne '.') {
    Set-StrictMode -Version 2.0
    $ErrorActionPreference = 'Stop'
    try {
        $exportOptions = New-ExportOptions `
            -TreeMaxDepth $TreeMaxDepth `
            -TreeDirsOnly ([bool]$TreeDirsOnly) `
            -SkipTreeSheet ([bool]$SkipTreeSheet) `
            -SkipDeleteTargetSheets ([bool]$SkipDeleteTargetSheets) `
            -SkipAnalytics ([bool]$SkipAnalytics) `
            -SkipPageSetup ([bool]$SkipPageSetup) `
            -SkipConditionalFormatting ([bool]$SkipConditionalFormatting) `
            -SkipSheets $SkipSheets

        if ($ShowDialog -or $PickFile) {
            $dialogResult = Show-CleanupReportDialog -InitialInputFile $InputFile -InitialOutputFile $OutputFile -InitialOptions $exportOptions
            if ($dialogResult.Succeeded) {
                if (-not [string]::IsNullOrWhiteSpace($dialogResult.OutputFile)) {
                    Write-Output $dialogResult.OutputFile
                }
                exit 0
            }
            exit 2
        }
        if ([string]::IsNullOrWhiteSpace($InputFile)) {
            Show-CleanupExcelUsage
            exit 2
        }
        if ($ParseOnly) {
            $parsed = ConvertFrom-CleanupReportText -Text (Read-Utf8TextFile -Path $InputFile) -SkipAnalytics:([bool]$SkipAnalytics)
            Write-Output ('サービス行: {0}' -f $parsed.InventoryServices.Count)
            Write-Output ('構造行: {0}' -f $parsed.InventoryEntries.Count)
            Write-Output ('削除対象ファイル: {0}' -f $parsed.DeleteFiles.Count)
            Write-Output ('削除対象ディレクトリ: {0}' -f $parsed.DeleteDirs.Count)
            Write-Output ('警告: {0}' -f @($parsed.Warnings).Count)
            exit 0
        }
        $written = Export-CleanupReportToExcel -InputFile $InputFile -OutputFile $OutputFile -Options $exportOptions
        Write-ConvertProgress -Message '完了しました。' -Percent 100
        Write-Output $written
        exit 0
    }
    catch [System.OperationCanceledException] {
        Write-Host '処理を中止しました。'
        exit 2
    }
    catch {
        [Console]::Error.WriteLine('[ERROR] ' + $_.Exception.Message)
        exit 1
    }
}
