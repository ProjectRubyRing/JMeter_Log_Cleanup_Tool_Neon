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
  入力ファイルが省略されたとき、ファイル選択ダイアログを開きます。
  Convert-CleanupReportToExcel.bat のダブルクリックで使います。

.EXAMPLE
  .\Convert-CleanupReportToExcel.bat

.EXAMPLE
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Convert-CleanupReportToExcel.ps1 -InputFile .\delete_target_list.txt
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
    [switch]$PickFile
)

$script:ConverterRoot = $PSScriptRoot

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

function Write-ConvertProgress {
    param([string]$Message)
    Write-Host ('[{0}] {1}' -f (Get-Date -Format 'HH:mm:ss'), $Message)
}

function ConvertFrom-CleanupReportText {
    param([string]$Text, [switch]$ShowProgress)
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
    if ($ShowProgress) {
        Write-ConvertProgress ('レポートを解析しています... (全 {0} 行)' -f $lineTotal)
    }
    foreach ($line in $lines) {
        $lineNo++
        if ($ShowProgress -and $lineNo -ge $nextReport) {
            Write-ConvertProgress ('  解析中: {0} / {1} 行 ({2}%)' -f $lineNo, $lineTotal, [int](100 * $lineNo / $lineTotal))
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
    if ($ShowProgress) { Write-ConvertProgress '解析完了。集計・分析を行っています...' }
    $depthLimit = Get-InventoryDepthLimit $report
    if ($null -ne $depthLimit) {
        [void]$report.ParseNotes.Add("構造一覧の行は深さ $depthLimit までです。ディレクトリサイズは配下のファイルとシンボリックリンクの見かけサイズの合計ですが、構造に基づく件数、削除見込のサイズ、保持の内訳、ファイルの上位・年齢の分析は、深さ $depthLimit までの行だけが対象です。削除対象一覧は深さ制限されていません。")
    }
    Add-CleanupWarnings -Report $report
    $report.Analytics = Get-CleanupAnalytics -Report $report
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

function Write-CellMatrix {
    param(
        $Sheet,
        [int]$StartRow,
        [int]$StartColumn,
        $Matrix
    )
    $rowCount = $Matrix.GetLength(0)
    $columnCount = $Matrix.GetLength(1)
    if ($rowCount -le 0 -or $columnCount -le 0) {
        return
    }
    # PowerShell 5.1 では配列要素を COM の Value2 へ直接代入すると型変換に失敗する
    for ($row = 0; $row -lt $rowCount; $row++) {
        for ($column = 0; $column -lt $columnCount; $column++) {
            $value = $Matrix[$row, $column]
            $cell = $Sheet.Cells.Item(($StartRow + $row), ($StartColumn + $column))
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
        [int]$TabColor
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
        [string]$PrintTitle
    )
    $columnCount = $Headers.Count
    $Sheet.Cells.Font.Name = $script:FontName
    $Sheet.Cells.Font.Size = 10
    $Sheet.Cells.Font.Color = $script:ColorText

    $headerMatrix = New-Object 'object[,]' 1, $columnCount
    for ($column = 0; $column -lt $columnCount; $column++) {
        $headerMatrix[0, $column] = $Headers[$column]
    }
    Write-CellMatrix -Sheet $Sheet -StartRow 1 -StartColumn 1 -Matrix $headerMatrix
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
        Write-CellMatrix -Sheet $Sheet -StartRow 2 -StartColumn 1 -Matrix $matrix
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
        Add-MonotoneFormats -Excel $Excel -Range $dataRange -KindColumn $KindColumn -FirstDataRow 2
        $filterRange = $Sheet.Range($Sheet.Cells.Item(1, 1), $Sheet.Cells.Item($lastDataRow, $columnCount))
        $filterRange.AutoFilter() | Out-Null
    }

    Set-PreferredWidths -Sheet $Sheet -ColumnCount $columnCount -Preferred $Widths
    Set-SheetChrome -Excel $Excel -Sheet $Sheet -HeaderTitle $PrintTitle -HeaderRows 1 -TabColor $TabColor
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
    param($Excel, $Sheet, $Report)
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
        $Sheet.Cells.Item(15, 5).Value2 = '（サイズ情報なし）'
        Set-RangeFont -Range $Sheet.Cells.Item(15, 5) -Size 14 -Color $script:ColorWarn -Bold $true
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
    if ($null -eq $findings -or $findings.Count -eq 0) {
        $noneFinding = $Sheet.Range($Sheet.Cells.Item($findingStart + 1, 1), $Sheet.Cells.Item($findingStart + 1, 8))
        $noneFinding.Merge() | Out-Null
        $noneFinding.Value2 = '（なし）'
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
        }
    }

    Set-PreferredWidths -Sheet $Sheet -ColumnCount 8 -Preferred @{
        1 = 28; 2 = 24; 3 = 28; 4 = 18; 5 = 24; 6 = 18; 7 = 14; 8 = 18
    }
    Set-SheetChrome -Excel $Excel -Sheet $Sheet -HeaderTitle '概要' -HeaderRows 2 -TabColor $script:ColorAccent
}

function Write-ServiceSheet {
    param($Excel, $Sheet, $Report)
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
        [void]$rows.Add($cells)
        [void]$flags.Add((Test-CautionText $status))
    }
    $last = Write-DataTable -Excel $Excel -Sheet $Sheet -Headers $headers -Rows $rows `
        -NumericColumns @(5, 7, 8, 9, 10, 11, 12, 13, 14, 15) -CautionColumn 4 -CautionFlags $flags.ToArray() `
        -KindColumn 0 -EmptyText 'ECSサービスの情報はありません。' `
        -Widths @{ 1 = 12; 2 = 16; 3 = 72; 4 = 18; 5 = 24; 6 = 16; 7 = 12; 8 = 16; 9 = 20; 10 = 12; 11 = 20; 12 = 12; 13 = 12; 14 = 16; 15 = 22; 16 = 14; 17 = 16 } `
        -TabColor $script:ColorAccent -PrintTitle 'ECSサービス'
    if ($rows.Count -gt 0) {
        $totalRow = $last + 1
        $Sheet.Cells.Item($totalRow, 1).Value2 = '合計'
        if ($hasSize) {
            $Sheet.Cells.Item($totalRow, 5).Value2 = [double]$totals[0]
            $Sheet.Cells.Item($totalRow, 6).Value2 = Format-ByteSize $totals[0]
        }
        if ($hasSummary -or $hasSize) {
            for ($index = 1; $index -lt $totals.Count; $index++) {
                $Sheet.Cells.Item($totalRow, (6 + $index)).Value2 = [double]$totals[$index]
            }
        }
        $Sheet.Cells.Item($totalRow, 16).Value2 = Format-ByteSize $totals[9]
        if ($hasSize) {
            $totalMissing = 0
            if ($null -ne $Report.Analytics) {
                $totalMissing = [int]$Report.Analytics.ReclaimFileMissing
            }
            $Sheet.Cells.Item($totalRow, 17).Value2 = Get-ReclaimPercentText -ReclaimBytes $totals[9] -TotalBytes $totals[0] -MissingCount $totalMissing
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

function Write-TreeSheet {
    param($Excel, $Sheet, $Report)
    $headers = @('深さ', '種別', 'Tier', 'ECSサービス', 'ツリー', 'パス', '削除前サイズ(バイト)', '表示サイズ', '更新日時', 'リンク先')
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($entry in $Report.InventoryEntries) {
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
    [void](Write-DataTable -Excel $Excel -Sheet $Sheet -Headers $headers -Rows $rows `
            -NumericColumns @(1, 7) -CautionColumn 0 -CautionFlags $null `
            -KindColumn 2 -EmptyText 'ディレクトリ構造はレポートに含まれていません。' `
            -Widths @{ 1 = 10; 2 = 20; 3 = 12; 4 = 16; 5 = 36; 6 = 72; 7 = 22; 8 = 16; 9 = 20; 10 = 48 } `
            -TabColor $script:ColorTabMuted -PrintTitle 'ディレクトリ構造')
}

function Write-DiskSheet {
    param($Excel, $Sheet, $Report)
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
            -TabColor $script:ColorTabMuted -PrintTitle 'ディスク容量')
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
        [string]$PrintTitle
    )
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
    foreach ($path in $Paths) {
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
            -TabColor $TabColor -PrintTitle $PrintTitle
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
    param($Excel, $Sheet, $Report)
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
            -TabColor $script:ColorTabMuted -PrintTitle 'currentリンク')
}

function Write-ResultSheet {
    param($Excel, $Sheet, $Report)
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
            -TabColor $tab -PrintTitle '削除結果')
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
    param($Excel, $Sheet, $Report)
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
        Set-SheetChrome -Excel $Excel -Sheet $Sheet -HeaderTitle '分析' -HeaderRows 1 -TabColor $script:ColorAccent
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
    [void]$limitRows.Add(@('サイズ', 'ファイルとシンボリックリンクの見かけバイト数です。リンク先は辿りません。ディレクトリ自身のメタデータサイズは合計に含めません。ハードリンクが複数あると、同じ実体を二重に数えることがあります。'))
    [void]$limitRows.Add(@('削除見込', '削除対象のファイルとリンク自身のサイズだけです。ディレクトリは配下の集計を足しません。削除後に空くブロック数とは一致しないことがあります。'))
    [void]$limitRows.Add(@('対象範囲', 'レポートに含まれる全件です。標本ではないため、信頼区間は付けていません。df はファイルシステム全体、du はディレクトリ使用量で、単位の出どころが違います。'))
    [void]$limitRows.Add(@('保護', '多段リンクの途中は、current 自身と最終リンク先だけでは理由を特定できないことがあります。'))
    [void](Write-InlineTable -Sheet $Sheet -StartRow $row -Headers @('項目', '内容') -Rows $limitRows -NumericColumns @() -CautionColumn 0)

    Set-PreferredWidths -Sheet $Sheet -ColumnCount $width -Preferred @{
        1 = 28; 2 = 56; 3 = 20; 4 = 16; 5 = 22; 6 = 20; 7 = 16
    }
    Set-SheetChrome -Excel $Excel -Sheet $Sheet -HeaderTitle '分析' -HeaderRows 1 -TabColor $script:ColorAccent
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
        [string]$OutputFile
    )
    Set-StrictMode -Version 2.0
    $ErrorActionPreference = 'Stop'
    if ([string]::IsNullOrWhiteSpace($InputFile)) {
        throw '入力ファイルを指定してください。'
    }
    if (-not (Test-Path -LiteralPath $InputFile -PathType Leaf)) {
        throw "入力ファイルが見つかりません: $InputFile"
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

    Write-ConvertProgress "入力ファイルを読み込んでいます: $inputFull"
    $text = Read-Utf8TextFile -Path $inputFull
    $report = ConvertFrom-CleanupReportText -Text $text -ShowProgress
    Write-ConvertProgress ('レポート解析が完了しました。(構造 {0} 行 / 削除ファイル {1} 件 / 削除ディレクトリ {2} 件)' -f $report.InventoryEntries.Count, $report.DeleteFiles.Count, $report.DeleteDirs.Count)
    $excelMaxRows = 1048000
    if ($report.InventoryEntries.Count -gt $excelMaxRows -or $report.DeleteFiles.Count -gt $excelMaxRows -or $report.DeleteDirs.Count -gt $excelMaxRows) {
        throw "Excel の行数上限を超えています。構造 $($report.InventoryEntries.Count) 行、削除ファイル $($report.DeleteFiles.Count) 行、削除ディレクトリ $($report.DeleteDirs.Count) 行です。"
    }

    $before = Get-ExcelProcessIds
    $excel = $null
    $workbook = $null
    $spawned = $false
    $spawnedIds = @()
    $previousAlerts = $true
    $previousScreen = $true
    try {
        Write-ConvertProgress 'Excel を起動しています...'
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

        $names = @('概要', '分析', 'ECSサービス', 'ディレクトリ構造', 'ディスク容量', '削除対象ファイル', '削除対象ディレクトリ', 'currentリンク', '削除結果')
        Write-ConvertProgress 'ブックを作成しています...'
        $workbook = New-ReportWorkbook -Excel $excel -Names $names
        Write-ConvertProgress 'シート作成 (1/9): 概要'
        Write-OverviewSheet -Excel $excel -Sheet $workbook.Worksheets.Item('概要') -Report $report
        Write-ConvertProgress 'シート作成 (2/9): 分析'
        Write-AnalysisSheet -Excel $excel -Sheet $workbook.Worksheets.Item('分析') -Report $report
        Write-ConvertProgress 'シート作成 (3/9): ECSサービス'
        Write-ServiceSheet -Excel $excel -Sheet $workbook.Worksheets.Item('ECSサービス') -Report $report
        Write-ConvertProgress 'シート作成 (4/9): ディレクトリ構造'
        Write-TreeSheet -Excel $excel -Sheet $workbook.Worksheets.Item('ディレクトリ構造') -Report $report
        Write-ConvertProgress 'シート作成 (5/9): ディスク容量'
        Write-DiskSheet -Excel $excel -Sheet $workbook.Worksheets.Item('ディスク容量') -Report $report
        Write-ConvertProgress 'シート作成 (6/9): 削除対象ファイル'
        Write-TargetSheet -Excel $excel -Sheet $workbook.Worksheets.Item('削除対象ファイル') -Report $report `
            -Paths $report.DeleteFiles -DirectorySize $false -EmptyText '削除対象ファイルはありません。' `
            -TabColor $script:ColorAccent -PrintTitle '削除対象ファイル'
        Write-ConvertProgress 'シート作成 (7/9): 削除対象ディレクトリ'
        Write-TargetSheet -Excel $excel -Sheet $workbook.Worksheets.Item('削除対象ディレクトリ') -Report $report `
            -Paths $report.DeleteDirs -DirectorySize $true -EmptyText '削除対象ディレクトリはありません。' `
            -TabColor $script:ColorTabMuted -PrintTitle '削除対象ディレクトリ'
        Write-ConvertProgress 'シート作成 (8/9): currentリンク'
        Write-LinkSheet -Excel $excel -Sheet $workbook.Worksheets.Item('currentリンク') -Report $report
        Write-ConvertProgress 'シート作成 (9/9): 削除結果'
        Write-ResultSheet -Excel $excel -Sheet $workbook.Worksheets.Item('削除結果') -Report $report
        try {
            $workbook.BuiltinDocumentProperties.Item('Title').Value = 'ログクリーンアップ レポート'
            $workbook.BuiltinDocumentProperties.Item('Subject').Value = 'ディレクトリ構造・サイズ・ECSサービス'
        }
        catch {
        }
        $workbook.Worksheets.Item('概要').Activate() | Out-Null
        Write-ConvertProgress "ファイルを保存しています: $outputFull"
        if (Test-Path -LiteralPath $outputFull) {
            Remove-Item -LiteralPath $outputFull -Force
        }
        $workbook.SaveAs($outputFull, 51)
        $workbook.Close($true)
        $workbook = $null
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

function Show-CleanupExcelUsage {
    Write-Host @'
使用方法:
  Convert-CleanupReportToExcel.bat
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Convert-CleanupReportToExcel.ps1 -InputFile <レポート.txt> [-OutputFile <出力.xlsx>]

bat をダブルクリックすると、レポートのテキストを選択して Excel ブックを作ります。
テキストファイルを bat にドロップしても変換できます。
Tera Term からの受信は、同じフォルダの Fetch-CleanupReport.ttl を使います。
'@
}

if ($MyInvocation.InvocationName -ne '.') {
    Set-StrictMode -Version 2.0
    $ErrorActionPreference = 'Stop'
    try {
        if ([string]::IsNullOrWhiteSpace($InputFile)) {
            if ($PickFile) {
                Write-Host 'レポートのテキストファイルを選択してください (ダイアログが背面に隠れている場合があります)...'
                $InputFile = Read-CleanupReportInputFile
                if ([string]::IsNullOrWhiteSpace($InputFile)) {
                    Write-Host 'ファイル選択をキャンセルしました。'
                    exit 2
                }
            }
            else {
                Show-CleanupExcelUsage
                exit 2
            }
        }
        if ($ParseOnly) {
            $parsed = ConvertFrom-CleanupReportText -Text (Read-Utf8TextFile -Path $InputFile)
            Write-Output ('サービス行: {0}' -f $parsed.InventoryServices.Count)
            Write-Output ('構造行: {0}' -f $parsed.InventoryEntries.Count)
            Write-Output ('削除対象ファイル: {0}' -f $parsed.DeleteFiles.Count)
            Write-Output ('削除対象ディレクトリ: {0}' -f $parsed.DeleteDirs.Count)
            Write-Output ('警告: {0}' -f @($parsed.Warnings).Count)
            exit 0
        }
        $written = Export-CleanupReportToExcel -InputFile $InputFile -OutputFile $OutputFile
        Write-ConvertProgress '完了しました。'
        Write-Output $written
        exit 0
    }
    catch {
        [Console]::Error.WriteLine('[ERROR] ' + $_.Exception.Message)
        exit 1
    }
}
