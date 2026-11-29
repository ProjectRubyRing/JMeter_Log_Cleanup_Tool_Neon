#Requires -Version 5.1
<#
.SYNOPSIS
  cleanup_logs.sh のテキストレポートを Excel ブックに変換します。

.DESCRIPTION
  Tera Term の SSH SCP などで Windows へコピーしたテキストを読み、
  ディレクトリ構造、ファイルサイズ、ディレクトリサイズ、ECSサービス別情報、
  削除対象、ディスク容量を Excel に出力します。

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
    $value = [double]$Bytes
    $units = @('B', 'KB', 'MB', 'GB', 'TB', 'PB')
    $index = 0
    while ($value -ge 1024.0 -and $index -lt ($units.Length - 1)) {
        $value = $value / 1024.0
        $index++
    }
    if ($index -eq 0) {
        return ([string]([int64]$Bytes) + ' B')
    }
    $culture = [System.Globalization.CultureInfo]::InvariantCulture
    return ([string]::Format($culture, '{0:0.0} {1}', $value, $units[$index]))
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
    return [int]$matched.Groups[1].Value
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
        Deletion           = $deletion
        ParseNotes         = New-Object System.Collections.Generic.List[string]
        Warnings           = @()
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
    $warning = [bool]($target -match '循環|存在しません|解決不可')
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
    if ([string]::IsNullOrWhiteSpace($Line)) {
        return
    }
    $trim = $Line.Trim()
    if ($trim -eq '(なし)' -or $trim -match '^=+$') {
        return
    }
    [void]$List.Add($trim)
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
    $scan = Get-HeaderInt $Report.Headers 'スキャン警告件数'
    if ($null -ne $scan -and $scan -gt 0) {
        [void]$list.Add("スキャン警告が $scan 件あります。")
    }
    foreach ($link in $Report.CurrentLinks) {
        if ($link.Warning) {
            [void]$list.Add("currentリンクの注意: $($link.Raw)")
        }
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

function ConvertFrom-CleanupReportText {
    param([string]$Text)
    Set-StrictMode -Version 2.0
    $normalized = $Text -replace "`r`n", "`n" -replace "`r", "`n"
    $lines = $normalized -split "`n", -1
    $report = New-CleanupReport
    $section = 'preamble'
    $inInventory = $false
    $lastLabel = ''
    foreach ($line in $lines) {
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
            default { }
        }
    }
    Add-CleanupWarnings -Report $report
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
    $subtitle.Value2 = '削除前のスナップショットです。ディレクトリ構造、ファイルサイズ、ディレクトリサイズ、ECSサービスごとの情報を含みます。'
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

    $kpiTitle = $Sheet.Range('A13:D13')
    $kpiTitle.Merge() | Out-Null
    $kpiTitle.Value2 = '集計'
    Set-RangeFont -Range $kpiTitle -Size 12 -Color $script:ColorAccent -Bold $true
    $kpiTitle.Borders.Item(9).Color = $script:ColorAccent
    $kpiTitle.Borders.Item(9).Weight = 3

    $kpiHeaders = @('削除対象ファイル', '削除対象ディレクトリ', '削除前合計サイズ(バイト)', '注意・警告')
    for ($column = 0; $column -lt $kpiHeaders.Count; $column++) {
        $cell = $Sheet.Cells.Item(14, 1 + $column)
        $cell.Value2 = $kpiHeaders[$column]
        $cell.Interior.Color = $script:ColorAccent
        Set-RangeFont -Range $cell -Size 10 -Color $script:ColorWhite -Bold $true
        $cell.HorizontalAlignment = -4108
        $cell.VerticalAlignment = -4108
        $cell.WrapText = $true
    }
    $Sheet.Rows.Item(14).RowHeight = 30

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
    foreach ($column in 1, 2, 4) {
        $Sheet.Cells.Item(15, $column).NumberFormat = '#,##0'
    }
    $kpiValues = $Sheet.Range('A15:D15')
    $kpiValues.HorizontalAlignment = -4108
    $kpiValues.VerticalAlignment = -4108
    $kpiValues.Interior.Color = $script:ColorAlt
    Set-ThinBorder -Range $Sheet.Range('A14:D15') -Color $script:ColorLine
    $Sheet.Rows.Item(15).RowHeight = 28

    $units = @('件', '件', (Format-ByteSize $snapshotBytes), '件')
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

    Set-PreferredWidths -Sheet $Sheet -ColumnCount 8 -Preferred @{
        1 = 28; 2 = 24; 3 = 28; 4 = 16; 5 = 18; 6 = 14; 7 = 14; 8 = 18
    }
    Set-SheetChrome -Excel $Excel -Sheet $Sheet -HeaderTitle '概要' -HeaderRows 2 -TabColor $script:ColorAccent
}

function Write-ServiceSheet {
    param($Excel, $Sheet, $Report)
    $headers = @(
        'Tier', 'ECSサービス', '対象パス', '状態',
        '削除前ディレクトリサイズ(バイト)', '表示サイズ',
        'ファイル数', 'ディレクトリ数', 'シンボリックリンク数', 'その他',
        '削除対象ファイル合計', 'mid以外', 'mid配下', '空ディレクトリ'
    )
    $rows = New-Object System.Collections.Generic.List[object]
    $flags = New-Object System.Collections.Generic.List[bool]
    $merged = Get-MergedServiceRows $Report
    # 0=バイト, 1..8=ファイル数から空ディレクトリまで
    $totals = @(0L, 0L, 0L, 0L, 0L, 0L, 0L, 0L, 0L)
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
                $totals[$index + 1] += [int64]$countValues[$index]
            }
        }
        [void]$rows.Add($cells)
        [void]$flags.Add((Test-CautionText $status))
    }
    $last = Write-DataTable -Excel $Excel -Sheet $Sheet -Headers $headers -Rows $rows `
        -NumericColumns @(5, 7, 8, 9, 10, 11, 12, 13, 14) -CautionColumn 4 -CautionFlags $flags.ToArray() `
        -KindColumn 0 -EmptyText 'ECSサービスの情報はありません。' `
        -Widths @{ 1 = 12; 2 = 16; 3 = 72; 4 = 18; 5 = 24; 6 = 16; 7 = 12; 8 = 16; 9 = 20; 10 = 12; 11 = 20; 12 = 12; 13 = 12; 14 = 16 } `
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
        $totalRange = $Sheet.Range($Sheet.Cells.Item($totalRow, 1), $Sheet.Cells.Item($totalRow, 14))
        $totalRange.Interior.Color = $script:ColorBand
        Set-RangeFont -Range $totalRange -Size 10 -Color $script:ColorText -Bold $true
        $totalRange.Borders.Item(8).Color = $script:ColorAccent
        $totalRange.Borders.Item(8).Weight = 3
        Set-ThinBorder -Range $totalRange -Color $script:ColorLine
        foreach ($column in 5, 7, 8, 9, 10, 11, 12, 13, 14) {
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
    $headers = @('パス', 'Tier', 'ECSサービス', '削除前サイズ(バイト)', '表示サイズ', '更新日時', '備考')
    $index = Get-InventoryIndex $Report
    $rows = New-Object System.Collections.Generic.List[object]
    $flags = New-Object System.Collections.Generic.List[bool]
    foreach ($path in $Paths) {
        $tier = '-'
        $service = '対象外'
        $bytes = $null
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
            if ($DirectorySize -or $entry.Kind -eq 'D') {
                $bytes = [int64]$entry.AggBytes
            }
            else {
                $bytes = [int64]$entry.OwnBytes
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
    [void](Write-DataTable -Excel $Excel -Sheet $Sheet -Headers $headers -Rows $rows `
            -NumericColumns @(4) -CautionColumn 7 -CautionFlags $flags.ToArray() `
            -KindColumn 0 -EmptyText $EmptyText `
            -Widths @{ 1 = 72; 2 = 12; 3 = 16; 4 = 24; 5 = 16; 6 = 20; 7 = 18 } `
            -TabColor $TabColor -PrintTitle $PrintTitle)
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
        $target = [string]$link.Target
        if ($link.Warning -and $target -match '^(.*)\s+\(') {
            $target = $Matches[1].Trim()
        }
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

    $text = Read-Utf8TextFile -Path $inputFull
    $report = ConvertFrom-CleanupReportText -Text $text
    if ($report.InventoryEntries.Count -gt 1048000) {
        throw "ディレクトリ構造の行数が Excel の上限を超えています: $($report.InventoryEntries.Count)"
    }

    $before = Get-ExcelProcessIds
    $excel = $null
    $workbook = $null
    $spawned = $false
    $spawnedIds = @()
    $previousAlerts = $true
    $previousScreen = $true
    try {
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

        $names = @('概要', 'ECSサービス', 'ディレクトリ構造', 'ディスク容量', '削除対象ファイル', '削除対象ディレクトリ', 'currentリンク', '削除結果')
        $workbook = New-ReportWorkbook -Excel $excel -Names $names
        Write-OverviewSheet -Excel $excel -Sheet $workbook.Worksheets.Item('概要') -Report $report
        Write-ServiceSheet -Excel $excel -Sheet $workbook.Worksheets.Item('ECSサービス') -Report $report
        Write-TreeSheet -Excel $excel -Sheet $workbook.Worksheets.Item('ディレクトリ構造') -Report $report
        Write-DiskSheet -Excel $excel -Sheet $workbook.Worksheets.Item('ディスク容量') -Report $report
        Write-TargetSheet -Excel $excel -Sheet $workbook.Worksheets.Item('削除対象ファイル') -Report $report `
            -Paths $report.DeleteFiles -DirectorySize $false -EmptyText '削除対象ファイルはありません。' `
            -TabColor $script:ColorAccent -PrintTitle '削除対象ファイル'
        Write-TargetSheet -Excel $excel -Sheet $workbook.Worksheets.Item('削除対象ディレクトリ') -Report $report `
            -Paths $report.DeleteDirs -DirectorySize $true -EmptyText '削除対象ディレクトリはありません。' `
            -TabColor $script:ColorTabMuted -PrintTitle '削除対象ディレクトリ'
        Write-LinkSheet -Excel $excel -Sheet $workbook.Worksheets.Item('currentリンク') -Report $report
        Write-ResultSheet -Excel $excel -Sheet $workbook.Worksheets.Item('削除結果') -Report $report
        try {
            $workbook.BuiltinDocumentProperties.Item('Title').Value = 'ログクリーンアップ レポート'
            $workbook.BuiltinDocumentProperties.Item('Subject').Value = 'ディレクトリ構造・サイズ・ECSサービス'
        }
        catch {
        }
        $workbook.Worksheets.Item('概要').Activate() | Out-Null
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
        Write-Output $written
        exit 0
    }
    catch {
        [Console]::Error.WriteLine('[ERROR] ' + $_.Exception.Message)
        exit 1
    }
}
