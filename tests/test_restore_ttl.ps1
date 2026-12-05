#Requires -Version 5.1
# Fetch-CleanupReport.ttl の Base64 復元と、Excel 変換 bat の起動を検証する。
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

function Assert-True {
    param([bool]$Condition, [string]$Message)
    if ($Condition) {
        Write-Pass $Message
    }
    else {
        Write-Fail $Message
    }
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

$root = Split-Path -Parent $PSScriptRoot
$restore = Join-Path $root 'Restore-FetchCleanupReport.ps1'
$ttlPath = Join-Path $root 'Fetch-CleanupReport.ttl'
$b64Path = Join-Path $root 'Fetch-CleanupReport.ttl.b64'
$excelBat = Join-Path $root 'Convert-CleanupReportToExcel.bat'
$restoreBat = Join-Path $root 'Restore-FetchCleanupReport.bat'
$converter = Join-Path $root 'Convert-CleanupReportToExcel.ps1'
. $restore

function Test-SameBytesLocal {
    param([byte[]]$Left, [byte[]]$Right)
    if ($null -eq $Left -or $null -eq $Right) { return $false }
    if ($Left.Length -ne $Right.Length) { return $false }
    for ($i = 0; $i -lt $Left.Length; $i++) {
        if ($Left[$i] -ne $Right[$i]) { return $false }
    }
    return $true
}

$original = [System.IO.File]::ReadAllBytes($ttlPath)
$canonical = New-FetchCleanupReportTtlBase64Text -Bytes $original
$onDisk = [System.IO.File]::ReadAllText($b64Path)
Assert-True ([string]::Equals($onDisk, $canonical, [System.StringComparison]::Ordinal)) 'b64 ファイルは ttl の正規 Base64 と一致する'

$b64Bytes = [System.IO.File]::ReadAllBytes($b64Path)
$ascii = $true
foreach ($byte in $b64Bytes) {
    if ($byte -gt 127) { $ascii = $false; break }
}
Assert-True $ascii 'b64 ファイルは ASCII のみ'
Assert-True ($b64Bytes.Length -gt 0 -and $b64Bytes[$b64Bytes.Length - 1] -eq 10) 'b64 ファイルは LF で終わる'
$hasCr = $false
foreach ($byte in $b64Bytes) {
    if ($byte -eq 13) { $hasCr = $true; break }
}
Assert-True (-not $hasCr) 'b64 ファイルに CR は無い'

$decoded = ConvertFrom-GitHubCopiedBase64 -Text $canonical
Assert-True (Test-SameBytesLocal -Left $decoded.Bytes -Right $original) '正規テキストをデコードすると ttl と一致する'

function New-GitHubClipboard {
    param([string]$Mode)
    switch ($Mode) {
        'trailing-newline' { return $canonical + "`n" }
        'crlf' { return $canonical.Replace("`n", "`r`n") }
        'bom-crlf-blank' { return ([char]0xFEFF) + $canonical.Replace("`n", "`r`n") + "`r`n`r`n" }
        'zwsp' {
            $lines = $canonical -split "`n", -1
            for ($i = 0; $i -lt $lines.Length; $i++) {
                if ($lines[$i].Length -gt 20 -and $lines[$i][0] -match '[A-Za-z0-9+/]') {
                    $lines[$i] = $lines[$i].Insert(10, [string]([char]0x200B))
                    break
                }
            }
            return ($lines -join "`n")
        }
        'nbsp' {
            $lines = $canonical -split "`n", -1
            for ($i = 0; $i -lt $lines.Length; $i++) {
                if ($lines[$i].Length -gt 20 -and $lines[$i][0] -match '[A-Za-z0-9+/]') {
                    $lines[$i] = $lines[$i] + [char]0x00A0
                    break
                }
            }
            return ($lines -join "`r`n")
        }
        'data-uri-line' {
            $lines = $canonical -split "`n", -1
            for ($i = 0; $i -lt $lines.Length; $i++) {
                if ($lines[$i].Length -gt 20 -and $lines[$i][0] -match '[A-Za-z0-9+/]') {
                    $lines[$i] = 'data:application/octet-stream;base64,' + $lines[$i]
                    break
                }
            }
            return ($lines -join "`n")
        }
        'pem' {
            return "-----BEGIN BASE64-----`r`n" + $canonical.Replace("`n", "`r`n") + "-----END BASE64-----`r`n"
        }
        default { return $canonical }
    }
}

foreach ($mode in @('trailing-newline', 'crlf', 'bom-crlf-blank', 'zwsp', 'nbsp', 'data-uri-line', 'pem')) {
    $variant = ConvertFrom-GitHubCopiedBase64 -Text (New-GitHubClipboard $mode)
    Assert-True (Test-SameBytesLocal -Left $variant.Bytes -Right $original) "GitHub コピー相当 ($mode) を完全に復元する"
}

$tempRoot = Join-Path $env:TEMP ('ttl-restore-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tempRoot | Out-Null
$tempTtl = Join-Path $tempRoot 'Fetch-CleanupReport.ttl'
try {
    $broken = $canonical.Substring(0, $canonical.Length - 8)
    $threw = $false
    try {
        [void](ConvertFrom-GitHubCopiedBase64 -Text $broken)
    }
    catch {
        $threw = $true
    }
    Assert-True $threw '末尾が欠けたコピーは拒否する'
    Assert-True (-not (Test-Path -LiteralPath $tempTtl)) '拒否したときは ttl を作らない'

    $lines = New-Object System.Collections.Generic.List[string]
    foreach ($line in ($canonical -split "`n", -1)) {
        [void]$lines.Add($line)
    }
    for ($i = $lines.Count - 1; $i -ge 0; $i--) {
        if ($lines[$i].Length -gt 20) {
            $chars = $lines[$i].ToCharArray()
            $chars[5] = 'A'
            if ($lines[$i][5] -eq 'A') { $chars[5] = 'B' }
            $lines[$i] = New-Object string ($chars, 0, $chars.Length)
            break
        }
    }
    $tampered = ($lines -join "`n")
    $threw = $false
    try {
        [void](ConvertFrom-GitHubCopiedBase64 -Text $tampered)
    }
    catch {
        $threw = $true
        Assert-True ($_.Exception.Message -match 'SHA-256') '改変は SHA-256 不一致として拒否する'
    }
    Assert-True $threw '1文字改変したコピーは拒否する'

    $noHash = ($canonical -replace '(?m)^# sha256:.*\n', '')
    $threw = $false
    try {
        [void](ConvertFrom-GitHubCopiedBase64 -Text $noHash)
    }
    catch {
        $threw = $true
    }
    Assert-True $threw 'sha256 行が無いコピーは拒否する'

    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $restore -SourceFile $b64Path -Destination $tempTtl
    Assert-Equal $LASTEXITCODE 0 'ps1 は b64 ファイルから復元できる'
    $restored = [System.IO.File]::ReadAllBytes($tempTtl)
    Assert-True (Test-SameBytesLocal -Left $restored -Right $original) 'ps1 の書き出しはバイト一致する'

    $clipboardOk = $false
    $clipboardBackup = $null
    $hadClipboard = $false
    try {
        $clipboardBackup = Get-Clipboard -Raw -ErrorAction SilentlyContinue
        if ($clipboardBackup -is [string]) {
            $hadClipboard = $true
        }
        Set-Clipboard -Value (New-GitHubClipboard 'bom-crlf-blank')
        Start-Sleep -Milliseconds 150
        $readBack = Get-Clipboard -Raw
        $fromClip = ConvertFrom-GitHubCopiedBase64 -Text $readBack
        Assert-True (Test-SameBytesLocal -Left $fromClip.Bytes -Right $original) 'クリップボード経由でもバイト一致する'
        $env:NO_PAUSE = '1'
        & cmd.exe /c "`"$restoreBat`""
        Assert-Equal $LASTEXITCODE 0 'bat はクリップボードから ttl を復元する'
        $afterBat = [System.IO.File]::ReadAllBytes($ttlPath)
        Assert-True (Test-SameBytesLocal -Left $afterBat -Right $original) 'bat 復元後の ttl は元のバイト列と一致する'
        $clipboardOk = $true
    }
    catch {
        Write-Fail ('クリップボード検証で例外: ' + $_.Exception.Message)
    }
    finally {
        if ($hadClipboard -and $clipboardBackup.Length -gt 0) {
            Set-Clipboard -Value $clipboardBackup
        }
        elseif ($clipboardOk) {
            Add-Type -AssemblyName System.Windows.Forms
            [System.Windows.Forms.Clipboard]::Clear()
        }
    }

    $beforeCorrupt = [System.IO.File]::ReadAllBytes($ttlPath)
    $corruptBackup = $null
    $hadCorruptBackup = $false
    try {
        $corruptBackup = Get-Clipboard -Raw -ErrorAction SilentlyContinue
        if ($corruptBackup -is [string] -and $corruptBackup.Length -gt 0) {
            $hadCorruptBackup = $true
        }
        Set-Clipboard -Value 'not-base64'
        Start-Sleep -Milliseconds 150
        $env:NO_PAUSE = '1'
        & cmd.exe /c "`"$restoreBat`""
        Assert-Equal $LASTEXITCODE 1 '壊れたクリップボードでは bat が失敗する'
        $afterCorrupt = [System.IO.File]::ReadAllBytes($ttlPath)
        Assert-True (Test-SameBytesLocal -Left $afterCorrupt -Right $beforeCorrupt) '失敗時は ttl を書き換えない'
    }
    catch {
        Write-Fail ('破損クリップボード検証で例外: ' + $_.Exception.Message)
    }
    finally {
        if ($hadCorruptBackup) {
            Set-Clipboard -Value $corruptBackup
        }
        else {
            Add-Type -AssemblyName System.Windows.Forms
            [System.Windows.Forms.Clipboard]::Clear()
        }
    }
}
finally {
    Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath ($ttlPath + '.tmp') -Force -ErrorAction SilentlyContinue
    if (Test-Path -LiteralPath $ttlPath) {
        $currentTtl = [System.IO.File]::ReadAllBytes($ttlPath)
        if (-not (Test-SameBytesLocal -Left $currentTtl -Right $original)) {
            [System.IO.File]::WriteAllBytes($ttlPath, $original)
            Write-Fail 'ttl がテスト中に変わったため元のバイト列へ戻した'
        }
    }
}

& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $converter
Assert-Equal $LASTEXITCODE 2 '引数なしの変換スクリプトは使い方を表示して終了する'

& powershell.exe -NoProfile -Mta -ExecutionPolicy Bypass -File $converter -PickFile
Assert-Equal $LASTEXITCODE 1 'MTA では -PickFile でダイアログを開かずに失敗する'

& powershell.exe -NoProfile -Mta -ExecutionPolicy Bypass -File $converter -ShowDialog
Assert-Equal $LASTEXITCODE 1 'MTA では -ShowDialog でダイアログを開かずに失敗する'

function Get-ParseErrorCount {
    param([string]$Path)
    $parseErrors = $null
    $parseTokens = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$parseTokens, [ref]$parseErrors)
    if ($null -eq $parseErrors) {
        return 0
    }
    return @($parseErrors).Count
}

Assert-Equal (Get-ParseErrorCount $converter) 0 '変換スクリプトの構文'
Assert-Equal (Get-ParseErrorCount $restore) 0 '復元スクリプトの構文'

$batText = [System.IO.File]::ReadAllText($excelBat)
Assert-True ($batText -match '-ShowDialog') 'bat は既定で設定ダイアログを起動する'

$attr = & git -C $root check-attr binary -- Fetch-CleanupReport.ttl
Assert-True ($attr -match 'binary:\s+set') 'ttl は改行変換されない binary 属性'

$fixtureDir = Join-Path $env:TEMP ('cleanup-bat-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $fixtureDir | Out-Null
try {
    $fixture = Join-Path $fixtureDir 'delete_target_list.txt'
    $xlsx = Join-Path $fixtureDir 'delete_target_list.xlsx'
    $utf8 = New-Object System.Text.UTF8Encoding $false
    [System.IO.File]::WriteAllText($fixture, "実行日時                : 2026-11-28 10:00:00 JST`r`n対象ベースディレクトリ  : /mnt/logs`r`n", $utf8)
    $env:NO_PAUSE = '1'
    & cmd.exe /c "`"$excelBat`" -NoDialog `"$fixture`""
    Assert-Equal $LASTEXITCODE 0 'bat に -NoDialog とテキストを渡すとヘッドレス変換できる'
    Assert-True (Test-Path -LiteralPath $xlsx) 'bat が xlsx を出力した'

    Remove-Item -LiteralPath $xlsx -Force -ErrorAction SilentlyContinue
    $env:NO_DIALOG = '1'
    try {
        & cmd.exe /c "`"$excelBat`" `"$fixture`""
        Assert-Equal $LASTEXITCODE 0 'NO_DIALOG=1 の bat でヘッドレス変換できる'
        Assert-True (Test-Path -LiteralPath $xlsx) 'NO_DIALOG=1 の bat が xlsx を出力した'
    }
    finally {
        Remove-Item Env:NO_DIALOG -ErrorAction SilentlyContinue
    }

    & cmd.exe /c "`"$excelBat`" -NoDialog"
    Assert-Equal $LASTEXITCODE 2 'ファイルなしの -NoDialog は使い方を表示して終了コード 2'
}
finally {
    Remove-Item -LiteralPath $fixtureDir -Recurse -Force -ErrorAction SilentlyContinue
}

# --- マクロの受信完了判定 (:checkcomplete) を Tera Term で実行して確かめる ---
# サイズが止まっただけでは完了とせず、INVENTORY_TSV_END の行があるときだけ完了とする。
$ttpmacro = @(
    "${env:ProgramFiles(x86)}\teraterm5\ttpmacro.exe",
    "${env:ProgramFiles(x86)}\teraterm\ttpmacro.exe",
    "$env:ProgramFiles\teraterm5\ttpmacro.exe",
    "$env:ProgramFiles\teraterm\ttpmacro.exe"
) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
if ($null -eq $ttpmacro) {
    Write-Host '[INFO] Tera Term (ttpmacro.exe) が無いため、受信完了判定の実行テストは行いません。'
}
else {
    $cp932 = [System.Text.Encoding]::GetEncoding(932)
    $macroText = $cp932.GetString([System.IO.File]::ReadAllBytes($ttlPath))
    $subStart = $macroText.IndexOf(':checkcomplete')
    Assert-True ($subStart -gt 0) 'マクロに受信完了判定 (:checkcomplete) がある'
    $macroDir = Join-Path $env:TEMP ('ttl-check-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $macroDir | Out-Null
    try {
        $harnessHead = "filecreate ofh param2`nfullscanned = -1`nfullfound = 0`nlocalnorm = param3`nfilestat localnorm cursize`ncall checkcomplete`nsprintf2 msg 'complete=%d' complete`nfilewriteln ofh msg`nfileclose ofh`nend`n`n"
        $harnessPath = Join-Path $macroDir 'harness.ttl'
        [System.IO.File]::WriteAllBytes($harnessPath, $cp932.GetBytes($harnessHead + $macroText.Substring($subStart)))
        $utf8NoBom = New-Object System.Text.UTF8Encoding $false
        $filler = ("E`tfront`tintra-web`tF`t/logs/front/logs/intra-web/app/file.log`t`t100`t100`t2026-11-20 00:00:00`t6`n" * 18000)
        $cases = [ordered]@{
            'complete'  = @{ Text = "INVENTORY_TSV_BEGIN`n" + $filler + "INVENTORY_TSV_END`n`n[削除実行結果]`nステータス: 削除を実行しました`n"; Expected = 'complete=1' }
            'truncated' = @{ Text = "INVENTORY_TSV_BEGIN`n" + $filler; Expected = 'complete=0' }
            'pathonly'  = @{ Text = "/logs/INVENTORY_TSV_END`n" + $filler; Expected = 'complete=0' }
            'small'     = @{ Text = "INVENTORY_TSV_BEGIN`nINVENTORY_TSV_END`n"; Expected = 'complete=1' }
        }
        foreach ($name in $cases.Keys) {
            $dataPath = Join-Path $macroDir ($name + '.txt')
            $outPath = Join-Path $macroDir ($name + '.out')
            [System.IO.File]::WriteAllText($dataPath, $cases[$name].Text, $utf8NoBom)
            $proc = Start-Process -FilePath $ttpmacro -ArgumentList @('/V', ('"' + $harnessPath + '"'), ('"' + $outPath + '"'), ('"' + $dataPath + '"')) -PassThru
            if (-not $proc.WaitForExit(90000)) {
                Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
                Write-Fail "受信完了判定 ($name) が時間内に終わらない"
                continue
            }
            $got = ''
            if (Test-Path -LiteralPath $outPath) {
                $got = ([string](Get-Content -LiteralPath $outPath -Raw)).Trim()
            }
            Assert-Equal $got $cases[$name].Expected "受信完了判定 ($name)"
        }
    }
    finally {
        Remove-Item -LiteralPath $macroDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}

Write-Host ''
Write-Host ("テスト結果サマリ: PASS={0}, FAIL={1}" -f $script:PassCount, $script:FailCount)
if ($script:FailCount -gt 0) {
    exit 1
}
exit 0
