#Requires -Version 5.1
# Fetch-CleanupReport.ttl の Base64 復元と、Excel 変換 bat の起動を検証する。
param([switch]$UnitOnly)

if ($UnitOnly) { Write-Host '[SKIP] -UnitOnly のためクリップボード・bat・Excel・Tera Term の統合テストは省略します。' }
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
            $lines = $canonical.Split([char]10)
            for ($i = 0; $i -lt $lines.Length; $i++) {
                if ($lines[$i].Length -gt 20 -and $lines[$i][0] -match '[A-Za-z0-9+/]') {
                    $lines[$i] = $lines[$i].Insert(10, [string]([char]0x200B))
                    break
                }
            }
            return ($lines -join "`n")
        }
        'nbsp' {
            $lines = $canonical.Split([char]10)
            for ($i = 0; $i -lt $lines.Length; $i++) {
                if ($lines[$i].Length -gt 20 -and $lines[$i][0] -match '[A-Za-z0-9+/]') {
                    $lines[$i] = $lines[$i] + [char]0x00A0
                    break
                }
            }
            return ($lines -join "`r`n")
        }
        'data-uri-line' {
            $lines = $canonical.Split([char]10)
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
    foreach ($line in $canonical.Split([char]10)) {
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

    # Phase 2 Unit 3: 重複・範囲外 byte-length、排他フラグ、相対パス、フォルダ指定、[括弧] パス
    $dupLen = "# byte-length: 1`n" + $canonical
    $threw = $false
    try { [void](ConvertFrom-GitHubCopiedBase64 -Text $dupLen) } catch { $threw = ($_.Exception.Message -match 'byte-length') }
    Assert-True $threw '値の異なる重複 byte-length 行は拒否する'

    $hugeLen = ($canonical -replace '(?m)^# byte-length: \d+', '# byte-length: 999999999999999999999999999')
    $threw = $false
    try { [void](ConvertFrom-GitHubCopiedBase64 -Text $hugeLen) } catch { $threw = ($_.Exception.Message -match 'byte-length') }
    Assert-True $threw 'int64 範囲外の byte-length 行は拒否する'

    $invalidMessage = ''
    try { [void](ConvertFrom-GitHubCopiedBase64 -Text "# comment`nprivate text!") }
    catch { $invalidMessage = $_.Exception.Message }
    Assert-True ($invalidMessage.Contains('2 行目') -and -not $invalidMessage.Contains('private text')) '不正なコピーは内容を表示せず行番号を返す'

    $sameFile = Join-Path $tempRoot 'same.b64'
    Copy-Item -LiteralPath $b64Path -Destination $sameFile
    $prevEap = $ErrorActionPreference
    try {
        $ErrorActionPreference = 'Continue'
        & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $restore -SourceFile $b64Path -FromClipboard -Destination $tempTtl 2>&1 | Out-Null
        $rcConflict = $LASTEXITCODE
        & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $restore -SourceFile $b64Path -Destination $tempRoot 2>&1 | Out-Null
        $rcDirDest = $LASTEXITCODE
        & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $restore -SourceFile $sameFile -Destination $sameFile 2>&1 | Out-Null
        $rcSame = $LASTEXITCODE
    }
    finally {
        $ErrorActionPreference = $prevEap
    }
    Assert-Equal $rcSame 1 '復元元への上書きを拒否する'
    Assert-True (Test-SameBytesLocal -Left ([IO.File]::ReadAllBytes($sameFile)) -Right $b64Bytes) '復元元の Base64 を保持する'
    Assert-Equal $rcConflict 1 '-SourceFile と -FromClipboard の同時指定は失敗する'
    Assert-Equal $rcDirDest 1 '-Destination にフォルダを指定した場合は失敗する'

    $bracketDest = Join-Path (Join-Path $tempRoot 'sub[1]') 'out.ttl'
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $restore -SourceFile $b64Path -Destination $bracketDest | Out-Null
    Assert-Equal $LASTEXITCODE 0 '[括弧] を含むフォルダ配下の -Destination へ復元できる'
    Assert-True (Test-SameBytesLocal -Left ([System.IO.File]::ReadAllBytes($bracketDest)) -Right $original) '[括弧] フォルダ配下の復元結果がバイト一致する'

    $bareDir = Join-Path $tempRoot 'bare_cwd'
    New-Item -ItemType Directory -Path $bareDir | Out-Null
    Push-Location -LiteralPath $bareDir
    try {
        & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $restore -SourceFile $b64Path -Destination 'bare_out.ttl' | Out-Null
        Assert-Equal $LASTEXITCODE 0 'フォルダ名なしの単体ファイル名 -Destination でも現在ディレクトリへ復元できる'
        Assert-True (Test-Path -LiteralPath (Join-Path $bareDir 'bare_out.ttl') -PathType Leaf) '単体ファイル名 -Destination が現在ディレクトリに作成される'
    }
    finally {
        Pop-Location
    }

    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $restore -SourceFile $b64Path -Destination $tempTtl
    Assert-Equal $LASTEXITCODE 0 'ps1 は b64 ファイルから復元できる'
    $restored = [System.IO.File]::ReadAllBytes($tempTtl)
    Assert-True (Test-SameBytesLocal -Left $restored -Right $original) 'ps1 の書き出しはバイト一致する'
    # File.Replace (ReplaceFile) は継承された ACE を明示的な ACE として写すことがあり、
    # SDDL の文字列は環境 (GitHub Actions の Windows など) で変わる。所有者・グループと、
    # 実際に効くアクセス権 (主体・権限・許可/拒否の組) が同じかで比べる。
    function Get-EffectiveAclKey([string]$LiteralPath) {
        $acl = Get-Acl -LiteralPath $LiteralPath
        $rules = @($acl.Access | ForEach-Object { '{0}|{1}|{2}' -f $_.IdentityReference.Value, [int]$_.FileSystemRights, $_.AccessControlType } | Sort-Object -Unique)
        return ('O=' + $acl.Owner + ';G=' + $acl.Group + ';' + ($rules -join ';'))
    }
    $aclBefore = Get-EffectiveAclKey $tempTtl
    [IO.File]::WriteAllText($tempTtl, 'previous')
    Write-FetchCleanupReportTtl -Bytes $decoded.Bytes -Path $tempTtl
    Assert-True (Test-SameBytesLocal -Left ([IO.File]::ReadAllBytes($tempTtl)) -Right $original) '既存ファイルも元のバイト列で置き換える'
    Assert-Equal (Get-EffectiveAclKey $tempTtl) $aclBefore '上書き時に元のアクセス権を維持する'
    $lock = [IO.File]::Open($tempTtl, 'Open', 'Read', 'None')
    $lockedFailed = $false
    try { Write-FetchCleanupReportTtl -Bytes ([byte[]](1, 2)) -Path $tempTtl }
    catch { $lockedFailed = $true }
    finally { $lock.Dispose() }
    Assert-True $lockedFailed 'ファイルがロックされている場合はエラーを返す'
    Assert-True (Test-SameBytesLocal -Left ([IO.File]::ReadAllBytes($tempTtl)) -Right $original) '置換失敗時に元の内容を保持する'
    Assert-Equal @(Get-ChildItem -LiteralPath $tempRoot -Filter '.restore-*.tmp' -Force).Count 0 '置換失敗時に一時ファイルを残さない'

    if (-not $UnitOnly) {
    # bat の既定出力もテスト用フォルダに隔離する。
    $batDir = Join-Path $tempRoot 'bat'
    [void][IO.Directory]::CreateDirectory($batDir)
    Copy-Item -LiteralPath $restore, $restoreBat -Destination $batDir
    $restoreBat = Join-Path $batDir 'Restore-FetchCleanupReport.bat'
    $testTtl = Join-Path $batDir 'Fetch-CleanupReport.ttl'
    # Restore-FetchCleanupReport.bat: 別CWD + ! を含むパス + 相対 .b64 引数
    $bangB64Dir = Join-Path $tempRoot 'dir!bang'
    New-Item -ItemType Directory -Path $bangB64Dir | Out-Null
    Copy-Item -LiteralPath $b64Path -Destination (Join-Path $bangB64Dir '-copy!test.b64')
    Push-Location -LiteralPath $bangB64Dir
    try {
        $env:NO_PAUSE = '1'
        & cmd.exe /c "`"$restoreBat`" `"-copy!test.b64`"" | Out-Null
        Assert-Equal $LASTEXITCODE 0 'Restore bat は別CWD・先頭ハイフン・感嘆符付き相対 .b64 引数を処理できる'
        $afterRelRestore = [System.IO.File]::ReadAllBytes($testTtl)
        Assert-True (Test-SameBytesLocal -Left $afterRelRestore -Right $original) '相対 .b64 引数での bat 復元結果がバイト一致する'
    }
    finally {
        Pop-Location
    }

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
        $afterBat = [System.IO.File]::ReadAllBytes($testTtl)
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

    $beforeCorrupt = [System.IO.File]::ReadAllBytes($testTtl)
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
        $afterCorrupt = [System.IO.File]::ReadAllBytes($testTtl)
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
}
finally {
    Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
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

if (-not $UnitOnly) {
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

    # Phase 2 Unit 3: 別CWDからの相対パス・先頭ハイフン・! を含む複数ファイル名 (shift後の %~dp0 破損回帰含む)
    $bangDir = Join-Path $fixtureDir 'dir!bang'
    New-Item -ItemType Directory -Path $bangDir | Out-Null
    $dashName = '-report!bang.txt'
    $dashXlsx = Join-Path $bangDir '-report!bang.xlsx'
    $secondName = 'second!file.txt'
    $secondXlsx = Join-Path $bangDir 'second!file.xlsx'
    [System.IO.File]::WriteAllText((Join-Path $bangDir $dashName), "実行日時                : 2026-11-28 10:00:00 JST`r`n対象ベースディレクトリ  : /mnt/logs`r`n", $utf8)
    [System.IO.File]::WriteAllText((Join-Path $bangDir $secondName), "実行日時                : 2026-11-28 10:00:00 JST`r`n対象ベースディレクトリ  : /mnt/logs`r`n", $utf8)
    Push-Location -LiteralPath $bangDir
    try {
        $env:NO_PAUSE = '1'
        & cmd.exe /c "`"$excelBat`" -NoDialog `"$dashName`" `"$secondName`""
        Assert-Equal $LASTEXITCODE 0 'bat は別CWDの相対パス・先頭ハイフン・!付き複数ファイル名を変換できる'
        Assert-True (Test-Path -LiteralPath $dashXlsx -PathType Leaf) '別CWDの1件目相対パスから同じフォルダへ xlsx を出力した'
        Assert-True (Test-Path -LiteralPath $secondXlsx -PathType Leaf) '別CWDの2件目相対パスでも shift 後にスクリプト位置を見失わず xlsx を出力した'
    }
    finally {
        Pop-Location
    }
}
finally {
    Remove-Item -LiteralPath $fixtureDir -Recurse -Force -ErrorAction SilentlyContinue
}

# --- マクロの受信完了判定 (:checkcomplete)、共有サイズ取得 (:getsharedsize)、パス正規表現を Tera Term 4/5 で実行して確かめる ---
# INVENTORY_TSV_END だけでは完了とせず、[削除実行結果] と末尾改行付きステータス行が揃ったときだけ完了とする。
$ttpmacros = @(
    "${env:ProgramFiles(x86)}\teraterm5\ttpmacro.exe",
    "${env:ProgramFiles(x86)}\teraterm\ttpmacro.exe",
    "$env:ProgramFiles\teraterm5\ttpmacro.exe",
    "$env:ProgramFiles\teraterm\ttpmacro.exe"
) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -Unique
if (@($ttpmacros).Count -eq 0) {
    Write-Host '[INFO] Tera Term (ttpmacro.exe) が無いため、受信完了判定の実行テストは行いません。'
}
else {
    $cp932 = [System.Text.Encoding]::GetEncoding(932)
    $macroText = $cp932.GetString([System.IO.File]::ReadAllBytes($ttlPath))
    $subSharedStart = $macroText.IndexOf(':getsharedsize')
    $subCheckStart = $macroText.IndexOf(':checkcomplete')
    Assert-True ($subSharedStart -gt 0) 'マクロに共有サイズ取得 (:getsharedsize) がある'
    Assert-True ($subCheckStart -gt 0) 'マクロに受信完了判定 (:checkcomplete) がある'
    Assert-True ($macroText.Contains("regexoption 'UTF8'") -and $macroText.Contains("regexoption 'SJIS'")) 'マクロは Tera Term 4/5 に応じて regexoption を切り替える'
    Assert-True ($macroText.Contains('保存先ファイルを開けない状態が続きました')) 'マクロはファイルを開けないタイムアウトとマーカー未到達を別メッセージで出す'
    Assert-True ($macroText.Contains('SCP受信に失敗したため保存していません')) 'マクロは受信失敗で保存先が無いとき即時エラーにする'
    Assert-True ($macroText.Contains('if paramcnt >= 2 then') -and $macroText.Contains('if paramcnt >= 5 then')) 'マクロは param2〜param5 を paramcnt でガードしている'
    Assert-True ($macroText.Contains("if inputstr = '' then") -and (-not ($macroText -match "inputbox[^\n]+\n\s*if result = 0"))) 'マクロの inputbox は result ではなく inputstr でキャンセル判定している'
    Assert-True ($macroText.Contains('(?i)Fetch-CleanupReport\.ttl$')) 'マクロは大小文字を区別せず Fetch-CleanupReport.ttl を置換する'
    Assert-True ($macroText.Contains("getenv 'SystemRoot' sysroot")) 'マクロは SystemRoot 環境変数から PowerShell パスを組み立てる'
    Assert-True ($macroText.Contains('cmd.exe /d /v:off /c')) 'マクロの共有サイズ取得は /v:off と先行リダイレクトを使う'
    Assert-True ($macroText.Contains('timeout = 0')) 'マクロは wait 後に timeout を 0 にリセットする'

    $macroDir = Join-Path $env:TEMP ('ttl-check-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $macroDir | Out-Null
    try {
        $harnessHead = "filecreate ofh param2`nfullscanned = -1`nfullfound = 0`nopenfailed = 0`nlocalnorm = param3`ncursize = -1`nfilestat localnorm cursize`ncall checkcomplete`nsprintf2 msg 'complete=%d openfailed=%d' complete openfailed`nfilewriteln ofh msg`nfileclose ofh`nend`n`n"
        $harnessPath = Join-Path $macroDir 'harness.ttl'
        [System.IO.File]::WriteAllBytes($harnessPath, $cp932.GetBytes($harnessHead + $macroText.Substring($subCheckStart)))

        $negHarnessHead = "filecreate ofh param2`nfullscanned = -1`nfullfound = 0`nopenfailed = 0`nlocalnorm = param3`ncursize = -100`ncall checkcomplete`nsprintf2 msg 'complete=%d openfailed=%d' complete openfailed`nfilewriteln ofh msg`nfileclose ofh`nend`n`n"
        $negHarnessPath = Join-Path $macroDir 'neg_harness.ttl'
        [System.IO.File]::WriteAllBytes($negHarnessPath, $cp932.GetBytes($negHarnessHead + $macroText.Substring($subCheckStart)))

        $regexHarness = @'
filecreate ofh param2
localnorm = param3
getver ttver '5.0'
if result >= 0 then
  regexoption 'UTF8'
else
  regexoption 'SJIS'
endif
strmatch localnorm '^([A-Za-z]:\\.*|\\\\[^\\]+\\[^\\]+.*)\\[^\\]+$'
if result = 0 then
  strmatch localnorm '^([A-Za-z]:\\)[^\\]+$'
endif
if result > 0 then
  filewriteln ofh groupmatchstr1
else
  filewriteln ofh 'NO_MATCH'
endif
fileclose ofh
end
'@ -replace "`r`n", "`n"
        $regexHarnessPath = Join-Path $macroDir 'regex_harness.ttl'
        [System.IO.File]::WriteAllBytes($regexHarnessPath, $cp932.GetBytes($regexHarness))

        $ciHarness = @'
filecreate ofh param2
ps1 = param3
getver ttver '5.0'
if result >= 0 then
  regexoption 'UTF8'
else
  regexoption 'SJIS'
endif
strreplace ps1 1 '(?i)Fetch-CleanupReport\.ttl$' 'Convert-CleanupReportToExcel.ps1'
if result = 1 then
  filewriteln ofh ps1
else
  filewriteln ofh 'NO_REPLACE'
endif
fileclose ofh
end
'@ -replace "`r`n", "`n"
        $ciHarnessPath = Join-Path $macroDir 'ci_harness.ttl'
        [System.IO.File]::WriteAllBytes($ciHarnessPath, $cp932.GetBytes($ciHarness))

        $sharedHarnessHead = "filecreate ofh param2`nlocalnorm = param3`nsztmpfile = param4`ngetver ttver '5.0'`nif result >= 0 then`n  regexoption 'UTF8'`nelse`n  regexoption 'SJIS'`nendif`ncall getsharedsize`nfilewriteln ofh cursize_str`nfileclose ofh`nend`n`n"
        $sharedSubText = $macroText.Substring($subSharedStart, $subCheckStart - $subSharedStart)
        $sharedHarnessPath = Join-Path $macroDir 'shared_harness.ttl'
        [System.IO.File]::WriteAllBytes($sharedHarnessPath, $cp932.GetBytes($sharedHarnessHead + $sharedSubText))

        $utf8NoBom = New-Object System.Text.UTF8Encoding $false
        $filler = ("E`tfront`tintra-web`tF`t/logs/front/logs/intra-web/app/file.log`t`t100`t100`t2026-11-20 00:00:00`t6`n" * 18000)
        $issueFiller = ("F`t失敗`t/logs/front/logs/intra-web/app/file.log`tPermission denied`n" * 18000)
        $cases = [ordered]@{
            'complete'          = @{ Text = "INVENTORY_TSV_BEGIN`n" + $filler + "INVENTORY_TSV_END`n`n================================================================================`n[削除実行結果]`nステータス: 削除を実行しました`n"; Expected = 'complete=1 openfailed=0' }
            'small_complete'    = @{ Text = "INVENTORY_TSV_BEGIN`nINVENTORY_TSV_END`n[削除実行結果]`nステータス: レポート出力のみ (削除未実行)`n"; Expected = 'complete=1 openfailed=0' }
            'crlf_complete'     = @{ Text = "INVENTORY_TSV_BEGIN`r`nINVENTORY_TSV_END`r`n[削除実行結果]`r`nステータス: 削除を実行しました`r`n"; Expected = 'complete=1 openfailed=0' }
            'crlf_no_newline'   = @{ Text = "INVENTORY_TSV_BEGIN`r`nINVENTORY_TSV_END`r`n[削除実行結果]`r`nステータス: 削除を"; Expected = 'complete=0 openfailed=0' }
            'end_only'          = @{ Text = "INVENTORY_TSV_BEGIN`nINVENTORY_TSV_END`n"; Expected = 'complete=0 openfailed=0' }
            'no_status'         = @{ Text = "INVENTORY_TSV_BEGIN`nINVENTORY_TSV_END`n`n[削除実行結果]`n"; Expected = 'complete=0 openfailed=0' }
            'status_no_newline' = @{ Text = "INVENTORY_TSV_BEGIN`nINVENTORY_TSV_END`n`n[削除実行結果]`nステータス: 削除を"; Expected = 'complete=0 openfailed=0' }
            'truncated'         = @{ Text = "INVENTORY_TSV_BEGIN`n" + $filler; Expected = 'complete=0 openfailed=0' }
            'pathonly'          = @{ Text = "/logs/INVENTORY_TSV_END`n" + $filler + "`n[削除実行結果]`nステータス: 削除を実行しました`n"; Expected = 'complete=0 openfailed=0' }
            'large_after_end'   = @{ Text = "INVENTORY_TSV_BEGIN`nINVENTORY_TSV_END`n`n[削除実行結果]`nステータス: 削除を実行しました`n`n[削除失敗・スキップ詳細]`n" + $issueFiller; Expected = 'complete=1 openfailed=0' }
        }

        $openFile = Join-Path $macroDir 'writer_open.txt'
        $openTmp = Join-Path $macroDir 'sz_out.tmp'
        $smallBangDir = Join-Path $macroDir 'sz!bang'
        New-Item -ItemType Directory -Path $smallBangDir | Out-Null
        $fiveByteFile = Join-Path $smallBangDir 'five!b.txt'
        [System.IO.File]::WriteAllText($fiveByteFile, '12345', $utf8NoBom)
        $openStream = [System.IO.File]::Open($openFile, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::Read)
        try {
            $openBytes = New-Object byte[] 54321
            $openStream.Write($openBytes, 0, $openBytes.Length)
            $openStream.Flush()

            foreach ($ttpmacro in $ttpmacros) {
                $ttTag = Split-Path -Leaf (Split-Path -Parent $ttpmacro)
                foreach ($name in $cases.Keys) {
                    $dataPath = Join-Path $macroDir ($name + '.txt')
                    if (-not (Test-Path -LiteralPath $dataPath)) {
                        [System.IO.File]::WriteAllText($dataPath, $cases[$name].Text, $utf8NoBom)
                    }
                    $outPath = Join-Path $macroDir ($ttTag + '_' + $name + '.out')
                    $proc = Start-Process -FilePath $ttpmacro -ArgumentList @('/V', ('"' + $harnessPath + '"'), ('"' + $outPath + '"'), ('"' + $dataPath + '"')) -PassThru
                    if (-not $proc.WaitForExit(90000)) {
                        Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
                        Write-Fail "受信完了判定 ($ttTag/$name) が時間内に終わらない"
                        continue
                    }
                    $got = ''
                    if (Test-Path -LiteralPath $outPath) {
                        $got = ([string](Get-Content -LiteralPath $outPath -Raw)).Trim()
                    }
                    Assert-Equal $got $cases[$name].Expected "受信完了判定 ($ttTag/$name)"
                }

                # 2GB超 (cursize < 0) オーバーフロー時でも負シークせず完了判定できる
                $negOut = Join-Path $macroDir ($ttTag + '_neg_cursize.out')
                $smallDataPath = Join-Path $macroDir 'small_complete.txt'
                $proc = Start-Process -FilePath $ttpmacro -ArgumentList @('/V', ('"' + $negHarnessPath + '"'), ('"' + $negOut + '"'), ('"' + $smallDataPath + '"')) -PassThru
                if (-not $proc.WaitForExit(30000)) {
                    Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
                    Write-Fail "cursize負値判定 ($ttTag) が時間内に終わらない"
                }
                else {
                    $gotNeg = ([string](Get-Content -LiteralPath $negOut -Raw)).Trim()
                    Assert-Equal $gotNeg 'complete=1 openfailed=0' "cursize負値(2GB超想定)でも安全に完了判定 ($ttTag)"
                }

                # 親フォルダ切り出し (表・あ・ASCII・ドライブルート・UNC・相対パス拒否)
                foreach ($pair in @(
                        @{ Input = 'C:\Temp\表\delete_target_list.txt'; Expected = 'C:\Temp\表'; Label = '表' },
                        @{ Input = 'C:\Temp\あ\delete_target_list.txt'; Expected = 'C:\Temp\あ'; Label = 'あ' },
                        @{ Input = 'C:\Temp\ascii\delete_target_list.txt'; Expected = 'C:\Temp\ascii'; Label = 'ASCII' },
                        @{ Input = 'C:\delete_target_list.txt'; Expected = 'C:\'; Label = 'DriveRoot' },
                        @{ Input = '\\server\share\delete_target_list.txt'; Expected = '\\server\share'; Label = 'UNCRoot' },
                        @{ Input = '\\server\share\sub\delete_target_list.txt'; Expected = '\\server\share\sub'; Label = 'UNCSub' },
                        @{ Input = 'sub\delete_target_list.txt'; Expected = 'NO_MATCH'; Label = 'RelativeReject' },
                        @{ Input = '\\server\delete_target_list.txt'; Expected = 'NO_MATCH'; Label = 'BadUNCReject' }
                    )) {
                    $rOut = Join-Path $macroDir ($ttTag + '_rx_' + $pair.Label + '.out')
                    $proc = Start-Process -FilePath $ttpmacro -ArgumentList @('/V', ('"' + $regexHarnessPath + '"'), ('"' + $rOut + '"'), ('"' + $pair.Input + '"')) -PassThru
                    if (-not $proc.WaitForExit(30000)) {
                        Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
                        Write-Fail "親フォルダ切り出し ($ttTag/$($pair.Label)) が時間内に終わらない"
                        continue
                    }
                    $gotBytes = [System.IO.File]::ReadAllBytes($rOut)
                    # TT5 は UTF-8、TT4 は CP932 で書き出すためデコードして照合
                    $gotText = if ($ttTag -match '5') { $utf8NoBom.GetString($gotBytes).Trim() } else { $cp932.GetString($gotBytes).Trim() }
                    Assert-Equal $gotText $pair.Expected "親フォルダ切り出し ($ttTag/$($pair.Label))"
                }

                # 大小文字を問わない Fetch-CleanupReport.ttl -> Convert-CleanupReportToExcel.ps1 置換
                $ciOut = Join-Path $macroDir ($ttTag + '_ci.out')
                $proc = Start-Process -FilePath $ttpmacro -ArgumentList @('/V', ('"' + $ciHarnessPath + '"'), ('"' + $ciOut + '"'), '"C:\Temp\表\fetch-cleanupreport.ttl"') -PassThru
                if (-not $proc.WaitForExit(30000)) {
                    Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
                    Write-Fail "大文字小文字無視置換 ($ttTag) が時間内に終わらない"
                }
                else {
                    $ciBytes = [System.IO.File]::ReadAllBytes($ciOut)
                    $ciText = if ($ttTag -match '5') { $utf8NoBom.GetString($ciBytes).Trim() } else { $cp932.GetString($ciBytes).Trim() }
                    Assert-Equal $ciText 'C:\Temp\表\Convert-CleanupReportToExcel.ps1' "小文字 ttl パスの置換 ($ttTag)"
                }

                # 書き込み中ファイルへの共有サイズ取得
                $sOut = Join-Path $macroDir ($ttTag + '_shared.out')
                $proc = Start-Process -FilePath $ttpmacro -ArgumentList @('/V', ('"' + $sharedHarnessPath + '"'), ('"' + $sOut + '"'), ('"' + $openFile + '"'), ('"' + $openTmp + '"')) -PassThru
                if (-not $proc.WaitForExit(30000)) {
                    Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
                    Write-Fail "共有サイズ取得 ($ttTag) が時間内に終わらない"
                    continue
                }
                $gotSz = ([string](Get-Content -LiteralPath $sOut -Raw)).Trim()
                Assert-Equal $gotSz '54321' "書き込み中ファイルの共有サイズ取得 ($ttTag)"
                Assert-True (-not (Test-Path -LiteralPath $openTmp)) "共有サイズ取得後の一時ファイルを削除 ($ttTag)"

                # 1桁バイト数 (5バイト) + ! を含むパスの共有サイズ取得 (5> リダイレクト誤解釈防止)
                $s5Out = Join-Path $macroDir ($ttTag + '_shared5.out')
                $proc = Start-Process -FilePath $ttpmacro -ArgumentList @('/V', ('"' + $sharedHarnessPath + '"'), ('"' + $s5Out + '"'), ('"' + $fiveByteFile + '"'), ('"' + $openTmp + '"')) -PassThru
                if (-not $proc.WaitForExit(30000)) {
                    Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
                    Write-Fail "1桁サイズ共有取得 ($ttTag) が時間内に終わらない"
                    continue
                }
                $gotSz5 = ([string](Get-Content -LiteralPath $s5Out -Raw)).Trim()
                Assert-Equal $gotSz5 '5' "1桁(5B)かつ感嘆符付きパスの共有サイズ取得 ($ttTag)"
            }
        }
        finally {
            $openStream.Dispose()
        }
    }
    finally {
        Remove-Item -LiteralPath $macroDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}
}

Write-Host ''
Write-Host ("テスト結果サマリ: PASS={0}, FAIL={1}" -f $script:PassCount, $script:FailCount)
if ($script:FailCount -gt 0) {
    exit 1
}
exit 0
