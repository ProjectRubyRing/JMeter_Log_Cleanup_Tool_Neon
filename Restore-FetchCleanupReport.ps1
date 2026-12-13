#Requires -Version 5.1
<#
.SYNOPSIS
  GitHub のコピーボタンでクリップボードへ入れた Base64 から、Fetch-CleanupReport.ttl をバイト単位で復元します。

.DESCRIPTION
  Fetch-CleanupReport.ttl は Tera Term 4 向けの CP932 (Shift_JIS) です。
  GitHub の Web 画面でそのファイル自体をコピーすると、UTF-8 として扱われて日本語が崩れます。
  Fetch-CleanupReport.ttl.b64 は同じ内容の Base64 で、中身は ASCII です。
  GitHub のコピーボタンはファイル全体をクリップボードへ入れます。末尾の改行、CRLF、BOM、
  ゼロ幅文字が付いても、空白を除いた Base64 をデコードし、ヘッダの SHA-256 と一致するときだけ書き出します。

.PARAMETER SourceFile
  Base64 ファイル。省略時はクリップボードを読みます。

.PARAMETER FromClipboard
  クリップボードのテキストをデコードします。SourceFile が無いときの既定動作です。

.PARAMETER Destination
  書き出す ttl。省略時は、このスクリプトと同じフォルダの Fetch-CleanupReport.ttl です。

.EXAMPLE
  .\Restore-FetchCleanupReport.bat

.EXAMPLE
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Restore-FetchCleanupReport.ps1 -FromClipboard
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$SourceFile,

    [Parameter(Mandatory = $false)]
    [switch]$FromClipboard,

    [Parameter(Mandatory = $false)]
    [string]$Destination
)

$script:TtlPrefix = [System.Text.Encoding]::ASCII.GetBytes("; Fetch-CleanupReport.ttl`n")

function Get-Sha256Hex {
    param([byte[]]$Bytes)
    $algorithm = [System.Security.Cryptography.SHA256]::Create()
    try {
        $hash = $algorithm.ComputeHash($Bytes)
    }
    finally {
        $algorithm.Dispose()
    }
    $sb = New-Object System.Text.StringBuilder
    foreach ($byte in $hash) {
        [void]$sb.Append($byte.ToString('x2'))
    }
    return $sb.ToString()
}

function Test-SameBytes {
    param([byte[]]$Left, [byte[]]$Right)
    if ($null -eq $Left -or $null -eq $Right) {
        return $false
    }
    if ($Left.Length -ne $Right.Length) {
        return $false
    }
    for ($i = 0; $i -lt $Left.Length; $i++) {
        if ($Left[$i] -ne $Right[$i]) {
            return $false
        }
    }
    return $true
}

function New-FetchCleanupReportTtlBase64Text {
    param([byte[]]$Bytes)
    $sha = Get-Sha256Hex -Bytes $Bytes
    $raw = [Convert]::ToBase64String($Bytes)
    $wrapped = New-Object System.Collections.Generic.List[string]
    for ($i = 0; $i -lt $raw.Length; $i += 76) {
        $len = [int][Math]::Min(76, $raw.Length - $i)
        [void]$wrapped.Add($raw.Substring($i, $len))
    }
    $header = @(
        '# Fetch-CleanupReport.ttl'
        '# source-encoding: cp932'
        '# line-ending: lf'
        ('# byte-length: {0}' -f $Bytes.Length)
        ('# sha256: {0}' -f $sha)
        '# Copy this entire file with the GitHub copy button, then run Restore-FetchCleanupReport.bat.'
        '#'
    )
    $all = New-Object System.Collections.Generic.List[string]
    foreach ($line in $header) {
        [void]$all.Add($line)
    }
    foreach ($line in $wrapped) {
        [void]$all.Add($line)
    }
    return (($all -join "`n") + "`n")
}

function Get-ClipboardTextRaw {
    $text = $null
    try {
        $text = Get-Clipboard -Raw -ErrorAction Stop
    }
    catch {
        $text = $null
    }
    if ($text -is [string] -and $text.Length -gt 0) {
        return [string]$text
    }
    Add-Type -AssemblyName System.Windows.Forms
    $apartment = [System.Threading.Thread]::CurrentThread.GetApartmentState()
    if ($apartment -eq [System.Threading.ApartmentState]::STA -and [System.Windows.Forms.Clipboard]::ContainsText()) {
        $formText = [System.Windows.Forms.Clipboard]::GetText()
        if (-not [string]::IsNullOrEmpty($formText)) {
            return [string]$formText
        }
    }
    throw 'クリップボードにテキストがありません。GitHub で Fetch-CleanupReport.ttl.b64 のコピーボタンを押してから、もう一度実行してください。'
}

function ConvertFrom-GitHubCopiedBase64 {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) {
        throw 'Base64 のテキストが空です。GitHub のコピーボタンで Fetch-CleanupReport.ttl.b64 をファイルごとコピーしてください。'
    }
    $normalized = $Text
    foreach ($drop in @([char]0xFEFF, [char]0, [char]0x200B, [char]0x200C, [char]0x200D, [char]0x2060, [char]0x00A0)) {
        $normalized = $normalized.Replace([string]$drop, '')
    }
    $normalized = $normalized.Replace([string][char]0x2028, "`n").Replace([string][char]0x2029, "`n")
    $normalized = $normalized.Replace("`r`n", "`n").Replace("`r", "`n")
    # PowerShell 7 の -split に負の上限を渡すと、末尾から指定数の要素だけに分割される。
    $lines = $normalized.Split([char]10)

    $declaredSha = ''
    $declaredLength = [int64]-1
    $payload = New-Object System.Text.StringBuilder
    $lineNumber = 0
    foreach ($line in $lines) {
        $lineNumber++
        $trim = $line.Trim()
        if ($trim.Length -eq 0) {
            continue
        }
        if ($trim.StartsWith('#')) {
            if ($trim -match '^#\s*sha256:\s*([0-9a-fA-F]{64})\s*$') {
                $found = $Matches[1].ToLowerInvariant()
                if ($declaredSha -ne '' -and $declaredSha -ne $found) {
                    throw 'sha256 行が複数あり、値が一致しません。ファイル全体をコピーし直してください。'
                }
                $declaredSha = $found
            }
            elseif ($trim -match '^#\s*byte-length:\s*(\d+)\s*$') {
                $parsedLength = [int64]0
                if (-not [int64]::TryParse($Matches[1], [ref]$parsedLength)) {
                    throw 'byte-length 行の数値が範囲外です。ファイル全体をコピーし直してください。'
                }
                if ($declaredLength -ge 0 -and $declaredLength -ne $parsedLength) {
                    throw 'byte-length 行が複数あり、値が一致しません。ファイル全体をコピーし直してください。'
                }
                $declaredLength = $parsedLength
            }
            continue
        }
        if ($trim.StartsWith('-----')) {
            continue
        }
        $body = $trim
        $marker = $body.IndexOf('base64,')
        if ($marker -ge 0) {
            $body = $body.Substring($marker + 7)
        }
        if ($body.Length -eq 0) {
            continue
        }
        if ($body -notmatch '^[A-Za-z0-9+/]+=*$') {
            throw "Base64 として読めない文字があります ($lineNumber 行目)。ファイル全体をコピーし直してください。"
        }
        [void]$payload.Append($body)
    }

    $encoded = $payload.ToString()
    if ($encoded.Length -eq 0) {
        throw 'Base64 の本体がありません。GitHub のコピーボタンでファイル全体をコピーしてください。'
    }
    if ($declaredSha -eq '') {
        throw 'sha256 行がありません。GitHub のコピーボタンで Fetch-CleanupReport.ttl.b64 をファイル全体コピーしてください。'
    }
    $remainder = $encoded.Length % 4
    if ($remainder -ne 0) {
        throw 'Base64 の長さが不正です。コピーが途中で切れていないか確認してください。'
    }

    try {
        $bytes = [Convert]::FromBase64String($encoded)
    }
    catch {
        throw 'Base64 のデコードに失敗しました。コピーが途中で切れていないか確認してください。'
    }
    if ($null -eq $bytes) {
        $bytes = New-Object byte[] 0
    }
    $actualSha = Get-Sha256Hex -Bytes $bytes
    if ($actualSha -ne $declaredSha) {
        throw "SHA-256 が一致しません。コピーが欠けているため、ttl ファイルは書き出していません。期待値=$declaredSha 実際=$actualSha"
    }
    if ($declaredLength -ge 0 -and $bytes.Length -ne $declaredLength) {
        throw "バイト数が一致しません。期待値=$declaredLength 実際=$($bytes.Length)"
    }
    if ($bytes.Length -lt $script:TtlPrefix.Length) {
        throw 'デコード結果が Fetch-CleanupReport.ttl ではありません。'
    }
    for ($i = 0; $i -lt $script:TtlPrefix.Length; $i++) {
        if ($bytes[$i] -ne $script:TtlPrefix[$i]) {
            throw 'デコード結果が Fetch-CleanupReport.ttl ではありません。'
        }
    }
    return [pscustomobject]@{
        Bytes           = $bytes
        Sha256          = $actualSha
        DeclaredSha256  = $declaredSha
        DeclaredLength  = $declaredLength
    }
}

function Resolve-ProviderPath {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) {
        return ''
    }
    if ($null -ne $ExecutionContext -and $null -ne $ExecutionContext.SessionState) {
        return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    }
    return [System.IO.Path]::GetFullPath($Path)
}

function Write-FetchCleanupReportTtl {
    param(
        [byte[]]$Bytes,
        [string]$Path
    )
    $fullPath = Resolve-ProviderPath -Path $Path
    if ([string]::IsNullOrWhiteSpace($fullPath)) {
        throw '書き出し先のパスを指定してください。'
    }
    if (Test-Path -LiteralPath $fullPath -PathType Container) {
        throw "書き出し先がフォルダになっています。ファイルパスを指定してください: $fullPath"
    }
    $directory = [System.IO.Path]::GetDirectoryName($fullPath)
    if ([string]::IsNullOrWhiteSpace($directory)) {
        throw '書き出し先のフォルダを決められません。'
    }
    [void][System.IO.Directory]::CreateDirectory($directory)
    $temp = Join-Path $directory ('.restore-' + [guid]::NewGuid().ToString('N').Substring(0, 12) + '.tmp')
    try {
        [System.IO.File]::WriteAllBytes($temp, $Bytes)
        if (Test-Path -LiteralPath $fullPath) {
            # $null は空文字になる。NullString だとバックアップ無しの Replace になる。
            try {
                [System.IO.File]::Replace($temp, $fullPath, [NullString]::Value)
            }
            catch [System.UnauthorizedAccessException] {
                # ACL の再設定が許可されない場合も、所有者・グループ・アクセス権が
                # 既に一致する場合に限り、メタデータの結合を必須にせず置換する。
                $existingAcl = (Get-Acl -LiteralPath $fullPath -ErrorAction Stop).Sddl
                $tempAcl = (Get-Acl -LiteralPath $temp -ErrorAction Stop).Sddl
                if ([string]::IsNullOrEmpty($existingAcl) -or $existingAcl -cne $tempAcl) { throw }
                [System.IO.File]::Replace($temp, $fullPath, [NullString]::Value, $true)
            }
        }
        else {
            [System.IO.File]::Move($temp, $fullPath)
        }
    }
    catch {
        if (Test-Path -LiteralPath $temp) {
            Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue
        }
        throw
    }
    $written = [System.IO.File]::ReadAllBytes($fullPath)
    if (-not (Test-SameBytes -Left $written -Right $Bytes)) {
        throw '書き込んだ ttl ファイルを読み戻すと、デコード結果と一致しませんでした。'
    }
}

if ($MyInvocation.InvocationName -ne '.') {
    Set-StrictMode -Version 2.0
    $ErrorActionPreference = 'Stop'
    try {
        if (-not [string]::IsNullOrWhiteSpace($SourceFile) -and $FromClipboard) {
            throw '-SourceFile と -FromClipboard は同時に指定できません。'
        }
        if ([string]::IsNullOrWhiteSpace($Destination)) {
            $Destination = Join-Path $PSScriptRoot 'Fetch-CleanupReport.ttl'
        }
        else {
            $Destination = Resolve-ProviderPath -Path $Destination
        }
        $text = ''
        if (-not [string]::IsNullOrWhiteSpace($SourceFile)) {
            $resolvedSource = Resolve-ProviderPath -Path $SourceFile
            if (-not (Test-Path -LiteralPath $resolvedSource -PathType Leaf)) {
                throw "Base64 ファイルが見つかりません: $SourceFile"
            }
            if ([string]::Equals($resolvedSource, $Destination, [StringComparison]::OrdinalIgnoreCase)) {
                throw '復元元と書き出し先が同じです。別のファイルを指定してください。'
            }
            $text = [System.IO.File]::ReadAllText($resolvedSource)
        }
        else {
            $text = Get-ClipboardTextRaw
        }
        $decoded = ConvertFrom-GitHubCopiedBase64 -Text $text
        Write-FetchCleanupReportTtl -Bytes $decoded.Bytes -Path $Destination
        Write-Output $Destination
        Write-Output ('bytes: {0}' -f $decoded.Bytes.Length)
        Write-Output ('sha256: {0}' -f $decoded.Sha256)
        exit 0
    }
    catch {
        [Console]::Error.WriteLine('[ERROR] ' + $_.Exception.Message)
        exit 1
    }
}
