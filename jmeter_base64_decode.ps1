<#
.SYNOPSIS
    jmeter_base64_decode.ps1 - restores files (xlsx etc.) from "<name>_base64.txt"
    (Windows 11 / Windows PowerShell 5.1, also PowerShell 7).

.DESCRIPTION
    The usage guide, the input template and the report guide of this tool are also
    written as Base64 text (one line, no line breaks) next to each xlsx:
        docs\JMeter_Scrn_Usage_Guide.xlsx  <->  docs\JMeter_Scrn_Usage_Guide_base64.txt
    This script converts such Base64 text back to the original file, byte for byte.

    This file contains only ASCII characters (Japanese messages are written as \uXXXX
    escapes), so it runs on Windows PowerShell 5.1 even after it is copied from a web
    page and saved with Notepad as UTF-8 without BOM.

.PARAMETER InputPath
    A "<name>_base64.txt" file, or a folder that contains such files.
    Omitted: the "docs" and "input" folders next to this script (only files whose
    output does not exist yet, unless -Force is given).
.PARAMETER OutFile
    Output file (only for one input file or -Clipboard).
    Default: "<name>" + the extension detected from the content, next to the input file.
.PARAMETER OutDir
    Output folder (default: the folder of each input file / the current folder for -Clipboard).
.PARAMETER Clipboard
    Reads the Base64 text from the clipboard (e.g. "Copy raw file" on GitHub).
.PARAMETER Recurse
    Also searches the subfolders when InputPath is a folder.
.PARAMETER Force
    Overwrites existing output files (default: existing files are kept).

.EXAMPLE
    .\jmeter_base64_decode.bat
.EXAMPLE
    .\jmeter_base64_decode.bat docs\JMeter_Scrn_Usage_Guide_base64.txt
.EXAMPLE
    .\jmeter_base64_decode.bat -Clipboard -OutFile JMeter_Scrn_Usage_Guide.xlsx
#>
[CmdletBinding()]
param(
    [Parameter(Position = 0)][string]$InputPath,
    [string]$OutFile,
    [string]$OutDir,
    [switch]$Clipboard,
    [switch]$Recurse,
    [switch]$Force,
    [Alias('h')][switch]$Help
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
$script:Version = '1.0.0'
$script:Suffix = '_base64.txt'

# "\uXXXX" -> character (messages are kept ASCII-only in this file)
function T([string]$s) {
    return [regex]::Replace($s, '\\u([0-9a-fA-F]{4})', { param($m) [string][char][Convert]::ToInt32($m.Groups[1].Value, 16) })
}
function Write-Info([string]$msg) { Write-Host ('[INFO] ' + $msg) }
function Write-Ok([string]$msg) { Write-Host ('[OK]   ' + $msg) -ForegroundColor Green }
function Write-Skip([string]$msg) { Write-Host ('[SKIP] ' + $msg) -ForegroundColor Yellow }
function Write-Err([string]$msg) { Write-Host ('[ERROR] ' + $msg) -ForegroundColor Red }

function Show-Usage {
    $lines = @(
        ('jmeter_base64_decode.ps1 ' + $script:Version + ' - ' + (T 'xlsx\u540d_base64.txt\uff08Base64 \u306e\u6587\u5b57\u5217\uff09\u304b\u3089\u3001\u5143\u306e\u30d5\u30a1\u30a4\u30eb\uff08xlsx \u306a\u3069\uff09\u3092\u5fa9\u5143\u3057\u307e\u3059')),
        '',
        (T '\u4f7f\u3044\u65b9:'),
        '  jmeter_base64_decode.bat',
        ('      ' + (T '\u3053\u306e\u30b9\u30af\u30ea\u30d7\u30c8\u3068\u540c\u3058\u30d5\u30a9\u30eb\u30c0\u306e docs\u30fbinput \u306b\u3042\u308b *_base64.txt \u306e\u3046\u3061\u3001\u5fa9\u5143\u5148\u304c\u307e\u3060\u7121\u3044\u3082\u306e\u3092\u5fa9\u5143\u3057\u307e\u3059')),
        '  jmeter_base64_decode.bat <name>_base64.txt [-OutFile <file>] [-Force]',
        ('      ' + (T '\u6307\u5b9a\u3057\u305f\u30d5\u30a1\u30a4\u30eb\u3092\u5fa9\u5143\u3057\u307e\u3059\uff08\u65e2\u5b9a\u306e\u51fa\u529b\u5148: \u540c\u3058\u30d5\u30a9\u30eb\u30c0\u306e <name>.xlsx \u306a\u3069\u3002\u62e1\u5f35\u5b50\u306f\u5185\u5bb9\u304b\u3089\u5224\u5b9a\uff09')),
        '  jmeter_base64_decode.bat <folder> [-Recurse] [-OutDir <folder>] [-Force]',
        ('      ' + (T '\u30d5\u30a9\u30eb\u30c0\u306e\u4e2d\u306e\u3059\u3079\u3066\u306e *_base64.txt \u3092\u5fa9\u5143\u3057\u307e\u3059\uff08-Recurse: \u30b5\u30d6\u30d5\u30a9\u30eb\u30c0\u3082\uff09')),
        '  jmeter_base64_decode.bat -Clipboard [-OutFile <file>] [-Force]',
        ('      ' + (T '\u30af\u30ea\u30c3\u30d7\u30dc\u30fc\u30c9\u306e Base64 \u6587\u5b57\u5217\uff08GitHub \u306e Copy raw file \u3067\u30b3\u30d4\u30fc\u3057\u305f\u3082\u306e\uff09\u304b\u3089\u5fa9\u5143\u3057\u307e\u3059')),
        '',
        (T '\u30aa\u30d7\u30b7\u30e7\u30f3:'),
        ('  -OutFile <file>  ' + (T '\u51fa\u529b\u3059\u308b\u30d5\u30a1\u30a4\u30eb\uff08\u5165\u529b\u304c 1 \u3064\u306e\u5834\u5408\u30fb-Clipboard \u306e\u5834\u5408\uff09')),
        ('  -OutDir <folder> ' + (T '\u51fa\u529b\u5148\u306e\u30d5\u30a9\u30eb\u30c0\uff08\u65e2\u5b9a: \u5165\u529b\u30d5\u30a1\u30a4\u30eb\u306e\u30d5\u30a9\u30eb\u30c0\u3002-Clipboard \u306f\u73fe\u5728\u306e\u30d5\u30a9\u30eb\u30c0\uff09')),
        ('  -Force           ' + (T '\u540c\u3058\u540d\u524d\u306e\u30d5\u30a1\u30a4\u30eb\u304c\u3042\u3063\u3066\u3082\u4e0a\u66f8\u304d\u3057\u307e\u3059\uff08\u65e2\u5b9a: \u4e0a\u66f8\u304d\u3057\u306a\u3044\uff09')),
        ('  -Help            ' + (T '\u3053\u306e\u4f7f\u3044\u65b9\u3092\u8868\u793a\u3057\u307e\u3059')),
        '',
        (T '\u4f8b:'),
        '  jmeter_base64_decode.bat docs\JMeter_Scrn_Usage_Guide_base64.txt',
        '  jmeter_base64_decode.bat input\scrn_definition_base64.txt -OutFile C:\work\scrn_definition.xlsx',
        '  jmeter_base64_decode.bat -Clipboard -OutFile JMeter_Scrn_Usage_Guide.xlsx'
    )
    foreach ($l in $lines) { Write-Host $l }
}

function FullPath([string]$p) {
    return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($p)
}

# Base64 text -> bytes. Accepts a BOM, line breaks, spaces, surrounding quotes,
# a "data:...;base64," prefix, URL-safe characters (-_) and missing padding.
function ConvertFrom-Base64Text([string]$text) {
    if ($null -eq $text) { $text = '' }
    $t = $text.Trim([char]0xFEFF, ' ', "`t", "`r", "`n", '"', "'")
    $comma = $t.IndexOf(',')
    if ($t.StartsWith('data:') -and $comma -gt 0) { $t = $t.Substring($comma + 1) }
    $t = [regex]::Replace($t, '\s+', '')
    $t = $t.Replace('-', '+').Replace('_', '/')
    if ($t.Length -eq 0) { throw (T 'Base64 \u306e\u6587\u5b57\u5217\u304c\u7a7a\u3067\u3059') }
    $bad = [regex]::Match($t, '[^A-Za-z0-9+/=]')
    if ($bad.Success) {
        throw ((T 'Base64 \u306b\u4f7f\u3048\u306a\u3044\u6587\u5b57\u304c\u3042\u308a\u307e\u3059\uff08{0} \u6587\u5b57\u76ee: {1}\uff09\u3002xlsx\u540d_base64.txt \u306e\u5185\u5bb9\u3092\u305d\u306e\u307e\u307e\uff08\u5168\u90e8\uff09\u30b3\u30d4\u30fc\u3057\u305f\u304b\u78ba\u304b\u3081\u3066\u304f\u3060\u3055\u3044') -f ($bad.Index + 1), $bad.Value)
    }
    $raw = $t.TrimEnd('=')
    $padding = (4 - $raw.Length % 4) % 4
    if ($raw.Length -eq 0 -or $padding -eq 3 -or ($t.Length - $raw.Length) -gt $padding) {
        throw (T 'Base64 \u306e\u6587\u5b57\u5217\u306e\u9577\u3055\u3001\u307e\u305f\u306f\u672b\u5c3e\u306e = \u306e\u6570\u304c\u6b63\u3057\u304f\u3042\u308a\u307e\u305b\u3093\u3002')
    }
    # Preserve the byte array even when the decoded file is a single byte.
    return ,([Convert]::FromBase64String($raw + ('=' * $padding)))
}

# file type from the first bytes (and the ZIP entries for Office files)
function Get-ContentKind([byte[]]$bytes) {
    $kind = @{ Ext = '.bin'; Name = (T '\u4e0d\u660e\u306a\u5f62\u5f0f'); Zip = $false; Valid = $true; Note = '' }
    if ($bytes.Length -ge 4 -and $bytes[0] -eq 0x50 -and $bytes[1] -eq 0x4B -and $bytes[2] -eq 0x03 -and $bytes[3] -eq 0x04) {
        $kind.Zip = $true; $kind.Ext = '.zip'; $kind.Name = 'ZIP'
        $names = Get-ZipEntryNames $bytes
        if ($null -eq $names) {
            $kind.Valid = $false
            $kind.Note = (T 'ZIP \u306e\u69cb\u9020\u3092\u8aad\u307f\u53d6\u308c\u307e\u305b\u3093\uff08\u6587\u5b57\u5217\u306e\u4e00\u90e8\u304c\u6b20\u3051\u3066\u3044\u308b\u53ef\u80fd\u6027\u304c\u3042\u308a\u307e\u3059\uff09')
        } elseif ($names -contains '[Content_Types].xml') {
            if ($names -contains 'xl/workbook.xml') { $kind.Ext = '.xlsx'; $kind.Name = 'Excel (xlsx)' }
            elseif ($names -contains 'word/document.xml') { $kind.Ext = '.docx'; $kind.Name = 'Word (docx)' }
            elseif ($names -contains 'ppt/presentation.xml') { $kind.Ext = '.pptx'; $kind.Name = 'PowerPoint (pptx)' }
        }
    } elseif ($bytes.Length -ge 5 -and [System.Text.Encoding]::ASCII.GetString($bytes, 0, 5) -eq '%PDF-') {
        $kind.Ext = '.pdf'; $kind.Name = 'PDF'
    } elseif ($bytes.Length -ge 8 -and $bytes[0] -eq 0x89 -and $bytes[1] -eq 0x50 -and $bytes[2] -eq 0x4E -and $bytes[3] -eq 0x47) {
        $kind.Ext = '.png'; $kind.Name = 'PNG'
    }
    return $kind
}

# names of the entries of a ZIP archive in memory ($null if it cannot be read)
function Get-ZipEntryNames([byte[]]$bytes) {
    $ms = $null
    $zip = $null
    try {
        Add-Type -AssemblyName System.IO.Compression -ErrorAction Stop
        $ms = New-Object System.IO.MemoryStream(, $bytes)
        $zip = New-Object System.IO.Compression.ZipArchive($ms, [System.IO.Compression.ZipArchiveMode]::Read)
        $list = New-Object System.Collections.Generic.List[string]
        foreach ($e in $zip.Entries) { $list.Add($e.FullName) }
        return , $list.ToArray()
    } catch {
        return $null
    } finally {
        if ($null -ne $zip) { $zip.Dispose() }
        if ($null -ne $ms) { $ms.Dispose() }
    }
}

function Get-Sha256([byte[]]$bytes) {
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try { return ([BitConverter]::ToString($sha.ComputeHash($bytes))).Replace('-', '') } finally { $sha.Dispose() }
}

# decodes one Base64 text and writes the file. Returns 'ok' / 'skip' / 'error'
function Restore-One([string]$text, [string]$source, [string]$outPath, [string]$defaultDir, [string]$defaultStem) {
    try {
        $bytes = ConvertFrom-Base64Text $text
    } catch {
        Write-Err ($source + ': ' + $_.Exception.Message)
        return 'error'
    }
    $kind = Get-ContentKind $bytes
    if (-not $outPath) {
        $dir = $defaultDir
        if ($OutDir) { $dir = FullPath $OutDir }
        $outPath = Join-Path $dir ($defaultStem + $kind.Ext)
    } else {
        $outPath = FullPath $outPath
    }
    if (-not $kind.Valid) {
        Write-Err ($source + ': ' + $kind.Note)
        return 'error'
    }
    if ($outPath.ToLowerInvariant().EndsWith('.xlsx') -and $kind.Ext -ne '.xlsx') {
        Write-Err ($source + ': ' + ((T '\u5185\u5bb9\u304c xlsx \u306e\u5f62\u3067\u306f\u3042\u308a\u307e\u305b\u3093\uff08\u5224\u5b9a: {0}\uff09\u3002\u30b3\u30d4\u30fc\u3057\u305f\u6587\u5b57\u5217\u304c\u6b63\u3057\u3044\u304b\u78ba\u304b\u3081\u3066\u304f\u3060\u3055\u3044') -f $kind.Name))
        return 'error'
    }
    if ([IO.Directory]::Exists($outPath) -or $outPath -eq $source) {
        Write-Err ((T '\u5fa9\u5143\u5148\u306b\u306f\u5165\u529b\u30d5\u30a1\u30a4\u30eb\u3084\u30d5\u30a9\u30eb\u30c0\u3068\u7570\u306a\u308b\u30d5\u30a1\u30a4\u30eb\u540d\u3092\u6307\u5b9a\u3057\u3066\u304f\u3060\u3055\u3044\u3002') + ' ' + $outPath)
        return 'error'
    }
    if ((Test-Path -LiteralPath $outPath) -and -not $Force) {
        Write-Skip ((T '{0} \u306f\u65e2\u306b\u3042\u308b\u305f\u3081\u5fa9\u5143\u3057\u307e\u305b\u3093\uff08\u4e0a\u66f8\u304d\u3059\u308b\u5834\u5408\u306f -Force\uff09') -f $outPath)
        return 'skip'
    }
    $parent = [System.IO.Path]::GetDirectoryName($outPath)
    if ($parent -and -not (Test-Path -LiteralPath $parent)) { [void](New-Item -ItemType Directory -Path $parent -Force) }
    # Keep the original until the replacement is ready. Move never overwrites a concurrent writer.
    $tmp = Join-Path $parent ([IO.Path]::GetRandomFileName())
    $stream = [IO.File]::Open($tmp, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
    try {
        try { $stream.Write($bytes, 0, $bytes.Length) } finally { $stream.Dispose() }
        if ($Force -and [IO.File]::Exists($outPath)) {
            try {
                [IO.File]::Replace($tmp, $outPath, [NullString]::Value)
            } catch [System.UnauthorizedAccessException] {
                # As in jmeter_report, retry a metadata-copy failure only for matching ACLs.
                if ($env:OS -ne 'Windows_NT' -or ([IO.File]::GetAttributes($outPath) -band
                    ([IO.FileAttributes]::ReadOnly -bor [IO.FileAttributes]::ReparsePoint -bor [IO.FileAttributes]::Encrypted))) { throw }
                $getAcl = {
                    param([string]$file)
                    $acl = if ($PSVersionTable.PSEdition -eq 'Desktop') { [IO.File]::GetAccessControl($file) }
                           else { [IO.FileSystemAclExtensions]::GetAccessControl([IO.FileInfo]$file) }
                    return $acl.GetSecurityDescriptorSddlForm([System.Security.AccessControl.AccessControlSections]::All)
                }
                $destAcl = & $getAcl $outPath
                if (-not $destAcl -or $destAcl -cne (& $getAcl $tmp)) { throw }
                [IO.File]::Replace($tmp, $outPath, [NullString]::Value, $true)
            }
        } else {
            [IO.File]::Move($tmp, $outPath)
        }
    } finally {
        if ([IO.File]::Exists($tmp)) { [IO.File]::Delete($tmp) }
    }
    if ((New-Object System.IO.FileInfo($outPath)).Length -ne $bytes.Length) {
        Write-Err ((T '{0} \u306e\u66f8\u304d\u8fbc\u307f\u30b5\u30a4\u30ba\u304c\u4e00\u81f4\u3057\u307e\u305b\u3093') -f $outPath)
        return 'error'
    }
    Write-Ok ((T '{0} \u3092\u5fa9\u5143\u3057\u307e\u3057\u305f\uff08{1}\u30fb{2:N0} \u30d0\u30a4\u30c8\uff09') -f $outPath, $kind.Name, $bytes.Length)
    Write-Host ('       SHA-256: ' + (Get-Sha256 $bytes))
    return 'ok'
}

# "<name>_base64.txt" -> "<name>"
function Get-StemOf([string]$path) {
    $name = [System.IO.Path]::GetFileName($path)
    if ($name.ToLowerInvariant().EndsWith($script:Suffix)) { return $name.Substring(0, $name.Length - $script:Suffix.Length) }
    return [System.IO.Path]::GetFileNameWithoutExtension($name)
}

function Restore-File([string]$path, [string]$outPath) {
    $full = FullPath $path
    # A file that cannot be read or written is counted as an error; the remaining files are still restored.
    try {
        $text = [System.IO.File]::ReadAllText($full)
        return (Restore-One $text $full $outPath ([System.IO.Path]::GetDirectoryName($full)) (Get-StemOf $full))
    } catch {
        Write-Err ($full + ': ' + $_.Exception.Message)
        return 'error'
    }
}

# ---------------------------------------------------------------------------- main
$exitCode = 0
try {
    if ($Help) { Show-Usage; exit 0 }
    $results = New-Object System.Collections.Generic.List[string]
    if ($Clipboard) {
        if ($InputPath) { throw (T '-Clipboard \u3068\u5165\u529b\u30d5\u30a1\u30a4\u30eb\u306f\u540c\u6642\u306b\u6307\u5b9a\u3067\u304d\u307e\u305b\u3093') }
        $text = ''
        try { $text = [string](Get-Clipboard -Raw) } catch { throw (T '\u30af\u30ea\u30c3\u30d7\u30dc\u30fc\u30c9\u3092\u8aad\u307f\u53d6\u308c\u307e\u305b\u3093') }
        $stem = 'decoded_' + (Get-Date -Format 'yyyyMMdd_HHmmss')
        $results.Add((Restore-One $text (T '\u30af\u30ea\u30c3\u30d7\u30dc\u30fc\u30c9') $OutFile ((Get-Location).ProviderPath) $stem))
    } elseif ($InputPath) {
        $full = FullPath $InputPath
        if (Test-Path -LiteralPath $full -PathType Leaf) {
            $results.Add((Restore-File $full $OutFile))
        } elseif (Test-Path -LiteralPath $full -PathType Container) {
            if ($OutFile) { throw (T '\u30d5\u30a9\u30eb\u30c0\u3092\u6307\u5b9a\u3057\u305f\u5834\u5408\u306f -OutFile \u3067\u306f\u306a\u304f -OutDir \u3092\u6307\u5b9a\u3057\u3066\u304f\u3060\u3055\u3044') }
            $files = @(Get-ChildItem -LiteralPath $full -Filter ('*' + $script:Suffix) -File -Recurse:$Recurse | Sort-Object FullName)
            if ($files.Count -eq 0) { throw ((T '{0} \u306b *_base64.txt \u304c\u3042\u308a\u307e\u305b\u3093') -f $full) }
            foreach ($f in $files) { $results.Add((Restore-File $f.FullName '')) }
        } else {
            throw ((T '\u30d5\u30a1\u30a4\u30eb\u30fb\u30d5\u30a9\u30eb\u30c0\u304c\u898b\u3064\u304b\u308a\u307e\u305b\u3093: {0}') -f $full)
        }
    } else {
        if ($OutFile) { throw (T '-OutFile \u306f\u5165\u529b\u30d5\u30a1\u30a4\u30eb\u307e\u305f\u306f -Clipboard \u3068\u4e00\u7dd2\u306b\u6307\u5b9a\u3057\u3066\u304f\u3060\u3055\u3044') }
        $base = Split-Path -Parent $MyInvocation.MyCommand.Path
        $found = 0
        foreach ($sub in @('docs', 'input')) {
            $d = Join-Path $base $sub
            if (-not (Test-Path -LiteralPath $d -PathType Container)) { continue }
            foreach ($f in @(Get-ChildItem -LiteralPath $d -Filter ('*' + $script:Suffix) -File | Sort-Object FullName)) {
                $found++
                $results.Add((Restore-File $f.FullName ''))
            }
        }
        if ($found -eq 0) {
            Write-Info (T 'docs\u30fbinput \u306b *_base64.txt \u304c\u3042\u308a\u307e\u305b\u3093\u3002\u30d5\u30a1\u30a4\u30eb\u304b\u30d5\u30a9\u30eb\u30c0\u3092\u6307\u5b9a\u3057\u3066\u304f\u3060\u3055\u3044\u3002')
            Show-Usage
        }
    }
    $ok = @($results | Where-Object { $_ -eq 'ok' }).Count
    $skip = @($results | Where-Object { $_ -eq 'skip' }).Count
    $err = @($results | Where-Object { $_ -eq 'error' }).Count
    if ($results.Count -gt 0) {
        Write-Host ''
        Write-Host ((T '\u5b8c\u4e86: \u5fa9\u5143 {0} \u4ef6\u30fb\u65e2\u306b\u3042\u308b\u305f\u3081\u7701\u7565 {1} \u4ef6\u30fb\u30a8\u30e9\u30fc {2} \u4ef6') -f $ok, $skip, $err)
    }
    if ($err -gt 0) { $exitCode = 1 }
} catch {
    Write-Err $_.Exception.Message
    $exitCode = 1
}
exit $exitCode
