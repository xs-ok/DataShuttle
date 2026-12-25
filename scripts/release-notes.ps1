[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$Version,
    [string]$OutputFile
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$changelog = Join-Path $root 'CHANGELOG.md'
if (-not (Test-Path -LiteralPath $changelog)) { throw "找不到更新日志：$changelog" }

$versionNumber = $Version.Trim().TrimStart('v', 'V')
$text = [System.IO.File]::ReadAllText($changelog, [System.Text.Encoding]::UTF8)
$titlePattern = '(?m)^## \[' + [regex]::Escape($versionNumber) + '\][ \t]*(?:-.*)?$'
$title = [regex]::Match($text, $titlePattern)
if (-not $title.Success) { throw "CHANGELOG.md 中没有 $versionNumber 的段落" }

$start = $title.Index + $title.Length
$next = [regex]::Match($text.Substring($start), '(?m)^## \[')
$end = if ($next.Success) { $start + $next.Index } else { $text.Length }
$body = $text.Substring($start, $end - $start).Trim()
if ([string]::IsNullOrWhiteSpace($body)) { throw "$versionNumber 的更新说明为空" }

if ($OutputFile) {
    $directory = Split-Path -Parent $OutputFile
    if ($directory -and -not (Test-Path -LiteralPath $directory)) { New-Item -ItemType Directory -Force -Path $directory | Out-Null }
    [System.IO.File]::WriteAllText($OutputFile, $body, [System.Text.UTF8Encoding]::new($false))
} else {
    Write-Output $body
}
