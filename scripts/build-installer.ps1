[CmdletBinding()]
param(
    [string]$IsccPath
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$projectText = [System.IO.File]::ReadAllText((Join-Path $root 'src\DataShuttle\DataShuttle.csproj'), [System.Text.Encoding]::UTF8)
$match = [regex]::Match($projectText, '<Version>\s*([^<]+?)\s*</Version>')
if (-not $match.Success) { throw '无法读取版本号。' }
$version = $match.Groups[1].Value.Trim()
$payload = Join-Path $root "dist\DataShuttle-Windows-v$version.zip"
if (-not (Test-Path -LiteralPath $payload)) { throw "找不到安装包：$payload。请先运行 build.ps1。" }

$registryPaths = @(
    'HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\Inno Setup 6_is1',
    'HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\Inno Setup 6_is1',
    'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\Inno Setup 6_is1'
)
$registryCandidates = foreach ($key in $registryPaths) {
    if (Test-Path $key) {
        $location = (Get-ItemProperty -LiteralPath $key).InstallLocation
        if ($location) { Join-Path $location 'ISCC.exe' }
    }
}
$command = Get-Command 'ISCC.exe' -ErrorAction SilentlyContinue
$candidates = @(
    $IsccPath,
    $env:ISCC,
    $command.Source,
    (Join-Path ${env:ProgramFiles(x86)} 'Inno Setup 6\ISCC.exe'),
    (Join-Path $env:ProgramFiles 'Inno Setup 6\ISCC.exe')
) + @($registryCandidates) | Where-Object { $_ -and (Test-Path -LiteralPath $_) }
$iscc = $candidates | Select-Object -First 1
if (-not $iscc) { throw '找不到 Inno Setup 6（ISCC.exe）。请先安装 Inno Setup 6。' }

& $iscc "/DMyAppVersion=$version" (Join-Path $root 'installer\setup.iss')
if ($LASTEXITCODE -ne 0) { throw 'Inno Setup 编译失败。' }
$setup = Join-Path $root "dist\DataShuttle-Setup-v$version.exe"
if (-not (Test-Path -LiteralPath $setup)) { throw "找不到生成的安装程序：$setup" }
Write-Host "安装程序已生成：$setup" -ForegroundColor Green
