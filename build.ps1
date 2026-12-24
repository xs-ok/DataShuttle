[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
Set-Location $root

Write-Host '数据穿梭 DataShuttle 构建与打包' -ForegroundColor Cyan

& dotnet build (Join-Path $root 'src\DataShuttle\DataShuttle.csproj') -c Release -v:minimal --nologo
if ($LASTEXITCODE -ne 0) { throw 'dotnet build 失败。' }

$distRoot = Join-Path $root 'dist\DataShuttle'
$distApp = Join-Path $distRoot 'app'
$distSamples = Join-Path $distRoot 'samples'
$distDocs = Join-Path $distRoot 'docs'
if (Test-Path $distRoot) { Remove-Item -LiteralPath $distRoot -Recurse -Force }
New-Item -ItemType Directory -Force -Path $distApp, $distSamples, $distDocs | Out-Null

$bin = Join-Path $root 'src\DataShuttle\bin\Release\net48'
$runtimeFiles = @(
    'DataShuttle.dll',
    'DataShuttle.pdb',
    'extensibility.dll',
    'Microsoft.Office.Interop.Word.dll',
    'Microsoft.Office.Interop.Excel.dll',
    'OFFICE.dll'
)
foreach ($file in $runtimeFiles) {
    Copy-Item -LiteralPath (Join-Path $bin $file) -Destination (Join-Path $distApp $file) -Force
}

foreach ($name in @('install.ps1', 'uninstall.ps1', 'Install.cmd', 'Uninstall.cmd')) {
    Copy-Item -LiteralPath (Join-Path $root "installer\$name") -Destination (Join-Path $distRoot $name) -Force
}
# Windows PowerShell 5.1 needs a UTF-8 BOM to read Chinese literals in scripts.
foreach ($script in @('install.ps1', 'uninstall.ps1')) {
    $path = Join-Path $distRoot $script
    $text = [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8)
    [IO.File]::WriteAllText($path, $text, (New-Object Text.UTF8Encoding($true)))
}

Copy-Item -LiteralPath (Join-Path $root 'README.md') -Destination (Join-Path $distRoot '使用说明.md') -Force
Copy-Item -LiteralPath (Join-Path $root 'README.md') -Destination (Join-Path $distRoot 'README.md') -Force
Copy-Item -LiteralPath (Join-Path $root 'src\DataShuttle\UI\Icons\LICENSE-tabler.txt') -Destination (Join-Path $distRoot 'LICENSE-tabler.txt') -Force
foreach ($name in @('示例数据.xlsx', '示例报告（待插入）.docx', '示例报告（已填充）.docx')) {
    $source = Join-Path $root "samples\$name"
    if (-not (Test-Path -LiteralPath $source)) { throw "缺少示例文件：$source" }
    Copy-Item -LiteralPath $source -Destination (Join-Path $distSamples $name) -Force
}
$docsSource = Join-Path $root 'docs'
if (Test-Path $docsSource) {
    Get-ChildItem -LiteralPath $docsSource -File -ErrorAction SilentlyContinue | ForEach-Object {
        Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $distDocs $_.Name) -Force
    }
}

$zipPath = Join-Path $root 'dist\DataShuttle-Windows-v1.6.7.zip'
if (Test-Path $zipPath) { Remove-Item -LiteralPath $zipPath -Force }
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::CreateFromDirectory(
    $distRoot,
    $zipPath,
    [System.IO.Compression.CompressionLevel]::Optimal,
    $true,
    [System.Text.Encoding]::UTF8)

Write-Host ''
Write-Host '构建完成：' -ForegroundColor Green
Write-Host "  安装目录：$distRoot"
Write-Host "  发布压缩包：$zipPath"
Get-ChildItem -LiteralPath $distRoot -Recurse -File | Select-Object FullName, Length | Format-Table -AutoSize
