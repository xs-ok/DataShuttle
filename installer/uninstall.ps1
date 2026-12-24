[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
function Remove-KeyIfExists([string]$Path) {
    if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Recurse -Force }
}

try {
    Write-Host ''
    Write-Host '  数据穿梭 · 卸载程序' -ForegroundColor Cyan
    Write-Host '  ------------------------------' -ForegroundColor DarkGray
    if (@(Get-Process WINWORD -ErrorAction SilentlyContinue).Count -gt 0) {
        Write-Host '  请先保存并关闭所有Microsoft Word窗口，然后重新运行卸载程序。' -ForegroundColor Yellow
        exit 1
    }

    $addInClsid = 'C9F4E3B2-6A1D-4A87-9B2C-8E6F5D4A3C21'
    $paneClsid = 'A7B3C2D1-4E5F-4A6B-8C7D-9E0F1A2B3C4D'
    Remove-KeyIfExists 'HKCU:\Software\Microsoft\Office\Word\Addins\DataShuttle.AddIn'
    Remove-KeyIfExists 'HKCU:\Software\Microsoft\Office\16.0\Word\Addins\DataShuttle.AddIn'
    Remove-KeyIfExists "HKCU:\Software\Classes\CLSID\{$addInClsid}"
    Remove-KeyIfExists "HKCU:\Software\Classes\CLSID\{$paneClsid}"
    Remove-KeyIfExists 'HKCU:\Software\Classes\DataShuttle.AddIn'
    Remove-KeyIfExists 'HKCU:\Software\Classes\DataShuttle.PaneHost'
    Write-Host '  已移除Word加载项注册信息。'

    $destRoot = Join-Path $env:LOCALAPPDATA 'DataShuttle'
    $expected = Join-Path $env:LOCALAPPDATA 'DataShuttle'
    if ((Test-Path -LiteralPath $destRoot) -and ($destRoot -eq $expected)) {
        Remove-Item -LiteralPath $destRoot -Recurse -Force
        Write-Host '  已删除程序文件和日志。'
    }
    $wpsRoot = Join-Path $env:APPDATA 'kingsoft\wps\jsaddons'
    if (Test-Path -LiteralPath $wpsRoot) {
        Get-ChildItem -LiteralPath $wpsRoot -Directory -Filter 'DataShuttleWps_*' -ErrorAction SilentlyContinue |
            ForEach-Object { Remove-Item -LiteralPath $_.FullName -Recurse -Force }
        $publishPath = Join-Path $wpsRoot 'publish.xml'
        if (Test-Path -LiteralPath $publishPath) {
            $doc = New-Object System.Xml.XmlDocument
            try { $doc.Load($publishPath) } catch { $doc = $null }
            if ($doc -and $doc.DocumentElement) {
                $nodes = @($doc.DocumentElement.SelectNodes("jsplugin[@name='DataShuttleWps']"))
                foreach ($node in $nodes) { [void]$doc.DocumentElement.RemoveChild($node) }
                $settings = New-Object System.Xml.XmlWriterSettings
                $settings.Encoding = New-Object System.Text.UTF8Encoding($false)
                $settings.Indent = $true
                $writer = [System.Xml.XmlWriter]::Create($publishPath, $settings)
                try { $doc.Save($writer) } finally { $writer.Dispose() }
            }
        }
        Write-Host '  已移除 WPS 文字加载项。'
    }
    Write-Host ''
    Write-Host '  卸载完成。Word/WPS文档中已经插入的数据会保留为普通文本，不再与Excel联动。' -ForegroundColor Green
    Write-Host ''
    exit 0
}
catch {
    Write-Host ''
    Write-Host ('  卸载未能完成：' + $_.Exception.Message) -ForegroundColor Red
    Write-Host '  请确认Word已关闭后重试。'
    exit 1
}
