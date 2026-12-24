param()

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$addonName = '__ADDON_NAME__'
$version = '__VERSION__'
$addonDir = '__ADDON_DIR__'

try {
    $addonSource = Join-Path $PSScriptRoot $addonDir
    if (-not (Test-Path -LiteralPath (Join-Path $addonSource 'manifest.xml'))) {
        throw "安装包不完整：找不到 $addonDir\manifest.xml，请先完整解压再安装。"
    }
    $openWps = @(Get-Process wps, et, wpp -ErrorAction SilentlyContinue |
        Where-Object { $_.MainWindowHandle -ne 0 -or -not [string]::IsNullOrWhiteSpace($_.MainWindowTitle) })
    if ($openWps.Count -gt 0) {
        Write-Host '请先保存并关闭所有WPS窗口，然后重新运行安装程序。' -ForegroundColor Yellow
        exit 1
    }
    $root = Join-Path $env:APPDATA 'kingsoft\wps\jsaddons'
    New-Item -ItemType Directory -Force -Path $root | Out-Null
    $target = Join-Path $root $addonDir
    if (Test-Path -LiteralPath $target) { Remove-Item -LiteralPath $target -Recurse -Force }
    Copy-Item -LiteralPath $addonSource -Destination $target -Recurse -Force

    $publishPath = Join-Path $root 'publish.xml'
    $doc = New-Object System.Xml.XmlDocument
    if (Test-Path -LiteralPath $publishPath) {
        try { $doc.Load($publishPath) } catch { $doc = New-Object System.Xml.XmlDocument }
    }
    if (-not $doc.DocumentElement -or $doc.DocumentElement.Name -ne 'jsplugins') {
        $doc = New-Object System.Xml.XmlDocument
        [void]$doc.AppendChild($doc.CreateElement('jsplugins'))
    }
    $rootNode = $doc.DocumentElement
    $existing = @($rootNode.SelectNodes("jsplugin[@name='$addonName']"))
    foreach ($node in $existing) { [void]$rootNode.RemoveChild($node) }
    $plugin = $doc.CreateElement('jsplugin')
    $plugin.SetAttribute('name', $addonName)
    $plugin.SetAttribute('type', 'wps')
    $plugin.SetAttribute('url', $addonDir)
    $plugin.SetAttribute('version', $version)
    $plugin.SetAttribute('enable', 'enable_dev')
    $plugin.SetAttribute('install', 'null')
    $plugin.SetAttribute('customDomain', '')
    [void]$rootNode.AppendChild($plugin)
    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Encoding = New-Object System.Text.UTF8Encoding($false)
    $settings.Indent = $true
    $writer = [System.Xml.XmlWriter]::Create($publishPath, $settings)
    try { $doc.Save($writer) } finally { $writer.Dispose() }

    Write-Host ''
    Write-Host '  数据穿梭 WPS 加载项安装完成。' -ForegroundColor Green
    Write-Host "  加载项已复制到：$target"
    Write-Host '  请重新启动WPS文字，顶部会出现“数据穿梭”选项卡。'
    Write-Host ''
    exit 0
}
catch {
    Write-Host ''
    Write-Host ('  安装未能完成：' + $_.Exception.Message) -ForegroundColor Red
    Write-Host '  请确认所有WPS窗口已关闭，然后重新运行安装程序。'
    exit 1
}
