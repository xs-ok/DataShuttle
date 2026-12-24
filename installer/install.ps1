[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

function Write-Step([string]$Message) { Write-Host "  $Message" }
function Ensure-Key([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path)) { New-Item -Path $Path -Force | Out-Null }
}
function Set-KeyDefault([string]$Path, [string]$Value) {
    Ensure-Key $Path
    Set-Item -LiteralPath $Path -Value $Value
}
function Set-RegString([string]$Path, [string]$Name, [string]$Value) {
    Ensure-Key $Path
    New-ItemProperty -Path $Path -Name $Name -Value $Value -PropertyType String -Force | Out-Null
}
function Set-RegDword([string]$Path, [string]$Name, [int]$Value) {
    Ensure-Key $Path
    New-ItemProperty -Path $Path -Name $Name -Value $Value -PropertyType DWord -Force | Out-Null
}
function Remove-KeyIfExists([string]$Path) {
    if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Recurse -Force }
}
function Register-ComClass([string]$ProgId, [string]$Clsid, [string]$ClassName, [string]$DisplayName,
                          [string]$AssemblyFullName, [string]$CodeBase, [string]$Version) {
    $classes = 'HKCU:\Software\Classes'
    Set-KeyDefault "$classes\$ProgId" $DisplayName
    Set-KeyDefault "$classes\$ProgId\CLSID" "{$Clsid}"
    $clsidKey = "$classes\CLSID\{$Clsid}"
    Set-KeyDefault $clsidKey $ProgId
    $inproc = "$clsidKey\InprocServer32"
    Set-KeyDefault $inproc 'mscoree.dll'
    Set-RegString $inproc 'ThreadingModel' 'Both'
    Set-RegString $inproc 'Class' $ClassName
    Set-RegString $inproc 'Assembly' $AssemblyFullName
    Set-RegString $inproc 'RuntimeVersion' 'v4.0.30319'
    Set-RegString $inproc 'CodeBase' $CodeBase
    $versionKey = "$inproc\$Version"
    Ensure-Key $versionKey
    Set-RegString $versionKey 'Class' $ClassName
    Set-RegString $versionKey 'Assembly' $AssemblyFullName
    Set-RegString $versionKey 'RuntimeVersion' 'v4.0.30319'
    Set-RegString $versionKey 'CodeBase' $CodeBase
    Set-KeyDefault "$clsidKey\ProgId" $ProgId
    Ensure-Key "$clsidKey\Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}"
}

try {
    Write-Host ''
    Write-Host '  数据穿梭 · 安装程序' -ForegroundColor Cyan
    Write-Host '  ------------------------------' -ForegroundColor DarkGray

    $appSource = Join-Path $PSScriptRoot 'app'
    if (-not (Test-Path -LiteralPath (Join-Path $appSource 'DataShuttle.dll'))) {
        throw '安装包不完整：找不到 app\DataShuttle.dll。请先完整解压压缩包，再运行安装程序。'
    }

    $wordProcesses = @(Get-Process WINWORD -ErrorAction SilentlyContinue)
    if ($wordProcesses.Count -gt 0) {
        Write-Host '  请先保存并关闭所有Microsoft Word窗口，然后重新运行安装程序。' -ForegroundColor Yellow
        exit 1
    }

    $destRoot = Join-Path $env:LOCALAPPDATA 'DataShuttle'
    $destApp = Join-Path $destRoot 'app'
    Write-Step "安装位置：$destApp"
    New-Item -ItemType Directory -Force -Path $destRoot | Out-Null
    Remove-KeyIfExists $destApp
    New-Item -ItemType Directory -Force -Path $destApp | Out-Null
    Copy-Item -Path (Join-Path $appSource '*') -Destination $destApp -Recurse -Force

    $dllPath = Join-Path $destApp 'DataShuttle.dll'
    $assemblyName = [Reflection.AssemblyName]::GetAssemblyName($dllPath)
    $assemblyFullName = $assemblyName.FullName
    $version = $assemblyName.Version.ToString()
    $codeBase = ([System.Uri]$dllPath).AbsoluteUri
    if ($codeBase -notmatch '^file:') { $codeBase = 'file:///' + ($dllPath -replace '\\', '/') }

    $addInClsid = 'C9F4E3B2-6A1D-4A87-9B2C-8E6F5D4A3C21'
    $paneClsid = 'A7B3C2D1-4E5F-4A6B-8C7D-9E0F1A2B3C4D'
    $addInProgId = 'DataShuttle.AddIn'
    $paneProgId = 'DataShuttle.PaneHost'

    Write-Step '注册Word加载项和任务窗格…'
    Register-ComClass $addInProgId $addInClsid 'DataShuttle.AddIn' '数据穿梭 - Word与Excel数据联动' $assemblyFullName $codeBase $version
    Register-ComClass $paneProgId $paneClsid 'DataShuttle.UI.ShuttlePaneView' '数据穿梭任务窗格' $assemblyFullName $codeBase $version

    # Word looks for COM add-ins under the version-independent Addins key.
    # Also write the Office 16 path for completeness (Word 2016/2019/2021/365).
    foreach ($base in @('HKCU:\Software\Microsoft\Office\Word\Addins', 'HKCU:\Software\Microsoft\Office\16.0\Word\Addins')) {
        $key = "$base\$addInProgId"
        Remove-KeyIfExists $key
        Ensure-Key $key
        Set-KeyDefault $key '数据穿梭'
        Set-RegString $key 'FriendlyName' '数据穿梭'
        Set-RegString $key 'Description' '让Word引用Excel数据，并一键批量更新文档中的关联数据。'
        Set-RegDword $key 'LoadBehavior' 3
        Set-RegDword $key 'CommandLineSafe' 0
    }

    $installInfo = [ordered]@{
        name = '数据穿梭'
        version = $version
        installedAt = (Get-Date).ToString('s')
        dll = $dllPath
        assembly = $assemblyFullName
    }
    $installInfo | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $destRoot 'install.json') -Encoding UTF8
    $wpsInstaller = Join-Path $PSScriptRoot 'wps\install.ps1'
    if (Test-Path -LiteralPath $wpsInstaller) {
        Write-Step '安装 WPS 文字加载项…'
        & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $wpsInstaller
        if ($LASTEXITCODE -ne 0) { throw 'WPS 加载项安装失败。请关闭所有 WPS 窗口后重新运行安装程序。' }
    }

    Write-Host ''
    Write-Host '  安装完成。' -ForegroundColor Green
    Write-Host '  现在启动 Microsoft Word 顶部功能区会出现“数据穿梭”选项卡。'
    Write-Host '  WPS 文字首次加载时请在弹出的信任提示中点击“确定”，然后重启 WPS 即可看到“数据穿梭”选项卡。'
    Write-Host '  第一次使用请先阅读随包附带的使用说明。'
    Write-Host ''
    exit 0
}
catch {
    Write-Host ''
    Write-Host ('  安装未能完成：' + $_.Exception.Message) -ForegroundColor Red
    Write-Host '  请确认Word已关闭，并尝试重新运行安装程序。'
    exit 1
}
