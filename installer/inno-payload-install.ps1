param(
    [Parameter(Mandatory = $true)]
    [string]$ZipPath,
    [Parameter(Mandatory = $true)]
    [string]$LogPath
)

$ErrorActionPreference = 'Stop'
$payloadRoot = Join-Path (Split-Path -Parent $ZipPath) 'payload'

try {
    if (Test-Path -LiteralPath $payloadRoot) {
        Remove-Item -LiteralPath $payloadRoot -Recurse -Force
    }
    New-Item -ItemType Directory -Force -Path $payloadRoot | Out-Null
    Expand-Archive -LiteralPath $ZipPath -DestinationPath $payloadRoot -Force
    $installer = Join-Path $payloadRoot 'DataShuttle\install.ps1'
    if (-not (Test-Path -LiteralPath $installer)) {
        throw '安装包中缺少 DataShuttle\install.ps1。'
    }
    $output = & "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File $installer *>&1 | Out-String
    $code = $LASTEXITCODE
    [System.IO.File]::WriteAllText($LogPath, $output, (New-Object System.Text.UTF8Encoding($false)))
    exit $code
}
catch {
    [System.IO.File]::WriteAllText($LogPath, ($_ | Out-String), (New-Object System.Text.UTF8Encoding($false)))
    exit 1
}
