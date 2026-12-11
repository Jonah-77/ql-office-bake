# 安装插件到 QuickLook，并停用旧的 OfficeRotationFix（如果有）。
# 旧目录会移到 %TEMP%\ql-office-rotfix-backup-<时间>，可随时搬回。

param(
    [string]$QuickLookExe = 'D:\Program Files (x86)\QuickLook\QuickLook.exe'
)

$ErrorActionPreference = 'Stop'

# Two layouts: a release package keeps the plugin folder next to this script, a
# checkout keeps the built files under bin\Release.
$source = Join-Path $PSScriptRoot 'QuickLook.Plugin.OfficeBake'
if (-not (Test-Path -LiteralPath (Join-Path $source 'QuickLook.Plugin.OfficeBake.dll'))) {
    $source = Join-Path $PSScriptRoot 'QuickLook.Plugin.OfficeBake\bin\Release'
}
$pluginsRoot = Join-Path $env:APPDATA 'pooi.moe\QuickLook\QuickLook.Plugin'
$target = Join-Path $pluginsRoot 'QuickLook.Plugin.OfficeBake'
$legacy = Join-Path $pluginsRoot 'QuickLook.Plugin.OfficeRotationFix'

if (-not (Test-Path -LiteralPath (Join-Path $source 'QuickLook.Plugin.OfficeBake.dll'))) {
    throw "未找到编译产物（$source），请先执行 .\build.ps1，或解压完整发布包"
}

if (-not (Test-Path -LiteralPath $QuickLookExe)) {
    $installed = Get-ItemProperty 'HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*',
                                  'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*' -ErrorAction SilentlyContinue |
                 Where-Object { $_.DisplayName -eq 'QuickLook' } |
                 Select-Object -First 1
    if ($installed -and $installed.InstallLocation) {
        $QuickLookExe = Join-Path $installed.InstallLocation 'QuickLook.exe'
    }
}

Get-Process QuickLook -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Milliseconds 800

New-Item -ItemType Directory -Force -Path $target | Out-Null
Copy-Item (Join-Path $source 'QuickLook.Plugin.OfficeBake.dll') $target -Force
Copy-Item (Join-Path $source 'QuickLook.Plugin.Metadata.config') $target -Force
Copy-Item (Join-Path $source 'qlbake.exe') $target -Force

if (Test-Path -LiteralPath $legacy) {
    $backup = Join-Path $env:TEMP ('ql-office-rotfix-backup-' + (Get-Date -Format 'yyyyMMdd-HHmmss'))
    Move-Item -LiteralPath $legacy -Destination $backup -Force
    Write-Host "旧的 OfficeRotationFix 已停用，备份在 $backup"
}

if (Test-Path -LiteralPath $QuickLookExe) {
    Start-Process $QuickLookExe
    Write-Host '已安装并重启 QuickLook'
}
else {
    Write-Host '已安装，但没找到 QuickLook.exe，请手动重启 QuickLook'
}

Write-Host ('日志：' + (Join-Path $env:TEMP 'QL-OfficeBake.log'))
