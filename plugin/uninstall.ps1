# 卸载插件（不动 QuickLook 本体）

$ErrorActionPreference = 'Stop'

$target = Join-Path $env:APPDATA 'pooi.moe\QuickLook\QuickLook.Plugin\QuickLook.Plugin.OfficeBake'
$temp = Join-Path $env:TEMP 'QuickLook\OfficeBake'

Get-Process QuickLook -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Milliseconds 800

if (Test-Path -LiteralPath $target) {
    Remove-Item -LiteralPath $target -Recurse -Force
    Write-Host "已删除 $target"
}
else {
    Write-Host '插件目录不存在，可能已经卸载'
}

if (Test-Path -LiteralPath $temp) {
    Remove-Item -LiteralPath $temp -Recurse -Force
}

Write-Host '完成，重新打开 QuickLook 生效'
