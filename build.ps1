# 构建 Rust 助手与 QuickLook 插件。
#   .\build.ps1            只构建
#   .\build.ps1 -Install   构建后安装并重启 QuickLook

param(
    [switch]$Install
)

$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot

Write-Host '== cargo build --release'
Push-Location $root
try {
    & cargo build --release
    if ($LASTEXITCODE -ne 0) { throw 'cargo build 失败' }

    $metadata = & cargo metadata --format-version 1 --no-deps | ConvertFrom-Json
    $helper = Join-Path $metadata.target_directory 'release\qlbake.exe'
    if (-not (Test-Path -LiteralPath $helper)) { throw "没有找到 $helper" }
}
finally {
    Pop-Location
}

Write-Host "== dotnet build ($helper)"
$project = Join-Path $root 'plugin\QuickLook.Plugin.OfficeBake\QuickLook.Plugin.OfficeBake.csproj'
& dotnet build $project -c Release "-p:QlbakeExe=$helper"
if ($LASTEXITCODE -ne 0) { throw 'dotnet build 失败' }

Write-Host '== 完成：plugin\QuickLook.Plugin.OfficeBake\bin\Release'

if ($Install) {
    & (Join-Path $root 'plugin\install.ps1')
}
