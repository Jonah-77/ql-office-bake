# 调插件里的 SheetValues.Compute 求值（复用已安装插件目录里的 Syncfusion 与插件 DLL），
# 输出 {"Sheet1":{"D2":{"k":"n","v":426}}} 形式的 JSON。
#
#   pwsh -NoProfile -File .\tools\compute-values.ps1 <file.xlsx>

param([Parameter(Position = 0)][string]$Path)

$ErrorActionPreference = 'Stop'

if (-not $Path) { throw '用法：compute-values.ps1 <file.xlsx>' }
$Path = (Resolve-Path -LiteralPath $Path).Path

$pluginRoot = Join-Path $env:APPDATA 'pooi.moe\QuickLook\QuickLook.Plugin'
$viewer = Join-Path $pluginRoot 'QuickLook.Plugin.OfficeViewer'
$bake = Join-Path $pluginRoot 'QuickLook.Plugin.OfficeBake'

$common = @(
    'D:\Program Files (x86)\QuickLook\QuickLook.Common.dll',
    'C:\Program Files\QuickLook\QuickLook.Common.dll'
) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
if ($common) { [Reflection.Assembly]::LoadFrom($common) | Out-Null }

foreach ($name in @('Syncfusion.Compression.Base.dll', 'Syncfusion.Licensing.dll', 'Syncfusion.XlsIO.Base.dll')) {
    $candidate = Join-Path $viewer $name
    if (Test-Path -LiteralPath $candidate) { [Reflection.Assembly]::LoadFrom($candidate) | Out-Null }
}

$assembly = [Reflection.Assembly]::LoadFrom((Join-Path $bake 'QuickLook.Plugin.OfficeBake.dll'))
$type = $assembly.GetType('QuickLook.Plugin.OfficeBake.SheetValues')
$method = $type.GetMethod('Compute', [Reflection.BindingFlags]'Static,Public,NonPublic')
$json = $method.Invoke($null, @($Path))
Write-Output $json
