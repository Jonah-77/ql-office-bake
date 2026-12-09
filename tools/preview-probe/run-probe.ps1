param(
    [string]$Root = (Join-Path ([Environment]::GetFolderPath('Desktop')) 'QuickLook预览测试\各格式样本'),
    [string]$Probe = "$env:TEMP\ql-probe\bin\Release\net462\ql-probe.exe",
    [string]$OutDir = "$env:TEMP\probe-v2"
)

$ErrorActionPreference = 'Continue'
if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Force -Path $OutDir | Out-Null }

$files = Get-ChildItem -LiteralPath $Root -Recurse -File | Where-Object { $_.Name -ne 'docx-内嵌图片.png' } | Sort-Object FullName
$logPath = Join-Path $OutDir 'progress.log'
Set-Content -LiteralPath $logPath -Value '' -Encoding utf8

foreach ($file in $files) {
    $slug = ($file.FullName.Substring($Root.Length + 1) -replace '[\\/:*?"<>|]', '_')
    $png = Join-Path $OutDir ($slug + '.png')
    $json = Join-Path $OutDir ($slug + '.json')

    $extension = $file.Extension.ToLowerInvariant()
    $wait = if ($extension -in '.mp4', '.webm', '.mkv', '.mp3', '.wav', '.flac', '.m4a', '.pdf', '.pptx', '.eml') { 3500 } else { 1800 }

    $process = Start-Process -FilePath $Probe -ArgumentList @($file.FullName, $png, $json, $wait) -PassThru
    if (-not $process.WaitForExit(40000)) {
        try { $process.Kill() } catch { }
        Add-Content -LiteralPath $logPath -Value ("{0}`tTIMEOUT" -f $slug) -Encoding utf8
        continue
    }

    Add-Content -LiteralPath $logPath -Value ("{0}`texit={1}" -f $slug, $process.ExitCode) -Encoding utf8
}

Add-Content -LiteralPath $logPath -Value 'DONE' -Encoding utf8


