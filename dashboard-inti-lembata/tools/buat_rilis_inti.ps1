param([string]$Version = "")
$ErrorActionPreference = "Stop"
$PackageRoot = Split-Path -Parent $PSScriptRoot
$source = Join-Path $PackageRoot 'dashboard-core'
if (-not (Test-Path -LiteralPath $source)) { throw "Folder dashboard-core tidak ditemukan." }
if (-not $Version) { $Version = Get-Date -Format 'yyyyMMdd-HHmm' }
$releaseDir = Join-Path $PackageRoot 'release'
$staging = Join-Path ([IO.Path]::GetTempPath()) ("dashboard-release-" + [guid]::NewGuid().ToString('N'))
$stagingCore = Join-Path $staging 'dashboard-core'
New-Item -ItemType Directory -Path $stagingCore -Force | Out-Null
New-Item -ItemType Directory -Path $releaseDir -Force | Out-Null
try {
    Copy-Item -Path (Join-Path $source '*') -Destination $stagingCore -Recurse -Force
    $zip = Join-Path $releaseDir ("dashboard-core-$Version.zip")
    Compress-Archive -Path $stagingCore -DestinationPath $zip -Force
    Write-Host "Rilis inti dibuat: $zip" -ForegroundColor Green
} finally {
    if (Test-Path $staging) { Remove-Item -LiteralPath $staging -Recurse -Force }
}
