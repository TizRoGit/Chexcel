# Builds the distributables in dist\:
#   Chexcel-<version>-Setup.exe  - the installer (per-user, no admin; embeds 32- and 64-bit add-ins)
#   Chexcel64.xll, Chexcel32.xll - the add-in on its own (64- / 32-bit Excel), for a manual install
#   Chexcel-<version>-SHA256.txt - checksums of the three downloads, for the release notes
param([switch]$NoBuild)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$dotnet = Join-Path $env:LOCALAPPDATA 'Microsoft\dotnet\dotnet.exe'
if (-not (Test-Path $dotnet)) { $dotnet = 'dotnet' }

$version = ([xml](Get-Content (Join-Path $root 'src\Chexcel\Chexcel.csproj'))).Project.PropertyGroup.Version | Where-Object { $_ } | Select-Object -First 1

if (-not $NoBuild) {
    & (Join-Path $PSScriptRoot 'build.ps1')
    & (Join-Path $PSScriptRoot 'make-icon.ps1')
    & $dotnet build (Join-Path $root 'src\Chexcel.Setup\Chexcel.Setup.csproj') -c Release "-p:Version=$version" | Out-Host
    if ($LASTEXITCODE -ne 0) { throw 'Setup build failed' }
}

$publish = Join-Path $root 'src\Chexcel\bin\Release\net48\publish'
$setupExe = Join-Path $root 'src\Chexcel.Setup\bin\Release\net48\ChexcelSetup.exe'
$dist = Join-Path $root 'dist'
New-Item -ItemType Directory -Force $dist | Out-Null

# 1. The installer
$setupOut = Join-Path $dist "Chexcel-$version-Setup.exe"
Copy-Item $setupExe $setupOut -Force

# 2. The add-ins on their own, for a manual install (File > Options > Add-ins) without running Setup.exe
$xll64 = Join-Path $dist 'Chexcel64.xll'
$xll32 = Join-Path $dist 'Chexcel32.xll'
Copy-Item (Join-Path $publish 'Chexcel64-packed.xll') $xll64 -Force
Copy-Item (Join-Path $publish 'Chexcel-packed.xll') $xll32 -Force

# 3. Checksums (sha256sum format), so users can check a download: Get-FileHash <file> -Algorithm SHA256
$sums = Join-Path $dist "Chexcel-$version-SHA256.txt"
($setupOut, $xll64, $xll32 | ForEach-Object { '{0}  {1}' -f (Get-FileHash $_ -Algorithm SHA256).Hash.ToLowerInvariant(), (Split-Path $_ -Leaf) }) |
    Set-Content $sums -Encoding ASCII

Write-Host ("Installer: {0} ({1:N1} MB)" -f $setupOut, ((Get-Item $setupOut).Length / 1MB))
Write-Host ("Checksums: {0}" -f $sums)
Write-Host ("Add-ins:   {0}, {1} ({2:N1} MB each)" -f $xll64, $xll32, ((Get-Item $xll64).Length / 1MB))
