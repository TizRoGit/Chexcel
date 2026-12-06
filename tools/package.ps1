# Builds the distributables in dist\:
#   Chexcel-<version>-Setup.exe  - the installer (per-user, no admin; embeds 32- and 64-bit add-ins)
#   Chexcel-<version>\ + .zip    - manual-install folder (setup exe, add-in, scripts, readme, licence)
#   Chexcel-<version>-SHA256.txt - checksums of the installer and the zip, for the release notes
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

# 2. Manual-install folder and zip
$name = "Chexcel-$version"
$out = Join-Path $dist $name
if (Test-Path $out) { Remove-Item $out -Recurse -Force }
New-Item -ItemType Directory -Force $out | Out-Null
Copy-Item $setupOut $out
Copy-Item (Join-Path $publish 'Chexcel64-packed.xll') (Join-Path $out 'Chexcel64.xll')
Copy-Item (Join-Path $root 'tools\dist\*') $out -Recurse
Copy-Item (Join-Path $root 'LICENSE') (Join-Path $out 'LICENSE.txt')
Copy-Item (Join-Path $root 'THIRD-PARTY-NOTICES.txt') $out
(Get-Content (Join-Path $out 'README.txt') -Raw).Replace('{VERSION}', $version) | Set-Content (Join-Path $out 'README.txt') -Encoding UTF8

$zip = Join-Path $dist "$name.zip"
if (Test-Path $zip) { Remove-Item $zip -Force }
Compress-Archive -Path (Join-Path $out '*') -DestinationPath $zip

# 3. Checksums (sha256sum format), so users can check a download: Get-FileHash <file> -Algorithm SHA256
$sums = Join-Path $dist "$name-SHA256.txt"
($setupOut, $zip | ForEach-Object { '{0}  {1}' -f (Get-FileHash $_ -Algorithm SHA256).Hash.ToLowerInvariant(), (Split-Path $_ -Leaf) }) |
    Set-Content $sums -Encoding ASCII

Write-Host ("Installer: {0} ({1:N1} MB)" -f $setupOut, ((Get-Item $setupOut).Length / 1MB))
Write-Host ("Checksums: {0}" -f $sums)
Write-Host ("Zip:       {0} ({1:N1} MB)" -f $zip, ((Get-Item $zip).Length / 1MB))
