# Builds Chexcel (Release) with the per-user .NET SDK. Output: src\Chexcel\bin\Release\net48\publish\Chexcel64-packed.xll
$ErrorActionPreference = 'Stop'
$env:DOTNET_CLI_TELEMETRY_OPTOUT = 1
$env:DOTNET_NOLOGO = 1
$dotnet = Join-Path $env:LOCALAPPDATA 'Microsoft\dotnet\dotnet.exe'
if (-not (Test-Path $dotnet)) { $dotnet = 'dotnet' }
$proj = Join-Path $PSScriptRoot '..\src\Chexcel\Chexcel.csproj'
& $dotnet build $proj -c Release
if ($LASTEXITCODE -ne 0) { throw "Build failed" }
