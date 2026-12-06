# Installs Chexcel for the current user only (no admin).
#  - Copies the packed .xll to %LOCALAPPDATA%\Chexcel\Chexcel64.xll
#  - Registers it to load at Excel startup.
#    Excel closed : writes HKCU ...\Excel\Options\OPENn directly.
#    Excel running: asks Excel to install it (AddIns.Add + Installed), which loads it now and
#                   persists the OPEN entry itself (Excel rewrites OPEN entries on exit).
# An already-loaded .xll is locked by Excel, so updating an installed version needs Excel closed.
param([switch]$Build)
$ErrorActionPreference = 'Stop'

if ($Build) { & (Join-Path $PSScriptRoot 'build.ps1') }

$src = Join-Path $PSScriptRoot '..\src\Chexcel\bin\Release\net48\publish\Chexcel64-packed.xll'
if (-not (Test-Path $src)) { throw "Not built yet: $src (run tools\build.ps1)" }

$dir = Join-Path $env:LOCALAPPDATA 'Chexcel'
$dest = Join-Path $dir 'Chexcel64.xll'
New-Item -ItemType Directory -Force $dir | Out-Null
try { Copy-Item $src $dest -Force } catch { throw "Cannot overwrite $dest - it is loaded in Excel. Close Excel and run install again." }
Unblock-File $dest

$running = Get-Process EXCEL -ErrorAction SilentlyContinue
if ($running) {
    $xl = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
    if ($xl.Workbooks.Count -eq 0) { throw "Excel is running with no workbook open; open any workbook (or close Excel) and retry." }
    $addin = $xl.AddIns.Add($dest, $false)
    $addin.Installed = $true
    Write-Host "Installed $dest and loaded it into the running Excel."
    return
}

$key = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Options'
$props = (Get-ItemProperty $key).PSObject.Properties | Where-Object { $_.Name -match '^OPEN\d*$' }
if ($props | Where-Object { $_.Value -like "*$dest*" }) {
    Write-Host "Already registered; updated file at $dest"
    return
}
$names = $props.Name
$name = 'OPEN'; $i = 0
while ($names -contains $name) { $i++; $name = "OPEN$i" }
New-ItemProperty -Path $key -Name $name -Value "/R `"$dest`"" -PropertyType String | Out-Null
Write-Host "Installed $dest and registered as $name. Start Excel to load Chexcel."
