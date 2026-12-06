# Runs Chexcel's dependency self-test in a hidden Excel instance against a workbook (opened read-only).
# Compares the dependency index with Excel's Range.DirectDependents and prints the log summary.
param([Parameter(Mandatory)][string]$Workbook)
$ErrorActionPreference = 'Stop'
$src = Join-Path $PSScriptRoot '..\src\Chexcel\bin\Release\net48\publish\Chexcel64-packed.xll'
$devDir = (Resolve-Path (Join-Path $PSScriptRoot '..\test')).Path + '\dev'
New-Item -ItemType Directory -Force $devDir | Out-Null
$xll = Join-Path $devDir ("Chexcel-selftest-{0:HHmmss}.xll" -f (Get-Date))
Copy-Item $src $xll
$log = Join-Path $env:LOCALAPPDATA 'Chexcel\chexcel.log'
$before = if (Test-Path $log) { (Get-Content $log).Count } else { 0 }

$xl = New-Object -ComObject Excel.Application
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open((Resolve-Path $Workbook).Path, 0, $true)
    if (-not $xl.RegisterXLL($xll)) { throw "RegisterXLL failed" }
    $xl.Run('Chexcel_SelfTest')
    Write-Host "Status: $($xl.StatusBar)"
    $wb.Close($false)
}
finally {
    $xl.Quit()
    [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
    [GC]::Collect()
}
Start-Sleep 2
Get-Content $log | Select-Object -Skip $before | Where-Object { $_ -match 'SelfTest|Indexed|formulas,' }
Remove-Item $xll -ErrorAction SilentlyContinue
