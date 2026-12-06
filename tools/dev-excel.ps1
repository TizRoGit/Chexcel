# Starts a separate Excel process (/x) with the current dev build of Chexcel and one or more test workbooks.
# The build is copied to a unique file so rebuilding isn't blocked by Excel locking the .xll.
# Your normal Excel session and the installed Chexcel are untouched.
#   dev-excel.ps1 -Workbook test\ExplorerTest.xlsx,test\MacroTest.xlsm
param([Parameter(Mandatory)][string[]]$Workbook)
$ErrorActionPreference = 'Stop'
$src = Join-Path $PSScriptRoot '..\src\Chexcel\bin\Release\net48\publish\Chexcel64-packed.xll'
$devDir = (Resolve-Path (Join-Path $PSScriptRoot '..\test')).Path + '\dev'
New-Item -ItemType Directory -Force $devDir | Out-Null
Get-ChildItem $devDir -Filter 'Chexcel-dev-*.xll' | ForEach-Object { Remove-Item $_.FullName -ErrorAction SilentlyContinue }
$xll = Join-Path $devDir ("Chexcel-dev-{0:HHmmss}.xll" -f (Get-Date))
Copy-Item $src $xll
$argList = @('/x', "`"$xll`"")
foreach ($w in ($Workbook -split ',')) { $argList += "`"$((Resolve-Path $w).Path)`"" }
# Keep an installed Chexcel from loading into the dev instance too: hide its OPEN entries while the dev Excel
# starts, then put them back exactly as they were (Excel reads them only at startup).
$opt = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Options'
$hidden = @{}
$props = Get-ItemProperty $opt
foreach ($pr in $props.PSObject.Properties) {
    if ($pr.Name -match '^OPEN\d*$' -and "$($pr.Value)" -like '*\Chexcel\Chexcel*.xll*') { $hidden[$pr.Name] = $pr.Value }
}
try {
    foreach ($k in $hidden.Keys) { Remove-ItemProperty $opt -Name $k }
    $p = Start-Process excel.exe -ArgumentList $argList -PassThru
    Write-Host "Dev Excel PID: $($p.Id)  add-in: $xll"
    if ($hidden.Count -gt 0) {
        try { [void]$p.WaitForInputIdle(30000) } catch { }
        Start-Sleep -Seconds 6
    }
} finally {
    foreach ($k in $hidden.Keys) { Set-ItemProperty $opt -Name $k -Value $hidden[$k] }
    if ($hidden.Count -gt 0) { Write-Host "Installed Chexcel registration restored ($($hidden.Keys -join ', '))." }
}
