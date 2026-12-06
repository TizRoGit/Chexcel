# Automated test of the Deltas Sheet command in a hidden Excel with a fresh workbook.
$ErrorActionPreference = 'Stop'
$src = Join-Path $PSScriptRoot '..\src\Chexcel\bin\Release\net48\publish\Chexcel64-packed.xll'
$devDir = (Resolve-Path (Join-Path $PSScriptRoot '..\test')).Path + '\dev'
New-Item -ItemType Directory -Force $devDir | Out-Null
$xll = Join-Path $devDir ("Chexcel-deltastest-{0:HHmmss}.xll" -f (Get-Date))
Copy-Item $src $xll

$script:fails = 0
function Check($name, $actual, $expected) {
    if ("$actual" -ceq "$expected") { Write-Host "PASS  $name" } else { Write-Host "FAIL  $name : expected [$expected] got [$actual]"; $script:fails++ }
}

$xl = New-Object -ComObject Excel.Application
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Add()
    if (-not $xl.RegisterXLL($xll)) { throw "RegisterXLL failed" }
    while ($wb.Worksheets.Count -lt 2) { [void]$wb.Worksheets.Add() }
    $calc = $wb.Worksheets.Item(1); $calc.Name = "Calc's"
    $inp = $wb.Worksheets.Item(2); $inp.Name = 'Inputs'
    $inp.Range('A1').Value2 = 5
    $calc.Range('A1').Value2 = 100
    $calc.Range('B1').Formula = '=A1*2'
    $calc.Range('C1').Formula = '=TEXT(A1,"0")'
    $calc.Range('D1').Formula = '=1/0'
    $calc.Range('E1').Value2 = 'Rev'
    $calc.Range('F1').Formula = '=B1+Inputs!A1'
    $calc.Range('G1').Formula = '=DATE(2027,4,1)'
    $calc.Range('G1').NumberFormat = 'dd-mmm-yy'
    $calc.Activate()

    $xl.Run('Chexcel_DeltaSheets')
    $p = $wb.Worksheets.Item("Calc's PASTED")
    $d = $wb.Worksheets.Item("Calc's DELTAS")
    Check 'sheet order' "$($calc.Index),$($p.Index),$($d.Index)" "1,2,3"
    Check 'pasted: no formulas' $p.Range('B1:G1').HasFormula $false
    Check 'pasted: number' $p.Range('B1').Value2 200
    Check 'pasted: numeric text stays text' ($p.Range('C1').Value2 -is [string]) $true
    Check 'pasted: error stays error' $p.Range('D1').Text '#DIV/0!'
    Check 'pasted: label' $p.Range('E1').Value2 'Rev'
    Check 'pasted: date kept format' $p.Range('G1').Text '01-Apr-27'
    Check 'deltas: formula' $d.Range('B1').Formula "='Calc''s'!B1-'Calc''s PASTED'!B1"
    Check 'deltas: zero now' $d.Range('B1').Value2 0
    Check 'deltas: text formula' $d.Range('C1').Value2 ''
    Check 'deltas: input untouched' $d.Range('A1').Value2 100
    Check 'deltas: label untouched' $d.Range('E1').Value2 'Rev'
    Check 'deltas: highlight rule' ($d.Range('B1').FormatConditions.Count -ge 1) $true

    $calc.Range('A1').Value2 = 110
    $xl.Calculate()
    Check 'after change: B1 delta' $d.Range('B1').Value2 20
    Check 'after change: off-sheet F1 delta' $d.Range('F1').Value2 20
    Check 'after change: text changed' $d.Range('C1').Value2 'changed'
    Check 'after change: date delta 0' $d.Range('G1').Value2 0
    Check 'live untouched' $calc.Range('B1').Formula '=A1*2'

    # Run again: replaces both sheets (no prompt under automation), snapshot now at 110
    $before = $wb.Worksheets.Count
    $calc.Activate()
    $xl.Run('Chexcel_DeltaSheets')
    $d = $wb.Worksheets.Item("Calc's DELTAS")
    Check 'rerun: replaced, not added' $wb.Worksheets.Count $before
    Check 'rerun: fresh snapshot' $d.Range('B1').Value2 0
    $wb.Close($false)
}
finally {
    $xl.Quit()
    [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
    [GC]::Collect()
}
Start-Sleep 1
Remove-Item $xll -ErrorAction SilentlyContinue
if ($script:fails -gt 0) { Write-Host "$script:fails FAILED"; exit 1 } else { Write-Host 'ALL PASSED' }
