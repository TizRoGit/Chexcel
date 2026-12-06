# Creates test\ErrorTest.xlsx: error chains for Trace Error and IF / SWITCH cells for the explorer's active path.
$ErrorActionPreference = 'Stop'
$out = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..\test\ErrorTest.xlsx'))
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Add()
    while ($wb.Worksheets.Count -lt 2) { [void]$wb.Worksheets.Add() }
    $inp = $wb.Worksheets.Item(1); $inp.Name = 'Inputs'
    $calc = $wb.Worksheets.Item(2); $calc.Name = 'Calc'
    $inp.Range('A1').Value2 = 'Price lookup'
    $inp.Range('D1').Value2 = 'apple'; $inp.Range('E1').Value2 = 1.5
    $inp.Range('D2').Value2 = 'pear';  $inp.Range('E2').Value2 = 2
    $inp.Range('B1').Formula = '=VLOOKUP("plum",D1:E2,2,FALSE)'
    $inp.Range('A2').Value2 = 'Units'
    $inp.Range('B2').Value2 = 0
    $calc.Range('A2').Value2 = 'Revenue'
    $calc.Range('B2').Formula = '=Inputs!B1*100'
    $calc.Range('A3').Value2 = 'Revenue + 5'
    $calc.Range('B3').Formula = '=SUM(B2,5)'
    $calc.Range('A4').Value2 = 'Price per unit'
    $calc.Range('B4').Formula = '=100/Inputs!B2'
    $calc.Range('A5').Value2 = 'Total'
    $calc.Range('B5').Formula = '=B3+B4'
    $calc.Range('A7').Value2 = 'IF test (x=y false -> 0 active)'
    $calc.Range('B7').Formula = '=IF(1=2,1,0)'
    $calc.Range('C7').Value2 = 5
    $calc.Range('A8').Value2 = 'Nested IF'
    $calc.Range('B8').Formula = '=IF(C7>3,C7*2+IF(C7=5,10,20),C7-1)'
    $calc.Range('A9').Value2 = 'SWITCH'
    $calc.Range('B9').Formula = '=SWITCH(C7,1,"one",5,"five","other")'
    $calc.Range('A11').Value2 = 'Chart labels'
    $calc.Range('C11:F11').Value2 = [object[]]@(2025,2026,2027,2028)
    $calc.Range('A12').Value2 = 'Sales'
    $calc.Range('C12:F12').Value2 = [object[]]@(10,12,15,19)
    $calc.Range('A13').Value2 = 'Costs'
    $calc.Range('C13:F13').Value2 = [object[]]@(6,7,8,9)
    if (Test-Path $out) { Remove-Item $out }
    $wb.SaveAs($out, 51)
    $wb.Close($false)
    Write-Host "Created $out"
} finally { $xl.Quit() }
