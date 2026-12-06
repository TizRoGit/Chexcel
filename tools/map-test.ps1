# Automated test of the formula map in a hidden Excel: categories, consistency hatching, exact restore of
# theme/RGB/pattern fills, and restore after save + reopen (from the backup stored in the workbook).
$ErrorActionPreference = 'Stop'
$src = Join-Path $PSScriptRoot '..\src\Chexcel\bin\Release\net48\publish\Chexcel64-packed.xll'
$devDir = (Resolve-Path (Join-Path $PSScriptRoot '..\test')).Path + '\dev'
New-Item -ItemType Directory -Force $devDir | Out-Null
$xll = Join-Path $devDir ("Chexcel-maptest-{0:HHmmss}.xll" -f (Get-Date))
Copy-Item $src $xll
$saved = Join-Path $devDir 'maptest.xlsx'
Remove-Item $saved -ErrorAction SilentlyContinue

$script:fails = 0
function Check($name, $actual, $expected) {
    if ("$actual" -ceq "$expected") { Write-Host "PASS  $name" } else { Write-Host "FAIL  $name : expected [$expected] got [$actual]"; $script:fails++ }
}
function Rgb($r, $g, $b) { $r + $g * 256 + $b * 65536 }
function Fill($cell) {
    $i = $cell.Interior
    $theme = try { $i.ThemeColor } catch { 'x' }
    "p=$($i.Pattern) c=$($i.Color) ci=$($i.ColorIndex) th=$theme t=$([math]::Round([double]$i.TintAndShade, 4)) pc=$($i.PatternColor)"
}
$cells = 'B2','C2','D2','E2','E4','F4','G4','H4','I4','J4','B6','C7','D8'

$xl = New-Object -ComObject Excel.Application
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Add()
    if (-not $xl.RegisterXLL($xll)) { throw "RegisterXLL failed" }
    while ($wb.Worksheets.Count -lt 2) { [void]$wb.Worksheets.Add() }
    $calc = $wb.Worksheets.Item(1); $calc.Name = 'Calc'
    $inp = $wb.Worksheets.Item(2); $inp.Name = 'Inputs'
    $inp.Range('A1').Value2 = 10

    $calc.Range('B2').Value2 = 5
    $calc.Range('B2').Interior.ThemeColor = 5; $calc.Range('B2').Interior.TintAndShade = 0.6
    $calc.Range('C2').Formula = '=B2+E4';           $calc.Range('C2').Interior.Color = (Rgb 255 0 0)
    $calc.Range('D2').Formula = '=Inputs!A1'
    $calc.Range('D2').Interior.Pattern = -4125; $calc.Range('D2').Interior.Color = (Rgb 255 255 0); $calc.Range('D2').Interior.PatternColor = (Rgb 0 0 255)
    $calc.Range('E2').Formula = '=B2*1.05'
    $calc.Range('E4').Value2 = 1
    $calc.Range('F4:J4').FormulaR1C1 = '=RC[-1]+1'
    $calc.Range('H4').FormulaR1C1 = '=RC[-1]+2'
    $calc.Range('B6:D8').Formula = '=$B$2'
    $calc.Range('B6:D8').Interior.Color = (Rgb 0 176 80)
    $calc.Activate()

    $orig = @{}; foreach ($a in $cells) { $orig[$a] = Fill $calc.Range($a) }

    # Map on
    $xl.Run('Chexcel_FormulaMap')
    Check 'input amber'      $calc.Range('B2').Interior.Color (Rgb 255 230 153)
    Check 'calc blue'        $calc.Range('C2').Interior.Color (Rgb 221 235 247)
    Check 'off-sheet green'  $calc.Range('D2').Interior.Color (Rgb 214 238 212)
    Check 'hardcode pink'    $calc.Range('E2').Interior.Color (Rgb 246 198 214)
    Check 'outlier hatched'  $calc.Range('H4').Interior.Pattern -4162
    Check 'revert not marked' $calc.Range('I4').Interior.Pattern 1
    Check 'consistent G4'    $calc.Range('G4').Interior.Pattern 1
    Check 'backup part stored' $wb.CustomXMLParts.SelectByNamespace('urn:chexcel:formulamap').Count 1

    # Map off: everything back exactly
    $xl.Run('Chexcel_FormulaMap')
    foreach ($a in $cells) { Check "restore $a" (Fill $calc.Range($a)) $orig[$a] }
    Check 'backup part removed' $wb.CustomXMLParts.SelectByNamespace('urn:chexcel:formulamap').Count 0

    # Map on, save, close, reopen, map off (restored from the stored backup)
    $xl.Run('Chexcel_FormulaMap')
    $wb.SaveAs($saved, 51)
    $wb.Close($false)
    $wb = $xl.Workbooks.Open($saved)
    $calc = $wb.Worksheets.Item('Calc'); $calc.Activate()
    Check 'reopened still mapped' $calc.Range('C2').Interior.Color (Rgb 221 235 247)
    $xl.Run('Chexcel_FormulaMap')
    foreach ($a in $cells) { Check "restore after reopen $a" (Fill $calc.Range($a)) $orig[$a] }
    $wb.Close($false)
}
finally {
    $xl.Quit()
    [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
    [GC]::Collect()
}
Start-Sleep 1
Remove-Item $xll, $saved -ErrorAction SilentlyContinue
if ($script:fails -gt 0) { Write-Host "$script:fails FAILED"; exit 1 } else { Write-Host 'ALL PASSED' }
