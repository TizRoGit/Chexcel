# Automated test of Chexcel's editing commands in a hidden Excel instance with a fresh workbook:
# paste duplicate (after Ctrl+C and after Ctrl+Alt+C), tiling, text that looks numeric, $ anchoring cycle,
# Chexcel undo and Excel's own Undo (via Application.OnUndo). Note: uses the Windows clipboard.
$ErrorActionPreference = 'Stop'
$src = Join-Path $PSScriptRoot '..\src\Chexcel\bin\Release\net48\publish\Chexcel64-packed.xll'
$devDir = (Resolve-Path (Join-Path $PSScriptRoot '..\test')).Path + '\dev'
New-Item -ItemType Directory -Force $devDir | Out-Null
$xll = Join-Path $devDir ("Chexcel-edittest-{0:HHmmss}.xll" -f (Get-Date))
Copy-Item $src $xll

$script:fails = 0
function Check($name, $actual, $expected) {
    if ("$actual" -ceq "$expected") { Write-Host "PASS  $name" }
    else { Write-Host "FAIL  $name : expected [$expected] got [$actual]"; $script:fails++ }
}

$xl = New-Object -ComObject Excel.Application
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Add()
    if (-not $xl.RegisterXLL($xll)) { throw "RegisterXLL failed" }
    $ws = $wb.Worksheets.Item(1)
    $ws.Range('A1').Value2 = 1
    $ws.Range('A2').Value2 = 2
    $ws.Range('B1').Formula = '=A1*2'
    $ws.Range('B2').Formula = '=A2*2+$A$1'
    $ws.Range('C1').Value2 = "'001"
    $ws.Range('C2').Value2 = 'Label'

    # 1. Paste duplicate after a normal copy (reads the clipboard Link format)
    $ws.Range('B1:C2').Copy() | Out-Null
    $ws.Range('E5').Select() | Out-Null
    $xl.Run('Chexcel_PasteDuplicate')
    Check 'paste: formula unchanged' $ws.Range('E5').Formula '=A1*2'
    Check 'paste: second formula unchanged' $ws.Range('E6').Formula '=A2*2+$A$1'
    Check 'paste: text 001 stays text' $ws.Range('F5').Value2 '001'
    Check 'paste: label' $ws.Range('F6').Value2 'Label'

    # 2. Tiling: one cell into a 3-cell selection
    $ws.Range('B1').Copy() | Out-Null
    $ws.Range('G1:G3').Select() | Out-Null
    $xl.Run('Chexcel_PasteDuplicate')
    Check 'tile: G3' $ws.Range('G3').Formula '=A1*2'

    # 3. Chexcel undo restores blanks
    $xl.Run('Chexcel_Undo')
    Check 'undo: G1 empty' $ws.Range('G1').Formula ''

    # 4. (Excel's own Ctrl+Z via OnUndo only works from the user interface; tested by hand.)

    # 5. Explicit copy (Ctrl+Alt+C) still works after the copy marquee is cleared
    $ws.Range('B2').Select() | Out-Null
    $xl.Run('Chexcel_CopyDuplicate')
    # (Clearing the copy marquee with Esc can't be done through automation; the fallback is tested by hand.)
    $ws.Range('H10').Select() | Out-Null
    $xl.Run('Chexcel_PasteDuplicate')
    Check 'explicit copy paste' $ws.Range('H10').Formula '=A2*2+$A$1'

    # 6. Anchoring cycle on B1:B2
    $ws.Range('B1:B2').Select() | Out-Null
    $xl.Run('Chexcel_ToggleAnchoring')
    Check 'anchor 1: $A$1' $ws.Range('B1').Formula '=$A$1*2'
    Check 'anchor 1: B2' $ws.Range('B2').Formula '=$A$2*2+$A$1'
    $xl.Run('Chexcel_ToggleAnchoring')
    Check 'anchor 2: A$1' $ws.Range('B1').Formula '=A$1*2'
    $xl.Run('Chexcel_ToggleAnchoring')
    Check 'anchor 3: $A1' $ws.Range('B1').Formula '=$A1*2'
    $xl.Run('Chexcel_ToggleAnchoring')
    Check 'anchor 4: A1' $ws.Range('B1').Formula '=A1*2'
    $xl.Run('Chexcel_Undo')
    Check 'anchor undo' $ws.Range('B1').Formula '=$A1*2'
    Check 'values recalc' $ws.Range('B2').Value2 5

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
