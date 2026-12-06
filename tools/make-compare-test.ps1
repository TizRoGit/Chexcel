# Makes a revised copy of a model with known edits, for testing Compare:
# a row inserted on the calculation sheet (row 9), one input changed, one formula changed.
#   make-compare-test.ps1 -Source test\Model.xlsx [-Out test\Model_REVISED.xlsx] [-CalcSheet Workings] [-InputSheet Inputs]
param(
    [Parameter(Mandatory)][string]$Source,
    [string]$Out,
    [string]$CalcSheet = 'Workings',
    [string]$InputSheet = 'Inputs'
)
$ErrorActionPreference = 'Stop'
$src = (Resolve-Path $Source).Path
if (-not $Out) { $Out = [IO.Path]::ChangeExtension($src, $null).TrimEnd('.') + '_REVISED.xlsx' }
$out = [IO.Path]::GetFullPath($Out)
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($src, 0, $true)
    $w = $wb.Worksheets.Item($CalcSheet)
    [void]$w.Rows.Item(9).Insert()
    $w.Range('C9').Value2 = 'Inserted test row'
    $inp = $wb.Worksheets.Item($InputSheet)
    # First numeric constant in column E of Inputs: change it by +1.
    $changed = $null
    for ($r = 5; $r -le 200 -and -not $changed; $r++) {
        $c = $inp.Cells.Item($r, 5)
        if (-not $c.HasFormula -and $c.Value2 -is [double]) { $c.Value2 = $c.Value2 + 1; $changed = $c.Address(0, 0) }
    }
    # First formula on Workings row 17 (shifted from 16): multiply by 2.
    $f = $null
    for ($col = 9; $col -le 40 -and -not $f; $col++) {
        $c = $w.Cells.Item(17, $col)
        if ($c.HasFormula) { $c.Formula = '=(' + $c.Formula.Substring(1) + ')*2'; $f = $c.Address(0, 0) }
    }
    $wb.SaveAs($out, 51)
    $wb.Close($false)
    Write-Host "Created $out  (input changed: $InputSheet!$changed, formula changed: $CalcSheet!$f)"
} finally {
    $xl.Quit()
    [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
