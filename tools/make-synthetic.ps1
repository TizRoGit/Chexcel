# Generates a large synthetic model for performance testing: $Sheets sheets x $Rows rows x $Cols columns of
# formulas (default 10 x 2000 x 50 = 1,000,000), each row with its own formula (20,000 distinct R1C1 formulas),
# mixing relative, absolute, mixed and cross-sheet references.
param(
    [int]$Sheets = 10, [int]$Rows = 2000, [int]$Cols = 50,
    [string]$Out = (Join-Path $PSScriptRoot '..\test\Synthetic1M.xlsx')
)
$ErrorActionPreference = 'Stop'
$xl = New-Object -ComObject Excel.Application
$xl.DisplayAlerts = $false
$xl.ScreenUpdating = $false
try {
    $wb = $xl.Workbooks.Add()
    while ($wb.Worksheets.Count -lt $Sheets) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
    $xl.Calculation = -4135 # manual while filling
    $patterns = @(
        '=RC[-1]+R1C+{0}',
        '=SUM(R[-3]C:R[-1]C)*R2C2+{0}',
        '=PREV!RC*2+{0}',
        '=MAX(0,RC[-1]-R[-1]C)+{0}',
        '=IF(R2C>0,RC2*R3C,0)+{0}'
    )
    for ($s = 1; $s -le $Sheets; $s++) {
        $ws = $wb.Worksheets.Item($s)
        $ws.Name = "S$s"
        $prev = "S$([Math]::Max(1, $s - 1))"
        $ws.Range('A1:BB4').Value2 = 1
        $arr = New-Object 'object[,]' $Rows, $Cols
        for ($r = 0; $r -lt $Rows; $r++) {
            $f = ($patterns[$r % $patterns.Count] -f ($r + 1)).Replace('PREV', $prev)
            for ($c = 0; $c -lt $Cols; $c++) { $arr[$r, $c] = $f }
        }
        $ws.Range($ws.Cells.Item(5, 3), $ws.Cells.Item(4 + $Rows, 2 + $Cols)).FormulaR1C1 = $arr
        Write-Host "S$s done"
    }
    $xl.Calculation = -4105
    $wb.SaveAs((Join-Path (Resolve-Path (Split-Path $Out)).Path (Split-Path $Out -Leaf)), 51)
    $wb.Close($false)
    Write-Host "Saved $Out"
}
finally {
    $xl.Quit()
    [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
