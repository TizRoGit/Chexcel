# Automated test of the chart builder in a hidden Excel: all four templates, dynamic ranges (count + start),
# series types/axes, and the bridge helper arithmetic. Optionally saves the workbook for a visual check.
param([string]$SaveAs)
$ErrorActionPreference = 'Stop'
$src = Join-Path $PSScriptRoot '..\src\Chexcel\bin\Release\net48\publish\Chexcel64-packed.xll'
$devDir = (Resolve-Path (Join-Path $PSScriptRoot '..\test')).Path + '\dev'
New-Item -ItemType Directory -Force $devDir | Out-Null
$xll = Join-Path $devDir ("Chexcel-charttest-{0:HHmmss}.xll" -f (Get-Date))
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
    $m = $wb.Worksheets.Item(1); $m.Name = 'Model'
    $spec = $wb.Worksheets.Item(2); $spec.Name = 'ChexcelTestSpec'

    # Timeline model: 36 months, two revenue lines, a margin %, construction months = 12
    $m.Range('A3').Value2 = 'Month'
    $m.Range('C3:AL3').FormulaR1C1 = '=COLUMN()-2'
    $m.Range('A5').Value2 = 'Revenue - solar'; $m.Range('C5:AL5').FormulaR1C1 = '=100+R3C*2'
    $m.Range('A6').Value2 = 'Revenue - BESS';  $m.Range('C6:AL6').FormulaR1C1 = '=50+R3C'
    $m.Range('A7').Value2 = 'EBITDA margin';   $m.Range('C7:AL7').FormulaR1C1 = '=0.3+R3C/1000'
    $m.Range('A10').Value2 = 'Construction months'; $m.Range('B10').Value2 = [double]12
    $m.Range('A11').Value2 = 'First month shown';   $m.Range('B11').Value2 = 1
    # Bridge and football data
    $labels = 'Opening NAV','Revenue','Costs','Revaluation','Tax','Closing NAV'
    $vals = 100, 20, -15, 30, -5, 130
    for ($i = 0; $i -lt 6; $i++) { $m.Range("A$(20 + $i)").Value2 = $labels[$i]; $m.Range("B$(20 + $i)").Value2 = [double]$vals[$i] }
    $methods = 'DCF','Trading comps','Precedent deals'
    $lows = 80, 95, 100; $highs = 120, 115, 140
    for ($i = 0; $i -lt 3; $i++) { $m.Range("A$(30 + $i)").Value2 = $methods[$i]; $m.Range("B$(30 + $i)").Value2 = [double]$lows[$i]; $m.Range("C$(30 + $i)").Value2 = [double]$highs[$i] }
    $m.Activate()

    function Build($json) {
        $spec.Range('A1').Value2 = $json
        $null = $xl.Run('Chexcel_ChartFromTestSpec')
        $name = [string]$spec.Range('A2').Value2
        return $m.ChartObjects($name).Chart
    }

    # 1. Stacked column + line, dynamic (12 construction months)
    $c1 = Build '{"Template":"Combo","Title":"Revenue during construction","XRange":"''Model''!$C$3:$AL$3","Series":[{"Name":"=''Model''!$A$5","Range":"''Model''!$C$5:$AL$5","Line":false},{"Name":"=''Model''!$A$6","Range":"''Model''!$C$6:$AL$6","Line":false},{"Name":"=''Model''!$A$7","Range":"''Model''!$C$7:$AL$7","Line":true}],"Stacked":true,"CountRef":"''Model''!$B$10","Units":"AsIs","LineUnits":"Percent","Anchor":"''Model''!$E$40"}'
    Check 'combo: 12 points' $c1.SeriesCollection(1).Points().Count 12
    Check 'combo: series named from label' $c1.SeriesCollection(1).Name 'Revenue - solar'
    Check 'combo: line series type' $c1.SeriesCollection(3).ChartType 4
    Check 'combo: line on secondary axis' $c1.SeriesCollection(3).AxisGroup 2
    Check 'combo: uses dynamic name' ($c1.SeriesCollection(1).Formula -match 'Chx_C1_S1') $true
    $m.Range('B10').Value2 = [double]24; $xl.Calculate()
    Check 'combo: 24 points after input change' $c1.SeriesCollection(1).Points().Count 24
    $m.Range('B11').Value2 = 13; $m.Range('B10').Value2 = [double]12; $xl.Calculate()
    Check 'combo: still 12 points (count only)' $c1.SeriesCollection(1).Points().Count 12

    # 2. Debt profile (clustered + DSCR line), dynamic with a start offset (months 13-24)
    $c2 = Build '{"Template":"Debt","Title":"Debt service","XRange":"''Model''!$C$3:$AL$3","Series":[{"Name":"CFADS","Range":"''Model''!$C$5:$AL$5","Line":false},{"Name":"Debt service","Range":"''Model''!$C$6:$AL$6","Line":false},{"Name":"DSCR","Range":"''Model''!$C$7:$AL$7","Line":true}],"CountRef":"''Model''!$B$10","StartRef":"''Model''!$B$11","LineUnits":"Multiple","Anchor":"''Model''!$N$40"}'
    Check 'debt: clustered columns' $c2.SeriesCollection(1).ChartType 51
    Check 'debt: 12 points' $c2.SeriesCollection(1).Points().Count 12
    $x = $xl.Evaluate('Chx_C2_X').Value2
    Check 'debt: x starts at month 13' $x[1, 1] 13
    Check 'debt: x ends at month 24' $x[1, 12] 24

    # 3. Bridge
    $c3 = Build '{"Template":"Bridge","Title":"NAV bridge","XRange":"''Model''!$A$20:$A$25","ValuesRange":"''Model''!$B$20:$B$25","Units":"AsIs","Anchor":"''Model''!$E$62"}'
    Check 'bridge: 4 series' $c3.SeriesCollection().Count 4
    Check 'bridge: 6 bars' $c3.SeriesCollection(2).Points().Count 6
    $base = $xl.Evaluate('Chx_C3_Base').Value2; $down = $xl.Evaluate('Chx_C3_Down').Value2; $up = $xl.Evaluate('Chx_C3_Up').Value2; $tot = $xl.Evaluate('Chx_C3_Total').Value2
    Check 'bridge: opening total' $tot[1, 1] 100
    Check 'bridge: revenue up' $up[1, 2] 20
    Check 'bridge: costs floats at 105' $base[1, 3] 105
    Check 'bridge: costs down 15' $down[1, 3] 15
    Check 'bridge: tax base' $base[1, 5] 130
    Check 'bridge: closing total' $tot[1, 6] 130
    Check 'bridge: base invisible' $c3.SeriesCollection(1).Format.Fill.Visible 0
    Check 'bridge: helper sheet' $wb.Worksheets.Item('Chexcel Chart Data').Name 'Chexcel Chart Data'

    # 4. Football field
    $c4 = Build '{"Template":"Football","Title":"Valuation","XRange":"''Model''!$A$30:$A$32","LowRange":"''Model''!$B$30:$B$32","HighRange":"''Model''!$C$30:$C$32","Anchor":"''Model''!$N$62"}'
    Check 'football: 3 bars' $c4.SeriesCollection(2).Points().Count 3
    Check 'football: widths' (($xl.Evaluate('Chx_C4_Width').Value2) -join ',') '40,20,40'
    Check 'football: first method on top' $c4.Axes(1).ReversePlotOrder $true
    Check 'football: stacked bar' $c4.SeriesCollection(1).ChartType 58

    if ($SaveAs) {
        $xl.DisplayAlerts = $false
        $spec.Delete()
        $wb.SaveAs($SaveAs, 51)
        Write-Host "Saved $SaveAs"
    }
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
