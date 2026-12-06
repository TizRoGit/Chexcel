# Creates test\BloatTest.xlsx for Tidy Styles (duplicate styles in use), and writes
# test\BloatTest.look.txt: the look of every test cell. Run with -Verify after tidying (and saving) the workbook to
# compare the cells' look and see the styles left. Uses a separate, invisible Excel instance.
param([switch]$Verify, [string]$Out = (Join-Path $PSScriptRoot '..\test\BloatTest.xlsx'))
$ErrorActionPreference = 'Stop'
$Out = [IO.Path]::GetFullPath($Out)
$lookFile = [IO.Path]::ChangeExtension($Out, '.look.txt')
$cells = 'A1','A2','B1','C1','C2','C5','D1','D2','D6','D7','E1','E25','A20'

function Look($ws) {
    foreach ($a in $cells) {
        $r = $ws.Range($a)
        "$a nf=$($r.NumberFormat) bold=$($r.Font.Bold) colour=$($r.Font.Color) size=$($r.Font.Size) fill=$($r.Interior.Color) pattern=$($r.Interior.Pattern) border=$($r.Borders.Item(9).LineStyle) h=$($r.HorizontalAlignment)"
    }
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    if ($Verify) {
        $wb = $xl.Workbooks.Open($Out)
        $ws = $wb.Worksheets.Item('Data')
        $now = Look $ws
        $before = Get-Content $lookFile
        $diff = Compare-Object $before $now
        if ($diff) { 'LOOK CHANGED:'; $diff | Format-Table -AutoSize | Out-String -Width 300 } else { 'Look of all test cells unchanged.' }
        'Styles of test cells: ' + (($cells | ForEach-Object { "$_=" + $ws.Range($_).Style.Name }) -join ', ')
        'Custom styles left: ' + (($wb.Styles | Where-Object { -not $_.BuiltIn } | ForEach-Object { $_.Name }) -join ', ')
        foreach ($s in $wb.Worksheets) { $u = $s.UsedRange; "$($s.Name) used range: $($u.Address($false, $false))" }
        $wb.Close($false)
        return
    }
    $wb = $xl.Workbooks.Add()
    while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item(2).Delete() }
    $ws = $wb.Worksheets.Item(1); $ws.Name = 'Data'

    # Copies of built-in styles, as pasting sheets between workbooks leaves them.
    [void]$wb.Styles.Add('Normal 2'); [void]$wb.Styles.Add('Normal 3')
    $c2 = $wb.Styles.Add('Comma 2')
    $c2.IncludeFont = $false; $c2.IncludePatterns = $false; $c2.IncludeAlignment = $false; $c2.IncludeBorder = $false; $c2.IncludeProtection = $false
    $c2.NumberFormat = $wb.Styles.Item('Comma').NumberFormat
    # A custom style, an identical copy, and a copy that was changed later.
    foreach ($n in 'Assumption', 'Assumption 2', 'Assumption 3') {
        $s = $wb.Styles.Add($n)
        $s.Font.Color = 16711680; $s.Interior.Color = 10092543; $s.NumberFormat = '#,##0.00'
    }
    $wb.Styles.Item('Assumption 3').Font.Bold = $true

    $ws.Range('A1:A20').Style = 'Normal 2'; $ws.Range('A1:A20').Value2 = 7
    $ws.Range('A2').Font.Bold = $true
    $ws.Range('B1:B3').Style = 'Normal 3'; $ws.Range('B1').Interior.Color = 65535; $ws.Range('B1:B3').Value2 = 'x'
    $ws.Range('C1:C10').Style = 'Comma 2'; $ws.Range('C1:C10').Value2 = 1234.5
    $ws.Range('C2').Font.Bold = $true
    $ws.Range('C5').NumberFormat = '0.00%'
    $ws.Range('D1:D5').Style = 'Assumption 2'; $ws.Range('D1:D7').Value2 = 42
    $ws.Range('D2').Interior.Color = 255
    $ws.Range('D6').Style = 'Assumption'
    $ws.Range('D7').Style = 'Assumption 3'
    $ws.Range('E1').Style = 'Assumption 2'; $ws.Range('E1').HorizontalAlignment = -4108; $ws.Range('E1').Value2 = 'centred'

    # An empty input cell with validation below the data: content, so kept.
    $ws.Range('E25').Interior.Color = 10092543
    [void]$ws.Range('E25').Validation.Add(1, 1, 1, '0', '100')
    # Excess: whole rows shaded down the sheet, columns with borders, a stray formatted cell far away.
    $ws.Range('30:5000').Interior.Color = 15921906
    $ws.Range('H:M').Borders.Item(9).LineStyle = 1
    $ws.Range('Z9000').Font.Bold = $true

    $clean = $wb.Worksheets.Add([Type]::Missing, $ws); $clean.Name = 'Clean'
    $clean.Range('A1:C3').Value2 = 1

    if (Test-Path $Out) { Remove-Item $Out }
    $wb.SaveAs($Out, 51)
    Look $ws | Set-Content $lookFile
    $wb.Close($false)
    "Wrote $Out and $lookFile"
}
finally {
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
