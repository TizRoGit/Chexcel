# Creates test\StyleTest.xlsx: a workbook cluttered with unused cell styles and duplicate / unused custom number
# formats, for testing Tidy Styles and Number Formats. Uses a separate, invisible Excel instance.
param([string]$Out = (Join-Path $PSScriptRoot '..\test\StyleTest.xlsx'))
$ErrorActionPreference = 'Stop'
$Out = [IO.Path]::GetFullPath($Out)
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = 'Data'
    # 60 junk styles, 3 of them used.
    for ($i = 1; $i -le 60; $i++) {
        $s = $wb.Styles.Add("Junk style $i")
        $s.Font.Bold = ($i % 2 -eq 0)
    }
    $ws.Range('A1').Style = 'Junk style 1'
    $ws.Range('A2').Style = 'Junk style 2'
    $ws.Range('A3').Style = 'Junk style 3'
    $ws.Range('A1:A3').Value2 = 'styled'
    # Duplicate number formats: same look, different spelling.
    $ws.Range('B1:B5').NumberFormat = '#,##0;\(#,##0\)'
    $ws.Range('B6:B7').NumberFormat = '#,##0;(#,##0)'
    $ws.Range('C1:C3').NumberFormat = '0.0"x"'
    $ws.Range('C4').NumberFormat = '0.0\x'
    $ws.Range('D1').NumberFormat = 'DD-MMM-YY'
    $ws.Range('D2').NumberFormat = 'dd-mmm-yy'
    $ws.Range('B1:D7').Value2 = -1234.5
    # Unused custom formats: apply to a cell then clear it.
    foreach ($f in @('0.000%', '#,##0.0000', '0.0" days"', '[Blue]0.00', '#,##0,"k"')) {
        $ws.Range('Z99').NumberFormat = $f
    }
    $ws.Range('Z99').NumberFormat = 'General'
    $wb.SaveAs($Out, 51)
    $wb.Close($false)
    "Wrote $Out"
}
finally {
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
