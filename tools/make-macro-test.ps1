# Creates test\MacroTest.xlsm with a few VBA procedures for the macro explorer (hidden Excel; needs "Trust access to the VBA project object model").
$ErrorActionPreference = 'Stop'
$out = (Join-Path $PSScriptRoot '..\test\MacroTest.xlsm')
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Add()
    $m = $wb.VBProject.VBComponents.Add(1)
    $m.Name = 'Tools'
    $m.CodeModule.AddFromString(@'
Option Explicit

Public Sub StampTime()
    ThisWorkbook.Worksheets(1).Range("A1").Value = "Ran at " & Format(Now, "hh:nn:ss")
End Sub

Sub ClearStamp()
    ThisWorkbook.Worksheets(1).Range("A1").ClearContents
End Sub

Public Sub NeedsArgs(ByVal n As Long)
    ThisWorkbook.Worksheets(1).Range("A2").Value = n
End Sub

Private Sub Hidden()
End Sub

Public Function Twice(x As Double) As Double
    Twice = 2 * x
End Function
'@)
    $m2 = $wb.VBProject.VBComponents.Add(1)
    $m2.Name = 'Reports'
    $m2.CodeModule.AddFromString("Sub BuildReport()`r`n    ThisWorkbook.Worksheets(1).Range(""B1"").Value = ""Report built""`r`nEnd Sub")
    if (Test-Path $out) { Remove-Item $out }
    $wb.SaveAs([IO.Path]::GetFullPath($out), 52)
    $wb.Close($false)
    Write-Host "Created $out"
} finally {
    $xl.Quit()
    [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
