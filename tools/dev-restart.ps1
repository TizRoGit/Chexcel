# Stops only the dev Excel instances (started by dev-excel.ps1, recognised by the Chexcel-dev-*.xll on their
# command line) and starts a fresh one with the current build. Your own Excel windows are left alone.
param([string]$Workbook = 'test\ExplorerTest.xlsx,test\MacroTest.xlsm')
Get-CimInstance Win32_Process -Filter "Name='EXCEL.EXE'" |
    Where-Object { $_.CommandLine -like '*Chexcel-dev-*' } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force; Write-Host "Stopped dev Excel $($_.ProcessId)" }
Start-Sleep -Milliseconds 800
& (Join-Path $PSScriptRoot 'dev-excel.ps1') -Workbook $Workbook
