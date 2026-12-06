# Confirms the installed Chexcel matches the current build and is registered to load with Excel.
$installed = Join-Path $env:LOCALAPPDATA 'Chexcel\Chexcel64.xll'
$built = Join-Path $PSScriptRoot '..\src\Chexcel\bin\Release\net48\publish\Chexcel64-packed.xll'
$same = (Get-FileHash $installed).Hash -eq (Get-FileHash $built).Hash
Write-Host "Installed: $installed  (modified $((Get-Item $installed).LastWriteTime))"
Write-Host "Matches current build: $same"
(Get-ItemProperty 'HKCU:\Software\Microsoft\Office\16.0\Excel\Options').PSObject.Properties |
    Where-Object { $_.Name -match '^OPEN\d*$' } | ForEach-Object { Write-Host "$($_.Name) = $($_.Value)" }
