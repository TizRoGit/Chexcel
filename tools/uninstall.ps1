# Removes Chexcel's Excel startup registration and installed files. Settings in %APPDATA%\Chexcel are kept.
$ErrorActionPreference = 'Stop'
if (Get-Process EXCEL -ErrorAction SilentlyContinue) {
    throw "Excel is running. Close all Excel windows, then run uninstall again."
}
$key = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Options'
(Get-ItemProperty $key).PSObject.Properties |
    Where-Object { $_.Name -match '^OPEN\d*$' -and $_.Value -like '*\Chexcel\Chexcel64.xll*' } |
    ForEach-Object { Remove-ItemProperty -Path $key -Name $_.Name; Write-Host "Removed $($_.Name)" }
Remove-Item (Join-Path $env:LOCALAPPDATA 'Chexcel\Chexcel64.xll') -ErrorAction SilentlyContinue
Write-Host "Chexcel uninstalled."
