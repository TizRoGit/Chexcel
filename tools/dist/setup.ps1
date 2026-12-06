# Chexcel per-user installer / uninstaller (no administrator rights).
#   install  : copies Chexcel64.xll to %LOCALAPPDATA%\Chexcel and registers it to open with Excel (HKCU only).
#   uninstall: removes the registration and the add-in file. Settings in %APPDATA%\Chexcel are kept.
param([ValidateSet('install', 'uninstall')][string]$Action = 'install')
$ErrorActionPreference = 'Stop'

$dir = Join-Path $env:LOCALAPPDATA 'Chexcel'
$dest = Join-Path $dir 'Chexcel64.xll'
$key = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Options'

function Wait-ExcelClosed {
    while (Get-Process EXCEL -ErrorAction SilentlyContinue) {
        Write-Host 'Excel is running. Save your work, close every Excel window, then press Enter (or Ctrl+C to cancel).' -ForegroundColor Yellow
        [void](Read-Host)
    }
}

function Get-OpenEntries {
    if (-not (Test-Path $key)) { New-Item -Path $key -Force | Out-Null }
    (Get-ItemProperty $key).PSObject.Properties | Where-Object { $_.Name -match '^OPEN\d*$' }
}

try {
    if ($Action -eq 'install') {
        $src = Join-Path $PSScriptRoot 'Chexcel64.xll'
        if (-not (Test-Path $src)) { throw "Chexcel64.xll not found next to this script." }
        $bitness = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue).Platform
        if ($bitness -and $bitness -ne 'x64') { Write-Host "Warning: Office reports platform '$bitness'. This script installs the 64-bit add-in; use Chexcel-*-Setup.exe for 32-bit Excel." -ForegroundColor Yellow }

        Wait-ExcelClosed
        New-Item -ItemType Directory -Force $dir | Out-Null
        Copy-Item $src $dest -Force
        Unblock-File $dest

        $entries = Get-OpenEntries
        if ($entries | Where-Object { $_.Value -like "*$dest*" }) {
            Write-Host "Chexcel updated at $dest." -ForegroundColor Green
        } else {
            $names = @($entries | ForEach-Object Name)
            $name = 'OPEN'; $i = 0
            while ($names -contains $name) { $i++; $name = "OPEN$i" }
            New-ItemProperty -Path $key -Name $name -Value "/R `"$dest`"" -PropertyType String | Out-Null
            Write-Host "Chexcel installed to $dest (registered as $name)." -ForegroundColor Green
        }
        Write-Host 'Start Excel: the Chexcel tab appears on the ribbon. Ctrl+Alt+[ explores the active cell''s formula.'
    }
    else {
        Wait-ExcelClosed
        $removed = 0
        Get-OpenEntries | Where-Object { $_.Value -like '*\Chexcel\Chexcel64.xll*' } |
            ForEach-Object { Remove-ItemProperty -Path $key -Name $_.Name; $removed++ }
        # Excel's add-in list can also remember it.
        $mgr = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Add-in Manager'
        if (Test-Path $mgr) {
            (Get-ItemProperty $mgr).PSObject.Properties | Where-Object { $_.Name -like '*\Chexcel\Chexcel64.xll' } |
                ForEach-Object { Remove-ItemProperty -Path $mgr -Name $_.Name }
        }
        Remove-Item $dest -ErrorAction SilentlyContinue
        Write-Host "Chexcel uninstalled ($removed startup entr$(if ($removed -eq 1) {'y'} else {'ies'}) removed). Settings kept in $env:APPDATA\Chexcel." -ForegroundColor Green
    }
}
catch {
    Write-Host "Failed: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}
