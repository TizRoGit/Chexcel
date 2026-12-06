# Writes src\Chexcel.Setup\chexcel.ico from the "logo" design in RibbonIcons (needs a built Chexcel.dll).
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
$dll = Join-Path $root 'src\Chexcel\bin\Release\net48\Chexcel.dll'
$asm = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes($dll))
$icons = $asm.GetType('Chexcel.UI.RibbonIcons')
[string]$ico = Join-Path $root 'src\Chexcel.Setup\chexcel.ico'
[void]$icons.GetMethod('SaveIco').Invoke($null, [object[]]@([string]'logo', $ico))
Write-Host "Wrote $ico ($((Get-Item $ico).Length) bytes)"
