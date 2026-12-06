# Extracts every formula (Formula2, A1 style) from a workbook into a TSV test corpus:
#   sheet <TAB> address <TAB> formula (A1) <TAB> formula (R1C1)
# plus defined names into <Out>.names.tsv:  name <TAB> scope sheet (blank = workbook) <TAB> refers-to
# Uses a separate, invisible Excel instance; the workbook is opened read-only and never saved.
param(
    [Parameter(Mandatory)][string]$Workbook,
    [string]$Out = (Join-Path $PSScriptRoot '..\tests\Chexcel.Tests\Data\corpus_formulas.tsv')
)
$ErrorActionPreference = 'Stop'
function ColName([int]$n) { $s = ''; while ($n -gt 0) { $m = ($n - 1) % 26; $s = [char](65 + $m) + $s; $n = [int][math]::Floor(($n - 1) / 26) }; $s }
$Workbook = (Resolve-Path $Workbook).Path
New-Item -ItemType Directory -Force (Split-Path $Out) | Out-Null
$xl = New-Object -ComObject Excel.Application
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($Workbook, 0, $true)
    $sb = New-Object System.Text.StringBuilder
    $total = 0
    foreach ($ws in $wb.Worksheets) {
        $ur = $ws.UsedRange
        $f = $ur.Formula2
        $fr = $ur.Formula2R1C1
        if ($fr -isnot [array]) { $tmp = New-Object 'object[,]' 1,1; $tmp[1,1] = $fr; $fr = $tmp }
        $r0 = $ur.Row; $c0 = $ur.Column
        if ($f -isnot [array]) { $f = New-Object 'object[,]' 1,1; $f[1,1] = $ur.Formula2 }
        $rows = $f.GetUpperBound(0); $cols = $f.GetUpperBound(1)
        $n = 0
        for ($r = 1; $r -le $rows; $r++) {
            for ($c = 1; $c -le $cols; $c++) {
                $v = $f[$r, $c]
                if ($v -is [string] -and $v.StartsWith('=')) {
                    $addr = (ColName ($c0 + $c - 1)) + ($r0 + $r - 1)
                    $clean = $v -replace "`t", ' ' -replace "`r?`n", ' '
                    $cleanR = [string]$fr[$r, $c] -replace "`t", ' ' -replace "`r?`n", ' '
                    [void]$sb.Append($ws.Name).Append("`t").Append($addr).Append("`t").Append($clean).Append("`t").Append($cleanR).Append("`n")
                    $n++
                }
            }
        }
        Write-Host ("{0,-20} {1,7} formulas" -f $ws.Name, $n)
        $total += $n
    }
    [IO.File]::WriteAllText($Out, $sb.ToString(), (New-Object Text.UTF8Encoding $false))
    Write-Host "Total $total formulas -> $Out"
    $nb = New-Object System.Text.StringBuilder
    foreach ($nm in $wb.Names) {
        $full = $nm.Name; $scope = ''; $bare = $full
        if ($full.Contains('!')) { $i = $full.LastIndexOf('!'); $scope = $full.Substring(0, $i).Trim("'"); $bare = $full.Substring($i + 1) }
        [void]$nb.Append($bare).Append("`t").Append($scope).Append("`t").Append([string]$nm.RefersTo).Append("`n")
    }
    [IO.File]::WriteAllText($Out + '.names.tsv', $nb.ToString(), (New-Object Text.UTF8Encoding $false))
    Write-Host "$($wb.Names.Count) names -> $Out.names.tsv"
    $wb.Close($false)
}
finally {
    $xl.Quit()
    [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
