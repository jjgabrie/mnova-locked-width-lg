<#
  applyLockedWidthLG_toExcel.ps1
  ----------------------------------------------------------------------------
  Inserts a NEW dated worksheet into the KIE workbook from the TSV exported by
  applyLockedWidthLG.qs / applyLockedWidthLGFromEnd.qs, reproducing the workbook
  layout:

    one block per spectrum -> header | region rows | blank
    columns A..F = idx, #, Name, From, To, Error
                   then N x (Peak #, ppm, Height, Width, L/G, Area)

  The number of regions and peak-columns is determined from the TSV (all peaks in
  each region are included; there is no fixed 3-peak cap). Column count and block
  size are detected dynamically.

  Sheet name defaults to (today) MMddyy + " Data" (e.g. "091926 Data"); a numeric
  suffix is appended if that name already exists.

  Usage (called automatically by the Mnova script):
    powershell -NoProfile -ExecutionPolicy Bypass -File applyLockedWidthLG_toExcel.ps1 `
               -Tsv C:\MnovaTools\applyLockedWidthLG_report.tsv -Workbook C:\MnovaTools\KIE_Analysis.xlsx
#>
param(
    [Parameter(Mandatory = $true)][string]$Tsv,
    [string]$Workbook = "C:\MnovaTools\KIE_Analysis.xlsx",
    [string]$SheetName
)

$ErrorActionPreference = "Stop"

if (-not (Test-Path -LiteralPath $Tsv))      { throw "TSV not found: $Tsv" }
if (-not (Test-Path -LiteralPath $Workbook)) { throw "Workbook not found: $Workbook" }

$lines = @(Get-Content -LiteralPath $Tsv -Encoding UTF8)
if ($lines.Count -eq 0) { throw "TSV has no rows: $Tsv" }

# Detect block size (header row + region rows + trailing blank row) from first blank separator.
$blockSize = $lines.Count
for ($i = 1; $i -lt $lines.Count; $i++) {
    if ($lines[$i].Trim().Length -eq 0) { $blockSize = $i + 1; break }
}
if ($blockSize -lt 2) { $blockSize = $lines.Count }

# Detect column count from widest row.
$colCount = 0
foreach ($line in $lines) {
    $n = ($line -split "`t").Count
    if ($n -gt $colCount) { $colCount = $n }
}
if ($colCount -lt 6) { $colCount = 6 }

function Get-ExcelColumnName([int]$index) {
    $name = ""
    while ($index -gt 0) {
        $index--
        $name = [char](65 + ($index % 26)) + $name
        $index = [math]::Floor($index / 26)
    }
    return $name
}
$lastCol = Get-ExcelColumnName $colCount

$wbFull = (Resolve-Path -LiteralPath $Workbook).Path

if (-not $SheetName -or $SheetName.Trim().Length -eq 0) {
    $SheetName = (Get-Date).ToString("MMddyy") + " Data"
}

$excel        = $null
$wb           = $null
$ownExcel     = $false
$openedByUs   = $false

try {
    # Reuse a running Excel instance when there is one, so an already-open workbook is used.
    try { $excel = [Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application") } catch { $excel = $null }
    if ($null -eq $excel) {
        $excel    = New-Object -ComObject Excel.Application
        $ownExcel = $true
    }
    $excel.DisplayAlerts = $false

    # Find an already-open copy of the workbook, otherwise open it.
    foreach ($w in @($excel.Workbooks)) {
        try { if ($w.FullName -eq $wbFull) { $wb = $w; break } } catch { }
    }
    if ($null -eq $wb) {
        $wb         = $excel.Workbooks.Open($wbFull)
        $openedByUs = $true
    }

    # Make the requested sheet name unique.
    $base = $SheetName
    $n    = 2
    while ($true) {
        $clash = $false
        foreach ($s in @($wb.Worksheets)) { if ($s.Name -eq $SheetName) { $clash = $true; break } }
        if (-not $clash) { break }
        $SheetName = "$base $n"
        $n++
    }

    $ws = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $wb.Worksheets.Item([int]$wb.Worksheets.Count))
    $ws.Name = $SheetName

    # Build the whole table as a 2-D array and write it in ONE COM call.
    $data      = New-Object 'object[,]' $lines.Count, $colCount
    $lineIndex = 0
    foreach ($line in $lines) {
        $cells = $line -split "`t"
        for ($c = 0; $c -lt $cells.Count -and $c -lt $colCount; $c++) {
            $val = [string]$cells[$c]
            if ($val.Length -eq 0) { continue }
            $num = 0.0
            if ([double]::TryParse($val, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$num)) {
                $data[$lineIndex, $c] = $num
            } else {
                $data[$lineIndex, $c] = $val
            }
        }
        $lineIndex++
    }
    $lastRow = 1 + $lines.Count
    $ws.Range("A2:${lastCol}$lastRow").Value2 = $data

    # Merge the spectrum-index cell (column A) of each block.
    # Block layout: header, region rows..., blank spacer. Merge A over all region rows.
    $regionRowsInBlock = $blockSize - 2  # minus header and trailing blank
    if ($regionRowsInBlock -lt 1) { $regionRowsInBlock = 1 }
    $row = 2
    for ($li = 0; $li -lt $lines.Count; $li += $blockSize) {
        $headerRow = $row
        $firstRegion = $headerRow + 1
        $lastRegion  = $headerRow + $regionRowsInBlock
        if ($lastRegion -gt $lastRow) { $lastRegion = $lastRow }
        if ($firstRegion -le $lastRegion) {
            try { $ws.Range("A" + $firstRegion + ":A" + $lastRegion).Merge() } catch { }
        }
        $row += $blockSize
    }

    $wb.Save()
    if ($openedByUs) { $wb.Close($true); $wb = $null }

    $colsInfo = "$colCount col(s), block $blockSize row(s)"
    Write-Output "OK: wrote $($lines.Count) row(s) ($colsInfo) into sheet '$SheetName' of $wbFull"
}
finally {
    if ($null -ne $wb -and $openedByUs) { try { $wb.Close($false) } catch { } }
    if ($ownExcel -and $null -ne $excel) {
        try { $excel.Quit() } catch { }
        try { [Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null } catch { }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
