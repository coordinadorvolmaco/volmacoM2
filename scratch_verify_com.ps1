param([string]$FilePath)
$ErrorActionPreference = "Stop"
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $wb = $excel.Workbooks.Open($FilePath)
    Write-Host "CorruptLoad status not directly exposed; checking structure instead."
    $sheetNames = @()
    foreach ($ws in $wb.Worksheets) { $sheetNames += ($ws.Name + "(" + ($ws.Visible) + ")") }
    Write-Host "Sheets:" ($sheetNames -join ", ")

    $ws = $wb.Worksheets.Item("PROGRAMACION")
    $tbl = $ws.ListObjects.Item("Tabla6")
    Write-Host "Tabla6 ListRows.Count:" $tbl.ListRows.Count
    Write-Host "Tabla6 Range:" $tbl.Range.Address()

    # Force a recalculation to populate formula results, then read back the last 2 data rows.
    $excel.CalculateFullRebuild()

    $lastRow = $tbl.ListRows.Item($tbl.ListRows.Count).Range
    $secondLastRow = $tbl.ListRows.Item($tbl.ListRows.Count - 1).Range
    function DumpRow($rng, $label) {
        $vals = @()
        for ($c=1; $c -le 13; $c++) { $vals += [string]$rng.Cells.Item(1,$c).Text }
        Write-Host "$label`: $($vals -join ' | ')"
    }
    DumpRow $secondLastRow "SecondLast"
    DumpRow $lastRow "Last"

    $wb.Close($false)
    Write-Host "OK - opened, read, and closed without errors."
} catch {
    Write-Host "ERROR during verify: $($_.Exception.Message)"
    throw
} finally {
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
}
