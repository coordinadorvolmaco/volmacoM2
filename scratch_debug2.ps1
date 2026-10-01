param([string]$FilePath)
$ErrorActionPreference = "Stop"
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $wb = $excel.Workbooks.Open($FilePath)
    $ws = $wb.Worksheets.Item("PROGRAMACION")
    $tbl = $ws.ListObjects.Item("Tabla6")
    Write-Host "ListRows before:" $tbl.ListRows.Count
    $newRow = $tbl.ListRows.Add()
    $rng = $newRow.Range
    $cell = $rng.Cells.Item(1,2)
    Write-Host "Cell address:" $cell.Address()
    Write-Host "NumberFormat:" $cell.NumberFormat
    try { Write-Host "MergeCells:" $cell.MergeCells } catch { Write-Host "MergeCells check failed: $($_.Exception.Message)" }
    try {
        $val = $cell.Validation.Type
        Write-Host "Validation Type:" $val
    } catch { Write-Host "No validation or error reading it: $($_.Exception.Message)" }
    Write-Host "Locked:" $cell.Locked
    Write-Host "Attempting Value2 = 'CONSORCIO GIN 45'"
    try { $cell.Value2 = "CONSORCIO GIN 45"; Write-Host "OK Value2" } catch { Write-Host "FAIL Value2: $($_.Exception.Message)" }
    Write-Host "Attempting Value = 'CONSORCIO GIN 45'"
    try { $cell.Value = "CONSORCIO GIN 45"; Write-Host "OK Value" } catch { Write-Host "FAIL Value: $($_.Exception.Message)" }
    Write-Host "Attempting Formula = '=""CONSORCIO GIN 45""'"
    try { $cell.Formula = '="CONSORCIO GIN 45"'; Write-Host "OK Formula-literal" } catch { Write-Host "FAIL Formula-literal: $($_.Exception.Message)" }
    $wb.Close($false)
} finally {
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
}
Write-Host "DONE"
