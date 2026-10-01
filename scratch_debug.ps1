$ErrorActionPreference = "Stop"
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $wb = $excel.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    Write-Host "Test 1: plain string via Value2"
    try { $ws.Cells.Item(1,1).Value2 = "hello"; Write-Host "OK" } catch { Write-Host "FAIL: $($_.Exception.Message)" }
    Write-Host "Test 2: plain string via Value"
    try { $ws.Cells.Item(1,2).Value = "hello2"; Write-Host "OK" } catch { Write-Host "FAIL: $($_.Exception.Message)" }
    Write-Host "Test 3: [string] cast"
    try { $ws.Cells.Item(1,3).Value2 = [string]"hello3"; Write-Host "OK" } catch { Write-Host "FAIL: $($_.Exception.Message)" }
    Write-Host "Test 4: number"
    try { $ws.Cells.Item(1,4).Value2 = 42; Write-Host "OK" } catch { Write-Host "FAIL: $($_.Exception.Message)" }
    Write-Host "Test 5: read back A1"
    try { Write-Host ("A1=" + $ws.Cells.Item(1,1).Value2) } catch { Write-Host "FAIL: $($_.Exception.Message)" }
    $wb.Close($false)
} finally {
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
}
Write-Host "DONE"
