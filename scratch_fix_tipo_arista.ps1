param(
    [Parameter(Mandatory=$true)][string]$FilePath
)

$ErrorActionPreference = "Stop"

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    $wb = $excel.Workbooks.Open($FilePath)
    $ws = $wb.Worksheets.Item("PROGRAMACION")
    $tbl = $ws.ListObjects.Item("Tabla6")

    $n0 = $tbl.ListRows.Count
    Write-Host "Initial ListRows.Count: $n0"
    if ($n0 -ne 6470) { $wb.Close($false); throw "Expected 6470 rows, found $n0" }

    $r = $tbl.ListRows.Item(6424).Range
    if ([string]$r.Cells.Item(1,8).Value2 -ne "SNQ221" -or [string]$r.Cells.Item(1,4).Value2 -ne "ARISTA (2026)" -or [string]$r.Cells.Item(1,13).Value2 -ne "CARRANCHO") {
        $wb.Close($false); throw "Row 6424 mismatch"
    }
    $r.Cells.Item(1,10).Value2 = "SM"
    $o = @()
    foreach ($c in 2,4,5,6,8,10,11,12,13) { $o += [string]$r.Cells.Item(1,$c).Text }
    Write-Host ("row=6424 | " + ($o -join " | "))

    $wb.Save()
    Write-Host "SAVED."
    $wb.Close($false)
} finally {
    Start-Sleep -Milliseconds 1000
    $quitOk = $false
    for ($i = 0; $i -lt 5 -and -not $quitOk; $i++) {
        try { $excel.Quit(); $quitOk = $true } catch { Start-Sleep -Milliseconds 1000 }
    }
    try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {}
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}
Write-Host "DONE"
