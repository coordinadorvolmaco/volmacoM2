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
    $rowCount = $tbl.ListRows.Count
    Write-Host "ListRows.Count:" $rowCount

    for ($i = 6200; $i -le $rowCount; $i++) {
        $r = $tbl.ListRows.Item($i).Range
        $proyecto = [string]$r.Cells.Item(1,4).Value2
        $material = [string]$r.Cells.Item(1,13).Value2
        $cargue = [string]$r.Cells.Item(1,11).Value2
        if ($proyecto.Trim() -eq "TURQUESA (2026)" -and $material.Trim().ToUpper().Contains("ARENA") -and $cargue.Trim() -eq "SAHARA") {
            $placa = [string]$r.Cells.Item(1,8).Value2
            $fechaEj = $r.Cells.Item(1,9).Value2
            Write-Host "row=$i placa=$placa proyecto=[$proyecto] material=[$material] cargue=[$cargue] fechaEj=$fechaEj"
        }
    }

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
