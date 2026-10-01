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

    Write-Host "BEFORE ListRows.Count:" $tbl.ListRows.Count

    $r = $tbl.ListRows.Item(6245).Range
    $placa = [string]$r.Cells.Item(1,8).Value2
    $proyecto = [string]$r.Cells.Item(1,4).Value2
    $material = [string]$r.Cells.Item(1,13).Value2

    if ($placa.Trim() -eq "TRL071" -and $proyecto.Trim() -eq "RIO SECRETO - RECREO (2026)" -and $material.Trim() -eq "TIERRA") {
        $tbl.ListRows.Item(6245).Delete()
        Write-Host "DELETED row 6245 (TRL071 / RIO SECRETO - RECREO / TIERRA)"
    } else {
        throw "MISMATCH row 6245: placa=$placa proyecto=$proyecto material=$material"
    }

    Write-Host "AFTER ListRows.Count:" $tbl.ListRows.Count

    $wb.Save()
    Write-Host "SAVE_OK"
    $wb.Close($false)
    Write-Host "CLOSE_OK"
} finally {
    Start-Sleep -Milliseconds 1500
    $quitOk = $false
    for ($i = 0; $i -lt 5 -and -not $quitOk; $i++) {
        try {
            $excel.Quit()
            $quitOk = $true
        } catch {
            Start-Sleep -Milliseconds 1000
        }
    }
    Write-Host "QUIT_OK=$quitOk"
    try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {}
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

Write-Host "DONE"
