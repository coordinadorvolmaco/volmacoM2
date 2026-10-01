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

    $r = $tbl.ListRows.Item(6238).Range
    $placa = [string]$r.Cells.Item(1,8).Value2
    $proyecto = [string]$r.Cells.Item(1,4).Value2
    $material = [string]$r.Cells.Item(1,13).Value2

    if ($placa.Trim() -eq "PENDIENTE ASIGNACION" -and $proyecto.Trim() -eq "TURQUESA (2026)" -and $material.Trim() -eq "BASE GRANULAR") {
        $r.Cells.Item(1,8).Value2 = "JYM506"
        $fechaEjDate = (Get-Date -Year 2026 -Month 9 -Day 23)
        $r.Cells.Item(1,9).Value2 = $fechaEjDate.ToOADate()
        Write-Host "OK: row 6238 PENDIENTE ASIGNACION -> JYM506, fecha -> 2026-09-23"
    } else {
        throw "MISMATCH row 6238: placa=$placa proyecto=$proyecto material=$material"
    }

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
