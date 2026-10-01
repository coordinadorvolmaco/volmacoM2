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

    $r = $tbl.ListRows.Item(6242).Range
    $placa = [string]$r.Cells.Item(1,8).Value2
    $proyecto = [string]$r.Cells.Item(1,4).Value2
    $material = [string]$r.Cells.Item(1,13).Value2

    if ($placa.Trim() -ne "TJZ668" -or $proyecto.Trim() -ne "ACENTO (2026)" -or $material.Trim() -ne "ARENA CONCRETO") {
        Write-Host "MISMATCH, aborting. Got: placa=[$placa] proyecto=[$proyecto] material=[$material]"
    } else {
        $r.Cells.Item(1,8).Value2 = "STA530"
        Write-Host "OK: row 6242 TJZ668 -> STA530 (ACENTO / ARENA CONCRETO)"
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
