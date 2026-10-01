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

    $foundIdx = -1
    for ($i = 6390; $i -le $rowCount; $i++) {
        $r = $tbl.ListRows.Item($i).Range
        $placa = [string]$r.Cells.Item(1,8).Value2
        $proyecto = [string]$r.Cells.Item(1,4).Value2
        $material = [string]$r.Cells.Item(1,13).Value2
        $cargue = [string]$r.Cells.Item(1,11).Value2
        if ($placa.Trim() -eq "SNS534" -and $proyecto.Trim() -eq "MURANO (2026)" -and $material.Trim() -eq "TRITURADO 3/4" -and $cargue.Trim() -eq "SAHARA") {
            $fechaEj = $r.Cells.Item(1,9).Value2
            Write-Host "FOUND row=$i placa=$placa proyecto=[$proyecto] material=[$material] fechaEj=$fechaEj"
            $foundIdx = $i
        }
    }

    if ($foundIdx -eq -1) {
        throw "NOT FOUND: SNS534 / MURANO / TRITURADO 3/4 / SAHARA"
    }

    $r2 = $tbl.ListRows.Item($foundIdx).Range
    $r2.Cells.Item(1,8).Value2 = "STA530"
    Write-Host "OK: row $foundIdx SNS534 -> STA530 (MURANO / TRITURADO 3/4)"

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
