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

    $listRange = $tbl.Range
    $rowCount = $tbl.ListRows.Count
    $headerRow = $listRange.Row

    $found = $false
    for ($i = 1; $i -le $rowCount; $i++) {
        $r = $tbl.ListRows.Item($i).Range
        $placa = $r.Cells.Item(1,8).Value2
        $proyecto = $r.Cells.Item(1,4).Value2
        $material = $r.Cells.Item(1,13).Value2
        $fechaEj = $r.Cells.Item(1,9).Value2

        if ($placa -eq "TJZ668" -and $material -eq "BASE GRANULAR" -and $proyecto -eq "ACENTO (2026)") {
            Write-Host "FOUND row" $i "placa=$placa proyecto=$proyecto material=$material fechaEj=$fechaEj"
            $r.Cells.Item(1,4).Value2  = "TURQUESA (2026)"
            $r.Cells.Item(1,5).Value2  = "ALVARO"
            $r.Cells.Item(1,6).Value2  = [double]3012471124
            $r.Cells.Item(1,10).Value2 = "SM"
            $r.Cells.Item(1,12).Value2 = "TURQUESA"
            Write-Host "UPDATED row" $i
            $found = $true
            break
        }
    }

    if (-not $found) {
        Write-Host "NOT_FOUND"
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
