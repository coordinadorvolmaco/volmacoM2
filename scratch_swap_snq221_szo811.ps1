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

    $r1 = $tbl.ListRows.Item(6392).Range
    $p1 = [string]$r1.Cells.Item(1,8).Value2
    $pr1 = [string]$r1.Cells.Item(1,4).Value2
    $m1 = [string]$r1.Cells.Item(1,13).Value2
    if ($p1.Trim() -eq "SNQ221" -and $pr1.Trim() -eq "ARISTA (2026)" -and $m1.Trim() -eq "BASE GRANULAR") {
        $r1.Cells.Item(1,8).Value2 = "SZO811"
        Write-Host "OK row 6392: SNQ221 -> SZO811 (ARISTA / BASE GRANULAR)"
    } else {
        throw "MISMATCH row 6392: placa=$p1 proyecto=$pr1 material=$m1"
    }

    $r2 = $tbl.ListRows.Item(6394).Range
    $p2 = [string]$r2.Cells.Item(1,8).Value2
    $pr2 = [string]$r2.Cells.Item(1,4).Value2
    $m2 = [string]$r2.Cells.Item(1,13).Value2
    if ($p2.Trim() -eq "SNQ221" -and $pr2.Trim() -eq "ARISTA (2026)" -and $m2.Trim() -eq "ESCOMBRO") {
        $r2.Cells.Item(1,8).Value2 = "SZO811"
        Write-Host "OK row 6394: SNQ221 -> SZO811 (ARISTA / ESCOMBRO)"
    } else {
        throw "MISMATCH row 6394: placa=$p2 proyecto=$pr2 material=$m2"
    }

    $r3 = $tbl.ListRows.Item(6401).Range
    $p3 = [string]$r3.Cells.Item(1,8).Value2
    $pr3 = [string]$r3.Cells.Item(1,4).Value2
    $m3 = [string]$r3.Cells.Item(1,13).Value2
    if ($p3.Trim() -eq "SNQ221" -and $pr3.Trim() -eq "CIUDAD JARDIN (2026)" -and $m3.Trim() -eq "TIERRA") {
        $r3.Cells.Item(1,8).Value2 = "SZO811"
        Write-Host "OK row 6401: SNQ221 -> SZO811 (CIUDAD JARDIN / TIERRA)"
    } else {
        throw "MISMATCH row 6401: placa=$p3 proyecto=$pr3 material=$m3"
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
