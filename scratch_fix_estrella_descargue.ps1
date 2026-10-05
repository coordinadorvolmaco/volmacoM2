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
    if ($n0 -ne 6459) { $wb.Close($false); throw "Expected 6459 rows, found $n0" }

    foreach ($i in 6449, 6450, 6458) {
        $r = $tbl.ListRows.Item($i).Range
        $placa = [string]$r.Cells.Item(1,8).Value2
        $proy = [string]$r.Cells.Item(1,4).Value2
        $mat = [string]$r.Cells.Item(1,13).Value2
        if ($placa -ne "AEB707" -or $proy -ne "IE CONCEJO LA ESTRELLA" -or $mat -ne "ESCOMBRO CON PALEROS") {
            $wb.Close($false)
            throw "Mismatch at row ${i}: $placa | $proy | $mat"
        }
    }
    Write-Host "Verification OK."

    foreach ($i in 6449, 6450, 6458) {
        $r = $tbl.ListRows.Item($i).Range
        $r.Cells.Item(1,11).Value2 = "CONDOR"
        $r.Cells.Item(1,12).Value2 = "CONCEJO LA ESTRELLA"
    }

    foreach ($i in 6449, 6450, 6451, 6458) {
        $r = $tbl.ListRows.Item($i).Range
        $out = @()
        foreach ($c in 1..13) { $out += [string]$r.Cells.Item(1,$c).Text }
        Write-Host ("row=$i | " + ($out -join " | "))
    }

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
