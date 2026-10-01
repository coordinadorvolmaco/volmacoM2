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

    $rowCount0 = $tbl.ListRows.Count
    Write-Host "Initial ListRows.Count:" $rowCount0
    if ($rowCount0 -ne 6448) {
        Write-Host "ABORT: expected 6448 rows, found $rowCount0."
        $wb.Close($false)
        throw "Row count mismatch, aborting safely."
    }

    $expected = @{
        6441 = @{placa="JYM506"; mat="ARENA Y TRITURADO"}
        6442 = @{placa="JYM506"; mat="ESCOMBRO"}
        6443 = @{placa="SIR138"; mat="ESCOMBRO"}
        6444 = @{placa="TAY157"; mat="ARENA CONCRETO"}
        6445 = @{placa="TAY157"; mat="ARENA CONCRETO"}
        6446 = @{placa="SNP226"; mat="ARENA CONCRETO"}
        6447 = @{placa="TAY157"; mat="TRITURADO 3/8"}
        6448 = @{placa="WFB877"; mat="TRITURADO 3/8"}
    }

    foreach ($idx in 6441..6448) {
        $r = $tbl.ListRows.Item($idx).Range
        $placa = [string]$r.Cells.Item(1,8).Value2
        $mat = [string]$r.Cells.Item(1,13).Value2
        $fe = $r.Cells.Item(1,9).Value2
        $exp = $expected[$idx]
        $feFloor = [Math]::Floor([double]$fe)
        if ($placa -ne $exp.placa -or $mat -ne $exp.mat -or $feFloor -ne 46137) {
            Write-Host "MISMATCH at row $idx : got placa=$placa mat=$mat fechaEj=$fe (floor=$feFloor)"
            $wb.Close($false)
            throw "Verification mismatch at row $idx, aborting safely before date fix."
        }
    }
    Write-Host "All 8 rows verified as April-mistake rows. Shifting dates by +153 (Apr25 -> Sep25)."

    foreach ($idx in 6441..6448) {
        $r = $tbl.ListRows.Item($idx).Range
        $oldFs = [double]$r.Cells.Item(1,1).Value2
        $oldFe = [double]$r.Cells.Item(1,9).Value2
        $r.Cells.Item(1,1).Value2 = $oldFs + 153
        $r.Cells.Item(1,9).Value2 = $oldFe + 153
    }
    Write-Host "Date shift applied to rows 6441-6448."

    foreach ($idx in 6441..6448) {
        $r = $tbl.ListRows.Item($idx).Range
        $fe = [double]$r.Cells.Item(1,9).Value2
        $feFloor = [Math]::Floor($fe)
        if ($feFloor -ne 46290) {
            Write-Host "POST-SHIFT MISMATCH at row $idx : floor=$feFloor (expected 46290)"
            $wb.Close($false)
            throw "Post-shift verification failed."
        }
    }
    Write-Host "Post-shift verification OK: all 8 rows now dated Sep 25 (46290)."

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
