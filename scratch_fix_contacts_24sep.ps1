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

    $chk = @(
        @{i=6424; placa="SNQ221"; proy="ARISTA (2026)"},
        @{i=6433; placa="EQW936"; proy="ACENTO (2026)"},
        @{i=6434; placa="TAY157"; proy="ACENTO (2026)"},
        @{i=6435; placa="TJZ668"; proy="ACENTO (2026)"},
        @{i=6436; placa="STA530"; proy="ACENTO (2026)"}
    )
    foreach ($c in $chk) {
        $r = $tbl.ListRows.Item($c.i).Range
        $placa = [string]$r.Cells.Item(1,8).Value2
        $proy = [string]$r.Cells.Item(1,4).Value2
        if ($placa -ne $c.placa -or $proy -ne $c.proy) { $wb.Close($false); throw "Mismatch at row $($c.i): $placa | $proy" }
    }
    Write-Host "Verification OK."

    $r = $tbl.ListRows.Item(6424).Range
    $r.Cells.Item(1,5).Value2 = "ARMANDO"
    $r.Cells.Item(1,6).Value2 = "3161237719"
    foreach ($i in 6433, 6434, 6435, 6436) {
        $r = $tbl.ListRows.Item($i).Range
        $r.Cells.Item(1,6).Value2 = "3003237164"
    }

    foreach ($i in 6424, 6433, 6434, 6435, 6436) {
        $r = $tbl.ListRows.Item($i).Range
        $o = @()
        foreach ($c in 2,4,5,6,8,10,11,12,13) { $o += [string]$r.Cells.Item(1,$c).Text }
        Write-Host ("row=$i | " + ($o -join " | "))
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
